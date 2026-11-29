"""
PROJETO APLICADO I - UniSENAI Florianópolis | Empresa parceira: Schulz S.A.
AV04 - Finalização da construção do MVP e geração do executável

Arquivo: 07_gerador_certificado.py
Módulo integrado de ingestão (ETL) das planilhas da Schulz e gerador de
certificados de calibração, com interface gráfica (tkinter) e modo de linha de
comando para testes.

Fluxo ponta a ponta:
    planilhas .xlsx -> leitura (LeitorXlsx) -> saneamento (Saneador, regras da AV01,
    seção 3.1) -> gravação no SQLite (tecnicos, equipamentos, medicoes, pelas classes
    da AV03) -> consulta com JOIN (MotorCertificados) -> parecer APROVADO/REPROVADO
    -> certificado em PDF (DocumentoPDF).

Organização do módulo:
    1. Caminhos e carga do núcleo da AV03 (04_classes.py)
    2. Leitura de planilhas .xlsx usando só a biblioteca padrão
    3. Saneamento complementar (AV01, seção 3.1) e log de auditoria (RNF07)
    4. Extração: planilha de registro da calibração e export da MMC (Calypso)
    5. Banco de dados: extensão do esquema da AV03 e serviço de ingestão
    6. Motor de emissão de certificados (JOIN) e numeração sequencial (RN08)
    7. Gerador de PDF
    8. Interface gráfica (tkinter)
    9. Linha de comando (--cli) e ponto de entrada

Requisitos: Python 3.10+ e somente a biblioteca padrão.
Uso:
    python 07_gerador_certificado.py                    (abre a interface gráfica)
    python 07_gerador_certificado.py --cli --planilha registro.xlsx --mmc report.xlsx
"""
from __future__ import annotations

import argparse
import csv
import importlib
import os
import re
import sys
import traceback
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
import zlib
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from decimal import Decimal
from pathlib import Path
from typing import Any, Optional

try:  # a interface gráfica é opcional: o modo --cli funciona sem tkinter
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
except ImportError:  # pragma: no cover
    tk = None

VERSAO = "1.0.0"
NOME_APLICACAO = "Schulz_Calibracao"
NOME_BANCO = "banco_schulz_mvp.db"


# =============================================================================
# 1. CAMINHOS E NÚCLEO DA AV03
# =============================================================================
def pasta_base() -> Path:
    """Pasta onde ficam o banco e os resultados: ao lado do .exe quando a aplicação
    está empacotada (PyInstaller) ou ao lado deste arquivo quando roda pelo VS Code."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


# O nome "04_classes" começa com dígito e não pode ser usado num "import" comum;
# o módulo é carregado pelo importlib, a mesma solução usada no 05_main.py da AV03.
sys.path.insert(0, str(Path(__file__).resolve().parent))
nucleo = importlib.import_module("04_classes")

ErroSistema = nucleo.ErroSistema
ErroValidacao = nucleo.ErroValidacao
ErroRegraNegocio = nucleo.ErroRegraNegocio
ErroPersistencia = nucleo.ErroPersistencia


class ErroFormatoPlanilha(ErroValidacao):
    """O arquivo não é uma planilha .xlsx válida ou não tem as abas esperadas
    (UC01, fluxo alternativo 3a da AV01)."""


# =============================================================================
# 2. LEITURA DE PLANILHAS .XLSX (SEM DEPENDÊNCIAS EXTERNAS)
# =============================================================================
# Um .xlsx é um arquivo ZIP com XMLs dentro. A leitura direta pelo zipfile evita
# instalar bibliotecas (o executável não depende de nada) e aceita os dois
# dialetos do formato: o "Transitional" (o mais comum, usado pelo Calypso) e o
# "Strict", usado na planilha de calibração da Schulz e que algumas bibliotecas
# conhecidas não abrem.
NS_PLANILHA = ("http://schemas.openxmlformats.org/spreadsheetml/2006/main",
               "http://purl.oclc.org/ooxml/spreadsheetml/main")


class ErroCelula(str):
    """Valor de erro do Excel (#VALUE!, #REF!, #NAME?) lido de uma célula."""


def sem_acento(texto: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", texto)
                   if not unicodedata.combining(c))


def chave_rotulo(texto: Any) -> str:
    """Forma canônica de um rótulo, usada para achar campos pelo nome e não pela
    posição: "Técnico executante:" -> "tecnico executante"."""
    if texto is None:
        return ""
    # "nº" e "n°" aparecem misturados nas planilhas; os dois viram "no".
    texto = str(texto).replace("°", "o").replace("º", "o")
    chave = re.sub(r"\s+", " ", sem_acento(texto).lower()).strip()
    return chave.rstrip(":").strip()


def ref_celula(linha: int, coluna: int) -> str:
    letras, numero = "", coluna
    while numero:
        numero, resto = divmod(numero - 1, 26)
        letras = chr(65 + resto) + letras
    return f"{letras}{linha}"


def coordenadas(ref: str) -> tuple[int, int]:
    achado = re.fullmatch(r"\$?([A-Za-z]+)\$?(\d+)", ref.strip())
    if not achado:
        raise ValueError(f"Referência de célula inválida: {ref}")
    coluna = 0
    for letra in achado.group(1).upper():
        coluna = coluna * 26 + ord(letra) - 64
    return int(achado.group(2)), coluna


def texto_da_celula(valor: Any) -> Optional[str]:
    """Converte o valor lido para texto sem perder o formato: 5896.0 -> "5896"."""
    if valor is None:
        return None
    if isinstance(valor, bool):
        return "Sim" if valor else "Não"
    if isinstance(valor, float):
        return str(int(valor)) if valor.is_integer() else repr(valor)
    if isinstance(valor, datetime):
        return valor.isoformat(sep=" ")
    return str(valor)


class Aba:
    """Uma aba lida da planilha: {(linha, coluna): valor} e buscas por rótulo."""

    def __init__(self, nome: str, celulas: dict[tuple[int, int], Any]) -> None:
        self.nome = nome
        self._celulas = celulas
        self._ordem = sorted(celulas)

    def valor(self, linha: int, coluna: int) -> Any:
        return self._celulas.get((linha, coluna))

    def __getitem__(self, ref: str) -> Any:
        return self.valor(*coordenadas(ref))

    def local(self, linha: int, coluna: int) -> str:
        return f"{self.nome}!{ref_celula(linha, coluna)}"

    @property
    def ultima_linha(self) -> int:
        return self._ordem[-1][0] if self._ordem else 0

    def linha(self, numero: int) -> dict[int, Any]:
        return {c: v for (l, c), v in self._celulas.items() if l == numero}

    def localizar(self, rotulo: str, *, a_partir_da_linha: int = 1,
                  prefixo: bool = False) -> Optional[tuple[int, int]]:
        """Primeira célula de texto (de cima para baixo) cujo rótulo bate."""
        alvo = chave_rotulo(rotulo)
        for linha, coluna in self._ordem:
            if linha < a_partir_da_linha:
                continue
            valor = self._celulas[(linha, coluna)]
            if isinstance(valor, str) and not isinstance(valor, ErroCelula):
                chave = chave_rotulo(valor)
                if chave == alvo or (prefixo and chave.startswith(alvo)):
                    return linha, coluna
        return None

    def linha_do_rotulo(self, rotulo: str, **opcoes: Any) -> int:
        posicao = self.localizar(rotulo, **opcoes)
        return posicao[0] if posicao else 1

    def ao_lado(self, rotulo: str, **opcoes: Any) -> tuple[Any, str]:
        """Valor da célula imediatamente à direita do rótulo ("TAG:" | 703.1208)."""
        posicao = self.localizar(rotulo, **opcoes)
        if posicao is None:
            return None, f"{self.nome} (rótulo '{rotulo}' não encontrado)"
        linha, coluna = posicao
        return self.valor(linha, coluna + 1), self.local(linha, coluna + 1)

    def abaixo(self, rotulo: str, **opcoes: Any) -> tuple[Any, str]:
        """Valor da célula logo abaixo do rótulo (cabeçalhos do Report do Calypso)."""
        posicao = self.localizar(rotulo, **opcoes)
        if posicao is None:
            return None, f"{self.nome} (rótulo '{rotulo}' não encontrado)"
        linha, coluna = posicao
        return self.valor(linha + 1, coluna), self.local(linha + 1, coluna)

    def cabecalho(self, linha: int) -> dict[str, int]:
        """{rótulo canônico: coluna} de uma linha de cabeçalho de tabela."""
        return {chave_rotulo(v): c for c, v in self.linha(linha).items()
                if isinstance(v, str) and not isinstance(v, ErroCelula) and v.strip()}


class LeitorXlsx:
    """Lê as abas de um arquivo .xlsx/.xlsm (valores calculados das células)."""

    EXTENSOES = (".xlsx", ".xlsm")

    def __init__(self, caminho: str | Path) -> None:
        self.caminho = Path(caminho)
        if not self.caminho.is_file():
            raise ErroFormatoPlanilha(f"Arquivo não encontrado: {self.caminho}")
        extensao = self.caminho.suffix.lower()
        if extensao == ".xls":
            raise ErroFormatoPlanilha(
                f"'{self.caminho.name}' está no formato antigo .xls (Excel 97-2003). "
                "Abra o arquivo no Excel e salve como .xlsx.")
        if extensao not in self.EXTENSOES:
            raise ErroFormatoPlanilha(f"'{self.caminho.name}' não é uma planilha do Excel "
                                      "(.xlsx ou .xlsm).")
        try:
            self._zip = zipfile.ZipFile(self.caminho)
            livro = self._zip.read("xl/workbook.xml")
            relacoes = self._zip.read("xl/_rels/workbook.xml.rels")
        except (zipfile.BadZipFile, KeyError, OSError) as erro:
            raise ErroFormatoPlanilha(f"'{self.caminho.name}' não é um arquivo .xlsx válido "
                                      f"ou está corrompido ({erro}).") from None
        self._ns = NS_PLANILHA[1] if b"purl.oclc.org/ooxml/spreadsheetml" in livro[:3000] \
            else NS_PLANILHA[0]
        self._textos = self._ler_textos_compartilhados()
        alvos = {}
        for relacao in ET.fromstring(relacoes):
            alvo = relacao.get("Target", "")
            alvos[relacao.get("Id")] = alvo.lstrip("/") if alvo.startswith("/") else f"xl/{alvo}"
        self._abas: dict[str, tuple[str, str]] = {}
        for aba in ET.fromstring(livro).iter(self._q("sheet")):
            id_relacao = next((v for k, v in aba.attrib.items() if k.endswith("}id")), None)
            if id_relacao in alvos:
                nome = aba.get("name", "")
                self._abas[chave_rotulo(nome)] = (nome, alvos[id_relacao])
        self._cache: dict[str, Aba] = {}

    def _q(self, tag: str) -> str:
        return f"{{{self._ns}}}{tag}"

    def _ler_textos_compartilhados(self) -> list[str]:
        try:
            raiz = ET.fromstring(self._zip.read("xl/sharedStrings.xml"))
        except KeyError:
            return []
        return ["".join(t.text or "" for t in si.iter(self._q("t")))
                for si in raiz.findall(self._q("si"))]

    @property
    def nomes_abas(self) -> list[str]:
        return [nome for nome, _ in self._abas.values()]

    def tem_aba(self, nome: str) -> bool:
        return chave_rotulo(nome) in self._abas

    def aba(self, nome: str) -> Aba:
        chave = chave_rotulo(nome)
        if chave not in self._abas:
            raise ErroFormatoPlanilha(
                f"'{self.caminho.name}' não tem a aba '{nome}'. Abas encontradas: "
                f"{', '.join(self.nomes_abas) or 'nenhuma'}.")
        if chave not in self._cache:
            nome_real, caminho_xml = self._abas[chave]
            self._cache[chave] = Aba(nome_real, self._ler_celulas(caminho_xml))
        return self._cache[chave]

    def _ler_celulas(self, caminho_xml: str) -> dict[tuple[int, int], Any]:
        try:
            raiz = ET.fromstring(self._zip.read(caminho_xml))
        except (KeyError, ET.ParseError) as erro:
            raise ErroFormatoPlanilha(f"Aba ilegível em '{self.caminho.name}': {erro}") from None
        celulas: dict[tuple[int, int], Any] = {}
        for celula in raiz.iter(self._q("c")):
            ref = celula.get("r")
            if not ref:
                continue
            tipo = celula.get("t")
            no_valor = celula.find(self._q("v"))
            bruto = no_valor.text if no_valor is not None else None
            if tipo == "s":
                valor = self._textos[int(bruto)] if bruto is not None else None
            elif tipo == "inlineStr":
                valor = "".join(t.text or "" for t in celula.iter(self._q("t")))
            elif tipo == "str":
                valor = bruto
            elif tipo == "b":
                valor = bruto == "1"
            elif tipo == "e":
                valor = ErroCelula(bruto or "#ERRO")
            elif tipo == "d":
                valor = bruto  # data ISO 8601 (formato Strict); tratada pelo Saneador
            else:
                try:
                    valor = float(bruto) if bruto not in (None, "") else None
                except ValueError:
                    valor = bruto
            if valor is not None:
                celulas[coordenadas(ref)] = valor
        return celulas


# =============================================================================
# 3. SANEAMENTO COMPLEMENTAR (AV01, SEÇÃO 3.1) E LOG DE AUDITORIA (RNF07)
# =============================================================================
# As funções limpar_texto, para_decimal, para_data e normalizar_parametro vêm da
# AV03 (04_classes.py). Aqui entram as regras que só aparecem na leitura das
# planilhas reais e o registro de cada transformação, exigido pela RNF07.
ABREVIACOES_NOME = {"jr": "junior", "jnr": "junior", "fo": "filho"}
PARTICULAS_NOME = {"de", "da", "do", "dos", "das", "e"}


def reparar_codificacao(texto: str) -> str:
    """Remove caracteres inválidos de codificação (AV01, 3.1).

    - texto UTF-8 que foi lido como Latin-1 é recuperado ("JosÃ© Rosa" -> "José Rosa");
    - o caractere de substituição U+FFFD, que aparece quando a conversão já perdeu a
      letra, é removido ("Jos�" -> "Jos").
    A recuperação só é aplicada quando a volta para UTF-8 é válida, então textos
    corretos como "DIÂMETRO" não são alterados.
    """
    # 0xC2 (Â) e 0xC3 (Ã) são o primeiro byte de toda letra acentuada em UTF-8; quando
    # aparecem como caractere é sinal de texto UTF-8 lido como Latin-1/CP1252.
    if chr(0xC2) in texto or chr(0xC3) in texto:
        try:
            texto = texto.encode("cp1252").decode("utf-8")
        except (UnicodeEncodeError, UnicodeDecodeError):
            pass
    return texto.replace(chr(0xFFFD), "")  # caractere de substituição


def tokens_nome(nome: str) -> list[str]:
    texto = sem_acento(reparar_codificacao(nome)).lower()
    partes = [p for p in re.split(r"[^a-z]+", texto) if p and p not in PARTICULAS_NOME]
    return [ABREVIACOES_NOME.get(p, p) for p in partes]


def mesmo_nome(nome_a: str, nome_b: str) -> bool:
    """Reconhece a mesma pessoa escrita de formas diferentes nas planilhas:
    "José A. Rosa Jr" (Report da MMC) == "Jose Alcides Rosa Junior" (Complemento).

    O primeiro nome tem de bater; os demais termos do nome mais curto precisam
    aparecer, na mesma ordem, no nome mais longo, por extenso ou pela inicial."""
    curto, longo = tokens_nome(nome_a), tokens_nome(nome_b)
    if not curto or not longo:
        return False
    if len(curto) > len(longo):
        curto, longo = longo, curto

    def compativel(x: str, y: str) -> bool:
        if x == y:
            return True
        if len(x) == 1 or len(y) == 1:
            return x[0] == y[0]
        return min(len(x), len(y)) >= 3 and (x.startswith(y) or y.startswith(x))

    if not compativel(curto[0], longo[0]):
        return False
    posicao = 1
    for termo in curto[1:]:
        while posicao < len(longo) and not compativel(termo, longo[posicao]):
            posicao += 1
        if posicao == len(longo):
            return False
        posicao += 1
    return True


def formatar_decimal(valor: Any) -> str:
    """Decimal em notação fixa, sem expoente: Decimal('2E-3') -> '0.002'."""
    if valor is None or valor == "":
        return ""
    numero = valor if isinstance(valor, Decimal) else Decimal(str(valor))
    return format(numero, "f")


def numero_br(valor: Any, sinal: bool = False) -> str:
    """Número no padrão brasileiro para telas e certificados: 6.0787295 -> 6,0787295."""
    if valor is None or valor == "":
        return "-"
    numero = valor if isinstance(valor, Decimal) else Decimal(str(valor))
    texto = format(numero.normalize(), "f").replace(".", ",")
    if sinal and numero > 0:
        texto = "+" + texto
    return texto


def data_br(valor: Any) -> str:
    if valor in (None, ""):
        return "-"
    if isinstance(valor, str):
        valor = date.fromisoformat(valor[:10])
    return valor.strftime("%d/%m/%Y")


def _curto(valor: Any, limite: int = 120) -> str:
    texto = "" if valor is None else texto_da_celula(valor) or ""
    texto = texto.replace("\n", " ")
    return texto if len(texto) <= limite else texto[:limite - 3] + "..."


@dataclass
class RegistroSaneamento:
    """Uma transformação aplicada a um dado de entrada (log exigido pela RNF07)."""

    arquivo: str
    local: str
    campo: str
    original: str
    tratado: str
    regra: str

    def como_texto(self) -> str:
        return (f"[{self.arquivo} | {self.local}] {self.campo}: '{self.original}' -> "
                f"'{self.tratado}'  ({self.regra})")


class Saneador:
    """Aplica as regras de higienização da AV01 e registra cada alteração."""

    def __init__(self) -> None:
        self.arquivo = ""
        self.registros: list[RegistroSaneamento] = []

    def registrar(self, local: str, campo: str, original: Any, tratado: Any,
                  regra: str) -> None:
        self.registros.append(RegistroSaneamento(self.arquivo, local, campo,
                                                 _curto(original), _curto(tratado), regra))

    def texto(self, valor: Any, campo: str, local: str, *,
              tamanho: int = 150) -> Optional[str]:
        """Texto limpo ou None (sentinelas "------", "Não informado", vazio)."""
        if isinstance(valor, ErroCelula):
            self.registrar(local, campo, valor, "NULL",
                           "Erro de fórmula do Excel tratado como valor ausente (AV01, 2.2-d)")
            return None
        original = texto_da_celula(valor)
        if original is None:
            return None
        reparado = reparar_codificacao(original)
        try:
            limpo = nucleo.limpar_texto(reparado, campo, obrigatorio=False,
                                        tamanho_maximo=tamanho)
        except ErroValidacao as erro:
            raise ErroValidacao(f"{erro} (origem: {local})") from None
        if limpo != original:
            if limpo is None:
                regra = "Sentinela ou célula vazia convertida para NULL (AV01, 3.1)"
            elif reparado != original:
                regra = "Codificação corrigida / caractere inválido removido (AV01, 3.1)"
            else:
                regra = "Espaços extras e caracteres de controle removidos (AV01, 3.1)"
            self.registrar(local, campo, original, "NULL" if limpo is None else limpo, regra)
        return limpo

    def numero(self, valor: Any, campo: str, local: str) -> Optional[Decimal]:
        """Decimal ou None. Aceita "20,4°", "0,0418" e números do Excel (float)."""
        if isinstance(valor, ErroCelula):
            self.registrar(local, campo, valor, "NULL",
                           "Erro de fórmula do Excel tratado como valor ausente (AV01, 2.2-d)")
            return None
        if valor is None:
            return None
        if isinstance(valor, str):
            texto = reparar_codificacao(valor).strip()
            if nucleo.limpar_texto(texto, campo, obrigatorio=False) is None:
                self.registrar(local, campo, valor, "NULL",
                               "Sentinela ou célula vazia convertida para NULL (AV01, 3.1)")
                return None
            texto = re.sub(r"\s*[°º]\s*C?\s*$", "", texto)
            try:
                numero = nucleo.para_decimal(texto, campo)
            except ErroValidacao as erro:
                raise ErroValidacao(f"{erro} (origem: {local})") from None
            if formatar_decimal(numero) != valor:
                self.registrar(local, campo, valor, formatar_decimal(numero),
                               "Número digitado como texto convertido: vírgula decimal, "
                               "símbolo de grau e espaços removidos (AV01, 3.1)")
            return numero
        if isinstance(valor, float) and valor.is_integer():
            return Decimal(int(valor))  # 0.0 do Excel vira 0, e não "0.0"
        try:
            return nucleo.para_decimal(valor, campo)
        except ErroValidacao as erro:
            raise ErroValidacao(f"{erro} (origem: {local})") from None

    def data(self, valor: Any, campo: str, local: str) -> Optional[date]:
        """date ou None. Aceita data serial do Excel, ISO 8601 (com ou sem hora) e
        dd/mm/aaaa; "00/00/0000" e textos não reconhecidos viram NULL (pendente)."""
        resultado: Optional[date] = None
        regra = ""
        if isinstance(valor, datetime):
            resultado = valor.date()
        elif isinstance(valor, date):
            resultado = valor
        elif isinstance(valor, (int, float)) and not isinstance(valor, bool):
            if 1 <= valor < 2958466:
                resultado = date(1899, 12, 30) + timedelta(days=int(valor))
                regra = "Data serial do Excel convertida para data ISO 8601"
        elif isinstance(valor, str) and not isinstance(valor, ErroCelula):
            texto = nucleo.limpar_texto(valor, campo, obrigatorio=False) or ""
            iso = re.match(r"(\d{4})-(\d{2})-(\d{2})", texto)
            brasileiro = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{4})", texto)
            try:
                if iso:
                    resultado = date(int(iso[1]), int(iso[2]), int(iso[3]))
                    if len(texto) > 10:
                        regra = "Hora e fração de segundo descartadas da data"
                elif brasileiro:
                    resultado = date(int(brasileiro[3]), int(brasileiro[2]), int(brasileiro[1]))
                    regra = "Data dd/mm/aaaa convertida para ISO 8601"
            except ValueError:
                resultado = None
        if resultado is None:
            if valor not in (None, ""):
                self.registrar(local, campo, valor, "NULL",
                               "Data sentinela ou inválida convertida para NULL e marcada "
                               "como pendente de preenchimento (AV01, 3.1)")
            return None
        if regra:
            self.registrar(local, campo, valor, resultado.isoformat(), regra)
        return resultado

    def parametro(self, valor: Any, local: str) -> str:
        """Nome do parâmetro no padrão único (de-para da AV01): "62P_DIÂMETRO 1" ->
        "62P_DIAMETRO_1"; "PLANICIDADE_REF" -> "REF_PLANICIDADE"."""
        original = texto_da_celula(valor) or ""
        try:
            padrao = nucleo.normalizar_parametro(reparar_codificacao(original))
        except ErroValidacao as erro:
            raise ErroValidacao(f"{erro} (origem: {local})") from None
        if padrao != original:
            self.registrar(local, "Parâmetro", original, padrao,
                           "Nomenclatura padronizada: maiúsculas, sem acento, separador '_' "
                           "e prefixo REF_ (AV01, 3.1)")
        return padrao


# =============================================================================
# 4. EXTRAÇÃO DAS PLANILHAS
# =============================================================================
DOMINIO_PADRAO = {1: "Máquina de medição por coordenadas (MMC)", 2: "Projetor de perfil",
                  3: "MMC + Projetor de perfil", 4: "Micrômetro"}
FATOR_REPETITIVIDADE = Decimal("10")  # RN07: limite = 10 x resolução do padrão (AV01, 3.1)


@dataclass
class PontoMedido:
    """Um parâmetro medido nas duas passagens da MMC (modelo unificado da AV01)."""

    parametro: str
    nome_original: str
    valor_nominal: Decimal
    tolerancia_inferior: Decimal
    tolerancia_superior: Decimal
    medida_1: Decimal
    medida_2: Optional[Decimal]
    fonte: str
    local: str
    observacao: Optional[str] = None
    locais: dict[str, str] = field(default_factory=dict)  # atributo -> célula de origem

    @property
    def media(self) -> Decimal:
        if self.medida_2 is None:
            return self.medida_1
        return (self.medida_1 + self.medida_2) / 2

    @property
    def desvio_padrao(self) -> Optional[Decimal]:
        """Desvio padrão amostral de duas medidas: |m1 - m2| / raiz(2)."""
        if self.medida_2 is None:
            return None
        return (abs(self.medida_1 - self.medida_2) / Decimal(2).sqrt()).quantize(
            Decimal("1E-10")).normalize()

    @property
    def limite_inferior(self) -> Decimal:
        return self.valor_nominal + self.tolerancia_inferior

    @property
    def limite_superior(self) -> Decimal:
        return self.valor_nominal + self.tolerancia_superior

    @property
    def status_previsto(self) -> str:
        """Mesma regra da classe Medicao (RN05), para pré-visualizar antes de gravar."""
        dentro = self.limite_inferior <= self.media <= self.limite_superior
        return "APROVADO" if dentro else "REPROVADO"


@dataclass
class PadraoCalibracao:
    """Padrão utilizado na calibração (aba Padrões): rastreabilidade metrológica."""

    codigo: str
    descricao: str
    modelo: Optional[str] = None
    fabricante: Optional[str] = None
    numero_serie: Optional[str] = None
    cursos_mm: Optional[tuple[Decimal, Decimal, Decimal]] = None
    certificado: Optional[str] = None
    executante: Optional[str] = None
    ultima_calibracao: Optional[date] = None
    proxima_calibracao: Optional[date] = None
    resolucao_mm: Optional[Decimal] = None

    def texto(self) -> str:
        partes = [f"{self.descricao} {self.codigo}"]
        if self.fabricante:
            partes[0] += f" - {self.fabricante}"
        detalhes = [d for d in (self.modelo, f"série {self.numero_serie}" if self.numero_serie
                                else None) if d]
        if detalhes:
            partes[0] += f" ({', '.join(detalhes)})"
        if self.certificado:
            texto = f"Certificado de calibração nº {self.certificado}"
            if self.executante:
                texto += f" - {self.executante}"
            if self.ultima_calibracao:
                texto += f", de {data_br(self.ultima_calibracao)}"
            if self.proxima_calibracao:
                texto += f"; próxima calibração em {data_br(self.proxima_calibracao)}"
            partes.append(texto)
        return ". ".join(partes) + "."


@dataclass
class DadosEnsaio:
    """Tudo o que a ingestão extraiu e saneou para um ensaio de calibração."""

    arquivo_planilha: str
    arquivo_mmc: Optional[str] = None
    tag: Optional[str] = None
    codigo_interno: Optional[str] = None
    descricao: Optional[str] = None
    fabricante: Optional[str] = None
    modelo: Optional[str] = None
    numero_serie: Optional[str] = None
    resolucao: Optional[Decimal] = None
    unidade: str = "mm"
    solicitante: Optional[str] = None
    periodicidade_meses: int = 12
    setor_laboratorio: Optional[str] = None
    tecnico_nome: Optional[str] = None
    tecnico_matricula: Optional[str] = None
    signatario_planilha: Optional[str] = None
    data_medicao: Optional[date] = None
    temperatura_c: Optional[Decimal] = None
    padrao_codigo: Optional[int] = None
    padrao: Optional[PadraoCalibracao] = None
    procedimento: Optional[str] = None
    incerteza_mm: Optional[Decimal] = None
    fator_k: Optional[Decimal] = None
    certificado_origem: Optional[str] = None
    signatarios: list[tuple[str, str]] = field(default_factory=list)
    pontos: list[PontoMedido] = field(default_factory=list)
    fonte_valores: str = "Importação"
    avisos: list[str] = field(default_factory=list)
    pendencias: list[str] = field(default_factory=list)
    log: list[RegistroSaneamento] = field(default_factory=list)

    @property
    def padrao_descricao(self) -> str:
        if self.padrao and self.padrao_codigo in (1, 3):
            return self.padrao.texto()
        return DOMINIO_PADRAO.get(self.padrao_codigo or 0, "Não informado") + "."


@dataclass
class ExportMMC:
    """Conteúdo do export bruto do software Calypso (aba Report)."""

    arquivo: str
    plano: Optional[str] = None
    tag: Optional[str] = None
    data: Optional[date] = None
    metrologista: Optional[str] = None
    codigo_mmc: Optional[str] = None
    fornecedor: Optional[str] = None
    metrologistas_cadastro: list[str] = field(default_factory=list)
    pontos: list[PontoMedido] = field(default_factory=list)
    avisos: list[str] = field(default_factory=list)


def identificar_tipo(leitor: LeitorXlsx) -> str:
    """'mmc' para o export do Calypso, 'registro' para a planilha de calibração."""
    if leitor.tem_aba("Report"):
        return "mmc"
    if leitor.tem_aba("Importação") and leitor.tem_aba("Complemento"):
        return "registro"
    raise ErroFormatoPlanilha(
        f"'{leitor.caminho.name}' não foi reconhecida. Esperado: planilha de calibração "
        "(abas Registro, Importação e Complemento) ou export da MMC (aba Report). "
        f"Abas encontradas: {', '.join(leitor.nomes_abas) or 'nenhuma'}.")


def _criar_ponto(saneador: Saneador, aba: Aba, linha: int, coluna_nome: int,
                 colunas: dict[str, Optional[int]], fonte: str) -> PontoMedido:
    """Lê uma linha de resultados aplicando o de-para de colunas da AV01."""
    nome = aba.valor(linha, coluna_nome)
    local = aba.local(linha, coluna_nome)
    parametro = saneador.parametro(nome, local)
    locais: dict[str, str] = {}
    atributos = {"nominal": "valor_nominal", "tol_sup": "tolerancia_superior",
                 "tol_inf": "tolerancia_inferior", "m1": "medida_1", "m2": "medida_2"}

    def numero(chave: str, rotulo: str, obrigatorio: bool = True) -> Optional[Decimal]:
        coluna = colunas.get(chave)
        valor = aba.valor(linha, coluna) if coluna else None
        local_valor = aba.local(linha, coluna or coluna_nome)
        locais[atributos[chave]] = local_valor
        resultado = saneador.numero(valor, f"{rotulo} de {parametro}", local_valor)
        if resultado is None and obrigatorio:
            raise ErroValidacao(f"{rotulo} de {parametro} está vazio ({local_valor}).")
        return resultado

    return PontoMedido(parametro=parametro, nome_original=texto_da_celula(nome) or "",
                       valor_nominal=numero("nominal", "Valor nominal"),
                       tolerancia_superior=numero("tol_sup", "Tolerância superior"),
                       tolerancia_inferior=numero("tol_inf", "Tolerância inferior"),
                       medida_1=numero("m1", "Medida 1"),
                       medida_2=numero("m2", "Medida 2", obrigatorio=False),
                       fonte=fonte, local=local, locais=locais)


def _linha_vazia(valor: Any) -> bool:
    return valor is None or isinstance(valor, ErroCelula) or \
        (isinstance(valor, str) and not valor.strip())


class ExtratorPlanilhaRegistro:
    """Extrai a planilha de calibração da Schulz (abas Complemento, Registro,
    Importação, Critérios, Protocolo e Padrões)."""

    def __init__(self, leitor: LeitorXlsx, saneador: Saneador) -> None:
        self._leitor = leitor
        self._s = saneador

    def _aba_opcional(self, nome: str, dados: DadosEnsaio) -> Optional[Aba]:
        if self._leitor.tem_aba(nome):
            return self._leitor.aba(nome)
        dados.avisos.append(f"A planilha não tem a aba '{nome}'.")
        return None

    def extrair(self) -> DadosEnsaio:
        s = self._s
        s.arquivo = self._leitor.caminho.name
        comp = self._leitor.aba("Complemento")
        reg = self._leitor.aba("Registro")
        imp = self._leitor.aba("Importação")
        d = DadosEnsaio(arquivo_planilha=str(self._leitor.caminho))

        def texto(aba: Aba, rotulo: str, campo: str, desde: int = 1) -> Optional[str]:
            valor, local = aba.ao_lado(rotulo, a_partir_da_linha=desde)
            return s.texto(valor, campo, local)

        lin_lab = comp.linha_do_rotulo("Dados do laboratorio", prefixo=True)
        lin_empresa = comp.linha_do_rotulo("Dados da empresa do item", prefixo=True)
        lin_mensurando = comp.linha_do_rotulo("Dados do mensurando")
        lin_calibracao = comp.linha_do_rotulo("Dados da calibração")

        # Dados do mensurando (instrumento). "Complemento" é a fonte real dos dados
        # (AV01, 2.1); a aba Registro só repete os valores por fórmula e serve de reserva.
        d.codigo_interno = texto(comp, "Codigo:", "Código interno", lin_mensurando)
        d.tag = texto(comp, "TAG:", "TAG", lin_mensurando) or texto(reg, "Código:", "TAG")
        d.descricao = texto(comp, "Descritivo:", "Descritivo", lin_mensurando) or \
            texto(reg, "Denominação:", "Descritivo")
        d.modelo = texto(comp, "Modelo:", "Modelo", lin_mensurando)
        d.fabricante = texto(comp, "Fabricante:", "Fabricante", lin_mensurando) or \
            texto(reg, "Fabricante:", "Fabricante")
        d.numero_serie = texto(comp, "Nr de série:", "Número de série", lin_mensurando)
        valor, local = comp.ao_lado("Resolução:", a_partir_da_linha=lin_mensurando)
        d.resolucao = s.numero(valor, "Resolução", local)
        d.unidade = texto(comp, "Unidade medida:", "Unidade", lin_mensurando) or "mm"
        d.solicitante = texto(comp, "Razão:", "Cliente solicitante", lin_empresa) or \
            texto(reg, "Cliente solicitante:", "Cliente solicitante")
        d.setor_laboratorio = texto(comp, "Setor:", "Setor do laboratório", lin_lab)

        # Dados da calibração
        valor, local = comp.ao_lado("Data:", a_partir_da_linha=lin_calibracao)
        d.data_medicao = s.data(valor, "Data da calibração", local)
        if d.data_medicao is None:
            valor, local = reg.ao_lado("Data:")
            d.data_medicao = s.data(valor, "Data da calibração", local)
        d.certificado_origem = texto(comp, "Certificado nº:", "Certificado nº (planilha)",
                                     lin_calibracao)
        d.tecnico_nome = texto(comp, "Técnico:", "Técnico executante", lin_calibracao) or \
            texto(reg, "Técnico executante:", "Técnico executante")
        d.tecnico_matricula = texto(comp, "Matricula:", "Matrícula", lin_calibracao)
        d.signatario_planilha = texto(comp, "Signatário:", "Signatário", lin_calibracao)

        # Procedimento (primeiro bloco da aba Complemento)
        denominacao = texto(comp, "Denominação:", "Procedimento")
        codigo_alt = texto(comp, "Cód.alternativo:", "Código do procedimento")
        revisao = texto(comp, "Revisão:", "Revisão do procedimento")
        if denominacao:
            d.procedimento = denominacao + (f" - {codigo_alt}" if codigo_alt else "") + \
                (f" (revisão {revisao})" if revisao else "") + "."

        # Aba Registro: temperatura, padrão utilizado e incerteza
        valor, local = reg.ao_lado("Temperatura ambiente:")
        d.temperatura_c = s.numero(valor, "Temperatura ambiente", local)
        valor, local = reg.ao_lado("Padrão utilizado:")
        codigo = s.numero(valor, "Padrão utilizado", local)
        d.padrao_codigo = int(codigo) if codigo is not None and codigo == codigo.to_integral() \
            else (-1 if codigo is not None else None)
        posicao = reg.localizar("Incerteza de medição:")
        if posicao:
            linha, coluna = posicao
            d.incerteza_mm = s.numero(reg.valor(linha, coluna + 1), "Incerteza expandida (U)",
                                      reg.local(linha, coluna + 1))
            for col, valor in sorted(reg.linha(linha).items()):
                if isinstance(valor, str) and chave_rotulo(valor).endswith("k ="):
                    d.fator_k = s.numero(reg.valor(linha, col + 1), "Fator de abrangência (k)",
                                         reg.local(linha, col + 1))
                    break

        # Aba Importação: hora malformada (AV01, 3.1) e resultados
        valor, local = imp.ao_lado("Time:")
        if valor is not None:
            s.registrar(local, "Hora do programa da MMC", valor, "timestamp da importação",
                        "Hora exportada descartada e substituída pelo horário de importação "
                        "do sistema (AV01, 3.1)")
        d.pontos = self._pontos_importacao(imp, d)
        if not d.pontos:
            d.pontos = self._pontos_registro(reg, d)
            d.fonte_valores = "Registro"

        criterios = self._aba_opcional("Critérios", d)
        if criterios:
            valor, local = criterios.ao_lado("Periodicidade das demais", prefixo=True)
            if valor is None:
                valor, local = criterios.ao_lado("Periodicidade da primeira", prefixo=True)
            periodicidade = s.numero(valor, "Periodicidade (meses)", local)
            if periodicidade is not None and 1 <= periodicidade <= 60:
                d.periodicidade_meses = int(periodicidade)
            else:
                d.avisos.append("Periodicidade de calibração não informada; adotados 12 meses.")
        protocolo = self._aba_opcional("Protocolo", d)
        if protocolo:
            d.signatarios = self._signatarios(protocolo)
        padroes = self._aba_opcional("Padrões", d)
        if padroes and d.padrao_codigo in (1, 3):
            d.padrao = self._padrao_mmc(padroes)
        return d

    def _pontos_importacao(self, imp: Aba, d: DadosEnsaio) -> list[PontoMedido]:
        posicao = imp.localizar("DIMENSION")
        if posicao is None:
            return []
        linha_cab, coluna_nome = posicao
        cab = imp.cabecalho(linha_cab)
        colunas = {"nominal": cab.get("nominal"), "tol_sup": cab.get("+tol"),
                   "tol_inf": cab.get("-tol"), "m1": cab.get("meas 1"), "m2": cab.get("meas 2")}
        faltando = [nome for nome, chave in (("NOMINAL", "nominal"), ("+TOL", "tol_sup"),
                                             ("-TOL", "tol_inf"), ("MEAS 1", "m1"))
                    if colunas[chave] is None]
        if faltando:
            raise ErroFormatoPlanilha(f"A aba Importação não tem as colunas: {', '.join(faltando)}.")
        return self._ler_tabela(imp, linha_cab, coluna_nome, colunas, "importacao", d)

    def _pontos_registro(self, reg: Aba, d: DadosEnsaio) -> list[PontoMedido]:
        posicao = reg.localizar("Parâmetro avaliado")
        if posicao is None:
            return []
        linha_cab, coluna_nome = posicao
        cab = reg.cabecalho(linha_cab)
        colunas = {"nominal": cab.get("valor nominal"), "tol_sup": cab.get("tol. +"),
                   "tol_inf": cab.get("tol. -"), "m1": cab.get("medida 1"),
                   "m2": cab.get("medida 2")}
        return self._ler_tabela(reg, linha_cab, coluna_nome, colunas, "registro", d)

    def _ler_tabela(self, aba: Aba, linha_cab: int, coluna_nome: int,
                    colunas: dict[str, Optional[int]], fonte: str,
                    d: DadosEnsaio) -> list[PontoMedido]:
        pontos: list[PontoMedido] = []
        for linha in range(linha_cab + 1, aba.ultima_linha + 1):
            if _linha_vazia(aba.valor(linha, coluna_nome)):
                continue
            try:
                ponto = _criar_ponto(self._s, aba, linha, coluna_nome, colunas, fonte)
            except ErroValidacao as erro:
                d.pendencias.append(f"Linha {linha} da aba {aba.nome}: {erro}")
                continue
            if any(p.parametro == ponto.parametro for p in pontos):
                d.avisos.append(f"{ponto.parametro} repetido na aba {aba.nome} "
                                f"({ponto.local}); mantida a primeira ocorrência.")
                continue
            pontos.append(ponto)
        return pontos

    def _signatarios(self, protocolo: Aba) -> list[tuple[str, str]]:
        """Na aba Protocolo o cargo "Signatário Autorizado" fica logo abaixo do nome."""
        encontrados: list[tuple[str, str]] = []
        linha_inicio = 1
        while True:
            posicao = protocolo.localizar("Signatário Autorizado", a_partir_da_linha=linha_inicio)
            if posicao is None:
                break
            linha, coluna = posicao
            nome = self._s.texto(protocolo.valor(linha - 1, coluna), "Signatário",
                                 protocolo.local(linha - 1, coluna), tamanho=100)
            if nome:
                encontrados.append((nome, "Signatário Autorizado"))
            linha_inicio = linha + 1
        return encontrados

    def _padrao_mmc(self, aba: Aba) -> Optional[PadraoCalibracao]:
        s = self._s
        posicao = aba.localizar("Ordem")
        if posicao is None:
            return None
        linha_cab, _ = posicao
        cab = aba.cabecalho(linha_cab)
        linha = linha_cab + 1
        col_padrao = cab.get("padrao", 2)
        codigo = s.texto(aba.valor(linha, col_padrao), "Código do padrão", aba.local(linha, col_padrao))
        descricao = s.texto(aba.valor(linha, col_padrao + 1), "Descrição do padrão",
                            aba.local(linha, col_padrao + 1)) or "Padrão"
        padrao = PadraoCalibracao(codigo=codigo or "-", descricao=descricao)
        for chave, atributo in (("modelo", "modelo"), ("fabricante", "fabricante"),
                                ("nr serie", "numero_serie")):
            if chave in cab:
                setattr(padrao, atributo, s.texto(aba.valor(linha, cab[chave]), f"Padrão - {chave}",
                                                  aba.local(linha, cab[chave])))
        if "valor nominal" in cab:
            bruto = aba.valor(linha, cab["valor nominal"])
            local = aba.local(linha, cab["valor nominal"])
            achado = re.fullmatch(r"\s*([\d.,]+)\s*x\s*([\d.,]+)\s*x\s*([\d.,]+)\s*",
                                  texto_da_celula(bruto) or "")
            if achado:
                padrao.cursos_mm = tuple(Decimal(v.replace(",", ".")) for v in achado.groups())
                s.registrar(local, "Valor nominal do padrão", bruto,
                            "curso X={} | Y={} | Z={} mm".format(*achado.groups()),
                            "Texto composto separado em três campos numéricos (AV01, 3.1)")
        posicao = aba.localizar("Últ.calib.", a_partir_da_linha=linha)
        if posicao:
            linha_cal = posicao[0]
            cab_cal = aba.cabecalho(linha_cal)
            valores = linha_cal + 1

            def celula(chave: str) -> tuple[Any, str]:
                coluna = cab_cal.get(chave)
                if coluna is None:
                    return None, f"{aba.nome} (coluna '{chave}' não encontrada)"
                return aba.valor(valores, coluna), aba.local(valores, coluna)

            valor, local = celula("ult.calib.")
            padrao.ultima_calibracao = s.data(valor, "Última calibração do padrão", local)
            valor, local = celula("prox.calib.")
            padrao.proxima_calibracao = s.data(valor, "Próxima calibração do padrão", local)
            valor, local = celula("certificado")
            padrao.certificado = s.texto(valor, "Certificado do padrão", local)
            valor, local = celula("executante")
            padrao.executante = s.texto(valor, "Executante da calibração do padrão", local)
            valor, local = celula("resolucao")
            padrao.resolucao_mm = s.numero(valor, "Resolução do padrão", local)
        return padrao


class ExtratorExportMMC:
    """Extrai o export bruto do Calypso: cabeçalho e as duas passagens de medição,
    que na aba Report aparecem uma embaixo da outra sem coluna de identificação."""

    def __init__(self, leitor: LeitorXlsx, saneador: Saneador) -> None:
        self._leitor = leitor
        self._s = saneador

    def extrair(self) -> ExportMMC:
        s = self._s
        s.arquivo = self._leitor.caminho.name
        report = self._leitor.aba("Report")
        export = ExportMMC(arquivo=str(self._leitor.caminho))
        valor, local = report.abaixo("Measurement Plan")
        export.plano = s.texto(valor, "Plano de medição", local)
        if export.plano:
            achado = re.match(r"[A-Za-z0-9.\-]+", export.plano)
            export.tag = achado.group().upper() if achado else None
            if export.tag and export.tag != export.plano:
                s.registrar(local, "TAG do plano de medição", export.plano, export.tag,
                            "TAG extraída do nome do plano (sufixo após '_' descartado)")
        valor, local = report.abaixo("Date")
        export.data = s.data(valor, "Data do Report", local)
        valor, local = report.abaixo("Metrologista")
        export.metrologista = s.texto(valor, "Metrologista (Report)", local, tamanho=100)
        valor, local = report.abaixo("MMC")
        export.codigo_mmc = s.texto(valor, "Código da MMC", local)
        valor, local = report.abaixo("Fornecedor")
        export.fornecedor = s.texto(valor, "Fornecedor", local)

        posicao = report.localizar("Characteristic")
        if posicao is None:
            raise ErroFormatoPlanilha("A aba Report não tem a coluna 'Characteristic'.")
        linha_cab, coluna_nome = posicao
        cab = report.cabecalho(linha_cab)
        colunas = {"nominal": cab.get("nominal"), "tol_sup": cab.get("upper tol"),
                   "tol_inf": cab.get("lower tol"), "m1": cab.get("actual"), "m2": None}
        if None in (colunas["nominal"], colunas["tol_sup"], colunas["tol_inf"], colunas["m1"]):
            raise ErroFormatoPlanilha("A aba Report precisa das colunas Actual, Nominal, "
                                      "Upper Tol e Lower Tol.")
        coluna_desvio = cab.get("deviation")
        passagens: dict[str, list[PontoMedido]] = {}
        ordem: list[str] = []
        for linha in range(linha_cab + 1, report.ultima_linha + 1):
            nome = report.valor(linha, coluna_nome)
            if _linha_vazia(nome) or chave_rotulo(nome) == "characteristic":
                continue
            ponto = _criar_ponto(s, report, linha, coluna_nome, colunas, "report")
            if coluna_desvio:
                desvio = s.numero(report.valor(linha, coluna_desvio), "Deviation",
                                  report.local(linha, coluna_desvio))
                calculado = ponto.medida_1 - ponto.valor_nominal
                if desvio is not None and abs(desvio - calculado) > Decimal("1E-9"):
                    s.registrar(report.local(linha, coluna_desvio), f"Deviation de {ponto.parametro}",
                                desvio, formatar_decimal(calculado),
                                "Deviation do Report não confere com Actual - Nominal; o sistema "
                                "recalcula o erro a partir dos valores medidos")
                    export.avisos.append(
                        f"{ponto.parametro} ({report.local(linha, coluna_desvio)}): o Deviation "
                        f"exportado ({numero_br(desvio)}) difere de Actual - Nominal "
                        f"({numero_br(calculado)}); usado o valor recalculado.")
            if ponto.parametro not in passagens:
                passagens[ponto.parametro] = []
                ordem.append(ponto.parametro)
            passagens[ponto.parametro].append(ponto)

        for parametro in ordem:
            leituras = passagens[parametro]
            primeira = leituras[0]
            if len(leituras) > 2:
                export.avisos.append(f"{parametro}: {len(leituras)} passagens no Report; "
                                     "usadas as duas primeiras.")
            segunda = leituras[1] if len(leituras) > 1 else None
            if segunda is None:
                export.avisos.append(f"{parametro}: só há uma passagem de medição no Report.")
            elif (segunda.valor_nominal, segunda.tolerancia_inferior, segunda.tolerancia_superior) != \
                    (primeira.valor_nominal, primeira.tolerancia_inferior, primeira.tolerancia_superior):
                export.avisos.append(f"{parametro}: nominal ou tolerância diferentes entre as "
                                     "passagens; mantidos os da 1ª passagem.")
            primeira.medida_2 = segunda.medida_1 if segunda else None
            if segunda:
                primeira.local = f"{primeira.local} e {segunda.local}"
                primeira.locais["medida_2"] = segunda.locais["medida_1"]
            export.pontos.append(primeira)

        if self._leitor.tem_aba("BANCO DE DADOS"):
            banco = self._leitor.aba("BANCO DE DADOS")
            for linha in range(1, banco.ultima_linha + 1):
                for coluna, valor in sorted(banco.linha(linha).items()):
                    if isinstance(valor, str) and re.search(r"[A-Za-zÀ-ÿ]{3,} [A-Za-zÀ-ÿ]", valor):
                        nome = s.texto(valor, "Metrologista (BANCO DE DADOS)",
                                       banco.local(linha, coluna), tamanho=100)
                        if nome:
                            export.metrologistas_cadastro.append(nome)
                        break
        return export


def consolidar(dados: DadosEnsaio, export: Optional[ExportMMC], s: Saneador) -> None:
    """Une planilha de registro e export da MMC pela regra de prioridade de fonte
    da AV01 (Report > Importação > Registro), registrando cada substituição."""
    if export is None:
        dados.avisos.append("Export da MMC não informado: valores lidos da aba "
                            f"{dados.fonte_valores} (digitação manual).")
        return
    dados.arquivo_mmc = export.arquivo
    s.arquivo = Path(export.arquivo).name
    if export.tag and dados.tag and export.tag != dados.tag.upper():
        raise ErroRegraNegocio(f"O export da MMC é do instrumento {export.tag}, mas a planilha "
                               f"de registro é do {dados.tag}. Selecione os arquivos do mesmo "
                               "instrumento.")
    if export.metrologista and dados.tecnico_nome:
        if mesmo_nome(export.metrologista, dados.tecnico_nome):
            if export.metrologista != dados.tecnico_nome:
                s.registrar("Report", "Metrologista", export.metrologista, dados.tecnico_nome,
                            "Nome do metrologista reconciliado com o técnico executante "
                            "(mesma pessoa; mantido o nome completo com matrícula)")
        else:
            dados.avisos.append(f"O metrologista do Report ({export.metrologista}) é diferente "
                                f"do técnico executante ({dados.tecnico_nome}); mantido o "
                                "técnico da planilha de registro.")
    if export.data and dados.data_medicao and export.data != dados.data_medicao:
        dados.avisos.append(f"A data do Report ({data_br(export.data)}) é diferente da data da "
                            f"calibração registrada ({data_br(dados.data_medicao)}); mantida a "
                            "data da calibração.")
    dados.avisos.extend(export.avisos)

    da_planilha = {p.parametro: p for p in dados.pontos}
    consolidados: list[PontoMedido] = []
    for ponto in export.pontos:
        anterior = da_planilha.pop(ponto.parametro, None)
        if anterior is None:
            dados.avisos.append(f"{ponto.parametro} está no Report mas não na aba "
                                f"{dados.fonte_valores}; incluído a partir do Report.")
        else:
            for atributo, rotulo in (("valor_nominal", "Valor nominal"),
                                     ("tolerancia_superior", "Tolerância superior"),
                                     ("tolerancia_inferior", "Tolerância inferior"),
                                     ("medida_1", "Medida 1"), ("medida_2", "Medida 2")):
                valor_planilha = getattr(anterior, atributo)
                valor_report = getattr(ponto, atributo)
                if valor_planilha != valor_report:
                    s.registrar(anterior.locais.get(atributo, anterior.local),
                                f"{rotulo} de {ponto.parametro}",
                                formatar_decimal(valor_planilha), formatar_decimal(valor_report),
                                f"Valor da aba {dados.fonte_valores} substituído pelo Report da "
                                "MMC (prioridade Report > Importação > Registro, AV01 3.1)")
        consolidados.append(ponto)
    for restante in da_planilha.values():
        dados.avisos.append(f"{restante.parametro} não está no Report; mantido o valor da aba "
                            f"{dados.fonte_valores}.")
        consolidados.append(restante)
    dados.pontos = consolidados
    dados.fonte_valores = "Report da MMC (Calypso)"


def verificar_regras(dados: DadosEnsaio) -> None:
    """Regras que bloqueiam o registro do ensaio (AV01): completude mínima (RN12),
    domínio do padrão, vigência do padrão (RN03), temperatura do ensaio e
    repetitividade entre as passagens (RN07)."""
    obrigatorios = (("TAG do instrumento", dados.tag), ("Descritivo do instrumento", dados.descricao),
                    ("Resolução do instrumento", dados.resolucao),
                    ("Cliente solicitante", dados.solicitante),
                    ("Data da calibração", dados.data_medicao),
                    ("Técnico executante", dados.tecnico_nome),
                    ("Matrícula do técnico", dados.tecnico_matricula),
                    ("Temperatura ambiente", dados.temperatura_c))
    for nome, valor in obrigatorios:
        if valor is None:
            dados.pendencias.append(f"RN12: campo obrigatório pendente de preenchimento: {nome}.")
    if not dados.pontos:
        dados.pendencias.append("Nenhum resultado de medição encontrado nas planilhas.")
    if dados.padrao_codigo not in DOMINIO_PADRAO:
        dados.pendencias.append("Padrão utilizado fora do domínio {1, 2, 3, 4} na aba Registro: "
                                "registro inconsistente, corrigir antes da emissão (AV01, 3.1).")
    if dados.temperatura_c is not None and not (
            nucleo.Medicao.TEMPERATURA_MIN <= dados.temperatura_c <= nucleo.Medicao.TEMPERATURA_MAX):
        dados.pendencias.append(f"Temperatura ambiente {numero_br(dados.temperatura_c)} °C fora da "
                                "faixa de ensaio (15 a 30 °C).")
    if dados.data_medicao and dados.data_medicao > date.today():
        dados.pendencias.append("A data da calibração está no futuro.")
    padrao = dados.padrao
    if padrao and padrao.proxima_calibracao and dados.data_medicao and \
            dados.data_medicao > padrao.proxima_calibracao:
        dados.pendencias.append(
            f"RN03: o padrão {padrao.codigo} estava com a calibração vencida em "
            f"{data_br(dados.data_medicao)} (válida até {data_br(padrao.proxima_calibracao)}).")
    elif dados.padrao_codigo in (1, 3) and (padrao is None or padrao.proxima_calibracao is None):
        dados.avisos.append("Rastreabilidade do padrão (aba Padrões) não informada: vigência "
                            "do padrão não verificada (RN03).")
    if padrao and padrao.resolucao_mm:
        limite = FATOR_REPETITIVIDADE * padrao.resolucao_mm
        base = f"10 x resolução do padrão ({numero_br(padrao.resolucao_mm)} mm)"
    elif dados.resolucao:
        limite = FATOR_REPETITIVIDADE * dados.resolucao
        base = f"10 x resolução do instrumento ({numero_br(dados.resolucao)} mm)"
    else:
        limite = None
        base = ""
    if limite is not None:
        for ponto in dados.pontos:
            if ponto.medida_2 is not None and abs(ponto.medida_1 - ponto.medida_2) > limite:
                dados.pendencias.append(
                    f"RN07: {ponto.parametro} com Medida 1 = {numero_br(ponto.medida_1)} e "
                    f"Medida 2 = {numero_br(ponto.medida_2)}; a diferença passa do limite de "
                    f"repetitividade ({numero_br(limite)} mm = {base}). Refazer a medição.")


# =============================================================================
# 5. BANCO DE DADOS E SERVIÇO DE INGESTÃO
# =============================================================================
# As tabelas tecnicos, equipamentos e medicoes são as da AV02/AV03 (criadas pelo
# ConexaoSQLite do 04_classes.py). A AV04 acrescenta, sem refazer o esquema
# (RNF06): signatarios e certificados (entidades do dicionário de dados da AV01),
# log_saneamento (RNF07) e colunas novas em medicoes e equipamentos.
ESQUEMA_AV04 = """
BEGIN;
CREATE TABLE IF NOT EXISTS signatarios (
    id_signatario INTEGER PRIMARY KEY AUTOINCREMENT,
    nome          TEXT    NOT NULL UNIQUE CHECK (length(trim(nome)) >= 3),
    cargo         TEXT    NOT NULL DEFAULT 'Signatário Autorizado',
    ativo         INTEGER NOT NULL DEFAULT 1 CHECK (ativo IN (0, 1)),
    criado_em     TEXT    NOT NULL DEFAULT (datetime('now', 'localtime'))
);

CREATE TABLE IF NOT EXISTS certificados (
    id_certificado     INTEGER PRIMARY KEY AUTOINCREMENT,
    id_equipamento     INTEGER NOT NULL REFERENCES equipamentos (id_equipamento)
                               ON UPDATE CASCADE ON DELETE RESTRICT,
    id_tecnico         INTEGER NOT NULL REFERENCES tecnicos (id_tecnico)
                               ON UPDATE CASCADE ON DELETE RESTRICT,
    id_signatario      INTEGER REFERENCES signatarios (id_signatario)
                               ON UPDATE CASCADE ON DELETE RESTRICT,
    data_medicao       TEXT    NOT NULL CHECK (date(data_medicao) = data_medicao),
    numero             TEXT    UNIQUE,
    ano                INTEGER,
    sequencial         INTEGER,
    status             TEXT    NOT NULL DEFAULT 'RASCUNHO'
                               CHECK (status IN ('RASCUNHO', 'EMITIDO', 'CANCELADO')),
    parecer            TEXT    CHECK (parecer IS NULL OR parecer IN ('APROVADO', 'REPROVADO')),
    solicitante        TEXT    NOT NULL,
    temperatura_c      TEXT    NOT NULL,
    incerteza_mm       TEXT,
    fator_k            TEXT,
    padrao_utilizado   TEXT,
    padrao_validade    TEXT,
    procedimento       TEXT,
    certificado_origem TEXT,
    fonte_valores      TEXT,
    arquivo_planilha   TEXT,
    arquivo_mmc        TEXT,
    avisos             TEXT,
    arquivo_pdf        TEXT,
    importado_em       TEXT    NOT NULL DEFAULT (datetime('now', 'localtime')),
    emitido_em         TEXT,
    UNIQUE (id_equipamento, data_medicao),
    UNIQUE (ano, sequencial)
);

CREATE TABLE IF NOT EXISTS log_saneamento (
    id_log         INTEGER PRIMARY KEY AUTOINCREMENT,
    id_certificado INTEGER NOT NULL REFERENCES certificados (id_certificado)
                           ON UPDATE CASCADE ON DELETE CASCADE,
    arquivo        TEXT NOT NULL,
    local          TEXT NOT NULL,
    campo          TEXT NOT NULL,
    valor_original TEXT,
    valor_tratado  TEXT,
    regra          TEXT NOT NULL,
    registrado_em  TEXT NOT NULL DEFAULT (datetime('now', 'localtime'))
);
CREATE INDEX IF NOT EXISTS idx_log_certificado ON log_saneamento (id_certificado);
COMMIT;
"""

COLUNAS_AV04 = {
    "medicoes": (("medida_1", "TEXT"), ("medida_2", "TEXT"), ("desvio_padrao", "TEXT"),
                 ("fonte_dado", "TEXT")),
    "equipamentos": (("codigo_interno", "TEXT"),),
}


class BancoCalibracao:
    """Abre o banco SQLite com as classes da AV03 e aplica a extensão da AV04."""

    def __init__(self, caminho: str | Path) -> None:
        self.caminho = str(caminho)
        self.db = nucleo.ConexaoSQLite(self.caminho)
        self.tecnicos = nucleo.TecnicoDAO(self.db)
        self.equipamentos = nucleo.EquipamentoDAO(self.db)
        self.medicoes = nucleo.MedicaoDAO(self.db, self.tecnicos, self.equipamentos)
        self.relatorios = nucleo.RelatorioDAO(self.db)
        self.servico = nucleo.ServicoCalibracao(self.db, self.equipamentos, self.medicoes)
        self._preparar()

    def _preparar(self) -> None:
        self.db.criar_esquema()
        conexao = self.db.abrir()
        try:
            conexao.executescript(ESQUEMA_AV04)
            for tabela, colunas in COLUNAS_AV04.items():
                existentes = {linha["name"] for linha in
                              self.db.consultar(f"PRAGMA table_info({tabela})")}
                for nome, tipo in colunas:
                    if nome not in existentes:
                        conexao.execute(f"ALTER TABLE {tabela} ADD COLUMN {nome} {tipo}")
        except Exception as erro:  # sqlite3.Error -> mensagem do domínio
            raise ErroPersistencia(f"Não foi possível preparar o banco '{self.caminho}': {erro}") from erro

    def fechar(self) -> None:
        self.db.fechar()

    # --- signatários (RF04 / RN04) --------------------------------------------
    def garantir_signatario(self, nome: str, cargo: str = "Signatário Autorizado") -> int:
        with self.db.transacao() as conexao:
            for linha in conexao.execute("SELECT id_signatario, nome FROM signatarios"):
                if mesmo_nome(linha["nome"], nome) and len(tokens_nome(linha["nome"])) == len(tokens_nome(nome)):
                    return linha["id_signatario"]
            cursor = conexao.execute("INSERT INTO signatarios (nome, cargo) VALUES (?, ?)",
                                     (nome, cargo))
            return cursor.lastrowid

    def listar_signatarios(self, apenas_ativos: bool = True) -> list[dict[str, Any]]:
        sql = "SELECT * FROM signatarios" + (" WHERE ativo = 1" if apenas_ativos else "") + \
              " ORDER BY nome"
        return [dict(linha) for linha in self.db.consultar(sql)]

    def log_do_certificado(self, id_certificado: int) -> list[RegistroSaneamento]:
        linhas = self.db.consultar(
            "SELECT arquivo, local, campo, valor_original, valor_tratado, regra "
            "FROM log_saneamento WHERE id_certificado = ? ORDER BY id_log", (id_certificado,))
        return [RegistroSaneamento(l["arquivo"], l["local"], l["campo"], l["valor_original"] or "",
                                   l["valor_tratado"] or "", l["regra"]) for l in linhas]


@dataclass
class ResultadoImportacao:
    dados: DadosEnsaio
    id_certificado: Optional[int] = None
    ja_importado: bool = False

    @property
    def bloqueado(self) -> bool:
        return bool(self.dados.pendencias)


class ServicoIngestao:
    """Importa as planilhas, aplica o saneamento e grava o ensaio no SQLite."""

    def __init__(self, banco: BancoCalibracao) -> None:
        self._banco = banco

    @staticmethod
    def analisar(planilha: str | Path, mmc: Optional[str | Path] = None) -> DadosEnsaio:
        """Lê e saneia as planilhas sem gravar nada. Se os dois arquivos forem
        escolhidos nos campos trocados, eles são reconhecidos pelas abas."""
        saneador = Saneador()
        leitores = [LeitorXlsx(planilha)] + ([LeitorXlsx(mmc)] if mmc else [])
        por_tipo: dict[str, LeitorXlsx] = {}
        for leitor in leitores:
            tipo = identificar_tipo(leitor)
            if tipo in por_tipo:
                raise ErroFormatoPlanilha(f"Os dois arquivos são do mesmo tipo ({'export da MMC' if tipo == 'mmc' else 'planilha de registro'}).")
            por_tipo[tipo] = leitor
        if "registro" not in por_tipo:
            raise ErroFormatoPlanilha("Falta a planilha de registro da calibração (abas Registro, "
                                      "Importação e Complemento). O export da MMC sozinho não "
                                      "traz técnico, temperatura e dados do instrumento.")
        dados = ExtratorPlanilhaRegistro(por_tipo["registro"], saneador).extrair()
        export = ExtratorExportMMC(por_tipo["mmc"], saneador).extrair() if "mmc" in por_tipo else None
        consolidar(dados, export, saneador)
        verificar_regras(dados)
        dados.log = saneador.registros
        return dados

    def buscar_ensaio(self, tag: str, data_medicao: date) -> Optional[int]:
        linhas = self._banco.db.consultar(
            "SELECT c.id_certificado FROM certificados c "
            "INNER JOIN equipamentos e ON e.id_equipamento = c.id_equipamento "
            "WHERE e.codigo_tag = ? AND c.data_medicao = ?", (tag.upper(), data_medicao))
        return linhas[0]["id_certificado"] if linhas else None

    def importar(self, planilha: str | Path, mmc: Optional[str | Path] = None) -> ResultadoImportacao:
        dados = self.analisar(planilha, mmc)
        if dados.pendencias:
            return ResultadoImportacao(dados)
        existente = self.buscar_ensaio(dados.tag, dados.data_medicao)
        if existente:
            return ResultadoImportacao(dados, existente, ja_importado=True)
        banco = self._banco
        with banco.db.transacao() as conexao:
            tecnico = self._obter_tecnico(dados)
            equipamento = self._obter_equipamento(dados)
            for nome, cargo in dados.signatarios:
                banco.garantir_signatario(nome, cargo)
            ensaio = nucleo.EnsaioCalibracao(equipamento, tecnico, dados.data_medicao,
                                             dados.temperatura_c)
            for ponto in dados.pontos:
                ensaio.adicionar_ponto(ponto.parametro, ponto.valor_nominal,
                                       ponto.tolerancia_inferior, ponto.tolerancia_superior,
                                       ponto.media, ponto.observacao)
            banco.servico.registrar_ensaio(ensaio)  # RN10, RN06 e RN02 (classes da AV03)
            for medicao, ponto in zip(ensaio.medicoes, dados.pontos):
                conexao.execute(
                    "UPDATE medicoes SET medida_1 = ?, medida_2 = ?, desvio_padrao = ?, "
                    "fonte_dado = ? WHERE id_medicao = ?",
                    (ponto.medida_1, ponto.medida_2, ponto.desvio_padrao, ponto.fonte, medicao.id))
            cursor = conexao.execute(
                "INSERT INTO certificados (id_equipamento, id_tecnico, data_medicao, solicitante, "
                "temperatura_c, incerteza_mm, fator_k, padrao_utilizado, padrao_validade, "
                "procedimento, certificado_origem, fonte_valores, arquivo_planilha, arquivo_mmc, "
                "avisos) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                (equipamento.id, tecnico.id, dados.data_medicao, dados.solicitante,
                 dados.temperatura_c, dados.incerteza_mm, dados.fator_k, dados.padrao_descricao,
                 dados.padrao.proxima_calibracao if dados.padrao else None, dados.procedimento,
                 dados.certificado_origem, dados.fonte_valores, Path(dados.arquivo_planilha).name,
                 Path(dados.arquivo_mmc).name if dados.arquivo_mmc else None,
                 "\n".join(dados.avisos) or None))
            id_certificado = cursor.lastrowid
            conexao.executemany(
                "INSERT INTO log_saneamento (id_certificado, arquivo, local, campo, valor_original, "
                "valor_tratado, regra) VALUES (?, ?, ?, ?, ?, ?, ?)",
                [(id_certificado, r.arquivo, r.local, r.campo, r.original, r.tratado, r.regra)
                 for r in dados.log])
        return ResultadoImportacao(dados, id_certificado)

    def _obter_tecnico(self, dados: DadosEnsaio) -> Any:
        tecnicos = self._banco.tecnicos
        existente = tecnicos.buscar_por_matricula(dados.tecnico_matricula)
        if existente:
            if not mesmo_nome(existente.nome, dados.tecnico_nome):
                raise ErroRegraNegocio(f"A matrícula {dados.tecnico_matricula} já pertence a "
                                       f"{existente.nome}, mas a planilha informa "
                                       f"{dados.tecnico_nome}.")
            return existente
        tecnico = nucleo.Tecnico(dados.tecnico_matricula, dados.tecnico_nome,
                                 f"Metrologia {dados.setor_laboratorio}" if dados.setor_laboratorio
                                 else "Metrologia")
        tecnicos.inserir(tecnico)
        return tecnico

    def _obter_equipamento(self, dados: DadosEnsaio) -> Any:
        equipamentos = self._banco.equipamentos
        existente = equipamentos.buscar_por_tag(dados.tag)
        if existente:
            return existente
        equipamento = nucleo.Equipamento(
            dados.tag, dados.descricao, dados.fabricante or "Não consta", dados.resolucao,
            dados.solicitante, dados.periodicidade_meses, dados.modelo, dados.numero_serie,
            dados.unidade)
        equipamentos.inserir(equipamento)
        if dados.codigo_interno:
            self._banco.db.executar("UPDATE equipamentos SET codigo_interno = ? "
                                    "WHERE id_equipamento = ?", (dados.codigo_interno, equipamento.id))
        return equipamento


# =============================================================================
# 6. MOTOR DE EMISSÃO DE CERTIFICADOS (CONSULTA COM JOIN)
# =============================================================================
@dataclass
class CertificadoCalibracao:
    """Certificado montado a partir do banco: cabeçalho, resultados e parecer."""

    cabecalho: dict[str, Any]
    resultados: list[dict[str, Any]]
    parecer: Optional[str]
    pontos: int
    reprovados: int

    def __getattr__(self, nome: str) -> Any:
        try:
            return self.__dict__["cabecalho"][nome]
        except KeyError:
            raise AttributeError(nome) from None

    @property
    def aprovados(self) -> int:
        return self.pontos - self.reprovados

    @property
    def parametros_reprovados(self) -> list[str]:
        return [r["parametro"] for r in self.resultados if r["status"] == "REPROVADO"]

    @property
    def proxima_calibracao(self) -> Optional[date]:
        if self.parecer != "APROVADO":
            return None
        return nucleo.somar_meses(date.fromisoformat(self.cabecalho["data_medicao"]),
                                  int(self.cabecalho["periodicidade_meses"]))

    def pontos_na_zona_de_incerteza(self) -> list[str]:
        """Parâmetros aprovados pela soma algébrica (RN05) cujo intervalo
        valor obtido ± U encosta num limite. É a verificação que a planilha da
        Schulz faz nas colunas auxiliares tol+/tol-; aqui ela vira observação."""
        incerteza = self.cabecalho.get("incerteza_mm")
        if not incerteza:
            return []
        u = Decimal(incerteza)
        atencao = []
        for r in self.resultados:
            if r["status"] != "APROVADO":
                continue
            obtido = Decimal(r["valor_obtido"])
            inferior = Decimal(r["valor_nominal"]) + Decimal(r["tolerancia_inferior"])
            superior = Decimal(r["valor_nominal"]) + Decimal(r["tolerancia_superior"])
            if obtido + u > superior or obtido - u < inferior:
                atencao.append(r["parametro"])
        return atencao


class MotorCertificados:
    """Consulta relacional (JOIN) que monta o certificado e emite o PDF."""

    SQL_CABECALHO = """
        SELECT c.id_certificado, c.numero, c.status, c.parecer AS parecer_gravado,
               c.data_medicao, c.solicitante, c.temperatura_c, c.incerteza_mm, c.fator_k,
               c.padrao_utilizado, c.padrao_validade, c.procedimento, c.certificado_origem,
               c.fonte_valores, c.arquivo_planilha, c.arquivo_mmc, c.avisos, c.arquivo_pdf,
               c.importado_em, c.emitido_em,
               e.id_equipamento, e.codigo_tag, e.codigo_interno, e.descricao, e.fabricante,
               e.modelo, e.numero_serie, e.resolucao, e.unidade, e.departamento,
               e.periodicidade_meses, e.data_ultima_calibracao,
               t.id_tecnico, t.nome AS tecnico, t.matricula, t.perfil AS perfil_tecnico,
               s.id_signatario, s.nome AS signatario, s.cargo AS cargo_signatario,
               s.ativo AS signatario_ativo
          FROM certificados c
         INNER JOIN equipamentos e ON e.id_equipamento = c.id_equipamento
         INNER JOIN tecnicos     t ON t.id_tecnico     = c.id_tecnico
          LEFT JOIN signatarios  s ON s.id_signatario  = c.id_signatario
         WHERE c.id_certificado = ?"""

    SQL_RESULTADOS = """
        SELECT m.id_medicao, m.parametro, m.valor_nominal, m.tolerancia_inferior,
               m.tolerancia_superior, m.medida_1, m.medida_2, m.valor_obtido,
               m.desvio_padrao, m.erro, m.status, m.fonte_dado
          FROM certificados c
         INNER JOIN medicoes m ON m.id_equipamento = c.id_equipamento
                              AND m.data_medicao   = c.data_medicao
         WHERE c.id_certificado = ?
         ORDER BY m.id_medicao"""

    SQL_PARECER = """
        SELECT COUNT(m.id_medicao)                         AS pontos,
               COALESCE(SUM(m.status = 'REPROVADO'), 0)    AS reprovados,
               CASE WHEN COUNT(m.id_medicao) = 0 THEN NULL
                    WHEN SUM(m.status = 'REPROVADO') > 0 THEN 'REPROVADO'
                    ELSE 'APROVADO' END                    AS parecer
          FROM certificados c
          LEFT JOIN medicoes m ON m.id_equipamento = c.id_equipamento
                              AND m.data_medicao   = c.data_medicao
         WHERE c.id_certificado = ?"""

    SQL_HISTORICO = """
        SELECT c.id_certificado, c.numero, c.status, c.data_medicao, c.emitido_em,
               c.arquivo_pdf, c.solicitante, e.codigo_tag, e.descricao, t.nome AS tecnico,
               COUNT(m.id_medicao)                      AS pontos,
               COALESCE(SUM(m.status = 'REPROVADO'), 0) AS reprovados,
               CASE WHEN SUM(m.status = 'REPROVADO') > 0 THEN 'REPROVADO'
                    ELSE 'APROVADO' END                 AS parecer
          FROM certificados c
         INNER JOIN equipamentos e ON e.id_equipamento = c.id_equipamento
         INNER JOIN tecnicos     t ON t.id_tecnico     = c.id_tecnico
          LEFT JOIN medicoes     m ON m.id_equipamento = c.id_equipamento
                                  AND m.data_medicao   = c.data_medicao
         GROUP BY c.id_certificado
         ORDER BY c.data_medicao DESC, c.id_certificado DESC"""

    SQL_ESTATISTICAS = """
        SELECT COUNT(*)                                            AS ensaios,
               COALESCE(SUM(status = 'EMITIDO'), 0)                AS emitidos,
               COALESCE(SUM(status = 'EMITIDO' AND parecer = 'APROVADO'), 0)  AS aprovados,
               COALESCE(SUM(status = 'EMITIDO' AND parecer = 'REPROVADO'), 0) AS reprovados
          FROM certificados"""

    def __init__(self, banco: BancoCalibracao) -> None:
        self._banco = banco
        self._db = banco.db

    def consultar(self, id_certificado: int) -> CertificadoCalibracao:
        linhas = self._db.consultar(self.SQL_CABECALHO, (id_certificado,))
        if not linhas:
            raise nucleo.ErroRegistroNaoEncontrado(f"Ensaio {id_certificado} não encontrado.")
        parecer = self._db.consultar(self.SQL_PARECER, (id_certificado,))[0]
        resultados = [dict(l) for l in self._db.consultar(self.SQL_RESULTADOS, (id_certificado,))]
        return CertificadoCalibracao(dict(linhas[0]), resultados, parecer["parecer"],
                                     parecer["pontos"], parecer["reprovados"])

    def historico(self) -> list[dict[str, Any]]:
        return [dict(l) for l in self._db.consultar(self.SQL_HISTORICO)]

    def estatisticas(self) -> dict[str, int]:
        return dict(self._db.consultar(self.SQL_ESTATISTICAS)[0])

    def pendencias_emissao(self, certificado: CertificadoCalibracao,
                           id_signatario: Optional[int]) -> list[str]:
        """Regra de completude mínima (RN12/RF13) e signatário ativo (RN04)."""
        pendencias = []
        c = certificado.cabecalho
        if c["status"] == "CANCELADO":
            pendencias.append("o ensaio está cancelado (RN09)")
        if certificado.pontos == 0:
            pendencias.append("não há resultados de medição")
        for rotulo, chave in (("TAG", "codigo_tag"), ("descritivo", "descricao"),
                              ("data da calibração", "data_medicao"), ("técnico", "tecnico"),
                              ("matrícula", "matricula"), ("temperatura", "temperatura_c")):
            if not c.get(chave):
                pendencias.append(f"{rotulo} não informado")
        if c["numero"] is None:
            if id_signatario is None:
                pendencias.append("selecione o signatário autorizado (RN04)")
            else:
                linha = self._db.consultar("SELECT ativo FROM signatarios WHERE id_signatario = ?",
                                           (id_signatario,))
                if not linha:
                    pendencias.append("signatário não cadastrado (RN04)")
                elif not linha[0]["ativo"]:
                    pendencias.append("o signatário selecionado está inativo (RN04)")
        return pendencias

    def _proximo_sequencial(self, ano: int) -> int:
        """RN08: sequência anual NNNNN/AAAA, nunca reutilizada. Começa depois do maior
        número já gravado no banco ou já usado nas planilhas (ex.: 00091/2026)."""
        maior = self._db.consultar("SELECT COALESCE(MAX(sequencial), 0) FROM certificados "
                                   "WHERE ano = ?", (ano,))[0][0]
        for linha in self._db.consultar("SELECT certificado_origem FROM certificados "
                                        "WHERE certificado_origem IS NOT NULL"):
            achado = re.fullmatch(r"\s*(\d{1,6})\s*/\s*(\d{4})\s*", linha[0] or "")
            if achado and int(achado.group(2)) == ano:
                maior = max(maior, int(achado.group(1)))
        return maior + 1

    def emitir(self, id_certificado: int, id_signatario: Optional[int], pasta_saida: str | Path,
               hoje: Optional[date] = None) -> tuple[CertificadoCalibracao, Path]:
        """Numera (RN08), grava o parecer e gera o PDF. Se o ensaio já tiver número,
        o certificado é reimpresso com o mesmo número e signatário (RF14)."""
        certificado = self.consultar(id_certificado)
        pendencias = self.pendencias_emissao(certificado, id_signatario)
        if pendencias:
            raise ErroRegraNegocio("Emissão bloqueada (RN12): " + "; ".join(pendencias) + ".")
        pasta = Path(pasta_saida)
        pasta.mkdir(parents=True, exist_ok=True)
        hoje = hoje or date.today()
        with self._db.transacao() as conexao:
            if certificado.numero:
                numero = certificado.numero
                id_signatario = certificado.id_signatario
            else:
                ano = hoje.year
                sequencial = self._proximo_sequencial(ano)
                numero = f"{sequencial:05d}/{ano}"
                conexao.execute("UPDATE certificados SET numero = ?, ano = ?, sequencial = ?, "
                                "emitido_em = ? WHERE id_certificado = ?",
                                (numero, ano, sequencial,
                                 datetime.now().strftime("%Y-%m-%d %H:%M:%S"), id_certificado))
            arquivo = pasta / (f"Certificado_{numero.replace('/', '-')}_{certificado.codigo_tag}_"
                               f"{certificado.parecer}.pdf")
            conexao.execute("UPDATE certificados SET status = 'EMITIDO', parecer = ?, "
                            "id_signatario = ?, arquivo_pdf = ? WHERE id_certificado = ?",
                            (certificado.parecer, id_signatario, str(arquivo), id_certificado))
            certificado = self.consultar(id_certificado)
            GeradorCertificadoPDF(certificado).salvar(arquivo)
        self._registrar_csv(pasta, certificado)
        return certificado, arquivo

    @staticmethod
    def _registrar_csv(pasta: Path, certificado: CertificadoCalibracao) -> None:
        """Planilha-resumo das emissões (abre no Excel): evidência dos resultados."""
        arquivo = pasta / "historico_emissoes.csv"
        novo = not arquivo.exists()
        try:
            with arquivo.open("a", newline="", encoding="utf-8-sig") as saida:
                escritor = csv.writer(saida, delimiter=";")
                if novo:
                    escritor.writerow(["emitido_em", "certificado", "tag", "descricao", "solicitante",
                                       "data_calibracao", "tecnico", "signatario", "pontos",
                                       "reprovados", "parecer", "arquivo_pdf"])
                escritor.writerow([certificado.emitido_em, certificado.numero, certificado.codigo_tag,
                                   certificado.descricao, certificado.solicitante,
                                   data_br(certificado.data_medicao), certificado.tecnico,
                                   certificado.signatario, certificado.pontos,
                                   certificado.reprovados, certificado.parecer,
                                   Path(certificado.arquivo_pdf).name])
        except OSError:
            pass  # o CSV é só um resumo; a falha não invalida o certificado


# =============================================================================
# 7. GERADOR DE PDF (SEM BIBLIOTECAS EXTERNAS)
# =============================================================================
def _larguras(*grupos: list[int]) -> list[int]:
    tabela = [v for grupo in grupos for v in grupo]
    assert len(tabela) == 95
    return tabela


# Larguras (em milésimos do corpo) das fontes padrão Helvetica, caracteres 32 a 126.
LARGURA_HELVETICA = _larguras(
    [278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278], [556] * 10,
    [278, 278, 584, 584, 584, 556, 1015],
    [667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722,
     667, 611, 722, 667, 944, 667, 667, 611],
    [278, 278, 278, 469, 556, 333],
    [556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333,
     500, 278, 556, 500, 722, 500, 500, 500],
    [334, 260, 334, 584])
LARGURA_HELVETICA_NEGRITO = _larguras(
    [278, 333, 474, 556, 556, 889, 722, 238, 333, 333, 389, 584, 278, 333, 278, 278], [556] * 10,
    [333, 333, 584, 584, 584, 611, 975],
    [722, 722, 722, 722, 667, 611, 778, 722, 278, 556, 722, 611, 833, 722, 778, 667, 778, 722,
     667, 611, 722, 667, 944, 667, 667, 611],
    [333, 278, 333, 584, 556, 333],
    [556, 611, 556, 611, 556, 333, 611, 611, 278, 278, 556, 278, 889, 611, 611, 611, 611, 389,
     556, 333, 611, 556, 778, 556, 556, 500],
    [389, 280, 389, 584])


class DocumentoPDF:
    """Gerador mínimo de PDF 1.4: texto (Helvetica, WinAnsi), linhas e retângulos.
    Coordenadas em pontos, com origem no canto superior esquerdo da página A4."""

    LARGURA = 595.28
    ALTURA = 841.89

    def __init__(self, titulo: str = "") -> None:
        self.titulo = titulo
        self._paginas: list[list[str]] = []
        self.pagina_atual = 0
        self.nova_pagina()

    def nova_pagina(self) -> None:
        self._paginas.append([])
        self.pagina_atual = len(self._paginas) - 1

    @property
    def total_paginas(self) -> int:
        return len(self._paginas)

    @property
    def _ops(self) -> list[str]:
        return self._paginas[self.pagina_atual]

    @staticmethod
    def _cor(rgb: tuple[float, float, float]) -> str:
        return " ".join(f"{c:.3f}" for c in rgb)

    @staticmethod
    def _escapar(texto: str) -> str:
        bruto = texto.encode("cp1252", errors="replace").decode("latin-1")
        return bruto.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")

    @staticmethod
    def largura_texto(texto: str, tamanho: float, negrito: bool = False) -> float:
        tabela = LARGURA_HELVETICA_NEGRITO if negrito else LARGURA_HELVETICA
        total = 0
        for caractere in texto:
            codigo = ord(caractere)
            if not 32 <= codigo <= 126:
                base = unicodedata.normalize("NFKD", caractere)[:1]
                codigo = ord(base) if base and 32 <= ord(base) <= 126 else 0
            total += tabela[codigo - 32] if codigo else 556
        return total * tamanho / 1000

    def texto(self, x: float, y: float, conteudo: str, tamanho: float = 9, negrito: bool = False,
              cor: tuple[float, float, float] = (0, 0, 0), alinhamento: str = "esquerda") -> None:
        largura = self.largura_texto(conteudo, tamanho, negrito)
        if alinhamento == "direita":
            x -= largura
        elif alinhamento == "centro":
            x -= largura / 2
        fonte = "F2" if negrito else "F1"
        self._ops.append(f"BT /{fonte} {tamanho:.2f} Tf {self._cor(cor)} rg "
                         f"{x:.2f} {self.ALTURA - y:.2f} Td ({self._escapar(conteudo)}) Tj ET")

    def linha(self, x1: float, y1: float, x2: float, y2: float, espessura: float = 0.5,
              cor: tuple[float, float, float] = (0, 0, 0)) -> None:
        self._ops.append(f"{espessura:.2f} w {self._cor(cor)} RG {x1:.2f} {self.ALTURA - y1:.2f} m "
                         f"{x2:.2f} {self.ALTURA - y2:.2f} l S")

    def retangulo(self, x: float, y: float, largura: float, altura: float,
                  preenchimento: Optional[tuple[float, float, float]] = None,
                  borda: Optional[tuple[float, float, float]] = None, espessura: float = 0.5) -> None:
        partes = []
        if preenchimento:
            partes.append(f"{self._cor(preenchimento)} rg")
        if borda:
            partes.append(f"{espessura:.2f} w {self._cor(borda)} RG")
        partes.append(f"{x:.2f} {self.ALTURA - y - altura:.2f} {largura:.2f} {altura:.2f} re")
        partes.append("B" if preenchimento and borda else ("f" if preenchimento else "S"))
        self._ops.append(" ".join(partes))

    def quebrar(self, texto: str, largura_maxima: float, tamanho: float,
                negrito: bool = False) -> list[str]:
        linhas, atual = [], ""
        for palavra in texto.split():
            tentativa = f"{atual} {palavra}".strip()
            if self.largura_texto(tentativa, tamanho, negrito) <= largura_maxima or not atual:
                atual = tentativa
            else:
                linhas.append(atual)
                atual = palavra
        if atual:
            linhas.append(atual)
        return linhas

    def bytes_pdf(self) -> bytes:
        objetos: list[bytes] = [b"", b"", b"", b"", b""]  # 1 catálogo, 2 páginas, 3-4 fontes, 5 info
        objetos[2] = b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>"
        objetos[3] = (b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold "
                      b"/Encoding /WinAnsiEncoding >>")
        agora = datetime.now().strftime("%Y%m%d%H%M%S")
        objetos[4] = (f"<< /Title ({self._escapar(self.titulo)}) /Producer ({NOME_APLICACAO} "
                      f"{VERSAO}) /CreationDate (D:{agora}) >>").encode("latin-1")
        paginas = []
        for operacoes in self._paginas:
            conteudo = zlib.compress("\n".join(operacoes).encode("latin-1"))
            objetos.append(b"<< /Length %d /Filter /FlateDecode >>\nstream\n" % len(conteudo)
                           + conteudo + b"\nendstream")
            numero_conteudo = len(objetos)
            objetos.append((f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {self.LARGURA} "
                            f"{self.ALTURA}] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> "
                            f"/Contents {numero_conteudo} 0 R >>").encode("latin-1"))
            paginas.append(len(objetos))
        objetos[0] = b"<< /Type /Catalog /Pages 2 0 R >>"
        objetos[1] = (f"<< /Type /Pages /Kids [{' '.join(f'{p} 0 R' for p in paginas)}] "
                      f"/Count {len(paginas)} >>").encode("latin-1")
        saida = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
        posicoes = []
        for indice, objeto in enumerate(objetos, start=1):
            posicoes.append(len(saida))
            saida += f"{indice} 0 obj\n".encode("latin-1") + objeto + b"\nendobj\n"
        inicio_xref = len(saida)
        saida += f"xref\n0 {len(objetos) + 1}\n0000000000 65535 f \n".encode("latin-1")
        for posicao in posicoes:
            saida += f"{posicao:010d} 00000 n \n".encode("latin-1")
        saida += (f"trailer\n<< /Size {len(objetos) + 1} /Root 1 0 R /Info 5 0 R >>\n"
                  f"startxref\n{inicio_xref}\n%%EOF\n").encode("latin-1")
        return bytes(saida)

    def salvar(self, caminho: str | Path) -> Path:
        caminho = Path(caminho)
        temporario = caminho.with_suffix(".tmp")
        try:
            temporario.write_bytes(self.bytes_pdf())
            os.replace(temporario, caminho)
        except PermissionError:
            temporario.unlink(missing_ok=True)
            raise ErroPersistencia(f"Não foi possível gravar '{caminho.name}'. Se o PDF estiver "
                                   "aberto em outro programa, feche-o e tente de novo.") from None
        return caminho


class GeradorCertificadoPDF:
    """Leiaute do certificado, inspirado na aba Certificado da planilha da Schulz
    (RNF05): identificação, padrão, procedimento, resultados e assinatura."""

    AZUL = (0.122, 0.220, 0.392)
    AZUL_CLARO = (0.902, 0.929, 0.969)
    VERDE = (0.106, 0.478, 0.243)
    VERMELHO = (0.753, 0.106, 0.106)
    CINZA = (0.380, 0.400, 0.440)
    CINZA_LINHA = (0.800, 0.820, 0.850)
    MARGEM = 40.0
    COLUNAS = (("Parâmetro", 100, "esquerda"), ("Nominal", 52, "direita"),
               ("Tol. -", 40, "direita"), ("Tol. +", 40, "direita"),
               ("Medida 1", 57, "direita"), ("Medida 2", 57, "direita"),
               ("Valor obtido", 59, "direita"), ("Erro", 54, "direita"),
               ("Status", 56, "centro"))

    def __init__(self, certificado: CertificadoCalibracao) -> None:
        self.c = certificado
        self.pdf = DocumentoPDF(f"Certificado de Calibração {certificado.numero or ''}")
        self.y = 0.0

    @property
    def largura_util(self) -> float:
        return DocumentoPDF.LARGURA - 2 * self.MARGEM

    def salvar(self, caminho: str | Path) -> Path:
        self._montar()
        return self.pdf.salvar(caminho)

    def _cabecalho_pagina(self, continuacao: bool = False) -> None:
        p, m = self.pdf, self.MARGEM
        p.retangulo(m, 34, self.largura_util, 58, preenchimento=self.AZUL)
        p.texto(m + 14, 58, "SCHULZ S.A.", 17, True, (1, 1, 1))
        p.texto(m + 14, 76, "Laboratório de Metrologia Dimensional", 9, cor=(0.85, 0.89, 0.95))
        p.texto(m + self.largura_util - 14, 57, "CERTIFICADO DE CALIBRAÇÃO", 13, True, (1, 1, 1),
                "direita")
        p.texto(m + self.largura_util - 14, 77, f"Nº {self.c.numero}" +
                (" (continuação)" if continuacao else ""), 11, True, (1, 1, 1), "direita")
        self.y = 112

    def _secao(self, titulo: str) -> None:
        self._garantir_espaco(40)
        p, m = self.pdf, self.MARGEM
        p.texto(m, self.y, titulo, 10, True, self.AZUL)
        p.linha(m, self.y + 4, m + self.largura_util, self.y + 4, 0.8, self.AZUL)
        self.y += 18

    def _garantir_espaco(self, altura: float) -> None:
        if self.y + altura > DocumentoPDF.ALTURA - 70:
            self.pdf.nova_pagina()
            self._cabecalho_pagina(continuacao=True)

    def _paragrafo(self, texto: str, tamanho: float = 8.5, negrito: bool = False,
                   cor: tuple[float, float, float] = (0, 0, 0), recuo: float = 0) -> None:
        for linha in self.pdf.quebrar(texto, self.largura_util - recuo, tamanho, negrito):
            self._garantir_espaco(14)
            self.pdf.texto(self.MARGEM + recuo, self.y, linha, tamanho, negrito, cor)
            self.y += tamanho + 4

    def _pares(self, pares: list[tuple[str, str]], colunas: int = 2, largura_rotulo: float = 92) -> None:
        largura_coluna = (self.largura_util - 180) / colunas if colunas > 1 else self.largura_util
        for indice in range(0, len(pares), colunas):
            self._garantir_espaco(14)
            for deslocamento, (rotulo, valor) in enumerate(pares[indice:indice + colunas]):
                x = self.MARGEM + deslocamento * largura_coluna
                self.pdf.texto(x, self.y, rotulo, 8, True, self.CINZA)
                texto = valor if valor else "-"
                maximo = largura_coluna - largura_rotulo - 8
                if self.pdf.largura_texto(texto, 8.5) > maximo:
                    while self.pdf.largura_texto(texto + "...", 8.5) > maximo and len(texto) > 4:
                        texto = texto[:-1]
                    texto = texto.rstrip() + "..."
                self.pdf.texto(x + largura_rotulo, self.y, texto, 8.5)
            self.y += 14

    def _montar(self) -> None:
        c, p, m = self.c, self.pdf, self.MARGEM
        self._cabecalho_pagina()

        # Quadro do parecer (canto superior direito)
        cor = self.VERDE if c.parecer == "APROVADO" else self.VERMELHO
        largura_quadro = 165
        x_quadro = m + self.largura_util - largura_quadro
        p.retangulo(x_quadro, self.y - 4, largura_quadro, 66, preenchimento=cor)
        p.texto(x_quadro + largura_quadro / 2, self.y + 10, "PARECER DA CALIBRAÇÃO", 7.5, True,
                (1, 1, 1), "centro")
        p.texto(x_quadro + largura_quadro / 2, self.y + 33, c.parecer or "-", 19, True, (1, 1, 1),
                "centro")
        p.texto(x_quadro + largura_quadro / 2, self.y + 50,
                f"{c.aprovados} de {c.pontos} parâmetros conformes", 7.5, False, (1, 1, 1), "centro")

        self._pares([("Emitido em:", data_br(str(c.emitido_em)[:10]) if c.emitido_em else "-"),
                     ("Solicitante:", c.solicitante),
                     ("Calibrado em:", data_br(c.data_medicao)),
                     ("Temperatura:", f"{numero_br(c.temperatura_c)} °C")], colunas=1,
                    largura_rotulo=70)
        self.y = max(self.y, 112 + 70)

        self._secao("1. Descrição do instrumento calibrado")
        self._pares([("Denominação:", c.descricao)], colunas=1, largura_rotulo=72)
        self._pares([("TAG:", c.codigo_tag), ("Código interno:", c.codigo_interno),
                     ("Fabricante:", c.fabricante), ("Solicitante:", c.solicitante),
                     ("Modelo:", c.modelo), ("Nº de série:", c.numero_serie),
                     ("Resolução:", f"{numero_br(c.resolucao)} {c.unidade}"),
                     ("Periodicidade:", f"{c.periodicidade_meses} meses")],
                    colunas=2, largura_rotulo=72)
        self.y += 4

        self._secao("2. Padrão utilizado")
        self._paragrafo(c.padrao_utilizado or "Não informado.")
        self.y += 4

        self._secao("3. Procedimento de calibração")
        if c.procedimento:
            self._paragrafo(f"Nr. do procedimento / revisão: {c.procedimento}")
        self._paragrafo(f"Técnico executante: {c.tecnico} (matrícula {c.matricula}). "
                        f"Valores de medição: {c.fonte_valores}; valor obtido = média das duas "
                        "passagens de medição. Os resultados estão referenciados à temperatura "
                        "de 20 °C.")
        self.y += 4

        self._secao(f"4. Resultados ({c.unidade})")
        self._tabela_resultados()
        self.y += 6
        if c.incerteza_mm:
            k = f"k = {numero_br(c.fator_k)}; " if c.fator_k else ""
            self._paragrafo(f"Incerteza expandida de medição: U = {numero_br(c.incerteza_mm)} "
                            f"{c.unidade} ({k}nível de confiança de aproximadamente 95%).", 8)
        self._paragrafo("Critério de aceitação (soma algébrica, RN05): o parâmetro é APROVADO "
                        "quando o valor obtido está entre nominal + Tol.- e nominal + Tol.+, "
                        "limites incluídos. Basta um parâmetro reprovado para o parecer do "
                        "instrumento ser REPROVADO (RN06).", 8, cor=self.CINZA)
        self.y += 4

        self._secao("5. Parecer e observações")
        if c.parecer == "APROVADO":
            proxima = c.proxima_calibracao
            self._paragrafo(f"Instrumento APROVADO e liberado para uso. Próxima calibração: "
                            f"{data_br(proxima)} (periodicidade de {c.periodicidade_meses} meses, "
                            "RN02).", 8.5, True, self.VERDE)
        else:
            self._paragrafo(f"Instrumento REPROVADO: {c.reprovados} parâmetro(s) fora da "
                            f"tolerância ({', '.join(c.parametros_reprovados)}). O dispositivo "
                            "não deve ser liberado para uso até a tratativa com o departamento "
                            "solicitante (RN06).", 8.5, True, self.VERMELHO)
        atencao = c.pontos_na_zona_de_incerteza()
        if atencao:
            self._paragrafo(f"Atenção: {', '.join(atencao)} aprovado(s), mas a uma distância do "
                            "limite menor que a incerteza de medição.", 8)

        # Assinaturas: no pé da página, ou numa página nova se não couberem
        y_assinatura = max(self.y + 30, DocumentoPDF.ALTURA - 105)
        if y_assinatura + 28 > DocumentoPDF.ALTURA - 45:
            self.pdf.nova_pagina()
            self._cabecalho_pagina(continuacao=True)
            y_assinatura = self.y + 40
        meia = self.largura_util / 2
        for indice, (nome, cargo) in enumerate(((c.tecnico, f"Técnico executante - matr. {c.matricula}"),
                                                (c.signatario or "-", c.cargo_signatario or
                                                 "Signatário Autorizado"))):
            x = m + indice * meia + 20
            p.linha(x, y_assinatura, x + meia - 40, y_assinatura, 0.6, self.CINZA)
            p.texto(x + (meia - 40) / 2, y_assinatura + 12, nome, 8.5, True, alinhamento="centro")
            p.texto(x + (meia - 40) / 2, y_assinatura + 23, cargo, 7.5, cor=self.CINZA,
                    alinhamento="centro")

        total = self.pdf.total_paginas
        for indice in range(total):
            self.pdf.pagina_atual = indice
            rodape = DocumentoPDF.ALTURA - 30
            p.linha(m, rodape - 10, m + self.largura_util, rodape - 10, 0.4, self.CINZA_LINHA)
            p.texto(m, rodape, f"Gerado automaticamente por {NOME_APLICACAO} v{VERSAO} a partir do "
                               "banco SQLite (consulta com JOIN). Numeração sequencial automática "
                               "(RN08).", 6.5, cor=self.CINZA)
            p.texto(m + self.largura_util, rodape, f"Página {indice + 1} de {total}", 6.5,
                    cor=self.CINZA, alinhamento="direita")
        self.pdf.pagina_atual = total - 1

    def _tabela_resultados(self) -> None:
        p, m = self.pdf, self.MARGEM
        altura_linha = 15

        def cabecalho() -> None:
            p.retangulo(m, self.y - 10, self.largura_util, 16, preenchimento=self.AZUL)
            x = m
            for titulo, largura, alinhamento in self.COLUNAS:
                self._celula(x, largura, alinhamento, titulo, 7.5, True, (1, 1, 1))
                x += largura
            self.y += altura_linha + 2

        self._garantir_espaco(60)
        cabecalho()
        for indice, r in enumerate(self.c.resultados):
            if self.y + altura_linha > DocumentoPDF.ALTURA - 80:
                self.pdf.nova_pagina()
                self._cabecalho_pagina(continuacao=True)
                cabecalho()
            if indice % 2:
                p.retangulo(m, self.y - 10, self.largura_util, altura_linha,
                            preenchimento=self.AZUL_CLARO)
            reprovado = r["status"] == "REPROVADO"
            valores = (r["parametro"], numero_br(r["valor_nominal"]),
                       numero_br(r["tolerancia_inferior"]), numero_br(r["tolerancia_superior"]),
                       numero_br(r["medida_1"]), numero_br(r["medida_2"]),
                       numero_br(r["valor_obtido"]), numero_br(r["erro"], sinal=True), r["status"])
            x = m
            for (titulo, largura, alinhamento), valor in zip(self.COLUNAS, valores):
                negrito = titulo == "Status"
                cor = (self.VERMELHO if reprovado else self.VERDE) if titulo == "Status" else (0, 0, 0)
                self._celula(x, largura, alinhamento, valor, 7.3, negrito, cor)
                x += largura
            self.y += altura_linha
        p.linha(m, self.y - 10, m + self.largura_util, self.y - 10, 0.6, self.AZUL)
        self.y += 4

    def _celula(self, x: float, largura: float, alinhamento: str, texto: str, tamanho: float,
                negrito: bool, cor: tuple[float, float, float]) -> None:
        while self.pdf.largura_texto(texto, tamanho, negrito) > largura - 6 and len(texto) > 3:
            texto = texto[:-1]
        if alinhamento == "direita":
            self.pdf.texto(x + largura - 4, self.y, texto, tamanho, negrito, cor, "direita")
        elif alinhamento == "centro":
            self.pdf.texto(x + largura / 2, self.y, texto, tamanho, negrito, cor, "centro")
        else:
            self.pdf.texto(x + 4, self.y, texto, tamanho, negrito, cor)


# =============================================================================
# 8. INTERFACE GRÁFICA (TKINTER)
# =============================================================================
def abrir_no_sistema(caminho: str | Path) -> None:
    """Abre um arquivo ou pasta com o programa padrão do Windows."""
    caminho = str(caminho)
    if hasattr(os, "startfile"):
        os.startfile(caminho)  # noqa: S606 - caminho gerado pela própria aplicação
    else:  # pragma: no cover - fora do Windows (ex.: avaliação em Linux/macOS)
        import subprocess
        subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", caminho])


class JanelaPrincipal:
    """Tela única com três abas: importar e emitir, histórico e log de saneamento."""

    COR_PRIMARIA = "#1F3864"
    COR_FUNDO = "#F4F6FA"
    COR_APROVADO = "#1B7A3E"
    COR_REPROVADO = "#C01B1B"
    COR_BLOQUEADO = "#B26A00"
    COR_NEUTRA = "#6B7280"
    COLUNAS_RESULTADO = (("parametro", "Parâmetro", 170, "w"), ("nominal", "Nominal", 85, "e"),
                         ("tol_inf", "Tol. -", 65, "e"), ("tol_sup", "Tol. +", 65, "e"),
                         ("m1", "Medida 1", 95, "e"), ("m2", "Medida 2", 95, "e"),
                         ("obtido", "Valor obtido", 95, "e"), ("erro", "Erro", 95, "e"),
                         ("status", "Status", 95, "center"))

    def __init__(self, raiz: Any, caminho_banco: str | Path, pasta_saida: str | Path) -> None:
        self.raiz = raiz
        self.banco = BancoCalibracao(caminho_banco)
        self.ingestao = ServicoIngestao(self.banco)
        self.motor = MotorCertificados(self.banco)
        self.pasta_saida = Path(pasta_saida)
        self.id_certificado: Optional[int] = None
        self.ultimo_pdf: Optional[Path] = None
        self.log_atual: list[RegistroSaneamento] = []
        self._signatarios: dict[str, int] = {}

        raiz.title(f"Schulz S.A. - Emissão de Certificados de Calibração (v{VERSAO})")
        raiz.geometry("1200x780")
        raiz.minsize(1040, 680)
        raiz.configure(bg=self.COR_FUNDO)
        raiz.report_callback_exception = self._erro_inesperado
        icone = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent)) / "assets" / "schulz.ico"
        if icone.exists():
            try:
                raiz.iconbitmap(default=str(icone))
            except tk.TclError:
                pass
        self._estilos()
        self._montar()
        self._atualizar_signatarios()
        self._atualizar_historico()

    # --- construção da tela ---------------------------------------------------
    def _estilos(self) -> None:
        estilo = ttk.Style(self.raiz)
        if "vista" in estilo.theme_names():
            estilo.theme_use("vista")
        estilo.configure("TNotebook.Tab", padding=(14, 6), font=("Segoe UI", 10))
        estilo.configure("Treeview", rowheight=24, font=("Segoe UI", 9))
        estilo.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))
        estilo.configure("Titulo.TLabel", font=("Segoe UI", 10, "bold"))
        estilo.configure("Campo.TLabel", font=("Segoe UI", 9), foreground="#4B5563")
        estilo.configure("Valor.TLabel", font=("Segoe UI", 9, "bold"))
        estilo.configure("Acao.TButton", font=("Segoe UI", 10, "bold"), padding=(12, 6))
        estilo.configure("TButton", padding=(8, 4))

    def _montar(self) -> None:
        topo = tk.Frame(self.raiz, bg=self.COR_PRIMARIA, height=64)
        topo.pack(fill="x")
        tk.Label(topo, text="SCHULZ S.A.", bg=self.COR_PRIMARIA, fg="white",
                 font=("Segoe UI", 16, "bold")).pack(side="left", padx=(18, 10), pady=12)
        tk.Label(topo, text="Emissão de Certificados de Calibração  ·  Laboratório de Metrologia "
                            "Dimensional", bg=self.COR_PRIMARIA, fg="#D6DEEB",
                 font=("Segoe UI", 11)).pack(side="left", pady=12)
        tk.Label(topo, text=f"MVP · Projeto Aplicado I · v{VERSAO}", bg=self.COR_PRIMARIA,
                 fg="#9FB0CC", font=("Segoe UI", 9)).pack(side="right", padx=18)

        # A barra de status é empacotada antes do caderno de abas para nunca ser cortada.
        self.status = tk.StringVar(value=f"Banco de dados: {self.banco.caminho}")
        barra = tk.Label(self.raiz, textvariable=self.status, anchor="w", bg="#E5E9F0",
                         fg="#374151", font=("Segoe UI", 9), padx=10, pady=4)
        barra.pack(fill="x", side="bottom")

        self.abas = ttk.Notebook(self.raiz)
        self.abas.pack(fill="both", expand=True, padx=10, pady=(8, 6))
        self.aba_emitir = ttk.Frame(self.abas, padding=10)
        self.aba_historico = ttk.Frame(self.abas, padding=10)
        self.aba_log = ttk.Frame(self.abas, padding=10)
        self.abas.add(self.aba_emitir, text="1. Importar e emitir")
        self.abas.add(self.aba_historico, text="2. Histórico de certificados")
        self.abas.add(self.aba_log, text="3. Log de saneamento")
        self._montar_aba_emitir()
        self._montar_aba_historico()
        self._montar_aba_log()

    def _montar_aba_emitir(self) -> None:
        aba = self.aba_emitir
        entrada = ttk.LabelFrame(aba, text=" Passo 1 · Planilhas de entrada ", padding=10)
        entrada.pack(fill="x")
        self.var_planilha = tk.StringVar()
        self.var_mmc = tk.StringVar()
        for linha, (rotulo, variavel, titulo) in enumerate((
                ("Planilha de registro da calibração (.xlsx) *", self.var_planilha,
                 "Selecione a planilha de registro da calibração"),
                ("Export da MMC / Calypso (.xlsx) - opcional", self.var_mmc,
                 "Selecione o export da MMC (aba Report)"))):
            ttk.Label(entrada, text=rotulo).grid(row=linha, column=0, sticky="w", pady=3)
            ttk.Entry(entrada, textvariable=variavel, width=88).grid(row=linha, column=1, sticky="we",
                                                                     padx=8, pady=3)
            ttk.Button(entrada, text="Procurar...",
                       command=lambda v=variavel, t=titulo: self._procurar(v, t)).grid(
                row=linha, column=2, pady=3)
        entrada.columnconfigure(1, weight=1)
        botoes = ttk.Frame(entrada)
        botoes.grid(row=2, column=0, columnspan=3, sticky="w", pady=(8, 0))
        ttk.Button(botoes, text="Importar e validar", style="Acao.TButton",
                   command=self._importar).pack(side="left")
        ttk.Button(botoes, text="Limpar", command=self._limpar).pack(side="left", padx=8)
        ttk.Label(botoes, text="O sistema saneia os dados (regras da AV01), grava no SQLite e "
                               "calcula o parecer de cada parâmetro.",
                  style="Campo.TLabel").pack(side="left", padx=8)

        # O passo 3 é criado antes do passo 2 (side="bottom") para ficar sempre visível.
        emissao = ttk.LabelFrame(aba, text=" Passo 3 · Emissão do certificado ", padding=10)
        emissao.pack(fill="x", side="bottom", pady=(10, 0))
        ttk.Label(emissao, text="Signatário autorizado:").pack(side="left")
        self.var_signatario = tk.StringVar()
        self.combo_signatario = ttk.Combobox(emissao, textvariable=self.var_signatario,
                                             state="readonly", width=38)
        self.combo_signatario.pack(side="left", padx=8)
        self.botao_emitir = ttk.Button(emissao, text="Emitir certificado (PDF)", style="Acao.TButton",
                                       command=self._emitir, state="disabled")
        self.botao_emitir.pack(side="left", padx=4)
        self.botao_abrir = ttk.Button(emissao, text="Abrir certificado", command=self._abrir_pdf,
                                      state="disabled")
        self.botao_abrir.pack(side="left", padx=4)
        ttk.Button(emissao, text="Abrir pasta de resultados",
                   command=self._abrir_pasta).pack(side="left", padx=4)

        meio = ttk.LabelFrame(aba, text=" Passo 2 · Conferência do ensaio ", padding=10)
        meio.pack(fill="both", expand=True, pady=(10, 0))
        cabecalho = ttk.Frame(meio)
        cabecalho.pack(fill="x")
        dados = ttk.Frame(cabecalho)
        dados.pack(side="left", fill="x", expand=True)
        self.campos: dict[str, tk.StringVar] = {}
        rotulos = (("instrumento", "Instrumento"), ("solicitante", "Solicitante"),
                   ("tecnico", "Técnico executante"), ("data", "Data da calibração"),
                   ("temperatura", "Temperatura"), ("fonte", "Valores lidos de"),
                   ("incerteza", "Incerteza (U)"), ("certificado", "Certificado"))
        for indice, (chave, rotulo) in enumerate(rotulos):
            linha, coluna = divmod(indice, 2)
            ttk.Label(dados, text=f"{rotulo}:", style="Campo.TLabel").grid(
                row=linha, column=coluna * 2, sticky="w", padx=(0, 6), pady=2)
            variavel = tk.StringVar(value="-")
            ttk.Label(dados, textvariable=variavel, style="Valor.TLabel").grid(
                row=linha, column=coluna * 2 + 1, sticky="w", padx=(0, 28), pady=2)
            self.campos[chave] = variavel
        self.quadro_parecer = tk.Frame(cabecalho, bg=self.COR_NEUTRA, width=250, height=92)
        self.quadro_parecer.pack(side="right", padx=(10, 0))
        self.quadro_parecer.pack_propagate(False)
        self.lbl_parecer_titulo = tk.Label(self.quadro_parecer, text="PARECER", bg=self.COR_NEUTRA,
                                           fg="white", font=("Segoe UI", 9, "bold"))
        self.lbl_parecer_titulo.pack(pady=(8, 0))
        self.lbl_parecer = tk.Label(self.quadro_parecer, text="AGUARDANDO", bg=self.COR_NEUTRA,
                                    fg="white", font=("Segoe UI", 20, "bold"))
        self.lbl_parecer.pack()
        self.lbl_parecer_detalhe = tk.Label(self.quadro_parecer, text="importe as planilhas",
                                            bg=self.COR_NEUTRA, fg="white", font=("Segoe UI", 9))
        self.lbl_parecer_detalhe.pack()

        self.mensagens = tk.Text(meio, height=5, wrap="word", font=("Segoe UI", 9), bg="#FFFBEB",
                                 relief="flat", padx=8, pady=6)
        self.mensagens.pack(fill="x", side="bottom", pady=(8, 0))
        self.mensagens.tag_configure("pendencia", foreground=self.COR_REPROVADO)
        self.mensagens.tag_configure("aviso", foreground="#92400E")
        self.mensagens.tag_configure("info", foreground="#1F2937")

        tabela = ttk.Frame(meio)
        tabela.pack(fill="both", expand=True, pady=(10, 0))
        self.tabela = ttk.Treeview(tabela, columns=[c[0] for c in self.COLUNAS_RESULTADO],
                                   show="headings", height=6)
        for chave, titulo, largura, ancora in self.COLUNAS_RESULTADO:
            self.tabela.heading(chave, text=titulo)
            self.tabela.column(chave, width=largura, anchor=ancora, stretch=chave == "parametro")
        self.tabela.tag_configure("APROVADO", foreground=self.COR_APROVADO)
        self.tabela.tag_configure("REPROVADO", foreground=self.COR_REPROVADO)
        rolagem = ttk.Scrollbar(tabela, orient="vertical", command=self.tabela.yview)
        self.tabela.configure(yscrollcommand=rolagem.set)
        self.tabela.pack(side="left", fill="both", expand=True)
        rolagem.pack(side="right", fill="y")

        self._escrever_mensagens([("info", "Selecione a planilha de registro e, se houver, o "
                                           "export da MMC. Depois clique em 'Importar e validar'.")])

    def _montar_aba_historico(self) -> None:
        aba = self.aba_historico
        topo = ttk.Frame(aba)
        topo.pack(fill="x")
        self.var_estatisticas = tk.StringVar()
        ttk.Label(topo, textvariable=self.var_estatisticas, style="Titulo.TLabel").pack(side="left")
        ttk.Button(topo, text="Atualizar", command=self._atualizar_historico).pack(side="right")
        ttk.Button(topo, text="Abrir PDF", command=self._historico_abrir_pdf).pack(side="right", padx=6)
        ttk.Button(topo, text="Ver ensaio na aba 1", command=self._historico_carregar).pack(
            side="right")
        colunas = (("numero", "Certificado", 100), ("status", "Situação", 85),
                   ("parecer", "Parecer", 95), ("tag", "TAG", 90), ("descricao", "Instrumento", 210),
                   ("solicitante", "Solicitante", 120), ("data", "Calibração", 90),
                   ("tecnico", "Técnico", 190), ("pontos", "Pontos", 60),
                   ("reprovados", "Reprovados", 80), ("emitido", "Emitido em", 140))
        quadro = ttk.Frame(aba)
        quadro.pack(fill="both", expand=True, pady=(10, 0))
        self.tabela_historico = ttk.Treeview(quadro, columns=[c[0] for c in colunas],
                                             show="headings")
        for chave, titulo, largura in colunas:
            self.tabela_historico.heading(chave, text=titulo)
            self.tabela_historico.column(chave, width=largura,
                                         anchor="w" if chave in ("descricao", "tecnico", "solicitante") else "center")
        self.tabela_historico.tag_configure("APROVADO", foreground=self.COR_APROVADO)
        self.tabela_historico.tag_configure("REPROVADO", foreground=self.COR_REPROVADO)
        self.tabela_historico.bind("<Double-1>", lambda _evento: self._historico_carregar())
        rolagem = ttk.Scrollbar(quadro, orient="vertical", command=self.tabela_historico.yview)
        self.tabela_historico.configure(yscrollcommand=rolagem.set)
        self.tabela_historico.pack(side="left", fill="both", expand=True)
        rolagem.pack(side="right", fill="y")
        ttk.Label(aba, text="Dê dois cliques num ensaio para conferir os resultados ou emitir "
                            "o certificado de um ensaio ainda em rascunho.",
                  style="Campo.TLabel").pack(anchor="w", pady=(6, 0))

    def _montar_aba_log(self) -> None:
        aba = self.aba_log
        topo = ttk.Frame(aba)
        topo.pack(fill="x")
        self.var_titulo_log = tk.StringVar(value="Nenhuma importação nesta sessão.")
        ttk.Label(topo, textvariable=self.var_titulo_log, style="Titulo.TLabel").pack(side="left")
        ttk.Button(topo, text="Exportar log (.txt)", command=self._exportar_log).pack(side="right")
        colunas = (("arquivo", "Arquivo", 190), ("local", "Célula", 130), ("campo", "Campo", 170),
                   ("original", "Valor original", 150), ("tratado", "Valor tratado", 150),
                   ("regra", "Regra aplicada", 420))
        quadro = ttk.Frame(aba)
        quadro.pack(fill="both", expand=True, pady=(10, 0))
        self.tabela_log = ttk.Treeview(quadro, columns=[c[0] for c in colunas], show="headings")
        for chave, titulo, largura in colunas:
            self.tabela_log.heading(chave, text=titulo)
            self.tabela_log.column(chave, width=largura, anchor="w")
        rolagem = ttk.Scrollbar(quadro, orient="vertical", command=self.tabela_log.yview)
        self.tabela_log.configure(yscrollcommand=rolagem.set)
        self.tabela_log.pack(side="left", fill="both", expand=True)
        rolagem.pack(side="right", fill="y")

    # --- ações ----------------------------------------------------------------
    def _procurar(self, variavel: Any, titulo: str) -> None:
        inicial = pasta_base() / "dados_exemplo"
        caminho = filedialog.askopenfilename(
            title=titulo, initialdir=str(inicial if inicial.is_dir() else pasta_base()),
            filetypes=[("Planilhas do Excel", "*.xlsx *.xlsm"), ("Todos os arquivos", "*.*")])
        if caminho:
            variavel.set(caminho)

    def preencher(self, planilha: Optional[str], mmc: Optional[str], importar: bool) -> None:
        self.var_planilha.set(planilha or "")
        self.var_mmc.set(mmc or "")
        if importar and planilha:
            self.raiz.after(300, self._importar)

    def _limpar(self) -> None:
        self.var_planilha.set("")
        self.var_mmc.set("")
        self.id_certificado = None
        self.ultimo_pdf = None
        self.tabela.delete(*self.tabela.get_children())
        for variavel in self.campos.values():
            variavel.set("-")
        self._parecer("AGUARDANDO", "importe as planilhas", self.COR_NEUTRA)
        self._escrever_mensagens([("info", "Selecione as planilhas e clique em 'Importar e "
                                           "validar'.")])
        self.botao_emitir.configure(state="disabled")
        self.botao_abrir.configure(state="disabled")

    def _importar(self) -> None:
        planilha = self.var_planilha.get().strip().strip('"')
        mmc = self.var_mmc.get().strip().strip('"') or None
        if not planilha:
            messagebox.showwarning("Planilha não informada",
                                   "Selecione a planilha de registro da calibração (.xlsx).")
            return
        self.status.set("Importando e saneando as planilhas...")
        self.raiz.update_idletasks()
        try:
            resultado = self.ingestao.importar(planilha, mmc)
        except ErroSistema as erro:
            self.status.set("Importação não realizada.")
            messagebox.showerror("Importação não realizada", str(erro))
            return
        self._exibir_importacao(resultado)

    def _exibir_importacao(self, resultado: ResultadoImportacao) -> None:
        dados = resultado.dados
        mensagens: list[tuple[str, str]] = []
        if resultado.bloqueado:
            self.id_certificado = None
            self.ultimo_pdf = None
            self._preencher_campos_dados(dados)
            self.tabela.delete(*self.tabela.get_children())
            for ponto in dados.pontos:
                erro = ponto.media - ponto.valor_nominal
                self.tabela.insert("", "end", values=(
                    ponto.parametro, numero_br(ponto.valor_nominal), numero_br(ponto.tolerancia_inferior),
                    numero_br(ponto.tolerancia_superior), numero_br(ponto.medida_1),
                    numero_br(ponto.medida_2), numero_br(ponto.media), numero_br(erro, True),
                    f"({ponto.status_previsto})"), tags=(ponto.status_previsto,))
            self._parecer("BLOQUEADO", f"{len(dados.pendencias)} pendência(s) - nada foi gravado",
                          self.COR_BLOQUEADO)
            mensagens += [("pendencia", f"PENDÊNCIA: {p}") for p in dados.pendencias]
            self.botao_emitir.configure(state="disabled")
            self.botao_abrir.configure(state="disabled")
            self.status.set("Ensaio bloqueado pelas regras de negócio; corrija as planilhas.")
            self._mostrar_log(dados.log, f"Log da última análise (não gravada): {len(dados.log)} "
                                         "transformação(ões)")
        else:
            self._carregar_certificado(resultado.id_certificado)
            if resultado.ja_importado:
                mensagens.append(("info", "Este ensaio (mesmo instrumento e data) já estava no "
                                          "banco. Os dados exibidos são os gravados; nada foi "
                                          "duplicado."))
            else:
                mensagens.append(("info", f"Ensaio gravado no SQLite: {len(dados.pontos)} "
                                          f"medições, {len(dados.log)} transformação(ões) de "
                                          "saneamento registradas (aba 3)."))
            atencao = self.motor.consultar(resultado.id_certificado).pontos_na_zona_de_incerteza()
            if atencao:
                mensagens.append(("aviso", f"Atenção: {', '.join(atencao)} aprovado(s), mas a "
                                           "uma distância do limite menor que a incerteza de "
                                           "medição (constará nas observações do certificado)."))
            self.status.set(f"Importação concluída: {Path(dados.arquivo_planilha).name}")
        mensagens += [("aviso", f"Aviso: {a}") for a in dados.avisos]
        self._escrever_mensagens(mensagens)
        self._atualizar_signatarios()  # a aba Protocolo pode ter trazido signatários novos
        self._atualizar_historico()

    def _preencher_campos_dados(self, dados: DadosEnsaio) -> None:
        self.campos["instrumento"].set(f"{dados.tag or '-'} · {dados.descricao or '-'}")
        self.campos["solicitante"].set(dados.solicitante or "-")
        self.campos["tecnico"].set(f"{dados.tecnico_nome or '-'} ({dados.tecnico_matricula or '-'})")
        self.campos["data"].set(data_br(dados.data_medicao))
        self.campos["temperatura"].set(f"{numero_br(dados.temperatura_c)} °C"
                                       if dados.temperatura_c is not None else "-")
        self.campos["fonte"].set(dados.fonte_valores)
        self.campos["incerteza"].set(f"{numero_br(dados.incerteza_mm)} mm (k = "
                                     f"{numero_br(dados.fator_k)})" if dados.incerteza_mm else "-")
        self.campos["certificado"].set("não gravado")

    def _carregar_certificado(self, id_certificado: int) -> None:
        certificado = self.motor.consultar(id_certificado)
        self.id_certificado = id_certificado
        c = certificado
        self.campos["instrumento"].set(f"{c.codigo_tag} · {c.descricao}")
        self.campos["solicitante"].set(c.solicitante)
        self.campos["tecnico"].set(f"{c.tecnico} ({c.matricula})")
        self.campos["data"].set(data_br(c.data_medicao))
        self.campos["temperatura"].set(f"{numero_br(c.temperatura_c)} °C")
        self.campos["fonte"].set(c.fonte_valores or "-")
        self.campos["incerteza"].set(f"{numero_br(c.incerteza_mm)} mm (k = {numero_br(c.fator_k)})"
                                     if c.incerteza_mm else "-")
        self.campos["certificado"].set(f"nº {c.numero} (emitido)" if c.numero else
                                       "rascunho - ainda não emitido")
        self.tabela.delete(*self.tabela.get_children())
        for r in c.resultados:
            self.tabela.insert("", "end", values=(
                r["parametro"], numero_br(r["valor_nominal"]), numero_br(r["tolerancia_inferior"]),
                numero_br(r["tolerancia_superior"]), numero_br(r["medida_1"]),
                numero_br(r["medida_2"]), numero_br(r["valor_obtido"]), numero_br(r["erro"], True),
                r["status"]), tags=(r["status"],))
        cor = self.COR_APROVADO if c.parecer == "APROVADO" else self.COR_REPROVADO
        self._parecer(c.parecer or "-", f"{c.aprovados} de {c.pontos} parâmetros conformes", cor)
        self.botao_emitir.configure(state="normal",
                                    text="Reimprimir certificado (PDF)" if c.numero else
                                    "Emitir certificado (PDF)")
        self.ultimo_pdf = Path(c.arquivo_pdf) if c.arquivo_pdf else None
        self.botao_abrir.configure(state="normal" if self.ultimo_pdf and self.ultimo_pdf.exists()
                                   else "disabled")
        if c.signatario:
            self.var_signatario.set(c.signatario)
        self._mostrar_log(self.banco.log_do_certificado(id_certificado),
                          f"Log de saneamento do ensaio {c.codigo_tag} de {data_br(c.data_medicao)}"
                          f" ({c.arquivo_planilha})")

    def _parecer(self, texto: str, detalhe: str, cor: str) -> None:
        for widget in (self.quadro_parecer, self.lbl_parecer_titulo, self.lbl_parecer,
                       self.lbl_parecer_detalhe):
            widget.configure(bg=cor)
        self.lbl_parecer.configure(text=texto)
        self.lbl_parecer_detalhe.configure(text=detalhe)

    def _escrever_mensagens(self, mensagens: list[tuple[str, str]]) -> None:
        self.mensagens.configure(state="normal")
        self.mensagens.delete("1.0", "end")
        for tag, texto in mensagens:
            self.mensagens.insert("end", texto + "\n", tag)
        self.mensagens.configure(state="disabled")

    def _atualizar_signatarios(self) -> None:
        signatarios = self.banco.listar_signatarios()
        self._signatarios = {s["nome"]: s["id_signatario"] for s in signatarios}
        self.combo_signatario.configure(values=list(self._signatarios))
        if not self.var_signatario.get() and signatarios:
            self.var_signatario.set(signatarios[0]["nome"])

    def _emitir(self) -> None:
        if self.id_certificado is None:
            return
        self._atualizar_signatarios()
        id_signatario = self._signatarios.get(self.var_signatario.get())
        try:
            certificado, arquivo = self.motor.emitir(self.id_certificado, id_signatario,
                                                     self.pasta_saida)
        except ErroSistema as erro:
            messagebox.showerror("Certificado não emitido", str(erro))
            return
        self.ultimo_pdf = arquivo
        self._carregar_certificado(self.id_certificado)
        self._atualizar_historico()
        self.status.set(f"Certificado {certificado.numero} gravado em {arquivo}")
        if messagebox.askyesno("Certificado emitido",
                               f"Certificado nº {certificado.numero}\nParecer: {certificado.parecer} "
                               f"({certificado.aprovados} de {certificado.pontos} parâmetros "
                               f"conformes)\n\nArquivo: {arquivo.name}\n\nDeseja abrir o PDF agora?"):
            abrir_no_sistema(arquivo)

    def _abrir_pdf(self) -> None:
        if self.ultimo_pdf and self.ultimo_pdf.exists():
            abrir_no_sistema(self.ultimo_pdf)

    def _abrir_pasta(self) -> None:
        self.pasta_saida.mkdir(parents=True, exist_ok=True)
        abrir_no_sistema(self.pasta_saida)

    def _atualizar_historico(self) -> None:
        self.tabela_historico.delete(*self.tabela_historico.get_children())
        for linha in self.motor.historico():
            self.tabela_historico.insert("", "end", iid=str(linha["id_certificado"]), values=(
                linha["numero"] or "-", linha["status"], linha["parecer"], linha["codigo_tag"],
                linha["descricao"], linha["solicitante"], data_br(linha["data_medicao"]),
                linha["tecnico"], linha["pontos"], linha["reprovados"], linha["emitido_em"] or "-"),
                tags=(linha["parecer"],))
        e = self.motor.estatisticas()
        taxa = f"{100 * e['reprovados'] / e['emitidos']:.0f}%" if e["emitidos"] else "-"
        self.var_estatisticas.set(f"{e['ensaios']} ensaio(s) no banco · {e['emitidos']} "
                                  f"certificado(s) emitido(s) · {e['aprovados']} aprovado(s) · "
                                  f"{e['reprovados']} reprovado(s) · taxa de reprovação: {taxa}")

    def _selecionado_historico(self) -> Optional[int]:
        selecao = self.tabela_historico.selection()
        if not selecao:
            messagebox.showinfo("Histórico", "Selecione um ensaio na lista.")
            return None
        return int(selecao[0])

    def _historico_carregar(self) -> None:
        id_certificado = self._selecionado_historico()
        if id_certificado is not None:
            self._carregar_certificado(id_certificado)
            self._escrever_mensagens([("info", "Ensaio carregado do banco de dados (histórico).")])
            self.abas.select(self.aba_emitir)

    def _historico_abrir_pdf(self) -> None:
        id_certificado = self._selecionado_historico()
        if id_certificado is None:
            return
        certificado = self.motor.consultar(id_certificado)
        if certificado.arquivo_pdf and Path(certificado.arquivo_pdf).exists():
            abrir_no_sistema(certificado.arquivo_pdf)
        else:
            messagebox.showinfo("Histórico", "Este ensaio ainda não tem certificado emitido "
                                             "(ou o PDF foi movido). Carregue-o na aba 1 e emita.")

    def _mostrar_log(self, registros: list[RegistroSaneamento], titulo: str) -> None:
        self.log_atual = registros
        self.var_titulo_log.set(titulo)
        self.tabela_log.delete(*self.tabela_log.get_children())
        for r in registros:
            self.tabela_log.insert("", "end", values=(r.arquivo, r.local, r.campo, r.original,
                                                      r.tratado, r.regra))

    def _exportar_log(self) -> None:
        if not self.log_atual:
            messagebox.showinfo("Log de saneamento", "Não há log para exportar.")
            return
        self.pasta_saida.mkdir(parents=True, exist_ok=True)
        arquivo = self.pasta_saida / f"log_saneamento_{datetime.now():%Y%m%d_%H%M%S}.txt"
        arquivo.write_text(self.var_titulo_log.get() + "\n\n" +
                           "\n".join(r.como_texto() for r in self.log_atual) + "\n",
                           encoding="utf-8")
        self.status.set(f"Log exportado para {arquivo}")
        abrir_no_sistema(arquivo)

    def _erro_inesperado(self, tipo: Any, erro: BaseException, rastro: Any) -> None:
        detalhes = "".join(traceback.format_exception(tipo, erro, rastro))
        try:
            self.pasta_saida.mkdir(parents=True, exist_ok=True)
            with (self.pasta_saida / "erros.log").open("a", encoding="utf-8") as saida:
                saida.write(f"\n[{datetime.now():%Y-%m-%d %H:%M:%S}]\n{detalhes}")
        except OSError:
            pass
        messagebox.showerror("Erro inesperado", f"{erro}\n\nOs detalhes foram gravados em "
                                                f"resultados/erros.log.")

    def fechar(self) -> None:
        self.banco.fechar()
        self.raiz.destroy()


def executar_interface(args: argparse.Namespace) -> int:
    if tk is None:
        print("A interface gráfica precisa do tkinter. Use o modo --cli.")
        return 1
    raiz = tk.Tk()
    try:
        janela = JanelaPrincipal(raiz, args.banco, args.saida)
    except ErroSistema as erro:
        messagebox.showerror("Falha ao iniciar", str(erro))
        raiz.destroy()
        return 1
    raiz.protocol("WM_DELETE_WINDOW", janela.fechar)
    if args.planilha:
        janela.preencher(args.planilha, args.mmc, importar=True)
    raiz.mainloop()
    return 0


# =============================================================================
# 9. LINHA DE COMANDO E PONTO DE ENTRADA
# =============================================================================
def imprimir_certificado(certificado: CertificadoCalibracao) -> None:
    c = certificado
    print(f"  Instrumento ..........: {c.codigo_tag} - {c.descricao} ({c.solicitante})")
    print(f"  Técnico executante ...: {c.tecnico} (matrícula {c.matricula})")
    print(f"  Data / temperatura ...: {data_br(c.data_medicao)} / {numero_br(c.temperatura_c)} °C")
    print(f"  Valores lidos de .....: {c.fonte_valores}")
    print()
    cabecalho = f"  {'PARÂMETRO':<20}{'NOMINAL':>11}{'TOL-':>8}{'TOL+':>8}{'MÉDIA':>13}{'ERRO':>13}  STATUS"
    print(cabecalho)
    print("  " + "-" * (len(cabecalho) - 2))
    for r in c.resultados:
        print(f"  {r['parametro']:<20}{numero_br(r['valor_nominal']):>11}"
              f"{numero_br(r['tolerancia_inferior']):>8}{numero_br(r['tolerancia_superior']):>8}"
              f"{numero_br(r['valor_obtido']):>13}{numero_br(r['erro'], True):>13}  {r['status']}")


def executar_cli(args: argparse.Namespace) -> int:
    if not args.planilha:
        print("Informe a planilha de registro: --planilha caminho.xlsx")
        return 2
    banco = BancoCalibracao(args.banco)
    try:
        ingestao, motor = ServicoIngestao(banco), MotorCertificados(banco)
        print(f"{NOME_APLICACAO} v{VERSAO} - importação e emissão em modo texto")
        print(f"Banco: {banco.caminho}\n")
        try:
            resultado = ingestao.importar(args.planilha, args.mmc)
        except ErroSistema as erro:
            print(f"ERRO NA IMPORTAÇÃO: {erro}")
            print("RESULTADO FINAL: NÃO IMPORTADO")
            return 2
        dados = resultado.dados
        print(f"Saneamento: {len(dados.log)} transformação(ões) registradas.")
        for aviso in dados.avisos:
            print(f"  aviso: {aviso}")
        if resultado.bloqueado:
            for pendencia in dados.pendencias:
                print(f"  PENDÊNCIA: {pendencia}")
            print("RESULTADO FINAL: BLOQUEADO (nada foi gravado)")
            return 3
        if resultado.ja_importado:
            print("  O ensaio já estava no banco; exibindo os dados gravados.")
        certificado = motor.consultar(resultado.id_certificado)
        print()
        imprimir_certificado(certificado)
        if not args.sem_emitir:
            signatarios = banco.listar_signatarios()
            escolhido = None
            if args.signatario:
                escolhido = next((s["id_signatario"] for s in signatarios
                                  if mesmo_nome(s["nome"], args.signatario)), None)
            elif signatarios:
                escolhido = signatarios[0]["id_signatario"]
            try:
                certificado, arquivo = motor.emitir(resultado.id_certificado, escolhido, args.saida)
            except ErroSistema as erro:
                print(f"\nCERTIFICADO NÃO EMITIDO: {erro}")
                return 4
            print(f"\nCertificado nº {certificado.numero} assinado por {certificado.signatario}")
            print(f"PDF: {arquivo}")
        print(f"\nRESULTADO FINAL: {certificado.parecer} ({certificado.aprovados} de "
              f"{certificado.pontos} parâmetros conformes)")
        if certificado.parametros_reprovados:
            print(f"Parâmetros reprovados: {', '.join(certificado.parametros_reprovados)}")
        return 0
    finally:
        banco.fechar()


def criar_parser() -> argparse.ArgumentParser:
    base = pasta_base()
    parser = argparse.ArgumentParser(
        prog=NOME_APLICACAO,
        description="Importa as planilhas da Schulz S.A., grava no SQLite e emite o certificado "
                    "de calibração. Sem argumentos, abre a interface gráfica.")
    parser.add_argument("--cli", action="store_true", help="executa sem interface gráfica")
    parser.add_argument("--planilha", help="planilha de registro da calibração (.xlsx)")
    parser.add_argument("--mmc", help="export da MMC / Calypso com a aba Report (.xlsx)")
    parser.add_argument("--signatario", help="nome do signatário autorizado (modo --cli)")
    parser.add_argument("--sem-emitir", action="store_true",
                        help="só importa e mostra o parecer, sem gerar o PDF (modo --cli)")
    parser.add_argument("--banco", default=str(base / NOME_BANCO), help="arquivo do banco SQLite")
    parser.add_argument("--saida", default=str(base / "resultados"),
                        help="pasta dos certificados gerados")
    parser.add_argument("--versao", action="version", version=f"{NOME_APLICACAO} {VERSAO}")
    return parser


def main(argv: Optional[list[str]] = None) -> int:
    # No executável sem console (PyInstaller --windowed) sys.stdout/stderr são None;
    # nesse caso a saída do modo --cli vai para resultados/execucao_cli.txt.
    if sys.stdout is None or sys.stderr is None:
        pasta = pasta_base() / "resultados"
        pasta.mkdir(parents=True, exist_ok=True)
        saida = open(pasta / "execucao_cli.txt", "a", encoding="utf-8")  # noqa: SIM115
        sys.stdout = sys.stdout or saida
        sys.stderr = sys.stderr or saida
    elif hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    args = criar_parser().parse_args(argv)
    if args.cli:
        return executar_cli(args)
    return executar_interface(args)


if __name__ == "__main__":
    sys.exit(main())
