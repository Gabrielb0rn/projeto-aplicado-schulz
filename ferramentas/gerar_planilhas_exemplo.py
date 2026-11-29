"""
PROJETO APLICADO I - UniSENAI Florianópolis | Empresa parceira: Schulz S.A.
AV04 - Gerador das planilhas de exemplo usadas nos testes e no manual.

As planilhas reproduzem a estrutura das planilhas reais da Schulz (mesmas abas,
rótulos e posições): a planilha de registro da calibração (abas Registro,
Importação, Complemento, Critérios, Protocolo e Padrões) e o export da MMC
gerado pelo software Calypso (abas Report e BANCO DE DADOS).

Cenários gerados em dados_exemplo/:
    01_aprovado   - dispositivo 703.1305, todos os parâmetros dentro da tolerância;
                    a aba Importação tem um valor redigitado errado, corrigido pelo
                    Report da MMC (regra de prioridade de fonte da AV01).
    02_reprovado  - dispositivo 703.1208, mesmos valores das planilhas reais da
                    Schulz analisadas na AV01 (6 posições fora da tolerância).
    03_bloqueado  - dispositivo 703.1310, Medida 1 e Medida 2 divergentes (RN07).
    04_dados_sujos - dispositivo 703.1311, com sentinelas, acentos corrompidos,
                    espaços extras e números digitados como texto.

Uso:  python ferramentas/gerar_planilhas_exemplo.py [pasta_de_saida]
"""
from __future__ import annotations

import sys
import zipfile
from copy import deepcopy
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape

# --------------------------------------------------------------------------- #
# Escritor mínimo de .xlsx (formato Transitional, o mesmo do export do Calypso)
# --------------------------------------------------------------------------- #
_ESTILOS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>
</styleSheet>"""


def _coluna(numero: int) -> str:
    letras = ""
    while numero:
        numero, resto = divmod(numero - 1, 26)
        letras = chr(65 + resto) + letras
    return letras


def _serial_excel(valor: date) -> int:
    return (valor - date(1899, 12, 30)).days


def _xml_aba(celulas: dict[tuple[int, int], Any]) -> str:
    linhas: dict[int, list[str]] = {}
    for (linha, coluna), valor in sorted(celulas.items()):
        ref = f"{_coluna(coluna)}{linha}"
        if valor is None:
            continue
        if isinstance(valor, bool):
            xml = f'<c r="{ref}" t="b"><v>{int(valor)}</v></c>'
        elif isinstance(valor, (datetime, date)):
            data = valor.date() if isinstance(valor, datetime) else valor
            xml = f'<c r="{ref}" s="1"><v>{_serial_excel(data)}</v></c>'
        elif isinstance(valor, (int, float, Decimal)):
            xml = f'<c r="{ref}"><v>{valor}</v></c>'
        else:
            xml = (f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">'
                   f'{escape(str(valor))}</t></is></c>')
        linhas.setdefault(linha, []).append(xml)
    corpo = "".join(f'<row r="{n}">{"".join(c)}</row>' for n, c in sorted(linhas.items()))
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f'<sheetData>{corpo}</sheetData></worksheet>')


def escrever_xlsx(caminho: str | Path, abas: dict[str, dict[tuple[int, int], Any]]) -> Path:
    caminho = Path(caminho)
    caminho.parent.mkdir(parents=True, exist_ok=True)
    nomes = list(abas)
    tipos = "".join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/'
                    'vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                    for i in range(1, len(nomes) + 1))
    with zipfile.ZipFile(caminho, "w", zipfile.ZIP_DEFLATED) as pacote:
        pacote.writestr("[Content_Types].xml",
                        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                        '<Default Extension="xml" ContentType="application/xml"/>'
                        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
                        f'{tipos}</Types>')
        pacote.writestr("_rels/.rels",
                        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                        '</Relationships>')
        folhas = "".join(f'<sheet name="{escape(nome)}" sheetId="{i}" r:id="rId{i}"/>'
                         for i, nome in enumerate(nomes, start=1))
        pacote.writestr("xl/workbook.xml",
                        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                        f'<sheets>{folhas}</sheets></workbook>')
        relacoes = "".join(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/'
                           f'officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
                           for i in range(1, len(nomes) + 1))
        relacoes += (f'<Relationship Id="rId{len(nomes) + 1}" Type="http://schemas.openxmlformats.org/'
                     'officeDocument/2006/relationships/styles" Target="styles.xml"/>')
        pacote.writestr("xl/_rels/workbook.xml.rels",
                        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                        f'{relacoes}</Relationships>')
        pacote.writestr("xl/styles.xml", _ESTILOS)
        for i, nome in enumerate(nomes, start=1):
            pacote.writestr(f"xl/worksheets/sheet{i}.xml", _xml_aba(abas[nome]))
    return caminho


# --------------------------------------------------------------------------- #
# Estrutura das planilhas da Schulz
# --------------------------------------------------------------------------- #
PONTOS_703_1208 = [  # (parâmetro, nominal, tol+, tol-, medida 1, medida 2) - planilhas reais
    ("PLANICIDADE_REF", 0, 0.05, 0, 0.002167, 0.002267),
    ("ENTRE CENTROS_REF", 0, 0.04, 0, 0.0274147, 0.0274147),
    ("62P_DIÂMETRO 1", 6.075, 0.01, -0.01, 6.0787295, 6.0787295),
    ("62P_POSIÇÃO 1", 0, 0.1, 0, 0.4295522, 0.4295522),
    ("62P_DIÂMETRO 2", 6.075, 0.01, -0.01, 6.0781314, 6.0780314),
    ("62P_POSIÇÃO 2", 0, 0.1, 0, 0.2446114, 0.2446114),
    ("13P_DIÂMETRO 1", 16.964, 0.01, -0.01, 16.9684482, 16.9684482),
    ("13P_POSIÇÃO 1", 0, 0.1, 0, 0.9590437, 0.9590437),
    ("13P_DIÂMETRO 2", 16.964, 0.01, -0.01, 16.9698259, 16.9698259),
    ("13P_POSIÇÃO 2", 0, 0.1, 0, 0.2355755, 0.2355755),
    ("106P_DIÂMETRO 1", 6.345, 0.01, -0.01, 6.3463135, 6.3463135),
    ("106P_POSIÇÃO 1", 0, 0.1, 0, 0.1326897, 0.1316897),
    ("106P_DIÂMETRO 2", 6.345, 0.01, -0.01, 6.3485617, 6.3485617),
    ("106P_POSIÇÃO 2", 0, 0.1, 0, 0.867758, 0.867758),
]

PONTOS_APROVADOS = [
    ("PLANICIDADE_REF", 0, 0.05, 0, 0.0031, 0.0033),
    ("ENTRE CENTROS_REF", 0, 0.04, 0, 0.0182, 0.0185),
    ("62P_DIÂMETRO 1", 6.075, 0.01, -0.01, 6.0768, 6.0771),
    ("62P_POSIÇÃO 1", 0, 0.1, 0, 0.0415, 0.0421),
    ("62P_DIÂMETRO 2", 6.075, 0.01, -0.01, 6.0759, 6.0762),
    ("62P_POSIÇÃO 2", 0, 0.1, 0, 0.0388, 0.0391),
    ("13P_DIÂMETRO 1", 16.964, 0.01, -0.01, 16.9661, 16.9664),
    ("13P_POSIÇÃO 1", 0, 0.1, 0, 0.0512, 0.0518),
    ("13P_DIÂMETRO 2", 16.964, 0.01, -0.01, 16.9725, 16.9727),
    ("13P_POSIÇÃO 2", 0, 0.1, 0, 0.0297, 0.0301),
    ("106P_DIÂMETRO 1", 6.345, 0.01, -0.01, 6.3468, 6.3471),
    ("106P_POSIÇÃO 1", 0, 0.1, 0, 0.0633, 0.0640),
    ("106P_DIÂMETRO 2", 6.345, 0.01, -0.01, 6.3439, 6.3442),
    ("106P_POSIÇÃO 2", 0, 0.1, 0, 0.0845, 0.0852),
]

BASE_REGISTRO: dict[str, Any] = {
    "tag": "703.1208", "codigo": 5896, "descritivo": "Dispositivo de controle",
    "modelo": "Não se aplica", "fabricante": "Não consta", "serie": "---", "resolucao": 0.001,
    "unidade": "mm", "solicitante": "Usinagem I", "data": date(2026, 8, 26),
    "proxima": date(2028, 8, 31), "certificado": "00091/2026",
    "tecnico": "Jose Alcides Rosa Junior", "matricula": "16858-0", "signatario": "Não informado",
    "temperatura": "20,4°", "padrao": 1, "incerteza": 0.002, "k": 2.23, "periodicidade": 2,
    "signatarios": ["João Carlos Gomes de Oliveira"], "setor": "Dimensional",
    "padrao_ultima": date(2024, 11, 20), "padrao_proxima": date(2026, 8, 31),
    "padrao_resolucao": 0.0001, "padrao_certificado": 241120502390,
    "pontos": PONTOS_703_1208, "importacao": None,
}


def abas_registro(cfg: dict[str, Any]) -> dict[str, dict[tuple[int, int], Any]]:
    """Monta as abas da planilha de registro da calibração (estrutura real da Schulz)."""
    pontos = cfg["pontos"]
    importacao = cfg.get("importacao") or pontos

    registro: dict[tuple[int, int], Any] = {
        (1, 3): "Registro - Calibração de Dispositivo de controle", (3, 1): "Dados de registro",
        (5, 2): "Data:", (5, 3): cfg["data"], (5, 7): "Temperatura ambiente:",
        (5, 8): cfg["temperatura"], (7, 2): "Cliente solicitante:", (7, 3): cfg["solicitante"],
        (7, 7): "OS:", (9, 2): "Técnico executante:", (9, 3): cfg["tecnico"],
        (11, 4): "   1 - MMC", (11, 6): "4 - ", (11, 7): "Micrômetro",
        (12, 2): "Padrão utilizado:", (12, 3): cfg["padrao"], (12, 4): "   2 - Projetor de perfil",
        (13, 4): "   3 - MMC + Projetor de perfil", (16, 1): "Dados do instrumento",
        (18, 2): "Código:", (18, 3): cfg["tag"], (20, 2): "Denominação:", (20, 3): cfg["descritivo"],
        (22, 2): "Valor nominal:", (22, 3): "Exclusivo", (24, 2): "Fabricante:",
        (24, 3): cfg["fabricante"], (27, 1): "Resultados obtidos (mm)",
        (66, 3): "Incerteza de medição:", (66, 4): cfg["incerteza"], (66, 5): "mm             k =",
        (66, 6): cfg["k"], (66, 7): "(Máquina de medição por coordenadas)",
    }
    for coluna, titulo in enumerate(("Parâmetro avaliado", "Valor nominal", "Tol. +", "Tol. -",
                                     "Medida 1", "Medida 2", "Média", "Desvio padrão"), start=2):
        registro[(29, coluna)] = titulo
    for indice, (nome, nominal, tol_sup, tol_inf, m1, m2) in enumerate(importacao):
        linha = 30 + indice
        valores = (nome, nominal, tol_sup, tol_inf, m1, m2)
        for coluna, valor in enumerate(valores, start=2):
            registro[(linha, coluna)] = valor

    imp: dict[tuple[int, int], Any] = {
        (2, 2): "Part Program Name:", (2, 3): "TESTE - 0 - 0.PRG", (3, 2): "Date:",
        (3, 3): "2008-09-24", (4, 2): "Time:", (4, 3): "04:17:00.000000000000375",
        (6, 1): "Título", (6, 2): "DIMENSION", (6, 3): "NOMINAL", (6, 4): "+TOL", (6, 5): "-TOL",
        (6, 6): "MEAS 1", (6, 7): "MEAS 2",
    }
    for indice, (nome, nominal, tol_sup, tol_inf, m1, m2) in enumerate(importacao):
        linha = 7 + indice
        if indice == 0:
            imp[(linha, 1)] = "Dados"
        for coluna, valor in enumerate((nome, nominal, tol_sup, tol_inf, m1, m2), start=2):
            imp[(linha, coluna)] = valor

    complemento: dict[tuple[int, int], Any] = {
        (1, 1): "Dados do procedimento utilizado", (2, 1): "Denominação:",
        (2, 2): "Calibração de dispositivo de controle", (3, 1): "Número:", (3, 2): "4\\26",
        (4, 1): "Revisão:", (4, 2): 2, (5, 1): "Data:", (5, 2): "00/00/0000",
        (6, 1): "Cód.alternativo:", (6, 2): "ITL-0026", (7, 1): "Modelo de Planilha:",
        (7, 2): "Dispositivo de controle", (8, 1): "Dados do laboratorio", (9, 1): "Razão:",
        (9, 2): "Schulz Metrologia", (9, 3): "Nr.acreditação:", (10, 1): "Fantasia:",
        (10, 2): "Schulz Metrologia", (21, 1): "Setor:", (21, 2): cfg["setor"],
        (23, 1): "Dados da Empresa do item calibrado", (24, 1): "Razão:", (24, 2): cfg["solicitante"],
        (25, 1): "Fantasia:", (25, 2): cfg["solicitante"], (28, 1): "Cidade:", (28, 2): "Joinville",
        (38, 1): "Dados do mensurando", (39, 1): "Codigo:", (39, 2): cfg["codigo"],
        (40, 1): "TAG:", (40, 2): cfg["tag"], (41, 1): "Descritivo:", (41, 2): cfg["descritivo"],
        (42, 1): "Modelo:", (42, 2): cfg["modelo"], (43, 1): "Fabricante:", (43, 2): cfg["fabricante"],
        (44, 1): "Nr de série:", (44, 2): cfg["serie"], (45, 1): "Setor:", (48, 1): "OC1:", (48, 2): 0,
        (51, 1): "Tipo de equipamento:", (51, 2): "Critério numero 9", (55, 1): "Resolução:",
        (55, 2): cfg["resolucao"], (56, 1): "Unidade medida:", (56, 2): cfg["unidade"],
        (70, 1): "Dados da calibração", (71, 1): "Registro nº:", (71, 2): 1, (72, 1): "Data:",
        (72, 2): cfg["data"], (73, 1): "Proxima:", (73, 2): cfg["proxima"], (74, 1): "Revisão:",
        (74, 2): 0, (75, 1): "Certificado n°:", (75, 2): cfg["certificado"], (76, 1): "Técnico:",
        (76, 2): cfg["tecnico"], (77, 1): "Matricula:", (77, 2): cfg["matricula"],
        (78, 1): "Signatário:", (78, 2): cfg["signatario"],
        (83, 1): "(O.S.) Usado na importação Planilha LightLab", (84, 1): "O.S. nº:",
        (84, 2): "------", (85, 1): "Data O.S.:", (85, 2): "00/00/0000",
    }
    criterios = {
        (1, 1): "Dados do critério de aceitação", (2, 2): "Numero", (2, 3): 9,
        (9, 2): "Avaliação dos resultados", (9, 3): "Soma algébrica",
        (15, 2): "Periodicidade da primeira calibração", (15, 3): cfg["periodicidade"],
        (15, 4): "(Mes fixo)", (16, 2): "Periodicidade das demais calibrações",
        (16, 3): cfg["periodicidade"], (16, 4): "(Mes fixo)",
    }
    protocolo = {(1, 1): "Autorizados para assinar o certificado:"}
    for indice, nome in enumerate(cfg["signatarios"]):
        protocolo[(12 + 3 * indice, 2)] = 4 + indice
        protocolo[(12 + 3 * indice, 4)] = nome
        protocolo[(13 + 3 * indice, 4)] = "Signatário Autorizado"
    padroes = {
        (1, 1): "Sequência dos padrões conhecidos", (2, 1): "Ordem", (2, 2): "Padrão",
        (2, 6): "Modelo", (2, 7): "Fabricante", (2, 8): "Nr Série", (2, 9): "Valor Nominal",
        (2, 10): "Registro", (2, 11): "É digital", (3, 1): 1, (3, 2): 500.011,
        (3, 3): "Máquina de medição por coordenadas", (3, 6): "Contura G2", (3, 7): "Carl Zeiss",
        (3, 8): 502390, (3, 9): "700 x 1000 x 600", (3, 10): 1, (3, 11): "Sim",
        (4, 1): "U.M.", (4, 2): "Obtido", (4, 3): "Incerteza", (4, 4): "K", (4, 6): "Últ.calib.",
        (4, 7): "Certificado", (4, 8): "Executante", (4, 9): "Próx.calib.", (4, 10): "Resolução",
        (4, 11): "Erro", (5, 1): "µm", (5, 2): -0.8, (5, 3): 0.4, (5, 4): 2,
        (5, 6): cfg["padrao_ultima"], (5, 7): cfg["padrao_certificado"], (5, 8): "Carl Zeiss",
        (5, 9): cfg["padrao_proxima"], (5, 10): cfg["padrao_resolucao"], (5, 11): -1.2,
    }
    return {"Registro": registro, "Incerteza": {(1, 2): "Registro de incerteza de medição"},
            "Certificado": {(6, 5): "Certificado de Calibração nº "}, "Protocolo": protocolo,
            "Padrões": padroes, "Complemento": complemento, "Critérios": criterios,
            "Importação": imp, "-X-": {}}


def abas_export_mmc(plano: str, data: date, metrologista: str, pontos: list[tuple],
                    codigo_mmc: int = 500008, fornecedor: str = "CDM",
                    desvios: dict[int, float] | None = None) -> dict[str, dict[tuple[int, int], Any]]:
    """Aba Report do Calypso: cabeçalho e as duas passagens empilhadas."""
    report: dict[tuple[int, int], Any] = {
        (2, 2): "Calypso Measuring Result", (4, 2): "Measurement Plan", (4, 4): "Date",
        (4, 6): "Order", (5, 2): plano, (5, 4): data, (7, 2): "Drawing No.", (7, 4): "Time",
        (7, 6): "Part No.", (8, 4): 0.67807870370370371, (8, 6): 27, (10, 2): "Metrologista",
        (10, 4): "MMC", (10, 6): "Fornecedor", (11, 2): metrologista, (11, 4): codigo_mmc,
        (11, 6): fornecedor,
    }
    for coluna, titulo in enumerate(("Characteristic", "Actual", "Nominal", "Upper Tol",
                                     "Lower Tol", "Deviation"), start=1):
        report[(13, coluna)] = titulo
    linha = 14
    desvios = desvios or {}
    for passagem in (0, 1):
        for nome, nominal, tol_sup, tol_inf, m1, m2 in pontos:
            atual = (m1, m2)[passagem]
            desvio = desvios.get(linha, round(float(Decimal(str(atual)) - Decimal(str(nominal))), 10))
            for coluna, valor in enumerate((nome, atual, nominal, tol_sup, tol_inf, desvio), start=1):
                report[(linha, coluna)] = valor
            linha += 1
        linha += 1  # linha em branco entre as passagens, como no arquivo real
    banco = {(2, 2): "José A. Rosa Jr", (2, 3): 500008, (2, 4): "CDM",
             (3, 2): "Cleocir de Souza", (3, 3): 500009, (3, 4): "Usifer",
             (4, 3): 500011, (4, 4): "Torque", (5, 3): 500012, (5, 4): "Valente"}
    return {"Report": report, "BANCO DE DADOS": banco}


def cenarios() -> dict[str, dict[str, Any]]:
    """Configurações dos cenários de exemplo (usadas pelos testes automatizados)."""
    reprovado = deepcopy(BASE_REGISTRO)

    aprovado = deepcopy(BASE_REGISTRO)
    aprovado.update(tag="703.1305", codigo=6021, descritivo="Dispositivo de controle - furação da tampa",
                    solicitante="Usinagem II", data=date(2026, 11, 18), proxima=date(2027, 1, 18),
                    certificado="------", tecnico="Cleocir de Souza", matricula="17402-3",
                    temperatura="20,1°", padrao_ultima=date(2026, 8, 28),
                    padrao_proxima=date(2027, 8, 31), padrao_certificado=260828502390,
                    pontos=PONTOS_APROVADOS)
    # Erro de redigitação na aba Importação (6,0768 digitado como "6,0786"): o Report da
    # MMC tem prioridade e corrige o valor, deixando o registro no log de saneamento.
    importacao = [list(p) for p in PONTOS_APROVADOS]
    importacao[2][4] = "6,0786"
    aprovado["importacao"] = [tuple(p) for p in importacao]

    bloqueado = deepcopy(aprovado)
    pontos = [list(p) for p in PONTOS_APROVADOS]
    pontos[2][5] = 6.0812  # Medida 2 muito diferente da Medida 1 (RN07)
    bloqueado.update(tag="703.1310", codigo=6044, data=date(2026, 11, 19),
                     pontos=[tuple(p) for p in pontos], importacao=None)

    sujo = deepcopy(aprovado)
    pontos_sujos = [list(p) for p in PONTOS_APROVADOS]
    pontos_sujos[0][0] = "  planicidade_ref "
    pontos_sujos[2][0] = "62p_diâmetro   1"
    pontos_sujos[2][4] = "6,0768"
    pontos_sujos[2][5] = " 6,0771 "
    pontos_sujos[3][0] = "62P_POSIÃ‡ÃƒO 1"  # acento corrompido (UTF-8 lido como Latin-1)
    sujo.update(tag="703.1311", codigo=6050, descritivo="Dispositivo de controle\t",
                solicitante="  Usinagem    I ", data="20/11/2026", certificado="------",
                tecnico="JosÃ© Alcides Rosa Junior", matricula=" 16858-0 ",
                temperatura="20,6 °C", serie="------", pontos=[tuple(p) for p in pontos_sujos],
                importacao=None)
    return {"aprovado": aprovado, "reprovado": reprovado, "bloqueado": bloqueado, "sujo": sujo}


def gerar_exemplos(pasta: str | Path) -> dict[str, Path]:
    pasta = Path(pasta)
    c = cenarios()
    arquivos = {
        "aprovado_registro": escrever_xlsx(pasta / "01_aprovado_registro_703.1305.xlsx",
                                           abas_registro(c["aprovado"])),
        "aprovado_mmc": escrever_xlsx(pasta / "01_aprovado_mmc_703.1305.xlsx",
                                      abas_export_mmc("703.1305_LOTE11", date(2026, 11, 18),
                                                      "Cleocir de Souza", PONTOS_APROVADOS,
                                                      500009, "Usifer")),
        "reprovado_registro": escrever_xlsx(pasta / "02_reprovado_registro_703.1208.xlsx",
                                            abas_registro(c["reprovado"])),
        # Os Deviation das linhas 14, 18 e 25 reproduzem as divergências do arquivo real.
        "reprovado_mmc": escrever_xlsx(pasta / "02_reprovado_mmc_703.1208.xlsx",
                                       abas_export_mmc("703.1208_TESTE", date(2026, 8, 13),
                                                       "José A. Rosa Jr", PONTOS_703_1208,
                                                       desvios={14: 0.002267, 18: 0.0030314,
                                                                25: 0.1316897})),
        "bloqueado_registro": escrever_xlsx(pasta / "03_bloqueado_rn07_registro_703.1310.xlsx",
                                            abas_registro(c["bloqueado"])),
        "sujo_registro": escrever_xlsx(pasta / "04_dados_sujos_registro_703.1311.xlsx",
                                       abas_registro(c["sujo"])),
    }
    return arquivos


if __name__ == "__main__":
    destino = Path(sys.argv[1]) if len(sys.argv) > 1 else \
        Path(__file__).resolve().parent.parent / "dados_exemplo"
    for nome, caminho in gerar_exemplos(destino).items():
        print(f"{nome:<20} {caminho}")
