"""
Testes automatizados da AV04: leitura das planilhas, saneamento (AV01, seção 3.1),
ingestão no SQLite, regras de bloqueio, motor de emissão com JOIN, numeração dos
certificados, geração do PDF e modo de linha de comando.

Executar a partir da pasta do projeto:
    python -m unittest discover -s tests -v
"""
from __future__ import annotations

import importlib
import importlib.util
import os
import re
import subprocess
import sys
import tempfile
import unittest
import zlib
from copy import deepcopy
from datetime import date
from decimal import Decimal
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
app = importlib.import_module("07_gerador_certificado")

_spec = importlib.util.spec_from_file_location("gerar_planilhas_exemplo",
                                               RAIZ / "ferramentas" / "gerar_planilhas_exemplo.py")
exemplos = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(exemplos)

HOJE_EMISSAO = date(2026, 11, 25)


class BaseComArquivos(unittest.TestCase):
    """Cada teste recebe uma pasta temporária com as planilhas de exemplo e um banco novo."""

    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.pasta = Path(self._tmp.name)
        self.arquivos = exemplos.gerar_exemplos(self.pasta / "dados")
        self.banco = app.BancoCalibracao(self.pasta / "teste.db")
        self.ingestao = app.ServicoIngestao(self.banco)
        self.motor = app.MotorCertificados(self.banco)
        self.saida = self.pasta / "resultados"

    def tearDown(self) -> None:
        self.banco.fechar()
        self._tmp.cleanup()

    def importar(self, cenario: str, com_mmc: bool = True) -> app.ResultadoImportacao:
        mmc = self.arquivos.get(f"{cenario}_mmc") if com_mmc else None
        return self.ingestao.importar(self.arquivos[f"{cenario}_registro"], mmc)

    def gerar_registro(self, nome: str, **alteracoes) -> Path:
        cfg = deepcopy(exemplos.cenarios()["aprovado"])
        cfg.update(alteracoes)
        return exemplos.escrever_xlsx(self.pasta / "dados" / nome, exemplos.abas_registro(cfg))

    def contar(self, tabela: str) -> int:
        return self.banco.db.consultar(f"SELECT COUNT(*) FROM {tabela}")[0][0]


class TestLeituraXlsx(BaseComArquivos):
    def test_le_abas_e_valores_pelo_rotulo(self):
        leitor = app.LeitorXlsx(self.arquivos["reprovado_registro"])
        self.assertEqual(app.identificar_tipo(leitor), "registro")
        complemento = leitor.aba("complemento")  # nome da aba sem diferenciar acento/caixa
        self.assertEqual(complemento.ao_lado("TAG:")[0], "703.1208")
        self.assertEqual(complemento.ao_lado("TAG:")[1], "Complemento!B40")
        self.assertEqual(leitor.aba("Importação")["F9"], 6.0787295)

    def test_export_da_mmc_e_reconhecido(self):
        leitor = app.LeitorXlsx(self.arquivos["reprovado_mmc"])
        self.assertEqual(app.identificar_tipo(leitor), "mmc")
        export = app.ExtratorExportMMC(leitor, app.Saneador()).extrair()
        self.assertEqual(export.tag, "703.1208")
        self.assertEqual(export.data, date(2026, 8, 13))
        self.assertEqual(len(export.pontos), 14)
        self.assertEqual(export.pontos[11].medida_1, Decimal("0.1326897"))
        self.assertEqual(export.pontos[11].medida_2, Decimal("0.1316897"))
        self.assertEqual(len(export.avisos), 3)  # Deviation divergente nas linhas 14, 18 e 25

    def test_formato_xls_antigo_e_rejeitado(self):
        antigo = self.pasta / "planilha.xls"
        antigo.write_bytes(b"\xd0\xcf\x11\xe0")
        with self.assertRaisesRegex(app.ErroFormatoPlanilha, "salve como .xlsx"):
            app.LeitorXlsx(antigo)

    def test_arquivo_corrompido_e_rejeitado(self):
        falso = self.pasta / "corrompido.xlsx"
        falso.write_text("isto não é uma planilha", encoding="utf-8")
        with self.assertRaisesRegex(app.ErroFormatoPlanilha, "não é um arquivo .xlsx válido"):
            app.LeitorXlsx(falso)

    def test_planilha_sem_as_abas_esperadas(self):
        outra = exemplos.escrever_xlsx(self.pasta / "outra.xlsx", {"Plan1": {(1, 1): "x"}})
        with self.assertRaisesRegex(app.ErroFormatoPlanilha, "não foi reconhecida"):
            self.ingestao.importar(outra)

    @unittest.skipUnless(os.environ.get("SCHULZ_PLANILHAS"),
                         "defina SCHULZ_PLANILHAS com a pasta das planilhas reais da Schulz")
    def test_planilhas_reais_da_schulz(self):
        pasta = Path(os.environ["SCHULZ_PLANILHAS"])
        resultado = self.ingestao.importar(
            pasta / "Planilha do Software com a Calibração do Dispositivo.xlsx",
            pasta / "Registro MMC.xlsx")
        self.assertFalse(resultado.bloqueado, resultado.dados.pendencias)
        certificado = self.motor.consultar(resultado.id_certificado)
        self.assertEqual((certificado.parecer, certificado.pontos, certificado.reprovados),
                         ("REPROVADO", 14, 6))


class TestSaneamento(unittest.TestCase):
    def test_reparar_codificacao(self):
        self.assertEqual(app.reparar_codificacao("JosÃ© Alcides"), "José Alcides")
        self.assertEqual(app.reparar_codificacao("62P_POSIÃ‡ÃƒO 1"), "62P_POSIÇÃO 1")
        self.assertEqual(app.reparar_codificacao("62P_DIÂMETRO 1"), "62P_DIÂMETRO 1")
        self.assertEqual(app.reparar_codificacao("Jos� A."), "Jos A.")

    def test_mesmo_nome_com_abreviacoes_e_acentos(self):
        self.assertTrue(app.mesmo_nome("José A. Rosa Jr", "Jose Alcides Rosa Junior"))
        self.assertTrue(app.mesmo_nome("JOSE ALCIDES ROSA JUNIOR", "José Alcides Rosa Júnior"))
        self.assertFalse(app.mesmo_nome("Cleocir de Souza", "Jose Alcides Rosa Junior"))
        self.assertFalse(app.mesmo_nome("José B. Rosa", "Jose Alcides Rosa Junior"))

    def test_rotulos_equivalentes(self):
        self.assertEqual(app.chave_rotulo("Certificado n°:"), app.chave_rotulo("Certificado nº"))
        self.assertEqual(app.chave_rotulo("  Técnico   executante: "), "tecnico executante")

    def test_datas(self):
        s = app.Saneador()
        self.assertEqual(s.data(46247.0, "Data", "A1"), date(2026, 8, 13))
        self.assertEqual(s.data("2026-08-26T16:47:10.00000000465661175", "Data", "A2"),
                         date(2026, 8, 26))
        self.assertEqual(s.data("26/08/2026", "Data", "A3"), date(2026, 8, 26))
        self.assertIsNone(s.data("00/00/0000", "Data", "A4"))
        self.assertIsNone(s.data("19/08/Wednesday", "Data", "A5"))
        self.assertIn("pendente", s.registros[-1].regra)

    def test_numeros_e_sentinelas(self):
        s = app.Saneador()
        self.assertEqual(s.numero("20,4°", "Temperatura", "H5"), Decimal("20.4"))
        self.assertEqual(s.numero(" 20,6 °C ", "Temperatura", "H5"), Decimal("20.6"))
        self.assertEqual(s.numero(0.0, "Tol", "D7"), Decimal("0"))  # 0 é valor válido em tolerância
        self.assertIsNone(s.numero("------", "Resolução", "B55"))
        self.assertIsNone(s.numero(app.ErroCelula("#VALUE!"), "tol+", "L44"))
        self.assertIsNone(s.texto("Não informado", "Signatário", "B78"))
        self.assertEqual(s.texto("  Usinagem    I ", "Solicitante", "B24"), "Usinagem I")
        self.assertEqual(s.parametro("ENTRE CENTROS_REF", "B8"), "REF_ENTRE_CENTROS")
        self.assertEqual(len(s.registros), 7)

    def test_desvio_padrao_e_media_de_duas_passagens(self):
        ponto = app.PontoMedido("X", "X", Decimal("6.075"), Decimal("-0.01"), Decimal("0.01"),
                                Decimal("6.0781314"), Decimal("6.0780314"), "report", "A1")
        self.assertEqual(ponto.media, Decimal("6.0780814"))
        self.assertEqual(ponto.desvio_padrao, Decimal("0.0000707107"))


class TestIngestao(BaseComArquivos):
    def test_aprovado_com_export_da_mmc(self):
        resultado = self.importar("aprovado")
        self.assertFalse(resultado.bloqueado, resultado.dados.pendencias)
        certificado = self.motor.consultar(resultado.id_certificado)
        self.assertEqual((certificado.parecer, certificado.pontos, certificado.reprovados),
                         ("APROVADO", 14, 0))
        # RN06/RN02: ensaio aprovado atualiza a última calibração do equipamento
        equipamento = self.banco.equipamentos.buscar_por_tag("703.1305")
        self.assertEqual(equipamento.data_ultima_calibracao, date(2026, 11, 18))
        self.assertEqual(certificado.proxima_calibracao, date(2027, 1, 18))
        # colunas novas da AV04 gravadas junto com a medição
        linha = self.banco.db.consultar("SELECT medida_1, medida_2, fonte_dado FROM medicoes "
                                        "WHERE parametro = '62P_DIAMETRO_1'")[0]
        self.assertEqual((linha["medida_1"], linha["medida_2"], linha["fonte_dado"]),
                         ("6.0768", "6.0771", "report"))

    def test_report_corrige_valor_redigitado_na_importacao(self):
        resultado = self.importar("aprovado")
        log = self.banco.log_do_certificado(resultado.id_certificado)
        substituicoes = [r for r in log if "substituído pelo Report" in r.regra]
        self.assertEqual(len(substituicoes), 1)
        self.assertEqual((substituicoes[0].original, substituicoes[0].tratado), ("6.0786", "6.0768"))
        self.assertIn("Importação!F9", substituicoes[0].local)

    def test_reprovado_identifica_os_parametros_fora_da_tolerancia(self):
        resultado = self.importar("reprovado")
        certificado = self.motor.consultar(resultado.id_certificado)
        self.assertEqual(certificado.parecer, "REPROVADO")
        self.assertEqual(certificado.parametros_reprovados,
                         ["62P_POSICAO_1", "62P_POSICAO_2", "13P_POSICAO_1", "13P_POSICAO_2",
                          "106P_POSICAO_1", "106P_POSICAO_2"])
        # RN06: reprovado não atualiza a data de calibração do equipamento
        self.assertIsNone(self.banco.equipamentos.buscar_por_tag("703.1208").data_ultima_calibracao)
        self.assertIsNone(certificado.proxima_calibracao)

    def test_metrologista_do_report_e_reconciliado(self):
        resultado = self.importar("reprovado")
        log = self.banco.log_do_certificado(resultado.id_certificado)
        self.assertTrue(any(r.original == "José A. Rosa Jr" and r.tratado == "Jose Alcides Rosa Junior"
                            for r in log))
        self.assertEqual(self.contar("tecnicos"), 1)

    def test_rn07_bloqueia_e_nao_grava_nada(self):
        resultado = self.ingestao.importar(self.arquivos["bloqueado_registro"])
        self.assertTrue(resultado.bloqueado)
        self.assertTrue(any(p.startswith("RN07") for p in resultado.dados.pendencias))
        self.assertIsNone(resultado.id_certificado)
        for tabela in ("tecnicos", "equipamentos", "medicoes", "certificados", "log_saneamento"):
            self.assertEqual(self.contar(tabela), 0, tabela)

    def test_rn03_padrao_com_calibracao_vencida(self):
        planilha = self.gerar_registro("rn03.xlsx", padrao_proxima=date(2026, 10, 31))
        resultado = self.ingestao.importar(planilha)
        self.assertTrue(any(p.startswith("RN03") for p in resultado.dados.pendencias))

    def test_rn12_campo_obrigatorio_pendente(self):
        planilha = self.gerar_registro("rn12.xlsx", matricula="------", data="00/00/0000")
        resultado = self.ingestao.importar(planilha)
        pendencias = " ".join(resultado.dados.pendencias)
        self.assertIn("Matrícula do técnico", pendencias)
        self.assertIn("Data da calibração", pendencias)

    def test_padrao_fora_do_dominio_e_temperatura_fora_da_faixa(self):
        planilha = self.gerar_registro("dominio.xlsx", padrao=7, temperatura="31,5°")
        pendencias = " ".join(self.ingestao.importar(planilha).dados.pendencias)
        self.assertIn("fora do domínio", pendencias)
        self.assertIn("31,5 °C fora da faixa", pendencias)

    def test_dados_sujos_sao_saneados_e_registrados(self):
        self.importar("reprovado")  # cadastra o técnico 16858-0 com o nome sem acento
        resultado = self.ingestao.importar(self.arquivos["sujo_registro"])
        self.assertFalse(resultado.bloqueado, resultado.dados.pendencias)
        certificado = self.motor.consultar(resultado.id_certificado)
        self.assertEqual(certificado.solicitante, "Usinagem I")
        self.assertEqual(certificado.descricao, "Dispositivo de controle")
        self.assertEqual(certificado.data_medicao, "2026-11-20")
        self.assertEqual(certificado.tecnico, "Jose Alcides Rosa Junior")  # mesmo técnico reaproveitado
        self.assertEqual(self.contar("tecnicos"), 1)
        self.assertIn("62P_POSICAO_1", [r["parametro"] for r in certificado.resultados])
        regras = " ".join(r.regra for r in self.banco.log_do_certificado(resultado.id_certificado))
        for trecho in ("Codificação corrigida", "Sentinela", "Espaços extras", "vírgula decimal",
                       "dd/mm/aaaa"):
            self.assertIn(trecho, regras)

    def test_importacao_repetida_nao_duplica(self):
        primeira = self.importar("aprovado")
        medicoes = self.contar("medicoes")
        segunda = self.importar("aprovado")
        self.assertTrue(segunda.ja_importado)
        self.assertEqual(segunda.id_certificado, primeira.id_certificado)
        self.assertEqual(self.contar("medicoes"), medicoes)

    def test_export_de_outro_instrumento_e_recusado(self):
        with self.assertRaisesRegex(app.ErroRegraNegocio, "703.1208"):
            self.ingestao.importar(self.arquivos["aprovado_registro"], self.arquivos["reprovado_mmc"])

    def test_arquivos_trocados_sao_reconhecidos_pelas_abas(self):
        resultado = self.ingestao.importar(self.arquivos["aprovado_mmc"],
                                           self.arquivos["aprovado_registro"])
        self.assertFalse(resultado.bloqueado)
        self.assertEqual(resultado.dados.fonte_valores, "Report da MMC (Calypso)")

    def test_export_da_mmc_sozinho_e_recusado(self):
        with self.assertRaisesRegex(app.ErroFormatoPlanilha, "Falta a planilha de registro"):
            self.ingestao.importar(self.arquivos["aprovado_mmc"])


class TestEmissao(BaseComArquivos):
    def assinante(self) -> int:
        return self.banco.listar_signatarios(apenas_ativos=False)[0]["id_signatario"]

    def test_signatario_importado_da_aba_protocolo(self):
        self.importar("reprovado")
        self.assertEqual([s["nome"] for s in self.banco.listar_signatarios()],
                         ["João Carlos Gomes de Oliveira"])

    def test_emissao_exige_signatario(self):
        resultado = self.importar("aprovado")
        with self.assertRaisesRegex(app.ErroRegraNegocio, "RN04"):
            self.motor.emitir(resultado.id_certificado, None, self.saida, HOJE_EMISSAO)

    def test_signatario_inativo_bloqueia(self):
        resultado = self.importar("aprovado")
        self.banco.db.executar("UPDATE signatarios SET ativo = 0")
        with self.assertRaisesRegex(app.ErroRegraNegocio, "inativo"):
            self.motor.emitir(resultado.id_certificado, self.assinante(), self.saida, HOJE_EMISSAO)

    def test_numeracao_continua_depois_da_planilha_e_nao_repete(self):
        reprovado = self.importar("reprovado")  # a planilha já usou o 00091/2026
        aprovado = self.importar("aprovado")
        primeiro, _ = self.motor.emitir(reprovado.id_certificado, self.assinante(), self.saida,
                                        HOJE_EMISSAO)
        segundo, _ = self.motor.emitir(aprovado.id_certificado, self.assinante(), self.saida,
                                       HOJE_EMISSAO)
        self.assertEqual((primeiro.numero, segundo.numero), ("00092/2026", "00093/2026"))

    def test_reimpressao_mantem_numero(self):
        resultado = self.importar("aprovado")
        primeiro, arquivo = self.motor.emitir(resultado.id_certificado, self.assinante(),
                                              self.saida, HOJE_EMISSAO)
        segundo, arquivo2 = self.motor.emitir(resultado.id_certificado, None, self.saida,
                                              HOJE_EMISSAO)
        self.assertEqual(primeiro.numero, segundo.numero)
        self.assertEqual(arquivo, arquivo2)
        self.assertEqual(self.motor.estatisticas()["emitidos"], 1)

    def test_pdf_gerado_com_os_dados_do_certificado(self):
        resultado = self.importar("reprovado")
        certificado, arquivo = self.motor.emitir(resultado.id_certificado, self.assinante(),
                                                 self.saida, HOJE_EMISSAO)
        bruto = arquivo.read_bytes()
        self.assertTrue(bruto.startswith(b"%PDF-1.4"))
        self.assertTrue(bruto.rstrip().endswith(b"%%EOF"))
        texto = b"".join(zlib.decompress(m) for m in
                         re.findall(rb"stream\n(.*?)\nendstream", bruto, re.S)).decode("latin-1")
        for trecho in ("00092/2026", "REPROVADO", "703.1208", "62P_POSICAO_1",
                       "Jo\xe3o Carlos Gomes de Oliveira", "0,4295522"):
            self.assertIn(trecho, texto)
        self.assertEqual(arquivo.name, "Certificado_00092-2026_703.1208_REPROVADO.pdf")
        self.assertTrue((self.saida / "historico_emissoes.csv").exists())

    def test_consultas_com_join(self):
        self.importar("aprovado")
        self.importar("reprovado")
        historico = self.motor.historico()
        self.assertEqual({(h["codigo_tag"], h["parecer"]) for h in historico},
                         {("703.1305", "APROVADO"), ("703.1208", "REPROVADO")})
        self.assertEqual(self.motor.estatisticas()["ensaios"], 2)
        self.assertIn("INNER JOIN medicoes", app.MotorCertificados.SQL_RESULTADOS)

    def test_zona_de_incerteza(self):
        resultado = self.importar("aprovado")
        certificado = self.motor.consultar(resultado.id_certificado)
        self.assertEqual(certificado.pontos_na_zona_de_incerteza(), ["13P_DIAMETRO_2"])


class TestScriptSQL(unittest.TestCase):
    def test_banco_criado_pelo_03_banco_sql_abre_na_aplicacao(self):
        with tempfile.TemporaryDirectory() as pasta:
            caminho = Path(pasta) / "via_script.db"
            import sqlite3
            conexao = sqlite3.connect(caminho)
            conexao.executescript((RAIZ / "03_banco.sql").read_text(encoding="utf-8"))
            conexao.close()
            banco = app.BancoCalibracao(caminho)  # esquema já completo: nada a migrar
            try:
                motor = app.MotorCertificados(banco)
                pareceres = {h["codigo_tag"]: h["parecer"] for h in motor.historico()}
                self.assertEqual(pareceres, {"703.1208": "REPROVADO", "703.1305": "APROVADO"})
                # a leitura pelo DAO da AV03 recalcula erro/status e confere com o gravado
                self.assertEqual(len(banco.medicoes.listar()), 28)
            finally:
                banco.fechar()


class TestLinhaDeComando(BaseComArquivos):
    def executar(self, *argumentos: str) -> subprocess.CompletedProcess:
        comando = [sys.executable, str(RAIZ / "07_gerador_certificado.py"), "--cli",
                   "--banco", str(self.pasta / "cli.db"), "--saida", str(self.saida), *argumentos]
        ambiente = dict(os.environ, PYTHONIOENCODING="utf-8")
        return subprocess.run(comando, capture_output=True, text=True, encoding="utf-8",
                              env=ambiente, timeout=60)

    def test_cli_aprovado(self):
        processo = self.executar("--planilha", str(self.arquivos["aprovado_registro"]),
                                 "--mmc", str(self.arquivos["aprovado_mmc"]))
        self.assertEqual(processo.returncode, 0, processo.stdout + processo.stderr)
        self.assertIn("RESULTADO FINAL: APROVADO (14 de 14", processo.stdout)
        self.assertEqual(len(list(self.saida.glob("Certificado_*_703.1305_APROVADO.pdf"))), 1)

    def test_cli_bloqueado(self):
        processo = self.executar("--planilha", str(self.arquivos["bloqueado_registro"]))
        self.assertEqual(processo.returncode, 3)
        self.assertIn("RESULTADO FINAL: BLOQUEADO", processo.stdout)


if __name__ == "__main__":
    unittest.main()
