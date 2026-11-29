"""
PROJETO APLICADO I - UniSENAI Florianópolis | Empresa parceira: Schulz S.A.
AV04 - Script de build: gera o Schulz_Calibracao.exe e a pasta de distribuição.

Etapas:
    1. roda os testes automatizados (o build para se algum falhar);
    2. gera as planilhas de exemplo (dados_exemplo/);
    3. empacota 07_gerador_certificado.py + 04_classes.py com o PyInstaller
       (arquivo único, sem console, com o Python e o Tcl/Tk embutidos);
    4. monta distribuicao/Schulz_Calibracao/ com o .exe, as planilhas de exemplo
       e o LEIA-ME;
    5. executa o .exe gerado nos quatro cenários de teste (modo --cli) e grava os
       certificados em distribuicao/Schulz_Calibracao/resultados/, junto com a
       evidência do build (evidencia_build.txt).

Requisito só para gerar o executável (o .exe em si não precisa de nada instalado):
    python -m pip install pyinstaller
Uso:
    python build_exe.py            (ou dê dois cliques em build_exe.bat)
"""
from __future__ import annotations

import hashlib
import platform
import shutil
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path

RAIZ = Path(__file__).resolve().parent
NOME = "Schulz_Calibracao"
DISTRIBUICAO = RAIZ / "distribuicao" / NOME
CENARIOS = (  # (descrição, planilha de registro, export da MMC, resultado esperado)
    ("Reprovado - dados reais do dispositivo 703.1208", "02_reprovado_registro_703.1208.xlsx",
     "02_reprovado_mmc_703.1208.xlsx", "REPROVADO"),
    ("Aprovado - dispositivo 703.1305", "01_aprovado_registro_703.1305.xlsx",
     "01_aprovado_mmc_703.1305.xlsx", "APROVADO"),
    ("Bloqueado pela RN07 - dispositivo 703.1310", "03_bloqueado_rn07_registro_703.1310.xlsx",
     None, "BLOQUEADO"),
    ("Dados sujos saneados - dispositivo 703.1311", "04_dados_sujos_registro_703.1311.xlsx",
     None, "APROVADO"),
)

LEIA_ME = """SCHULZ S.A. - EMISSÃO DE CERTIFICADOS DE CALIBRAÇÃO (MVP)
Projeto Aplicado I - UniSENAI Florianópolis

COMO USAR
1. Dê dois cliques em Schulz_Calibracao.exe (não precisa instalar nada).
   Na primeira execução o Windows pode mostrar "O Windows protegeu o computador",
   porque o programa não tem assinatura digital: clique em "Mais informações" e
   depois em "Executar assim mesmo".
2. Passo 1: em "Planilha de registro da calibração" escolha a planilha .xlsx do
   instrumento. Se houver, escolha também o export da MMC/Calypso (aba Report).
   Clique em "Importar e validar".
3. Passo 2: confira o parecer (APROVADO / REPROVADO) e os parâmetros.
   Se aparecer BLOQUEADO, leia as pendências: nada foi gravado.
4. Passo 3: escolha o signatário autorizado e clique em "Emitir certificado (PDF)".

ARQUIVOS DESTA PASTA
- Schulz_Calibracao.exe ... a aplicação (Python, SQLite e interface embutidos)
- dados_exemplo\\ ......... planilhas de exemplo (aprovado, reprovado, bloqueado, dados sujos)
- resultados\\ ............ certificados em PDF gerados nos testes do build,
                            historico_emissoes.csv e evidencia_build.txt
- banco_schulz_mvp.db ..... banco SQLite (criado na primeira execução)

Para começar do zero, apague banco_schulz_mvp.db e a pasta resultados.
Modo texto (para testes): Schulz_Calibracao.exe --cli --planilha arquivo.xlsx
  [--mmc report.xlsx]; a saída é gravada em resultados\\execucao_cli.txt.
"""


def etapa(texto: str) -> None:
    print(f"\n=== {texto}")


def executar(comando: list[str], **opcoes) -> subprocess.CompletedProcess:
    print("   $", " ".join(str(c) for c in comando))
    return subprocess.run(comando, cwd=RAIZ, **opcoes)


def sha256(caminho: Path) -> str:
    return hashlib.sha256(caminho.read_bytes()).hexdigest()


def main() -> int:
    inicio = time.time()
    try:
        import PyInstaller
    except ImportError:
        print("PyInstaller não está instalado. Rode:  python -m pip install pyinstaller")
        return 1

    etapa("1/5 Testes automatizados")
    if executar([sys.executable, "-m", "unittest", "discover", "-s", "tests"]).returncode != 0:
        print("Build interrompido: há testes falhando.")
        return 1

    etapa("2/5 Planilhas de exemplo")
    executar([sys.executable, "ferramentas/gerar_planilhas_exemplo.py"], check=True)

    etapa(f"3/5 PyInstaller {PyInstaller.__version__}")
    separador = ";" if sys.platform == "win32" else ":"
    comando = [sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean", "--onefile",
               "--windowed", "--name", NOME, "--paths", str(RAIZ),
               "--hidden-import", "04_classes",
               "--icon", str(RAIZ / "assets" / "schulz.ico"),
               "--add-data", f"{RAIZ / 'assets' / 'schulz.ico'}{separador}assets",
               "--distpath", str(RAIZ / "dist"), "--workpath", str(RAIZ / "build"),
               "--specpath", str(RAIZ / "build"), "07_gerador_certificado.py"]
    if executar(comando).returncode != 0:
        print("Falha no PyInstaller.")
        return 1
    exe_gerado = RAIZ / "dist" / f"{NOME}.exe"

    etapa("4/5 Pasta de distribuição")
    if DISTRIBUICAO.exists():
        shutil.rmtree(DISTRIBUICAO)
    (DISTRIBUICAO / "dados_exemplo").mkdir(parents=True)
    exe = DISTRIBUICAO / f"{NOME}.exe"
    shutil.copy2(exe_gerado, exe)
    for planilha in sorted((RAIZ / "dados_exemplo").glob("*.xlsx")):
        shutil.copy2(planilha, DISTRIBUICAO / "dados_exemplo" / planilha.name)
    (DISTRIBUICAO / "LEIA-ME.txt").write_text(LEIA_ME, encoding="utf-8-sig")
    print(f"   {exe} ({exe.stat().st_size / 1024 / 1024:.1f} MB)")

    etapa("5/5 Teste do executável gerado (modo --cli)")
    resultados = DISTRIBUICAO / "resultados"
    linhas = []
    tudo_certo = True
    for descricao, planilha, mmc, esperado in CENARIOS:
        argumentos = [str(exe), "--cli", "--planilha", str(DISTRIBUICAO / "dados_exemplo" / planilha)]
        if mmc:
            argumentos += ["--mmc", str(DISTRIBUICAO / "dados_exemplo" / mmc)]
        saida_cli = resultados / "execucao_cli.txt"
        tamanho_antes = saida_cli.stat().st_size if saida_cli.exists() else 0
        processo = subprocess.run(argumentos, cwd=DISTRIBUICAO, timeout=180)
        texto = saida_cli.read_text(encoding="utf-8")[tamanho_antes:] if saida_cli.exists() else ""
        final = next((l for l in texto.splitlines() if l.startswith("RESULTADO FINAL")), "sem saída")
        ok = esperado in final
        tudo_certo &= ok
        linhas.append(f"[{'OK' if ok else 'FALHOU'}] {descricao}: {final} (código de saída "
                      f"{processo.returncode})")
        print("  ", linhas[-1])

    pdfs = sorted(p.name for p in resultados.glob("*.pdf"))
    evidencia = [
        "EVIDÊNCIA DE BUILD - Schulz_Calibracao.exe",
        f"Gerado em ............: {datetime.now():%d/%m/%Y %H:%M:%S}",
        f"Sistema ..............: {platform.platform()}",
        f"Python ...............: {platform.python_version()} ({platform.architecture()[0]})",
        f"PyInstaller ..........: {PyInstaller.__version__} (--onefile --windowed)",
        f"Executável ...........: {exe.name} - {exe.stat().st_size:,} bytes".replace(",", "."),
        f"SHA-256 ..............: {sha256(exe)}",
        f"Duração do build .....: {time.time() - inicio:.0f} s",
        "",
        "Execução do .exe gerado nos cenários de teste:",
        *[f"  {l}" for l in linhas],
        "",
        "Certificados emitidos:",
        *[f"  {p}" for p in pdfs],
        "",
        "Saída completa de cada execução: execucao_cli.txt",
    ]
    (resultados / "evidencia_build.txt").write_text("\n".join(evidencia) + "\n", encoding="utf-8-sig")
    print("\n" + "\n".join(evidencia))
    return 0 if tudo_certo else 1


if __name__ == "__main__":
    sys.exit(main())
