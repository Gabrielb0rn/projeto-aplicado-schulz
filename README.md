# Automação da Emissão de Certificados de Calibração — Schulz S.A.

Projeto Aplicado I — UniSENAI Florianópolis · Empresa parceira: **Schulz S.A.**

Sistema que lê as planilhas de calibração da Schulz (export da máquina de medição por coordenadas e
planilha de registro), aplica as regras de saneamento, grava os ensaios num banco SQLite e emite o
certificado de calibração em PDF com parecer APROVADO ou REPROVADO. Ele elimina as três digitações manuais
que hoje separam o relatório da MMC do certificado final.

## Equipe

- Gabriel Oliveira Born
- Gustavo Felicio de Lacerda
- Iduilton Junior de Souza Santos
- Mateus Foltran Tomaz
- Mateus Paterno

Docentes: Prof. MSc. Hugo Menezes Barra e Prof. Rodrigo Losina

## Entregas

| Entrega | Conteúdo | Arquivos |
|---|---|---|
| AV01 | Identificação do problema, requisitos e regras de negócio | `docs/AV01_PA1_Tema01_Requisitos.pdf` |
| AV02 | Modelagem do banco de dados | `01_estrutura.md`, `02_dicionario.md`, `03_banco.sql`, `docs/AV02_PA1_Tema02_Modelagem_BD.pdf` |
| AV03 | MVP Parte 1: classes POO em Python e persistência em SQLite | `04_classes.py`, `05_main.py`, `06_mvp_parte1.md`, `docs/AV03_MVP_Parte1.pdf` |
| AV04 | MVP final: ingestão das planilhas, certificado em PDF e executável | `07_gerador_certificado.py`, `08_mvp_final_manual.md`, `build_exe.py`, `build_exe.bat`, `docs/AV04_MVP_Final.pdf` |
| AV05 | Pitch técnico-comercial e vídeo de demonstração | `09_pitch_schulz.pdf`, `09_pitch_schulz.pptx`, `10_roteiro_pitch_video.md` (link do vídeo e divisão de papéis), `ferramentas/consultar_banco.py` |

## Como usar

**Executável (Windows):** dê dois cliques em `Schulz_Calibracao.exe`. Ele não precisa de instalação. O
manual ilustrado está na seção 4 do [`08_mvp_final_manual.md`](08_mvp_final_manual.md).

**Pelo código (VS Code ou terminal):** é preciso ter Python 3.10 ou superior. Não há dependências externas.

```bash
python 07_gerador_certificado.py
```

Esse comando abre a interface gráfica. Para testar, use as planilhas de `dados_exemplo/`: `01_aprovado_*`,
`02_reprovado_*` (mesmos valores das planilhas reais do dispositivo 703.1208), `03_bloqueado_*` e
`04_dados_sujos_*`.

Modo texto, sem janela:

```bash
python 07_gerador_certificado.py --cli --planilha dados_exemplo/01_aprovado_registro_703.1305.xlsx --mmc dados_exemplo/01_aprovado_mmc_703.1305.xlsx
```

**Testes automatizados** (65 testes, AV03 + AV04):

```bash
python -m unittest discover -s tests -v
```

**Gerar o executável** (requer `pip install pyinstaller`):

```bash
python build_exe.py
```

O script roda os testes, gera `distribuicao/Schulz_Calibracao/Schulz_Calibracao.exe`, testa o `.exe` nos
quatro cenários de exemplo e grava os certificados e a evidência do build em
`distribuicao/Schulz_Calibracao/resultados/`. Os detalhes estão na seção 3 do manual.

**Conferir o banco direto, sem a interface** (AV05): mostra a integridade referencial, o histórico montado com
`JOIN`, as medições gravadas e o log de saneamento de um instrumento.

```bash
python ferramentas/consultar_banco.py --banco distribuicao/Schulz_Calibracao/banco_schulz_mvp.db --tag 703.1311
```

**Demonstração da AV03** (terminal): `python 05_main.py`

## Estrutura

```text
01_estrutura.md             Estrutura do banco SQLite e diagrama ER (AV02)
02_dicionario.md            Dicionário de dados (AV02)
03_banco.sql                DDL, dados de teste e consultas com JOIN (AV02)
04_classes.py               Classes de domínio, conexão SQLite e DAOs (AV03)
05_main.py                  Demonstração da AV03 no terminal
06_mvp_parte1.md            Documentação técnica da AV03
07_gerador_certificado.py   ETL das planilhas, motor de certificados, PDF e interface (AV04)
08_mvp_final_manual.md      Arquitetura, build, manual do usuário, testes e conclusões (AV04)
09_pitch_schulz.pdf/.pptx   Pitch técnico-comercial (AV05)
10_roteiro_pitch_video.md   Link do vídeo, divisão de papéis e roteiro do pitch (AV05)
build_exe.py, build_exe.bat Geração e teste do executável (AV04)
assets/                     Ícone da aplicação
dados_exemplo/              Planilhas de exemplo no formato das planilhas da Schulz
ferramentas/                Gerador das planilhas de exemplo e consulta direta ao banco
tests/                      Testes automatizados (unittest)
docs/                       PDFs das entregas e telas usadas no manual
```

Os nomes `04_classes.py` e `07_gerador_certificado.py` seguem o roteiro. Como nomes que começam com dígito
não podem ser usados em `import`, os módulos são carregados com `importlib.import_module`.
