# AV04 - Finalização do MVP e geração do executável

Ingestão automatizada de planilhas, emissão de certificados de calibração e empacotamento da aplicação

- Projeto Aplicado I, UniSENAI Florianópolis. Empresa parceira: Schulz S.A.
- Docentes: Prof. MSc. Hugo Menezes Barra e Prof. Rodrigo Losina
- Equipe: Gabriel Oliveira Born, Gustavo Felicio de Lacerda, Iduilton Junior de Souza Santos, Mateus Foltran Tomaz e Mateus Paterno
- Repositório: <https://github.com/Gabrielb0rn/projeto-aplicado-schulz>

---

## 1. Objetivo e entregáveis

Na AV01 mapeamos o processo de emissão de certificados da Schulz e escrevemos os requisitos e as regras de
higienização dos dados. Na AV02 modelamos o banco. Na AV03 construímos as classes em Python com
persistência em SQLite. Nesta última etapa juntamos tudo num programa que o técnico de metrologia usa sem
abrir terminal nem VS Code: ele escolhe as planilhas, confere o resultado e emite o certificado em PDF.

| Item do roteiro | Onde está | O que tem dentro |
|---|---|---|
| 1. Módulo integrado de ingestão (ETL) e gerador de certificados | `07_gerador_certificado.py` | leitura das planilhas `.xlsx`, saneamento com as regras da AV01, gravação no SQLite pelas classes da AV03, consulta com `JOIN`, parecer APROVADO/REPROVADO, PDF do certificado e interface gráfica |
| 2. Executável e evidência de build | `Schulz_Calibracao.exe` + `build_exe.py` / `build_exe.bat` | executável único para Windows; o script de build roda os testes, gera o `.exe`, monta a pasta de distribuição e testa o próprio `.exe` |
| 3. Documentação final e manual | `08_mvp_final_manual.md` (este documento) | arquitetura, guia de build, manual ilustrado, plano de testes e conclusões |

Também entram nesta entrega os arquivos da AV02 que faltavam no repositório (`01_estrutura.md`,
`02_dicionario.md` e `03_banco.sql`), as planilhas de exemplo (`dados_exemplo/`), o gerador dessas
planilhas (`ferramentas/gerar_planilhas_exemplo.py`) e 36 testes automatizados novos
(`tests/test_av04.py`), que somados aos 29 da AV03 dão 65.

Mantivemos as decisões da AV03: Python, só a biblioteca padrão para rodar o programa, e as regras de
negócio citadas pelo número da AV01 no código (RN05, RN07 etc.).

## 2. Arquitetura final integrada

### 2.1 Fluxo ponta a ponta

```mermaid
flowchart TD
    A["Export da MMC / Calypso<br/>(aba Report)"] --> L
    B["Planilha de registro da calibração<br/>(Registro, Importação, Complemento,<br/>Critérios, Protocolo, Padrões)"] --> L
    L["LeitorXlsx<br/>lê o .xlsx com zipfile + XML"] --> E["Extratores<br/>acham os campos pelo rótulo"]
    E --> S["Saneador - regras da AV01, 3.1<br/>nulos, nomes, acentos, vírgula decimal, datas"]
    S --> C["consolidar()<br/>prioridade Report > Importação > Registro"]
    C --> V{"verificar_regras()<br/>RN03, RN07, RN12,<br/>domínio, temperatura"}
    V -- "pendência" --> X["BLOQUEADO<br/>pendências na tela, nada é gravado"]
    V -- "ok" --> T["ServicoIngestao<br/>uma transação só"]
    T --> D[("SQLite<br/>tecnicos, equipamentos, medicoes,<br/>signatarios, certificados, log_saneamento")]
    D --> M["MotorCertificados<br/>consulta com JOIN e parecer (RN05, RN06)"]
    M --> P["GeradorCertificadoPDF<br/>numeração NNNNN/AAAA (RN08)"]
    P --> R["resultados/<br/>Certificado_*.pdf e historico_emissoes.csv"]
    U["Interface gráfica (tkinter)<br/>ou modo --cli"] -. "aciona" .-> L
    U -. "aciona" .-> M
```

O caminho é sempre o mesmo, pela interface gráfica ou pela linha de comando:

1. **Leitura.** O `LeitorXlsx` abre o `.xlsx` como o arquivo ZIP que ele é e lê os XMLs das abas. Não
   usamos biblioteca externa por dois motivos: o executável fica sem dependências e a planilha de
   calibração da Schulz está no formato "Strict" do Excel, que algumas bibliotecas conhecidas não abrem.
2. **Extração.** Os campos são localizados pelo rótulo ("TAG:", "Temperatura ambiente:", "DIMENSION") e
   não pela posição da célula. Se a Schulz inserir uma linha no modelo da planilha, a leitura continua
   funcionando.
3. **Saneamento.** Cada valor passa pelas regras da seção 3.1 da AV01, e cada alteração vira uma linha do
   log com a célula de origem, o valor original, o valor gravado e a regra aplicada (RNF07).
4. **Consolidação.** Quando há o export da MMC, os valores do Report têm prioridade sobre a aba Importação,
   que é uma redigitação manual. Toda substituição fica no log.
5. **Validação.** As regras que impedem o registro (RN03, RN07, RN12, domínio do padrão e faixa de
   temperatura) são conferidas antes de gravar. Se alguma falhar, o ensaio aparece como BLOQUEADO e nada
   vai para o banco.
6. **Gravação.** Técnico, equipamento, medições, certificado (rascunho) e log são gravados numa transação
   só. As medições passam pelas classes `EnsaioCalibracao`, `Medicao` e `ServicoCalibracao` da AV03, que
   aplicam a RN05 (soma algébrica), a RN06 (um ponto reprovado reprova o ensaio) e a RN10 (só metrologista
   ativo registra medição).
7. **Emissão.** O `MotorCertificados` monta o certificado com consultas `JOIN` entre `certificados`,
   `equipamentos`, `tecnicos`, `signatarios` e `medicoes`. Ele calcula o parecer, gera o número sequencial
   e chama o gerador de PDF.

### 2.2 Organização do código

| Arquivo | Camada | Conteúdo |
|---|---|---|
| `04_classes.py` (AV03) | domínio, persistência e serviço | `Tecnico`, `Equipamento`, `Medicao`, `EnsaioCalibracao`; `ConexaoSQLite`; DAOs com CRUD; `RelatorioDAO`; `ServicoCalibracao`; funções de saneamento básicas |
| `07_gerador_certificado.py` (AV04) | ETL, emissão e apresentação | seções 2 a 9: leitor de `.xlsx`, `Saneador`, extratores, `consolidar`, `verificar_regras`, `BancoCalibracao` (extensão do esquema), `ServicoIngestao`, `MotorCertificados`, `DocumentoPDF`, `GeradorCertificadoPDF`, `JanelaPrincipal` (tkinter) e o modo `--cli` |
| `05_main.py` (AV03) | demonstração | script da AV03, mantido sem alteração |
| `build_exe.py` / `build_exe.bat` | build | geração e teste do executável |
| `ferramentas/gerar_planilhas_exemplo.py` | apoio | cria as planilhas de exemplo com a mesma estrutura das planilhas da Schulz |

O `07_gerador_certificado.py` importa o `04_classes.py` e não repete regra nenhuma da AV03. A interface só
chama os serviços (`ServicoIngestao.importar` e `MotorCertificados.emitir`), o que permitiu testar toda a
lógica sem abrir janela.

### 2.3 Banco de dados

O esquema é o da AV03 com uma extensão. As tabelas `tecnicos`, `equipamentos` e `medicoes` continuam como
eram. A AV04 acrescentou `signatarios`, `certificados` e `log_saneamento`, todas previstas no dicionário de
dados da AV01, e colunas novas em `medicoes` (`medida_1`, `medida_2`, `desvio_padrao`, `fonte_dado`) e em
`equipamentos` (`codigo_interno`). As colunas novas entram com `ALTER TABLE`, então um banco criado pela AV03
é atualizado sem perder dados (RNF06). O diagrama e o dicionário completos estão em `01_estrutura.md` e
`02_dicionario.md`.

### 2.4 Regras de negócio aplicadas

| Regra (AV01) | Como ficou na AV04 | Onde no código |
|---|---|---|
| Seção 3.1, nulos | "------", "---", "Não informado", "00/00/0000", célula vazia e erro de fórmula (#VALUE!) viram NULL | `Saneador.texto`, `Saneador.numero`, `Saneador.data` |
| Seção 3.1, caracteres | trim, espaços duplicados, caracteres de controle, acento corrompido ("JosÃ©" vira "José") | `reparar_codificacao`, `Saneador.texto` |
| Seção 3.1, números e datas | "20,4°" vira 20.4; data serial do Excel e "dd/mm/aaaa" viram ISO; a hora malformada da MMC é descartada | `Saneador.numero`, `Saneador.data` |
| Seção 3.1, de-para | Characteristic = DIMENSION = Parâmetro avaliado; "62P_DIÂMETRO 1" vira "62P_DIAMETRO_1" | `_criar_ponto`, `Saneador.parametro` |
| Seção 3.1, prioridade de fonte | Report > Importação > Registro, com log de cada substituição | `consolidar` |
| Seção 3.1, valor composto do padrão | "700 x 1000 x 600" separado em curso X, Y e Z | `ExtratorPlanilhaRegistro._padrao_mmc` |
| Reconciliação de nomes | "José A. Rosa Jr" (Report) = "Jose Alcides Rosa Junior" (Complemento) | `mesmo_nome`, `consolidar` |
| RN03 | padrão com calibração vencida na data da medição bloqueia o registro | `verificar_regras` |
| RN04 | só signatário cadastrado e ativo assina | `MotorCertificados.pendencias_emissao` |
| RN05 | APROVADO se nominal + Tol.- ≤ valor obtido ≤ nominal + Tol.+ | `Medicao.status` (AV03) |
| RN06 | um parâmetro reprovado reprova o instrumento; reprovado não atualiza a data de calibração | `EnsaioCalibracao.parecer`, `ServicoCalibracao` (AV03), `SQL_PARECER` |
| RN07 | Medida 1 e Medida 2 não podem diferir mais que 10 x a resolução do padrão | `verificar_regras` |
| RN08 | número NNNNN/AAAA automático, nunca repetido, continuando depois do último usado na planilha | `MotorCertificados._proximo_sequencial` |
| RN10 | só metrologista ativo registra medição | `ServicoCalibracao.registrar_ensaio` (AV03) |
| RN12 / RF13 | campo obrigatório pendente bloqueia o registro e a emissão | `verificar_regras`, `pendencias_emissao` |
| RF14 | reimpressão com o mesmo número e signatário | `MotorCertificados.emitir` |
| RNF07 | log de saneamento gravado por ensaio, consultável na tela e exportável | tabela `log_saneamento`, aba 3 da interface |

### 2.5 O que as planilhas reais revelaram

Testamos o programa com as planilhas originais da Schulz (`Registro MMC.xlsx` e
`Planilha do Software com a Calibração do Dispositivo.xlsx`, dispositivo 703.1208). Além de chegar ao mesmo
resultado do certificado da planilha (8 de 14 parâmetros conformes, as seis posições fora da tolerância),
o programa apontou três problemas que hoje passam despercebidos:

1. **Deviation do Report que não confere.** Nas células F14, F18 e F25 do Report, o "Deviation" exportado
   é diferente de Actual - Nominal (na F25, por exemplo, o Report traz 0,1316897 e a conta dá 0,1326897).
   Como o erro é sempre recalculado a partir dos valores medidos, o certificado não herda essa diferença, e
   o aviso fica registrado.
2. **Fórmula da planilha que reprova diâmetros aprovados.** Nas colunas auxiliares da aba Registro, a
   fórmula da tolerância inferior é `SE((Média - U) < (Nominal - Tol.-); "Rep")`. Como a Tol.- já é gravada
   com sinal negativo (-0,01), a conta vira Nominal + 0,01 e marca "Rep" em diâmetros que estão dentro da
   tolerância. Exemplo: no 62P_DIÂMETRO_1 a média é 6,0787 e a faixa é de 6,065 a 6,085, mas a célula M32
   mostra "Rep". O programa aplica a RN05 com o sinal certo e aprova esses diâmetros.
3. **Datas diferentes para o mesmo ensaio.** O Report foi gerado em 13/08/2026 e a calibração está
   registrada em 26/08/2026. O programa mantém a data da calibração registrada e avisa a diferença.

A planilha da Schulz também compara o valor obtido com a incerteza de medição (U). Mantivemos a RN05 da AV01
como critério de aprovação. Quando um parâmetro aprovado fica a menos de U de um limite, o certificado e a
tela mostram um aviso de atenção.

## 3. Guia de geração do executável (build)

### 3.1 Pré-requisitos

- Windows 10 ou 11, 64 bits.
- Python 3.10 ou mais novo no PATH (usamos o 3.11.9).
- PyInstaller, só para gerar o executável: `python -m pip install pyinstaller` (usamos o 6.22.3).

Quem só vai usar o programa não precisa de nada disso: o `.exe` já traz o Python, o SQLite e a interface
embutidos.

### 3.2 Comandos

Na pasta do projeto, dê dois cliques em `build_exe.bat` ou rode:

```bash
python -m pip install pyinstaller
python build_exe.py
```

O script executa cinco etapas e para se alguma falhar:

1. roda os 65 testes automatizados;
2. gera as planilhas de exemplo em `dados_exemplo/`;
3. chama o PyInstaller com `--onefile` (um arquivo só), `--windowed` (sem janela de console),
   `--hidden-import 04_classes` (o módulo é carregado por `importlib`, que o PyInstaller não detecta
   sozinho), `--icon` e `--add-data` para o ícone;
4. monta `distribuicao/Schulz_Calibracao/` com o `.exe`, as planilhas de exemplo e o `LEIA-ME.txt`;
5. executa o `.exe` gerado nos quatro cenários de teste, em modo `--cli`, e grava os certificados, a saída
   de cada execução e o `evidencia_build.txt` em `distribuicao/Schulz_Calibracao/resultados/`.

### 3.3 Resultado

```text
distribuicao/Schulz_Calibracao/
├── Schulz_Calibracao.exe        executável único (cerca de 12 MB)
├── LEIA-ME.txt                  instruções rápidas
├── banco_schulz_mvp.db          banco SQLite (criado na primeira execução)
├── dados_exemplo/               planilhas de exemplo (aprovado, reprovado, bloqueado, dados sujos)
└── resultados/
    ├── Certificado_00092-2026_703.1208_REPROVADO.pdf
    ├── Certificado_00093-2026_703.1305_APROVADO.pdf
    ├── Certificado_00094-2026_703.1311_APROVADO.pdf
    ├── historico_emissoes.csv   resumo das emissões (abre no Excel)
    ├── execucao_cli.txt         saída completa das execuções de teste
    └── evidencia_build.txt      versões, tamanho, SHA-256 do .exe e resultado de cada cenário
```

O conteúdo do `evidencia_build.txt` da versão entregue está no Apêndice A.

### 3.4 Problemas conhecidos

- **"O Windows protegeu o computador" (SmartScreen).** Aparece porque o executável não tem assinatura
  digital. Clique em "Mais informações" e em "Executar assim mesmo".
- **Antivírus.** Executáveis `--onefile` do PyInstaller às vezes são retidos por antivírus. Nesse caso,
  rode `python 07_gerador_certificado.py`, que é o mesmo programa.
- **Primeira abertura mais lenta.** O `--onefile` descompacta o Python numa pasta temporária ao abrir, o que
  leva cerca de 3 segundos.

## 4. Manual de uso para o técnico da Schulz

### 4.1 Abrir o programa

Dê dois cliques em `Schulz_Calibracao.exe`. A tela tem três abas: **1. Importar e emitir**, **2. Histórico
de certificados** e **3. Log de saneamento**. O banco de dados e a pasta `resultados` ficam ao lado do
executável.

![Tela inicial](docs/telas/01_tela_inicial.png)

### 4.2 Passo 1: escolher as planilhas e importar

1. Em **Planilha de registro da calibração**, clique em **Procurar...** e escolha a planilha `.xlsx` do
   instrumento (a que tem as abas Registro, Importação e Complemento). Este campo é obrigatório.
2. Em **Export da MMC / Calypso**, escolha o arquivo exportado pela máquina (aba Report). É opcional, mas
   recomendado: com ele os valores vêm direto da máquina, sem passar pela digitação da aba Importação.
3. Clique em **Importar e validar**.

Se os dois arquivos forem escolhidos nos campos trocados, o programa reconhece cada um pelas abas.
Arquivos `.xls` antigos, corrompidos ou de outro tipo são recusados com uma mensagem explicando o motivo.

### 4.3 Passo 2: conferir o resultado

O programa mostra os dados do ensaio, a tabela com as duas medidas, o valor obtido, o erro e o status de cada
parâmetro, e o quadro do parecer:

- **APROVADO** (verde): todos os parâmetros estão dentro da tolerância.
- **REPROVADO** (vermelho): pelo menos um parâmetro está fora. Os reprovados aparecem em vermelho na tabela.
- **BLOQUEADO** (laranja): há uma pendência que impede o registro. Nada foi gravado no banco.

A faixa amarela embaixo da tabela lista o que aconteceu na importação: quantas medições foram gravadas,
avisos (dados divergentes que não bloqueiam) e, no caso de bloqueio, as pendências.

![Ensaio reprovado importado das planilhas do dispositivo 703.1208](docs/telas/02_importacao_reprovado.png)

Exemplo de bloqueio: no ensaio abaixo a Medida 1 e a Medida 2 do 62P_DIAMETRO_1 diferem mais do que a
repetitividade permite (RN07). O programa pede uma nova medição e não grava o ensaio.

![Ensaio bloqueado pela RN07](docs/telas/06_bloqueado_rn07.png)

Se a mesma planilha for importada de novo, o programa avisa que o ensaio já estava no banco e mostra os
dados gravados, sem duplicar nada.

### 4.4 Passo 3: emitir o certificado

1. Em **Signatário autorizado**, escolha quem vai assinar. A lista vem da aba Protocolo das planilhas.
2. Clique em **Emitir certificado (PDF)**. O programa gera o número na sequência (por exemplo,
   00092/2026), grava o PDF na pasta `resultados` e pergunta se você quer abrir o arquivo.
3. Depois de emitido, o botão passa a se chamar **Reimprimir certificado (PDF)**: ele gera o PDF de novo com
   o mesmo número e o mesmo signatário.

![Certificado aprovado emitido](docs/telas/04_emitido_aprovado.png)

O certificado tem a identificação do instrumento, o padrão utilizado com a rastreabilidade, o procedimento,
a tabela de resultados, a incerteza expandida, o parecer em destaque e as assinaturas do técnico executante
e do signatário.

![Certificado em PDF](docs/telas/09_certificado_pdf.png)

### 4.5 Histórico de certificados

A aba 2 lista todos os ensaios do banco, com número, situação (RASCUNHO ou EMITIDO), parecer e quantidade de
parâmetros reprovados. O topo mostra o total de certificados emitidos, aprovados e reprovados e a taxa de
reprovação. Dê dois cliques num ensaio para conferi-lo na aba 1 ou emitir um rascunho. **Abrir PDF** abre o
certificado já emitido.

![Histórico de certificados](docs/telas/07_historico.png)

### 4.6 Log de saneamento

A aba 3 mostra, para o ensaio aberto, cada dado que o programa alterou: arquivo, célula, valor original,
valor gravado e a regra aplicada. É o registro que a qualidade e a auditoria consultam (RNF07). O botão
**Exportar log (.txt)** grava uma cópia na pasta `resultados`.

![Log de saneamento](docs/telas/05_log_saneamento.png)

### 4.7 Mensagens mais comuns

| Mensagem | O que fazer |
|---|---|
| "RN07: ... a diferença passa do limite de repetitividade" | refazer a medição do parâmetro na MMC |
| "RN03: o padrão ... estava com a calibração vencida" | calibrar o padrão e refazer o ensaio |
| "RN12: campo obrigatório pendente de preenchimento: ..." | completar o campo indicado na planilha (aba Complemento ou Registro) |
| "Padrão utilizado fora do domínio {1, 2, 3, 4}" | corrigir o código do padrão na aba Registro |
| "O export da MMC é do instrumento X, mas a planilha de registro é do Y" | escolher os arquivos do mesmo instrumento |
| "... está no formato antigo .xls" | abrir no Excel e salvar como `.xlsx` |
| "Emissão bloqueada (RN12): selecione o signatário autorizado (RN04)" | escolher o signatário antes de emitir |
| "Não foi possível gravar ... Se o PDF estiver aberto em outro programa, feche-o" | fechar o PDF e emitir de novo |

### 4.8 Modo texto (para testes)

O mesmo programa roda sem janela, o que permite automatizar testes:

```bash
python 07_gerador_certificado.py --cli --planilha registro.xlsx --mmc report.xlsx
Schulz_Calibracao.exe --cli --planilha registro.xlsx --mmc report.xlsx
```

Outras opções: `--signatario "Nome"`, `--sem-emitir`, `--banco arquivo.db` e `--saida pasta`. O código de
saída é 0 quando o certificado foi emitido (aprovado ou reprovado), 2 em erro de importação, 3 quando o
ensaio foi bloqueado e 4 quando a emissão foi recusada. No `.exe`, a saída de texto vai para
`resultados/execucao_cli.txt`.

## 5. Plano de testes e resultados

Testamos em quatro níveis: testes automatizados do código, execução do `.exe` gerado, uso da interface com as
planilhas reais e teste manual do `.exe` numa máquina virtual (seção 5.3).

### 5.1 Casos de teste

| Caso | Entrada | Regra | Esperado | Obtido | Situação |
|---|---|---|---|---|---|
| CT01 | planilhas reais da Schulz, dispositivo 703.1208 (Report + registro) | RN05, RN06 | REPROVADO, 8 de 14 conformes, seis posições reprovadas | REPROVADO, 8 de 14; 62P, 13P e 106P_POSICAO_1 e _2 reprovados | aprovado |
| CT02 | exemplo 703.1305 com export da MMC | RN05, RN02 | APROVADO 14/14; última calibração atualizada; próxima em 18/01/2027 | APROVADO 14/14; data atualizada; próxima 18/01/2027 | aprovado |
| CT03 | exemplo 703.1305 com "6,0786" redigitado na Importação | prioridade de fonte (AV01 3.1) | vale o 6,0768 do Report, com log na célula Importação!F9 | 6,0768 gravado; log "substituído pelo Report" | aprovado |
| CT04 | exemplo 703.1310 com Medida 1 = 6,0768 e Medida 2 = 6,0812 | RN07 | BLOQUEADO, nada gravado | BLOQUEADO; 0 registros em todas as tabelas | aprovado |
| CT05 | padrão com próxima calibração antes da data do ensaio | RN03 | BLOQUEADO | pendência RN03 | aprovado |
| CT06 | matrícula "------" e data "00/00/0000" | RN12, nulos | BLOQUEADO, campos listados como pendentes | pendências de matrícula e data | aprovado |
| CT07 | padrão utilizado = 7 e temperatura "31,5°" | domínio, faixa de ensaio | BLOQUEADO | duas pendências | aprovado |
| CT08 | exemplo 703.1311 com dados sujos (acentos corrompidos, espaços, sentinelas, vírgula decimal, data em texto) | AV01 3.1 | importa limpo, com cada correção no log | "Usinagem I", "José..." reconciliado com o técnico já cadastrado, APROVADO 14/14 | aprovado |
| CT09 | mesma planilha importada duas vezes | deduplicação | não duplica | segunda importação reconhecida, mesmas 14 medições | aprovado |
| CT10 | export da MMC de outro instrumento | consistência | recusa | erro citando 703.1208 | aprovado |
| CT11 | arquivo `.xls`, arquivo corrompido, planilha sem as abas, export da MMC sozinho | UC01 3a | recusa com motivo | quatro mensagens específicas | aprovado |
| CT12 | emissão sem signatário e com signatário inativo | RN04, RN12 | recusa | "selecione o signatário" / "signatário inativo" | aprovado |
| CT13 | emitir o 703.1208 (planilha já usou 00091/2026) e depois o 703.1305 | RN08 | 00092/2026 e 00093/2026 | 00092/2026 e 00093/2026 | aprovado |
| CT14 | reemitir um certificado | RF14 | mesmo número, sem contar emissão nova | mesmo número e arquivo; 1 emitido | aprovado |
| CT15 | conteúdo do PDF | RNF05 | número, parecer, TAG, parâmetros, valores e signatário no PDF | todos encontrados no PDF | aprovado |
| CT16 | banco criado pelo `03_banco.sql` aberto pela aplicação | integração SQLite | abre sem migração; DAO da AV03 lê as 28 medições | pareceres e leitura corretos | aprovado |
| CT17 | `Schulz_Calibracao.exe --cli` nos quatro cenários | executável | REPROVADO, APROVADO, BLOQUEADO, APROVADO | idem (Apêndice A) | aprovado |
| CT18 | `Schulz_Calibracao.exe` com as planilhas reais, pela interface | executável | importa e mostra REPROVADO | figura abaixo | aprovado |

![Executável aberto com as planilhas reais da Schulz](docs/telas/08_executavel_planilhas_reais.png)

### 5.2 Testes automatizados

```bash
python -m unittest discover -s tests -v
```

| Classe de teste | Testes | O que cobre |
|---|---|---|
| AV03 (`tests/test_mvp.py`) | 29 | domínio, encapsulamento, CRUD, integridade referencial, RN06 e RN10 |
| `TestLeituraXlsx` | 6 | leitura por rótulo, export da MMC, `.xls`, arquivo corrompido, abas faltando e planilhas reais |
| `TestSaneamento` | 6 | acentos corrompidos, nomes abreviados, rótulos equivalentes, datas, números, sentinelas, média e desvio padrão |
| `TestIngestao` | 13 | CT02 a CT11 |
| `TestEmissao` | 8 | CT12 a CT15, consultas com JOIN e zona de incerteza |
| `TestScriptSQL` | 1 | CT16 |
| `TestLinhaDeComando` | 2 | modo `--cli` aprovado e bloqueado |
| **Total** | **65** | |

O teste com as planilhas reais (CT01) só roda quando a variável `SCHULZ_PLANILHAS` aponta para a pasta onde
elas estão, porque não publicamos os arquivos originais da Schulz no repositório. Sem a variável, ele é
pulado; os outros 64 não dependem de nada externo. Resultado na nossa máquina, com a variável definida:

```text
Ran 65 tests in 2.836s

OK
```

### 5.3 Teste manual em máquina virtual (Windows Sandbox)

Em 29/11/2026 testamos o `.exe` no Windows Sandbox, uma máquina virtual descartável do Windows 11 que não traz
Python, com a rede desativada. Extraímos o ZIP, apagamos o banco do pacote para começar do zero e usamos as
planilhas de `dados_exemplo`. Os 14 prints, com a hora em cada um, estão no ZIP da entrega, na pasta
`evidencias_teste_windows_sandbox`.

| Caso | O que fizemos | Obtido | Situação |
|---|---|---|---|
| VM01 | abrir o `.exe` sem instalar nada | a interface abriu | aprovado |
| VM02 | emitir o certificado do exemplo 01 (703.1305) | certificado 00001/2026 em PDF, APROVADO 14/14 | aprovado |
| VM03 | reimportar o exemplo 01 com as planilhas trocadas de campo | o programa identificou as duas pelo conteúdo e não duplicou o ensaio | aprovado |
| VM04 | escolher duas planilhas de registro | importação recusada; o histórico continuou com 2 ensaios | aprovado |
| VM05 | importar e emitir o exemplo 02 (703.1208) | certificado 00092/2026, REPROVADO, 8 de 14 conformes | aprovado |
| VM06 | conferir o histórico e o log de saneamento | 2 certificados, taxa de reprovação de 50%; log do exemplo 01 exibido | aprovado |
| VM07 | ver a tabela de parâmetros da aba 1 na janela em tamanho reduzido | só o cabeçalho aparece; com a janela maximizada, as linhas aparecem, com rolagem | limitação |

O exemplo 01 recebeu o número 00001 porque o banco estava vazio e a planilha dele não traz um certificado
anterior. A do exemplo 02 traz o 00091/2026, e por isso o seguinte foi o 00092/2026.

**Limitação conhecida (VM07):** em janelas ou telas de pouca altura, a tabela pode ficar sem espaço para as
linhas. Recomendamos usar o programa maximizado. O cálculo e o certificado em PDF não são afetados. Não
testamos em telas menores, como 1366 × 768.

![Pasta do executável extraída no Windows Sandbox](docs/telas/10_sandbox_pasta.jpg)

![Exemplo aprovado, com as planilhas trocadas de campo](docs/telas/11_sandbox_aprovado.jpg)

![Importação recusada: dois arquivos do mesmo tipo](docs/telas/12_sandbox_erro_mesmo_tipo.jpg)

![Histórico com os dois certificados emitidos no Windows Sandbox](docs/telas/13_sandbox_historico.jpg)

![Exemplo reprovado, com a janela maximizada](docs/telas/14_sandbox_reprovado.jpg)

## 6. Conclusões do projeto

O problema da Schulz, levantado na AV01, era emitir certificados com três digitações manuais dos mesmos
números (Report, Importação e Registro), planilhas soltas e nenhuma base central. Ao longo das quatro
entregas:

- **AV01:** mapeamos o processo e as planilhas, catalogamos as anomalias de dados e escrevemos as regras de
  saneamento, os requisitos e as regras de negócio que guiaram o resto do projeto.
- **AV02:** modelamos o banco relacional até a 3FN.
- **AV03:** implementamos as classes de domínio com validação e a persistência em SQLite.
- **AV04:** juntamos tudo num executável que lê as planilhas como a Schulz já as produz, aplica as regras e
  emite o certificado.

Na prática, o técnico deixa de redigitar valores: o programa lê direto o export da máquina, e a aba
Importação passa a servir só de conferência. Cada certificado tem número automático, fica registrado no
histórico, e as correções feitas nos dados ficam no log para a auditoria.

O teste com as planilhas reais mostrou o valor disso: o programa achou três Deviation inconsistentes no
Report e uma fórmula da planilha que marca como reprovados diâmetros que estão dentro da tolerância. São
erros que hoje passam despercebidos e que um certificado montado à mão herdaria.

O que ficou fora do MVP e seria o próximo passo:

- login por perfil (RNF04) e assinatura digital do signatário (RF10); hoje o signatário é escolhido numa
  lista;
- cálculo da incerteza pelos componentes do GUM (RF08 e RN11); hoje o valor de U e k é lido da planilha;
- telas de cadastro de departamentos, padrões e critérios de aceitação (RF02, RF03 e RF05); hoje esses
  dados vêm das planilhas;
- relatório estatístico em PDF (RF12, UC06); hoje a aba de histórico mostra os totais e a taxa de
  reprovação, e o `historico_emissoes.csv` abre no Excel;
- cancelamento de certificado com motivo (RN09).

## Apêndice A - Evidência de build

Conteúdo de `distribuicao/Schulz_Calibracao/resultados/evidencia_build.txt` da versão entregue:

```text
EVIDÊNCIA DE BUILD - Schulz_Calibracao.exe
Gerado em ............: 25/11/2026 06:40:36
Sistema ..............: Windows-10-10.0.26200-SP0
Python ...............: 3.11.9 (64bit)
PyInstaller ..........: 6.22.3 (--onefile --windowed)
Executável ...........: Schulz_Calibracao.exe - 12.906.304 bytes
SHA-256 ..............: 78d13b9b12de9efc15cc357af75f8c76ba383aff9ec77a72f9b634630ab7b9f0
Duração do build .....: 49 s

Execução do .exe gerado nos cenários de teste:
  [OK] Reprovado - dados reais do dispositivo 703.1208: RESULTADO FINAL: REPROVADO (8 de 14 parâmetros conformes) (código de saída 0)
  [OK] Aprovado - dispositivo 703.1305: RESULTADO FINAL: APROVADO (14 de 14 parâmetros conformes) (código de saída 0)
  [OK] Bloqueado pela RN07 - dispositivo 703.1310: RESULTADO FINAL: BLOQUEADO (nada foi gravado) (código de saída 3)
  [OK] Dados sujos saneados - dispositivo 703.1311: RESULTADO FINAL: APROVADO (14 de 14 parâmetros conformes) (código de saída 0)

Certificados emitidos:
  Certificado_00092-2026_703.1208_REPROVADO.pdf
  Certificado_00093-2026_703.1305_APROVADO.pdf
  Certificado_00094-2026_703.1311_APROVADO.pdf

Saída completa de cada execução: execucao_cli.txt
```

## Apêndice B - Estrutura do repositório

```text
projeto-aplicado-schulz/
├── 01_estrutura.md               AV02: estrutura do banco SQLite
├── 02_dicionario.md              AV02: dicionário de dados
├── 03_banco.sql                  AV02: DDL, dados de teste e consultas
├── 04_classes.py                 AV03: classes de domínio, conexão SQLite e DAOs
├── 05_main.py                    AV03: demonstração no terminal
├── 06_mvp_parte1.md              AV03: documentação técnica
├── 07_gerador_certificado.py     AV04: ETL, motor de certificados e interface
├── 08_mvp_final_manual.md        AV04: este documento
├── build_exe.py / build_exe.bat  AV04: geração do executável
├── assets/                       ícone da aplicação
├── dados_exemplo/                planilhas de exemplo
├── ferramentas/                  gerador das planilhas de exemplo
├── tests/                        65 testes automatizados
├── docs/                         PDFs das entregas e telas do manual
└── README.md
```
