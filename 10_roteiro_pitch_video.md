# AV05 - Roteiro de narração e ficha de entrega

Pitch técnico-comercial e demonstração em vídeo do Schulz Calibração

- Projeto Aplicado I, UniSENAI Florianópolis. Empresa parceira: Schulz S.A.
- Docentes: Prof. MSc. Hugo Menezes Barra e Prof. Rodrigo Losina
- Equipe: Gabriel Oliveira Born, Gustavo Felicio de Lacerda, Iduilton Junior de Souza Santos, Mateus Foltran Tomaz, Mateus Paterno

---

## 1. Ficha de entrega

| Item | Onde está |
|---|---|
| Vídeo demonstrativo no YouTube (não listado) | <https://youtu.be/PlzOvhcNPMo> |
| Repositório GitHub final (AV01 a AV05) | <https://github.com/Gabrielb0rn/projeto-aplicado-schulz> |
| Apresentação do pitch | `09_pitch_schulz.pdf` e `09_pitch_schulz.pptx` (editável) |
| Roteiro de narração e ficha de entrega | `10_roteiro_pitch_video.md` (este documento) |

**Validação do link do vídeo.** Conferido em 05/12/2026 pela API pública oEmbed do YouTube, que só responde para vídeos públicos ou não listados: o vídeo "Schulz Calibração - Pitch técnico-comercial e demonstração (Projeto Aplicado I, AV05)" responde publicamente.

## 2. Divisão de papéis na apresentação

O pitch e a demonstração são apresentados por um representante da equipe, como permite a seção 2.1 do roteiro da AV05.

| Integrante | Papel na apresentação | Trecho | Tempo |
|---|---|---|---|
| Gabriel Oliveira Born | Representante da equipe: narração do pitch e demonstração ao vivo do executável | vídeo inteiro (blocos A a H) | 0:00 a 11:46 |

O vídeo tem 11 min 46 s. A ordem segue o roteiro da AV05: abertura com a equipe e o problema, estrutura do
projeto e do repositório, execução ao vivo do executável, ingestão de uma planilha com dados inconsistentes e
saída com um caso APROVADO e um REPROVADO.

## 3. Roteiro resumido do pitch (slides)

| Slide | Bloco do roteiro | Mensagem principal |
|---|---|---|
| 1 | Capa e identificação | Schulz Calibração: da planilha da máquina de medição ao certificado em PDF, sem redigitação |
| 2 | O problema | Cada certificado exige três digitações dos mesmos 84 valores |
| 3 | O custo da ineficiência | O custo aparece na produção e na auditoria, e as planilhas reais já têm erros escondidos |
| 4 | A solução | Fluxo ponta a ponta: planilha bruta, saneamento, banco SQLite e certificado |
| 5 | Proposta de valor | O que Engenharia, Qualidade e TI ganham |
| 6 | Arquitetura técnica | Camadas testáveis, só a biblioteca padrão do Python, executável único |
| 7 | Arquitetura técnica | Banco normalizado e parecer determinístico (RN05, RN06, RN07) |
| 8 | Demonstração de resultados | O executável em operação: APROVADO (703.1305) e REPROVADO (703.1208) |
| 9 | Demonstração de resultados | Certificado em PDF e dados conferidos direto no SQLite |
| 10 | Ganhos operacionais e ROI | De ~40 para ~3 minutos por certificado (estimativa) e nenhuma redigitação |
| 11 | Roadmap e encerramento | Piloto de 30 dias, segurança, integração com ERP/MES e dashboard gerencial |

## 4. Roteiro do vídeo, bloco a bloco

### Bloco A · 0:00 a 1:41 · (1) Abertura: equipe e problema

**Na tela:** Slides 1 a 3

> **Slide 1.** Olá. Eu sou o Gabriel Born e, em nome da equipe do Projeto Aplicado I, apresento o trabalho que fizemos com a Schulz S.A. num problema do laboratório de metrologia: a emissão dos certificados de calibração dos dispositivos de controle. O Schulz Calibração é um programa que lê as planilhas que a Schulz já produz e emite o certificado em PDF sem nenhuma redigitação. A equipe: Gabriel Oliveira Born, Gustavo Felicio de Lacerda, Iduilton Junior de Souza Santos, Mateus Foltran Tomaz, Mateus Paterno.
>
> **Slide 2.** Hoje o valor medido pela máquina de medição por coordenadas sai no relatório do Calypso e é copiado à mão três vezes: para a aba Importação, para a aba Registro e para o certificado. São 84 valores por certificado, com até sete casas decimais. E não existe banco de dados: cada certificado é um arquivo Excel isolado.
>
> **Slide 3.** Esse processo custa em duas frentes. Na produção, o metrologista perde tempo redigitando e o dispositivo demora a voltar para a linha. Na auditoria, o número do certificado é digitado à mão, não há histórico central e qualquer dígito trocado pode aprovar um dispositivo que deveria ser reprovado. Quando rodamos o programa nas planilhas reais do dispositivo 703.1208, ele encontrou três Deviation inconsistentes no relatório da máquina, uma fórmula que marca como reprovados diâmetros que estão dentro da tolerância e datas divergentes para o mesmo ensaio.

### Bloco B · 1:41 a 2:44 · Pitch: solução e proposta de valor

**Na tela:** Slides 4 e 5

> **Slide 4.** A nossa solução é um fluxo ponta a ponta. O técnico escolhe a planilha de registro e o export da máquina, exatamente como a Schulz já gera. O programa saneia os dados com as regras que definimos na AV01, grava tudo no banco SQLite numa única transação e devolve o parecer e o certificado em PDF numerado. Se alguma regra impede o registro, como padrão vencido ou medidas discrepantes, o ensaio fica bloqueado e nada vai para o banco.
>
> **Slide 5.** Para a engenharia e a metrologia, acaba a redigitação e o parecer é sempre calculado pela mesma regra. Para a qualidade, a numeração é automática e toda correção de dado fica registrada com a célula de origem, o valor original e a regra aplicada, que é exatamente o que um auditor pede. Para a TI, é um executável único, sem instalação, sem dependências externas, com 65 testes automatizados rodando antes de cada build.

### Bloco C · 2:44 a 4:24 · Pitch: arquitetura e engenharia

**Na tela:** Slides 6 e 7

> **Slide 6.** Por dentro, o programa é organizado em camadas. A interface só chama dois serviços, importar e emitir, então toda a lógica é testada sem abrir a janela. A camada de ETL lê o arquivo xlsx com um leitor próprio, porque a planilha da Schulz está num formato do Excel que bibliotecas comuns não abrem, acha os campos pelo rótulo e aplica o saneamento. O domínio é o núcleo orientado a objetos da AV03 e a persistência é SQLite. Usamos só a biblioteca padrão do Python, e o PyInstaller gera um executável único.
>
> **Slide 7.** O banco tem as três tabelas da AV02, técnicos, equipamentos e medições, e três que entraram na AV04: signatários, certificados e o log de saneamento. Está normalizado, com chaves estrangeiras que impedem apagar um equipamento que tem medições e uma restrição única que impede importar o mesmo ensaio duas vezes. A regra de aprovação é determinística: o valor obtido é a média das duas medidas e o parâmetro é aprovado se estiver entre o nominal mais a tolerância inferior e o nominal mais a tolerância superior. Um parâmetro reprovado reprova o instrumento. No dispositivo real 703.1208, a posição 62P_POSICAO_1 deu 0,43 milímetro para uma tolerância de 0,1, então ele é reprovado.

### Bloco D · 4:24 a 5:26 · (2) Estrutura do projeto e do repositório

**Na tela:** Página do repositório no GitHub, rolando a lista de arquivos e o README

> Este é o repositório final, com as cinco entregas. Os arquivos seguem a numeração dos roteiros: de 01 a 03 está o banco da AV02, de 04 a 06 o núcleo orientado a objetos da AV03, 07 e 08 são o gerador de certificados e o manual da AV04, e 09 e 10 esta apresentação e o roteiro do vídeo. A pasta tests tem os 65 testes automatizados, dados_exemplo tem as planilhas de teste e docs tem o PDF de cada etapa.

### Bloco E · 5:26 a 5:49 · (3) Execução ao vivo do executável

**Na tela:** Explorador de Arquivos na pasta Schulz_Calibracao; dois cliques em Schulz_Calibracao.exe; maximizar a janela

> Agora a demonstração ao vivo. Este é o executável: um arquivo só, que roda sem instalar Python nem banco de dados. A tela tem três abas: importar e emitir, histórico de certificados e log de saneamento.

### Bloco F · 5:49 a 7:15 · (4) Ingestão de planilha inconsistente e saneamento no SQLite

**Na tela:** 

1. Abrir a planilha 04_dados_sujos_registro_703.1311.xlsx (pasta dados_exemplo) no Excel e mostrar, na aba Complemento, o técnico "JosÃ© Alcides Rosa Junior", o cliente "  Usinagem    I " e o nº de série "------"; na aba Importação, "62P_POSIÃ‡ÃƒO 1" e "6,0768" gravado como texto. Fechar sem salvar.
2. No programa: Procurar... ao lado de "Planilha de registro", escolher a mesma planilha e clicar em Importar e validar.
3. Mostrar o parecer e a faixa amarela ("Ensaio gravado no SQLite: 14 medições, 29 transformações").
4. Aba 3, Log de saneamento: célula, valor original, valor tratado e regra.
5. No terminal, consultar o banco direto (comando na seção 5).

> Para mostrar o saneamento, usamos uma planilha com os mesmos problemas que encontramos nas planilhas da Schulz: o nome do técnico com o acento corrompido, espaços sobrando no nome do cliente, seis traços no lugar do número de série, números gravados como texto com vírgula e o nome do parâmetro com caracteres quebrados. Importamos a planilha. O programa corrigiu o nome do técnico e o do cliente, padronizou os nomes dos parâmetros e gravou as 14 medições. Na aba de log, cada correção aparece com a célula de origem, o valor original, o valor gravado e a regra aplicada. E, para mostrar que isso está mesmo no banco, consultamos o SQLite direto pelo terminal: a integridade referencial está ok e os valores gravados já estão limpos.

### Bloco G · 7:15 a 9:20 · (5) Saída com um cenário REPROVADO e um APROVADO

**Na tela:** 

1. Limpar; escolher 02_reprovado_registro_703.1208.xlsx e 02_reprovado_mmc_703.1208.xlsx; Importar e validar.
2. Mostrar REPROVADO (8 de 14), as linhas em vermelho e os avisos de Deviation.
3. Escolher o signatário, clicar em Emitir certificado (PDF) e abrir o PDF nº 00092/2026.
4. Limpar; escolher 01_aprovado_registro_703.1305.xlsx e 01_aprovado_mmc_703.1305.xlsx; Importar e validar; APROVADO (14 de 14).
5. Emitir e abrir o PDF nº 00093/2026.
6. Aba 2, Histórico de certificados.

> Agora os dois cenários de saída. Primeiro o dispositivo 703.1208, com os valores das planilhas reais da Schulz. O resultado é REPROVADO: 8 de 14 parâmetros conformes, e as posições em vermelho passam da tolerância de 0,1 milímetro. O programa também avisa que três valores de Deviation do relatório da máquina não conferem com a conta. Na planilha real o técnico vem escrito sem acento, e o programa reconheceu que é o mesmo técnico já cadastrado, sem criar um registro duplicado. Escolhemos o signatário e emitimos: certificado 00092 de 2026, que continua a numeração que a Schulz usava na planilha. Agora o dispositivo 703.1305: APROVADO, 14 de 14 parâmetros. Emitimos o certificado 00093 de 2026. No histórico aparecem os dois certificados emitidos, com o parecer, e o ensaio da planilha suja como rascunho.

### Bloco H · 9:20 a 11:46 · Pitch: evidências, ganhos, roadmap e encerramento

**Na tela:** Slides 8 a 11 (8 e 9 rapidamente, porque a demonstração acabou de mostrar o mesmo)

> **Slide 8.** Estas são telas do executável. À esquerda, o dispositivo 703.1305, aprovado em todos os 14 parâmetros, certificado 00093 de 2026. À direita, o dispositivo 703.1208 com os valores das planilhas reais da Schulz: reprovado, 8 de 14 parâmetros conformes, o mesmo resultado do certificado feito à mão pela Schulz. No vídeo mostramos esses dois casos ao vivo.
>
> **Slide 9.** O certificado em PDF sai pronto, com número sequencial, tabela de resultados, parecer em destaque e assinaturas. E o banco pode ser conferido sem o programa: este script consulta o SQLite direto, confirma a integridade referencial e mostra o histórico montado com JOIN. No exemplo com dados sujos, o nome do técnico chegou com o acento corrompido e foi corrigido, e na planilha real, onde ele vem sem acento, o programa reconheceu o mesmo técnico em vez de duplicar o cadastro; espaços, sentinelas como seis traços, vírgula decimal e datas em texto foram corrigidos, e cada correção está no log.
>
> **Slide 10.** Comparando antes e depois: os 84 valores redigitados passam a zero, a numeração deixa de ser manual e os problemas de nomenclatura e de campos vazios são tratados e registrados. No tempo, estimamos uns 40 minutos por certificado no processo atual contra uns 3 minutos com o programa, cerca de 90 por cento a menos, o que dá umas 60 horas de metrologista a cada 100 certificados. É uma estimativa: a Schulz não nos passou tempos nem volume, então as premissas estão no slide e propomos medir isso no piloto.
>
> **Slide 11.** Para levar isso à produção, propomos quatro fases: um piloto de 30 dias rodando em paralelo com as planilhas, para medir o ganho real; depois login por perfil e assinatura digital do signatário; em seguida a integração com o ERP e o MES da Schulz e o banco no servidor da empresa; e por fim um dashboard gerencial com indicadores de calibração. O nosso pedido é a aprovação do piloto. Obrigado pela atenção.

## 5. Preparação da gravação

Antes de gravar:

1. Rodar `preparar_gravacao.bat`, que apaga o banco e a pasta `resultados` da cópia do programa usada na
   gravação. Assim a numeração sai igual à do roteiro (00092/2026 e 00093/2026). Rodar de novo antes de
   refazer a demonstração (blocos E a G).
2. Ativar o "Não perturbe" do Windows e fechar programas com notificação.
3. Gravar em 1920 × 1080 com o programa **maximizado**. Em janela baixa a tabela de parâmetros mostra só o
   cabeçalho (limitação documentada na AV04).
4. Deixar abertos: a apresentação em PowerPoint, a página do repositório no navegador, o Explorador na pasta
   `Schulz_Calibracao` e um terminal na pasta do repositório. Aumentar a fonte do terminal (Ctrl + roda do
   mouse) para o texto ficar legível no vídeo.
5. Deixar as falas à vista, fora da área gravada: num segundo monitor, no celular ou impressas. Elas estão na
   seção 4 deste documento e nas anotações do `09_pitch_schulz.pptx`. Com dois monitores, o Modo de Exibição
   do Apresentador do PowerPoint mostra as anotações no monitor que não está sendo gravado.

Gravação bloco a bloco: gravar cada bloco (A a H) num arquivo separado, com o OBS Studio. Assim um erro custa só
o bloco em que aconteceu, e a edição se resume a cortar o começo e o fim de cada arquivo e juntar na ordem.
Os blocos com slides (A, B, C e H) e o do repositório (D) podem ser regravados sozinhos. Os blocos E, F e G
mudam o banco do programa: para refazer qualquer um deles, rodar o `preparar_gravacao.bat` e gravar os três de
novo, em sequência. Sem isso o programa reconhece que os ensaios já estão gravados e mostra o aviso "O ensaio
já estava no banco", em vez do saneamento e da emissão que a narração descreve.

Comando do bloco F, que consulta o banco do programa direto, sem passar pela interface (só usa Python, sem
bibliotecas extras):

```text
python ferramentas\consultar_banco.py --banco "<pasta da gravação>\Schulz_Calibracao\banco_schulz_mvp.db" --tag 703.1311
```

A saída mostra o `PRAGMA integrity_check`, a verificação de chaves estrangeiras, o histórico montado com `JOIN`,
as 14 medições gravadas do instrumento 703.1311 e o log de saneamento dele.

## 6. Publicação no YouTube

1. YouTube Studio, botão **Criar**, **Enviar vídeos**.
2. Título: "Schulz Calibração - Pitch técnico-comercial e demonstração (Projeto Aplicado I, AV05)".
3. Público: "Não, não é conteúdo para crianças".
4. Visibilidade: **Não listado**. Não usar "Privado", porque os docentes não conseguem abrir vídeo privado.
5. Copiar o link e abrir numa janela anônima (Ctrl + Shift + N no Edge ou no Chrome) para confirmar que o vídeo
   toca sem login.

## 7. Conteúdo do ZIP entregue no AVA

```text
AV05_Pitch_Schulz.zip
├── 09_pitch_schulz.pdf          pitch, com o link do vídeo na capa e no último slide
├── 09_pitch_schulz.pptx         o mesmo pitch, editável, com as falas nas anotações
├── 10_roteiro_pitch_video.md    este documento
├── 10_roteiro_pitch_video.pdf   este documento em PDF
└── LINKS_DA_ENTREGA.txt         link do vídeo e do repositório
```

## 8. Histórico do projeto no repositório

| Entrega | O que foi feito | Arquivos |
|---|---|---|
| AV01 | diagnóstico das planilhas, requisitos e regras de negócio | `docs/AV01_PA1_Tema01_Requisitos.pdf` |
| AV02 | banco de dados SQLite (tecnicos, equipamentos, medicoes) | `01_estrutura.md`, `02_dicionario.md`, `03_banco.sql` |
| AV03 | núcleo em POO com persistência e cálculo de tolerâncias | `04_classes.py`, `05_main.py`, `06_mvp_parte1.md` |
| AV04 | ingestão das planilhas, certificado em PDF e executável | `07_gerador_certificado.py`, `08_mvp_final_manual.md`, `build_exe.py` |
| AV05 | pitch técnico-comercial e vídeo de demonstração | `09_pitch_schulz.pdf`, `09_pitch_schulz.pptx`, `10_roteiro_pitch_video.md`, `ferramentas/consultar_banco.py` |
