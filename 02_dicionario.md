# 02 - Dicionário de dados

Projeto Aplicado I, UniSENAI Florianópolis. Empresa parceira: Schulz S.A.

Banco SQLite `banco_schulz_mvp.db`. A estrutura e o diagrama estão em [`01_estrutura.md`](01_estrutura.md);
o script em [`03_banco.sql`](03_banco.sql).

Convenções:

- Valores metrológicos são `TEXT` com ponto decimal ("6.0787295"). O tipo `REAL` arredondaria valores de
  até sete casas decimais (0,1 não tem representação binária exata). A aplicação converte para `Decimal`.
- Datas são `TEXT` no formato ISO 8601 (`AAAA-MM-DD`), com `CHECK (date(campo) = campo)`.
- Booleanos são `INTEGER` 0 ou 1 com `CHECK`.
- A coluna **Origem** diz de onde o dado vem nas planilhas da Schulz. Os nomes das abas e colunas são os
  do mapeamento da AV01, seção 2.1.

## tecnicos (AV03)

Profissionais do laboratório que executam as medições.

| Coluna | Tipo | Nulo | Restrição | Origem / regra |
|---|---|---|---|---|
| id_tecnico | INTEGER | não | PK, autoincremento | gerado pelo banco |
| matricula | TEXT | não | UNIQUE; formato 99999-9 | Complemento "Matricula:" (ex.: 16858-0) |
| nome | TEXT | não | mínimo 3 letras | Complemento "Técnico:"; o nome do Report ("José A. Rosa Jr") é reconciliado com o nome completo |
| setor | TEXT | não | | Complemento "Setor:" do laboratório (ex.: Metrologia Dimensional) |
| perfil | TEXT | não | METROLOGISTA, SIGNATARIO ou QUALIDADE | RN10: só METROLOGISTA ativo registra medição |
| ativo | INTEGER | não | 0 ou 1, padrão 1 | |
| criado_em | TEXT | não | padrão: data/hora local | |

## equipamentos (AV03 + AV04)

Dispositivos de controle e instrumentos calibrados.

| Coluna | Tipo | Nulo | Restrição | Origem / regra |
|---|---|---|---|---|
| id_equipamento | INTEGER | não | PK, autoincremento | |
| codigo_tag | TEXT | não | UNIQUE; letras, números, "." e "-" | Complemento "TAG:" (ex.: 703.1208) |
| codigo_interno | TEXT | sim | | Complemento "Codigo:" (ex.: 5896); preservado separado da TAG (AV01, 3.1). Coluna da AV04 |
| descricao | TEXT | não | | Complemento "Descritivo:" |
| fabricante | TEXT | não | | Complemento "Fabricante:"; "Não consta" é valor válido |
| modelo | TEXT | sim | | Complemento "Modelo:" |
| numero_serie | TEXT | sim | | Complemento "Nr de série:"; "---" e "------" viram NULL |
| resolucao | TEXT | não | maior que 0 e até 1 | Complemento "Resolução:" (ex.: 0.001) |
| unidade | TEXT | não | mm, µm ou pol | Complemento "Unidade medida:" |
| departamento | TEXT | não | | departamento solicitante: Complemento "Razão:" da empresa do item (ex.: Usinagem I) |
| periodicidade_meses | INTEGER | não | 1 a 60 | Critérios "Periodicidade das demais calibrações" (RN02) |
| data_ultima_calibracao | TEXT | sim | data ISO, nunca no futuro | atualizada só quando o ensaio é aprovado (RN06) |
| ativo | INTEGER | não | 0 ou 1 | |
| criado_em | TEXT | não | | |

## medicoes (AV03 + AV04)

Um registro por parâmetro medido num ensaio de calibração.

| Coluna | Tipo | Nulo | Restrição | Origem / regra |
|---|---|---|---|---|
| id_medicao | INTEGER | não | PK | |
| id_equipamento | INTEGER | não | FK equipamentos, RESTRICT | |
| id_tecnico | INTEGER | não | FK tecnicos, RESTRICT | |
| data_medicao | TEXT | não | data ISO | Complemento "Data:" de "Dados da calibração" |
| parametro | TEXT | não | UNIQUE com equipamento e data | Report "Characteristic", Importação "DIMENSION" ou Registro "Parâmetro avaliado", padronizado: "62P_DIÂMETRO 1" vira "62P_DIAMETRO_1" |
| valor_nominal | TEXT | não | | Report "Nominal" / Importação "NOMINAL" |
| tolerancia_inferior | TEXT | não | menor que a superior | Report "Lower Tol" / Importação "-TOL"; 0 é valor válido |
| tolerancia_superior | TEXT | não | | Report "Upper Tol" / Importação "+TOL" |
| medida_1 | TEXT | sim | | 1ª passagem da MMC: Report "Actual" (1º bloco) / "MEAS 1". AV04 |
| medida_2 | TEXT | sim | | 2ª passagem da MMC: Report "Actual" (2º bloco) / "MEAS 2". AV04 |
| desvio_padrao | TEXT | sim | | desvio padrão amostral das duas passagens. AV04 |
| valor_obtido | TEXT | não | | média de medida_1 e medida_2 (o "Valor obtido" do certificado) |
| erro | TEXT | não | | valor_obtido - valor_nominal (soma algébrica, RN05) |
| status | TEXT | não | APROVADO ou REPROVADO | APROVADO se nominal + tol. inf. ≤ valor obtido ≤ nominal + tol. sup. (RN05) |
| temperatura_c | TEXT | não | 15 a 30 °C (validado na aplicação) | Registro "Temperatura ambiente:"; "20,4°" vira 20.4 |
| fonte_dado | TEXT | sim | report, importacao ou registro | fonte priorizada (Report > Importação > Registro, AV01 3.1). AV04 |
| observacao | TEXT | sim | | |
| criado_em | TEXT | não | | |

## signatarios (AV04)

Pessoas autorizadas a assinar o certificado (entidade `signatario_autorizado` da AV01, seção 3.2).

| Coluna | Tipo | Nulo | Restrição | Origem / regra |
|---|---|---|---|---|
| id_signatario | INTEGER | não | PK | |
| nome | TEXT | não | UNIQUE | aba Protocolo (ex.: João Carlos Gomes de Oliveira) |
| cargo | TEXT | não | padrão "Signatário Autorizado" | aba Protocolo |
| ativo | INTEGER | não | 0 ou 1 | RN04: só signatário ativo assina |
| criado_em | TEXT | não | | |

## certificados (AV04)

Um registro por ensaio importado. Nasce como RASCUNHO e recebe número na emissão.

| Coluna | Tipo | Nulo | Restrição | Origem / regra |
|---|---|---|---|---|
| id_certificado | INTEGER | não | PK | |
| id_equipamento | INTEGER | não | FK equipamentos; UNIQUE com data_medicao | |
| id_tecnico | INTEGER | não | FK tecnicos | técnico executante |
| id_signatario | INTEGER | sim | FK signatarios | escolhido na emissão (RN04) |
| data_medicao | TEXT | não | data ISO | liga o certificado às medições |
| numero | TEXT | sim | UNIQUE; formato NNNNN/AAAA | gerado na emissão (RN08); vazio no rascunho |
| ano, sequencial | INTEGER | sim | UNIQUE (ano, sequencial) | o sequencial continua depois do maior número já usado no banco ou na planilha (ex.: 00091/2026 → 00092/2026) |
| status | TEXT | não | RASCUNHO, EMITIDO ou CANCELADO | |
| parecer | TEXT | sim | APROVADO ou REPROVADO | gravado na emissão; calculado pelo JOIN com medicoes (RN06) |
| solicitante | TEXT | não | | departamento solicitante |
| temperatura_c | TEXT | não | | |
| incerteza_mm, fator_k | TEXT | sim | | Registro "Incerteza de medição:" e "k =" (ex.: 0.002 mm, k = 2.23) |
| padrao_utilizado | TEXT | sim | | aba Padrões: descrição, certificado e validade do padrão |
| padrao_validade | TEXT | sim | data ISO | próxima calibração do padrão (RN03) |
| procedimento | TEXT | sim | | Complemento: denominação, código e revisão (ex.: ITL-0026, revisão 2) |
| certificado_origem | TEXT | sim | | número que a planilha já tinha (ex.: 00091/2026) |
| fonte_valores | TEXT | sim | | "Report da MMC (Calypso)" ou "Importação" |
| arquivo_planilha, arquivo_mmc | TEXT | sim | | nomes dos arquivos importados |
| avisos | TEXT | sim | | avisos da importação (divergências que não bloqueiam) |
| arquivo_pdf | TEXT | sim | | caminho do PDF emitido |
| importado_em, emitido_em | TEXT | | | data/hora da importação e da 1ª emissão |

## log_saneamento (AV04)

Uma linha por transformação aplicada aos dados de entrada (RNF07: log rastreável para a auditoria).

| Coluna | Tipo | Nulo | Restrição | Origem / regra |
|---|---|---|---|---|
| id_log | INTEGER | não | PK | |
| id_certificado | INTEGER | não | FK certificados, CASCADE | ensaio a que o log pertence |
| arquivo | TEXT | não | | planilha de origem |
| local | TEXT | não | | aba e célula (ex.: Importação!F9) |
| campo | TEXT | não | | campo tratado |
| valor_original | TEXT | sim | | como estava na planilha |
| valor_tratado | TEXT | sim | | como foi gravado ("NULL" quando virou nulo) |
| regra | TEXT | não | | regra aplicada, com referência à AV01 |
| registrado_em | TEXT | não | | |
