# 01 - Estrutura do banco de dados SQLite

Projeto Aplicado I, UniSENAI Florianópolis. Empresa parceira: Schulz S.A.

Este arquivo descreve o banco que a aplicação usa de fato. O dicionário coluna por coluna está em
[`02_dicionario.md`](02_dicionario.md) e o script completo (DDL, dados de teste e consultas) em
[`03_banco.sql`](03_banco.sql).

## 1. Por que SQLite

- O banco é um arquivo só (`banco_schulz_mvp.db`), criado ao lado do executável na primeira execução.
  O técnico da Schulz não precisa instalar nem configurar servidor.
- O módulo `sqlite3` faz parte do Python, então o executável não depende de nada externo.
- O SQLite tem chaves estrangeiras, `UNIQUE`, `CHECK` e transações, que são as restrições de que as
  regras de negócio da AV01 precisam. As chaves estrangeiras vêm desligadas por padrão, e a conexão liga
  com `PRAGMA foreign_keys = ON`.

## 2. Relação com o modelo da AV02

Na AV02 modelamos o banco completo em MySQL 8.0, com nove tabelas: `cliente`, `usuario`, `instrumento`,
`padrao_calibracao`, `certificado`, `medicao`, `certificado_medicao`, `medicao_padrao` e
`historico_evento`. O roteiro das entregas seguintes pediu SQLite com três tabelas núcleo. A
implementação ficou assim:

| Modelo da AV02 (MySQL) | Implementação (SQLite) | Entrega |
|---|---|---|
| `usuario` (papel Metrologista) | `tecnicos` | AV03 |
| `instrumento` | `equipamentos` | AV03 |
| `medicao` | `medicoes` | AV03 |
| `usuario` (papel Signatário) | `signatarios` | AV04 |
| `certificado` e `certificado_medicao` | `certificados`, ligado às medições pelo par equipamento + data | AV04 |
| `historico_evento` | `log_saneamento`, que registra cada transformação feita nos dados importados (RNF07) | AV04 |
| `cliente` | coluna `departamento` em `equipamentos` e `solicitante` em `certificados` | simplificado |
| `padrao_calibracao` e `medicao_padrao` | texto do padrão e validade gravados em `certificados` | simplificado |

As duas simplificações foram feitas porque, nas planilhas da Schulz, o cliente é sempre um departamento
interno, identificado só pelo nome, e o padrão é quase sempre a mesma MMC. As duas entidades continuam
previstas no modelo da AV02 para uma versão futura.

## 3. Diagrama entidade-relacionamento

```mermaid
erDiagram
    tecnicos ||--o{ medicoes : "executa"
    equipamentos ||--o{ medicoes : "é medido em"
    equipamentos ||--o{ certificados : "recebe"
    tecnicos ||--o{ certificados : "é o técnico executante de"
    signatarios |o--o{ certificados : "assina"
    certificados ||--o{ log_saneamento : "registra"
    certificados ||..|{ medicoes : "agrupa (mesmo equipamento e data)"

    tecnicos {
        INTEGER id_tecnico PK
        TEXT matricula UK
        TEXT nome
        TEXT setor
        TEXT perfil
        INTEGER ativo
    }
    equipamentos {
        INTEGER id_equipamento PK
        TEXT codigo_tag UK
        TEXT codigo_interno
        TEXT descricao
        TEXT fabricante
        TEXT resolucao
        TEXT departamento
        INTEGER periodicidade_meses
        TEXT data_ultima_calibracao
    }
    medicoes {
        INTEGER id_medicao PK
        INTEGER id_equipamento FK
        INTEGER id_tecnico FK
        TEXT data_medicao
        TEXT parametro
        TEXT valor_nominal
        TEXT medida_1
        TEXT medida_2
        TEXT valor_obtido
        TEXT erro
        TEXT status
    }
    signatarios {
        INTEGER id_signatario PK
        TEXT nome UK
        TEXT cargo
        INTEGER ativo
    }
    certificados {
        INTEGER id_certificado PK
        INTEGER id_equipamento FK
        INTEGER id_tecnico FK
        INTEGER id_signatario FK
        TEXT data_medicao
        TEXT numero UK
        TEXT status
        TEXT parecer
    }
    log_saneamento {
        INTEGER id_log PK
        INTEGER id_certificado FK
        TEXT local
        TEXT valor_original
        TEXT valor_tratado
        TEXT regra
    }
```

## 4. Relacionamentos

| Relacionamento | Cardinalidade | Regra na chave estrangeira |
|---|---|---|
| `tecnicos` → `medicoes` | 1 técnico : N medições | `ON DELETE RESTRICT`: não dá para apagar técnico com medições |
| `equipamentos` → `medicoes` | 1 equipamento : N medições | `ON DELETE RESTRICT` |
| `equipamentos` → `certificados` | 1 equipamento : N certificados (um por data de calibração) | `ON DELETE RESTRICT` |
| `tecnicos` → `certificados` | 1 técnico : N certificados | `ON DELETE RESTRICT` |
| `signatarios` → `certificados` | 1 signatário : N certificados (vazio enquanto é rascunho) | `ON DELETE RESTRICT` |
| `certificados` → `log_saneamento` | 1 certificado : N registros de log | `ON DELETE CASCADE` |
| `certificados` ↔ `medicoes` | 1 certificado : N medições, pelo par (`id_equipamento`, `data_medicao`) | `UNIQUE (id_equipamento, data_medicao)` em `certificados` |

O certificado não repete as medições. Ele aponta para o equipamento e a data, e o motor de emissão busca
os resultados com um `JOIN` em `medicoes` usando esse par. Assim cada valor medido fica gravado num lugar
só. Era justamente o que faltava nas planilhas, onde o mesmo número aparecia no Report, na Importação e
no Registro.

## 5. Normalização

- **1FN**: cada coluna guarda um valor só. O "700 x 1000 x 600" do padrão é separado em três números na
  importação, e as duas passagens da MMC viram `medida_1` e `medida_2`.
- **2FN**: todas as tabelas têm chave primária simples (`INTEGER PRIMARY KEY`), então não há dependência
  parcial.
- **3FN**: dados do técnico e do equipamento ficam nas tabelas deles; `medicoes` e `certificados` guardam
  só as chaves estrangeiras.

Mantivemos duas redundâncias de propósito, com controle:

1. `erro` e `status` em `medicoes` podem ser calculados a partir do nominal, das tolerâncias e do valor
   obtido. Ficam gravados para os relatórios em SQL, e o DAO da AV03 recalcula os dois ao ler: se
   divergirem do que está no banco, a leitura falha. Isso detecta alteração feita fora do sistema.
2. `parecer` em `certificados` é gravado na emissão, porque o documento assinado precisa ficar como foi
   emitido. As telas e o PDF sempre recalculam o parecer pela consulta com `JOIN`.

## 6. Integridade e regras no banco

| Restrição | Onde | Regra atendida |
|---|---|---|
| `UNIQUE (matricula)` | `tecnicos` | técnico sem duplicidade |
| `UNIQUE (codigo_tag)` | `equipamentos` | UC04, fluxo 4a: TAG não se repete |
| `UNIQUE (id_equipamento, data_medicao, parametro)` | `medicoes` | chave de deduplicação da AV01, seção 3.1 |
| `UNIQUE (id_equipamento, data_medicao)` | `certificados` | importar a mesma planilha duas vezes não duplica o ensaio |
| `UNIQUE (numero)` e `UNIQUE (ano, sequencial)` | `certificados` | RN08: número sequencial nunca reutilizado |
| `CHECK (status IN ('APROVADO','REPROVADO'))` | `medicoes` | RN05 |
| `CHECK (status IN ('RASCUNHO','EMITIDO','CANCELADO'))` | `certificados` | domínio do dicionário de dados da AV01 |
| `CHECK (date(x) = x)` | datas | só datas ISO válidas; "00/00/0000" nunca é gravado |
| `CHECK (periodicidade_meses BETWEEN 1 AND 60)` | `equipamentos` | RN02 |
| `CHECK (perfil IN (...))` | `tecnicos` | RN10 |

Os índices `idx_medicoes_equipamento`, `idx_medicoes_tecnico`, `idx_medicoes_status` e
`idx_log_certificado` atendem às consultas do histórico e do motor de emissão.

## 7. Evolução do esquema sem recriar o banco (RNF06)

A AV04 não apagou nada do esquema da AV03. Ao abrir o banco, a aplicação:

1. roda o `CREATE TABLE IF NOT EXISTS` das tabelas da AV03 (`04_classes.py`);
2. roda o das tabelas novas da AV04 (`07_gerador_certificado.py`, constante `ESQUEMA_AV04`);
3. confere as colunas com `PRAGMA table_info` e acrescenta as que faltam com `ALTER TABLE ... ADD COLUMN`.

Um banco criado pela versão da AV03 é atualizado sozinho na primeira execução da AV04, sem perder dados.
