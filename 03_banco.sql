-- =============================================================================
-- PROJETO APLICADO I - UniSENAI Florianópolis | Empresa parceira: Schulz S.A.
-- Arquivo: 03_banco.sql
-- Banco de dados SQLite do sistema de certificados de calibração.
--
-- Parte 1 (AV02/AV03): tabelas núcleo pedidas no roteiro: tecnicos,
--                      equipamentos e medicoes.
-- Parte 2 (AV04):      signatarios, certificados e log_saneamento, e as colunas
--                      medida_1, medida_2, desvio_padrao, fonte_dado (medicoes) e
--                      codigo_interno (equipamentos).
--
-- É o mesmo esquema que a aplicação cria sozinha na primeira execução
-- (04_classes.py + 07_gerador_certificado.py). Para criar o banco à mão:
--     sqlite3 banco_schulz_mvp.db < 03_banco.sql
-- ou, sem o sqlite3 instalado:
--     python -c "import sqlite3; sqlite3.connect('banco_schulz_mvp.db').executescript(open('03_banco.sql', encoding='utf-8').read())"
--
-- Valores metrológicos são gravados como TEXT ("6.0787295") para não sofrer o
-- arredondamento binário do REAL; datas em ISO 8601 ("2026-08-26").
-- =============================================================================
PRAGMA foreign_keys = ON;

BEGIN;

-- -----------------------------------------------------------------------------
-- 1. DDL - tabelas núcleo (AV02/AV03)
-- -----------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS tecnicos (
    id_tecnico   INTEGER PRIMARY KEY AUTOINCREMENT,
    matricula    TEXT    NOT NULL UNIQUE,
    nome         TEXT    NOT NULL CHECK (length(trim(nome)) >= 3),
    setor        TEXT    NOT NULL,
    perfil       TEXT    NOT NULL
                 CHECK (perfil IN ('METROLOGISTA', 'SIGNATARIO', 'QUALIDADE')),
    ativo        INTEGER NOT NULL DEFAULT 1 CHECK (ativo IN (0, 1)),
    criado_em    TEXT    NOT NULL DEFAULT (datetime('now', 'localtime'))
);

CREATE TABLE IF NOT EXISTS equipamentos (
    id_equipamento         INTEGER PRIMARY KEY AUTOINCREMENT,
    codigo_tag             TEXT    NOT NULL UNIQUE,
    descricao              TEXT    NOT NULL,
    fabricante             TEXT    NOT NULL,
    modelo                 TEXT,
    numero_serie           TEXT,
    resolucao              TEXT    NOT NULL,
    unidade                TEXT    NOT NULL DEFAULT 'mm'
                           CHECK (unidade IN ('mm', 'µm', 'pol')),
    departamento           TEXT    NOT NULL,
    periodicidade_meses    INTEGER NOT NULL CHECK (periodicidade_meses BETWEEN 1 AND 60),
    data_ultima_calibracao TEXT    CHECK (data_ultima_calibracao IS NULL
                                          OR date(data_ultima_calibracao) = data_ultima_calibracao),
    ativo                  INTEGER NOT NULL DEFAULT 1 CHECK (ativo IN (0, 1)),
    criado_em              TEXT    NOT NULL DEFAULT (datetime('now', 'localtime')),
    codigo_interno         TEXT                                   -- AV04 (ex.: 5896)
);

CREATE TABLE IF NOT EXISTS medicoes (
    id_medicao           INTEGER PRIMARY KEY AUTOINCREMENT,
    id_equipamento       INTEGER NOT NULL
                         REFERENCES equipamentos (id_equipamento)
                         ON UPDATE CASCADE ON DELETE RESTRICT,
    id_tecnico           INTEGER NOT NULL
                         REFERENCES tecnicos (id_tecnico)
                         ON UPDATE CASCADE ON DELETE RESTRICT,
    data_medicao         TEXT    NOT NULL CHECK (date(data_medicao) = data_medicao),
    parametro            TEXT    NOT NULL,
    valor_nominal        TEXT    NOT NULL,
    tolerancia_inferior  TEXT    NOT NULL,
    tolerancia_superior  TEXT    NOT NULL,
    valor_obtido         TEXT    NOT NULL,       -- média das duas passagens da MMC
    erro                 TEXT    NOT NULL,       -- valor_obtido - valor_nominal (RN05)
    status               TEXT    NOT NULL CHECK (status IN ('APROVADO', 'REPROVADO')),
    temperatura_c        TEXT    NOT NULL,
    observacao           TEXT,
    criado_em            TEXT    NOT NULL DEFAULT (datetime('now', 'localtime')),
    medida_1             TEXT,                   -- AV04: 1ª passagem da MMC
    medida_2             TEXT,                   -- AV04: 2ª passagem da MMC
    desvio_padrao        TEXT,                   -- AV04: desvio padrão das duas passagens
    fonte_dado           TEXT,                   -- AV04: report / importacao / registro
    -- chave de deduplicação definida na AV01: equipamento + data + parâmetro
    UNIQUE (id_equipamento, data_medicao, parametro)
);

CREATE INDEX IF NOT EXISTS idx_medicoes_equipamento ON medicoes (id_equipamento, data_medicao);
CREATE INDEX IF NOT EXISTS idx_medicoes_tecnico     ON medicoes (id_tecnico);
CREATE INDEX IF NOT EXISTS idx_medicoes_status      ON medicoes (status);

-- -----------------------------------------------------------------------------
-- 2. DDL - extensão da AV04 (entidades do dicionário de dados da AV01, seção 3.2)
-- -----------------------------------------------------------------------------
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
    numero             TEXT    UNIQUE,                  -- NNNNN/AAAA (RN08)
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
    certificado_origem TEXT,                            -- número já usado na planilha
    fonte_valores      TEXT,
    arquivo_planilha   TEXT,
    arquivo_mmc        TEXT,
    avisos             TEXT,
    arquivo_pdf        TEXT,
    importado_em       TEXT    NOT NULL DEFAULT (datetime('now', 'localtime')),
    emitido_em         TEXT,
    UNIQUE (id_equipamento, data_medicao),              -- um ensaio por instrumento e data
    UNIQUE (ano, sequencial)                            -- numeração nunca reutilizada
);

CREATE TABLE IF NOT EXISTS log_saneamento (
    id_log         INTEGER PRIMARY KEY AUTOINCREMENT,
    id_certificado INTEGER NOT NULL REFERENCES certificados (id_certificado)
                           ON UPDATE CASCADE ON DELETE CASCADE,
    arquivo        TEXT NOT NULL,
    local          TEXT NOT NULL,                       -- aba!célula de origem
    campo          TEXT NOT NULL,
    valor_original TEXT,
    valor_tratado  TEXT,
    regra          TEXT NOT NULL,
    registrado_em  TEXT NOT NULL DEFAULT (datetime('now', 'localtime'))
);
CREATE INDEX IF NOT EXISTS idx_log_certificado ON log_saneamento (id_certificado);

COMMIT;

-- -----------------------------------------------------------------------------
-- 3. DML - dados de teste (mesmos valores das planilhas reais do dispositivo 703.1208
--    e do exemplo aprovado 703.1305; gerados pela própria aplicação)
-- -----------------------------------------------------------------------------
BEGIN;

-- tecnicos
INSERT INTO tecnicos (id_tecnico, matricula, nome, setor, perfil, ativo) VALUES (1, '16858-0', 'Jose Alcides Rosa Junior', 'Metrologia Dimensional', 'METROLOGISTA', 1);
INSERT INTO tecnicos (id_tecnico, matricula, nome, setor, perfil, ativo) VALUES (2, '17402-3', 'Cleocir de Souza', 'Metrologia Dimensional', 'METROLOGISTA', 1);

-- equipamentos
INSERT INTO equipamentos (id_equipamento, codigo_tag, descricao, fabricante, modelo, numero_serie, resolucao, unidade, departamento, periodicidade_meses, data_ultima_calibracao, ativo, codigo_interno) VALUES (1, '703.1208', 'Dispositivo de controle', 'Não consta', 'Não se aplica', NULL, '0.001', 'mm', 'Usinagem I', 2, NULL, 1, '5896');
INSERT INTO equipamentos (id_equipamento, codigo_tag, descricao, fabricante, modelo, numero_serie, resolucao, unidade, departamento, periodicidade_meses, data_ultima_calibracao, ativo, codigo_interno) VALUES (2, '703.1305', 'Dispositivo de controle - furação da tampa', 'Não consta', 'Não se aplica', NULL, '0.001', 'mm', 'Usinagem II', 2, '2026-11-18', 1, '6021');

-- signatarios
INSERT INTO signatarios (id_signatario, nome, cargo, ativo) VALUES (1, 'João Carlos Gomes de Oliveira', 'Signatário Autorizado', 1);

-- medicoes
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (1, 1, 1, '2026-08-26', 'REF_PLANICIDADE', '0', '0', '0.05', '0.002217', '0.002217', 'APROVADO', '20.4', NULL, '0.002167', '0.002267', '0.0000707107', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (2, 1, 1, '2026-08-26', 'REF_ENTRE_CENTROS', '0', '0', '0.04', '0.0274147', '0.0274147', 'APROVADO', '20.4', NULL, '0.0274147', '0.0274147', '0', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (3, 1, 1, '2026-08-26', '62P_DIAMETRO_1', '6.075', '-0.01', '0.01', '6.0787295', '0.0037295', 'APROVADO', '20.4', NULL, '6.0787295', '6.0787295', '0', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (4, 1, 1, '2026-08-26', '62P_POSICAO_1', '0', '0', '0.1', '0.4295522', '0.4295522', 'REPROVADO', '20.4', NULL, '0.4295522', '0.4295522', '0', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (5, 1, 1, '2026-08-26', '62P_DIAMETRO_2', '6.075', '-0.01', '0.01', '6.0780814', '0.0030814', 'APROVADO', '20.4', NULL, '6.0781314', '6.0780314', '0.0000707107', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (6, 1, 1, '2026-08-26', '62P_POSICAO_2', '0', '0', '0.1', '0.2446114', '0.2446114', 'REPROVADO', '20.4', NULL, '0.2446114', '0.2446114', '0', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (7, 1, 1, '2026-08-26', '13P_DIAMETRO_1', '16.964', '-0.01', '0.01', '16.9684482', '0.0044482', 'APROVADO', '20.4', NULL, '16.9684482', '16.9684482', '0', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (8, 1, 1, '2026-08-26', '13P_POSICAO_1', '0', '0', '0.1', '0.9590437', '0.9590437', 'REPROVADO', '20.4', NULL, '0.9590437', '0.9590437', '0', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (9, 1, 1, '2026-08-26', '13P_DIAMETRO_2', '16.964', '-0.01', '0.01', '16.9698259', '0.0058259', 'APROVADO', '20.4', NULL, '16.9698259', '16.9698259', '0', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (10, 1, 1, '2026-08-26', '13P_POSICAO_2', '0', '0', '0.1', '0.2355755', '0.2355755', 'REPROVADO', '20.4', NULL, '0.2355755', '0.2355755', '0', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (11, 1, 1, '2026-08-26', '106P_DIAMETRO_1', '6.345', '-0.01', '0.01', '6.3463135', '0.0013135', 'APROVADO', '20.4', NULL, '6.3463135', '6.3463135', '0', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (12, 1, 1, '2026-08-26', '106P_POSICAO_1', '0', '0', '0.1', '0.1321897', '0.1321897', 'REPROVADO', '20.4', NULL, '0.1326897', '0.1316897', '0.0007071068', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (13, 1, 1, '2026-08-26', '106P_DIAMETRO_2', '6.345', '-0.01', '0.01', '6.3485617', '0.0035617', 'APROVADO', '20.4', NULL, '6.3485617', '6.3485617', '0', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (14, 1, 1, '2026-08-26', '106P_POSICAO_2', '0', '0', '0.1', '0.867758', '0.867758', 'REPROVADO', '20.4', NULL, '0.867758', '0.867758', '0', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (15, 2, 2, '2026-11-18', 'REF_PLANICIDADE', '0', '0', '0.05', '0.0032', '0.0032', 'APROVADO', '20.1', NULL, '0.0031', '0.0033', '0.0001414214', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (16, 2, 2, '2026-11-18', 'REF_ENTRE_CENTROS', '0', '0', '0.04', '0.01835', '0.01835', 'APROVADO', '20.1', NULL, '0.0182', '0.0185', '0.000212132', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (17, 2, 2, '2026-11-18', '62P_DIAMETRO_1', '6.075', '-0.01', '0.01', '6.07695', '0.00195', 'APROVADO', '20.1', NULL, '6.0768', '6.0771', '0.000212132', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (18, 2, 2, '2026-11-18', '62P_POSICAO_1', '0', '0', '0.1', '0.0418', '0.0418', 'APROVADO', '20.1', NULL, '0.0415', '0.0421', '0.0004242641', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (19, 2, 2, '2026-11-18', '62P_DIAMETRO_2', '6.075', '-0.01', '0.01', '6.07605', '0.00105', 'APROVADO', '20.1', NULL, '6.0759', '6.0762', '0.000212132', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (20, 2, 2, '2026-11-18', '62P_POSICAO_2', '0', '0', '0.1', '0.03895', '0.03895', 'APROVADO', '20.1', NULL, '0.0388', '0.0391', '0.000212132', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (21, 2, 2, '2026-11-18', '13P_DIAMETRO_1', '16.964', '-0.01', '0.01', '16.96625', '0.00225', 'APROVADO', '20.1', NULL, '16.9661', '16.9664', '0.000212132', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (22, 2, 2, '2026-11-18', '13P_POSICAO_1', '0', '0', '0.1', '0.0515', '0.0515', 'APROVADO', '20.1', NULL, '0.0512', '0.0518', '0.0004242641', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (23, 2, 2, '2026-11-18', '13P_DIAMETRO_2', '16.964', '-0.01', '0.01', '16.9726', '0.0086', 'APROVADO', '20.1', NULL, '16.9725', '16.9727', '0.0001414214', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (24, 2, 2, '2026-11-18', '13P_POSICAO_2', '0', '0', '0.1', '0.0299', '0.0299', 'APROVADO', '20.1', NULL, '0.0297', '0.0301', '0.0002828427', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (25, 2, 2, '2026-11-18', '106P_DIAMETRO_1', '6.345', '-0.01', '0.01', '6.34695', '0.00195', 'APROVADO', '20.1', NULL, '6.3468', '6.3471', '0.000212132', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (26, 2, 2, '2026-11-18', '106P_POSICAO_1', '0', '0', '0.1', '0.06365', '0.06365', 'APROVADO', '20.1', NULL, '0.0633', '0.064', '0.0004949747', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (27, 2, 2, '2026-11-18', '106P_DIAMETRO_2', '6.345', '-0.01', '0.01', '6.34405', '-0.00095', 'APROVADO', '20.1', NULL, '6.3439', '6.3442', '0.000212132', 'report');
INSERT INTO medicoes (id_medicao, id_equipamento, id_tecnico, data_medicao, parametro, valor_nominal, tolerancia_inferior, tolerancia_superior, valor_obtido, erro, status, temperatura_c, observacao, medida_1, medida_2, desvio_padrao, fonte_dado) VALUES (28, 2, 2, '2026-11-18', '106P_POSICAO_2', '0', '0', '0.1', '0.08485', '0.08485', 'APROVADO', '20.1', NULL, '0.0845', '0.0852', '0.0004949747', 'report');

-- certificados
INSERT INTO certificados (id_certificado, id_equipamento, id_tecnico, id_signatario, data_medicao, numero, ano, sequencial, status, parecer, solicitante, temperatura_c, incerteza_mm, fator_k, padrao_utilizado, padrao_validade, procedimento, certificado_origem, fonte_valores) VALUES (1, 1, 1, 1, '2026-08-26', '00092/2026', 2026, 92, 'EMITIDO', 'REPROVADO', 'Usinagem I', '20.4', '0.002', '2.23', 'Máquina de medição por coordenadas 500.011 - Carl Zeiss (Contura G2, série 502390). Certificado de calibração nº 241120502390 - Carl Zeiss, de 20/11/2024; próxima calibração em 31/08/2026.', '2026-08-31', 'Calibração de dispositivo de controle - ITL-0026 (revisão 2).', '00091/2026', 'Report da MMC (Calypso)');
INSERT INTO certificados (id_certificado, id_equipamento, id_tecnico, id_signatario, data_medicao, numero, ano, sequencial, status, parecer, solicitante, temperatura_c, incerteza_mm, fator_k, padrao_utilizado, padrao_validade, procedimento, certificado_origem, fonte_valores) VALUES (2, 2, 2, 1, '2026-11-18', '00093/2026', 2026, 93, 'EMITIDO', 'APROVADO', 'Usinagem II', '20.1', '0.002', '2.23', 'Máquina de medição por coordenadas 500.011 - Carl Zeiss (Contura G2, série 502390). Certificado de calibração nº 260828502390 - Carl Zeiss, de 28/08/2026; próxima calibração em 31/08/2027.', '2027-08-31', 'Calibração de dispositivo de controle - ITL-0026 (revisão 2).', NULL, 'Report da MMC (Calypso)');
COMMIT;

-- -----------------------------------------------------------------------------
-- 4. Consultas de verificação (JOIN) - as mesmas usadas pelo motor de emissão
-- -----------------------------------------------------------------------------
-- 4.1 Parecer por ensaio: REPROVADO se qualquer parâmetro for reprovado (RN06)
SELECT e.codigo_tag, c.data_medicao, t.nome AS tecnico, c.numero,
       COUNT(m.id_medicao)                      AS pontos,
       COALESCE(SUM(m.status = 'REPROVADO'), 0) AS reprovados,
       CASE WHEN SUM(m.status = 'REPROVADO') > 0 THEN 'REPROVADO' ELSE 'APROVADO' END AS parecer
  FROM certificados c
 INNER JOIN equipamentos e ON e.id_equipamento = c.id_equipamento
 INNER JOIN tecnicos     t ON t.id_tecnico     = c.id_tecnico
  LEFT JOIN medicoes     m ON m.id_equipamento = c.id_equipamento
                          AND m.data_medicao   = c.data_medicao
 GROUP BY c.id_certificado
 ORDER BY c.data_medicao;

-- 4.2 Resultados de um certificado com instrumento, técnico e signatário
SELECT c.numero, e.codigo_tag, e.descricao, t.nome AS tecnico, s.nome AS signatario,
       m.parametro, m.valor_nominal, m.tolerancia_inferior, m.tolerancia_superior,
       m.medida_1, m.medida_2, m.valor_obtido, m.erro, m.status
  FROM certificados c
 INNER JOIN equipamentos e ON e.id_equipamento = c.id_equipamento
 INNER JOIN tecnicos     t ON t.id_tecnico     = c.id_tecnico
  LEFT JOIN signatarios  s ON s.id_signatario  = c.id_signatario
 INNER JOIN medicoes     m ON m.id_equipamento = c.id_equipamento
                          AND m.data_medicao   = c.data_medicao
 WHERE c.numero = '00092/2026'
 ORDER BY m.id_medicao;

-- 4.3 Integridade referencial: nenhuma medição sem equipamento ou técnico (deve voltar 0)
SELECT COUNT(*) AS medicoes_orfas
  FROM medicoes m
  LEFT JOIN equipamentos e ON e.id_equipamento = m.id_equipamento
  LEFT JOIN tecnicos     t ON t.id_tecnico     = m.id_tecnico
 WHERE e.id_equipamento IS NULL OR t.id_tecnico IS NULL;
