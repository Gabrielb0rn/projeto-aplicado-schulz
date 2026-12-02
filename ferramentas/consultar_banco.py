"""Consulta o banco SQLite do Schulz_Calibracao direto, sem passar pelo programa.

Serve para comprovar, fora da interface, que os dados importados foram saneados e gravados com
integridade relacional: mostra a contagem de cada tabela, o histórico de certificados montado com
JOIN, as medições de um instrumento e o log de saneamento dele.

Uso:
    python ferramentas/consultar_banco.py                       (banco ao lado do executável)
    python ferramentas/consultar_banco.py --banco caminho.db --tag 703.1311

Só usa a biblioteca padrão do Python.
"""
from __future__ import annotations

import argparse
import sqlite3
import sys
from pathlib import Path

BANCO_PADRAO = Path(__file__).resolve().parent.parent / "distribuicao" / "Schulz_Calibracao" / "banco_schulz_mvp.db"

SQL_HISTORICO = """
SELECT COALESCE(c.numero, '(rascunho)')             AS certificado,
       e.codigo_tag                                 AS tag,
       t.nome                                       AS tecnico,
       c.data_medicao                               AS calibrado_em,
       COUNT(m.id_medicao)                          AS pontos,
       SUM(m.status = 'REPROVADO')                  AS reprovados,
       CASE WHEN SUM(m.status = 'REPROVADO') > 0
            THEN 'REPROVADO' ELSE 'APROVADO' END    AS parecer
  FROM certificados c
  JOIN equipamentos e ON e.id_equipamento = c.id_equipamento
  JOIN tecnicos     t ON t.id_tecnico     = c.id_tecnico
  LEFT JOIN medicoes m ON m.id_equipamento = c.id_equipamento
                      AND m.data_medicao   = c.data_medicao
 GROUP BY c.id_certificado
 ORDER BY c.id_certificado"""

SQL_MEDICOES = """
SELECT m.parametro, m.valor_nominal, m.tolerancia_inferior, m.tolerancia_superior,
       m.valor_obtido, m.status, m.fonte_dado
  FROM medicoes m
  JOIN equipamentos e ON e.id_equipamento = m.id_equipamento
 WHERE e.codigo_tag = ?
 ORDER BY m.id_medicao"""

SQL_LOG = """
SELECT l.local, l.campo, l.valor_original, l.valor_tratado
  FROM log_saneamento l
  JOIN certificados c ON c.id_certificado = l.id_certificado
  JOIN equipamentos e ON e.id_equipamento = c.id_equipamento
 WHERE e.codigo_tag = ?
 ORDER BY l.id_log"""


def tabela(titulo: str, colunas: list[str], linhas: list[tuple], limite: int | None = None) -> None:
    """Imprime uma tabela de texto alinhada."""
    print(f"\n{titulo}")
    if not linhas:
        print("  (nenhum registro)")
        return
    mostrar = linhas if limite is None else linhas[:limite]
    texto = [[("NULL" if v is None else str(v)) for v in l] for l in mostrar]
    larguras = [min(34, max(len(c), *(len(l[i]) for l in texto))) for i, c in enumerate(colunas)]
    print("  " + "  ".join(c.ljust(w) for c, w in zip(colunas, larguras)))
    print("  " + "  ".join("-" * w for w in larguras))
    for l in texto:
        print("  " + "  ".join(v[:w].ljust(w) for v, w in zip(l, larguras)))
    if limite is not None and len(linhas) > limite:
        print(f"  ... mais {len(linhas) - limite} linha(s)")


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--banco", type=Path, default=BANCO_PADRAO, help="arquivo .db do programa")
    ap.add_argument("--tag", help="TAG do instrumento para listar medições e log (ex.: 703.1311)")
    ap.add_argument("--log", type=int, default=12, help="quantas linhas do log mostrar (padrão 12)")
    args = ap.parse_args()

    if not args.banco.exists():
        print(f"Banco não encontrado: {args.banco}")
        return 2
    con = sqlite3.connect(f"file:{args.banco}?mode=ro", uri=True)
    con.execute("PRAGMA foreign_keys = ON")
    print(f"Banco: {args.banco}")

    integridade = con.execute("PRAGMA integrity_check").fetchone()[0]
    orfaos = con.execute("PRAGMA foreign_key_check").fetchall()
    print(f"PRAGMA integrity_check ..: {integridade}")
    print(f"PRAGMA foreign_key_check : {'nenhuma chave estrangeira órfã' if not orfaos else orfaos}")

    nomes = ["tecnicos", "equipamentos", "medicoes", "signatarios", "certificados", "log_saneamento"]
    contagem = [(n, con.execute(f"SELECT COUNT(*) FROM {n}").fetchone()[0]) for n in nomes]
    tabela("Registros por tabela", ["tabela", "linhas"], contagem)

    tabela("Histórico de certificados (JOIN certificados x equipamentos x tecnicos x medicoes)",
           ["certificado", "tag", "tecnico", "calibrado_em", "pontos", "reprov.", "parecer"],
           con.execute(SQL_HISTORICO).fetchall())

    tag = args.tag
    if tag is None:
        ultimo = con.execute("SELECT e.codigo_tag FROM certificados c JOIN equipamentos e "
                             "ON e.id_equipamento = c.id_equipamento "
                             "ORDER BY c.id_certificado DESC LIMIT 1").fetchone()
        tag = ultimo[0] if ultimo else None
    if tag:
        tabela(f"Medições gravadas do instrumento {tag}",
               ["parametro", "nominal", "tol-", "tol+", "obtido", "status", "fonte"],
               con.execute(SQL_MEDICOES, (tag,)).fetchall())
        log = con.execute(SQL_LOG, (tag,)).fetchall()
        tabela(f"Log de saneamento do instrumento {tag} ({len(log)} transformações)",
               ["celula", "campo", "valor original", "valor gravado"], log, limite=args.log)
    con.close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
