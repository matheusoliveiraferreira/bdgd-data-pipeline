"""Script de manutenção — limpa as tabelas de dados de ERROS/IMPORTAÇÕES da
base ``data/bdgd.db`` (preservando usuários, schedules, casos consumidor,
tratativas, atividade e o histórico bruto BDGD em ``bdgd_audit_history_raw``)
e re-importa todos os xlsx de ``ARQUIVOS/`` exibindo o progresso por arquivo.

Uso:
    python resetar_base_erros.py            # reset + reingestao
    python resetar_base_erros.py --so-reset # apenas reset (sem reingestao)
    python resetar_base_erros.py --tudo     # tambem limpa o RAW do audit history

IMPORTANT: Pare o app.py antes de rodar este script para evitar concorrencia.
"""
import argparse
import os
import sqlite3
import sys
import time

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "data", "bdgd.db")

TABELAS_RESET = [
    "erros",
    "registros",
    "data_imports",
    "historico_snapshots",
    "validacao_auditoria",
    "bdgd_audit_corrections",
    "bdgd_audit_imports",
]
TABELAS_RESET_TUDO = TABELAS_RESET + ["bdgd_audit_history_raw"]

def reset_tables(tables):
    if not os.path.exists(DB_PATH):
        print(f"[RESET] DB nao encontrado: {DB_PATH}")
        return
    conn = sqlite3.connect(DB_PATH, timeout=30.0)
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA busy_timeout=30000")
    existentes = {r[0] for r in conn.execute(
        "SELECT name FROM sqlite_master WHERE type='table'"
    ).fetchall()}
    for t in tables:
        if t in existentes:
            n_antes = conn.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0]
            conn.execute(f"DELETE FROM {t}")
            print(f"[RESET] {t}: {n_antes} linhas removidas")
        else:
            print(f"[RESET] {t}: tabela nao existe (ok)")
    # Reseta autoincrement
    if "sqlite_sequence" in existentes:
        for t in tables:
            conn.execute("DELETE FROM sqlite_sequence WHERE name=?", (t,))
    conn.execute("VACUUM")
    conn.commit()
    conn.close()
    print(f"[RESET] Concluido. DB compactado.")

def reingerir():
    print("[INGEST] Importando app.py para reaproveitar a logica de ingestao...")
    sys.path.insert(0, BASE_DIR)
    import app  # noqa: E402

    print(f"[INGEST] {len(app.FILE_CATEGORY_MAP)} arquivos mapeados.")
    db = app._connect_db()
    inicio = time.time()
    total_ok = 0
    total_err = 0
    for i, (fn, info) in enumerate(app.FILE_CATEGORY_MAP.items(), 1):
        t0 = time.time()
        try:
            res = app.ingest_file(db, fn, info, force=True)
            db.commit()
            dt = time.time() - t0
            if res is None:
                print(f"  [{i:2}/{len(app.FILE_CATEGORY_MAP)}] {fn:55} -> ARQUIVO AUSENTE ({dt:5.1f}s)")
                total_err += 1
            else:
                print(f"  [{i:2}/{len(app.FILE_CATEGORY_MAP)}] {fn:55} -> {res:10} ({dt:5.1f}s)")
                total_ok += 1
        except Exception as e:
            try: db.rollback()
            except Exception: pass
            print(f"  [{i:2}/{len(app.FILE_CATEGORY_MAP)}] {fn:55} -> ERRO: {e}")
            total_err += 1
    try:
        app.save_historical_snapshot(db); db.commit()
        print("[INGEST] Snapshot historico salvo.")
    except Exception as e:
        print(f"[INGEST] Aviso snapshot: {e}")
    db.close()

    print(f"\n[INGEST] Resumo: {total_ok} OK, {total_err} com problema. "
          f"Tempo total: {time.time()-inicio:.1f}s")

    # Conta erros por categoria como verificacao final
    conn = sqlite3.connect(DB_PATH, timeout=30.0)
    conn.row_factory = sqlite3.Row
    print("\n[VERIFICACAO] Erros gravados por categoria:")
    for r in conn.execute(
        "SELECT categoria, COUNT(*) as t FROM erros GROUP BY categoria ORDER BY t DESC"
    ).fetchall():
        print(f"   {r['categoria']:35} {r['t']:>8}")
    conn.close()

if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("--so-reset", action="store_true", help="apenas limpa tabelas, sem reingestao")
    p.add_argument("--tudo", action="store_true", help="tambem limpa bdgd_audit_history_raw")
    args = p.parse_args()

    print("=" * 60)
    print(" RESET BASE DE ERROS BDGD")
    print("=" * 60)
    print(f" DB: {DB_PATH}")
    print(f" Modo: {'TUDO (inclui RAW audit)' if args.tudo else 'SOMENTE ERROS/IMPORTS'}")
    print(f" Reingestao: {'NAO' if args.so_reset else 'SIM'}")
    print("=" * 60)

    confirm = input("\nConfirma a operacao? (s/N): ").strip().lower()
    if confirm != "s":
        print("Abortado.")
        sys.exit(0)

    tables = TABELAS_RESET_TUDO if args.tudo else TABELAS_RESET
    reset_tables(tables)
    if not args.so_reset:
        reingerir()
    print("\nDONE.")
