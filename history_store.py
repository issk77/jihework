"""Versioned local history, shared by the dashboard and review jobs."""
from contextlib import closing
from datetime import datetime, timezone
import json
from pathlib import Path
import sqlite3
from hashlib import sha256


def initial_schema(db):
    import baselines
    baselines.schema(db)
    db.execute("""CREATE TABLE IF NOT EXISTS runs (
        id INTEGER PRIMARY KEY, created TEXT NOT NULL, name TEXT NOT NULL, mode TEXT NOT NULL,
        source_hash TEXT NOT NULL, rule_hash TEXT NOT NULL, engine TEXT NOT NULL, result TEXT NOT NULL
    )""")
    db.execute("CREATE TABLE IF NOT EXISTS dashboard_settings (name TEXT PRIMARY KEY, value TEXT NOT NULL)")
    db.execute("""CREATE TABLE IF NOT EXISTS business_sql (
        run_id INTEGER NOT NULL REFERENCES runs(id), metric TEXT NOT NULL, sql TEXT NOT NULL,
        PRIMARY KEY (run_id, metric)
    )""")
    db.execute("""CREATE TABLE IF NOT EXISTS human_verdicts (
        run_id INTEGER NOT NULL REFERENCES runs(id), metric TEXT NOT NULL, bucket TEXT NOT NULL,
        verdict TEXT NOT NULL, note TEXT NOT NULL, created TEXT NOT NULL,
        PRIMARY KEY (run_id, metric, bucket)
    )""")
    db.execute("""CREATE TABLE IF NOT EXISTS agent_reviews (
        run_id INTEGER PRIMARY KEY, attempt TEXT NOT NULL, status TEXT NOT NULL,
        updated REAL NOT NULL, payload TEXT NOT NULL
    )""")
    db.execute("""CREATE TABLE IF NOT EXISTS agent_decisions (
        run_id INTEGER NOT NULL, task_id TEXT NOT NULL, metric TEXT NOT NULL,
        decision TEXT NOT NULL, original_assessment TEXT NOT NULL, final_assessment TEXT NOT NULL,
        note TEXT NOT NULL, created TEXT NOT NULL, PRIMARY KEY (run_id, metric)
    )""")
    # IF NOT EXISTS alone would silently accept incompatible legacy tables.
    db.execute("SELECT id,created,name,mode,source_hash,rule_hash,engine,result FROM runs LIMIT 0")
    db.execute("SELECT run_id,metric,bucket,verdict,note,created FROM human_verdicts LIMIT 0")
    db.execute("SELECT run_id,metric,sql FROM business_sql LIMIT 0")
    db.execute("SELECT name,value FROM dashboard_settings LIMIT 0")
    db.execute("SELECT run_id,attempt,status,updated,payload FROM agent_reviews LIMIT 0")
    db.execute("SELECT run_id,task_id,metric,decision,original_assessment,final_assessment,note,created FROM agent_decisions LIMIT 0")
    db.execute("SELECT id,run_id,created,confirmed_by,note,evidence FROM baseline_snapshots LIMIT 0")
    db.execute("SELECT digest,evidence FROM baseline_exports LIMIT 0")


def check_cache_schema(db):
    db.execute("""CREATE TABLE IF NOT EXISTS model_checks (
        fingerprint TEXT PRIMARY KEY, result TEXT NOT NULL
    )""")


def persistent_history(db):
    # v1 already owns runs and verdicts. Keep retest evidence separate from the frozen report.
    db.execute("""CREATE TABLE IF NOT EXISTS run_retests (
        original_id INTEGER NOT NULL REFERENCES runs(id), run_id INTEGER NOT NULL REFERENCES runs(id),
        metric TEXT NOT NULL, bucket TEXT NOT NULL, status TEXT NOT NULL, reason TEXT,
        PRIMARY KEY (original_id, metric, bucket, run_id)
    )""")
    db.execute("CREATE INDEX IF NOT EXISTS runs_by_name ON runs(mode, name, id)")
    db.execute("""CREATE INDEX IF NOT EXISTS runs_by_workbook
                  ON runs(mode, json_extract(result, '$.workbook_key'), id)""")
    db.execute("""CREATE INDEX IF NOT EXISTS runs_by_document
                  ON runs(json_extract(result, '$.document_hash'), id)""")


MIGRATIONS = (initial_schema, check_cache_schema, persistent_history)


def backup(path, reason):
    stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%S%fZ")
    target = path.with_name(f"{path.name}.{reason}.{stamp}.sqlite3")
    target.touch(exist_ok=False)
    # A separate reader sees committed pages including the WAL while the writer holds RESERVED.
    with closing(sqlite3.connect(path.as_uri() + "?mode=ro", uri=True)) as src, closing(sqlite3.connect(target)) as dst:
        src.backup(dst)
        if dst.execute("PRAGMA quick_check").fetchone()[0] != "ok":
            raise ValueError("备份完整性检查失败")
    return target


def connect(path):
    path = Path(path).resolve()
    path.parent.mkdir(parents=True, exist_ok=True)
    db = sqlite3.connect(path)
    db.row_factory = sqlite3.Row
    copy = None
    try:
        while True:
            version = db.execute("PRAGMA user_version").fetchone()[0]
            if version == len(MIGRATIONS):
                return db
            if not 0 <= version < len(MIGRATIONS):
                raise ValueError(f"历史库版本 {version} 不受支持，请使用匹配的工作台版本")
            with db:
                db.execute("BEGIN IMMEDIATE")
                if db.execute("PRAGMA user_version").fetchone()[0] != version:
                    continue
                copy = None
                if path.stat().st_size or db.execute("SELECT 1 FROM sqlite_master").fetchone():
                    copy = backup(path, f"v{version}")
                for migrate in MIGRATIONS[version:]:
                    migrate(db)
                db.execute(f"PRAGMA user_version={len(MIGRATIONS)}")
    except Exception as error:
        db.close()
        recovery = (f"关闭工作台，另存原库及其 -wal、-shm 文件，再将备份 {copy} 复制到 {path} 后重启。"
                    if copy else f"未提交本次迁移，请检查 {path} 的版本、权限和磁盘空间后重试。")
        raise ValueError(f"历史库升级失败，{error}。{recovery}") from error


def prior_workbooks(db, run):
    """Newest first, excluding the opened report and any runs created after it."""
    if not run.get("workbook_key") or not run.get("mapping_hash") or run.get("demo"):
        return
    for row in db.execute("""
        SELECT id, json_remove(result, '$.issues', '$.diagnostics', '$.quality', '$.monthly') AS result
        FROM runs WHERE name=? AND mode=? AND id < ?
        AND json_extract(result, '$.workbook_key')=? ORDER BY id DESC
    """, (run["name"], run["mode"], run.get("id", 2**63-1), run["workbook_key"])):
        yield row["id"], json.loads(row["result"])


def cleanup(path, keep, confirm=False, *, preview=None):
    if type(keep) is not int or not 1 <= keep <= 100000 or type(confirm) is not bool:
        raise ValueError("请指定要保留的最近运行数（1 至 100000）。")
    with closing(connect(path)) as db, db:
        db.execute("BEGIN IMMEDIATE")
        # Preserve annotated runs and later reports that may substantiate a retest.
        ids = db.execute("""SELECT id FROM runs r
          WHERE id < COALESCE((SELECT id FROM runs ORDER BY id DESC LIMIT 1 OFFSET ?),0)
          AND id NOT IN (SELECT run_id FROM business_sql UNION SELECT run_id FROM human_verdicts
             UNION SELECT run_id FROM agent_reviews UNION SELECT run_id FROM agent_decisions
             UNION SELECT run_id FROM baseline_snapshots UNION SELECT run_id FROM run_retests
             UNION SELECT original_id FROM run_retests)
          AND NOT EXISTS (SELECT 1 FROM human_verdicts h JOIN runs a ON h.run_id=a.id
             WHERE h.verdict='已修复' AND a.id<r.id AND h.created<r.created AND a.mode=r.mode
             AND json_extract(a.result,'$.workbook_key')=json_extract(r.result,'$.workbook_key')
             AND json_extract(a.result,'$.months')=json_extract(r.result,'$.months')) ORDER BY id""", (keep-1,)).fetchall()
        token = sha256(str([keep, *(row[0] for row in ids)]).encode()).hexdigest()
        if confirm and preview is not None and preview != token:
            raise ValueError("待清理记录已变动，请重新预览后确认。")
        copy = None
        if confirm and ids:
            copy = str(backup(Path(path).resolve(), "cleanup"))
            db.executemany("DELETE FROM runs WHERE id=?", ids)
        return {"count": len(ids), "backup": copy, "preview": token}
