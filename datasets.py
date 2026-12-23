"""Local file selection, preview and reusable column mappings."""
from contextlib import closing
from hashlib import file_digest
import json
from pathlib import Path
import re
import sqlite3
from tempfile import TemporaryDirectory
from urllib.parse import unquote
from uuid import uuid4

import audit
import operations
from history_store import connect
from workbook_reader import BINARY_FORMATS, TEXT_FORMATS, XML_FORMATS, open_sources, source_paths, reader_name


def upload(server, headers, stream):
    length = int(headers.get("Content-Length", "0"))
    name = unquote(headers.get("X-Filename", ""))
    if (not name or Path(name).name != name or re.search(r'[:/\\\x00-\x1f]', name)
            or Path(name).suffix.lower() not in (BINARY_FORMATS | TEXT_FORMATS | XML_FORMATS)):
        raise ValueError("请选择受支持的 Excel、CSV 或 TSV 文件。")
    if not 0 < length <= 128 * 1024**2:
        raise ValueError("文件为空或超过 128 MB，请检查文件，超大文件请粘贴本机完整路径或拆分后再选。")
    root = Path(server.history_path).resolve().parent
    root.mkdir(exist_ok=True, parents=True)
    if not hasattr(server, "upload_dir"):
        server.__dict__.setdefault("upload_dir", TemporaryDirectory(dir=root, prefix="imports-"))
    folder = Path(server.upload_dir.name) / uuid4().hex
    folder.mkdir()
    path = folder / name
    try:
        with path.open("xb") as target:
            while length:
                operations.stage(f"接收文件 · {name} · 剩余 {length:,} 字节")
                chunk = stream.read(min(length, 1024**2))
                if not chunk:
                    raise ValueError("文件传输中断，请重新选择。")
                target.write(chunk)
                length -= len(chunk)
        operations.stage("文件传输完成", seal=True)
    except (OSError, ValueError):
        path.unlink(missing_ok=True)
        folder.rmdir()
        raise
    return {"path": str(path)}


def digest(paths, hash_file=file_digest):
    values = []
    for path in paths:
        operations.check()
        try:
            with path.open("rb") as f:
                values.append(hash_file(f, "sha256").digest())
        except OSError as error:
            raise ValueError(f"文件读取失败「{path.name}」。请检查文件是否存在、被占用或无权限。") from error
    if len(values) == 1:
        return values[0]
    return bytes.fromhex(audit.fingerprint([v.hex() for v in values]))


def requires_preview(paths):
    return len(paths) > 1 or paths[0].suffix.lower() in TEXT_FORMATS


def preview(raw):
    paths = source_paths(raw)
    before = digest(paths)
    with open_sources(paths, accelerate=False) as book:
        sheets = [{"name": s.title, "reader": reader_name(s),
                   "rows": [[str(cell)[:160] if cell is not None else "" for cell in row]
                            for row in s.iter_rows(max_row=5, max_col=16, values_only=True)]}
                  for s in book]
    if before != digest(paths):
        raise ValueError("预览期间文件已变化，请重新选择。")
    operations.stage("完成预览", seal=True)
    return {"sheets": sheets, "digest": before.hex()}


def pattern(name):
    return re.sub(r'\d+', '#', name.casefold())


def plan_key(paths):
    return "mapping:" + audit.fingerprint(sorted(pattern(p.name) for p in paths))


def pattern_key(paths):
    return "mapping-group:" + audit.fingerprint(sorted({pattern(p.name) for p in paths}))


def headers(book, item):
    row = item["header"]
    head = next(s["headers"] for s in book["catalog"] if s["name"] == item["sheet"])
    if row <= len(head):
        return head[row-1]
    return audit.read_header(book["path"], item["sheet"], row)


def save_plan(history, book):
    mapping = {role: None for role in audit.ROLE_FIELDS}
    for role, item in book["layout"].items():
        mapping[role] = {**item, "signature": audit.fingerprint(headers(book, item))}
    if not book["layout"]:
        raise ValueError("请先映射至少一个角色。")
    with closing(connect(history)) as db, db:
        paths = source_paths(book["path"])
        db.executemany("INSERT OR REPLACE INTO dashboard_settings(name,value) VALUES (?,?)",
                       [(key, audit.encode(mapping)) for key in (plan_key(paths), pattern_key(paths))])


def source_key(value):
    file, sep, title = value.partition(" / ")
    if sep:
        return pattern(file), title.casefold()
    return (pattern(file), "") if Path(file).suffix.lower() in TEXT_FORMATS else ("", value.casefold())


def match_plan(history, raw, differences=None):
    # Preflight may run before the history database exists. Never create or migrate it here.
    if not Path(history).is_file():
        return None, [], None
    paths = source_paths(raw)
    with closing(sqlite3.connect(Path(history).resolve().as_uri() + "?mode=ro", uri=True)) as db:
        if not db.execute("SELECT 1 FROM sqlite_master WHERE name='dashboard_settings'").fetchone():
            return None, [], None
        row = db.execute("SELECT value FROM dashboard_settings WHERE name=?", (pattern_key(paths),)).fetchone()
        if not row:
            row = db.execute("SELECT value FROM dashboard_settings WHERE name=?", (plan_key(paths),)).fetchone()
    if row is None:
        return None, [], None
    saved = json.loads(row[0])
    before = digest(paths).hex()
    with open_sources(paths, accelerate=False) as source:
        book = {"path": raw, "catalog": audit.layout.available_sheets(source)}
    names = [s["name"] for s in book["catalog"]]
    changed = []
    for role, item in saved.items():
        if not item:
            continue
        originals = [item["sheet"], *item.pop("shards", [])]
        matches = []
        for name in originals:
            candidates = [s for s in names if source_key(s) == source_key(name)]
            if not candidates and " / " not in name:
                candidates = [s for s in names if s.endswith(" / " + name)]
            if not candidates and " / " in name and len(paths) == 1:
                candidates = [s for s in names if s == name.partition(" / ")[2]]
            if not candidates:
                matches = []
                break
            matches.extend(s for s in candidates if s not in matches)
        signature = item.pop("signature")
        headings = [headers(book, {**item, "sheet": s}) for s in matches]
        if differences is not None and headings:
            for name, head in zip(matches[1:], headings[1:]):
                if head != headings[0]:
                    differences.append(f"「{matches[0]}」与「{name}」" + audit.layout.header_difference(headings[0], head))
                    break
        if matches and all(signature == audit.fingerprint(head) for head in headings):
            item["sheet"] = matches[0]
            if len(matches) > 1:
                item["shards"] = matches[1:]
            continue
        changed.append(audit.layout.LABELS[role])
    return (None if changed else saved), changed, before
