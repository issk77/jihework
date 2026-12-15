"""Per-model credentials protected by the current Windows user's DPAPI."""

from contextlib import closing
import ctypes
import secrets
import sqlite3
import sys

from agent_adapters import cloud_settings, cloud_target


class Blob(ctypes.Structure):
    _fields_ = [("size", ctypes.c_uint32), ("data", ctypes.c_void_p)]


def protect(data, profile_id, url, model, *, decrypt=False):
    if sys.platform != "win32":
        raise ValueError("本机保存密钥需要 Windows 数据保护服务。")
    # Bind the ciphertext to the saved target, even if the database is edited externally.
    context = "\0".join(("metric-audit", profile_id, url, model)).encode()
    source = Blob(len(data), ctypes.cast(ctypes.c_char_p(data), ctypes.c_void_p))
    entropy = Blob(len(context), ctypes.cast(ctypes.c_char_p(context), ctypes.c_void_p))
    output = Blob()
    crypt = ctypes.WinDLL("crypt32", winmode=0x800)
    kernel = ctypes.WinDLL("kernel32", winmode=0x800)
    function = crypt.CryptUnprotectData if decrypt else crypt.CryptProtectData
    ptr = ctypes.POINTER(Blob)
    function.argtypes = [ptr, ctypes.c_void_p, ptr, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_uint32, ptr]
    function.restype = ctypes.c_int
    kernel.LocalFree.argtypes = [ctypes.c_void_p]
    kernel.LocalFree.restype = ctypes.c_void_p
    # CRYPTPROTECT_UI_FORBIDDEN only. Never enable machine-wide decryption.
    if not function(source, None, entropy, None, None, 1, output):
        if decrypt:
            raise ValueError("当前 Windows 账户无法解密此配置，请重新输入密钥。")
        raise ValueError("Windows 加密失败，未保存密钥。")
    try:
        return ctypes.string_at(output.data, output.size)
    finally:
        ctypes.memset(output.data, 0, output.size)
        kernel.LocalFree(output.data)


def connect(history):
    path = history.with_suffix(".cloud.sqlite3")
    path.parent.mkdir(parents=True, exist_ok=True)
    db = sqlite3.connect(path)
    db.row_factory = sqlite3.Row
    db.execute("PRAGMA secure_delete=ON")
    db.execute("""CREATE TABLE IF NOT EXISTS profiles (
        profile_id TEXT PRIMARY KEY, url TEXT NOT NULL, model TEXT NOT NULL,
        encrypted_key BLOB NOT NULL, active INTEGER NOT NULL, UNIQUE(url, model)
    )""")
    return db


def public_profiles(db):
    rows = db.execute("SELECT profile_id, url, model, active FROM profiles ORDER BY active DESC, rowid DESC")
    return [dict(row) for row in rows]


def profiles(history):
    with closing(connect(history)) as db:
        return public_profiles(db)


def saved_key(db, config, *, allow_model_change=False, require_active=False):
    profile_id = config.get("profile_id")
    row = db.execute("SELECT * FROM profiles WHERE profile_id=?", (profile_id,)).fetchone()
    if not row:
        raise ValueError("此配置已删除或更新，请重新选择云端模型。")
    if require_active and not row["active"]:
        raise ValueError("全局模型已切换或停用，请重新查看云端模型设置后再提交。")
    if config.get("url") != row["url"] or (not allow_model_change and config.get("model") != row["model"]):
        raise ValueError("服务地址或模型与已保存的配置不符，请重新选择。")
    return protect(row["encrypted_key"], profile_id, row["url"], row["model"], decrypt=True).decode("ascii")


def resolve(history, config, *, allow_model_change=False):
    # Older clients can still supply a one-off key without saving it.
    if not isinstance(config, dict) or not config.get("profile_id") or config.get("api_key"):
        return config
    with closing(connect(history)) as db:
        # Testing a saved profile is allowed before activating it.
        key = saved_key(db, config, allow_model_change=allow_model_change, require_active=not allow_model_change)
    return {**config, "api_key": key}


def change(history, config):
    action = config.get("action")
    with closing(connect(history)) as db, db:
        db.execute("BEGIN IMMEDIATE")
        if action == "delete":
            if not db.execute("DELETE FROM profiles WHERE profile_id=?", (config.get("profile_id"),)).rowcount:
                raise ValueError("配置已变化，请重新打开云端模型设置。")
        elif action == "disable":
            db.execute("UPDATE profiles SET active=0 WHERE active=1")
        elif action == "save":
            _, model = cloud_target(config)
            url = config["url"].strip().rstrip("/")
            current = db.execute("SELECT profile_id FROM profiles WHERE url=? AND model=?", (url, model)).fetchone()
            if current and current["profile_id"] != config.get("profile_id"):
                raise ValueError("该模型已保存，请选中已有配置后再更换密钥。")
            key = config.get("api_key")
            if not key and config.get("profile_id"):
                key = saved_key(db, config, allow_model_change=True)
            cloud_settings({**config, "api_key": key})
            if key in url or key in model:
                raise ValueError("请勿将密钥填入服务地址或模型 ID。")
            db.execute("UPDATE profiles SET active=0 WHERE active=1")
            if current and not config.get("api_key"):
                db.execute("UPDATE profiles SET active=1 WHERE profile_id=?", (current["profile_id"],))
            else:
                new_id = secrets.token_urlsafe(24)
                encrypted = protect(key.encode("ascii"), new_id, url, model)
                db.execute("INSERT OR REPLACE INTO profiles VALUES (?, ?, ?, ?, 1)", (new_id, url, model, encrypted))
        else:
            raise ValueError("不支持的配置操作。")
        return public_profiles(db)
