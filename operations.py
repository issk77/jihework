"""Request-local progress for the threaded dashboard. No background queue or stored payloads."""
from contextlib import contextmanager
import re
from threading import Lock, local

_lock = Lock()
_active = {}
_current = local()


class Cancelled(ValueError):
    def __init__(self):
        super().__init__("操作已取消，未提交本次结果。可保留当前映射重试。")


@contextmanager
def track(server, token):
    if not token:
        yield
        return
    if not re.fullmatch("[a-f0-9]{32}", token):
        raise ValueError("进度编号无效。")
    key = (server, token)
    with _lock:
        if key in _active:
            raise ValueError("该操作正在进行。")
        _current.job = _active[key] = {"stage": "准备读取", "cancelled": False, "sealed": False}
    try:
        yield
    finally:
        with _lock:
            del _active[key]
        del _current.job


def status(server, payload):
    token = payload.get("token")
    if not isinstance(token, str):
        raise ValueError("缺少进度编号。")
    with _lock:
        job = _active.get((server, token))
        if not job:
            return {"active": False}
        if payload.get("cancel") is True and not job["sealed"]:
            job["cancelled"] = True
        return {"active": True, **job}


def cancelled():
    job = getattr(_current, "job", None)
    return bool(job and job["cancelled"])


def check():
    if cancelled():
        raise Cancelled()


def stage(text, *, seal=False):
    job = getattr(_current, "job", None)
    if job:
        with _lock:
            check()
            job.update(stage=text, sealed=seal or job["sealed"])
