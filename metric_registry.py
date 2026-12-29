"""Shared metric metadata for workbook recognition and rule extraction."""

import json
import re
from pathlib import Path


REGISTRY_FILE = Path(__file__).with_name("metrics.json")
REGISTRY = json.loads(REGISTRY_FILE.read_text(encoding="utf-8-sig"))
if not isinstance(REGISTRY.get("parsing", {}), dict):
    raise ValueError("metrics.json 的 parsing 必须是对象。")
PARSING = {
    "date_formats": ["%Y%m%d", "%Y.%m.%d", "%d/%m/%Y"],
    "currency_symbols": ["$", "£", "€"],
    "multipliers": {"万": 10000, "千": 1000},
    "european_decimal": True,
    "accounting_negative": True,
    **REGISTRY.get("parsing", {}),
}
if (not isinstance(PARSING["date_formats"], list)
        or not all(isinstance(fmt, str) and re.fullmatch(r"(?:%[Ymd]|[^%\d])+", fmt)
                   and all(fmt.count(t) == 1 for t in ("%Y", "%m", "%d"))
                   for fmt in PARSING["date_formats"])
        or not isinstance(PARSING["currency_symbols"], list)
        or not all(isinstance(s, str) and len(s) == 1 and s not in "+-.,%()" and not s.isalnum() and not s.isspace() for s in PARSING["currency_symbols"])
        or not isinstance(PARSING["multipliers"], dict)
        or not all(s.isalpha() and type(n) is int and n > 0 for s, n in PARSING["multipliers"].items())
        or any(type(PARSING[k]) is not bool for k in ("european_decimal", "accounting_negative"))):
    raise ValueError("请检查 metrics.json 中的日期格式、货币符号、单位倍数和解析开关。")
BUILTINS = frozenset({"gmv", "orders", "conversion", "units"})
TEMPLATES = {key: {**spec, "template": key, "grain": "月份", "status": "draft"}
             for key, spec in REGISTRY.get("templates", {}).items()}


def active(metrics):
    if not isinstance(metrics, dict) or not BUILTINS <= metrics.keys():
        raise ValueError("metrics.json 缺少内置指标。")
    enabled = {}
    for key, spec in metrics.items():
        if not isinstance(spec, dict):
            raise ValueError("指标配置格式有误。")
        status = spec.get("status", "approved" if key in BUILTINS else None)
        if status in ("draft", "disabled") and key not in BUILTINS:
            continue
        if status != "approved" or (key not in BUILTINS and not spec.get("sql")):
            raise ValueError(f"指标 {key} 缺少已审核的配置。")
        enabled[key] = spec
    return enabled


DEFINITIONS = active(REGISTRY["metrics"])
REPORTS = {}
for definition in DEFINITIONS.values():
    REPORTS.setdefault(definition["report"], [definition["grain"]]).append(definition["column"])
