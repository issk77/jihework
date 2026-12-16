"""Shared metric metadata for workbook recognition and rule extraction."""

import json
from pathlib import Path


REGISTRY_FILE = Path(__file__).with_name("metrics.json")
REGISTRY = json.loads(REGISTRY_FILE.read_text(encoding="utf-8-sig"))
BUILTINS = frozenset({"gmv", "orders", "conversion", "units"})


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
