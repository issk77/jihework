"""载入并校验 `metrics.json`，向识别与规则提取模块提供解析配置、四项内置指标、已审批定义和报表列映射。"""

import metric_config
from copy import deepcopy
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


def dependencies(metrics, fields, calc):
    conditional, candidates = {}, []
    for key, base in metrics.items():
        if key not in BUILTINS:
            continue
        conditional.update({k: v for k, v in base.get("conditional_required", {}).items() if k in fields})
        for trial in base["candidates"]:
            if calc.get("numerator", {}).get("event") and "deduplicate" in trial["changes"]:
                continue
            if (trial["changes"].keys() <= set(fields) and (not trial["additional_success"] or "success" in fields)
                    and trial not in candidates):
                candidates.append(trial)
    return {"conditional_required": conditional, "candidates": candidates}


def upgrade(registry):
    """Normalize legacy files on read. Only a later approved save writes the backed-up registry."""
    registry.pop("templates", None)
    examples = registry.get("examples", {})
    for name in ("aov", "refund_rate"):
        example = examples.get(name)
        if example and "dedup_scope" not in example["calculation"]:
            calc = example["calculation"]
            calc.update(dedup_scope="eligible", filter="states")
            if name == "refund_rate":
                calc["numerator"]["event"] = "positive_refund_month_end"
                example["defaults"]["states"] = ["已支付"]
    for spec in registry["metrics"].values():
        name = spec.get("template")
        if name not in ("aov", "refund_rate", "repurchase_rate") or spec.get("status") not in ("approved", "disabled"):
            continue
        del spec["template"]
        if name == "repurchase_rate":
            spec["special"] = name
            continue
        # Match by saved template ID only. Never reinterpret a user's existing status-based ratio.
        calc = deepcopy(examples[name]["calculation"])
        required, fields = metric_config.validate(calc, spec["grain"], registry["sources"])
        spec.pop("sql")
        spec.update(calculation=calc, defaults=spec["source_rule"].copy(), required=required, rule_fields=fields,
                    **dependencies(registry["metrics"], fields, calc))
        spec["next_check"] = "核对已审批定义与本次确认口径。"
        spec["evidence_hint"] = "核对有效订单、归月和去重口径。"
        if name == "aov" and spec["defaults"]["deduplicate"]:
            spec["review"]["dedup"] = "先筛选再按月、订单号及参与计算的金额列去重"
    return registry


upgrade(REGISTRY)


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
        if key in BUILTINS or "calculation" in spec:
            if key not in BUILTINS and (not spec.get("revision") or not spec.get("updated") or not spec.get("defaults")):
                raise ValueError(f"指标 {key} 缺少草稿审批记录。")
            required, fields = metric_config.validate(spec.get("calculation"), spec.get("grain"), REGISTRY["sources"])
            if "sql" in spec or required != spec.get("required") or fields != spec.get("rule_fields"):
                raise ValueError(f"指标 {key} 的来源字段或规则与定义不一致，配置指标禁止 SQL。")
        elif not spec.get("sql"):
            raise ValueError(f"指标 {key} 缺少已审核的配置。")
        if status != "approved":
            raise ValueError(f"指标 {key} 缺少已审核的配置。")
        enabled[key] = spec
    return enabled


DEFINITIONS = active(REGISTRY["metrics"])
REPORTS = {}
for definition in DEFINITIONS.values():
    REPORTS.setdefault(definition["report"], [definition["grain"]]).append(definition["column"])
