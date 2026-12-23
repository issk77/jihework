"""Closed business bounds. A boundary never becomes an observed report value."""
from decimal import Decimal, ROUND_HALF_UP, InvalidOperation

import audit
import baselines
import source_manifest
import workbook_layout as layout

LABELS = {"interval": "区间", "minimum": "不低于", "maximum": "不高于"}


def catalog(sheets, kind):
    suffix = "上限" if kind == "maximum" else "下限"

    def match(name):
        text, unit = layout.split_unit(name)
        if text.endswith(suffix):
            return text.removesuffix(suffix).rstrip("_ ") + (f"({unit})" if unit else "")
        return name

    return [{**sheet, "headers": [[match(v) for v in row] for row in sheet["headers"]]} for sheet in sheets]


def add_upper_columns(item, headers, columns):
    upper = [layout.split_unit(h)[0].removesuffix("上限").rstrip("_ ")
             if layout.split_unit(h)[0].endswith("上限") else None for h in headers]
    matches = layout.columns_for(upper, columns)
    for column in columns:
        if column not in item["fields"] or column not in matches:
            raise ValueError(f"区间基线需要唯一的「{layout.split_unit(column)[0]}下限」和「{layout.split_unit(column)[0]}上限」列。")
        item["fields"][column + "上限"] = matches[column]


def number(value, precision, where):
    try:
        n = Decimal(str(value))
        if not n.is_finite() or (not precision and n != n.to_integral_value()):
            raise ValueError
        return n.quantize(Decimal(1).scaleb(-precision), rounding=ROUND_HALF_UP)
    except (InvalidOperation, ValueError):
        raise ValueError(f"{where} 的边界为空或数值格式不符合指标精度。") from None


def prepare(book, payload, kind, prior=None):
    standard = payload["standard"]
    if not isinstance(standard, str) or standard not in LABELS or kind not in ("snapshot", "external"):
        raise ValueError("区间或阈值仅适用于自选基线文件与冻结快照。")
    rules = payload["rules"]
    if not rules or rules.keys() - audit.METRICS.keys():
        raise ValueError("请先选择可用的指标。")
    widths = payload.get("half_widths", {})
    if not isinstance(widths, dict):
        raise ValueError("请按指标填写区间半宽。")
    interval = standard == "interval"
    info = {"kind": kind, "standard": standard, "metrics": {}, "values": {},
            "version_note": LABELS[standard] + "判定，含边界。差额为重算到最近边界的距离。与期望值模式不可直接比较漂移。"}
    if prior:
        info.update(source=f'已冻结快照 #{prior["frozen"]["id"]} · {prior["name"]}',
                    months=prior["months"], frozen=prior["frozen"], reports_hash=prior["reports_hash"])
        reuse = any(s.get("standard") for s in prior.get("metric_snapshot", []))
        if reuse:
            info["version_note"] += "沿用快照已冻结的逐组边界。"
        else:
            info["version_note"] += "以冻结报表值为中心，上下各加减本次半宽。" if interval else "冻结报表值为阈值。"
        if set(prior["months"]) != set(book["months"]):
            raise ValueError("快照期间与当前期间不同，无法使用该标准。")
    else:
        path = payload["baseline_path"]
        digest = baselines.digest(path)
        import baseline_mapping
        external = audit.load_baseline(path, book, rules, allow_different_period=True, standard=standard,
                                       mapping=payload.get("baseline_mapping"))
        info["provenance"] = baseline_mapping.provenance(payload, external, digest)
        if digest != baselines.digest(path):
            raise ValueError("基线文件在读取时发生变化，请重新选择。")
        source_manifest.add_baseline(book["quality"], external, digest)
        info.update(source="外部报表文件 · " + external["name"], months=external["baseline_months"], reports_hash=digest)
        info["version_note"] += ("指标列或下限列为下限，上限列为上限。" if interval else
                                 "指标列为" + ("下限。" if standard == "minimum" else "上限。"))
    bounds = {}
    for key in rules:
        spec = audit.DEFINITIONS[key]
        precision, column, role = spec["precision"], spec["column"], spec["report"]
        label = spec["label"]
        groups = bounds[key] = {}
        if prior:
            frozen = baselines.definitions(prior).get(key, {})
            if not frozen or frozen.get("unit") != audit.unit_info(book, key)["unit"]:
                raise ValueError(f"快照缺少{label}或单位不一致。")
            if reuse:
                if frozen.get("standard", {}).get("type") != standard:
                    raise ValueError("请使用与冻结快照一致的基线类型和阈值方向。")
                if widths.get(key):
                    raise ValueError("快照已冻结区间，请清空半宽以沿用原边界。")
                groups.update({r["bucket"]: r["bounds"] for r in prior["metrics"].get(key, {}).get("rows", [])
                               if r.get("bounds")})
                records = []
            else:
                records = [(r["bucket"], r["reported"], None) for r in prior["metrics"].get(key, {}).get("rows", [])
                           if r["status"] != "报表缺行"]
            if interval and not reuse:
                width = number(widths.get(key), precision, label + "区间半宽")
                if width < 0:
                    raise ValueError("区间半宽必须是非负数。")
        else:
            report = external["reports"].get(role, {})
            if column not in report.get("columns", {}):
                raise ValueError(f"基线文件缺少{label}的对应列。")
            for field in (column, column + "上限"):
                unit = external["units"][role].get(field)
                if unit and unit != audit.unit_info(book, key)["unit"]:
                    raise ValueError(f"{label}基线与重算单位不一致，请核对单位。")
            records = [(str(r.get(spec["grain"]) or "").strip(), r.get(column), r.get(column + "上限"))
                       for _, r in report["rows"]]
        for bucket, value, upper in records:
            if not bucket or bucket in groups or (role == "07" and not audit.valid_month(bucket)):
                raise ValueError(f"{label}基线分组「{bucket}」无效或重复。")
            if role == "07" and bucket not in book["months"]:
                continue
            where = f"{label} · {bucket}"
            n = number(value, precision, where)
            if interval:
                low, high = (n-width, n+width) if prior else (n, number(upper, precision, where))
                if low > high:
                    raise ValueError(f"{where} 下限不能高于上限。")
                groups[bucket] = {"lower": str(low), "upper": str(high), "label": f"[{low}, {high}]"}
            elif standard == "minimum":
                groups[bucket] = {"lower": str(n), "label": f"≥ {n}"}
            else:
                groups[bucket] = {"upper": str(n), "label": f"≤ {n}"}
        info["metrics"][key] = {"version": audit.fingerprint([standard, groups]), "coverage": len(groups),
                                "reason": "不与期望值模式比较漂移" if groups else "无基线"}
        info["values"][key] = {b: item["label"] for b, item in groups.items()}
    book.update(standard=standard, bounds=bounds)
    return info


def evaluate(expected, bounds, required, precision, materiality):
    rows = []
    for bucket in sorted(set(expected) | set(bounds) | set(required)):
        limit = bounds.get(bucket)
        value = expected.get(bucket)
        row = {"bucket": bucket, "reported": None, "expected": value, "bounds": limit,
               "difference": None, "severity": "阻断"}
        rows.append(row)
        if not limit or bucket not in expected or value is None:
            state = "基线缺组" if not limit else "重算缺行" if bucket not in expected else "数值为空"
            row.update(status=state, reason=state + "，无法判定。")
            continue
        try:
            n = number(value, precision, bucket)
        except ValueError:
            row.update(status="数值格式错误", reason="重算值不符合指标精度。")
            continue
        edges = [Decimal(limit[k]) for k in ("lower", "upper") if k in limit]
        distance = min(abs(edge - n) for edge in edges)
        if "lower" in limit and n < edges[0]:
            outcome = "低于下限"
        elif "upper" in limit and n > edges[-1]:
            outcome = "高于上限"
        else:
            outcome = "在区间内" if len(edges) == 2 else "达到阈值"
        passed = outcome in ("在区间内", "达到阈值")
        row.update(status="通过" if passed else "数值偏差", outcome=outcome,
                   severity="正常" if passed else "提示" if distance < materiality else "重要",
                   difference=format(distance, "f"), reason=f'{outcome} · {limit["label"]}，距最近边界 {distance}。')
    return rows


def link(result, info):
    result.update(baseline_info=info, baseline=None, baseline_name=info["source"],
                  group_baselines={}, uncompared_groups={})
    for key in info["metrics"]:
        groups = result["group_baselines"][key] = {}
        for row in result["metrics"][key].get("rows", []):
            groups[row["bucket"]] = {"source": info["source"], "reported": None, "bounds": row["bounds"],
                                     "version": info["metrics"][key]["version"],
                                     "reason": "基线缺组" if not row["bounds"] else "边界判定，与期望值不可直接比较漂移。"}
        result["uncompared_groups"][key] = list(groups)
    return {"metrics": {}}
