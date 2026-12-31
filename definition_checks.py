"""从口径文档和补充文本中抽取显式业务规则，保留原文位置，并将冲突说法提交人工复核而非自动裁决。"""

import re

from metric_registry import DEFINITIONS


def supplement(workbook, text, definitions):
    if not isinstance(text, str) or len(text) > 16000:
        raise ValueError("补充口径需为不超过 16,000 字的文本。")
    names = {alias: spec["document"] for spec in definitions.values()
             for alias in (spec["label"], spec["document"], spec["column"])}
    names.update({"月份归属": "月份归属", "品类": "品类"})
    parts = {}
    current = None
    for line_no, line in enumerate(text.splitlines(), 1):
        line = line.strip()
        if not line:
            continue
        title, *body = re.split(r"[：:]", line.lstrip("# ").strip(), maxsplit=1)
        if title.strip() in names:
            current = names[title.strip()]
            if current in parts:
                raise ValueError(f"补充口径第 {line_no} 行重复定义了「{current}」。")
            parts[current] = {"cell": f"补充文档第 {line_no} 行", "text": ""}
            line = body[0].strip() if body else ""
        elif line.startswith("# ") and not parts:
            continue
        elif line.startswith("#") or not current:
            raise ValueError(f"补充口径第 {line_no} 行无法识别，请用「指标名：说明」或 Markdown 二级标题。")
        if line:
            parts[current]["text"] += ("\n" if parts[current]["text"] else "") + line
    if text.strip() and not parts:
        raise ValueError("补充文档缺少可识别的指标名。")
    for key, part in parts.items():
        if not part["text"]:
            raise ValueError(f"请填写「{key}」的口径说明。")
    workbook["documents"].update(parts)


STATE_LIST = re.compile(
    r"状态(?:仅含|仅限|为|包括|只含|仅包含)\s*[：:]?\s*"
    r"([「“][^」”]+[」”](?:[、,，;；/／\s]+[「“][^」”]+[」”])*"
    r"|[\w-]+(?:[、,，;；/／\s]+(?!(?:按|以|不|去重|仅计|扣除|含运费|每月|订单号))[\w-]+)*)"
)


def split_states(text):
    return sorted({s for s in re.split(r"[「」“”、,，;；/／\s]+", text) if s})


def extract(metric, proof, document):
    """Competing statements are surfaced for review, never decided by match order."""
    if defaults := DEFINITIONS[metric].get("defaults"):
        source = proof[document]
        return {key: {"state": "已识别", "value": value, "cell": source["cell"], "quote": source["text"]}
                for key, value in defaults.items()}
    if not DEFINITIONS[metric]["rule_fields"]:
        return {}
    fields = {}

    def record(key, value, source, phrase):
        item = fields.setdefault(key, {"value": value, "cell": source["cell"], "quote": phrase})
        if item["value"] != value:
            item["value"] = None
            item["quote"] += " / " + phrase
            if source["cell"] not in item["cell"]:
                item["cell"] += "、" + source["cell"]

    for name, source in proof.items():
        text = source["text"]
        if name in ("有效订单数", document) and "states" in DEFINITIONS[metric]["rule_fields"]:
            # Preserve semicolons inside lists before splitting the other clauses.
            for clause in re.split(r"[。\n]", text):
                for match in STATE_LIST.finditer(clause):
                    prefix = re.split(r"[；;，,]", clause[:match.start()])[-1]
                    if re.search(r"废止|早期版本|旧版|历史口径|曾按|待确认|待补充|未明确", prefix + match[0]):
                        continue
                    if states := split_states(match[1]):
                        record("states", states, source, match[0])
        for phrase in re.split(r"[。；;\n]|，(?=现行|现按|当前|曾按|历史|旧版)", text):
            phrase = phrase.strip()
            if not phrase or re.search(r"废止|早期版本|旧版|历史口径|曾按|待确认|待补充|未明确", phrase):
                continue
            if name in ("月份归属", document) and "time_field" in DEFINITIONS[metric]["rule_fields"]:
                for date in re.findall(r"(?<!不)(?:按|以)\s*[「“]?(下单时间|支付时间)", phrase):
                    record("time_field", date, source, phrase)
            if name == document or name == "有效订单数":
                if re.search(r"不去重|不做去重|按订单行计数", phrase):
                    record("deduplicate", False, source, phrase)
                elif re.search(r"COUNT\s*\(\s*DISTINCT\s+(?:order_id|session_id)|会话级去重|只算一次|按订单号去重", phrase, re.I):
                    record("deduplicate", True, source, phrase)
            if name == "GMV":
                for term in re.findall(r"(?:不含|不包含|不计入|包含|含|计入|加上|\+\s*)运费", phrase):
                    record("include_shipping", not term.startswith("不"), source, phrase)
                for term in re.findall(r"(?:不扣除?|不扣减|扣除|扣减|[-−]\s*)(?:订单)?优惠(?:金额)?", phrase):
                    record("deduct_discount", not term.startswith("不"), source, phrase)
                for token, value in ((r"截至月末|月末前|月底前", "month_end"),
                                     (r"不扣(?:除|减)?退款", "none"), (r"快照日|截至快照", "snapshot")):
                    if "退款" in phrase and re.search(token, phrase):
                        record("refund_cutoff", value, source, phrase)
            if name == "品类":
                match = re.search(r"以[^。]{0,12}?(商品表|明细表).{0,12}为准", phrase)
                if match:
                    record("category_source", "products" if match[1] == "商品表" else "items", source, phrase)
    for key in DEFINITIONS[metric]["rule_fields"]:
        if key in fields:
            fields[key]["state"] = "文档冲突" if fields[key]["value"] is None else "已识别"
        else:
            fields[key] = {"state": "未识别", "value": None, "has_document": document in proof}
    return fields


def review(metric, proof, spec, rule, fields=None):
    if fields is None:
        fields = extract(metric, proof, spec["document"])
    issues = []
    if spec["document"] not in proof:
        issues.append({"message": "缺少本指标的口径原文，请核实确认依据。"})
    for key, item in fields.items():
        value = rule.get(key)
        if isinstance(value, list) and all(isinstance(v, str) for v in value):
            value = sorted(set(value))
        if item["state"] == "未识别":
            if item["has_document"]:
                issues.append({**item, "field": key, "confirmed": value,
                               "message": "文档未明确该字段，请核对当前取值。"})
        elif item["value"] is None or item["value"] != value:
            issues.append({**item, "field": key, "confirmed": value,
                           "message": "文档存在多种说法" if item["value"] is None else "确认口径与文档不符"})
    return issues
