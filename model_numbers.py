"""核对模型结论中的数值引用是否存在于本次发送内容，防止把元数据、ID 或日期当测量值。"""

from decimal import Decimal, ROUND_HALF_UP
import re


UNITS = {"gmv": "元", "orders": "单", "units": "件", "conversion": "%"}


def metric_unit(key, spec):
    if spec.get("unit"):
        return spec["unit"]
    if key in UNITS:
        return UNITS[key]
    # Use only explicit unit annotations, never guess from the identifier.
    formula = spec.get("review", {}).get("formula", "")
    text = " ".join((spec.get("label", ""), spec.get("column", ""), formula))
    units = set(re.findall(r"[（(](元|单|件)[）)]", text))
    return spec.get("unit") or (units.pop() if len(units) == 1 else "")


NUMBER = re.compile(
    r"(?<!\d)(?:[+−－-][ \t]*)?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?|\.\d+)"
    r"(?:[eE][+-]?\d{1,5})?[%％]?"
)
NORMALIZE = str.maketrans({"−": "-", "－": "-", ",": None, "%": None, "％": None, " ": None, "\t": None})
DATE = re.compile(r"(?<!\d)\d{4}[-/年]\d{1,2}(?:[-/月]\d{1,2}日?|月)?(?!\d)")
UNIT = re.compile(r"\s*(GBP|USD|EUR|CNY|HKD|JPY|个百分点|百分点|亿元|万元|万件|万单|笔订单|个订单|个分组|个组|分组|元|单|件|组|行|条|笔|批|%|％)")
FIELDS = {"报表": "reported", "重算": "expected", "差额": "difference", "偏差": "difference",
          "差值": "difference", "偏高": "difference", "偏低": "difference", "相差": "difference"}


def citations(text, identifiers=()):
    names = {name for name in identifiers if isinstance(name, str) and re.search(r"\d", name)
             and re.search(r"[^\d.\s,%％+−－-]", name)}
    if names:
        text = re.sub("|".join(map(re.escape, sorted(names, key=len, reverse=True))), " ", text)
    text = re.sub(r"(?<![A-Za-z0-9_])[A-Za-z][A-Za-z0-9]*_[a-zA-Z0-9_]+", " ", text)
    row_range = re.compile(r"第\s*(\d+)\s*(?:至|到|[-~—–])\s*(\d+)\s*行")
    for span in row_range.finditer(text):
        for index in span.groups():
            yield index, Decimal(index), "行号", ""
    text = row_range.sub(" ", text)
    for date in DATE.finditer(text):
        yield date[0], date[0], "日期", ""
    text = DATE.sub(" ", text)
    last = 0
    for match in NUMBER.finditer(text):
        raw = match[0]
        prefix = re.split(r"[，,。；;\n]", text[last:match.start()])[-1].strip()
        last = match.end()
        suffix = UNIT.match(text, last)
        unit = "%" if raw.endswith(("%", "％")) else suffix[1] if suffix else ""
        unit = {"％": "%", "百分点": "个百分点", "个分组": "组", "个组": "组", "分组": "组",
                "笔订单": "单", "个订单": "单", "笔": "单"}.get(unit, unit)
        if not unit and re.search(r"缺行(?:数|共|为|约|有|达|[:：\s])*$", prefix):
            unit = "行"
        if prefix.endswith("第") and unit == "行":
            unit = "行号"
        yield raw, Decimal(raw.translate(NORMALIZE)), unit, prefix


def rounded(value):
    if isinstance(value, Decimal):
        return {value, value.to_integral_value(rounding=ROUND_HALF_UP)}
    return {value}


# Numeric agreement alone cannot establish causation. A workbook has no confirmed causes.
ASSERTION = re.compile(r"已确认|确定|已核实|已证实|已经确认|已经核实|可以确认|明确由|必然|肯定是|根因是|毫无疑问")
CAUSE = re.compile(
    r"(?:根因|原因|成因)(?:就?是|为|在于|[:：])|归因于|源于|缘于|因为|由于|导致|造成|所致|引起|引发|"
    r"(?:偏差|差额|异常|差异)(?:来自|由|系|是(?![+\-−－\d.]))|(?:已|可以)判定|证实了|"
    r"\b(?:caused by|due to|because|root cause|resulted in|caused|confirmed)\b", re.I
)


def check_claims(texts, refs=()):
    confirmed = refs and all(ref["state"] == "已确认" for ref in refs)
    for text in texts:
        compact = re.sub(r"\s+", "", text)
        # Keep the original strict review gate. Workbook observations may explicitly abstain.
        if not refs:
            compact = re.sub(r"(?:无法|不能|尚未|不)确定", "", compact)
        if not confirmed and ASSERTION.search(compact):
            raise ValueError("未核实：引用的证据未全部达到「已确认」，请去除断言措辞后重试。")
        for clause in re.split(r"[。！？；;\n]", text):
            claim = re.sub(r"\s+", "", clause)
            causal = CAUSE.search(claim) or CAUSE.search(clause)
            if not causal and not (confirmed and ASSERTION.search(claim)):
                continue
            if confirmed:
                sources = {re.sub(r"\s+", "", s) for ref in refs for field in ("title", "note")
                           for s in re.split(r"[。！？；;\n]", ref.get(field, "")) if s.strip()}
                if claim in sources:
                    continue
                # A confirmed rule difference may be restated without asserting causation.
                if not causal:
                    subject = ASSERTION.sub("", claim, count=1)
                    if re.sub(r"处理不同$", "差异", subject) in sources:
                        continue
            raise ValueError("未核实：原因断言缺少对应的已确认依据，请改为描述观察结果和待核对项。")


def reject(raw):
    raise ValueError(f"未核实：引用了输入中不存在的数值：{raw}")


def grouped_clauses(text, examples, buckets):
    # A sentence can mention several months. Bind each following figure to its own group.
    groups = {str(row["bucket"]) for row in examples if row.get("bucket") and
              not NUMBER.fullmatch(str(row["bucket"]))}
    pattern = "|".join(map(re.escape, sorted(groups, key=len, reverse=True)))
    for sentence in re.split(r"[。；;\n]", text):
        start = 0
        current = None
        if pattern:
            for match in re.finditer(pattern, sentence):
                if match[0] not in buckets:
                    raise ValueError("未核实：引用了当前证据未覆盖的分组。")
                yield current, sentence[start:match.start()]
                current = match[0]
                start = match.end()
        yield current, sentence[start:]


def validate_review(metric, info, refs, texts, identifiers):
    """Bind values to the cited buckets. Never pool measures with counts or other metrics."""
    buckets = {b for ref in refs for b in ref.get("buckets", [])}
    examples = info.get("example_deltas", [])
    rows = [row for row in examples if row["bucket"] in buckets]
    names = [*identifiers, *info, info.get("label")]
    missing = sum(row.get("status") == "重算缺行" for row in rows)
    # A truncated sample cannot establish the total number of missing groups.
    complete = len(buckets) == sum(ref.get("bucket_count", 0) for ref in refs)
    unit = metric_unit(metric, info)
    facts = []
    for row in rows:
        for field in ("expected", "reported", "difference"):
            raw = row.get(field)
            if raw is None or not NUMBER.fullmatch(str(raw)):
                continue
            value = Decimal(str(raw).translate(NORMALIZE))
            facts.append((row["bucket"], field, value, "" if metric == "conversion" else unit))
            if metric == "conversion":
                facts.append((row["bucket"], field, value * 100, "个百分点" if field == "difference" else "%"))
    if missing and complete:
        facts.append((None, "missing", Decimal(missing), "行"))
        facts.append((None, "missing", Decimal(missing), "组"))
    for ref in refs:
        if "bucket_count" in ref:
            facts.append((None, "count", Decimal(ref["bucket_count"]), "组"))
        for _, value, kind, _ in citations(ref.get("note", ""), names):
            if kind != "日期":
                facts.append((None, "count", value, kind or "组"))
    # Flat numerical fields are supported for tasks produced before grouped examples.
    if "example_deltas" not in info:
        for key, raw in info.items():
            if key not in {"label", "eligible_count", "anomalies", "hint_count"} and NUMBER.fullmatch(str(raw)):
                _, value, kind, _ = next(citations(str(raw)))
                facts.append((None, "", value, kind or unit))

    for text in texts:
        for group, clause in grouped_clauses(text, examples, buckets):
            for raw, value, kind, prefix in citations(clause, names):
                if kind == "日期":
                    if raw not in buckets:
                        reject(raw)
                    continue
                fields = re.findall("|".join(FIELDS), prefix)
                hint = fields[-1] if fields else ""
                field = FIELDS.get(hint)
                if "重算缺行" in prefix:
                    field = "missing"
                elif kind in ("行", "组", "条") or "缺行" in prefix:
                    field = "count"
                for bucket, source, number, source_unit in facts:
                    if bucket and group and bucket != group:
                        continue
                    if source and field and source != field:
                        continue
                    if kind and kind != source_unit:
                        continue
                    if not kind and source_unit in ("%", "个百分点"):
                        continue
                    if source == "difference" and hint in ("偏低", "偏高"):
                        if (hint == "偏低" and number >= 0) or (hint == "偏高" and number <= 0):
                            continue
                        number = abs(number)
                    if value in rounded(number):
                        break
                else:
                    reject(raw)


class WorkbookNumbers:
    """Only checked citations from a batch can become sources for the final merge."""

    def __init__(self):
        self.values = {}
        self.names = set()

    def add(self, value, unit):
        for number in rounded(value):
            self.values.setdefault(number, set()).add(unit)

    def read_sheet(self, sheet):
        self.names.add(sheet.get("sheet"))
        header_id, headers = sheet.get("first_row", (None, []))
        self.names.update(h for h in headers if isinstance(h, str))
        totals = {}
        count = 0
        for index, cells in sheet.get("rows", []):
            self.add(Decimal(index), "行号")
            if index == header_id:
                continue
            count += 1
            for col, cell in enumerate(cells):
                name = str(headers[col]) if col < len(headers) else ""
                if re.search(r"(?:id$|序号|编号|订单号|手机号|编码|年份|日期)", name, re.I):
                    continue
                if isinstance(cell, dict):
                    cell = cell.get("cached")  # formula constants are not observed amounts
                if cell is None:
                    continue
                unit = ""
                if re.search(r"金额|元|单价|收入|运费|GMV|price|amount", name, re.I):
                    unit = "元"
                elif re.search(r"件数|销量|数量", name):
                    unit = "件"
                elif "订单数" in name:
                    unit = "单"
                elif re.search(r"转化率|占比|百分比", name):
                    unit = "%"
                text = str(cell).strip()
                if DATE.fullmatch(text):
                    self.add(text, "日期")
                elif NUMBER.fullmatch(text):
                    value = Decimal(text.translate(NORMALIZE))
                    if text.endswith(("%", "％")):
                        unit = "%"
                    elif unit == "%" and abs(value) <= 1:
                        value *= 100
                    self.add(value, unit)
                    if unit in ("元", "件", "单") and "单价" not in name:
                        totals[col, unit] = totals.get((col, unit), Decimal(0)) + value
                elif re.fullmatch(r"[+−－\d.,\s-]+(?:元|单|件)", text):
                    for _, value, kind, _ in citations(text):
                        self.add(value, kind)
        self.add(Decimal(count), "行")
        for (_, unit), total in totals.items():
            # Totals must be described explicitly, never as a single cell.
            self.add(total, "合计" + unit)

    def check(self, texts, merge=None):
        check_claims(texts)
        checked = []
        for text in texts:
            for raw, value, unit, prefix in citations(text, self.names):
                kinds = self.values.get(value, set())
                totals = {k for k in kinds if k.startswith("合计") and (not unit or k == "合计" + unit)}
                if re.search(r"合计|总计|总额|总和|总金额", prefix) and unit not in ("行", "行号"):
                    if not totals:
                        reject(raw)
                    matched = sorted(totals)[0]
                elif unit in kinds:
                    matched = unit
                elif not unit and (bare := kinds & {"元", "单", "件", "行"}):
                    matched = sorted(bare)[0]
                elif "" in kinds and unit in ("元", "件", "单"):
                    matched = unit
                else:
                    reject(raw)
                checked.append((value, matched))
        if merge is not None:
            merge.names.update(self.names)
            for value, kind in checked:
                merge.add(value, kind)
