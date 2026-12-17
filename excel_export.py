"""Build an Excel handoff from the exact rows selected in the dashboard."""

from contextlib import closing
from decimal import Decimal, ROUND_HALF_UP
from io import BytesIO
from math import ceil
from unicodedata import east_asian_width

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from audit import isolation_notice, run_definitions, period_text
from workbook_layout import split_unit
from evidence import collect
import agent_review
import audit
import report_md


HEADERS = ("指标", "分组", "状态", "报表值", "重算值", "差额（报表减重算）", "原报表单元格", "证据状态", "可能原因与核对项",
           "本次人工判定", "判定备注", "上次判定（仅供参考）", "指标结论（人工复核后）")
FONT = "Helvetica Neue"
INK = "233B50"
RULE = Side(style="thin", color="C6D9E4")


def set_cell(cell, value):
    if isinstance(value, str):
        cell.value = ILLEGAL_CHARACTERS_RE.sub("", value)
        cell.data_type = "s"
    else:
        cell.value = value


def setup_sheet(sheet, title, context, headers, widths):
    sheet.sheet_view.showGridLines = False
    sheet.column_dimensions["A"].width = 2.83
    end = get_column_letter(len(headers) + 1)
    for ref, value, size in (("B2", title, 14), ("B3", sheet.title, 10), ("B5", context, 10)):
        cell = sheet[ref]
        set_cell(cell, value)
        cell.font = Font(name=FONT, size=size, bold=size == 14, color=INK)
        cell.alignment = Alignment(vertical="center")
    sheet.row_dimensions[2].height = 24
    for cell in sheet[f"B2:{end}2"][0]:
        cell.border = Border(bottom=RULE)
    sheet.merge_cells(f"B5:{end}5")
    sheet.row_dimensions[5].height = 18
    for index, (header, width) in enumerate(zip(headers, widths), 2):
        sheet.column_dimensions[get_column_letter(index)].width = width
        cell = sheet.cell(7, index, header)
        cell.font = Font(name=FONT, size=10, color=INK, bold=True)
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        cell.fill = PatternFill("solid", fgColor="E9F2F6")
    sheet.row_dimensions[7].height = 26
    sheet.freeze_panes = "D8"
    sheet.print_title_rows = "1:7"
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr.fitToPage = True


def add_row(sheet, index, values, widths, number_format=None):
    lines = 1
    for col, (value, width) in enumerate(zip(values, widths), 2):
        cell = sheet.cell(index, col)
        set_cell(cell, value)
        cell.font = Font(name=FONT, size=10, color=INK)
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        if number_format and col in (5, 6, 7) and isinstance(value, (int, float)):
            cell.number_format = number_format
        if index % 2 == 0:
            cell.fill = PatternFill("solid", fgColor="F5F8FA")
        if isinstance(value, str):
            lines = max(lines, sum(max(1, ceil(sum(2 if east_asian_width(c) in "WF" else 1 for c in part)
                                               / max(width - 3, 1))) for part in value.splitlines()))
    sheet.row_dimensions[index].height = min(300, 14 * lines + 3)


def selected_rows(run, selection):
    available = {(metric, row["bucket"]): row for metric, result in run["metrics"].items()
                 for row in result.get("rows", [])}
    if not isinstance(selection, list) or not 0 < len(selection) <= 10_000:
        raise ValueError("至少选择一行筛查结果，最多导出 10,000 行。")
    rows = []
    seen = set()
    for pair in selection:
        if not isinstance(pair, list) or len(pair) != 2 or not all(isinstance(value, str) for value in pair):
            raise ValueError("导出的指标和分组格式有误。")
        key = tuple(pair)
        if key not in available or key in seen:
            raise ValueError("导出的行不存在或重复。请刷新报告后重试。")
        seen.add(key)
        rows.append((pair[0], available[key]))
    return rows


def build_export(run, selection, review=None):
    definitions = run_definitions(run)
    rows = selected_rows(run, selection)
    evidence = collect(run)
    evidence_ids = set()
    widths = (16, 16, 17, 16, 16, 22, 39, 19, 52, 18, 36, 40, 48)
    accepted = agent_review.approved(review)
    with BytesIO() as output, closing(Workbook()) as book:
        sheet = book.active
        sheet.title = "筛查结果"
        context = f"运行 #{run['id']}    筛查 {len(rows)} 组    {run['name']}    {period_text(run)}"
        if run.get("gaps"):
            context += f"    有 {len(run['gaps'])} 项口径无文档依据"
        info = book.create_sheet("运行说明")
        info.column_dimensions["A"].width = 36
        info.column_dimensions["B"].width = 100
        add_context(info, run)
        setup_sheet(sheet, "指标对账筛查结果", context, HEADERS, widths)
        if notice := isolation_notice(run):
            sheet.merge_cells("B4:N4")
            set_cell(sheet["B4"], notice)
            sheet["B4"].font = Font(bold=True, color="9B3500")
            sheet["B4"].alignment = Alignment(wrap_text=True)
            sheet.row_dimensions[4].height = 45
        if issues := run.get("issues"):
            problems = book.create_sheet("行级问题")
            sizes = (12, 25, 12, 18, 30, 24, 32, 12)
            setup_sheet(problems, "本次运行的行级问题", notice or "未隔离任何行。", (
                "级别", "工作表", "单元格", "字段", "原值", "问题", "建议动作", "已隔离"), sizes)
            for index, issue in enumerate(issues, 8):
                add_row(problems, index, (issue["severity"], issue["sheet"], issue["cell"], issue["field"],
                                         issue["raw"], issue["problem"], issue["action"],
                                         "是" if issue["isolated"] else "否"), sizes)
        for index, (metric, row) in enumerate(rows, 8):
            candidates = [item for item in evidence if item["metric"] == metric and row["bucket"] in item["buckets"]]
            evidence_ids.update(item["id"] for item in candidates)
            states = "、".join(dict.fromkeys(item["state"] for item in candidates))
            reasons = "\n".join(f"{item['title']}（{item['id']}）" for item in candidates)
            if row["difference"] is not None:
                difference = float(row["difference"]) if definitions[metric]["precision"] else int(row["difference"])
            else:
                difference = None
            current, previous = row.get("judgment", {}), row.get("previous_judgment")
            add_row(sheet, index, (
                definitions[metric]["label"], row["bucket"], row["status"], row["reported"], row["expected"], difference,
                "\n".join(row["cells"]), states, reasons, current.get("verdict"), current.get("note"),
                f"#{previous['run_id']} {previous['verdict']} {previous['note']}" if previous else None,
                accepted.get(metric),
            ), widths, definitions[metric]["excel_format"])
            spec = definitions[metric]
            baseline = run.get("group_baselines", {}).get(metric, {}).get(row["bucket"], {})
            for col, value in enumerate((spec.get("unit"), baseline.get("source"), baseline.get("reason")), 15):
                set_cell(sheet.cell(index, col), value)
        for col, title in enumerate(("单位", "基线来源", "不可比原因"), 15):
            sheet.cell(7, col, title)
            sheet.column_dimensions[get_column_letter(col)].width = 36
        sheet.auto_filter.ref = f"B7:Q{7 + len(rows)}"
        if any(row.get("drilldown") for _, row in rows):
            details = book.create_sheet("偏差下钻")
            detail_widths = (16, 16, 14, 30, 18, 22, 50)
            setup_sheet(details, "偏差下钻", "按组内绝对值降序。试算仅反映候选规则的影响，重算构成不代表差额归因。",
                        ("指标", "分组", "明细类型", "明细 ID", "数值含义", "数值", "说明"), detail_widths)
            index = 8
            for metric, row in rows:
                detail = row.get("drilldown")
                if not detail:
                    continue
                for item in detail["items"] or [{}]:
                    add_row(details, index, (
                        definitions[metric]["label"], row["bucket"], "会话" if metric == "conversion" else "订单",
                        item.get("id"), detail["measure"], item.get("value"), detail["note"],
                    ), detail_widths)
                    index += 1
            details.auto_filter.ref = f"B7:H{index - 1}"
        if evidence_ids:
            refs = book.create_sheet("原因与证据")
            ref_widths = (22, 17, 16, 32, 49, 63)
            setup_sheet(refs, "可能原因与证据", "证据编号与「筛查结果」中的编号对应。", (
                "证据编号", "指标", "证据状态", "可能原因", "证据与核对建议", "复算 SQL"
            ), ref_widths)
            chosen = [item for item in evidence if item["id"] in evidence_ids]
            for index, item in enumerate(chosen, 8):
                add_row(refs, index, (item["id"], definitions[item["metric"]]["label"], item["state"], item["title"],
                                     item["note"], item["sql"]), ref_widths)
            refs.auto_filter.ref = f"B7:G{7 + len(chosen)}"
        items = [item for item in (review or {}).get("items", [])
                 if item.get("review", {}).get("decision") != "驳回" and set(item["evidence_ids"]) & evidence_ids]
        if items:
            summary = book.create_sheet("Agent复核")
            widths = (18, 36, 48, 44)
            setup_sheet(summary, "Agent 复核建议", "与本次筛查证据相关的复核建议，关联编号见「原因与证据」。",
                        ("指标", "归纳", "优先核对", "证据编号"), widths)
            for index, item in enumerate(items, 8):
                add_row(summary, index, (definitions[item["metric"]]["label"], item["assessment"], item["next_check"],
                                        "、".join(ref for ref in item["evidence_ids"] if ref in evidence_ids)), widths)
        book.save(output)
        return output.getvalue()


def baseline_bytes(run):
    """Write the approved recomputation, never the business report values."""
    groups = {}
    for key, spec in run_definitions(run).items():
        result = run["metrics"][key]
        if result.get("blocked"):
            if run.get("strict_evidence") and any(g["metric"] == key for g in run["gaps"]):
                continue
            raise ValueError(f"{spec['label']} 未完成，无法导出基线。{result['blocked']}")
        values = {r["bucket"]: r["expected"] for r in result.get("rows", [])}
        if not values or any(v is None for v in values.values()):
            raise ValueError(f"{spec['label']} 缺少重算值，无法生成完整基线。")
        groups.setdefault(spec["report"], []).append((spec, values))
    if not groups:
        raise ValueError("没有可导出的重算指标，请核对口径。")
    with closing(Workbook()) as book, BytesIO() as stream:
        book.remove(book.active)
        for role, entries in sorted(groups.items()):
            sheet = book.create_sheet("07_月度基线" if role == "07" else "08_品类基线")
            sheet.freeze_panes = "B2"
            sheet.column_dimensions["A"].width = 24
            set_cell(sheet["A1"], entries[0][0]["grain"])
            buckets = sorted({key for _, values in entries for key in values})
            for row, bucket in enumerate(buckets, 2):
                set_cell(sheet.cell(row, 1), bucket)
            for col, (spec, values) in enumerate(entries, 2):
                name, _ = split_unit(spec["column"])
                header = f"{name}({spec['unit']})" if spec["unit"] else name
                set_cell(sheet.cell(1, col), header)
                sheet.column_dimensions[get_column_letter(col)].width = max(22, len(header) * 2)
                for row, bucket in enumerate(buckets, 2):
                    if bucket not in values:
                        continue
                    number = Decimal(str(values[bucket]))
                    rounded = number.quantize(Decimal(1).scaleb(-spec["precision"]), rounding=ROUND_HALF_UP)
                    if not spec["precision"] and rounded != number:
                        raise ValueError(f"{spec['label']} 的重算值不符合整数精度。")
                    cell = sheet.cell(row, col, float(rounded))
                    cell.number_format = spec["excel_format"]
            for cell in sheet[1]:
                cell.font = Font(bold=True, color=INK)
                cell.fill = PatternFill("solid", fgColor="E9F2F6")
        info = book.create_sheet("基线说明")
        info.column_dimensions["A"].width = 32
        info.column_dimensions["B"].width = 100
        info.append(["来源", "本工作台重算，使用本次确认口径，非独立第三方结果。"])
        info.append(["隔离", isolation_notice(run) or "未隔离"])
        add_context(info, run)
        book.save(stream)
        return stream.getvalue()


def add_context(sheet, run):
    def append(label, text):
        row = sheet.max_row + 1
        set_cell(sheet.cell(row, 1), label)
        set_cell(sheet.cell(row, 2), text)

    append("稽核期间", period_text(run))
    for fmt in audit.format_labels(run):
        append("解析格式", fmt)
    for key, scope in run.get("period", {}).get("metrics", {}).items():
        append(key + " · " + scope["field"], "明细月份 " + "、".join(scope["detail"]))
    if state := run.get("state_mapping"):
        append("订单状态映射版本", state["version"])
        for label, key in (("原值 → 规范值", "mapping"), ("映射前行数", "before"), ("映射后行数", "after")):
            for raw, value in state[key].items():
                append(label, f"{raw} → {value}")
    for gap in run.get("unverifiable", []):
        append("无法复验", f"#{gap['original']} · {gap['metric']} · {gap['bucket']} · {gap['reason']}")
    for key, result in run["metrics"].items():
        for row in result.get("rows", []):
            if test := row.get("retest"):
                append(test["status"], f"{key} · {row['bucket']} · 原报告 #{test['original']} · 复跑 {test.get('run_id') or '待运行'}")
    if run.get("baseline_origin"):
        append("基线来源", run["baseline_origin"])
    if info := run.get("baseline_info"):
        append("基线来源", info["source"])
        append("基线期间", "、".join(info.get("months") or []) or "不可验证")
        if info.get("version_note"):
            append("版本说明", info["version_note"])
    if "conversion" in run["rules"]:
        append("转化率", "对账明细保留小数值。")
    for key, label in audit.TIME_LABELS.items():
        append(label, run.get("timing", {}).get(key, "未提供"))
    definitions = run_definitions(run)
    for spec in definitions.values():
        append(spec["label"], f"单位 {spec.get('unit') or '未注明'} · 口径版本 {spec.get('version', '不可验证')}")
    if gaps := run.get("gaps"):
        append("缺少文档依据", f"{len(gaps)} 项 · " + ("已阻断相关指标" if run["strict_evidence"] else "已逐项确认"))
        for gap in gaps:
            append(definitions[gap["metric"]]["label"] + " · " + gap["label"],
                   gap["source"] + " · " + report_md.display(gap["field"], gap["value"]))
