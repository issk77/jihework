"""Build an Excel handoff from the exact rows selected in the dashboard."""

from contextlib import closing
from io import BytesIO
from math import ceil
from unicodedata import east_asian_width

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from audit import run_definitions
from evidence import collect
import agent_review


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
        context = f"运行 #{run['id']}    筛查 {len(rows)} 组    {run['name']}"
        setup_sheet(sheet, "指标对账筛查结果", context, HEADERS, widths)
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
        sheet.auto_filter.ref = f"B7:N{7 + len(rows)}"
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
