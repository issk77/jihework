"""按看板筛选结果构建筛选 Excel 与分组对账 Excel，含纳入/排除行、坐标、贡献和检查结果页。"""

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
from evidence import for_report
import agent_review
import audit
import audit_summary
import diagnostics
import source_manifest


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
        if isinstance(value, str) and not sheet.column_dimensions[get_column_letter(col)].hidden:
            lines = max(lines, sum(max(1, ceil(sum(2 if east_asian_width(c) in "WF" else 1 for c in part)
                                               / max(width - 3, 1))) for part in value.splitlines()))
    sheet.row_dimensions[index].height = min(300, 14 * lines + 3)


def selected_rows(run, selection):
    available = {(metric, row["bucket"]): row for metric, result in run["metrics"].items()
                 for row in result.get("rows", [])}
    if not available and run.get("issues") and selection == []:
        return []  # All metrics blocked. The issue sheet still has exportable rows.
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
    evidence = run["proofs"] if "proofs" in run else for_report(run)
    evidence_ids = set()
    widths = (16, 16, 17, 16, 16, 22, 39, 19, 52, 18, 36, 40, 48)
    accepted = agent_review.approved(review)
    with BytesIO() as output, closing(Workbook()) as book:
        sheet = book.active
        sheet.title = "筛查结果"
        card = run.get("conclusion") or audit_summary.conclusion(run)
        mode = "业务报表" if run["mode"] == "excel" else "非业务报表来源"
        context = f"运行 #{run['id']}    {mode} · 全量{card['status']}    筛查 {len(rows)} / {card['groups']} 组    {run['name']}    {period_text(run)}"
        if run.get("gaps"):
            context += f"    有 {len(run['gaps'])} 项口径无文档依据"
        info = book.create_sheet("运行说明")
        info.column_dimensions["A"].width = 36
        info.column_dimensions["B"].width = 100
        add_context(info, run)
        quality = run.get("quality", {})
        if quality.get("files"):
            sources = book.create_sheet("源文件清单")
            sizes = (36, 14, 70, 28, 36, 22, 14, 48, 45)
            setup_sheet(sources, "源文件清单", "行数含隔离前数据，时间范围按已解析的有效值统计。", source_manifest.HEADERS, sizes)
            for index, record in enumerate(source_manifest.display_rows(quality), 8):
                add_row(sources, index, record, sizes)
            for warning in quality.get("warnings", []):
                info.append(["数据质量警告"])
                set_cell(info.cell(info.max_row, 2), warning)
        for note in [card["snapshot"], card["refund_warning"], *card.get("review_notes", [])]:
            if not note:
                continue
            info.append(["需核对"])
            set_cell(info.cell(info.max_row, 2), note)
        setup_sheet(sheet, "指标对账筛查结果", context, HEADERS, widths)
        if run.get("baseline_info", {}).get("standard"):
            sheet["E7"], sheet["G7"] = "判定边界（原值）", "距最近边界"
            sheet.column_dimensions["E"].width = 28
        # Stable B:Q layout for existing imports. Keep supporting columns accessible.
        for col in "HJLMNPQ":
            sheet.column_dimensions[col].hidden = True
        show_points = any(definitions[key].get("unit") == "%" for key, _ in rows)
        if show_points:
            sheet.column_dimensions["G"].hidden = True
            sheet.column_dimensions["R"].width = 25
            sheet["R7"] = "差额（比率用百分点）"
            sheet["R7"].font = Font(name=FONT, size=10, bold=True, color=INK)
            sheet["R7"].fill = PatternFill("solid", fgColor="E9F2F6")
        sheet["B5"].alignment = Alignment(wrap_text=True, vertical="center")
        sheet.row_dimensions[5].height = 40
        if notice := isolation_notice(run):
            sheet.merge_cells("B4:N4")
            set_cell(sheet["B4"], notice)
            sheet["B4"].font = Font(bold=True, color="9B3500")
            sheet["B4"].alignment = Alignment(wrap_text=True)
            sheet.row_dimensions[4].height = 45
        if issues := run.get("issues"):
            problems = book.create_sheet("行级问题")
            if not rows:
                book.active = problems
            sizes = (12, 25, 12, 18, 30, 24, 32, 12)
            setup_sheet(problems, "全量行级问题（不随分组筛选）", notice or "未隔离任何行。", (
                "级别", "工作表", "单元格", "字段", "原值", "问题", "建议动作", "已隔离"), sizes)
            for index, issue in enumerate(issues, 8):
                add_row(problems, index, (issue["severity"], issue["sheet"], issue["cell"], issue["field"],
                                         issue["raw"], issue["problem"], issue["action"],
                                         "是" if issue["isolated"] else "否"), sizes)
        for section in diagnostics.tables(run, {(k, r["bucket"]) for k, r in rows}):
            tab = book.create_sheet(section["title"])
            sizes = (18, 17, 14, 24, 22, 12, 20, 30, 28, 65) if len(section["headers"]) == 10 else (18, 17, 14, 20, 20, 16, 20, 65)
            setup_sheet(tab, section["title"], section["note"], section["headers"], sizes)
            for index, record in enumerate(section["rows"], 8):
                add_row(tab, index, record, sizes)
        for index, (metric, row) in enumerate(rows, 8):
            candidates = [item for item in evidence if item["metric"] == metric and row["bucket"] in item["buckets"]]
            evidence_ids.update(item["id"] for item in candidates)
            states = "、".join(dict.fromkeys(item["state"] for item in candidates))
            reasons = "\n".join(f"{item['title']}（{item['id']}）" for item in candidates)
            if row["difference"] is not None:
                difference = float(row["difference"]) if definitions[metric]["precision"] else int(Decimal(row["difference"]))
            else:
                difference = None
            current, previous = row.get("judgment", {}), row.get("previous_judgment")
            add_row(sheet, index, (
                definitions[metric]["label"], row["bucket"], row.get("outcome", row["status"]),
                row["bounds"]["label"] if row.get("bounds") else row["reported"], row["expected"], difference,
                "\n".join(row["cells"]), states, reasons, current.get("verdict"), current.get("note"),
                f"#{previous['run_id']} {previous['verdict']} {previous['note']}" if previous else None,
                accepted.get(metric),
            ), widths, definitions[metric]["excel_format"])
            spec = definitions[metric]
            if spec.get("unit") == "%":
                for col in ("E", "F"):
                    sheet[f"{col}{index}"].number_format = "0.0000%"
            if show_points:
                # Preserve the signed raw delta in G and provide a sortable display value.
                points = spec.get("unit") == "%"
                cell = sheet[f"R{index}"]
                cell.value = float(Decimal(row["difference"]) * 100) if points and difference is not None else difference
                cell.number_format = '+0.0000" 个百分点";-0.0000" 个百分点";0.0000" 个百分点"' if points else spec["excel_format"]
            baseline = run.get("group_baselines", {}).get(metric, {}).get(row["bucket"], {})
            for col, value in enumerate((spec.get("unit"), baseline.get("source"), baseline.get("reason")), 15):
                set_cell(sheet.cell(index, col), value)
        for col, title in enumerate(("单位", "基线来源", "不可比原因"), 15):
            sheet.cell(7, col, title)
            sheet.column_dimensions[get_column_letter(col)].width = 36
        sheet.column_dimensions["O"].width = 10
        sheet.auto_filter.ref = f"B7:{'R' if show_points else 'Q'}{7 + len(rows)}"
        if any(row.get("drilldown") for _, row in rows):
            details = book.create_sheet("偏差下钻")
            detail_widths = (16, 16, 14, 30, 18, 22, 50)
            setup_sheet(details, "偏差下钻", "按组内绝对值降序。试算仅反映候选规则的影响，重算构成不代表差额归因。",
                        ("指标", "分组", "明细类型", "明细 ID", "数值含义", "数值", "说明"), detail_widths)
            index = 8
            for metric, row in rows:
                session = definitions[metric].get("calculation", {}).get("source") == "sessions" or metric == "conversion"
                for source in [row, *row.get("alternatives", [])]:
                    detail = source.get("drilldown")
                    if not detail:
                        continue
                    for item in detail["items"] or [{}]:
                        add_row(details, index, (
                            definitions[metric]["label"], row["bucket"], "会话" if session else "订单",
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
        replay = book.create_sheet("可复现 SQL")
        sizes = (20, 28, 38, 105)
        setup_sheet(replay, "可复现 SQL 与清洗脚本", "同一段按行序拼接正文，不另加换行。指纹使用 audit.fingerprint。",
                    ("指标", "内容", "SQL 指纹", "正文"), sizes)
        chosen = {key for key, _ in rows}
        blocks = [(q["label"], q["title"], q["fingerprint"], q["sql"]) for q in card["queries"] if q["key"] in chosen]
        if script := run.get("replay"):
            blocks.append(("本次运行", "清洗与映射脚本", "", script.get("script") or script["reason"]))
        for label, title, digest, text in blocks:
            # Keep every part well below Excel's cell length limit, including surrogate pairs.
            for offset in range(0, max(len(text), 1), 15000):
                add_row(replay, replay.max_row + 1, (label, title, digest, text[offset:offset+15000]), sizes)
        items = [item for item in (review or {}).get("items", [])
                 if item["metric"] in accepted and set(item["evidence_ids"]) & evidence_ids]
        if items:
            summary = book.create_sheet("Agent复核")
            widths = (18, 84, 44)
            setup_sheet(summary, "Agent 复核建议", "与本次筛查证据相关的复核建议，关联编号见「原因与证据」。",
                        ("指标", "人工复核后", "证据编号"), widths)
            for index, item in enumerate(items, 8):
                add_row(summary, index, (definitions[item["metric"]]["label"], accepted[item["metric"]],
                                        "、".join(ref for ref in item["evidence_ids"] if ref in evidence_ids)), widths)
        book.save(output)
        return output.getvalue()


def baseline_bytes(run):
    """Only export results from a verified model query on the original input."""
    if not run.get("cloud_origin"):
        raise ValueError("此报告没有口径可复现性检查结果，请重新导入原文件并执行检查。")
    groups = {}
    for key, spec in run_definitions(run).items():
        result = run["metrics"][key]
        if result.get("blocked") and not result.get("cloud_baseline"):
            if run.get("strict_evidence") and any(g["metric"] == key for g in run["gaps"]):
                continue
            raise ValueError(f"{spec['label']} 未完成，无法导出基线。{result['blocked']}")
        values = result.get("cloud_baseline", {}).get("values")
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
        info.append(["来源", "云端模型基线，经本机只读查询和逐组核验。"])
        for label, value in (("文件", run["name"]), ("文件指纹", run["cloud_origin"]["digest"]),
                             ("模型", run["cloud_origin"]["model"])):
            info.append([label])
            set_cell(info.cell(info.max_row, 2), value)
        if scopes := run["cloud_origin"].get("isolation"):
            for key, summary in scopes.items():
                info.append([run_definitions(run)[key]["label"] + "基线", isolation_notice({"isolation": summary}) or "未隔离"])
        else:
            info.append(["隔离", isolation_notice(run) or "未隔离"])
        add_context(info, run)
        quality = run.get("quality", {})
        if quality.get("files"):
            sources = book.create_sheet("源文件清单")
            sizes = (36, 14, 70, 28, 36, 22, 14, 48, 45)
            setup_sheet(sources, "源文件清单", "行数含隔离前数据，时间范围按已解析的有效值统计。", source_manifest.HEADERS, sizes)
            for index, record in enumerate(source_manifest.display_rows(quality), 8):
                add_row(sources, index, record, sizes)
            for warning in quality.get("warnings", []):
                info.append(["数据质量警告"])
                set_cell(info.cell(info.max_row, 2), warning)
        book.save(stream)
        return stream.getvalue()


def add_context(sheet, run):
    def append(label, text):
        row = sheet.max_row + 1
        set_cell(sheet.cell(row, 1), label)
        set_cell(sheet.cell(row, 2), text)

    append("稽核期间", period_text(run))
    for label, value in audit.provenance_lines(run):
        append(label, value)
    for risk in run.get("risks", []):
        if risk.get("scope"):
            append(risk["title"], risk["scope"])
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
                reason = " · " + test["reason"] if test.get("reason") else ""
                append(test["status"], f"{key} · {row['bucket']} · 原报告 #{test['original']} · 复跑 {test.get('run_id') or '待运行'}{reason}")
    if run.get("baseline_origin"):
        append("基线来源", run["baseline_origin"])
    if info := run.get("baseline_info"):
        append("基线来源", info["source"])
        append("基线期间", "、".join(info.get("months") or []) or "不可验证")
        if info.get("version_note"):
            append("版本说明", info["version_note"])
    if any(spec.get("unit") == "%" for spec in audit.run_definitions(run).values()):
        append("比率", "筛选含比率时，R 列显示差额，比率用百分点。隐藏的 G 列保留原始小数差额。")
    for key, label in audit.TIME_LABELS.items():
        append(label, run.get("timing", {}).get(key, "未提供"))
    definitions = run_definitions(run)
    for spec in definitions.values():
        if limit := spec.get("tolerance"):
            append(spec["label"] + " · 判定", f'绝对容差 {limit["absolute"]} · 相对容差 {limit["relative"]} · 重要性阈值 {spec["materiality"]}')
        if spec.get("revision"):
            append(spec["label"] + " · 定义版本", f"v{spec['revision']}")
        append(spec["label"], f"单位 {spec.get('unit') or '未注明'} · 口径版本 {spec.get('version', '不可验证')}")
    if gaps := run.get("gaps"):
        append("缺少文档依据", f"{len(gaps)} 项 · " + ("已阻断相关指标" if run["strict_evidence"] else "已逐项确认"))
        for gap in gaps:
            append(definitions[gap["metric"]]["label"] + " · " + gap["label"],
                   gap["source"] + " · " + audit_summary.display(gap["field"], gap["value"]))
