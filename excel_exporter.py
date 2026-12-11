"""
販促レポートナビ - 既存Excelひな形への出力エンジン

元テンプレート（アップロードされたひな形、または templates/ 配下のデフォルトひな形）を
コピーして値を書き込み、既存の数式・結合セル・書式・入力規則（プルダウン）・
入力ガイド/リストシート・印刷設定を保持したまま出力します。
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path
from typing import Any, Dict, Optional
import xml.etree.ElementTree as ET

import openpyxl


BASE_DIR = Path(__file__).resolve().parent
DEFAULT_WEEKLY_TEMPLATE = BASE_DIR / "templates" / "weekly_template.xlsx"
DEFAULT_MONTHLY_TEMPLATE = BASE_DIR / "templates" / "monthly_template.xlsx"


def _write_merged_top_left(ws, cell_ref: str, value: Any) -> None:
    """結合セルであっても必ず左上セルに安全に書き込む。"""
    coord = cell_ref
    for merged_range in ws.merged_cells.ranges:
        if cell_ref in merged_range:
            coord = merged_range.start_cell.coordinate
            break
    ws[coord].value = value


def _preserve_x14_data_validations(src_bytes: bytes, out_bytes: bytes) -> bytes:
    """
    元テンプレートのシートXMLに拡張形式の入力規則（x14:dataValidations）が含まれており、
    openpyxl保存時に欠落した場合は、出力zipの該当シートXMLへ復元する。
    """
    x14_blocks: Dict[str, str] = {}
    with zipfile.ZipFile(io.BytesIO(src_bytes), "r") as zin:
        for name in zin.namelist():
            if name.startswith("xl/worksheets/sheet") and name.endswith(".xml"):
                xml_text = zin.read(name).decode("utf-8", errors="replace")
                m = re.search(
                    r"(<ext\b[^>]*uri=\"\{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF\}\"[^>]*>.*?</ext>)",
                    xml_text,
                    flags=re.DOTALL,
                )
                if m:
                    x14_blocks[name] = m.group(1)

    if not x14_blocks:
        return out_bytes

    out_buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(out_bytes), "r") as zin, zipfile.ZipFile(
        out_buf, "w", zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename in x14_blocks:
                xml_text = data.decode("utf-8", errors="replace")
                block = x14_blocks[item.filename]
                if "CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF" not in xml_text:
                    # 必要な名前空間がなければルートに追加
                    ns_defs = {
                        "xmlns:x14": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
                        "xmlns:xm": "http://schemas.microsoft.com/office/excel/2006/main",
                        "xmlns:xr": "http://schemas.microsoft.com/office/spreadsheetml/2014/revision",
                    }
                    missing_ns = " ".join(
                        f'{k}="{v}"' for k, v in ns_defs.items() if f"{k}=" not in xml_text
                    )
                    if missing_ns:
                        xml_text = xml_text.replace(
                            "<worksheet ",
                            f"<worksheet {missing_ns} ",
                            1,
                        )
                    if "</extLst>" in xml_text:
                        xml_text = xml_text.replace("</extLst>", block + "</extLst>", 1)
                    else:
                        xml_text = xml_text.replace(
                            "</worksheet>", f"<extLst>{block}</extLst></worksheet>", 1
                        )
                    data = xml_text.encode("utf-8")
            zout.writestr(item, data)
    return out_buf.getvalue()


def _compose_summary_with_comment(auto_facts: str, user_comment: str) -> str:
    facts = (auto_facts or "").strip()
    comment = (user_comment or "").strip()
    if facts and comment:
        return f"{facts}\n\n【担当者コメント】\n{comment}"
    return facts or comment


def export_weekly_excel(
    report: Dict[str, Any],
    inputs: Dict[str, Any],
    template_bytes: Optional[bytes] = None,
) -> bytes:
    """週次レポートひな形に集計値と担当者入力を書き込んでバイト列を返す。"""
    src_bytes = template_bytes if template_bytes is not None else DEFAULT_WEEKLY_TEMPLATE.read_bytes()
    wb = openpyxl.load_workbook(io.BytesIO(src_bytes))
    ws = wb["週次レポート"] if "週次レポート" in wb.sheetnames else wb.active

    meta = report["meta"]
    kpi = report["kpi"]

    # メタ情報
    _write_merged_top_left(ws, "A4", meta["store_display"])
    _write_merged_top_left(ws, "C4", meta.get("mall_name", "Yahoo"))
    _write_merged_top_left(ws, "E4", meta["start_date"])
    _write_merged_top_left(ws, "G4", meta["end_date"])
    _write_merged_top_left(ws, "I4", inputs.get("author", ""))
    _write_merged_top_left(ws, "K4", inputs.get("submit_date", ""))

    # 1. KPIサマリー（既存数式のある D8:D12, G8:G10, B11:E12, K8:K12 は上書きしない）
    _write_merged_top_left(ws, "B8", kpi["sales_current"])
    _write_merged_top_left(ws, "C8", kpi["sales_prev"])
    _write_merged_top_left(ws, "E8", kpi["sales_mtd"])
    _write_merged_top_left(ws, "F8", kpi["month_budget"])

    _write_merged_top_left(ws, "B9", kpi["ad_spend_current"])
    _write_merged_top_left(ws, "C9", kpi["ad_spend_prev"])
    _write_merged_top_left(ws, "E9", kpi["ad_spend_mtd"])

    _write_merged_top_left(ws, "B10", kpi["ad_sales_current"])
    _write_merged_top_left(ws, "C10", kpi["ad_sales_prev"])
    _write_merged_top_left(ws, "E10", kpi["ad_sales_mtd"])

    # 2. 売上TOP10（左側 A17:G26、F列は数式なので触らない）
    top10 = report.get("top10_products", [])[:10]
    for i in range(10):
        r = 17 + i
        if i < len(top10):
            item = top10[i]
            ws[f"B{r}"].value = item["base_code"]
            ws[f"C{r}"].value = item["name"]
            ws[f"D{r}"].value = item["current_sales"] if item["current_sales"] is not None else None
            ws[f"E{r}"].value = item["prev_sales"] if item["prev_sales"] is not None else None
            ws[f"G{r}"].value = item["current_units"] if item["current_units"] is not None else None
        else:
            ws[f"B{r}"].value = None
            ws[f"C{r}"].value = None
            ws[f"D{r}"].value = None
            ws[f"E{r}"].value = None
            ws[f"G{r}"].value = None

    # 前週からの大幅変動商品（右側 I17:M26、M列は数式なので触らない）
    # 商品コード独立列がないため、商品名とコードを同じ欄に併記する
    movers = report.get("mover_products", [])[:10]
    for i in range(10):
        r = 17 + i
        if i < len(movers):
            m = movers[i]
            ws[f"I{r}"].value = m["direction"]
            ws[f"J{r}"].value = f"{m['name']}（{m['base_code']}）"
            ws[f"K{r}"].value = m["current_sales"] if m["current_sales"] is not None else None
            ws[f"L{r}"].value = m["prev_sales"] if m["prev_sales"] is not None else None
        else:
            ws[f"I{r}"].value = None
            ws[f"J{r}"].value = None
            ws[f"K{r}"].value = None
            ws[f"L{r}"].value = None

    # 3. 今週の分析（総括 D29: 自動事実＋担当者コメントを段落分け、商品分析 D33: 担当者コメント）
    summary_text = _compose_summary_with_comment(
        report.get("auto_summary_text", ""),
        inputs.get("weekly_summary", ""),
    )
    _write_merged_top_left(ws, "D29", summary_text)
    _write_merged_top_left(ws, "D33", inputs.get("weekly_product_analysis", ""))

    # 4. 先週アクションの振り返り（40〜44行）
    last_actions = inputs.get("weekly_last_actions", [])
    for i in range(5):
        r = 40 + i
        row_data = last_actions[i] if i < len(last_actions) else {}
        _write_merged_top_left(ws, f"B{r}", row_data.get("action", ""))
        _write_merged_top_left(ws, f"E{r}", row_data.get("target", ""))
        ws[f"G{r}"].value = row_data.get("status", "") or None
        _write_merged_top_left(ws, f"H{r}", row_data.get("result", ""))
        _write_merged_top_left(ws, f"K{r}", row_data.get("decision", ""))

    # 5. 来週の改善アクション（48〜52行）
    next_actions = inputs.get("weekly_next_actions", [])
    for i in range(5):
        r = 48 + i
        row_data = next_actions[i] if i < len(next_actions) else {}
        _write_merged_top_left(ws, f"B{r}", row_data.get("issue", ""))
        _write_merged_top_left(ws, f"D{r}", row_data.get("action", ""))
        _write_merged_top_left(ws, f"G{r}", row_data.get("target", ""))
        ws[f"I{r}"].value = row_data.get("deadline", "")
        _write_merged_top_left(ws, f"J{r}", row_data.get("expected", ""))
        ws[f"M{r}"].value = row_data.get("priority", "") or None

    # 6. モールイベント／販促予定（56〜60行）
    events = inputs.get("weekly_events", [])
    for i in range(5):
        r = 56 + i
        row_data = events[i] if i < len(events) else {}
        _write_merged_top_left(ws, f"B{r}", row_data.get("name", ""))
        _write_merged_top_left(ws, f"D{r}", row_data.get("period", ""))
        _write_merged_top_left(ws, f"F{r}", row_data.get("target", ""))
        _write_merged_top_left(ws, f"H{r}", row_data.get("plan", ""))
        _write_merged_top_left(ws, f"K{r}", row_data.get("prep_deadline", ""))
        ws[f"M{r}"].value = row_data.get("status", "") or None

    out = io.BytesIO()
    wb.save(out)
    return _preserve_x14_data_validations(src_bytes, out.getvalue())


def export_monthly_excel(
    report: Dict[str, Any],
    inputs: Dict[str, Any],
    template_bytes: Optional[bytes] = None,
) -> bytes:
    """月次レポートひな形に集計値と担当者入力を書き込んでバイト列を返す。"""
    src_bytes = template_bytes if template_bytes is not None else DEFAULT_MONTHLY_TEMPLATE.read_bytes()
    wb = openpyxl.load_workbook(io.BytesIO(src_bytes))
    ws = wb["店舗月次レポート"] if "店舗月次レポート" in wb.sheetnames else wb.active

    meta = report["meta"]
    kpi = report["kpi"]

    # メタ情報
    _write_merged_top_left(ws, "A4", meta["store_display"])
    _write_merged_top_left(ws, "C4", meta.get("mall_name", "Yahoo"))
    _write_merged_top_left(ws, "E4", meta["period_label"])
    _write_merged_top_left(ws, "G4", inputs.get("author", ""))
    _write_merged_top_left(ws, "I4", inputs.get("submit_date", ""))
    _write_merged_top_left(ws, "K4", inputs.get("monthly_grade", "") or None)

    # 1. 月間KPIサマリー（既存数式のある F8:H14, B12:E13, L8:L11 は触らない）
    _write_merged_top_left(ws, "B8", kpi["sales_current"])
    _write_merged_top_left(ws, "C8", kpi["sales_prev"])
    _write_merged_top_left(ws, "D8", kpi["sales_yoy"])
    _write_merged_top_left(ws, "E8", kpi["month_budget"])

    _write_merged_top_left(ws, "B9", kpi["orders_current"])
    _write_merged_top_left(ws, "C9", kpi["orders_prev"])
    _write_merged_top_left(ws, "D9", kpi.get("orders_yoy"))

    _write_merged_top_left(ws, "B10", kpi["ad_spend_current"])
    _write_merged_top_left(ws, "C10", kpi["ad_spend_prev"])

    _write_merged_top_left(ws, "B11", kpi["ad_sales_current"])
    _write_merged_top_left(ws, "C11", kpi["ad_sales_prev"])

    _write_merged_top_left(ws, "B14", kpi["aov_current"])
    _write_merged_top_left(ws, "C14", kpi["aov_prev"])
    aov_yoy = (
        (kpi["sales_yoy"] / kpi["orders_yoy"])
        if (kpi.get("sales_yoy") is not None and kpi.get("orders_yoy"))
        else None
    )
    _write_merged_top_left(ws, "D14", aov_yoy)

    # 2. 商品分析（月間売上TOP10: 20〜29行）
    top10 = report.get("top10_products", [])[:10]
    for i in range(10):
        r = 20 + i
        if i < len(top10):
            item = top10[i]
            ws[f"B{r}"].value = item["base_code"]
            ws[f"C{r}"].value = item["name"]
            ws[f"D{r}"].value = item["current_sales"] if item["current_sales"] is not None else None
            ws[f"E{r}"].value = item["prev_sales"] if item["prev_sales"] is not None else None
            ws[f"G{r}"].value = item["current_units"] if item["current_units"] is not None else None
        else:
            ws[f"B{r}"].value = None
            ws[f"C{r}"].value = None
            ws[f"D{r}"].value = None
            ws[f"E{r}"].value = None
            ws[f"G{r}"].value = None

    # 重点商品・変動商品（20〜29行 右側）
    movers = report.get("mover_products", [])[:10]
    reasons = inputs.get("monthly_product_reasons", [])
    for i in range(10):
        r = 20 + i
        if i < len(movers):
            m = movers[i]
            ws[f"I{r}"].value = m["direction"]
            ws[f"J{r}"].value = f"{m['name']}（{m['base_code']}）"
            ws[f"K{r}"].value = m["current_sales"] if m["current_sales"] is not None else None
            ws[f"L{r}"].value = m["prev_sales"] if m["prev_sales"] is not None else None
            ws[f"M{r}"].value = reasons[i] if i < len(reasons) else ""
        else:
            ws[f"I{r}"].value = None
            ws[f"J{r}"].value = None
            ws[f"K{r}"].value = None
            ws[f"L{r}"].value = None
            ws[f"M{r}"].value = None

    # 3. 広告総括（33〜38行、D列 ROAS は数式なので触らない）
    ad_rows = report.get("ad_breakdown_rows", [])[:6]
    ad_inputs = inputs.get("monthly_ad_notes", [])
    total_ad_spend = kpi["ad_spend_current"] or 0
    for i in range(6):
        r = 33 + i
        if i < len(ad_rows):
            ad = ad_rows[i]
            ws[f"A{r}"].value = ad["channel"]
            ws[f"B{r}"].value = ad["spend"]
            ws[f"C{r}"].value = ad["ad_sales"]
            ws[f"E{r}"].value = ad.get("prev_roas")
            ws[f"F{r}"].value = (ad["spend"] / total_ad_spend) if total_ad_spend > 0 else None
            note = ad_inputs[i] if i < len(ad_inputs) else {}
            ws[f"G{r}"].value = note.get("grade", "") or None
            _write_merged_top_left(ws, f"H{r}", note.get("good", ""))
            _write_merged_top_left(ws, f"J{r}", note.get("bad", ""))
            _write_merged_top_left(ws, f"L{r}", note.get("next", ""))
        else:
            ws[f"A{r}"].value = None
            ws[f"B{r}"].value = None
            ws[f"C{r}"].value = None
            ws[f"E{r}"].value = None
            ws[f"F{r}"].value = None

    # 4. モールイベント／販促の振り返り（42〜46行）
    events = inputs.get("monthly_events", [])
    for i in range(5):
        r = 42 + i
        row_data = events[i] if i < len(events) else {}
        ws[f"A{r}"].value = row_data.get("name", "")
        ws[f"B{r}"].value = row_data.get("period", "")
        ws[f"C{r}"].value = row_data.get("aim", "")
        ws[f"D{r}"].value = row_data.get("detail", "")
        ws[f"E{r}"].value = row_data.get("target", "")
        ws[f"F{r}"].value = row_data.get("result", "")
        ws[f"G{r}"].value = row_data.get("grade", "")
        _write_merged_top_left(ws, f"H{r}", row_data.get("learning", ""))

    # 6. 月間総括（D57: 今月の結論、D61: 来月へ持ち越す課題）
    conclusion_text = _compose_summary_with_comment(
        report.get("auto_summary_text", ""),
        inputs.get("monthly_conclusion", ""),
    )
    _write_merged_top_left(ws, "D57", conclusion_text)
    _write_merged_top_left(ws, "D61", inputs.get("monthly_carryover", ""))

    # 7. 来月方針・重点アクション（68行目、72〜76行目）
    _write_merged_top_left(ws, "A68", inputs.get("monthly_next_target", ""))
    _write_merged_top_left(ws, "C68", inputs.get("monthly_next_focus_items", ""))
    _write_merged_top_left(ws, "E68", inputs.get("monthly_next_ad_policy", ""))
    _write_merged_top_left(ws, "G68", inputs.get("monthly_next_theme", ""))

    next_actions = inputs.get("monthly_next_actions", [])
    for i in range(5):
        r = 72 + i
        row_data = next_actions[i] if i < len(next_actions) else {}
        _write_merged_top_left(ws, f"B{r}", row_data.get("issue", ""))
        _write_merged_top_left(ws, f"D{r}", row_data.get("action", ""))
        ws[f"G{r}"].value = row_data.get("deadline", "")
        _write_merged_top_left(ws, f"H{r}", row_data.get("target", ""))
        _write_merged_top_left(ws, f"J{r}", row_data.get("expected", ""))
        ws[f"M{r}"].value = row_data.get("priority", "") or None

    out = io.BytesIO()
    wb.save(out)
    return _preserve_x14_data_validations(src_bytes, out.getvalue())
