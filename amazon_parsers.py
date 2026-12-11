"""
販促レポートナビ - Amazon Excelパーサー

1号店・2号店の売上管理表、SP広告キャンペーン別（貼付シート）、商品別売上ブックを
ファイル名末尾の「(8)」「(9)」などに依存せず、シート名・見出し・内部メタ情報から判定して読み込みます。
"""

from __future__ import annotations

import datetime as dt
import io
import re
from typing import Any, Dict, List, Optional, Tuple

import openpyxl

from ys_parsers import extract_base_product_code, _to_code_str, _to_date, _to_number


AMAZON_STORES = ["Amazon1", "Amazon2"]

AMAZON_FILE_LABELS = {
    "sales_mgmt": "売上管理表",
    "ad_campaign": "SP広告キャンペーン別",
    "product_sales": "商品別売上ブック",
    "unknown": "未対応ファイル",
}


def _parse_week_range_str(val: Any) -> Optional[Tuple[dt.date, dt.date]]:
    """'2026/11/30～2026/12/06' などの週対象期間文字列を (start_date, end_date) にパース。"""
    if val is None:
        return None
    s = str(val).strip()
    m = re.search(
        r"(\d{4})[/-](\d{1,2})[/-](\d{1,2})\s*(?:～|~|-|から)\s*(\d{4})[/-](\d{1,2})[/-](\d{1,2})",
        s,
    )
    if not m:
        return None
    return (
        dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3))),
        dt.date(int(m.group(4)), int(m.group(5)), int(m.group(6))),
    )


def _infer_amazon_store(wb: openpyxl.Workbook, ftype: str, filename: str) -> Optional[str]:
    if ftype == "sales_mgmt" and "予算" in wb.sheetnames:
        ws = wb["予算"]
        d1 = str(ws["D1"].value or "").strip()
        if "アマ1" in d1:
            return "Amazon1"
        if "月合計" in d1:
            return "Amazon2"
    elif ftype == "ad_campaign" and "月次・年間集計" in wb.sheetnames:
        ws = wb["月次・年間集計"]
        a2 = str(ws["A2"].value or "")
        if "Amazon1" in a2:
            return "Amazon1"
        if "Amazon2" in a2:
            return "Amazon2"

    # 内部メタで特定できない場合のみファイル名から補助推定
    fn = filename.upper()
    if "AMAZON1" in fn:
        return "Amazon1"
    if "AMAZON2" in fn:
        return "Amazon2"
    return None


def detect_amazon_file_type(wb: openpyxl.Workbook, filename: str = "") -> Tuple[str, Optional[str]]:
    sheets = wb.sheetnames

    # 1. 商品別売上ブック: 当月週次_1号店 / 当月月次_1号店 等を含む
    if any(s.startswith("当月週次_") or s.startswith("当月月次_") for s in sheets):
        return ("product_sales", None)  # 1ファイル内に1号店・2号店両方を含む

    # 2. SP広告キャンペーン別: 「貼付」で終わるシートがあり、1行目に「キャンペーン」「広告費」「広告経由売上」
    paste_sheets = [s for s in sheets if s.endswith("貼付")]
    if paste_sheets:
        ws = wb[paste_sheets[0]]
        row1 = [str(v).strip() if v is not None else "" for v in next(ws.iter_rows(min_row=1, max_row=1, values_only=True), [])]
        if "キャンペーン" in row1 and "広告費" in row1 and "広告経由売上" in row1:
            return ("ad_campaign", _infer_amazon_store(wb, "ad_campaign", filename))

    # 3. 売上管理表: 「予算」シートがあり、月シートに「商品売上」「発送済み商品数」「広告費」「広告経由売上」
    if "予算" in sheets:
        for s in sheets:
            if s == "予算":
                continue
            ws = wb[s]
            row1 = [str(v).strip() if v is not None else "" for v in next(ws.iter_rows(min_row=1, max_row=1, values_only=True), [])]
            if "商品売上" in row1 and "発送済み商品数" in row1 and "広告費" in row1:
                return ("sales_mgmt", _infer_amazon_store(wb, "sales_mgmt", filename))

    return ("unknown", None)


def parse_amazon_sales_mgmt(wb: openpyxl.Workbook) -> Dict[str, Any]:
    """
    Amazon売上管理表を読み込む。
    - 日別の 商品売上、発送済み商品数、広告費、広告経由売上
    - 予算シートの2店舗合算「月予算」（10月=2026-10 .. 9月=2027-09）
    - 日付があっても実績欄が未入力の行は取得済み0円として扱わない
    """
    daily: Dict[dt.date, Dict[str, Any]] = {}
    budgets: Dict[Tuple[int, int], float] = {}

    if "予算" in wb.sheetnames:
        ws_b = wb["予算"]
        for row in ws_b.iter_rows(min_row=2, max_row=13, max_col=2, values_only=True):
            m_str = str(row[0] or "").strip()
            m_match = re.match(r"^(\d{1,2})月$", m_str)
            b_val = _to_number(row[1])
            if m_match and b_val is not None:
                mo = int(m_match.group(1))
                yr = 2026 if mo >= 10 else 2027
                budgets[(yr, mo)] = b_val

    for sname in wb.sheetnames:
        if sname == "予算":
            continue
        ws = wb[sname]
        rows = list(ws.iter_rows(min_row=1, max_col=18, values_only=True))
        if not rows:
            continue
        headers = [str(v).strip() if v is not None else "" for v in rows[0]]
        if "商品売上" not in headers or "発送済み商品数" not in headers:
            continue

        idx_date = headers.index("日") if "日" in headers else 0
        idx_sales = headers.index("商品売上")
        idx_shipped = headers.index("発送済み商品数")
        idx_ad_spend = headers.index("広告費")
        idx_ad_sales = headers.index("広告経由売上")

        for row in rows[1:]:
            d = _to_date(row[idx_date] if len(row) > idx_date else None)
            if d is None:
                continue
            sales = _to_number(row[idx_sales] if len(row) > idx_sales else None)
            shipped = _to_number(row[idx_shipped] if len(row) > idx_shipped else None)
            ad_spend = _to_number(row[idx_ad_spend] if len(row) > idx_ad_spend else None)
            ad_sales = _to_number(row[idx_ad_sales] if len(row) > idx_ad_sales else None)

            # 実績欄がすべて未入力(None)の行は未取得として登録しない（数値0の入力行とは区別）
            if sales is None and shipped is None and ad_spend is None and ad_sales is None:
                continue

            daily[d] = {
                "date": d,
                "sales": sales,
                "shipped": shipped,
                "ad_spend": ad_spend,
                "ad_sales": ad_sales,
            }

    return {"daily": daily, "budgets": budgets}


def parse_amazon_ad_campaign(wb: openpyxl.Workbook) -> Dict[str, Any]:
    """
    SP広告キャンペーン別ファイルの「貼付」シートから日別・キャンペーン別明細を読み込む。
    月次・週次・日別などの集計シートと貼付明細を重ねて足さない。
    SD広告などSPで始まらないキャンペーンもすべて対象に含める。
    """
    records: List[Dict[str, Any]] = []
    dates_present: set = set()

    for sname in wb.sheetnames:
        if not sname.endswith("貼付"):
            continue
        ws = wb[sname]
        rows = list(ws.iter_rows(min_row=1, max_col=14, values_only=True))
        if not rows:
            continue
        headers = [str(v).strip() if v is not None else "" for v in rows[0]]
        if "キャンペーン" not in headers or "広告費" not in headers or "広告経由売上" not in headers:
            continue

        idx_date = headers.index("日") if "日" in headers else 0
        idx_camp = headers.index("キャンペーン")
        idx_sales = headers.index("広告経由売上")
        idx_spend = headers.index("広告費")
        idx_imp = headers.index("インプレッション数") if "インプレッション数" in headers else 10
        idx_clk = headers.index("クリック数") if "クリック数" in headers else 11
        idx_cv = headers.index("コンバージョン数") if "コンバージョン数" in headers else 12

        for row in rows[1:]:
            d = _to_date(row[idx_date] if len(row) > idx_date else None)
            camp = str(row[idx_camp] if len(row) > idx_camp and row[idx_camp] is not None else "").strip()
            if d is None or not camp:
                continue
            dates_present.add(d)
            records.append(
                {
                    "date": d,
                    "campaign": camp,
                    "ad_sales": _to_number(row[idx_sales] if len(row) > idx_sales else None) or 0.0,
                    "ad_spend": _to_number(row[idx_spend] if len(row) > idx_spend else None) or 0.0,
                    "impressions": _to_number(row[idx_imp] if len(row) > idx_imp else None) or 0.0,
                    "clicks": _to_number(row[idx_clk] if len(row) > idx_clk else None) or 0.0,
                    "conversions": _to_number(row[idx_cv] if len(row) > idx_cv else None) or 0.0,
                }
            )

    return {"records": records, "dates_present": dates_present}


def _parse_product_sheet_rows(ws, is_weekly: bool) -> Tuple[Optional[Tuple[dt.date, dt.date]], List[Dict[str, Any]]]:
    """
    商品別ブックの1シートから、説明・取込管理欄とSKU明細表を区別して読み込む。
    - 注文された商品点数、注文商品の売上額 を使用（B2B列は加算しない）
    """
    rows = list(ws.iter_rows(min_row=1, max_col=25, values_only=True))
    if not rows:
        return (None, [])

    # R3 から月開始日・月終了日を取得（月次・前年同月用）
    sheet_period: Optional[Tuple[dt.date, dt.date]] = None
    if len(rows) >= 3:
        r3 = rows[2]
        s_dt = _to_date(r3[10] if len(r3) > 10 else None)
        e_dt = _to_date(r3[13] if len(r3) > 13 else None)
        if s_dt and e_dt:
            sheet_period = (s_dt, e_dt)

    # 明細ヘッダー行（「（親）ASIN」と「SKU」を含む行）を特定
    hdr_idx = -1
    for i, r in enumerate(rows[:35]):
        cols = [str(c).strip() if c is not None else "" for c in r]
        if "（親）ASIN" in cols and "SKU" in cols:
            hdr_idx = i
            break
    if hdr_idx < 0:
        return (sheet_period, [])

    headers = [str(c).strip() if c is not None else "" for c in rows[hdr_idx]]
    idx_week = headers.index("週対象期間") if "週対象期間" in headers else -1
    idx_child_asin = headers.index("（子）ASIN")
    idx_title = headers.index("タイトル")
    idx_sku = headers.index("SKU")
    idx_units = headers.index("注文された商品点数")
    idx_sales = headers.index("注文商品の売上額")

    records: List[Dict[str, Any]] = []
    for row in rows[hdr_idx + 1 :]:
        if len(row) <= max(idx_sku, idx_sales, idx_units):
            continue
        raw_sku = _to_code_str(row[idx_sku])
        if not raw_sku:
            continue

        week_range = _parse_week_range_str(row[idx_week]) if (is_weekly and idx_week >= 0) else None
        if is_weekly and week_range is None:
            continue

        base_code = extract_base_product_code(raw_sku)
        child_asin = str(row[idx_child_asin] or "").strip()
        title = str(row[idx_title] or "").strip()
        units = _to_number(row[idx_units]) or 0.0
        sales = _to_number(row[idx_sales]) or 0.0

        records.append(
            {
                "week_range": week_range,
                "base_code": base_code,
                "raw_sku": raw_sku,
                "child_asin": child_asin,
                "title": title,
                "units": units,
                "sales": sales,
            }
        )

    return (sheet_period, records)


def parse_amazon_product_sales(wb: openpyxl.Workbook) -> Dict[str, Any]:
    """
    22期_Amazon商品別売上_YYYY-MM.xlsx（6シート構成）を読み込む。
    """
    weekly_by_store_period: Dict[Tuple[str, dt.date, dt.date], List[Dict[str, Any]]] = {}
    monthly_by_store_ym: Dict[Tuple[str, int, int], List[Dict[str, Any]]] = {}
    yoy_by_store_ym: Dict[Tuple[str, int, int], List[Dict[str, Any]]] = {}

    sheet_store_map = {
        "当月週次_1号店": ("weekly", "Amazon1"),
        "当月週次_2号店": ("weekly", "Amazon2"),
        "当月月次_1号店": ("monthly", "Amazon1"),
        "当月月次_2号店": ("monthly", "Amazon2"),
        "前年同月_1号店": ("yoy", "Amazon1"),
        "前年同月_2号店": ("yoy", "Amazon2"),
    }

    for sname in wb.sheetnames:
        if sname not in sheet_store_map:
            continue
        kind, store_id = sheet_store_map[sname]
        ws = wb[sname]
        sheet_period, recs = _parse_product_sheet_rows(ws, is_weekly=(kind == "weekly"))

        if kind == "weekly":
            for r in recs:
                wr = r["week_range"]
                if wr:
                    weekly_by_store_period.setdefault((store_id, wr[0], wr[1]), []).append(r)
        elif kind == "monthly" and sheet_period:
            s_dt, _ = sheet_period
            monthly_by_store_ym[(store_id, s_dt.year, s_dt.month)] = recs
        elif kind == "yoy" and sheet_period:
            s_dt, _ = sheet_period
            # 前年同月シートの基準月は前年（例: 2025-11）なので、そのまま (year, month) で格納
            yoy_by_store_ym[(store_id, s_dt.year, s_dt.month)] = recs

    return {
        "weekly_by_store_period": weekly_by_store_period,
        "monthly_by_store_ym": monthly_by_store_ym,
        "yoy_by_store_ym": yoy_by_store_ym,
    }


def parse_amazon_file(raw_bytes: bytes, filename: str, override_store: Optional[str] = None) -> Dict[str, Any]:
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
    try:
        ftype, detected_store = detect_amazon_file_type(wb, filename)
        store = override_store or detected_store

        if ftype == "sales_mgmt":
            return {"file_type": ftype, "store": store, "filename": filename, "data": parse_amazon_sales_mgmt(wb)}
        if ftype == "ad_campaign":
            return {"file_type": ftype, "store": store, "filename": filename, "data": parse_amazon_ad_campaign(wb)}
        if ftype == "product_sales":
            return {"file_type": ftype, "store": "Amazon1・2", "filename": filename, "data": parse_amazon_product_sales(wb)}
        return {"file_type": "unknown", "store": store, "filename": filename, "data": None}
    finally:
        wb.close()
