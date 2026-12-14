"""
販促レポートナビ - Yahoo!ショッピング各種Excel・CSVパーサー

ファイル名末尾の「(1)」などに依存せず、シート名・列見出しでファイル種別を判定します。
同じファイルを再アップロードしても数値が倍にならないよう、アップロード時点のファイル群から
毎回クリーンにパース・再集計できるデータ構造を返します。
"""

from __future__ import annotations

import datetime as dt
import io
import re
from typing import Any, Dict, List, Optional, Tuple

import openpyxl


YS_STORES = ["YS1", "YS2", "YS3", "YS4", "YS5"]

FILE_TYPE_LABELS = {
    "product_daily": "商品別日次実績",
    "store_sales": "店舗売上管理表",
    "item_match": "アイテムマッチ実績",
    "solution_pkg": "ソリューションパッケージ",
    "pr_option": "PRオプション",
    "line_sales": "LINE売上まとめ",
    "coupon_summary": "クーポンサマリ",
    "anata_data": "あなただけのタイムセール実績",
    "vip_stamp": "VIPスタンプ",
    "unknown": "未対応ファイル",
}


def _to_date(val: Any) -> Optional[dt.date]:
    if val is None:
        return None
    if isinstance(val, dt.datetime):
        return val.date()
    if isinstance(val, dt.date):
        return val
    s = str(val).strip()
    if not s:
        return None
    for fmt in ("%Y/%m/%d", "%Y-%m-%d", "%Y.%m.%d"):
        try:
            return dt.datetime.strptime(s[:10], fmt).date()
        except ValueError:
            pass
    return None


def _to_number(val: Any) -> Optional[float]:
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s or s in ("-", "'-", "―", "None", "#DIV/0!"):
        return None
    s = s.replace(",", "").replace("%", "").replace("'", "")
    try:
        return float(s)
    except ValueError:
        return None


def _to_code_str(val: Any) -> str:
    """商品コードを先頭ゼロを保持した文字列として返す。"""
    if val is None:
        return ""
    if isinstance(val, int):
        return str(val)
    if isinstance(val, float):
        if val.is_integer():
            return str(int(val))
        return str(val)
    s = str(val).strip()
    if s.startswith("'"):
        s = s[1:]
    return s


def extract_base_product_code(raw_code: str) -> str:
    """最初の半角ハイフンより前を返す。ハイフンがない場合は全体を返す。"""
    code = (raw_code or "").strip()
    if "-" in code:
        return code.split("-", 1)[0]
    return code


def infer_store_from_filename(filename: str) -> Optional[str]:
    m = re.search(r"(YS[1-5])", filename.upper())
    return m.group(1) if m else None


def _month_sheet_to_ym(sheet_name: str, default_fy_start_year: int = 2026) -> Optional[Tuple[int, int]]:
    """'10月' -> (2026, 10), '1月' -> (2027, 1), '26年9月' -> (2026, 9)"""
    s = sheet_name.strip()
    m_full = re.match(r"^(\d{2})年(\d{1,2})月$", s)
    if m_full:
        yr = 2000 + int(m_full.group(1))
        mo = int(m_full.group(2))
        return (yr, mo)
    m_mo = re.match(r"^(\d{1,2})月$", s)
    if m_mo:
        mo = int(m_mo.group(1))
        yr = default_fy_start_year if mo >= 10 else default_fy_start_year + 1
        return (yr, mo)
    return None


def detect_excel_type(wb: openpyxl.Workbook, filename: str = "") -> Tuple[str, Optional[str]]:
    """
    シート名・列見出しからExcel種別と（特定できる場合は）店舗IDを判定する。
    ファイル名末尾の「(1)」等には依存しない。
    """
    sheets = wb.sheetnames

    # 1. 商品別日次実績: YS1～YS5シートがあり、見出しに 日付/商品名/商品コード/売上合計値（税込）/注文点数合計
    ys_sheets = [s for s in sheets if s.strip() in YS_STORES]
    if ys_sheets:
        ws = wb[ys_sheets[0]]
        row1 = [str(v).strip() if v is not None else "" for v in next(ws.iter_rows(min_row=1, max_row=1, values_only=True), [])]
        joined = " ".join(row1)
        if "商品コード" in joined and "売上合計値（税込）" in joined and "注文点数合計" in joined:
            return "product_daily", None  # 複数店舗シートを含む
        if "VIPスタンプ" in joined or "VIP会員数" in joined:
            return "vip_stamp", None  # 複数店舗シートを含む

    # 2. 店舗売上管理表: 「全体データ」シート（空白揺れ含む）がある場合
    stripped_map = {s.strip(): s for s in sheets}
    if "全体データ" in stripped_map:
        ws_all = wb[stripped_map["全体データ"]]
        a1 = str(ws_all["A1"].value or "").strip().upper()
        store = a1 if a1 in YS_STORES else infer_store_from_filename(filename)
        return "store_sales", store

    # 各シートの1～3行目見出しを検査
    for sname in sheets:
        ws = wb[sname]
        rows_head = list(ws.iter_rows(min_row=1, max_row=3, values_only=True))
        row1 = [str(v).strip() if v is not None else "" for v in (rows_head[0] if rows_head else [])]
        joined = " ".join(row1)
        joined_head = " ".join(
            str(v).strip() for r in rows_head for v in r if v is not None
        )

        if "利用金額(請求額)" in joined and "売上金額" in joined:
            return "item_match", infer_store_from_filename(filename)
        if "概算請求額" in joined and "取扱高" in joined:
            return "solution_pkg", infer_store_from_filename(filename)
        if "広告費" in joined and "広告費/売上" in joined:
            return "pr_option", infer_store_from_filename(filename)
        if "クーポンID" in joined and "クーポン利用売上合計値" in joined:
            return "coupon_summary", infer_store_from_filename(filename)
        if "自ストア売上（税込）" in joined and "集計対象日付" in joined:
            return "anata_data", infer_store_from_filename(filename)
        if "ページビュー" in joined and "売上合計値（税込）" in joined and "商品コード" not in joined:
            return "line_sales", infer_store_from_filename(filename)
        if "VIPスタンプ" in joined or "VIP会員数" in joined:
            return "vip_stamp", None
        if (
            "売上合計値" in joined_head
            and "前年売上" in joined_head
            and ("注文数" in joined_head or "前年比" in joined_head)
            and "商品コード" not in joined_head
        ):
            a1 = str(rows_head[0][0] or "").strip().upper() if rows_head and rows_head[0] else ""
            store = a1 if a1 in YS_STORES else infer_store_from_filename(filename)
            return "store_sales", store

    return "unknown", infer_store_from_filename(filename)


def parse_product_daily(wb: openpyxl.Workbook) -> Dict[str, Any]:
    """
    商品別日次実績（YS1～YS5シート）を読み込む。
    A列: 日付、B～O列: 14列
    - A列日付あり & B～Oに値あり -> 取得済み明細
    - A列日付あり & B～Oすべて空欄 -> 取得済み・明細0件
    - B～Oに値あり & A列日付空欄 -> 日付空欄エラー（シート名・行番号記録）
    """
    records_by_store: Dict[str, List[Dict[str, Any]]] = {s: [] for s in YS_STORES}
    acquired_dates_by_store: Dict[str, set] = {s: set() for s in YS_STORES}
    missing_date_errors: List[Dict[str, Any]] = []

    for sname in wb.sheetnames:
        store = sname.strip()
        if store not in YS_STORES:
            continue
        ws = wb[sname]
        for row_idx, row in enumerate(ws.iter_rows(min_row=2, max_col=15, values_only=True), start=2):
            row_vals = list(row) + [None] * (15 - len(row))
            raw_date = row_vals[0]
            detail_vals = row_vals[1:15]
            has_detail = any(v is not None and str(v).strip() != "" for v in detail_vals)
            parsed_date = _to_date(raw_date)

            if parsed_date is None:
                if has_detail:
                    missing_date_errors.append({"sheet": store, "row": row_idx})
                continue

            acquired_dates_by_store[store].add(parsed_date)
            if not has_detail:
                # 取得済み・明細0件
                continue

            name = str(detail_vals[0] or "").strip()
            raw_code = _to_code_str(detail_vals[1])
            if not raw_code and not name:
                continue
            base_code = extract_base_product_code(raw_code)
            sales = _to_number(detail_vals[3]) or 0.0   # E列: 売上合計値（税込）
            orders = _to_number(detail_vals[4]) or 0.0  # F列: 注文数合計
            units = _to_number(detail_vals[5]) or 0.0   # G列: 注文点数合計

            records_by_store[store].append(
                {
                    "date": parsed_date,
                    "store_id": store,
                    "raw_code": raw_code,
                    "base_code": base_code,
                    "name": name,
                    "sales": sales,
                    "orders": orders,
                    "units": units,
                }
            )

    return {
        "records_by_store": records_by_store,
        "acquired_dates_by_store": acquired_dates_by_store,
        "missing_date_errors": missing_date_errors,
    }


def parse_store_sales(wb: openpyxl.Workbook) -> Dict[str, Any]:
    """店舗売上管理表（☆22YS1売上.xlsx形式）を読み込む。"""
    daily: Dict[dt.date, Dict[str, Any]] = {}
    monthly_budgets: Dict[Tuple[int, int], float] = {}

    for sname in wb.sheetnames:
        if sname.strip() in ("全体データ", "全体", "サマリー", "集計"):
            continue
        ws = wb[sname]
        rows = list(ws.iter_rows(min_row=1, max_col=25, values_only=True))
        if not rows:
            continue

        # ヘッダ行から列位置を特定（見つからない場合はYS1既定列を使用）
        col_date, col_sales, col_yoy, col_orders, col_units, col_budget = 0, 2, 3, 6, 7, 13
        header_idx = 0
        for idx_r, r in enumerate(rows[:3]):
            r_strs = [str(v).strip() if v is not None else "" for v in r]
            if "日付" in r_strs and "売上合計値" in r_strs:
                header_idx = idx_r
                col_date = r_strs.index("日付")
                col_sales = r_strs.index("売上合計値")
                if "前年売上" in r_strs:
                    col_yoy = r_strs.index("前年売上")
                if "注文数合計" in r_strs:
                    col_orders = r_strs.index("注文数合計")
                if "注文点数合計" in r_strs:
                    col_units = r_strs.index("注文点数合計")
                if "月予算" in r_strs:
                    col_budget = r_strs.index("月予算")
                break

        # 月予算はヘッダ直下の行の col_budget に入っている
        budget_val = None
        if len(rows) > header_idx + 1 and len(rows[header_idx + 1]) > col_budget:
            budget_val = _to_number(rows[header_idx + 1][col_budget])

        sheet_ym = None
        for row in rows[header_idx + 1 :]:
            d = _to_date(row[col_date] if len(row) > col_date else None)
            if d is None:
                continue
            sheet_ym = (d.year, d.month)
            sales = _to_number(row[col_sales] if len(row) > col_sales else None)
            yoy_sales = _to_number(row[col_yoy] if len(row) > col_yoy else None)
            orders = _to_number(row[col_orders] if len(row) > col_orders else None)
            units = _to_number(row[col_units] if len(row) > col_units else None)
            # 未来日等で売上・注文数ともに空欄の日は未確定として登録しない（前年売上のみ登録）
            daily[d] = {
                "date": d,
                "sales": sales,
                "yoy_sales": yoy_sales,
                "orders": orders,
                "units": units,
                "has_actual": sales is not None,
            }
        if sheet_ym and budget_val is not None:
            monthly_budgets[sheet_ym] = budget_val

    return {"daily": daily, "monthly_budgets": monthly_budgets}


def parse_item_match(wb: openpyxl.Workbook) -> Dict[dt.date, Dict[str, float]]:
    """アイテムマッチ実績（利用金額(請求額), 売上金額）を日次で読み込む。"""
    daily: Dict[dt.date, Dict[str, float]] = {}
    for sname in wb.sheetnames:
        if sname in ("まとめ", "参照"):
            continue
        ws = wb[sname]
        rows = list(ws.iter_rows(min_row=1, values_only=True))
        if not rows:
            continue
        headers = [str(v).strip() if v is not None else "" for v in rows[0]]
        if "利用金額(請求額)" not in headers or "売上金額" not in headers:
            continue
        idx_date = headers.index("日付") if "日付" in headers else 0
        idx_spend = headers.index("利用金額(請求額)")
        idx_sales = headers.index("売上金額")
        for row in rows[1:]:
            d = _to_date(row[idx_date] if len(row) > idx_date else None)
            if d is None:
                continue
            spend = _to_number(row[idx_spend] if len(row) > idx_spend else None) or 0.0
            sales = _to_number(row[idx_sales] if len(row) > idx_sales else None) or 0.0
            daily[d] = {"spend": spend, "ad_sales": sales}
    return daily


def parse_solution_pkg(wb: openpyxl.Workbook) -> Dict[dt.date, Dict[str, float]]:
    """ソリューションパッケージ（概算請求額, 取扱高）を日次で読み込む。"""
    daily: Dict[dt.date, Dict[str, float]] = {}
    for sname in wb.sheetnames:
        ws = wb[sname]
        rows = list(ws.iter_rows(min_row=1, values_only=True))
        if not rows:
            continue
        headers = [str(v).strip() if v is not None else "" for v in rows[0]]
        if "概算請求額" not in headers or "取扱高" not in headers:
            continue
        idx_date = headers.index("日付") if "日付" in headers else 0
        idx_spend = headers.index("概算請求額")
        idx_sales = headers.index("取扱高")
        for row in rows[1:]:
            d = _to_date(row[idx_date] if len(row) > idx_date else None)
            if d is None:
                continue
            spend = _to_number(row[idx_spend] if len(row) > idx_spend else None) or 0.0
            sales = _to_number(row[idx_sales] if len(row) > idx_sales else None) or 0.0
            daily[d] = {"spend": spend, "ad_sales": sales}
    return daily


def parse_pr_option(wb: openpyxl.Workbook) -> Dict[dt.date, Dict[str, float]]:
    """PRオプション（広告費のみ取得。売上は広告経由売上に含めない）。"""
    daily: Dict[dt.date, Dict[str, float]] = {}
    for sname in wb.sheetnames:
        ws = wb[sname]
        rows = list(ws.iter_rows(min_row=1, values_only=True))
        if len(rows) < 3:
            continue
        headers = [str(v).strip() if v is not None else "" for v in rows[0]]
        if "広告費" not in headers:
            continue
        idx_date = headers.index("日付") if "日付" in headers else 0
        idx_spend = headers.index("広告費")
        for row in rows[2:]:
            d = _to_date(row[idx_date] if len(row) > idx_date else None)
            if d is None:
                continue
            spend = _to_number(row[idx_spend] if len(row) > idx_spend else None) or 0.0
            daily[d] = {"spend": spend}
    return daily


def parse_line_sales(wb: openpyxl.Workbook) -> Dict[dt.date, Dict[str, float]]:
    """LINE売上まとめ（販促実績として保持、広告KPIには足さない）。"""
    daily: Dict[dt.date, Dict[str, float]] = {}
    for sname in wb.sheetnames:
        ws = wb[sname]
        rows = list(ws.iter_rows(min_row=1, values_only=True))
        if not rows:
            continue
        headers = [str(v).strip() if v is not None else "" for v in rows[0]]
        if "売上合計値（税込）" not in headers:
            continue
        idx_date = 0
        idx_pv = headers.index("ページビュー") if "ページビュー" in headers else 1
        idx_ord = headers.index("注文数") if "注文数" in headers else 2
        idx_sales = headers.index("売上合計値（税込）")
        for row in rows[1:]:
            d = _to_date(row[idx_date] if len(row) > idx_date else None)
            if d is None:
                continue
            daily[d] = {
                "pv": _to_number(row[idx_pv] if len(row) > idx_pv else None) or 0.0,
                "orders": _to_number(row[idx_ord] if len(row) > idx_ord else None) or 0.0,
                "sales": _to_number(row[idx_sales] if len(row) > idx_sales else None) or 0.0,
            }
    return daily


def parse_coupon_summary(wb: openpyxl.Workbook) -> Dict[Tuple[int, int], Dict[str, float]]:
    """クーポンサマリ（月シート単位の実績。月次にのみ使用、週次には含めない）。"""
    monthly: Dict[Tuple[int, int], Dict[str, float]] = {}
    for sname in wb.sheetnames:
        ym = _month_sheet_to_ym(sname)
        if not ym:
            continue
        ws = wb[sname]
        rows = list(ws.iter_rows(min_row=1, values_only=True))
        if not rows:
            continue
        headers = [str(v).strip() if v is not None else "" for v in rows[0]]
        if "クーポン利用売上合計値" not in headers:
            continue
        idx_ord = headers.index("合計クーポン利用注文数") if "合計クーポン利用注文数" in headers else 9
        idx_sales = headers.index("クーポン利用売上合計値")
        idx_disc = headers.index("総割引額") if "総割引額" in headers else 16
        orders_sum = 0.0
        sales_sum = 0.0
        disc_sum = 0.0
        for row in rows[1:]:
            if not row or row[0] is None:
                continue
            orders_sum += _to_number(row[idx_ord] if len(row) > idx_ord else None) or 0.0
            sales_sum += _to_number(row[idx_sales] if len(row) > idx_sales else None) or 0.0
            disc_sum += _to_number(row[idx_disc] if len(row) > idx_disc else None) or 0.0
        monthly[ym] = {
            "coupon_orders": orders_sum,
            "coupon_sales": sales_sum,
            "total_discount": disc_sum,
        }
    return monthly


def parse_anata_data(wb: openpyxl.Workbook) -> Dict[str, Any]:
    """あなたいでーた（日次シート＋Sheet1の月次広告費等）。"""
    daily: Dict[dt.date, Dict[str, float]] = {}
    monthly_fee: Dict[Tuple[int, int], float] = {}

    if "Sheet1" in wb.sheetnames:
        ws1 = wb["Sheet1"]
        for row in ws1.iter_rows(min_row=2, values_only=True):
            if not row or row[0] is None:
                continue
            ym = _month_sheet_to_ym(str(row[0]))
            if ym:
                fee = _to_number(row[1]) or 0.0
                monthly_fee[ym] = fee

    for sname in wb.sheetnames:
        if sname == "Sheet1":
            continue
        ws = wb[sname]
        rows = list(ws.iter_rows(min_row=1, values_only=True))
        if not rows:
            continue
        headers = [str(v).strip() if v is not None else "" for v in rows[0]]
        if "集計対象日付" not in headers or "自ストア売上（税込）" not in headers:
            continue
        idx_date = headers.index("集計対象日付")
        idx_sales = headers.index("自ストア売上（税込）")
        idx_orders = headers.index("自ストア注文数") if "自ストア注文数" in headers else 10
        for row in rows[1:]:
            d = _to_date(row[idx_date] if len(row) > idx_date else None)
            if d is None:
                continue
            daily[d] = {
                "sales": _to_number(row[idx_sales] if len(row) > idx_sales else None) or 0.0,
                "orders": _to_number(row[idx_orders] if len(row) > idx_orders else None) or 0.0,
            }

    return {"daily": daily, "monthly_fee": monthly_fee}


def parse_vip_stamp(wb: openpyxl.Workbook) -> Dict[str, Dict[Tuple[int, int], Dict[str, float]]]:
    """VIPスタンプ（1ファイル内に複数店舗シートがある。月単位データ）。"""
    by_store: Dict[str, Dict[Tuple[int, int], Dict[str, float]]] = {}
    for sname in wb.sheetnames:
        store = sname.strip().upper()
        if store not in YS_STORES:
            continue
        ws = wb[sname]
        store_data: Dict[Tuple[int, int], Dict[str, float]] = {}
        current_fy_start = 2025
        for row in ws.iter_rows(min_row=1, values_only=True):
            if not row or row[0] is None:
                continue
            a = str(row[0]).strip()
            if a == "21期":
                current_fy_start = 2025
                continue
            if a == "22期":
                current_fy_start = 2026
                continue
            ym = _month_sheet_to_ym(a, default_fy_start_year=current_fy_start)
            if ym and _to_number(row[1]) is not None:
                store_data[ym] = {
                    "stamp1": _to_number(row[1]) or 0.0,
                    "stamp2": _to_number(row[2]) or 0.0,
                    "stamp3": _to_number(row[3]) or 0.0,
                    "vip_members": _to_number(row[4]) or 0.0,
                    "aov": _to_number(row[5]) or 0.0,
                }
        by_store[store] = store_data
    return by_store


def parse_uploaded_file(file_bytes: bytes, filename: str, override_store: Optional[str] = None) -> Dict[str, Any]:
    """
    アップロードされた1ファイルを自動判定してパースする。
    """
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
    try:
        ftype, detected_store = detect_excel_type(wb, filename)
        store = override_store or detected_store

        if ftype == "product_daily":
            parsed = parse_product_daily(wb)
            stores_found = [s for s, dates in parsed["acquired_dates_by_store"].items() if dates]
            return {"file_type": ftype, "store": "YS1～YS5", "stores_found": stores_found, "sheetnames": list(wb.sheetnames), "data": parsed}
        if ftype == "store_sales":
            return {"file_type": ftype, "store": store, "sheetnames": list(wb.sheetnames), "data": parse_store_sales(wb)}
        if ftype == "item_match":
            return {"file_type": ftype, "store": store, "data": parse_item_match(wb)}
        if ftype == "solution_pkg":
            return {"file_type": ftype, "store": store, "data": parse_solution_pkg(wb)}
        if ftype == "pr_option":
            return {"file_type": ftype, "store": store, "data": parse_pr_option(wb)}
        if ftype == "line_sales":
            return {"file_type": ftype, "store": store, "data": parse_line_sales(wb)}
        if ftype == "coupon_summary":
            return {"file_type": ftype, "store": store, "data": parse_coupon_summary(wb)}
        if ftype == "anata_data":
            return {"file_type": ftype, "store": store, "data": parse_anata_data(wb)}
        if ftype == "vip_stamp":
            parsed = parse_vip_stamp(wb)
            return {"file_type": ftype, "store": "複数店舗", "stores_found": list(parsed.keys()), "data": parsed}

        return {"file_type": "unknown", "store": store, "data": None}
    finally:
        wb.close()
