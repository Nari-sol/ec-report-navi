"""
販促レポートナビ - ヤフオク（併売1～5・競り1,3,4）Excelパーサー

ファイル名や末尾番号に依存せず、シート名・見出し・明細の日付・週対象期間から
「月次売上管理」「商品別管理」「広告管理」を自動判定して読み込みます。
複数月の資料を併用でき、同資料・同期間の再取込時は置き換えて二重計上を防ぎます。
"""

from __future__ import annotations

import datetime as dt
import io
import re
from typing import Any, Dict, List, Optional, Tuple

import openpyxl

from ys_parsers import _to_code_str, _to_date, _to_number
from amazon_parsers import _parse_week_range_str


YAHOO_AUCTION_STORES = [
    "併売1号店",
    "併売2号店",
    "併売3号店",
    "併売4号店",
    "併売5号店",
    "競り1号店",
    "競り3号店",
    "競り4号店",
]

HEIBAI_STORES = ["併売1号店", "併売2号店", "併売3号店", "併売4号店", "併売5号店"]
SERI_STORES = ["競り1号店", "競り3号店", "競り4号店"]

YAHOO_AUCTION_FILE_LABELS = {
    "sales_mgmt": "月次売上管理",
    "product_mgmt": "商品別管理",
    "ad_mgmt": "広告管理",
    "unknown": "未対応ファイル",
}


def normalize_ya_store_name(raw_name: str) -> Optional[str]:
    """店舗名・シート名の表記ゆれを8区分に正規化する。"""
    s = str(raw_name or "").strip()
    if not s:
        return None
    if s in YAHOO_AUCTION_STORES:
        return s
    m = re.search(r"(併売|競り).*?([1-5])", s)
    if m:
        candidate = f"{m.group(1)}{m.group(2)}号店"
        if candidate in YAHOO_AUCTION_STORES:
            return candidate
    m2 = re.search(r"YS([1-5]).*?(併売|競り)", s)
    if m2:
        candidate = f"{m2.group(2)}{m2.group(1)}号店"
        if candidate in YAHOO_AUCTION_STORES:
            return candidate
    return None


def detect_ya_file_type(wb: openpyxl.Workbook) -> str:
    sheets = wb.sheetnames
    if "結果" in sheets and "店舗別日次" in sheets:
        return "ad_mgmt"
    if "予算・設定" in sheets:
        return "sales_mgmt"

    for sname in sheets:
        ws = wb[sname]
        for row in ws.iter_rows(min_row=1, max_row=25, max_col=15, values_only=True):
            cols = [str(c).strip() if c is not None else "" for c in row]
            joined = " ".join(cols)
            if "（定額）落札商品額" in joined or "（競り）落札商品額" in joined:
                return "sales_mgmt"
            if "商品番号" in cols and "売上" in cols and "個数" in cols:
                return "product_mgmt"
            if "PR料（税込）" in joined:
                return "ad_mgmt"
    return "unknown"


def parse_ya_sales_mgmt(wb: openpyxl.Workbook) -> Dict[str, Any]:
    """
    ヤフオク_月次売上管理 を読み込む。
    - 予算・設定：全体正式予算（併売・競りの参考目標は別保持し再加算しない）
    - 店舗別シート（8区分）：
      併売は「（定額）落札商品額」、競りは「（競り）落札商品額」、注文数は「注文数合計」。
      集計締め日以降・当年入力確認が未入力・売上セル空欄の行は売上0円として扱わない。
    """
    formal_budgets: Dict[Tuple[int, int], float] = {}
    ref_budgets: Dict[Tuple[int, int], Dict[str, float]] = {}
    cutoff_date: Optional[dt.date] = None
    budget_ym: Optional[Tuple[int, int]] = None

    if "予算・設定" in wb.sheetnames:
        ws_b = wb["予算・設定"]
        b_rows = list(ws_b.iter_rows(min_row=1, max_row=40, max_col=10, values_only=True))
        temp_formal: Optional[float] = None
        temp_heibai: float = 0.0
        temp_seri: float = 0.0
        for row in b_rows:
            for idx, val in enumerate(row):
                s = str(val or "").strip()
                if not s:
                    continue
                if "対象年月" in s or "基準月" in s:
                    nxt = row[idx + 1] if idx + 1 < len(row) else None
                    m_ym = re.search(r"(\d{4})[/-](\d{1,2})", str(nxt or ""))
                    if m_ym:
                        budget_ym = (int(m_ym.group(1)), int(m_ym.group(2)))
                if "集計締め日" in s or "締め日" in s:
                    nxt = row[idx + 1] if idx + 1 < len(row) else None
                    d_cut = _to_date(nxt)
                    if d_cut:
                        cutoff_date = d_cut
                if "全体正式予算" in s:
                    nxt = _to_number(row[idx + 1] if idx + 1 < len(row) else None)
                    if nxt is not None:
                        temp_formal = nxt
                if "併売" in s and "参考" in s:
                    nxt = _to_number(row[idx + 1] if idx + 1 < len(row) else None)
                    if nxt is not None:
                        temp_heibai = nxt
                if "競り" in s and "参考" in s:
                    nxt = _to_number(row[idx + 1] if idx + 1 < len(row) else None)
                    if nxt is not None:
                        temp_seri = nxt

    daily_by_store: Dict[str, Dict[dt.date, Dict[str, float]]] = {st: {} for st in YAHOO_AUCTION_STORES}
    inferred_ym: Optional[Tuple[int, int]] = budget_ym

    for sname in wb.sheetnames:
        st_name = normalize_ya_store_name(sname)
        if not st_name:
            continue
        ws = wb[sname]
        rows = list(ws.iter_rows(min_row=1, max_col=20, values_only=True))
        hdr_idx = -1
        for i, row in enumerate(rows[:15]):
            cols = [str(c).strip() if c is not None else "" for c in row]
            if ("（定額）落札商品額" in cols or "（競り）落札商品額" in cols) and "注文数合計" in cols:
                hdr_idx = i
                break
        if hdr_idx < 0:
            continue

        headers = [str(c).strip() if c is not None else "" for c in rows[hdr_idx]]
        idx_date = next((i for i, h in enumerate(headers) if h in ("日付", "日")), 0)
        sales_col = "（定額）落札商品額" if st_name in HEIBAI_STORES else "（競り）落札商品額"
        if sales_col not in headers:
            continue
        idx_sales = headers.index(sales_col)
        idx_orders = headers.index("注文数合計")
        idx_check = next((i for i, h in enumerate(headers) if "入力確認" in h or "当年確認" in h), -1)

        for row in rows[hdr_idx + 1 :]:
            d = _to_date(row[idx_date] if len(row) > idx_date else None)
            if d is None:
                continue
            if inferred_ym is None:
                inferred_ym = (d.year, d.month)
            if cutoff_date and d > cutoff_date:
                continue

            if idx_check >= 0 and len(row) > idx_check:
                chk_val = str(row[idx_check] or "").strip()
                if chk_val in ("未入力", "未", "×", "対象外"):
                    continue

            sales_val = _to_number(row[idx_sales] if len(row) > idx_sales else None)
            orders_val = _to_number(row[idx_orders] if len(row) > idx_orders else None)
            # 日付があるだけの未入力行を売上0円として扱わない
            if sales_val is None:
                continue

            daily_by_store[st_name][d] = {
                "sales": sales_val,
                "orders": orders_val or 0.0,
            }

    if inferred_ym and "予算・設定" in wb.sheetnames and temp_formal is not None:
        formal_budgets[inferred_ym] = temp_formal
        ref_budgets[inferred_ym] = {"heibai": temp_heibai, "seri": temp_seri}

    return {
        "ym": inferred_ym,
        "daily_by_store": daily_by_store,
        "formal_budgets": formal_budgets,
        "ref_budgets": ref_budgets,
    }


def parse_ya_product_mgmt(wb: openpyxl.Workbook) -> Dict[str, Any]:
    """
    ヤフオク_商品別管理 を読み込む。
    - 商品番号の全文（先頭ゼロ・ハイフン・末尾文字を保持）で集約。
    - 「当月週次」は週対象期間、「当月月次」は月開始日～終了日で管理。
    - 取得日が空欄でも「期間確認」が「確認済」であれば取得確認済みとする。
    """
    weekly_by_store_period: Dict[Tuple[str, dt.date, dt.date], List[Dict[str, Any]]] = {}
    weekly_confirmed: set = set()  # (store_name, start_date, end_date)

    monthly_by_store_ym: Dict[Tuple[str, int, int], List[Dict[str, Any]]] = {}
    monthly_confirmed: set = set()  # (store_name, year, month)

    for sname in wb.sheetnames:
        st_name = normalize_ya_store_name(sname)
        if not st_name:
            continue
        is_weekly = "週次" in sname
        is_monthly = "月次" in sname
        if not is_weekly and not is_monthly:
            continue

        ws = wb[sname]
        rows = list(ws.iter_rows(min_row=1, max_col=15, values_only=True))
        if not rows:
            continue

        # 期間確認テーブル・月メタ確認
        sheet_ym: Optional[Tuple[int, int]] = None
        sheet_monthly_ok = False
        for row in rows[:20]:
            cols = [str(c).strip() if c is not None else "" for c in row]
            joined = " ".join(cols)
            if "基準月" in joined:
                for c in cols:
                    m_ym = re.search(r"(\d{4})[/-](\d{1,2})", c)
                    if m_ym:
                        sheet_ym = (int(m_ym.group(1)), int(m_ym.group(2)))
            if is_monthly and "確認済" in cols:
                sheet_monthly_ok = True
            if is_weekly:
                wr = _parse_week_range_str(row[0] if len(row) > 0 else None)
                if wr and "確認済" in cols:
                    weekly_confirmed.add((st_name, wr[0], wr[1]))

        # 明細ヘッダー（「商品番号」「売上」「個数」を含む行）を探す
        hdr_idx = -1
        for i, row in enumerate(rows[:40]):
            cols = [str(c).strip() if c is not None else "" for c in row]
            if "商品番号" in cols and "売上" in cols and "個数" in cols:
                hdr_idx = i
                break
        if hdr_idx < 0:
            continue

        headers = [str(c).strip() if c is not None else "" for c in rows[hdr_idx]]
        idx_week = headers.index("週対象期間") if "週対象期間" in headers else -1
        idx_code = headers.index("商品番号")
        idx_name = headers.index("商品名") if "商品名" in headers else -1
        idx_sales = headers.index("売上")
        idx_units = headers.index("個数")

        m_recs: List[Dict[str, Any]] = []
        for row in rows[hdr_idx + 1 :]:
            if len(row) <= max(idx_code, idx_sales, idx_units):
                continue
            full_code = _to_code_str(row[idx_code])  # 先頭ゼロ・ハイフン・末尾文字をすべて保持
            if not full_code:
                continue
            name = str(row[idx_name] if idx_name >= 0 and len(row) > idx_name and row[idx_name] is not None else "").strip()
            sales = _to_number(row[idx_sales]) or 0.0
            units = _to_number(row[idx_units]) or 0.0

            if is_weekly:
                wr = _parse_week_range_str(row[idx_week] if idx_week >= 0 and len(row) > idx_week else None)
                if wr is None:
                    continue
                weekly_by_store_period.setdefault((st_name, wr[0], wr[1]), []).append(
                    {"code": full_code, "name": name, "sales": sales, "units": units}
                )
            else:
                m_recs.append({"code": full_code, "name": name, "sales": sales, "units": units})

        if is_monthly and sheet_ym:
            if sheet_monthly_ok:
                monthly_confirmed.add((st_name, sheet_ym[0], sheet_ym[1]))
                monthly_by_store_ym[(st_name, sheet_ym[0], sheet_ym[1])] = m_recs

    return {
        "weekly_by_store_period": weekly_by_store_period,
        "weekly_confirmed": weekly_confirmed,
        "monthly_by_store_ym": monthly_by_store_ym,
        "monthly_confirmed": monthly_confirmed,
    }


def parse_ya_ad_mgmt(wb: openpyxl.Workbook) -> Dict[str, Any]:
    """
    ヤフオク_広告管理 を読み込む。
    - 「結果」シートからPR利用日別の PR料（税込）・売上（税込・判明分）を集計
    - 「店舗別日次」シートから店舗内訳を読み込む（シート間で足し合わせない）
    """
    daily_total: Dict[dt.date, Dict[str, float]] = {}
    daily_by_store: Dict[str, Dict[dt.date, Dict[str, float]]] = {st: {} for st in YAHOO_AUCTION_STORES}

    if "結果" in wb.sheetnames:
        ws_r = wb["結果"]
        rows = list(ws_r.iter_rows(min_row=1, max_col=15, values_only=True))
        hdr_idx = -1
        for i, row in enumerate(rows[:15]):
            cols = [str(c).strip() if c is not None else "" for c in row]
            if "PR料（税込）" in cols:
                hdr_idx = i
                break
        if hdr_idx >= 0:
            headers = [str(c).strip() if c is not None else "" for c in rows[hdr_idx]]
            idx_date = next((i for i, h in enumerate(headers) if "利用日" in h or h in ("日付", "日")), 0)
            idx_spend = headers.index("PR料（税込）")
            idx_sales = next((i for i, h in enumerate(headers) if "売上" in h), -1)

            for row in rows[hdr_idx + 1 :]:
                d = _to_date(row[idx_date] if len(row) > idx_date else None)
                if d is None:
                    continue
                spend = _to_number(row[idx_spend] if len(row) > idx_spend else None)
                if spend is None:
                    continue
                ad_sales = (_to_number(row[idx_sales] if idx_sales >= 0 and len(row) > idx_sales else None) or 0.0)
                cur = daily_total.setdefault(d, {"ad_spend": 0.0, "ad_sales": 0.0})
                cur["ad_spend"] += spend
                cur["ad_sales"] += ad_sales

    if "店舗別日次" in wb.sheetnames:
        ws_s = wb["店舗別日次"]
        rows = list(ws_s.iter_rows(min_row=1, max_col=15, values_only=True))
        hdr_idx = -1
        for i, row in enumerate(rows[:15]):
            cols = [str(c).strip() if c is not None else "" for c in row]
            if "PR料（税込）" in cols and any("店舗" in c or "区分" in c for c in cols):
                hdr_idx = i
                break
        if hdr_idx >= 0:
            headers = [str(c).strip() if c is not None else "" for c in rows[hdr_idx]]
            idx_date = next((i for i, h in enumerate(headers) if "利用日" in h or h in ("日付", "日")), 0)
            idx_store = next((i for i, h in enumerate(headers) if "店舗" in h or "区分" in h), 1)
            idx_spend = headers.index("PR料（税込）")
            idx_sales = next((i for i, h in enumerate(headers) if "売上" in h), -1)

            for row in rows[hdr_idx + 1 :]:
                d = _to_date(row[idx_date] if len(row) > idx_date else None)
                st_raw = row[idx_store] if len(row) > idx_store else None
                st_name = normalize_ya_store_name(str(st_raw or ""))
                if d is None or not st_name:
                    continue
                spend = _to_number(row[idx_spend] if len(row) > idx_spend else None) or 0.0
                ad_sales = (_to_number(row[idx_sales] if idx_sales >= 0 and len(row) > idx_sales else None) or 0.0)
                cur = daily_by_store[st_name].setdefault(d, {"ad_spend": 0.0, "ad_sales": 0.0})
                cur["ad_spend"] += spend
                cur["ad_sales"] += ad_sales

    return {"daily_total": daily_total, "daily_by_store": daily_by_store}


def parse_ya_file(raw_bytes: bytes, filename: str) -> Dict[str, Any]:
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
    try:
        ftype = detect_ya_file_type(wb)
        if ftype == "sales_mgmt":
            return {"file_type": ftype, "filename": filename, "data": parse_ya_sales_mgmt(wb)}
        if ftype == "product_mgmt":
            return {"file_type": ftype, "filename": filename, "data": parse_ya_product_mgmt(wb)}
        if ftype == "ad_mgmt":
            return {"file_type": ftype, "filename": filename, "data": parse_ya_ad_mgmt(wb)}
        return {"file_type": "unknown", "filename": filename, "data": None}
    finally:
        wb.close()
