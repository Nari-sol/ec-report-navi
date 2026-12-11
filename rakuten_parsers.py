"""
販促レポートナビ - 楽天市場 CSVパーサー

アクセス・売上（UTF-8）、RPP（CP932）、RPP_EXP（UTF-8）の3種類のCSVを
ファイル名ではなくCSV冒頭の集計期間・列見出しから自動判定して読み込みます。
各ファイル内で商品管理番号（最初の半角ハイフンより前、先頭ゼロ保持）単位に集約し、
同じ種類・同じ期間のCSVを再取込した場合は置き換えて二重計上を防ぎます。
"""

from __future__ import annotations

import csv
import datetime as dt
import io
import re
from typing import Any, Dict, List, Optional, Tuple

from ys_parsers import extract_base_product_code


RAKUTEN_CSV_LABELS = {
    "access_sales": "アクセス・売上",
    "rpp": "RPP",
    "rpp_exp": "RPP_EXP",
    "unknown": "未対応CSV",
}


def decode_csv_bytes(raw: bytes) -> str:
    for enc in ("utf-8-sig", "utf-8", "cp932"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            pass
    return raw.decode("cp932", errors="replace")


def _to_num(val: Any) -> float:
    s = str(val or "").strip().replace(",", "").replace('"', "")
    if not s or s in ("-", "―"):
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def _parse_period_from_rows(rows: List[List[str]]) -> Optional[Tuple[dt.date, dt.date]]:
    """CSV冒頭行または日付列から (start_date, end_date) を抽出する。"""
    for row in rows[:10]:
        joined = " ".join(str(c) for c in row)
        # 例: 表示期間,2026年12月01日から2026年12月06日
        m1 = re.search(
            r"(\d{4})年(\d{1,2})月(\d{1,2})日\s*(?:から|~|～|-)\s*(\d{4})年(\d{1,2})月(\d{1,2})日",
            joined,
        )
        if m1:
            s = dt.date(int(m1.group(1)), int(m1.group(2)), int(m1.group(3)))
            e = dt.date(int(m1.group(4)), int(m1.group(5)), int(m1.group(6)))
            return (s, e)
        # 例: 集計期間: 全期間で集計 2026-12-01 - 2026-12-06
        m2 = re.search(r"(\d{4}-\d{2}-\d{2})\s*-\s*(\d{4}-\d{2}-\d{2})", joined)
        if m2:
            s = dt.date.fromisoformat(m2.group(1))
            e = dt.date.fromisoformat(m2.group(2))
            return (s, e)
    return None


def _detect_type_and_header(rows: List[List[str]]) -> Tuple[str, int]:
    """列見出しからCSV種別とヘッダー行インデックスを判定する。"""
    for idx, row in enumerate(rows[:20]):
        cols = [c.strip() for c in row]
        if "商品管理番号" not in cols:
            continue
        if "売上" in cols and "売上件数" in cols and "売上個数" in cols:
            return ("access_sales", idx)
        if "実績額(合計)" in cols and "売上金額(合計720時間)" in cols:
            return ("rpp", idx)
        if "実績額" in cols and "売上金額-合計-" in cols:
            return ("rpp_exp", idx)
    return ("unknown", -1)


def parse_rakuten_csv(raw_bytes: bytes, filename: str) -> Dict[str, Any]:
    """
    楽天CSV1ファイルを読み込み、種別・期間・商品管理番号(集約後)別集計を返す。
    """
    text = decode_csv_bytes(raw_bytes)
    rows = list(csv.reader(io.StringIO(text)))
    csv_type, hdr_idx = _detect_type_and_header(rows)
    period = _parse_period_from_rows(rows)

    if csv_type == "unknown" or hdr_idx < 0 or period is None:
        return {
            "csv_type": "unknown",
            "period": period,
            "filename": filename,
            "row_count": 0,
            "items": {},
            "totals": {},
        }

    headers = [c.strip() for c in rows[hdr_idx]]
    idx_code = headers.index("商品管理番号")
    items: Dict[str, Dict[str, Any]] = {}
    row_count = 0

    if csv_type == "access_sales":
        idx_name = headers.index("商品名")
        idx_sales = headers.index("売上")
        idx_orders = headers.index("売上件数")
        idx_units = headers.index("売上個数")

        total_sales = total_orders = total_units = 0.0
        for row in rows[hdr_idx + 1 :]:
            if len(row) <= max(idx_code, idx_name, idx_sales, idx_orders, idx_units):
                continue
            raw_code = str(row[idx_code]).strip()
            if not raw_code:
                continue
            row_count += 1
            base_code = extract_base_product_code(raw_code)
            name = str(row[idx_name]).strip()
            sales = _to_num(row[idx_sales])
            orders = _to_num(row[idx_orders])
            units = _to_num(row[idx_units])

            total_sales += sales
            total_orders += orders
            total_units += units

            entry = items.setdefault(
                base_code,
                {"base_code": base_code, "name": name, "raw_codes": set(), "sales": 0.0, "orders": 0.0, "units": 0.0},
            )
            if not entry["name"] and name:
                entry["name"] = name
            entry["raw_codes"].add(raw_code)
            entry["sales"] += sales
            entry["orders"] += orders
            entry["units"] += units

        totals = {"sales": total_sales, "orders": total_orders, "units": total_units}

    elif csv_type == "rpp":
        idx_name = headers.index("商品名") if "商品名" in headers else -1
        idx_spend = headers.index("実績額(合計)")
        idx_ad_sales = headers.index("売上金額(合計720時間)")

        total_spend = total_ad_sales = 0.0
        for row in rows[hdr_idx + 1 :]:
            if len(row) <= max(idx_code, idx_spend, idx_ad_sales):
                continue
            raw_code = str(row[idx_code]).strip()
            if not raw_code:
                continue
            row_count += 1
            base_code = extract_base_product_code(raw_code)
            name = str(row[idx_name]).strip() if idx_name >= 0 and len(row) > idx_name else ""
            spend = _to_num(row[idx_spend])
            ad_sales = _to_num(row[idx_ad_sales])

            total_spend += spend
            total_ad_sales += ad_sales

            entry = items.setdefault(
                base_code,
                {"base_code": base_code, "name": name, "raw_codes": set(), "spend": 0.0, "ad_sales": 0.0},
            )
            if not entry["name"] and name:
                entry["name"] = name
            entry["raw_codes"].add(raw_code)
            entry["spend"] += spend
            entry["ad_sales"] += ad_sales

        totals = {"spend": total_spend, "ad_sales": total_ad_sales}

    else:  # rpp_exp
        idx_spend = headers.index("実績額")
        idx_ad_sales = headers.index("売上金額-合計-")

        total_spend = total_ad_sales = 0.0
        for row in rows[hdr_idx + 1 :]:
            if len(row) <= max(idx_code, idx_spend, idx_ad_sales):
                continue
            raw_code = str(row[idx_code]).strip()
            if not raw_code:
                continue
            row_count += 1
            base_code = extract_base_product_code(raw_code)
            spend = _to_num(row[idx_spend])
            ad_sales = _to_num(row[idx_ad_sales])

            total_spend += spend
            total_ad_sales += ad_sales

            entry = items.setdefault(
                base_code,
                {"base_code": base_code, "name": "", "raw_codes": set(), "spend": 0.0, "ad_sales": 0.0},
            )
            entry["raw_codes"].add(raw_code)
            entry["spend"] += spend
            entry["ad_sales"] += ad_sales

        totals = {"spend": total_spend, "ad_sales": total_ad_sales}

    return {
        "csv_type": csv_type,
        "period": period,  # (start_date, end_date)
        "filename": filename,
        "row_count": row_count,
        "items": items,
        "totals": totals,
    }
