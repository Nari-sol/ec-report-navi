"""
販促レポートナビ - 集計・要約生成エンジン

仮データ（または将来の実データ）を受け取り、店舗別・商品別・広告別の明細と
定型文による実績要約を生成します。生成AIは使用しません。
"""

import datetime as dt
from typing import Any, Dict, List, Optional, Tuple


def format_number(num: int | float) -> str:
    return f"{int(round(num)):,}"


def format_signed_number(num: int | float) -> str:
    n = int(round(num))
    if n > 0:
        return f"+{n:,}"
    return f"{n:,}"


def format_rate(rate: Optional[float]) -> str:
    if rate is None:
        return "―"
    return f"{rate:.1f}%"


def format_signed_rate(rate: Optional[float]) -> str:
    if rate is None:
        return "―"
    prefix = "+" if rate > 0 else ""
    return f"{prefix}{rate:.1f}%"


def format_diff_text(diff: int | float) -> str:
    d = int(round(diff))
    if d > 0:
        return f"{d:,}円増"
    if d < 0:
        return f"{abs(d):,}円減"
    return "増減なし（0円）"


def build_report(data_source: Any, period_type: str, period_key: str, mall_id: str, store_id: str) -> Dict[str, Any]:
    malls = data_source.MALLS
    periods = data_source.PERIODS
    all_period_meta = data_source.ALL_PERIOD_META
    budgets = data_source.BUDGETS
    product_records = data_source.PRODUCT_RECORDS
    ad_records = data_source.AD_RECORDS

    mall = next((m for m in malls if m["id"] == mall_id), malls[0])
    period_list = periods.get(period_type, [])
    period = next((p for p in period_list if p["key"] == period_key), period_list[0])
    compare_key = period["compare_key"]

    current_meta = all_period_meta.get(period_type, {}).get(
        period["key"],
        {"start_date": period["start_date"], "end_date": period["end_date"], "label": period["label"]},
    )
    compare_meta = all_period_meta.get(period_type, {}).get(
        compare_key,
        {"start_date": "", "end_date": "", "label": compare_key},
    )

    target_stores = mall["stores"] if store_id == "all" else [s for s in mall["stores"] if s["id"] == store_id]
    if not target_stores:
        target_stores = mall["stores"]
    target_store_ids = {s["id"] for s in target_stores}

    # 1. 商品別明細の集計（当期・比較期間）
    product_map: Dict[str, Dict[str, Any]] = {}
    for rec in product_records:
        if rec["mall_id"] != mall["id"] or rec["store_id"] not in target_store_ids:
            continue
        if rec["period_key"] not in (period["key"], compare_key):
            continue

        sku = rec["sku"]
        if sku not in product_map:
            product_map[sku] = {
                "sku": sku,
                "name": rec["name"],
                "current_units": 0,
                "current_sales": 0,
                "compare_units": 0,
                "compare_sales": 0,
            }
        entry = product_map[sku]
        if rec["period_key"] == period["key"]:
            entry["current_units"] += rec["units"]
            entry["current_sales"] += rec["sales"]
        else:
            entry["compare_units"] += rec["units"]
            entry["compare_sales"] += rec["sales"]

    product_rows: List[Dict[str, Any]] = []
    for row in product_map.values():
        sales_diff = row["current_sales"] - row["compare_sales"]
        sales_diff_rate = None if row["compare_sales"] == 0 else (sales_diff / row["compare_sales"]) * 100.0
        product_rows.append(
            {
                **row,
                "sales_diff": sales_diff,
                "sales_diff_rate": sales_diff_rate,
            }
        )

    product_totals = {
        "current_units": sum(r["current_units"] for r in product_rows),
        "current_sales": sum(r["current_sales"] for r in product_rows),
        "compare_units": sum(r["compare_units"] for r in product_rows),
        "compare_sales": sum(r["compare_sales"] for r in product_rows),
        "sales_diff": sum(r["sales_diff"] for r in product_rows),
    }
    product_totals["sales_diff_rate"] = (
        None
        if product_totals["compare_sales"] == 0
        else (product_totals["sales_diff"] / product_totals["compare_sales"]) * 100.0
    )

    # 2. 店舗別明細の集計（商品別売上の店舗別合計から算出し、数値一致を保証）
    store_rows: List[Dict[str, Any]] = []
    for store in target_stores:
        current_sales = sum(
            r["sales"]
            for r in product_records
            if r["mall_id"] == mall["id"] and r["store_id"] == store["id"] and r["period_key"] == period["key"]
        )
        compare_sales = sum(
            r["sales"]
            for r in product_records
            if r["mall_id"] == mall["id"] and r["store_id"] == store["id"] and r["period_key"] == compare_key
        )
        budget = budgets.get(period["key"], {}).get(store["id"], 0)
        budget_rate = None if budget == 0 else (current_sales / budget) * 100.0
        diff_amount = current_sales - compare_sales
        diff_rate = None if compare_sales == 0 else (diff_amount / compare_sales) * 100.0

        store_rows.append(
            {
                "store_id": store["id"],
                "store_name": store["name"],
                "budget": budget,
                "sales": current_sales,
                "budget_rate": budget_rate,
                "compare_sales": compare_sales,
                "diff_amount": diff_amount,
                "diff_rate": diff_rate,
            }
        )

    store_totals = {
        "budget": sum(r["budget"] for r in store_rows),
        "sales": sum(r["sales"] for r in store_rows),
        "compare_sales": sum(r["compare_sales"] for r in store_rows),
        "diff_amount": sum(r["diff_amount"] for r in store_rows),
    }
    store_totals["budget_rate"] = (
        None if store_totals["budget"] == 0 else (store_totals["sales"] / store_totals["budget"]) * 100.0
    )
    store_totals["diff_rate"] = (
        None
        if store_totals["compare_sales"] == 0
        else (store_totals["diff_amount"] / store_totals["compare_sales"]) * 100.0
    )

    # 3. 広告別明細の集計（広告経由売上は店舗売上に加算しない）
    ad_rows: List[Dict[str, Any]] = []
    for store in target_stores:
        rec = next(
            (
                r
                for r in ad_records
                if r["period_key"] == period["key"] and r["mall_id"] == mall["id"] and r["store_id"] == store["id"]
            ),
            None,
        )
        ad_rows.append(
            {
                "store_id": store["id"],
                "store_name": store["name"],
                "ad_spend": rec["ad_spend"] if rec else 0,
                "clicks": rec["clicks"] if rec else 0,
                "ad_orders": rec["ad_orders"] if rec else 0,
                "ad_sales": rec["ad_sales"] if rec else 0,
            }
        )

    ad_totals = {
        "ad_spend": sum(r["ad_spend"] for r in ad_rows),
        "clicks": sum(r["clicks"] for r in ad_rows),
        "ad_orders": sum(r["ad_orders"] for r in ad_rows),
        "ad_sales": sum(r["ad_sales"] for r in ad_rows),
    }

    # 4. 実績要約の生成（集計値＋定型文のみ。推測・評価・提案は出力しない）
    compare_type_label = "前週" if period_type == "weekly" else "前月"
    target_name = f"{mall['name']}（全店舗）" if store_id == "all" else f"{mall['name']}／{target_stores[0]['name']}"

    summary_lines: List[str] = [
        f"{target_name}の当期売上は{format_number(store_totals['sales'])}円"
        f"（予算達成率{format_rate(store_totals['budget_rate'])}）、"
        f"{compare_type_label}比{format_diff_text(store_totals['diff_amount'])}"
        f"（{format_signed_rate(store_totals['diff_rate'])}）でした。"
    ]

    decreases = [r for r in product_rows if r["sales_diff"] < 0]
    increases = [r for r in product_rows if r["sales_diff"] > 0]

    if decreases:
        top_dec = min(decreases, key=lambda r: (r["sales_diff"], r["sku"]))
        summary_lines.append(
            f"減少額が最も大きかった{top_dec['name']}（SKU：{top_dec['sku']}）は、"
            f"販売数が{format_number(top_dec['compare_units'])}個から{format_number(top_dec['current_units'])}個に減少し、"
            f"売上は{format_number(abs(top_dec['sales_diff']))}円減少しました。"
        )

    if increases:
        top_inc = max(increases, key=lambda r: (r["sales_diff"], r["sku"]))
        summary_lines.append(
            f"増加額が最も大きかった{top_inc['name']}（SKU：{top_inc['sku']}）は、"
            f"販売数が{format_number(top_inc['compare_units'])}個から{format_number(top_inc['current_units'])}個に増加し、"
            f"売上は{format_number(top_inc['sales_diff'])}円増加しました。"
        )

    if not decreases and not increases:
        summary_lines.append("商品別売上の増減はありませんでした。")

    return {
        "meta": {
            "period_type": period_type,
            "period_key": period["key"],
            "period_label": current_meta["label"],
            "start_date": period["start_date"],
            "end_date": period["end_date"],
            "compare_key": compare_key,
            "compare_label": compare_meta["label"],
            "compare_type_label": compare_type_label,
            "mall_id": mall["id"],
            "mall_name": mall["name"],
            "store_id": store_id,
            "target_name": target_name,
        },
        "summary": {
            "lines": summary_lines,
            "total_sales": store_totals["sales"],
            "budget": store_totals["budget"],
            "budget_rate": store_totals["budget_rate"],
            "compare_sales": store_totals["compare_sales"],
            "diff_amount": store_totals["diff_amount"],
            "diff_rate": store_totals["diff_rate"],
        },
        "store_rows": store_rows,
        "store_totals": store_totals,
        "product_rows": product_rows,
        "product_totals": product_totals,
        "ad_rows": ad_rows,
        "ad_totals": ad_totals,
    }


def sort_product_rows(rows: List[Dict[str, Any]], sort_key: str, ascending: bool) -> List[Dict[str, Any]]:
    return sorted(
        rows,
        key=lambda r: (r[sort_key], r["sku"]),
        reverse=not ascending,
    )


def format_missing_date_ranges(dates: List[dt.date]) -> str:
    """連続する不足日を期間（M/D～M/D）にまとめ、飛び石は読点区切りで返す。"""
    unique = sorted(set(dates))
    if not unique:
        return ""
    ranges: List[Tuple[dt.date, dt.date]] = []
    start = prev = unique[0]
    for d in unique[1:]:
        if d == prev + dt.timedelta(days=1):
            prev = d
        else:
            ranges.append((start, prev))
            start = prev = d
    ranges.append((start, prev))

    parts: List[str] = []
    for s, e in ranges:
        if s == e:
            parts.append(f"{s.month}/{s.day}")
        else:
            parts.append(f"{s.month}/{s.day}～{e.month}/{e.day}")
    return "、".join(parts)
