"""
販促レポートナビ - 楽天市場 週次・月次集計エンジン

3種類のCSV（アクセス・売上、RPP、RPP_EXP）から週次・月次レポートを集計し、
22期予算参照、不足アラート・重複チェック、定型文要約を生成します。
生成AIは一切使用しません。
"""

from __future__ import annotations

import calendar
import datetime as dt
from typing import Any, Dict, List, Optional, Tuple

from rakuten_parsers import RAKUTEN_CSV_LABELS
from ys_report_engine import fmt_date_ja, fmt_num, fmt_pct, fmt_yen, generate_month_weeks, get_month_range


# 22期の楽天売上予算（2026-10 ～ 2027-09）
# 翌期の同じ月に22期予算を自動流用しない
RAKUTEN_FY22_BUDGETS: Dict[Tuple[int, int], float] = {
    (2026, 10): 36011688,
    (2026, 11): 31535490,
    (2026, 12): 34046122,
    (2027, 1): 33472177,
    (2027, 2): 31293960,
    (2027, 3): 36801138,
    (2027, 4): 40261467,
    (2027, 5): 35604689,
    (2027, 6): 39144883,
    (2027, 7): 56226680,
    (2027, 8): 50768303,
    (2027, 9): 33683403,
}

REQUIRED_TYPES = ["access_sales", "rpp", "rpp_exp"]


def _fmt_range_short(s: dt.date, e: dt.date) -> str:
    if s.year == e.year and s.month == e.month:
        return f"{s.month}月{s.day}日～{e.day}日"
    return f"{s.month}月{s.day}日～{e.month}月{e.day}日"


def _safe_div(a: Optional[float], b: Optional[float]) -> Optional[float]:
    if a is None or b is None or b == 0:
        return None
    return a / b


def _get_yoy_month_range(year: int, month: int) -> Tuple[dt.date, dt.date]:
    yoy_year = year - 1
    last_day = calendar.monthrange(yoy_year, month)[1]
    return (dt.date(yoy_year, month, 1), dt.date(yoy_year, month, last_day))


def _aggregate_period_from_store(
    csv_store: Dict[Tuple[str, dt.date, dt.date], Dict[str, Any]],
    period_tuple: Tuple[dt.date, dt.date],
) -> Dict[str, Any]:
    """完全一致する期間キー (s, e) の3種CSVを取得・集計する。"""
    s, e = period_tuple
    acc = csv_store.get(("access_sales", s, e))
    rpp = csv_store.get(("rpp", s, e))
    exp = csv_store.get(("rpp_exp", s, e))

    sales = acc["totals"]["sales"] if acc else None
    orders = acc["totals"]["orders"] if acc else None
    units = acc["totals"]["units"] if acc else None

    rpp_spend = rpp["totals"]["spend"] if rpp else None
    rpp_sales = rpp["totals"]["ad_sales"] if rpp else None
    exp_spend = exp["totals"]["spend"] if exp else None
    exp_sales = exp["totals"]["ad_sales"] if exp else None

    if rpp_spend is not None and exp_spend is not None:
        ad_spend = rpp_spend + exp_spend
        ad_sales = rpp_sales + exp_sales
    else:
        ad_spend = None
        ad_sales = None

    return {
        "has_access": acc is not None,
        "has_rpp": rpp is not None,
        "has_rpp_exp": exp is not None,
        "access_doc": acc,
        "rpp_doc": rpp,
        "exp_doc": exp,
        "sales": sales,
        "orders": orders,
        "units": units,
        "rpp_spend": rpp_spend,
        "rpp_sales": rpp_sales,
        "exp_spend": exp_spend,
        "exp_sales": exp_sales,
        "ad_spend": ad_spend,
        "ad_sales": ad_sales,
    }


def _merge_product_items(docs: List[Optional[Dict[str, Any]]]) -> Dict[str, Dict[str, Any]]:
    """複数期間（例：月累計の各週）のアクセス・売上CSVの集約済み商品を合算する。"""
    merged: Dict[str, Dict[str, Any]] = {}
    for doc in docs:
        if not doc:
            continue
        for bcode, item in doc["items"].items():
            entry = merged.setdefault(
                bcode,
                {"base_code": bcode, "name": item["name"], "raw_codes": set(), "sales": 0.0, "orders": 0.0, "units": 0.0},
            )
            if not entry["name"] and item["name"]:
                entry["name"] = item["name"]
            entry["raw_codes"].update(item["raw_codes"])
            entry["sales"] += item["sales"]
            entry["orders"] += item["orders"]
            entry["units"] += item["units"]
    return merged


def build_rakuten_report(
    csv_store: Dict[Tuple[str, dt.date, dt.date], Dict[str, Any]],
    period_type: str,
    period_info: Dict[str, Any],
) -> Dict[str, Any]:
    start_date: dt.date = period_info["start_date"]
    end_date: dt.date = period_info["end_date"]
    prev_start: dt.date = period_info["prev_start"]
    prev_end: dt.date = period_info["prev_end"]
    ym = (start_date.year, start_date.month)

    month_budget = RAKUTEN_FY22_BUDGETS.get(ym)
    alerts: List[Dict[str, str]] = []
    overlap_warnings: List[str] = []

    cur_tuple = (start_date, end_date)
    prev_tuple = (prev_start, prev_end)

    cur_agg = _aggregate_period_from_store(csv_store, cur_tuple)
    prev_agg = _aggregate_period_from_store(csv_store, prev_tuple)

    # 不足チェック：当期
    cur_label = _fmt_range_short(start_date, end_date)
    prev_label = _fmt_range_short(prev_start, prev_end)
    compare_label = "前週" if period_type == "weekly" else "前月"

    def _add_missing_alerts(agg: Dict[str, Any], p_label: str, scope_name: str) -> None:
        if not agg["has_access"]:
            doc_lbl = RAKUTEN_CSV_LABELS["access_sales"]
            alerts.append(
                {
                    "store": "楽天（全店）",
                    "period": p_label,
                    "doc_type": doc_lbl,
                    "csv_type": doc_lbl,
                    "impact": f"{scope_name}の店舗売上・注文数・商品分析",
                    "action": f"{p_label}の{doc_lbl}CSVを取り込んでください",
                    "message": f"{p_label}の{doc_lbl}が未登録です。{scope_name}の店舗売上・注文数・商品分析を算出できません。",
                }
            )
        for ad_key in ("rpp", "rpp_exp"):
            has_key = "has_rpp" if ad_key == "rpp" else "has_rpp_exp"
            if not agg[has_key]:
                doc_lbl = RAKUTEN_CSV_LABELS[ad_key]
                alerts.append(
                    {
                        "store": "楽天（全店）",
                        "period": p_label,
                        "doc_type": doc_lbl,
                        "csv_type": doc_lbl,
                        "impact": f"{scope_name}の広告費合計・広告経由売上・ROAS",
                        "action": f"{p_label}の{doc_lbl}CSVを取り込んでください",
                        "message": f"{p_label}の{doc_lbl}が未登録です。{scope_name}の広告費合計・広告経由売上・ROASを算出できません。",
                    }
                )

    _add_missing_alerts(cur_agg, cur_label, "当期")
    _add_missing_alerts(prev_agg, prev_label, compare_label)

    # 週次の月累計 / 月次の前年同月チェック
    yoy_agg: Optional[Dict[str, Any]] = None
    if period_type == "weekly":
        all_weeks = generate_month_weeks(start_date.year, start_date.month)
        mtd_weeks = [w for w in all_weeks if w["end_date"] <= end_date]

        # 重複期間チェック：月累計範囲(月初～end_date)と部分重複し、かつ標準週境界と一致しないCSVがあれば警告
        mtd_start = dt.date(start_date.year, start_date.month, 1)
        expected_week_tuples = {(w["start_date"], w["end_date"]) for w in mtd_weeks}
        for (ctype, cs, ce) in csv_store.keys():
            if cs <= end_date and ce >= mtd_start and (cs, ce) not in expected_week_tuples:
                overlap_warnings.append(
                    f"月累計期間（{mtd_start.month}/{mtd_start.day}～{end_date.month}/{end_date.day}）と一部重複する期間"
                    f"（{cs.strftime('%Y/%m/%d')}～{ce.strftime('%Y/%m/%d')}）の{RAKUTEN_CSV_LABELS.get(ctype, ctype)}が取り込まれています。"
                    "月累計には週単位のCSVのみを使用します。"
                )

        mtd_sales = mtd_orders = mtd_units = 0.0
        mtd_ad_spend = mtd_ad_sales = 0.0
        mtd_sales_ok = True
        mtd_ads_ok = True
        mtd_access_docs = []

        for w in mtd_weeks:
            wt = (w["start_date"], w["end_date"])
            w_agg = _aggregate_period_from_store(csv_store, wt)
            w_lbl = _fmt_range_short(w["start_date"], w["end_date"])
            if w_agg["has_access"]:
                mtd_sales += w_agg["sales"]
                mtd_orders += w_agg["orders"]
                mtd_units += w_agg["units"]
                mtd_access_docs.append(w_agg["access_doc"])
            else:
                mtd_sales_ok = False
                if wt != cur_tuple:
                    doc_lbl = RAKUTEN_CSV_LABELS["access_sales"]
                    alerts.append(
                        {
                            "store": "楽天（全店）",
                            "period": w_lbl,
                            "doc_type": doc_lbl,
                            "csv_type": doc_lbl,
                            "impact": "月累計の店舗売上・月進捗",
                            "action": f"{w_lbl}の{doc_lbl}CSVを取り込んでください",
                            "message": f"{w_lbl}の{doc_lbl}が未登録です。月累計の店舗売上・月進捗を算出できません。",
                        }
                    )
            if w_agg["ad_spend"] is not None:
                mtd_ad_spend += w_agg["ad_spend"]
                mtd_ad_sales += w_agg["ad_sales"]
            else:
                mtd_ads_ok = False
                if wt != cur_tuple:
                    for ad_key in ("rpp", "rpp_exp"):
                        has_key = "has_rpp" if ad_key == "rpp" else "has_rpp_exp"
                        if not w_agg[has_key]:
                            doc_lbl = RAKUTEN_CSV_LABELS[ad_key]
                            alerts.append(
                                {
                                    "store": "楽天（全店）",
                                    "period": w_lbl,
                                    "doc_type": doc_lbl,
                                    "csv_type": doc_lbl,
                                    "impact": "月累計の広告費合計・広告経由売上・ROAS",
                                    "action": f"{w_lbl}の{doc_lbl}CSVを取り込んでください",
                                    "message": f"{w_lbl}の{doc_lbl}が未登録です。月累計の広告費合計・広告経由売上・ROASを算出できません。",
                                }
                            )

        sales_mtd = mtd_sales if mtd_sales_ok else None
        ad_spend_mtd = mtd_ad_spend if mtd_ads_ok else None
        ad_sales_mtd = mtd_ad_sales if mtd_ads_ok else None
    else:
        yoy_tuple = _get_yoy_month_range(start_date.year, start_date.month)
        yoy_agg = _aggregate_period_from_store(csv_store, yoy_tuple)
        yoy_label = f"{yoy_tuple[0].year}年{yoy_tuple[0].month}月"
        _add_missing_alerts(yoy_agg, yoy_label, "前年同月")

        sales_mtd = cur_agg["sales"]
        ad_spend_mtd = cur_agg["ad_spend"]
        ad_sales_mtd = cur_agg["ad_sales"]

    # 商品ランキング・増減商品（アクセス・売上CSVから集約済み商品を使用）
    cur_items = cur_agg["access_doc"]["items"] if cur_agg["has_access"] else {}
    prev_items = prev_agg["access_doc"]["items"] if prev_agg["has_access"] else {}

    all_codes = sorted(set(cur_items.keys()) | set(prev_items.keys()))
    products: List[Dict[str, Any]] = []
    for bcode in all_codes:
        ci = cur_items.get(bcode)
        pi = prev_items.get(bcode)
        name = (ci["name"] if ci and ci["name"] else (pi["name"] if pi else ""))
        c_sales = ci["sales"] if ci else (0.0 if cur_agg["has_access"] else None)
        c_units = ci["units"] if ci else (0.0 if cur_agg["has_access"] else None)
        p_sales = pi["sales"] if pi else (0.0 if prev_agg["has_access"] else None)
        p_units = pi["units"] if pi else (0.0 if prev_agg["has_access"] else None)

        if c_sales is not None and p_sales is not None:
            diff_amount: Optional[float] = c_sales - p_sales
            diff_rate: Optional[float] = None if p_sales == 0 else (diff_amount / p_sales)
        else:
            diff_amount = None
            diff_rate = None

        raw_codes = set()
        if ci:
            raw_codes.update(ci["raw_codes"])
        if pi:
            raw_codes.update(pi["raw_codes"])

        products.append(
            {
                "base_code": bcode,
                "name": name,
                "current_sales": c_sales,
                "current_units": c_units,
                "prev_sales": p_sales,
                "prev_units": p_units,
                "diff_amount": diff_amount,
                "diff_rate": diff_rate,
                "raw_codes": sorted(raw_codes),
                "store_breakdown": {},
            }
        )

    top10_products = sorted(
        [p for p in products if (p["current_sales"] or 0) > 0 or cur_agg["has_access"]],
        key=lambda p: (p["current_sales"] if p["current_sales"] is not None else -1.0, p["base_code"]),
        reverse=True,
    )[:10]

    mover_products: List[Dict[str, Any]] = []
    if cur_agg["has_access"] and prev_agg["has_access"]:
        inc_list = sorted([p for p in products if (p["diff_amount"] or 0) > 0], key=lambda p: p["diff_amount"], reverse=True)[:5]
        dec_list = sorted([p for p in products if (p["diff_amount"] or 0) < 0], key=lambda p: p["diff_amount"])[:5]
        for p in inc_list:
            mover_products.append({**p, "direction": "増加"})
        for p in dec_list:
            mover_products.append({**p, "direction": "減少"})

    roas_cur = _safe_div(cur_agg["ad_sales"], cur_agg["ad_spend"])
    roas_prev = _safe_div(prev_agg["ad_sales"], prev_agg["ad_spend"])
    ad_rate_cur = _safe_div(cur_agg["ad_spend"], cur_agg["sales"])
    ad_rate_prev = _safe_div(prev_agg["ad_spend"], prev_agg["sales"])
    aov_cur = _safe_div(cur_agg["sales"], cur_agg["orders"])
    aov_prev = _safe_div(prev_agg["sales"], prev_agg["orders"])

    # 定型文による実績要約（生成AI不使用）
    facts_lines: List[str] = []
    if cur_agg["has_access"]:
        sales_diff = None if prev_agg["sales"] is None else (cur_agg["sales"] - prev_agg["sales"])
        sales_rate = _safe_div(sales_diff, prev_agg["sales"])
        budget_rate = _safe_div(sales_mtd if period_type == "weekly" else cur_agg["sales"], month_budget)
        diff_str = (
            "比較データなし"
            if sales_diff is None
            else f"{compare_label}比{fmt_yen(abs(sales_diff))}{'増' if sales_diff >= 0 else '減'}（{fmt_pct(sales_rate, signed=True)}）"
        )
        facts_lines.append(
            f"楽天市場の店舗売上は{fmt_yen(cur_agg['sales'])}（注文数{fmt_num(cur_agg['orders'])}件、販売個数{fmt_num(cur_agg['units'])}個、客単価{fmt_yen(aov_cur)}、{diff_str}、月予算進捗率{fmt_pct(budget_rate)}）でした。"
        )
    else:
        facts_lines.append("当期のアクセス・売上CSVが未登録のため、店舗売上・商品実績は集計できません。")

    if cur_agg["ad_spend"] is not None:
        facts_lines.append(
            f"広告費合計{fmt_yen(cur_agg['ad_spend'])}、内訳はRPP {fmt_yen(cur_agg['rpp_spend'])}、RPP_EXP {fmt_yen(cur_agg['exp_spend'])}です。"
            f"広告経由売上合計は{fmt_yen(cur_agg['ad_sales'])}（ROAS {fmt_pct(roas_cur)}、広告費率 {fmt_pct(ad_rate_cur)}）でした。"
        )
    else:
        facts_lines.append("当期の広告CSV（RPP・RPP_EXP）が不足しているため、広告費合計・広告経由売上は算出できません。")

    if mover_products:
        top_dec = next((m for m in mover_products if m["direction"] == "減少"), None)
        top_inc = next((m for m in mover_products if m["direction"] == "増加"), None)
        if top_dec:
            facts_lines.append(
                f"減少額が最も大きかった{top_dec['name']}（管理番号：{top_dec['base_code']}）は、"
                f"販売数が{fmt_num(top_dec['prev_units'])}個から{fmt_num(top_dec['current_units'])}個に減少し、"
                f"売上は{fmt_yen(abs(top_dec['diff_amount']))}減少しました。"
            )
        if top_inc:
            facts_lines.append(
                f"増加額が最も大きかった{top_inc['name']}（管理番号：{top_inc['base_code']}）は、"
                f"販売数が{fmt_num(top_inc['prev_units'])}個から{fmt_num(top_inc['current_units'])}個に増加し、"
                f"売上は{fmt_yen(top_inc['diff_amount'])}増加しました。"
            )

    ad_breakdown_rows = [
        {
            "channel": "RPP",
            "spend": cur_agg["rpp_spend"],
            "ad_sales": cur_agg["rpp_sales"],
            "roas": _safe_div(cur_agg["rpp_sales"], cur_agg["rpp_spend"]),
            "prev_roas": _safe_div(prev_agg["rpp_sales"], prev_agg["rpp_spend"]),
        },
        {
            "channel": "RPP_EXP",
            "spend": cur_agg["exp_spend"],
            "ad_sales": cur_agg["exp_sales"],
            "roas": _safe_div(cur_agg["exp_sales"], cur_agg["exp_spend"]),
            "prev_roas": _safe_div(prev_agg["exp_sales"], prev_agg["exp_spend"]),
        },
    ]

    is_exportable = (len(alerts) == 0)

    return {
        "meta": {
            "period_type": period_type,
            "period_key": period_info["key"],
            "period_label": period_info["label"],
            "start_date": start_date,
            "end_date": end_date,
            "prev_start": prev_start,
            "prev_end": prev_end,
            "compare_label": compare_label,
            "store_id": "rakuten",
            "store_display": "楽天",
            "mall_name": "楽天",
        },
        "kpi": {
            "sales_current": cur_agg["sales"],
            "sales_prev": prev_agg["sales"],
            "sales_yoy": yoy_agg["sales"] if yoy_agg else None,
            "sales_mtd": sales_mtd,
            "orders_current": cur_agg["orders"],
            "orders_prev": prev_agg["orders"],
            "units_current": cur_agg["units"],
            "aov_current": aov_cur,
            "aov_prev": aov_prev,
            "month_budget": month_budget,
            "ad_spend_current": cur_agg["ad_spend"],
            "ad_spend_prev": prev_agg["ad_spend"],
            "ad_spend_mtd": ad_spend_mtd,
            "ad_sales_current": cur_agg["ad_sales"],
            "ad_sales_prev": prev_agg["ad_sales"],
            "ad_sales_mtd": ad_sales_mtd,
            "roas_current": roas_cur,
            "roas_prev": roas_prev,
            "ad_rate_current": ad_rate_cur,
            "ad_rate_prev": ad_rate_prev,
        },
        "cur_agg": cur_agg,
        "ad_breakdown_rows": ad_breakdown_rows,
        "products": products,
        "top10_products": top10_products,
        "mover_products": mover_products,
        "alerts": alerts,
        "overlap_warnings": overlap_warnings,
        "is_exportable": is_exportable,
        "auto_summary_lines": facts_lines,
        "auto_summary_text": "\n".join(facts_lines),
    }
