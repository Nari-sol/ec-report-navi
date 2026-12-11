"""
販促レポートナビ - ヤフオク（併売1～5・競り1,3,4）週次・月次集計エンジン

月次売上管理・商品別管理・広告管理から、8区分合計および「全体→併売／競り→各店舗」内訳、
商品番号全文での横断合算、PR広告KPI、必須データ不足判定、定型文要約を生成します。
生成AIは一切使用しません。
"""

from __future__ import annotations

import datetime as dt
from typing import Any, Dict, List, Optional, Tuple

from amazon_report_engine import generate_amazon_month_weeks
from report_engine import format_missing_date_ranges
from yahoo_auction_parsers import (
    HEIBAI_STORES,
    SERI_STORES,
    YAHOO_AUCTION_FILE_LABELS,
    YAHOO_AUCTION_STORES,
)
from ys_report_engine import fmt_date_ja, fmt_num, fmt_pct, fmt_yen


def _safe_div(a: Optional[float], b: Optional[float]) -> Optional[float]:
    if a is None or b is None or b == 0:
        return None
    return a / b


def _iter_dates(start: dt.date, end: dt.date) -> List[dt.date]:
    days = (end - start).days + 1
    return [start + dt.timedelta(days=i) for i in range(max(0, days))]


def _fmt_range(s: dt.date, e: dt.date) -> str:
    if s.month == e.month:
        return f"{s.month}月{s.day}日～{e.day}日"
    return f"{s.month}月{s.day}日～{e.month}月{e.day}日"


def build_ya_report(
    ya_data: Dict[str, Any],
    period_type: str,
    period_info: Dict[str, Any],
) -> Dict[str, Any]:
    start_date: dt.date = period_info["start_date"]
    end_date: dt.date = period_info["end_date"]
    prev_start: dt.date = period_info["prev_start"]
    prev_end: dt.date = period_info["prev_end"]
    ym = (end_date.year, end_date.month) if period_type == "weekly" else (start_date.year, start_date.month)

    sales_by_store = ya_data.get("sales_by_store", {})
    formal_budgets = ya_data.get("formal_budgets", {})
    ref_budgets = ya_data.get("ref_budgets", {})
    prod_mgmt = ya_data.get("product_mgmt", {})
    ad_total_daily = ya_data.get("ad_total_daily", {})
    ad_store_daily = ya_data.get("ad_store_daily", {})

    alerts: List[Dict[str, str]] = []
    compare_label = "前週" if period_type == "weekly" else "前月"

    month_budget = formal_budgets.get(ym)
    ref_b = ref_budgets.get(ym, {"heibai": 0.0, "seri": 0.0})

    sales_mgmt_filenames = ya_data.get("sales_mgmt_filenames", [])
    ad_mgmt_filenames = ya_data.get("ad_mgmt_filenames", [])
    prod_mgmt_filenames = ya_data.get("product_mgmt_filenames", [])

    # 1. 店舗売上管理チェック＆集計（8区分すべて）
    def _agg_sales_range(s: dt.date, e: dt.date) -> Tuple[bool, Dict[str, Any]]:
        dates = _iter_dates(s, e)
        all_ok = True
        per_store: Dict[str, Dict[str, Any]] = {}

        for st_name in YAHOO_AUCTION_STORES:
            st_daily = sales_by_store.get(st_name, {})
            missing = [d for d in dates if d not in st_daily]
            if missing:
                all_ok = False
                per_store[st_name] = {"ok": False, "sales": None, "orders": None, "missing": missing}
            else:
                per_store[st_name] = {
                    "ok": True,
                    "sales": sum(st_daily[d]["sales"] for d in dates),
                    "orders": sum(st_daily[d]["orders"] for d in dates),
                    "missing": [],
                }

        heibai_ok = all(per_store[st]["ok"] for st in HEIBAI_STORES)
        seri_ok = all(per_store[st]["ok"] for st in SERI_STORES)
        heibai_sales = sum(per_store[st]["sales"] for st in HEIBAI_STORES) if heibai_ok else None
        heibai_orders = sum(per_store[st]["orders"] for st in HEIBAI_STORES) if heibai_ok else None
        seri_sales = sum(per_store[st]["sales"] for st in SERI_STORES) if seri_ok else None
        seri_orders = sum(per_store[st]["orders"] for st in SERI_STORES) if seri_ok else None

        total_sales = (heibai_sales + seri_sales) if all_ok else None
        total_orders = (heibai_orders + seri_orders) if all_ok else None

        return (
            all_ok,
            {
                "sales": total_sales,
                "orders": total_orders,
                "heibai_sales": heibai_sales,
                "heibai_orders": heibai_orders,
                "seri_sales": seri_sales,
                "seri_orders": seri_orders,
                "per_store": per_store,
            },
        )

    cur_sales_ok, cur_sales = _agg_sales_range(start_date, end_date)
    prev_sales_ok, prev_sales = _agg_sales_range(prev_start, prev_end)

    if period_type == "weekly":
        mtd_start = period_info["mtd_start"]
        mtd_end = period_info["mtd_end"]
        mtd_sales_ok, mtd_sales = _agg_sales_range(mtd_start, mtd_end)
    else:
        mtd_sales_ok, mtd_sales = cur_sales_ok, cur_sales

    if not sales_mgmt_filenames and not any(sales_by_store.get(st) for st in YAHOO_AUCTION_STORES):
        alerts.append(
            {
                "mall": "ヤフオク",
                "store": "全8区分",
                "period": period_info["label"],
                "doc_type": YAHOO_AUCTION_FILE_LABELS["sales_mgmt"],
                "impact": "店舗売上・注文数（ファイル未取込）",
                "action": "月次売上管理ブックを取り込んでください",
            }
        )
    else:
        sales_doc_lbl = (
            f"{YAHOO_AUCTION_FILE_LABELS['sales_mgmt']}（{', '.join(sales_mgmt_filenames)}）"
            if sales_mgmt_filenames
            else YAHOO_AUCTION_FILE_LABELS["sales_mgmt"]
        )
        for st_name in YAHOO_AUCTION_STORES:
            all_miss: List[dt.date] = []
            all_miss.extend(cur_sales["per_store"][st_name]["missing"])
            all_miss.extend(prev_sales["per_store"][st_name]["missing"])
            if period_type == "weekly":
                all_miss.extend(mtd_sales["per_store"][st_name]["missing"])
            if all_miss:
                miss_range = format_missing_date_ranges(all_miss)
                alerts.append(
                    {
                        "mall": "ヤフオク",
                        "store": st_name,
                        "period": miss_range,
                        "doc_type": sales_doc_lbl,
                        "impact": f"店舗売上・注文数（{miss_range}未入力）",
                        "action": f"「{st_name}」シートに {miss_range} の実績を入力（または該当月の月次売上管理を取り込み）してください",
                    }
                )

    # 2. PR広告集計（「結果」シートを全体正とし、「店舗別日次」を内訳とする）
    missing_ad_dates: List[dt.date] = []

    def _agg_ad_range(s: dt.date, e: dt.date) -> Tuple[bool, Dict[str, Any]]:
        dates = _iter_dates(s, e)
        if not ad_total_daily:
            return (False, {"ad_spend": None, "ad_sales": None, "per_store": {}, "heibai_spend": 0.0, "heibai_sales": 0.0, "seri_spend": 0.0, "seri_sales": 0.0})

        missing_ad = [d for d in dates if d not in ad_total_daily]
        if missing_ad:
            missing_ad_dates.extend(missing_ad)
            return (False, {"ad_spend": None, "ad_sales": None, "per_store": {}, "heibai_spend": 0.0, "heibai_sales": 0.0, "seri_spend": 0.0, "seri_sales": 0.0})

        total_spend = sum(ad_total_daily[d]["ad_spend"] for d in dates)
        total_sales = sum(ad_total_daily[d]["ad_sales"] for d in dates)

        per_store_ad: Dict[str, Dict[str, float]] = {}
        for st_name in YAHOO_AUCTION_STORES:
            st_d = ad_store_daily.get(st_name, {})
            per_store_ad[st_name] = {
                "ad_spend": sum(st_d.get(d, {}).get("ad_spend", 0.0) for d in dates),
                "ad_sales": sum(st_d.get(d, {}).get("ad_sales", 0.0) for d in dates),
            }

        heibai_sp = sum(per_store_ad[st]["ad_spend"] for st in HEIBAI_STORES)
        heibai_sa = sum(per_store_ad[st]["ad_sales"] for st in HEIBAI_STORES)
        seri_sp = sum(per_store_ad[st]["ad_spend"] for st in SERI_STORES)
        seri_sa = sum(per_store_ad[st]["ad_sales"] for st in SERI_STORES)

        return (
            True,
            {
                "ad_spend": total_spend,
                "ad_sales": total_sales,
                "per_store": per_store_ad,
                "heibai_spend": heibai_sp,
                "heibai_sales": heibai_sa,
                "seri_spend": seri_sp,
                "seri_sales": seri_sa,
            },
        )

    cur_ad_ok, cur_ad = _agg_ad_range(start_date, end_date)
    prev_ad_ok, prev_ad = _agg_ad_range(prev_start, prev_end)
    if period_type == "weekly":
        mtd_ad_ok, mtd_ad = _agg_ad_range(period_info["mtd_start"], period_info["mtd_end"])
    else:
        mtd_ad_ok, mtd_ad = cur_ad_ok, cur_ad

    if not ad_total_daily:
        alerts.append(
            {
                "mall": "ヤフオク",
                "store": "全体",
                "period": period_info["label"],
                "doc_type": YAHOO_AUCTION_FILE_LABELS["ad_mgmt"],
                "impact": "広告費・広告経由売上・ROAS（ファイル未取込）",
                "action": "広告管理ブックを取り込んでください",
            }
        )
    elif missing_ad_dates:
        miss_ad_range = format_missing_date_ranges(missing_ad_dates)
        ad_doc_lbl = (
            f"{YAHOO_AUCTION_FILE_LABELS['ad_mgmt']}（{', '.join(ad_mgmt_filenames)}）"
            if ad_mgmt_filenames
            else YAHOO_AUCTION_FILE_LABELS["ad_mgmt"]
        )
        alerts.append(
            {
                "mall": "ヤフオク",
                "store": "全体",
                "period": miss_ad_range,
                "doc_type": ad_doc_lbl,
                "impact": f"広告費・広告経由売上・ROAS（{miss_ad_range}未登録）",
                "action": f"「結果」シートに {miss_ad_range} の実績を入力（または該当月の広告管理を取り込み）してください",
            }
        )

    # 3. 商品別管理（商品番号全文で8区分横断合算。未掲載=0、未取得=出力停止）
    w_recs_map = prod_mgmt.get("weekly_by_store_period", {})
    w_conf = prod_mgmt.get("weekly_confirmed", set())
    m_recs_map = prod_mgmt.get("monthly_by_store_ym", {})
    m_conf = prod_mgmt.get("monthly_confirmed", set())

    cur_prod_ok = True
    prev_prod_ok = True
    cur_recs_by_store: Dict[str, List[Dict[str, Any]]] = {}
    prev_recs_by_store: Dict[str, List[Dict[str, Any]]] = {}
    prod_doc_lbl = (
        f"{YAHOO_AUCTION_FILE_LABELS['product_mgmt']}（{', '.join(prod_mgmt_filenames)}）"
        if prod_mgmt_filenames
        else YAHOO_AUCTION_FILE_LABELS["product_mgmt"]
    )
    has_any_prod = bool(prod_mgmt_filenames) or bool(w_conf) or bool(m_conf)

    if period_type == "weekly":
        if not has_any_prod:
            cur_prod_ok = False
            prev_prod_ok = False
            alerts.append(
                {
                    "mall": "ヤフオク",
                    "store": "全8区分",
                    "period": period_info["label"],
                    "doc_type": YAHOO_AUCTION_FILE_LABELS["product_mgmt"],
                    "impact": "当週・前週の商品ランキング・商品分析",
                    "action": "商品別管理ブックを取り込んでください",
                }
            )
        else:
            for st_name in YAHOO_AUCTION_STORES:
                if (st_name, start_date, end_date) in w_conf:
                    cur_recs_by_store[st_name] = w_recs_map.get((st_name, start_date, end_date), [])
                else:
                    cur_prod_ok = False
                    p_str = _fmt_range(start_date, end_date)
                    alerts.append(
                        {
                            "mall": "ヤフオク",
                            "store": st_name,
                            "period": p_str,
                            "doc_type": prod_doc_lbl,
                            "impact": "当週の商品ランキング・商品分析",
                            "action": f"「当月週次」シートで {st_name}（{p_str}）の期間確認または該当月の商品別管理を取り込んでください",
                        }
                    )
                if (st_name, prev_start, prev_end) in w_conf:
                    prev_recs_by_store[st_name] = w_recs_map.get((st_name, prev_start, prev_end), [])
                else:
                    prev_prod_ok = False
                    p_str = _fmt_range(prev_start, prev_end)
                    alerts.append(
                        {
                            "mall": "ヤフオク",
                            "store": st_name,
                            "period": p_str,
                            "doc_type": prod_doc_lbl,
                            "impact": "前週の商品別増減",
                            "action": f"「当月週次」シートで {st_name}（{p_str}）の期間確認または該当月の商品別管理を取り込んでください",
                        }
                    )
    else:
        c_ym = (start_date.year, start_date.month)
        p_ym = (prev_start.year, prev_start.month)
        if not has_any_prod:
            cur_prod_ok = False
            prev_prod_ok = False
            alerts.append(
                {
                    "mall": "ヤフオク",
                    "store": "全8区分",
                    "period": period_info["label"],
                    "doc_type": YAHOO_AUCTION_FILE_LABELS["product_mgmt"],
                    "impact": "当月・前月の商品ランキング・商品分析",
                    "action": "商品別管理ブックを取り込んでください",
                }
            )
        else:
            for st_name in YAHOO_AUCTION_STORES:
                if (st_name, c_ym[0], c_ym[1]) in m_conf:
                    cur_recs_by_store[st_name] = m_recs_map.get((st_name, c_ym[0], c_ym[1]), [])
                else:
                    cur_prod_ok = False
                    p_str = f"{c_ym[0]}年{c_ym[1]}月"
                    alerts.append(
                        {
                            "mall": "ヤフオク",
                            "store": st_name,
                            "period": p_str,
                            "doc_type": prod_doc_lbl,
                            "impact": "当月の月間商品TOP10・商品分析",
                            "action": f"「当月月次」シートで {st_name}（{p_str}）の期間確認または該当月の商品別管理を取り込んでください",
                        }
                    )
                if (st_name, p_ym[0], p_ym[1]) in m_conf:
                    prev_recs_by_store[st_name] = m_recs_map.get((st_name, p_ym[0], p_ym[1]), [])
                else:
                    prev_prod_ok = False
                    p_str = f"{p_ym[0]}年{p_ym[1]}月"
                    alerts.append(
                        {
                            "mall": "ヤフオク",
                            "store": st_name,
                            "period": p_str,
                            "doc_type": prod_doc_lbl,
                            "impact": "前月の商品別増減",
                            "action": f"「当月月次」シートで {st_name}（{p_str}）の期間確認または該当月の商品別管理を取り込んでください",
                        }
                    )

    # 商品番号全文で集約（取得済み期間で未掲載の商品は0として扱う）
    prod_agg: Dict[str, Dict[str, Any]] = {}
    if cur_prod_ok:
        for st_name, recs in cur_recs_by_store.items():
            for r in recs:
                code = r["code"]
                entry = prod_agg.setdefault(
                    code,
                    {
                        "base_code": code,
                        "name": r["name"],
                        "current_sales": 0.0,
                        "current_units": 0.0,
                        "prev_sales": 0.0,
                        "prev_units": 0.0,
                        "store_breakdown": {},
                    },
                )
                if not entry["name"] and r["name"]:
                    entry["name"] = r["name"]
                entry["current_sales"] += r["sales"]
                entry["current_units"] += r["units"]
                sb = entry["store_breakdown"].setdefault(
                    st_name, {"current_sales": 0.0, "current_units": 0.0, "prev_sales": 0.0, "prev_units": 0.0}
                )
                sb["current_sales"] += r["sales"]
                sb["current_units"] += r["units"]

    if prev_prod_ok:
        for st_name, recs in prev_recs_by_store.items():
            for r in recs:
                code = r["code"]
                entry = prod_agg.setdefault(
                    code,
                    {
                        "base_code": code,
                        "name": r["name"],
                        "current_sales": 0.0,
                        "current_units": 0.0,
                        "prev_sales": 0.0,
                        "prev_units": 0.0,
                        "store_breakdown": {},
                    },
                )
                if not entry["name"] and r["name"]:
                    entry["name"] = r["name"]
                entry["prev_sales"] += r["sales"]
                entry["prev_units"] += r["units"]
                sb = entry["store_breakdown"].setdefault(
                    st_name, {"current_sales": 0.0, "current_units": 0.0, "prev_sales": 0.0, "prev_units": 0.0}
                )
                sb["prev_sales"] += r["sales"]
                sb["prev_units"] += r["units"]

    products: List[Dict[str, Any]] = []
    for entry in prod_agg.values():
        c_sales = entry["current_sales"] if cur_prod_ok else None
        c_units = entry["current_units"] if cur_prod_ok else None
        p_sales = entry["prev_sales"] if prev_prod_ok else None
        p_units = entry["prev_units"] if prev_prod_ok else None

        if c_sales is not None and p_sales is not None:
            diff_amount: Optional[float] = c_sales - p_sales
            diff_rate: Optional[float] = None if p_sales == 0 else (diff_amount / p_sales)
        else:
            diff_amount = None
            diff_rate = None

        products.append(
            {
                "base_code": entry["base_code"],
                "name": entry["name"],
                "current_sales": c_sales,
                "current_units": c_units,
                "prev_sales": p_sales,
                "prev_units": p_units,
                "diff_amount": diff_amount,
                "diff_rate": diff_rate,
                "store_breakdown": entry["store_breakdown"],
            }
        )

    top10_products = (
        sorted(products, key=lambda p: (p["current_sales"] or 0.0, p["base_code"]), reverse=True)[:10]
        if cur_prod_ok
        else []
    )
    mover_products: List[Dict[str, Any]] = []
    if cur_prod_ok and prev_prod_ok:
        inc_list = sorted([p for p in products if (p["diff_amount"] or 0) > 0], key=lambda p: p["diff_amount"], reverse=True)[:5]
        dec_list = sorted([p for p in products if (p["diff_amount"] or 0) < 0], key=lambda p: p["diff_amount"])[:5]
        for p in inc_list:
            mover_products.append({**p, "direction": "増加"})
        for p in dec_list:
            mover_products.append({**p, "direction": "減少"})

    # 4. KPI計算
    roas_cur = _safe_div(cur_ad["ad_sales"], cur_ad["ad_spend"])
    roas_prev = _safe_div(prev_ad["ad_sales"], prev_ad["ad_spend"])
    ad_rate_cur = _safe_div(cur_ad["ad_spend"], cur_sales["sales"])
    ad_rate_prev = _safe_div(prev_ad["ad_spend"], prev_sales["sales"])
    aov_cur = _safe_div(cur_sales["sales"], cur_sales["orders"])
    aov_prev = _safe_div(prev_sales["sales"], prev_sales["orders"])

    # 定型文による要約（生成AI不使用）
    facts_lines: List[str] = []
    if cur_sales_ok:
        s_diff = None if not prev_sales_ok else (cur_sales["sales"] - prev_sales["sales"])
        s_rate = _safe_div(s_diff, prev_sales["sales"]) if s_diff is not None else None
        b_rate = _safe_div(mtd_sales["sales"] if period_type == "weekly" else cur_sales["sales"], month_budget)
        diff_txt = "比較データなし" if s_diff is None else f"{compare_label}比{fmt_yen(abs(s_diff))}{'増' if s_diff >= 0 else '減'}（{fmt_pct(s_rate, signed=True)}）"
        facts_lines.append(
            f"ヤフオク（8区分合計）の店舗売上は{fmt_yen(cur_sales['sales'])}（併売5店舗：{fmt_yen(cur_sales['heibai_sales'])}、競り3店舗：{fmt_yen(cur_sales['seri_sales'])}、注文数{fmt_num(cur_sales['orders'])}件、{diff_txt}、全体正式予算進捗率{fmt_pct(b_rate)}）でした。"
        )
    else:
        facts_lines.append("当期の月次売上管理（8区分）が揃っていないため、全体店舗売上は確定できません。")

    if cur_ad_ok:
        facts_lines.append(
            f"PR広告費合計は{fmt_yen(cur_ad['ad_spend'])}、広告経由売上合計は{fmt_yen(cur_ad['ad_sales'])}（ROAS {fmt_pct(roas_cur)}、広告費率 {fmt_pct(ad_rate_cur)}）でした。"
        )
    else:
        facts_lines.append("当期の広告管理データ（結果シート）が不足しているため、PR広告KPIは算出できません。")

    if mover_products:
        top_dec = next((m for m in mover_products if m["direction"] == "減少"), None)
        top_inc = next((m for m in mover_products if m["direction"] == "増加"), None)
        if top_dec:
            facts_lines.append(
                f"減少額が最も大きかった{top_dec['name']}（商品番号：{top_dec['base_code']}）は、販売数が{fmt_num(top_dec['prev_units'])}点から{fmt_num(top_dec['current_units'])}点に減少し、売上は{fmt_yen(abs(top_dec['diff_amount']))}減少しました。"
            )
        if top_inc:
            facts_lines.append(
                f"増加額が最も大きかった{top_inc['name']}（商品番号：{top_inc['base_code']}）は、販売数が{fmt_num(top_inc['prev_units'])}点から{fmt_num(top_inc['current_units'])}点に増加し、売上は{fmt_yen(top_inc['diff_amount'])}増加しました。"
            )

    ad_breakdown_rows = [
        {
            "channel": "PR広告（全体）",
            "spend": cur_ad["ad_spend"],
            "ad_sales": cur_ad["ad_sales"],
            "roas": roas_cur,
            "prev_roas": roas_prev,
        }
    ]

    is_exportable = len(alerts) == 0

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
            "store_id": "ヤフオク",
            "store_display": "ヤフオク",
            "mall_name": "ヤフオク",
        },
        "kpi": {
            "sales_current": cur_sales["sales"],
            "sales_prev": prev_sales["sales"],
            "sales_yoy": None,
            "sales_mtd": mtd_sales["sales"],
            "orders_current": cur_sales["orders"],
            "orders_prev": prev_sales["orders"],
            "aov_current": aov_cur,
            "aov_prev": aov_prev,
            "month_budget": month_budget,
            "ad_spend_current": cur_ad["ad_spend"],
            "ad_spend_prev": prev_ad["ad_spend"],
            "ad_spend_mtd": mtd_ad["ad_spend"],
            "ad_sales_current": cur_ad["ad_sales"],
            "ad_sales_prev": prev_ad["ad_sales"],
            "ad_sales_mtd": mtd_ad["ad_sales"],
            "roas_current": roas_cur,
            "roas_prev": roas_prev,
            "ad_rate_current": ad_rate_cur,
            "ad_rate_prev": ad_rate_prev,
        },
        "cur_sales": cur_sales,
        "cur_ad": cur_ad,
        "ref_budgets": ref_b,
        "ad_breakdown_rows": ad_breakdown_rows,
        "products": products,
        "top10_products": top10_products,
        "mover_products": mover_products,
        "alerts": alerts,
        "is_exportable": is_exportable,
        "auto_summary_lines": facts_lines,
        "auto_summary_text": "\n".join(facts_lines),
    }
