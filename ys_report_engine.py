"""
販促レポートナビ - Yahoo!ショッピング 週次・月次集計エンジン

店舗売上管理表・商品別日次実績・各種広告/販促データから、
期間計算、欠損チェック、KPI集計、商品TOP10・変動商品、広告内訳、定型文要約を生成します。
生成AIは一切使用しません。
"""

from __future__ import annotations

import calendar
import datetime as dt
from typing import Any, Dict, List, Optional, Tuple

from ys_parsers import FILE_TYPE_LABELS, YS_STORES
from report_engine import format_missing_date_ranges


WEEKDAY_JA = ["月", "火", "水", "木", "金", "土", "日"]


def fmt_date_ja(d: dt.date) -> str:
    return f"{d.month}月{d.day}日({WEEKDAY_JA[d.weekday()]})"


def fmt_yen(val: Optional[float]) -> str:
    if val is None:
        return "―"
    return f"{int(round(val)):,}円"


def fmt_num(val: Optional[float]) -> str:
    if val is None:
        return "―"
    return f"{int(round(val)):,}"


def fmt_pct(rate: Optional[float], signed: bool = False) -> str:
    if rate is None:
        return "―"
    pct = rate * 100.0
    if signed and pct > 0:
        return f"+{pct:.1f}%"
    return f"{pct:.1f}%"


def generate_month_weeks(year: int, month: int) -> List[Dict[str, Any]]:
    """
    月曜～日曜を基本とし、月初・月末で区切った週リストを返す。
    前週比較は開始日・終了日をそれぞれ7日前にずらす。
    """
    last_day = calendar.monthrange(year, month)[1]
    month_start = dt.date(year, month, 1)
    month_end = dt.date(year, month, last_day)

    weeks: List[Dict[str, Any]] = []
    cur_start = month_start
    idx = 1
    while cur_start <= month_end:
        # 日曜日 (weekday == 6) まで、または月末まで
        days_to_sun = 6 - cur_start.weekday()
        cur_end = min(cur_start + dt.timedelta(days=days_to_sun), month_end)
        prev_start = cur_start - dt.timedelta(days=7)
        prev_end = cur_end - dt.timedelta(days=7)
        weeks.append(
            {
                "key": f"{year}-{month:02d}-W{idx}",
                "index": idx,
                "label": f"{fmt_date_ja(cur_start)} ～ {fmt_date_ja(cur_end)}",
                "start_date": cur_start,
                "end_date": cur_end,
                "prev_start": prev_start,
                "prev_end": prev_end,
                "mtd_start": month_start,
                "mtd_end": cur_end,
            }
        )
        cur_start = cur_end + dt.timedelta(days=1)
        idx += 1
    return weeks


def get_month_range(year: int, month: int) -> Dict[str, Any]:
    last_day = calendar.monthrange(year, month)[1]
    start_date = dt.date(year, month, 1)
    end_date = dt.date(year, month, last_day)

    prev_year = year - 1 if month == 1 else year
    prev_month = 12 if month == 1 else month - 1
    prev_last = calendar.monthrange(prev_year, prev_month)[1]
    prev_start = dt.date(prev_year, prev_month, 1)
    prev_end = dt.date(prev_year, prev_month, prev_last)

    return {
        "key": f"{year}-{month:02d}",
        "label": f"{year}年{month}月",
        "start_date": start_date,
        "end_date": end_date,
        "prev_start": prev_start,
        "prev_end": prev_end,
        "prev_ym": (prev_year, prev_month),
        "ym": (year, month),
    }


def _iter_dates(start: dt.date, end: dt.date) -> List[dt.date]:
    days = (end - start).days + 1
    return [start + dt.timedelta(days=i) for i in range(max(0, days))]


def _sum_store_sales(
    store_sales_by_store: Dict[str, Dict[str, Any]],
    target_stores: List[str],
    start: dt.date,
    end: dt.date,
) -> Dict[str, Optional[float]]:
    dates = _iter_dates(start, end)
    sales_sum = 0.0
    yoy_sum = 0.0
    orders_sum = 0.0
    has_sales = False
    has_yoy = False
    has_orders = False

    for store in target_stores:
        sdata = store_sales_by_store.get(store)
        if not sdata:
            continue
        daily = sdata.get("daily", {})
        for d in dates:
            rec = daily.get(d)
            if not rec:
                continue
            if rec.get("sales") is not None:
                sales_sum += rec["sales"]
                has_sales = True
            if rec.get("yoy_sales") is not None:
                yoy_sum += rec["yoy_sales"]
                has_yoy = True
            if rec.get("orders") is not None:
                orders_sum += rec["orders"]
                has_orders = True

    return {
        "sales": sales_sum if has_sales else None,
        "yoy_sales": yoy_sum if has_yoy else None,
        "orders": orders_sum if has_orders else None,
    }


def _sum_month_budget(
    store_sales_by_store: Dict[str, Dict[str, Any]],
    target_stores: List[str],
    ym: Tuple[int, int],
) -> Optional[float]:
    total = 0.0
    has_any = False
    for store in target_stores:
        sdata = store_sales_by_store.get(store)
        if not sdata:
            continue
        b = sdata.get("monthly_budgets", {}).get(ym)
        if b is not None:
            total += b
            has_any = True
    return total if has_any else None


def _sum_ads_range(
    ads_by_store: Dict[str, Dict[str, Any]],
    target_stores: List[str],
    start: dt.date,
    end: dt.date,
) -> Dict[str, float]:
    dates = _iter_dates(start, end)
    im_spend = im_sales = 0.0
    sp_spend = sp_sales = 0.0
    pr_spend = 0.0

    for store in target_stores:
        sads = ads_by_store.get(store, {})
        im = sads.get("item_match", {})
        sp = sads.get("solution_pkg", {})
        pr = sads.get("pr_option", {})
        for d in dates:
            if d in im:
                im_spend += im[d]["spend"]
                im_sales += im[d]["ad_sales"]
            if d in sp:
                sp_spend += sp[d]["spend"]
                sp_sales += sp[d]["ad_sales"]
            if d in pr:
                pr_spend += pr[d]["spend"]

    total_spend = im_spend + sp_spend + pr_spend
    total_ad_sales = im_sales + sp_sales  # PRオプションの売上は広告経由売上に含めない
    return {
        "im_spend": im_spend,
        "im_sales": im_sales,
        "sp_spend": sp_spend,
        "sp_sales": sp_sales,
        "pr_spend": pr_spend,
        "total_spend": total_spend,
        "total_ad_sales": total_ad_sales,
    }


def _aggregate_products(
    product_data: Optional[Dict[str, Any]],
    target_stores: List[str],
    cur_start: dt.date,
    cur_end: dt.date,
    prev_start: dt.date,
    prev_end: dt.date,
    mtd_start: Optional[dt.date] = None,
    mtd_end: Optional[dt.date] = None,
) -> Dict[str, Any]:
    """
    商品別日次実績を集約商品コード単位で集計し、未取得日・日付空欄エラーも判定する。
    """
    if not product_data:
        return {
            "has_product_file": False,
            "missing_notices": [],
            "missing_date_errors": [],
            "cur_missing": True,
            "prev_missing": True,
            "products": [],
        }

    records_by_store = product_data.get("records_by_store", {})
    acquired_by_store = product_data.get("acquired_dates_by_store", {})
    missing_date_errors = [
        e for e in product_data.get("missing_date_errors", []) if e["sheet"] in target_stores
    ]

    check_stores = target_stores

    missing_notices: List[Dict[str, Any]] = []
    cur_dates = _iter_dates(cur_start, cur_end)
    prev_dates = _iter_dates(prev_start, prev_end)

    cur_missing = False
    prev_missing = False

    for store in check_stores:
        acq = acquired_by_store.get(store, set())
        for d in cur_dates:
            if d not in acq:
                cur_missing = True
                missing_notices.append(
                    {
                        "store": store,
                        "date": d,
                        "scope": "当期",
                        "message": f"{store}の商品別データ：{d.month}月{d.day}日が未登録（影響：当期の商品分析）",
                    }
                )
        for d in prev_dates:
            if d not in acq:
                prev_missing = True
                missing_notices.append(
                    {
                        "store": store,
                        "date": d,
                        "scope": "比較期間",
                        "message": f"{store}の商品別データ：{d.month}月{d.day}日が未登録（影響：比較期間の商品分析・前比）",
                    }
                )
        if mtd_start and mtd_end:
            for d in _iter_dates(mtd_start, mtd_end):
                if d not in acq and not (cur_start <= d <= cur_end):
                    missing_notices.append(
                        {
                            "store": store,
                            "date": d,
                            "scope": "月累計",
                            "message": f"{store}の商品別データ：{d.month}月{d.day}日が未登録（影響：月累計の商品データ）",
                        }
                    )

    # 集約コード単位で合算（前期にだけ売れた商品も含む）
    agg: Dict[str, Dict[str, Any]] = {}
    for store in target_stores:
        for rec in records_by_store.get(store, []):
            d = rec["date"]
            in_cur = cur_start <= d <= cur_end
            in_prev = prev_start <= d <= prev_end
            if not in_cur and not in_prev:
                continue

            bcode = rec["base_code"]
            if bcode not in agg:
                agg[bcode] = {
                    "base_code": bcode,
                    "name": rec["name"],
                    "current_sales": 0.0,
                    "current_units": 0.0,
                    "prev_sales": 0.0,
                    "prev_units": 0.0,
                    "raw_codes": set(),
                    "store_breakdown": {},  # store -> {cur_sales, cur_units, prev_sales, prev_units}
                }
            entry = agg[bcode]
            if not entry["name"] and rec["name"]:
                entry["name"] = rec["name"]
            if rec["raw_code"]:
                entry["raw_codes"].add(rec["raw_code"])

            sb = entry["store_breakdown"].setdefault(
                store, {"current_sales": 0.0, "current_units": 0.0, "prev_sales": 0.0, "prev_units": 0.0}
            )
            if in_cur:
                entry["current_sales"] += rec["sales"]
                entry["current_units"] += rec["units"]
                sb["current_sales"] += rec["sales"]
                sb["current_units"] += rec["units"]
            if in_prev:
                entry["prev_sales"] += rec["sales"]
                entry["prev_units"] += rec["units"]
                sb["prev_sales"] += rec["sales"]
                sb["prev_units"] += rec["units"]

    products: List[Dict[str, Any]] = []
    for entry in agg.values():
        c_sales = None if cur_missing else entry["current_sales"]
        c_units = None if cur_missing else entry["current_units"]
        p_sales = None if prev_missing else entry["prev_sales"]
        p_units = None if prev_missing else entry["prev_units"]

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
                "raw_codes": sorted(entry["raw_codes"]),
                "store_breakdown": entry["store_breakdown"],
            }
        )

    return {
        "has_product_file": True,
        "missing_notices": missing_notices,
        "missing_date_errors": missing_date_errors,
        "cur_missing": cur_missing,
        "prev_missing": prev_missing,
        "products": products,
    }


def _collect_promo_summary(
    promo_by_store: Dict[str, Dict[str, Any]],
    target_stores: List[str],
    period_type: str,
    start: dt.date,
    end: dt.date,
    ym: Tuple[int, int],
) -> Dict[str, Any]:
    """LINE、あなたいでーた、クーポン（月次のみ）、VIPスタンプ（月単位）を集計。"""
    dates = _iter_dates(start, end)
    line_pv = line_orders = line_sales = 0.0
    has_line = False

    anata_sales = anata_orders = anata_fee = 0.0
    has_anata = False

    coupon_orders = coupon_sales = coupon_discount = 0.0
    has_coupon = False

    vip_members = vip_stamp1 = vip_stamp2 = vip_stamp3 = 0.0
    has_vip = False

    for store in target_stores:
        spromo = promo_by_store.get(store, {})
        line_daily = spromo.get("line_sales", {})
        for d in dates:
            if d in line_daily:
                has_line = True
                line_pv += line_daily[d]["pv"]
                line_orders += line_daily[d]["orders"]
                line_sales += line_daily[d]["sales"]

        anata = spromo.get("anata_data", {})
        anata_daily = anata.get("daily", {})
        for d in dates:
            if d in anata_daily:
                has_anata = True
                anata_sales += anata_daily[d]["sales"]
                anata_orders += anata_daily[d]["orders"]
        if period_type == "monthly" and ym in anata.get("monthly_fee", {}):
            has_anata = True
            anata_fee += anata["monthly_fee"][ym]

        # クーポンサマリは月次にのみ使用（週次には含めない）
        if period_type == "monthly":
            c_map = spromo.get("coupon_summary", {})
            if ym in c_map:
                has_coupon = True
                coupon_orders += c_map[ym]["coupon_orders"]
                coupon_sales += c_map[ym]["coupon_sales"]
                coupon_discount += c_map[ym]["total_discount"]

        # VIPスタンプは月単位データ
        vip_map = spromo.get("vip_stamp", {})
        if ym in vip_map:
            has_vip = True
            vip_stamp1 += vip_map[ym]["stamp1"]
            vip_stamp2 += vip_map[ym]["stamp2"]
            vip_stamp3 += vip_map[ym]["stamp3"]
            vip_members += vip_map[ym]["vip_members"]

    return {
        "line": {"has_data": has_line, "pv": line_pv, "orders": line_orders, "sales": line_sales},
        "anata": {"has_data": has_anata, "sales": anata_sales, "orders": anata_orders, "monthly_fee": anata_fee if period_type == "monthly" else None},
        "coupon": {"has_data": has_coupon, "orders": coupon_orders, "sales": coupon_sales, "discount": coupon_discount} if period_type == "monthly" else None,
        "vip": {"has_data": has_vip, "members": vip_members, "stamp1": vip_stamp1, "stamp2": vip_stamp2, "stamp3": vip_stamp3},
    }


def build_ys_report(
    store_data: Dict[str, Any],
    period_type: str,
    period_info: Dict[str, Any],
    selected_store: str = "ALL",
) -> Dict[str, Any]:
    """
    Yahoo!ショッピングの週次／月次レポートを構築する。
    selected_store: 原則 'ALL'（YS1～5合計）。Excel店舗欄は 'YS1～5'。
    """
    target_stores = YS_STORES if selected_store == "ALL" else [selected_store]
    store_display = "YS1～5" if selected_store == "ALL" else selected_store

    start_date: dt.date = period_info["start_date"]
    end_date: dt.date = period_info["end_date"]
    prev_start: dt.date = period_info["prev_start"]
    prev_end: dt.date = period_info["prev_end"]
    ym = (start_date.year, start_date.month)

    store_sales_by_store = store_data.get("store_sales", {})
    ads_by_store = store_data.get("ads", {})
    promo_by_store = store_data.get("promo", {})
    product_data = store_data.get("product_daily")

    # 1. 店舗売上KPI
    cur_sales_kpi = _sum_store_sales(store_sales_by_store, target_stores, start_date, end_date)
    prev_sales_kpi = _sum_store_sales(store_sales_by_store, target_stores, prev_start, prev_end)
    month_budget = _sum_month_budget(store_sales_by_store, target_stores, ym)

    if period_type == "weekly":
        mtd_start = period_info["mtd_start"]
        mtd_end = period_info["mtd_end"]
        mtd_sales_kpi = _sum_store_sales(store_sales_by_store, target_stores, mtd_start, mtd_end)
        mtd_ads = _sum_ads_range(ads_by_store, target_stores, mtd_start, mtd_end)
    else:
        mtd_start = mtd_end = None
        mtd_sales_kpi = cur_sales_kpi
        mtd_ads = None

    # 2. 広告KPI
    cur_ads = _sum_ads_range(ads_by_store, target_stores, start_date, end_date)
    prev_ads = _sum_ads_range(ads_by_store, target_stores, prev_start, prev_end)

    def _safe_div(a: Optional[float], b: Optional[float]) -> Optional[float]:
        if a is None or b is None or b == 0:
            return None
        return a / b

    roas_cur = _safe_div(cur_ads["total_ad_sales"], cur_ads["total_spend"])
    roas_prev = _safe_div(prev_ads["total_ad_sales"], prev_ads["total_spend"])
    ad_rate_cur = _safe_div(cur_ads["total_spend"], cur_sales_kpi["sales"])
    ad_rate_prev = _safe_div(prev_ads["total_spend"], prev_sales_kpi["sales"])

    aov_cur = _safe_div(cur_sales_kpi["sales"], cur_sales_kpi["orders"])
    aov_prev = _safe_div(prev_sales_kpi["sales"], prev_sales_kpi["orders"])

    # 3. 商品分析
    prod_res = _aggregate_products(
        product_data,
        target_stores,
        start_date,
        end_date,
        prev_start,
        prev_end,
        mtd_start=mtd_start,
        mtd_end=mtd_end,
    )
    products = prod_res["products"]

    # TOP10（当期に未取得店舗・日付がある場合は4店舗分等を全店合計として表示しない）
    if prod_res["cur_missing"]:
        top10_products = []
    else:
        top10_products = sorted(
            products,
            key=lambda p: (p["current_sales"] if p["current_sales"] is not None else -1.0, p["base_code"]),
            reverse=True,
        )[:10]

    # 大幅変動商品（増加上位5 + 減少上位5）
    mover_products: List[Dict[str, Any]] = []
    if not prod_res["cur_missing"] and not prod_res["prev_missing"]:
        inc_list = sorted(
            [p for p in products if (p["diff_amount"] or 0) > 0],
            key=lambda p: p["diff_amount"],
            reverse=True,
        )[:5]
        dec_list = sorted(
            [p for p in products if (p["diff_amount"] or 0) < 0],
            key=lambda p: p["diff_amount"],
        )[:5]
        for p in inc_list:
            mover_products.append({**p, "direction": "増加"})
        for p in dec_list:
            mover_products.append({**p, "direction": "減少"})

    # 4. 販促実績
    promo_summary = _collect_promo_summary(promo_by_store, target_stores, period_type, start_date, end_date, ym)

    # 5. 定型文による事実要約（生成AI不使用、広告内訳含む）
    compare_label = "前週" if period_type == "weekly" else "前月"
    facts_lines: List[str] = []
    if cur_sales_kpi["sales"] is not None:
        sales_diff = (
            None
            if prev_sales_kpi["sales"] is None
            else cur_sales_kpi["sales"] - prev_sales_kpi["sales"]
        )
        sales_rate = _safe_div(sales_diff, prev_sales_kpi["sales"])
        budget_rate = _safe_div(
            mtd_sales_kpi["sales"] if period_type == "weekly" else cur_sales_kpi["sales"],
            month_budget,
        )
        diff_str = (
            "比較データなし"
            if sales_diff is None
            else f"{compare_label}比{fmt_yen(abs(sales_diff))}{'増' if sales_diff >= 0 else '減'}（{fmt_pct(sales_rate, signed=True)}）"
        )
        facts_lines.append(
            f"{store_display}の店舗売上は{fmt_yen(cur_sales_kpi['sales'])}（{diff_str}、月予算進捗率{fmt_pct(budget_rate)}）でした。"
        )
    else:
        facts_lines.append(f"{store_display}の店舗売上管理表データが未登録のため、店舗売上は集計できませんでした。")

    # 広告費内訳（確定事実のみ）
    facts_lines.append(
        f"広告費合計{fmt_yen(cur_ads['total_spend'])}、"
        f"内訳はアイテムマッチ{fmt_yen(cur_ads['im_spend'])}、"
        f"ソリューションパッケージ{fmt_yen(cur_ads['sp_spend'])}、"
        f"PRオプション{fmt_yen(cur_ads['pr_spend'])}です。"
        f"広告経由売上合計は{fmt_yen(cur_ads['total_ad_sales'])}（ROAS {fmt_pct(roas_cur)}、広告費率 {fmt_pct(ad_rate_cur)}）でした。"
    )

    if promo_summary["coupon"] and promo_summary["coupon"]["has_data"]:
        c = promo_summary["coupon"]
        facts_lines.append(
            f"月次クーポン実績は利用注文数{fmt_num(c['orders'])}件、クーポン利用売上{fmt_yen(c['sales'])}、総割引額{fmt_yen(c['discount'])}でした。"
        )

    if mover_products and not prod_res["cur_missing"] and not prod_res["prev_missing"]:
        top_dec = next((m for m in mover_products if m["direction"] == "減少"), None)
        top_inc = next((m for m in mover_products if m["direction"] == "増加"), None)
        if top_dec:
            facts_lines.append(
                f"減少額が最も大きかった{top_dec['name']}（コード：{top_dec['base_code']}）は、"
                f"販売数が{fmt_num(top_dec['prev_units'])}点から{fmt_num(top_dec['current_units'])}点に減少し、"
                f"売上は{fmt_yen(abs(top_dec['diff_amount']))}減少しました。"
            )
        if top_inc:
            facts_lines.append(
                f"増加額が最も大きかった{top_inc['name']}（コード：{top_inc['base_code']}）は、"
                f"販売数が{fmt_num(top_inc['prev_units'])}点から{fmt_num(top_inc['current_units'])}点に増加し、"
                f"売上は{fmt_yen(top_inc['diff_amount'])}増加しました。"
            )

    ad_breakdown_rows = [
        {
            "channel": "アイテムマッチ",
            "spend": cur_ads["im_spend"],
            "ad_sales": cur_ads["im_sales"],
            "roas": _safe_div(cur_ads["im_sales"], cur_ads["im_spend"]),
            "prev_roas": _safe_div(prev_ads["im_sales"], prev_ads["im_spend"]),
        },
        {
            "channel": "ソリューションパッケージ",
            "spend": cur_ads["sp_spend"],
            "ad_sales": cur_ads["sp_sales"],
            "roas": _safe_div(cur_ads["sp_sales"], cur_ads["sp_spend"]),
            "prev_roas": _safe_div(prev_ads["sp_sales"], prev_ads["sp_spend"]),
        },
        {
            "channel": "PRオプション",
            "spend": cur_ads["pr_spend"],
            "ad_sales": 0.0,  # PRオプション売上は広告経由売上に含めない
            "roas": None,
            "prev_roas": None,
        },
    ]

    # 必須データ不足判定（全モール共通：対象期間・比較期間・月累計の必要資料が不足時は出力停止）
    alerts: List[Dict[str, str]] = []
    store_sales_filenames = store_data.get("store_sales_filenames", {})
    prod_filename = store_data.get("product_daily_filename", "")
    prod_sheets = store_data.get("product_daily_sheets", [])

    req_ranges = [(start_date, end_date), (prev_start, prev_end)]
    if period_type == "weekly" and mtd_start and mtd_end:
        req_ranges.append((mtd_start, mtd_end))

    for st_id in target_stores:
        if st_id not in store_sales_by_store:
            alerts.append(
                {
                    "mall": "Yahoo!ショッピング",
                    "store": st_id,
                    "period": period_info["label"],
                    "doc_type": FILE_TYPE_LABELS["store_sales"],
                    "impact": "店舗売上・注文数・月予算進捗",
                    "action": f"{st_id}の店舗売上管理表を取り込んでください",
                    "message": f"{st_id}／店舗売上管理表が未取込のため、全店合計KPIを確定できません。",
                }
            )
        else:
            daily_s = store_sales_by_store[st_id].get("daily", {})
            all_miss_d: List[dt.date] = []
            for sc_s, sc_e in req_ranges:
                for d in _iter_dates(sc_s, sc_e):
                    if d not in daily_s or not daily_s[d].get("has_actual"):
                        all_miss_d.append(d)
            if all_miss_d:
                miss_range = format_missing_date_ranges(all_miss_d)
                fname = store_sales_filenames.get(st_id, "")
                doc_label = f"{FILE_TYPE_LABELS['store_sales']}（{fname}）" if fname else FILE_TYPE_LABELS["store_sales"]
                sheet_hint = "・".join(f"{m}月シート" for _, m in sorted({(d.year, d.month) for d in all_miss_d}))
                alerts.append(
                    {
                        "mall": "Yahoo!ショッピング",
                        "store": st_id,
                        "period": miss_range,
                        "doc_type": doc_label,
                        "impact": f"店舗売上・注文数（{miss_range}未入力）",
                        "action": f"{sheet_hint}に {miss_range} の実績を入力して再取込してください",
                        "message": f"{st_id}／店舗売上管理表に未入力日（{miss_range}）があります。",
                    }
                )

    if not prod_res["has_product_file"]:
        alerts.append(
            {
                "mall": "Yahoo!ショッピング",
                "store": "YS1～5",
                "period": period_info["label"],
                "doc_type": FILE_TYPE_LABELS["product_daily"],
                "impact": "商品ランキング・商品別増減分析",
                "action": "商品別日次実績ブックを取り込んでください",
                "message": "YS1～5／商品別日次実績ブックが未取込のため、商品分析を算出できません。",
            }
        )
    elif prod_res["missing_notices"]:
        by_st_dates: Dict[str, List[dt.date]] = {}
        for n in prod_res["missing_notices"]:
            by_st_dates.setdefault(n["store"], []).append(n["date"])
        doc_label = f"{FILE_TYPE_LABELS['product_daily']}（{prod_filename}）" if prod_filename else FILE_TYPE_LABELS["product_daily"]
        for st_id in sorted(by_st_dates.keys()):
            miss_range = format_missing_date_ranges(by_st_dates[st_id])
            if prod_sheets and st_id not in prod_sheets:
                action_msg = f"「{st_id}」シートを追加し、{miss_range} の明細（またはA列日付）を入力して再取込してください"
            else:
                action_msg = f"「{st_id}」シートに {miss_range} の明細（またはA列日付）を入力して再取込してください"
            alerts.append(
                {
                    "mall": "Yahoo!ショッピング",
                    "store": st_id,
                    "period": miss_range,
                    "doc_type": doc_label,
                    "impact": f"商品別集計（{miss_range}未登録）",
                    "action": action_msg,
                    "message": f"{st_id}／商品別日次実績に未登録日（{miss_range}）があります。",
                }
            )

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
            "store_id": selected_store,
            "store_display": store_display,
        },
        "kpi": {
            "sales_current": cur_sales_kpi["sales"],
            "sales_prev": prev_sales_kpi["sales"],
            "sales_yoy": cur_sales_kpi["yoy_sales"],
            "sales_mtd": mtd_sales_kpi["sales"],
            "orders_current": cur_sales_kpi["orders"],
            "orders_prev": prev_sales_kpi["orders"],
            "aov_current": aov_cur,
            "aov_prev": aov_prev,
            "month_budget": month_budget,
            "ad_spend_current": cur_ads["total_spend"],
            "ad_spend_prev": prev_ads["total_spend"],
            "ad_spend_mtd": mtd_ads["total_spend"] if mtd_ads else cur_ads["total_spend"],
            "ad_sales_current": cur_ads["total_ad_sales"],
            "ad_sales_prev": prev_ads["total_ad_sales"],
            "ad_sales_mtd": mtd_ads["total_ad_sales"] if mtd_ads else cur_ads["total_ad_sales"],
            "roas_current": roas_cur,
            "roas_prev": roas_prev,
            "ad_rate_current": ad_rate_cur,
            "ad_rate_prev": ad_rate_prev,
        },
        "ad_breakdown": cur_ads,
        "ad_breakdown_rows": ad_breakdown_rows,
        "promo_summary": promo_summary,
        "product_status": {
            "has_product_file": prod_res["has_product_file"],
            "cur_missing": prod_res["cur_missing"],
            "prev_missing": prod_res["prev_missing"],
            "missing_notices": prod_res["missing_notices"],
            "missing_date_errors": prod_res["missing_date_errors"],
        },
        "products": products,
        "top10_products": top10_products,
        "mover_products": mover_products,
        "alerts": alerts,
        "is_exportable": is_exportable,
        "auto_summary_lines": facts_lines,
        "auto_summary_text": "\n".join(facts_lines),
    }
