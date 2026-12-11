"""
販促レポートナビ - Amazon 週次・月次集計エンジン

1号店・2号店の売上管理表、SP広告キャンペーン別（貼付シート）、商品別売上ブックから
2店舗合算の週次・月次レポートを集計します。生成AIは使用しません。
"""

from __future__ import annotations

import calendar
import datetime as dt
from typing import Any, Dict, List, Optional, Tuple

from amazon_parsers import AMAZON_FILE_LABELS, AMAZON_STORES
from report_engine import format_missing_date_ranges
from ys_report_engine import fmt_date_ja, fmt_num, fmt_pct, fmt_yen, get_month_range


def _safe_div(a: Optional[float], b: Optional[float]) -> Optional[float]:
    if a is None or b is None or b == 0:
        return None
    return a / b


def _iter_dates(start: dt.date, end: dt.date) -> List[dt.date]:
    days = (end - start).days + 1
    return [start + dt.timedelta(days=i) for i in range(max(0, days))]


def generate_amazon_month_weeks(year: int, month: int) -> List[Dict[str, Any]]:
    """
    Amazonの週次（月曜～日曜の7日間基本、通常の月末では分割せず期首・期末のみ区切る）。
    終了日(end_date)が対象月(year, month)に属する週を返す。
    例: 2026年12月 -> 2026/11/30(月)～2026/12/06(日) が第1週。
    """
    fy_start_year = year if month >= 10 else year - 1
    fy_start = dt.date(fy_start_year, 10, 1)
    fy_end = dt.date(fy_start_year + 1, 9, 30)

    weeks: List[Dict[str, Any]] = []
    cur = fy_start
    while cur <= fy_end:
        days_to_sun = 6 - cur.weekday()
        w_end = min(cur + dt.timedelta(days=days_to_sun), fy_end)
        if w_end.year == year and w_end.month == month:
            prev_start = cur - dt.timedelta(days=7)
            prev_end = w_end - dt.timedelta(days=7)
            weeks.append(
                {
                    "key": f"{cur.isoformat()}_{w_end.isoformat()}",
                    "label": f"{fmt_date_ja(cur)} ～ {fmt_date_ja(w_end)}",
                    "start_date": cur,
                    "end_date": w_end,
                    "prev_start": prev_start,
                    "prev_end": prev_end,
                    "mtd_start": dt.date(year, month, 1),
                    "mtd_end": w_end,
                }
            )
        cur = w_end + dt.timedelta(days=1)
    return weeks


def _check_sales_range(
    sales_mgmt_by_store: Dict[str, Dict[str, Any]],
    store_id: str,
    start: dt.date,
    end: dt.date,
) -> Tuple[bool, List[dt.date], Dict[str, float]]:
    """指定期間の売上管理表が全対象日入力済みか確認し、合計を返す。"""
    sdata = sales_mgmt_by_store.get(store_id)
    dates = _iter_dates(start, end)
    if not sdata:
        return (False, dates, {})

    daily = sdata.get("daily", {})
    missing_dates: List[dt.date] = []
    sales_sum = shipped_sum = ad_spend_sum = ad_sales_sum = 0.0

    for d in dates:
        rec = daily.get(d)
        if not rec or rec.get("sales") is None:
            missing_dates.append(d)
        else:
            sales_sum += rec["sales"] or 0.0
            shipped_sum += rec["shipped"] or 0.0
            ad_spend_sum += rec["ad_spend"] or 0.0
            ad_sales_sum += rec["ad_sales"] or 0.0

    ok = len(missing_dates) == 0
    return (
        ok,
        missing_dates,
        {
            "sales": sales_sum,
            "shipped": shipped_sum,
            "ad_spend": ad_spend_sum,
            "ad_sales": ad_sales_sum,
        },
    )


def _aggregate_campaigns_range(
    ad_campaigns_by_store: Dict[str, Dict[str, Any]],
    start: dt.date,
    end: dt.date,
) -> Dict[str, Any]:
    """貼付シート明細から対象期間のキャンペーン別内訳（SD等含む全キャンペーン）を集計。"""
    by_campaign: Dict[str, Dict[str, Any]] = {}
    total_spend = total_sales = 0.0
    stores_present = []

    for store_id in AMAZON_STORES:
        cdata = ad_campaigns_by_store.get(store_id)
        if not cdata:
            continue
        has_in_range = False
        for rec in cdata.get("records", []):
            if start <= rec["date"] <= end:
                has_in_range = True
                cname = rec["campaign"]
                entry = by_campaign.setdefault(
                    cname,
                    {"campaign": cname, "ad_spend": 0.0, "ad_sales": 0.0, "clicks": 0.0, "conversions": 0.0},
                )
                entry["ad_spend"] += rec["ad_spend"]
                entry["ad_sales"] += rec["ad_sales"]
                entry["clicks"] += rec["clicks"]
                entry["conversions"] += rec["conversions"]
                total_spend += rec["ad_spend"]
                total_sales += rec["ad_sales"]
        if has_in_range:
            stores_present.append(store_id)

    rows = sorted(by_campaign.values(), key=lambda r: r["ad_spend"], reverse=True)
    for r in rows:
        r["roas"] = _safe_div(r["ad_sales"], r["ad_spend"])

    return {
        "rows": rows,
        "total_spend": total_spend,
        "total_sales": total_sales,
        "stores_present": stores_present,
    }


def _merge_amazon_products(
    cur_recs_by_store: Dict[str, List[Dict[str, Any]]],
    prev_recs_by_store: Dict[str, List[Dict[str, Any]]],
    cur_ok: bool,
    prev_ok: bool,
) -> List[Dict[str, Any]]:
    """SKU先頭ゼロ保持・最初の半角ハイフン前集約で1号店・2号店横断合算。"""
    agg: Dict[str, Dict[str, Any]] = {}

    def _add_recs(recs_by_store: Dict[str, List[Dict[str, Any]]], is_cur: bool) -> None:
        for store_id, recs in recs_by_store.items():
            for r in recs:
                bcode = r["base_code"]
                entry = agg.setdefault(
                    bcode,
                    {
                        "base_code": bcode,
                        "name": r["title"],
                        "current_sales": 0.0,
                        "current_units": 0.0,
                        "prev_sales": 0.0,
                        "prev_units": 0.0,
                        "details": [],  # 元SKU・子ASIN・店舗の確認用
                    },
                )
                if not entry["name"] and r["title"]:
                    entry["name"] = r["title"]
                if is_cur:
                    entry["current_sales"] += r["sales"]
                    entry["current_units"] += r["units"]
                else:
                    entry["prev_sales"] += r["sales"]
                    entry["prev_units"] += r["units"]
                entry["details"].append(
                    {
                        "period": "当期" if is_cur else "比較期間",
                        "store": store_id,
                        "raw_sku": r["raw_sku"],
                        "child_asin": r["child_asin"],
                        "units": r["units"],
                        "sales": r["sales"],
                    }
                )

    if cur_ok:
        _add_recs(cur_recs_by_store, True)
    if prev_ok:
        _add_recs(prev_recs_by_store, False)

    products: List[Dict[str, Any]] = []
    for entry in agg.values():
        c_sales = entry["current_sales"] if cur_ok else None
        c_units = entry["current_units"] if cur_ok else None
        p_sales = entry["prev_sales"] if prev_ok else None
        p_units = entry["prev_units"] if prev_ok else None

        if c_sales is not None and p_sales is not None:
            diff_amount: Optional[float] = c_sales - p_sales
            diff_rate: Optional[float] = None if p_sales == 0 else (diff_amount / p_sales)
        else:
            diff_amount = None
            diff_rate = None

        raw_skus = sorted({d["raw_sku"] for d in entry["details"]})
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
                "raw_codes": raw_skus,
                "details": entry["details"],
            }
        )
    return products


def build_amazon_report(
    amz_data: Dict[str, Any],
    period_type: str,
    period_info: Dict[str, Any],
) -> Dict[str, Any]:
    start_date: dt.date = period_info["start_date"]
    end_date: dt.date = period_info["end_date"]
    prev_start: dt.date = period_info["prev_start"]
    prev_end: dt.date = period_info["prev_end"]
    ym = (end_date.year, end_date.month) if period_type == "weekly" else (start_date.year, start_date.month)

    sales_mgmt = amz_data.get("sales_mgmt", {})
    ad_campaigns = amz_data.get("ad_campaigns", {})
    product_books = amz_data.get("product_books", {})

    alerts: List[Dict[str, str]] = []
    compare_label = "前週" if period_type == "weekly" else "前月"

    # 月予算（1号店を優先して1回だけ取得）
    month_budget: Optional[float] = None
    for st_id in AMAZON_STORES:
        if st_id in sales_mgmt and ym in sales_mgmt[st_id].get("budgets", {}):
            month_budget = sales_mgmt[st_id]["budgets"][ym]
            break

    def _fmt_range(s: dt.date, e: dt.date) -> str:
        return f"{s.month}月{s.day}日～{e.month}月{e.day}日" if s.month != e.month else f"{s.month}月{s.day}日～{e.day}日"

    store_label_ja = {"Amazon1": "Amazon1号店", "Amazon2": "Amazon2号店"}

    # 1. 売上管理表チェック＆集計（当期・比較期間・週次なら月累計）
    def _aggregate_sales_both(s: dt.date, e: dt.date) -> Tuple[bool, Dict[str, Optional[float]], Dict[str, Dict[str, Any]]]:
        all_ok = True
        per_store: Dict[str, Dict[str, Any]] = {}
        for st_id in AMAZON_STORES:
            ok, missing_dates, sums = _check_sales_range(sales_mgmt, st_id, s, e)
            per_store[st_id] = {"ok": ok, "missing": missing_dates, "sums": sums}
            if not ok:
                all_ok = False
        if not all_ok:
            return (False, {"sales": None, "shipped": None, "ad_spend": None, "ad_sales": None}, per_store)
        return (
            True,
            {
                "sales": sum(per_store[st]["sums"]["sales"] for st in AMAZON_STORES),
                "shipped": sum(per_store[st]["sums"]["shipped"] for st in AMAZON_STORES),
                "ad_spend": sum(per_store[st]["sums"]["ad_spend"] for st in AMAZON_STORES),
                "ad_sales": sum(per_store[st]["sums"]["ad_sales"] for st in AMAZON_STORES),
            },
            per_store,
        )

    cur_sales_ok, cur_sales, cur_per_store = _aggregate_sales_both(start_date, end_date)
    prev_sales_ok, prev_sales, prev_per_store = _aggregate_sales_both(prev_start, prev_end)

    if period_type == "weekly":
        mtd_start = period_info["mtd_start"]
        mtd_end = period_info["mtd_end"]
        mtd_sales_ok, mtd_sales, mtd_per_store = _aggregate_sales_both(mtd_start, mtd_end)
    else:
        mtd_sales_ok, mtd_sales, mtd_per_store = cur_sales_ok, cur_sales, cur_per_store

    sales_mgmt_filenames = amz_data.get("sales_mgmt_filenames", {})
    for st_id in AMAZON_STORES:
        if st_id not in sales_mgmt:
            alerts.append(
                {
                    "mall": "Amazon",
                    "store": store_label_ja[st_id],
                    "period": period_info["label"],
                    "doc_type": AMAZON_FILE_LABELS["sales_mgmt"],
                    "impact": "店舗売上・注文数・広告KPI（ファイル未取込）",
                    "action": f"{store_label_ja[st_id]}の売上管理表を取り込んでください",
                    "message": f"{store_label_ja[st_id]}／売上管理表が未取込のため、KPIを確定できません。",
                }
            )
        else:
            all_miss: List[dt.date] = []
            all_miss.extend(cur_per_store[st_id]["missing"])
            all_miss.extend(prev_per_store[st_id]["missing"])
            if period_type == "weekly":
                all_miss.extend(mtd_per_store[st_id]["missing"])
            if all_miss:
                miss_range = format_missing_date_ranges(all_miss)
                fname = sales_mgmt_filenames.get(st_id, "")
                doc_label = f"{AMAZON_FILE_LABELS['sales_mgmt']}（{fname}）" if fname else AMAZON_FILE_LABELS["sales_mgmt"]
                sheet_hint = "・".join(f"{y}年{m}月シート" for y, m in sorted({(d.year, d.month) for d in all_miss}))
                alerts.append(
                    {
                        "mall": "Amazon",
                        "store": store_label_ja[st_id],
                        "period": miss_range,
                        "doc_type": doc_label,
                        "impact": f"店舗売上・注文数・広告KPI（{miss_range}未入力）",
                        "action": f"{sheet_hint}に {miss_range} の実績を入力して再取込してください",
                        "message": f"{store_label_ja[st_id]}／{miss_range}／売上管理表が未入力のため、KPIを確定できません。",
                    }
                )

    # 2. 商品別データのチェック＆集計（当期・比較期間）
    weekly_map = product_books.get("weekly_by_store_period", {})
    monthly_map = product_books.get("monthly_by_store_ym", {})
    yoy_map = product_books.get("yoy_by_store_ym", {})
    prod_filenames = amz_data.get("product_book_filenames", [])
    prod_doc_label = (
        f"{AMAZON_FILE_LABELS['product_sales']}（{', '.join(prod_filenames)}）"
        if prod_filenames
        else AMAZON_FILE_LABELS["product_sales"]
    )

    cur_prod_by_store: Dict[str, List[Dict[str, Any]]] = {}
    prev_prod_by_store: Dict[str, List[Dict[str, Any]]] = {}
    cur_prod_ok = True
    prev_prod_ok = True

    if period_type == "weekly":
        for st_id in AMAZON_STORES:
            if (st_id, start_date, end_date) in weekly_map:
                cur_prod_by_store[st_id] = weekly_map[(st_id, start_date, end_date)]
            else:
                cur_prod_ok = False
                needed_ym = f"{start_date.year}年{start_date.month}月"
                action_msg = (
                    f"「当月週次」シートに対象期間がありません。{needed_ym}の商品別売上ブックを取り込んでください"
                    if prod_filenames
                    else f"{needed_ym}の商品別売上ブックを取り込んでください"
                )
                alerts.append(
                    {
                        "mall": "Amazon",
                        "store": store_label_ja[st_id],
                        "period": _fmt_range(start_date, end_date),
                        "doc_type": prod_doc_label,
                        "impact": "当週の商品ランキング・商品分析",
                        "action": action_msg,
                        "message": f"{store_label_ja[st_id]}／{_fmt_range(start_date, end_date)}／商品別売上ブックが未取得のため、当週の商品ランキングを算出できません。",
                    }
                )
            if (st_id, prev_start, prev_end) in weekly_map:
                prev_prod_by_store[st_id] = weekly_map[(st_id, prev_start, prev_end)]
            else:
                prev_prod_ok = False
                needed_ym = f"{prev_start.year}年{prev_start.month}月"
                action_msg = (
                    f"「当月週次」シートに対象期間がありません。{needed_ym}の商品別売上ブックを取り込んでください"
                    if prod_filenames
                    else f"{needed_ym}の商品別売上ブックを取り込んでください"
                )
                alerts.append(
                    {
                        "mall": "Amazon",
                        "store": store_label_ja[st_id],
                        "period": _fmt_range(prev_start, prev_end),
                        "doc_type": prod_doc_label,
                        "impact": "前週の商品別増減",
                        "action": action_msg,
                        "message": f"{store_label_ja[st_id]}／{_fmt_range(prev_start, prev_end)}／商品別売上ブックが未取得のため、前週の商品別増減を算出できません。",
                    }
                )
    else:
        c_ym = (start_date.year, start_date.month)
        p_ym = (prev_start.year, prev_start.month)
        for st_id in AMAZON_STORES:
            if (st_id, c_ym[0], c_ym[1]) in monthly_map:
                cur_prod_by_store[st_id] = monthly_map[(st_id, c_ym[0], c_ym[1])]
            else:
                cur_prod_ok = False
                needed_ym = f"{c_ym[0]}年{c_ym[1]}月"
                action_msg = (
                    f"「当月月次」シートに対象月がありません。{needed_ym}の商品別売上ブックを取り込んでください"
                    if prod_filenames
                    else f"{needed_ym}の商品別売上ブックを取り込んでください"
                )
                alerts.append(
                    {
                        "mall": "Amazon",
                        "store": store_label_ja[st_id],
                        "period": needed_ym,
                        "doc_type": prod_doc_label,
                        "impact": "当月の月間商品TOP10・商品分析",
                        "action": action_msg,
                        "message": f"{store_label_ja[st_id]}／{needed_ym}／商品別売上ブックが未取得のため、当月の商品TOP10を算出できません。",
                    }
                )
            if (st_id, p_ym[0], p_ym[1]) in monthly_map:
                prev_prod_by_store[st_id] = monthly_map[(st_id, p_ym[0], p_ym[1])]
            else:
                prev_prod_ok = False
                needed_ym = f"{p_ym[0]}年{p_ym[1]}月"
                action_msg = (
                    f"「当月月次」シートに対象月がありません。{needed_ym}の商品別売上ブックを取り込んでください"
                    if prod_filenames
                    else f"{needed_ym}の商品別売上ブックを取り込んでください"
                )
                alerts.append(
                    {
                        "mall": "Amazon",
                        "store": store_label_ja[st_id],
                        "period": needed_ym,
                        "doc_type": prod_doc_label,
                        "impact": "前月の商品別増減（前月商品別ブックが必要）",
                        "action": action_msg,
                        "message": f"{store_label_ja[st_id]}／{needed_ym}／商品別売上ブックが未取得のため、前月の商品別増減を算出できません。",
                    }
                )

    products = _merge_amazon_products(cur_prod_by_store, prev_prod_by_store, cur_prod_ok, prev_prod_ok)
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

    # 3. キャンペーン内訳（貼付シートから日付で抽出。SD含む全キャンペーン）
    camp_cur = _aggregate_campaigns_range(ad_campaigns, start_date, end_date)

    # 4. 前年実績（任意：不足を理由に出力を止めない。片店のみの前年売上は合算表示しない）
    yoy_sales_total: Optional[float] = None
    yoy_shipped_total: Optional[float] = None
    yoy_ad_spend_total: Optional[float] = None
    yoy_ad_sales_total: Optional[float] = None
    if period_type == "monthly":
        yoy_year = start_date.year - 1
        yoy_last = calendar.monthrange(yoy_year, start_date.month)[1]
        yoy_start = dt.date(yoy_year, start_date.month, 1)
        yoy_end = dt.date(yoy_year, start_date.month, yoy_last)
        yoy_ok, yoy_sums, _ = _check_sales_range(sales_mgmt, "Amazon1", yoy_start, yoy_end)
        yoy_ok2, yoy_sums2, _ = _check_sales_range(sales_mgmt, "Amazon2", yoy_start, yoy_end)
        if yoy_ok and yoy_ok2:
            yoy_sales_total = yoy_sums["sales"] + yoy_sums2["sales"]
            yoy_shipped_total = yoy_sums["shipped"] + yoy_sums2["shipped"]
            yoy_ad_spend_total = yoy_sums["ad_spend"] + yoy_sums2["ad_spend"]
            yoy_ad_sales_total = yoy_sums["ad_sales"] + yoy_sums2["ad_sales"]
        else:
            # 商品別前年同月シートが両店にあれば前年商品売上合計として参考取得可能（ただし注文数等は空欄）
            if ("Amazon1", yoy_year, start_date.month) in yoy_map and ("Amazon2", yoy_year, start_date.month) in yoy_map:
                y1 = sum(r["sales"] for r in yoy_map[("Amazon1", yoy_year, start_date.month)])
                y2 = sum(r["sales"] for r in yoy_map[("Amazon2", yoy_year, start_date.month)])
                yoy_sales_total = y1 + y2

    # 5. KPI計算（合算ROAS・広告費率・客単価は単純平均しない）
    roas_cur = _safe_div(cur_sales["ad_sales"], cur_sales["ad_spend"])
    roas_prev = _safe_div(prev_sales["ad_sales"], prev_sales["ad_spend"])
    ad_rate_cur = _safe_div(cur_sales["ad_spend"], cur_sales["sales"])
    ad_rate_prev = _safe_div(prev_sales["ad_spend"], prev_sales["sales"])
    aov_cur = _safe_div(cur_sales["sales"], cur_sales["shipped"])
    aov_prev = _safe_div(prev_sales["sales"], prev_sales["shipped"])

    # 定型文による要約（生成AI不使用）
    facts_lines: List[str] = []
    if cur_sales_ok:
        s_diff = None if not prev_sales_ok else (cur_sales["sales"] - prev_sales["sales"])
        s_rate = _safe_div(s_diff, prev_sales["sales"]) if s_diff is not None else None
        b_rate = _safe_div(mtd_sales["sales"] if period_type == "weekly" else cur_sales["sales"], month_budget)
        diff_txt = "比較データなし" if s_diff is None else f"{compare_label}比{fmt_yen(abs(s_diff))}{'増' if s_diff >= 0 else '減'}（{fmt_pct(s_rate, signed=True)}）"
        facts_lines.append(
            f"Amazon（1号店・2号店合計）の店舗売上は{fmt_yen(cur_sales['sales'])}（注文数{fmt_num(cur_sales['shipped'])}件、客単価{fmt_yen(aov_cur)}、{diff_txt}、月予算進捗率{fmt_pct(b_rate)}）でした。"
        )
        facts_lines.append(
            f"広告費合計は{fmt_yen(cur_sales['ad_spend'])}、広告経由売上合計は{fmt_yen(cur_sales['ad_sales'])}（ROAS {fmt_pct(roas_cur)}、広告費率 {fmt_pct(ad_rate_cur)}）でした。"
        )
    else:
        facts_lines.append("当期の売上管理表データ（1号店・2号店）が揃っていないため、全店合計KPIは算出できません。")

    if camp_cur["rows"]:
        top_camps = "、".join(f"{r['campaign']}({fmt_yen(r['ad_spend'])})" for r in camp_cur["rows"][:3])
        facts_lines.append(f"キャンペーン内訳（貼付明細合計：広告費{fmt_yen(camp_cur['total_spend'])}、広告売上{fmt_yen(camp_cur['total_sales'])}）上位は{top_camps}です。")

    if mover_products:
        top_dec = next((m for m in mover_products if m["direction"] == "減少"), None)
        top_inc = next((m for m in mover_products if m["direction"] == "増加"), None)
        if top_dec:
            facts_lines.append(
                f"減少額が最も大きかった{top_dec['name']}（SKU：{top_dec['base_code']}）は、販売数が{fmt_num(top_dec['prev_units'])}点から{fmt_num(top_dec['current_units'])}点に減少し、売上は{fmt_yen(abs(top_dec['diff_amount']))}減少しました。"
            )
        if top_inc:
            facts_lines.append(
                f"増加額が最も大きかった{top_inc['name']}（SKU：{top_inc['base_code']}）は、販売数が{fmt_num(top_inc['prev_units'])}点から{fmt_num(top_inc['current_units'])}点に増加し、売上は{fmt_yen(top_inc['diff_amount'])}増加しました。"
            )

    ad_breakdown_rows = [
        {
            "channel": "Amazon広告合計",
            "spend": cur_sales["ad_spend"],
            "ad_sales": cur_sales["ad_sales"],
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
            "store_id": "Amazon1+2",
            "store_display": "アマ1+2",
            "mall_name": "Amazon",
        },
        "kpi": {
            "sales_current": cur_sales["sales"],
            "sales_prev": prev_sales["sales"],
            "sales_yoy": yoy_sales_total,
            "sales_mtd": mtd_sales["sales"],
            "orders_current": cur_sales["shipped"],
            "orders_prev": prev_sales["shipped"],
            "orders_yoy": yoy_shipped_total,
            "aov_current": aov_cur,
            "aov_prev": aov_prev,
            "month_budget": month_budget,
            "ad_spend_current": cur_sales["ad_spend"],
            "ad_spend_prev": prev_sales["ad_spend"],
            "ad_spend_mtd": mtd_sales["ad_spend"],
            "ad_sales_current": cur_sales["ad_sales"],
            "ad_sales_prev": prev_sales["ad_sales"],
            "ad_sales_mtd": mtd_sales["ad_sales"],
            "roas_current": roas_cur,
            "roas_prev": roas_prev,
            "ad_rate_current": ad_rate_cur,
            "ad_rate_prev": ad_rate_prev,
        },
        "cur_per_store": cur_per_store,
        "campaign_summary": camp_cur,
        "ad_breakdown_rows": ad_breakdown_rows,
        "products": products,
        "top10_products": top10_products,
        "mover_products": mover_products,
        "alerts": alerts,
        "is_exportable": is_exportable,
        "auto_summary_lines": facts_lines,
        "auto_summary_text": "\n".join(facts_lines),
    }
