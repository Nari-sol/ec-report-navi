"""
販促レポートナビ - Streamlit アプリケーション（エントリーポイント）
"""

from __future__ import annotations

import datetime as dt
import html
import importlib
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional

_APP_DIR = str(Path(__file__).resolve().parent)
if _APP_DIR not in sys.path:
    sys.path.insert(0, _APP_DIR)
importlib.invalidate_caches()

import streamlit as st

from data import mock_data
from excel_exporter import export_monthly_excel, export_weekly_excel
from report_engine import (
    build_report as build_demo_report,
    format_number as demo_fmt_num,
    format_rate as demo_fmt_rate,
    format_signed_number as demo_fmt_snum,
    format_signed_rate as demo_fmt_srate,
    sort_product_rows as demo_sort_products,
)
from ys_parsers import FILE_TYPE_LABELS, YS_STORES, parse_uploaded_file
from rakuten_parsers import RAKUTEN_CSV_LABELS, parse_rakuten_csv
from rakuten_report_engine import build_rakuten_report
from amazon_parsers import AMAZON_FILE_LABELS, AMAZON_STORES, parse_amazon_file
from amazon_report_engine import build_amazon_report, generate_amazon_month_weeks
from yahoo_auction_parsers import (
    HEIBAI_STORES,
    SERI_STORES,
    YAHOO_AUCTION_FILE_LABELS,
    YAHOO_AUCTION_STORES,
    parse_ya_file,
)
from yahoo_auction_report_engine import build_ya_report
from ys_report_engine import (
    build_ys_report,
    fmt_date_ja,
    fmt_num,
    fmt_pct,
    fmt_yen,
    generate_month_weeks,
    get_month_range,
)

JST = dt.timezone(dt.timedelta(hours=9))


def _now_jst() -> dt.datetime:
    return dt.datetime.now(JST)


def _render_year_month_inputs(col_year, col_month, prefix: str) -> tuple[int, int]:
    now_jst = _now_jst()
    with col_year:
        year = int(
            st.number_input(
                "年",
                min_value=2020,
                max_value=2099,
                value=now_jst.year,
                step=1,
                format="%d",
                key=f"{prefix}_target_year",
            )
        )
    with col_month:
        month = int(
            st.selectbox(
                "月",
                options=list(range(1, 13)),
                index=now_jst.month - 1,
                format_func=lambda m: f"{m}月",
                key=f"{prefix}_target_month",
            )
        )
    return (year, month)


st.set_page_config(
    page_title="販促レポートナビ",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
      .block-container {
        padding-top: 1.0rem;
        padding-bottom: 1.5rem;
        max-width: 1360px;
      }
      .app-header {
        display: flex;
        align-items: center;
        justify-content: space-between;
        padding-bottom: 8px;
        margin-bottom: 10px;
        border-bottom: 1px solid #d1d5db;
      }
      .app-title-wrap {
        display: flex;
        align-items: center;
        gap: 10px;
      }
      .app-title {
        font-size: 20px;
        font-weight: 700;
        color: #111827;
        margin: 0;
      }
      .badge-sample {
        display: inline-block;
        padding: 2px 8px;
        font-size: 12px;
        font-weight: 600;
        color: #92400e;
        background-color: #fef3c7;
        border: 1px solid #f59e0b;
        border-radius: 3px;
      }
      .badge-prod {
        display: inline-block;
        padding: 2px 8px;
        font-size: 12px;
        font-weight: 600;
        color: #1e40af;
        background-color: #dbeafe;
        border: 1px solid #3b82f6;
        border-radius: 3px;
      }
      .header-sub {
        font-size: 12px;
        color: #6b7280;
      }
      .sec-heading {
        font-size: 14px;
        font-weight: 700;
        color: #111827;
        margin: 12px 0 6px;
        padding-left: 8px;
        border-left: 3px solid #1d4ed8;
      }
      .period-meta-bar {
        font-size: 13px;
        color: #374151;
        margin-bottom: 6px;
      }
      .kpi-strip {
        display: grid;
        grid-template-columns: repeat(5, minmax(0, 1fr));
        border: 1px solid #e5e7eb;
        background-color: #f9fafb;
        margin-bottom: 10px;
      }
      .kpi-cell {
        padding: 7px 10px;
        border-right: 1px solid #e5e7eb;
      }
      .kpi-cell:last-child {
        border-right: none;
      }
      .kpi-label {
        font-size: 11px;
        color: #6b7280;
        margin-bottom: 2px;
      }
      .kpi-value {
        font-size: 15px;
        font-weight: 700;
        color: #111827;
        font-variant-numeric: tabular-nums;
      }
      .summary-box {
        padding: 10px 14px;
        border: 1px solid #d1d5db;
        background-color: #ffffff;
        font-size: 14px;
        line-height: 1.65;
        color: #111827;
        margin-bottom: 8px;
      }
      .summary-box p {
        margin: 0 0 4px;
      }
      .summary-box p:last-child {
        margin-bottom: 0;
      }
      .biz-table {
        width: 100%;
        border-collapse: collapse;
        font-size: 13px;
        background-color: #ffffff;
      }
      .biz-table th,
      .biz-table td {
        border: 1px solid #e5e7eb;
        padding: 6px 10px;
        vertical-align: middle;
      }
      .biz-table th {
        background-color: #f8fafc;
        color: #374151;
        font-weight: 600;
        text-align: left;
        white-space: nowrap;
      }
      .biz-table th.num,
      .biz-table td.num {
        text-align: right;
        font-variant-numeric: tabular-nums;
        white-space: nowrap;
      }
      .biz-table tbody tr:hover {
        background-color: #f9fafb;
      }
      .biz-table tfoot td {
        background-color: #f8fafc;
        font-weight: 700;
        border-top: 2px solid #d1d5db;
      }
      .val-pos { color: #065f46; }
      .val-neg { color: #991b1b; }
      .ad-note {
        font-size: 12px;
        color: #6b7280;
        margin-top: 6px;
      }
    </style>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# Yahoo!ショッピング 実データモード用 セッション状態・入力保持
# ==============================================================================

DEFAULT_YS_INPUTS = {
    "author": "",
    "submit_date": dt.date.today().strftime("%Y/%m/%d"),
    # 週次
    "weekly_summary": "",
    "weekly_product_analysis": "",
    "weekly_last_actions": [{"action": "", "target": "", "status": "", "result": "", "decision": ""} for _ in range(5)],
    "weekly_next_actions": [{"issue": "", "action": "", "target": "", "deadline": "", "expected": "", "priority": ""} for _ in range(5)],
    "weekly_events": [{"name": "", "period": "", "target": "", "plan": "", "prep_deadline": "", "status": ""} for _ in range(5)],
    # 月次
    "monthly_grade": "",
    "monthly_conclusion": "",
    "monthly_carryover": "",
    "monthly_product_reasons": ["" for _ in range(10)],
    "monthly_ad_notes": [{"grade": "", "good": "", "bad": "", "next": ""} for _ in range(6)],
    "monthly_events": [{"name": "", "period": "", "aim": "", "detail": "", "target": "", "result": "", "grade": "", "learning": ""} for _ in range(5)],
    "monthly_next_target": "",
    "monthly_next_focus_items": "",
    "monthly_next_ad_policy": "",
    "monthly_next_theme": "",
    "monthly_next_actions": [{"issue": "", "action": "", "deadline": "", "target": "", "expected": "", "priority": ""} for _ in range(5)],
}


def _clone_default_inputs() -> Dict[str, Any]:
    import copy
    return copy.deepcopy(DEFAULT_YS_INPUTS)


def init_ys_session_state() -> None:
    if "ys_inputs_store" not in st.session_state:
        st.session_state["ys_inputs_store"] = {}
    if "ys_current_scope" not in st.session_state:
        st.session_state["ys_current_scope"] = None
    if "ys_file_store_overrides" not in st.session_state:
        st.session_state["ys_file_store_overrides"] = {}
    if "ys_parsed_cache" not in st.session_state:
        st.session_state["ys_parsed_cache"] = {}


def _load_ys_widgets_from_scope(scope_key: tuple) -> None:
    saved = st.session_state["ys_inputs_store"].get(scope_key)
    if saved is None:
        saved = _clone_default_inputs()
        st.session_state["ys_inputs_store"][scope_key] = saved

    st.session_state["ys_w_author"] = saved["author"]
    st.session_state["ys_w_submit_date"] = saved["submit_date"]
    st.session_state["ys_w_weekly_summary"] = saved["weekly_summary"]
    st.session_state["ys_w_weekly_prod"] = saved["weekly_product_analysis"]
    st.session_state["ys_w_monthly_grade"] = saved["monthly_grade"]
    st.session_state["ys_w_monthly_conclusion"] = saved["monthly_conclusion"]
    st.session_state["ys_w_monthly_carryover"] = saved["monthly_carryover"]
    st.session_state["ys_w_monthly_next_target"] = saved["monthly_next_target"]
    st.session_state["ys_w_monthly_next_focus"] = saved["monthly_next_focus_items"]
    st.session_state["ys_w_monthly_next_ad"] = saved["monthly_next_ad_policy"]
    st.session_state["ys_w_monthly_next_theme"] = saved["monthly_next_theme"]

    for i in range(5):
        la = saved["weekly_last_actions"][i]
        st.session_state[f"ys_w_la_act_{i}"] = la["action"]
        st.session_state[f"ys_w_la_tgt_{i}"] = la["target"]
        st.session_state[f"ys_w_la_st_{i}"] = la["status"]
        st.session_state[f"ys_w_la_res_{i}"] = la["result"]
        st.session_state[f"ys_w_la_dec_{i}"] = la["decision"]

        na = saved["weekly_next_actions"][i]
        st.session_state[f"ys_w_na_iss_{i}"] = na["issue"]
        st.session_state[f"ys_w_na_act_{i}"] = na["action"]
        st.session_state[f"ys_w_na_tgt_{i}"] = na["target"]
        st.session_state[f"ys_w_na_dl_{i}"] = na["deadline"]
        st.session_state[f"ys_w_na_exp_{i}"] = na["expected"]
        st.session_state[f"ys_w_na_pri_{i}"] = na["priority"]

        ev = saved["weekly_events"][i]
        st.session_state[f"ys_w_ev_nm_{i}"] = ev["name"]
        st.session_state[f"ys_w_ev_pr_{i}"] = ev["period"]
        st.session_state[f"ys_w_ev_tg_{i}"] = ev["target"]
        st.session_state[f"ys_w_ev_pl_{i}"] = ev["plan"]
        st.session_state[f"ys_w_ev_dl_{i}"] = ev["prep_deadline"]
        st.session_state[f"ys_w_ev_st_{i}"] = ev["status"]

    for i in range(10):
        st.session_state[f"ys_w_m_preason_{i}"] = saved["monthly_product_reasons"][i]

    for i in range(6):
        adn = saved["monthly_ad_notes"][i]
        st.session_state[f"ys_w_m_ad_gr_{i}"] = adn["grade"]
        st.session_state[f"ys_w_m_ad_gd_{i}"] = adn["good"]
        st.session_state[f"ys_w_m_ad_bd_{i}"] = adn["bad"]
        st.session_state[f"ys_w_m_ad_nx_{i}"] = adn["next"]

    for i in range(5):
        mev = saved["monthly_events"][i]
        st.session_state[f"ys_w_m_ev_nm_{i}"] = mev["name"]
        st.session_state[f"ys_w_m_ev_pr_{i}"] = mev["period"]
        st.session_state[f"ys_w_m_ev_am_{i}"] = mev["aim"]
        st.session_state[f"ys_w_m_ev_dt_{i}"] = mev["detail"]
        st.session_state[f"ys_w_m_ev_tg_{i}"] = mev["target"]
        st.session_state[f"ys_w_m_ev_rs_{i}"] = mev["result"]
        st.session_state[f"ys_w_m_ev_gr_{i}"] = mev["grade"]
        st.session_state[f"ys_w_m_ev_lr_{i}"] = mev["learning"]

        mna = saved["monthly_next_actions"][i]
        st.session_state[f"ys_w_m_na_iss_{i}"] = mna["issue"]
        st.session_state[f"ys_w_m_na_act_{i}"] = mna["action"]
        st.session_state[f"ys_w_m_na_dl_{i}"] = mna["deadline"]
        st.session_state[f"ys_w_m_na_tg_{i}"] = mna["target"]
        st.session_state[f"ys_w_m_na_exp_{i}"] = mna["expected"]
        st.session_state[f"ys_w_m_na_pri_{i}"] = mna["priority"]


def save_ys_widgets_to_scope(scope_key: tuple) -> None:
    saved = st.session_state["ys_inputs_store"].setdefault(scope_key, _clone_default_inputs())
    saved["author"] = st.session_state.get("ys_w_author", "")
    saved["submit_date"] = st.session_state.get("ys_w_submit_date", "")
    saved["weekly_summary"] = st.session_state.get("ys_w_weekly_summary", "")
    saved["weekly_product_analysis"] = st.session_state.get("ys_w_weekly_prod", "")
    saved["monthly_grade"] = st.session_state.get("ys_w_monthly_grade", "")
    saved["monthly_conclusion"] = st.session_state.get("ys_w_monthly_conclusion", "")
    saved["monthly_carryover"] = st.session_state.get("ys_w_monthly_carryover", "")
    saved["monthly_next_target"] = st.session_state.get("ys_w_monthly_next_target", "")
    saved["monthly_next_focus_items"] = st.session_state.get("ys_w_monthly_next_focus", "")
    saved["monthly_next_ad_policy"] = st.session_state.get("ys_w_monthly_next_ad", "")
    saved["monthly_next_theme"] = st.session_state.get("ys_w_monthly_next_theme", "")

    for i in range(5):
        saved["weekly_last_actions"][i] = {
            "action": st.session_state.get(f"ys_w_la_act_{i}", ""),
            "target": st.session_state.get(f"ys_w_la_tgt_{i}", ""),
            "status": st.session_state.get(f"ys_w_la_st_{i}", ""),
            "result": st.session_state.get(f"ys_w_la_res_{i}", ""),
            "decision": st.session_state.get(f"ys_w_la_dec_{i}", ""),
        }
        saved["weekly_next_actions"][i] = {
            "issue": st.session_state.get(f"ys_w_na_iss_{i}", ""),
            "action": st.session_state.get(f"ys_w_na_act_{i}", ""),
            "target": st.session_state.get(f"ys_w_na_tgt_{i}", ""),
            "deadline": st.session_state.get(f"ys_w_na_dl_{i}", ""),
            "expected": st.session_state.get(f"ys_w_na_exp_{i}", ""),
            "priority": st.session_state.get(f"ys_w_na_pri_{i}", ""),
        }
        saved["weekly_events"][i] = {
            "name": st.session_state.get(f"ys_w_ev_nm_{i}", ""),
            "period": st.session_state.get(f"ys_w_ev_pr_{i}", ""),
            "target": st.session_state.get(f"ys_w_ev_tg_{i}", ""),
            "plan": st.session_state.get(f"ys_w_ev_pl_{i}", ""),
            "prep_deadline": st.session_state.get(f"ys_w_ev_dl_{i}", ""),
            "status": st.session_state.get(f"ys_w_ev_st_{i}", ""),
        }

    for i in range(10):
        saved["monthly_product_reasons"][i] = st.session_state.get(f"ys_w_m_preason_{i}", "")

    for i in range(6):
        saved["monthly_ad_notes"][i] = {
            "grade": st.session_state.get(f"ys_w_m_ad_gr_{i}", ""),
            "good": st.session_state.get(f"ys_w_m_ad_gd_{i}", ""),
            "bad": st.session_state.get(f"ys_w_m_ad_bd_{i}", ""),
            "next": st.session_state.get(f"ys_w_m_ad_nx_{i}", ""),
        }

    for i in range(5):
        saved["monthly_events"][i] = {
            "name": st.session_state.get(f"ys_w_m_ev_nm_{i}", ""),
            "period": st.session_state.get(f"ys_w_m_ev_pr_{i}", ""),
            "aim": st.session_state.get(f"ys_w_m_ev_am_{i}", ""),
            "detail": st.session_state.get(f"ys_w_m_ev_dt_{i}", ""),
            "target": st.session_state.get(f"ys_w_m_ev_tg_{i}", ""),
            "result": st.session_state.get(f"ys_w_m_ev_rs_{i}", ""),
            "grade": st.session_state.get(f"ys_w_m_ev_gr_{i}", ""),
            "learning": st.session_state.get(f"ys_w_m_ev_lr_{i}", ""),
        }
        saved["monthly_next_actions"][i] = {
            "issue": st.session_state.get(f"ys_w_m_na_iss_{i}", ""),
            "action": st.session_state.get(f"ys_w_m_na_act_{i}", ""),
            "deadline": st.session_state.get(f"ys_w_m_na_dl_{i}", ""),
            "target": st.session_state.get(f"ys_w_m_na_tg_{i}", ""),
            "expected": st.session_state.get(f"ys_w_m_na_exp_{i}", ""),
            "priority": st.session_state.get(f"ys_w_m_na_pri_{i}", ""),
        }


def sync_ys_scope(new_scope: tuple) -> None:
    prev_scope = st.session_state.get("ys_current_scope")
    if prev_scope is not None and prev_scope != new_scope:
        save_ys_widgets_to_scope(prev_scope)
        _load_ys_widgets_from_scope(new_scope)
    elif prev_scope is None:
        _load_ys_widgets_from_scope(new_scope)
    st.session_state["ys_current_scope"] = new_scope


def _render_export_stop_alerts(report: Dict[str, Any], message: str) -> None:
    """Excel出力停止時に、赤いメッセージ直下へ「不足している資料」「対象店舗」「対象期間」「必要な対応」を表示する。"""
    if report.get("is_exportable", True):
        return
    alerts = report.get("alerts") or []
    st.error(message)
    if not alerts:
        return
    rows = [
        f"<tr>"
        f"<td>{html.escape(a.get('doc_type', ''))}</td>"
        f"<td>{html.escape(a.get('store', ''))}</td>"
        f"<td>{html.escape(a.get('period', ''))}</td>"
        f"<td>{html.escape(a.get('action') or a.get('impact', ''))}</td>"
        f"</tr>"
        for a in alerts
    ]
    st.markdown(
        "<table class='biz-table'><thead><tr>"
        "<th>不足している資料</th><th>対象店舗</th><th>対象期間</th><th>必要な対応</th>"
        f"</tr></thead><tbody>{''.join(rows)}</tbody></table>",
        unsafe_allow_html=True,
    )


def _assemble_store_data(parsed_items: List[Dict[str, Any]]) -> Dict[str, Any]:
    """
    アップロードされた全ファイルのパース結果を店舗別に統合する。
    同じファイルを再アップロードしても数値が倍にならないよう、毎回クリーンに構築する。
    商品別日次実績が複数ファイル（例：11月分＋12月分）ある場合は、(店舗, 日付)単位で上書き統合する。
    """
    store_data: Dict[str, Any] = {
        "product_daily": None,
        "product_daily_filename": "",
        "product_daily_sheets": [],
        "store_sales": {},
        "store_sales_filenames": {},
        "ads": {},
        "promo": {},
    }

    prod_filenames: List[str] = []
    prod_sheets: List[str] = []
    prod_by_store_date: Dict[str, Dict[dt.date, List[Dict[str, Any]]]] = {s: {} for s in YS_STORES}
    prod_acquired: Dict[str, set] = {s: set() for s in YS_STORES}
    prod_missing_date_errors: List[Dict[str, Any]] = []
    has_prod_file = False

    for item in parsed_items:
        ftype = item["file_type"]
        store = item["store"]
        data = item["data"]

        if ftype == "product_daily" and data:
            has_prod_file = True
            fname = item.get("filename", "")
            if fname and fname not in prod_filenames:
                prod_filenames.append(fname)
            for sn in item.get("sheetnames", []):
                if sn not in prod_sheets:
                    prod_sheets.append(sn)
            for st_id in YS_STORES:
                acq_dates = data.get("acquired_dates_by_store", {}).get(st_id, set())
                recs_for_date: Dict[dt.date, List[Dict[str, Any]]] = {d: [] for d in acq_dates}
                for rec in data.get("records_by_store", {}).get(st_id, []):
                    recs_for_date.setdefault(rec["date"], []).append(rec)
                for d in acq_dates:
                    prod_acquired[st_id].add(d)
                    prod_by_store_date[st_id][d] = recs_for_date.get(d, [])
            prod_missing_date_errors.extend(data.get("missing_date_errors", []))
        elif ftype == "store_sales" and store in YS_STORES and data:
            store_data["store_sales"][store] = data
            store_data["store_sales_filenames"][store] = item.get("filename", "")
        elif ftype in ("item_match", "solution_pkg", "pr_option") and store in YS_STORES and data is not None:
            store_data["ads"].setdefault(store, {})[ftype] = data
        elif ftype in ("line_sales", "coupon_summary", "anata_data") and store in YS_STORES and data is not None:
            store_data["promo"].setdefault(store, {})[ftype] = data
        elif ftype == "vip_stamp" and data:
            for st_id, vip_map in data.items():
                store_data["promo"].setdefault(st_id, {})["vip_stamp"] = vip_map

    if has_prod_file:
        merged_records: Dict[str, List[Dict[str, Any]]] = {s: [] for s in YS_STORES}
        for st_id in YS_STORES:
            for d in sorted(prod_by_store_date[st_id].keys()):
                merged_records[st_id].extend(prod_by_store_date[st_id][d])
        store_data["product_daily"] = {
            "records_by_store": merged_records,
            "acquired_dates_by_store": prod_acquired,
            "missing_date_errors": prod_missing_date_errors,
        }
        store_data["product_daily_filename"] = "、".join(prod_filenames)
        store_data["product_daily_sheets"] = prod_sheets

    return store_data


def _render_ys_top10_table(top10: List[Dict[str, Any]], compare_label: str) -> str:
    if not top10:
        return "<div class='ad-note'>対象期間の商品データがありません。</div>"
    rows = []
    for idx, p in enumerate(top10, 1):
        diff_cls = "val-pos" if (p["diff_amount"] or 0) > 0 else ("val-neg" if (p["diff_amount"] or 0) < 0 else "")
        rows.append(
            f"<tr>"
            f"<td class='num'>{idx}</td>"
            f"<td>{html.escape(p['base_code'])}</td>"
            f"<td>{html.escape(p['name'])}</td>"
            f"<td class='num'>{'算出不可' if p['current_sales'] is None else fmt_num(p['current_sales'])}</td>"
            f"<td class='num'>{'算出不可' if p['prev_sales'] is None else fmt_num(p['prev_sales'])}</td>"
            f"<td class='num {diff_cls}'>{'算出不可' if p['current_sales'] is None or p['prev_sales'] is None else fmt_pct(p['diff_rate'], signed=True)}</td>"
            f"<td class='num'>{'算出不可' if p['current_units'] is None else fmt_num(p['current_units'])}</td>"
            f"</tr>"
        )
    return (
        "<table class='biz-table'><thead><tr>"
        "<th class='num'>順位</th><th>商品コード</th><th>商品名</th>"
        "<th class='num'>当期売上 (円)</th>"
        f"<th class='num'>{html.escape(compare_label)}売上 (円)</th>"
        f"<th class='num'>{html.escape(compare_label)}比</th>"
        "<th class='num'>販売数</th>"
        f"</tr></thead><tbody>{''.join(rows)}</tbody></table>"
    )


def _render_ys_movers_table(movers: List[Dict[str, Any]], compare_label: str) -> str:
    if not movers:
        return "<div class='ad-note'>比較可能な変動商品データがありません（未取得日がある場合も算出不可となります）。</div>"
    rows = []
    for m in movers:
        cls = "val-pos" if m["direction"] == "増加" else "val-neg"
        rows.append(
            f"<tr>"
            f"<td class='{cls}'><strong>{html.escape(m['direction'])}</strong></td>"
            f"<td>{html.escape(m['base_code'])}</td>"
            f"<td>{html.escape(m['name'])}</td>"
            f"<td class='num'>{fmt_num(m['current_sales'])}</td>"
            f"<td class='num'>{fmt_num(m['prev_sales'])}</td>"
            f"<td class='num {cls}'>{'+' if (m['diff_amount'] or 0) > 0 else ''}{fmt_num(m['diff_amount'])}</td>"
            f"<td class='num'>{fmt_num(m['current_units'])}</td>"
            f"<td class='num'>{fmt_num(m['prev_units'])}</td>"
            f"</tr>"
        )
    return (
        "<table class='biz-table'><thead><tr>"
        "<th>区分</th><th>商品コード</th><th>商品名</th>"
        "<th class='num'>当期売上 (円)</th>"
        f"<th class='num'>{html.escape(compare_label)}売上 (円)</th>"
        "<th class='num'>増減額 (円)</th>"
        "<th class='num'>当期販売数</th>"
        f"<th class='num'>{html.escape(compare_label)}販売数</th>"
        f"</tr></thead><tbody>{''.join(rows)}</tbody></table>"
    )


def _render_ys_ad_table(ad_rows: List[Dict[str, Any]], ad_totals: Dict[str, float], kpi: Dict[str, Any]) -> str:
    rows = []
    total_spend = ad_totals["total_spend"]
    for r in ad_rows:
        share = (r["spend"] / total_spend) if total_spend > 0 else None
        rows.append(
            f"<tr>"
            f"<td>{html.escape(r['channel'])}</td>"
            f"<td class='num'>{fmt_num(r['spend'])}</td>"
            f"<td class='num'>{fmt_num(r['ad_sales']) if r['channel'] != 'PRオプション' else '―（集計対象外）'}</td>"
            f"<td class='num'>{fmt_pct(r['roas'])}</td>"
            f"<td class='num'>{fmt_pct(share)}</td>"
            f"</tr>"
        )
    return (
        "<table class='biz-table'><thead><tr>"
        "<th>広告施策</th><th class='num'>広告費 (円)</th><th class='num'>広告経由売上 (円)</th>"
        "<th class='num'>ROAS</th><th class='num'>広告費構成比</th>"
        f"</tr></thead><tbody>{''.join(rows)}</tbody>"
        "<tfoot><tr>"
        "<td>合計</td>"
        f"<td class='num'>{fmt_num(ad_totals['total_spend'])}</td>"
        f"<td class='num'>{fmt_num(ad_totals['total_ad_sales'])}</td>"
        f"<td class='num'>{fmt_pct(kpi['roas_current'])}</td>"
        "<td class='num'>100.0%</td>"
        "</tr></tfoot></table>"
        "<div class='ad-note'>※ PRオプションの「売上」は広告経由売上に含めていません。広告経由売上は店舗の総売上には加算していません。</div>"
    )


def render_ys_mode() -> None:
    init_ys_session_state()

    st.markdown(
        """
        <div class="app-header">
          <div class="app-title-wrap">
            <h1 class="app-title">販促レポートナビ</h1>
            <span class="badge-prod">Yahoo!ショッピング（YS1～5）</span>
          </div>
          <div class="header-sub">週次・月次 レポート自動集計・Excelひな形出力</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # 1. 上段：対象選択・担当者・提出日（対象店舗プルダウンなし・常にYS1～5合計）
    st.markdown('<div class="sec-heading">1. レポートの対象選択</div>', unsafe_allow_html=True)
    c_type, c_year, c_month, c_period, c_author, c_date = st.columns([0.9, 0.85, 0.75, 2.2, 1.0, 1.0])

    with c_type:
        period_label_ui = st.radio("集計単位", ["週次", "月次"], horizontal=True, key="ys_period_type")
    period_type = "weekly" if period_label_ui == "週次" else "monthly"

    selected_ym = _render_year_month_inputs(c_year, c_month, "ys")

    if period_type == "weekly":
        weeks = generate_month_weeks(selected_ym[0], selected_ym[1])
        week_map = {w["key"]: w for w in weeks}
        with c_period:
            selected_period_key = st.selectbox(
                "対象週",
                options=[w["key"] for w in weeks],
                format_func=lambda k: week_map[k]["label"],
                key=f"ys_week_{selected_ym[0]}_{selected_ym[1]}",
            )
        period_info = week_map[selected_period_key]
    else:
        period_info = get_month_range(selected_ym[0], selected_ym[1])
        with c_period:
            st.text_input("対象月", value=f"{period_info['label']}（{period_info['start_date']} ～ {period_info['end_date']}）", disabled=True)

    selected_store = "ALL"
    scope_key = (period_type, period_info["key"], selected_store)
    sync_ys_scope(scope_key)

    with c_author:
        st.text_input("担当者", key="ys_w_author", on_change=save_ys_widgets_to_scope, args=(scope_key,))
    with c_date:
        st.text_input("提出日", key="ys_w_submit_date", on_change=save_ys_widgets_to_scope, args=(scope_key,))

    compare_label = "前週" if period_type == "weekly" else "前月"
    st.markdown(
        f"<div class='period-meta-bar'>対象期間：<strong>{fmt_date_ja(period_info['start_date'])} ～ {fmt_date_ja(period_info['end_date'])}</strong>"
        f" ／ {compare_label}比較：<strong>{fmt_date_ja(period_info['prev_start'])} ～ {fmt_date_ja(period_info['prev_end'])}</strong></div>",
        unsafe_allow_html=True,
    )

    # 2. ファイル取込（折りたたみ可能）
    uploaded_files = st.session_state.get("ys_uploaded_files_ref")
    with st.expander("2. 実績ファイルの取込・読込結果（取込後は折りたためます）", expanded=True):
        files = st.file_uploader(
            "日次商品実績・店舗売上管理表・広告/販促Excelをまとめて選択してください（複数選択可）",
            type=["xlsx", "xls"],
            accept_multiple_files=True,
            key="ys_multi_uploader",
        )
        st.session_state["ys_uploaded_files_ref"] = files

        parsed_items: List[Dict[str, Any]] = []
        if files:
            st.caption("読込結果（ファイル名末尾の記号に依存せず、シート名・見出しで種類を自動判定しています）")
            for f in files:
                raw_bytes = f.getvalue()
                cache_key = (f.name, len(raw_bytes))
                if cache_key not in st.session_state["ys_parsed_cache"]:
                    st.session_state["ys_parsed_cache"][cache_key] = parse_uploaded_file(raw_bytes, f.name)
                base_parsed = st.session_state["ys_parsed_cache"][cache_key]
                ftype = base_parsed["file_type"]

                # ファイル内で店舗を特定できない場合は画面で指定可能にする
                needs_store_select = ftype in ("store_sales", "item_match", "solution_pkg", "pr_option", "line_sales", "coupon_summary", "anata_data")
                c1, c2, c3, c4 = st.columns([2.4, 1.5, 1.4, 1.4])
                with c1:
                    st.write(f.name)
                with c2:
                    st.write(FILE_TYPE_LABELS.get(ftype, ftype))
                with c3:
                    if needs_store_select:
                        default_st = st.session_state["ys_file_store_overrides"].get(f.name) or base_parsed["store"] or "YS1"
                        idx_st = YS_STORES.index(default_st) if default_st in YS_STORES else 0
                        chosen_st = st.selectbox(
                            f"店舗指定({f.name})",
                            options=YS_STORES,
                            index=idx_st,
                            key=f"ys_fstore_{f.name}",
                            label_visibility="collapsed",
                        )
                        st.session_state["ys_file_store_overrides"][f.name] = chosen_st
                        resolved_store = chosen_st
                    else:
                        resolved_store = base_parsed["store"]
                        st.write(resolved_store or "―")
                with c4:
                    st.write("読込済み" if ftype != "unknown" else "未対応形式")

                parsed_items.append({**base_parsed, "store": resolved_store, "filename": f.name})
        else:
            st.info("実績ファイルがまだ取り込まれていません。上の欄からExcelファイルを選択してください。")


    store_data = _assemble_store_data(parsed_items)
    report = build_ys_report(store_data, period_type, period_info, selected_store)
    pstatus = report["product_status"]

    # 日付空欄エラー・未取得日アラート
    if pstatus["missing_date_errors"]:
        errs = "、".join(f"{e['sheet']}シート {e['row']}行目" for e in pstatus["missing_date_errors"][:10])
        st.error(f"商品明細があるのにA列（日付）が空欄の行があります：{errs}")

    if pstatus["missing_notices"]:
        with st.container():
            st.warning("商品別データに未登録日があります（不足の影響を受ける商品指標は「算出不可」とし、0円扱いにはしません）")
            for n in pstatus["missing_notices"][:15]:
                st.caption(f"・{n['message']}")

    # 3. 実績表示（KPI・要約・根拠明細）
    st.markdown('<div class="sec-heading">3. 実績サマリー・自動要約</div>', unsafe_allow_html=True)
    kpi = report["kpi"]
    st.markdown(
        f"""
        <div class="kpi-strip">
          <div class="kpi-cell">
            <div class="kpi-label">店舗売上（売上管理表）</div>
            <div class="kpi-value">{fmt_yen(kpi['sales_current'])}</div>
          </div>
          <div class="kpi-cell">
            <div class="kpi-label">{html.escape(compare_label)}売上 / 注文数</div>
            <div class="kpi-value">{fmt_yen(kpi['sales_prev'])} / {fmt_num(kpi['orders_current'])}件</div>
          </div>
          <div class="kpi-cell">
            <div class="kpi-label">月予算（進捗/達成率）</div>
            <div class="kpi-value">{fmt_yen(kpi['month_budget'])}</div>
          </div>
          <div class="kpi-cell">
            <div class="kpi-label">広告費合計</div>
            <div class="kpi-value">{fmt_yen(kpi['ad_spend_current'])}</div>
          </div>
          <div class="kpi-cell">
            <div class="kpi-label">広告経由売上 / ROAS / 広告費率</div>
            <div class="kpi-value">{fmt_yen(kpi['ad_sales_current'])} / {fmt_pct(kpi['roas_current'])} / {fmt_pct(kpi['ad_rate_current'])}</div>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    summary_html = "".join(f"<p>{html.escape(line)}</p>" for line in report["auto_summary_lines"])
    st.markdown(f"<div class='summary-box'>{summary_html}</div>", unsafe_allow_html=True)

    # 根拠明細
    st.markdown('<div class="sec-heading">4. 根拠明細</div>', unsafe_allow_html=True)
    detail_view = st.radio(
        "明細切替",
        options=["売上TOP10", "大幅変動商品", "全商品・元コード内訳", "広告・販促内訳"],
        horizontal=True,
        key="ys_detail_view",
        label_visibility="collapsed",
    )

    if detail_view == "売上TOP10":
        st.markdown(_render_ys_top10_table(report["top10_products"], compare_label), unsafe_allow_html=True)
    elif detail_view == "大幅変動商品":
        st.markdown(_render_ys_movers_table(report["mover_products"], compare_label), unsafe_allow_html=True)
    elif detail_view == "全商品・元コード内訳":
        if not report["products"]:
            st.info("商品別日次実績を読み込むと、集約商品コード別の元コード・店舗別内訳が表示されます。")
        else:
            all_sorted = sorted(
                report["products"],
                key=lambda p: (p["current_sales"] if p["current_sales"] is not None else -1.0, p["base_code"]),
                reverse=True,
            )
            sel_code = st.selectbox(
                "内訳を確認する集約商品コード",
                options=[p["base_code"] for p in all_sorted],
                format_func=lambda c: next(f"{p['base_code']}｜{p['name']}" for p in all_sorted if p["base_code"] == c),
                key="ys_inspect_code",
            )
            target_p = next(p for p in all_sorted if p["base_code"] == sel_code)
            st.write(f"**元の商品コード**: {', '.join(target_p['raw_codes']) or '―'}")
            sb_rows = []
            for st_id, vals in sorted(target_p["store_breakdown"].items()):
                sb_rows.append(
                    f"<tr><td>{st_id}</td>"
                    f"<td class='num'>{fmt_num(vals['current_units'])}</td>"
                    f"<td class='num'>{fmt_num(vals['current_sales'])}</td>"
                    f"<td class='num'>{fmt_num(vals['prev_units'])}</td>"
                    f"<td class='num'>{fmt_num(vals['prev_sales'])}</td></tr>"
                )
            st.markdown(
                "<table class='biz-table'><thead><tr>"
                "<th>店舗</th><th class='num'>当期販売数</th><th class='num'>当期売上 (円)</th>"
                f"<th class='num'>{compare_label}販売数</th><th class='num'>{compare_label}売上 (円)</th>"
                f"</tr></thead><tbody>{''.join(sb_rows)}</tbody></table>",
                unsafe_allow_html=True,
            )
    else:
        st.markdown(
            _render_ys_ad_table(report["ad_breakdown_rows"], report["ad_breakdown"], kpi),
            unsafe_allow_html=True,
        )
        promo = report["promo_summary"]
        st.markdown("**その他販促実績（広告KPI合計とは分離して表示）**")
        p1, p2, p3, p4 = st.columns(4)
        with p1:
            line = promo["line"]
            st.metric("LINE経由売上", fmt_yen(line["sales"]) if line["has_data"] else "―", f"注文 {fmt_num(line['orders'])}件" if line["has_data"] else None)
        with p2:
            anata = promo["anata"]
            st.metric("あなたいでーた売上", fmt_yen(anata["sales"]) if anata["has_data"] else "―", f"注文 {fmt_num(anata['orders'])}件" if anata["has_data"] else None)
        with p3:
            if period_type == "monthly" and promo["coupon"]:
                cp = promo["coupon"]
                st.metric("月次クーポン売上", fmt_yen(cp["sales"]) if cp["has_data"] else "―", f"割引額 {fmt_yen(cp['discount'])}" if cp["has_data"] else None)
            else:
                st.metric("クーポン実績", "月次のみ集計", "週次には含めません")
        with p4:
            vip = promo["vip"]
            st.metric("VIP会員数（月単位）", f"{fmt_num(vip['members'])}人" if vip["has_data"] else "―", f"1個 {fmt_num(vip['stamp1'])}人" if vip["has_data"] else None)

    # 5. 担当者入力欄（週次／月次でひな形に対応）
    st.markdown('<div class="sec-heading">5. 担当者入力欄（ひな形連動）</div>', unsafe_allow_html=True)
    st.caption(f"入力保持対象：{report['meta']['store_display']} ／ {report['meta']['period_label']}（別の店舗・期間に切り替えても混ざらず保持されます）")

    if period_type == "weekly":
        c_sum, c_prd = st.columns(2)
        with c_sum:
            st.text_area("総括（事実→原因）※出力時は自動事実の後に段落分けで追記されます", key="ys_w_weekly_summary", height=110, on_change=save_ys_widgets_to_scope, args=(scope_key,))
        with c_prd:
            st.text_area("商品分析（伸長・悪化の理由）", key="ys_w_weekly_prod", height=110, on_change=save_ys_widgets_to_scope, args=(scope_key,))

        with st.expander("先週アクション振り返り・来週の改善アクション・イベント予定を入力する", expanded=False):
            st.markdown("**4. 先週アクションの振り返り**")
            for i in range(5):
                cols = st.columns([2.0, 1.5, 1.0, 2.0, 1.5])
                cols[0].text_input(f"施策{i+1}", key=f"ys_w_la_act_{i}", placeholder="先週予定した施策", label_visibility="collapsed", on_change=save_ys_widgets_to_scope, args=(scope_key,))
                cols[1].text_input(f"対象{i+1}", key=f"ys_w_la_tgt_{i}", placeholder="対象商品/領域", label_visibility="collapsed", on_change=save_ys_widgets_to_scope, args=(scope_key,))
                cols[2].selectbox(f"状況{i+1}", ["", "未着手", "対応中", "完了", "見送り"], key=f"ys_w_la_st_{i}", label_visibility="collapsed", on_change=save_ys_widgets_to_scope, args=(scope_key,))
                cols[3].text_input(f"結果{i+1}", key=f"ys_w_la_res_{i}", placeholder="結果（数値・事実）", label_visibility="collapsed", on_change=save_ys_widgets_to_scope, args=(scope_key,))
                cols[4].text_input(f"判断{i+1}", key=f"ys_w_la_dec_{i}", placeholder="継続/修正判断", label_visibility="collapsed", on_change=save_ys_widgets_to_scope, args=(scope_key,))

            st.markdown("**5. 来週の改善アクション**")
            for i in range(5):
                cols = st.columns([1.5, 2.0, 1.2, 1.0, 1.5, 0.9])
                cols[0].text_input(f"課題{i+1}", key=f"ys_w_na_iss_{i}", placeholder="課題", label_visibility="collapsed", on_change=save_ys_widgets_to_scope, args=(scope_key,))
                cols[1].text_input(f"具体策{i+1}", key=f"ys_w_na_act_{i}", placeholder="具体的な施策", label_visibility="collapsed", on_change=save_ys_widgets_to_scope, args=(scope_key,))
                cols[2].text_input(f"対象{i+1}", key=f"ys_w_na_tgt_{i}", placeholder="対象商品", label_visibility="collapsed", on_change=save_ys_widgets_to_scope, args=(scope_key,))
                cols[3].text_input(f"期限{i+1}", key=f"ys_w_na_dl_{i}", placeholder="期限", label_visibility="collapsed", on_change=save_ys_widgets_to_scope, args=(scope_key,))
                cols[4].text_input(f"変化{i+1}", key=f"ys_w_na_exp_{i}", placeholder="期待する変化", label_visibility="collapsed", on_change=save_ys_widgets_to_scope, args=(scope_key,))
                cols[5].selectbox(f"優先{i+1}", ["", "高", "中", "低"], key=f"ys_w_na_pri_{i}", label_visibility="collapsed", on_change=save_ys_widgets_to_scope, args=(scope_key,))

            st.markdown("**6. モールイベント／販促予定**")
            for i in range(5):
                cols = st.columns([1.6, 1.2, 1.2, 1.8, 1.0, 1.0])
                cols[0].text_input(f"イベント{i+1}", key=f"ys_w_ev_nm_{i}", placeholder="イベント名", label_visibility="collapsed", on_change=save_ys_widgets_to_scope, args=(scope_key,))
                cols[1].text_input(f"期間{i+1}", key=f"ys_w_ev_pr_{i}", placeholder="期間", label_visibility="collapsed", on_change=save_ys_widgets_to_scope, args=(scope_key,))
                cols[2].text_input(f"対象{i+1}", key=f"ys_w_ev_tg_{i}", placeholder="対象商品", label_visibility="collapsed", on_change=save_ys_widgets_to_scope, args=(scope_key,))
                cols[3].text_input(f"予定{i+1}", key=f"ys_w_ev_pl_{i}", placeholder="実施予定", label_visibility="collapsed", on_change=save_ys_widgets_to_scope, args=(scope_key,))
                cols[4].text_input(f"準備{i+1}", key=f"ys_w_ev_dl_{i}", placeholder="準備期限", label_visibility="collapsed", on_change=save_ys_widgets_to_scope, args=(scope_key,))
                cols[5].selectbox(f"状態{i+1}", ["", "未着手", "対応中", "完了", "見送り"], key=f"ys_w_ev_st_{i}", label_visibility="collapsed", on_change=save_ys_widgets_to_scope, args=(scope_key,))
    else:
        c_g, c_c, c_o = st.columns([0.8, 2.2, 2.2])
        with c_g:
            st.selectbox("総合評価", ["", "A", "B", "C", "D"], key="ys_w_monthly_grade", on_change=save_ys_widgets_to_scope, args=(scope_key,))
        with c_c:
            st.text_area("月間総括（今月の結論）※出力時は自動事実の後に段落分けで追記", key="ys_w_monthly_conclusion", height=110, on_change=save_ys_widgets_to_scope, args=(scope_key,))
        with c_o:
            st.text_area("来月へ持ち越す課題", key="ys_w_monthly_carryover", height=110, on_change=save_ys_widgets_to_scope, args=(scope_key,))

        with st.expander("重点商品理由・広告評価・イベント振り返り・来月方針を入力する", expanded=False):
            st.markdown("**重点商品の判断理由（最大10件）**")
            for i in range(min(5, len(report["mover_products"]))):
                mv = report["mover_products"][i]
                st.text_input(f"{mv['direction']}｜{mv['name']}（{mv['base_code']}）の判断/理由", key=f"ys_w_m_preason_{i}", on_change=save_ys_widgets_to_scope, args=(scope_key,))

            st.markdown("**広告評価（アイテムマッチ／ソリューションパッケージ／PRオプション）**")
            for i, ad_row in enumerate(report["ad_breakdown_rows"]):
                cols = st.columns([1.4, 0.8, 1.8, 1.8, 1.8])
                cols[0].write(ad_row["channel"])
                cols[1].selectbox(f"評価{i}", ["", "A", "B", "C", "D"], key=f"ys_w_m_ad_gr_{i}", label_visibility="collapsed", on_change=save_ys_widgets_to_scope, args=(scope_key,))
                cols[2].text_input(f"良{i}", key=f"ys_w_m_ad_gd_{i}", placeholder="良かった点", label_visibility="collapsed", on_change=save_ys_widgets_to_scope, args=(scope_key,))
                cols[3].text_input(f"悪{i}", key=f"ys_w_m_ad_bd_{i}", placeholder="悪かった点", label_visibility="collapsed", on_change=save_ys_widgets_to_scope, args=(scope_key,))
                cols[4].text_input(f"次{i}", key=f"ys_w_m_ad_nx_{i}", placeholder="来月の対応", label_visibility="collapsed", on_change=save_ys_widgets_to_scope, args=(scope_key,))

            st.markdown("**来月方針**")
            fc1, fc2, fc3, fc4 = st.columns(4)
            fc1.text_input("来月売上目標", key="ys_w_monthly_next_target", on_change=save_ys_widgets_to_scope, args=(scope_key,))
            fc2.text_input("重点商品", key="ys_w_monthly_next_focus", on_change=save_ys_widgets_to_scope, args=(scope_key,))
            fc3.text_input("広告方針", key="ys_w_monthly_next_ad", on_change=save_ys_widgets_to_scope, args=(scope_key,))
            fc4.text_input("最大テーマ", key="ys_w_monthly_next_theme", on_change=save_ys_widgets_to_scope, args=(scope_key,))

    # 6. Excel出力（必須データ不足時は出力停止）
    st.divider()
    save_ys_widgets_to_scope(scope_key)
    current_inputs = st.session_state["ys_inputs_store"][scope_key]

    _render_export_stop_alerts(report, "必要な資料が不足しているため、Excel出力を停止しています。")

    is_ys_exportable = report.get("is_exportable", True)
    if is_ys_exportable:
        if period_type == "weekly":
            excel_bytes = export_weekly_excel(report, current_inputs)
            out_filename = f"週次レポート_YS1-5_{period_info['key']}.xlsx"
        else:
            excel_bytes = export_monthly_excel(report, current_inputs)
            out_filename = f"月次レポート_YS1-5_{period_info['key']}.xlsx"
    else:
        excel_bytes = b""
        out_filename = f"{'週次' if period_type == 'weekly' else '月次'}レポート_YS1-5_{period_info['key']}.xlsx"

    dl_col, info_col = st.columns([1.8, 5.0])
    with dl_col:
        st.download_button(
            label="Excel出力",
            data=excel_bytes,
            file_name=out_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            disabled=not is_ys_exportable,
            use_container_width=True,
        )
    with info_col:
        if is_ys_exportable:
            st.caption(f"出力ファイル：{out_filename}（既存の数式・書式・入力ガイド・リスト・プルダウンを保持して出力します）")
        else:
            st.caption("不足している必須資料を取り込むと、Excel出力ボタンが有効になります。")


# ==============================================================================
# 既存デモモード（架空サンプルデータ：Amazon / 楽天 / Yahoo!）
# ==============================================================================

def _demo_init_state() -> None:
    if "comments_store" not in st.session_state:
        st.session_state["comments_store"] = {}
    if "current_scope_key" not in st.session_state:
        st.session_state["current_scope_key"] = None
    if "input_factor" not in st.session_state:
        st.session_state["input_factor"] = ""
    if "input_next_action" not in st.session_state:
        st.session_state["input_next_action"] = ""


def _demo_save_comments(scope_key: tuple) -> None:
    st.session_state["comments_store"][scope_key] = {
        "factor": st.session_state.get("input_factor", ""),
        "next_action": st.session_state.get("input_next_action", ""),
    }


def _demo_sync_comments(new_scope_key: tuple) -> None:
    prev = st.session_state.get("current_scope_key")
    if prev is not None and prev != new_scope_key:
        _demo_save_comments(prev)
        saved = st.session_state["comments_store"].get(new_scope_key, {"factor": "", "next_action": ""})
        st.session_state["input_factor"] = saved["factor"]
        st.session_state["input_next_action"] = saved["next_action"]
    elif prev is None:
        saved = st.session_state["comments_store"].get(new_scope_key, {"factor": "", "next_action": ""})
        st.session_state["input_factor"] = saved["factor"]
        st.session_state["input_next_action"] = saved["next_action"]
    st.session_state["current_scope_key"] = new_scope_key


def render_demo_mode() -> None:
    _demo_init_state()

    st.markdown(
        """
        <div class="app-header">
          <div class="app-title-wrap">
            <h1 class="app-title">販促レポートナビ</h1>
            <span class="badge-sample">サンプルデータ（架空デモ）</span>
          </div>
          <div class="header-sub">他モールを含む画面操作デモ（実データとは混在しません）</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown('<div class="sec-heading">1. レポートの対象選択</div>', unsafe_allow_html=True)
    col_type, col_period, col_mall, col_store = st.columns([1.1, 2.3, 1.3, 1.5])
    with col_type:
        period_type_label = st.radio("集計単位", ["週次", "月次"], horizontal=True, key="ui_period_type")
    period_type = "weekly" if period_type_label == "週次" else "monthly"

    period_options = mock_data.PERIODS[period_type]
    period_labels = {p["key"]: p["label"] for p in period_options}
    with col_period:
        period_key = st.selectbox("対象期間", [p["key"] for p in period_options], format_func=lambda k: period_labels[k], key=f"ui_period_{period_type}")

    mall_options = mock_data.MALLS
    mall_labels = {m["id"]: m["name"] for m in mall_options}
    with col_mall:
        mall_id = st.selectbox("モール", [m["id"] for m in mall_options], format_func=lambda m_id: mall_labels[m_id], key="ui_mall")

    selected_mall = next(m for m in mall_options if m["id"] == mall_id)
    store_options = [{"id": "all", "name": "全店舗"}] + selected_mall["stores"]
    store_labels = {s["id"]: s["name"] for s in store_options}
    with col_store:
        store_id = st.selectbox("対象店舗", [s["id"] for s in store_options], format_func=lambda s_id: store_labels[s_id], key=f"ui_store_{mall_id}")

    report = build_demo_report(mock_data, period_type, period_key, mall_id, store_id)
    meta = report["meta"]
    summary = report["summary"]

    st.markdown(f"<div class='period-meta-bar'>対象期間：<strong>{html.escape(meta['period_label'])}</strong> ／ 比較（{html.escape(meta['compare_type_label'])}）：{html.escape(meta['compare_label'])}</div>", unsafe_allow_html=True)
    summary_paragraphs = "".join(f"<p>{html.escape(line)}</p>" for line in summary["lines"])
    st.markdown(f"<div class='summary-box'>{summary_paragraphs}</div>", unsafe_allow_html=True)

    detail_tab = st.radio("明細切替", ["店舗別", "商品別", "広告別"], horizontal=True, key="ui_detail_tab", label_visibility="collapsed")
    if detail_tab == "店舗別":
        rows = [
            f"<tr><td>{html.escape(r['store_name'])}</td><td class='num'>{demo_fmt_num(r['budget'])}</td><td class='num'>{demo_fmt_num(r['sales'])}</td><td class='num'>{demo_fmt_rate(r['budget_rate'])}</td><td class='num'>{demo_fmt_num(r['compare_sales'])}</td><td class='num'>{demo_fmt_snum(r['diff_amount'])}</td><td class='num'>{demo_fmt_srate(r['diff_rate'])}</td></tr>"
            for r in report["store_rows"]
        ]
        st.markdown(f"<table class='biz-table'><thead><tr><th>店舗名</th><th class='num'>予算</th><th class='num'>売上</th><th class='num'>達成率</th><th class='num'>{meta['compare_type_label']}売上</th><th class='num'>増減額</th><th class='num'>増減率</th></tr></thead><tbody>{''.join(rows)}</tbody></table>", unsafe_allow_html=True)
    elif detail_tab == "商品別":
        sorted_rows = demo_sort_products(report["product_rows"], "sales_diff", True)
        rows = [
            f"<tr><td>{html.escape(r['sku'])}</td><td>{html.escape(r['name'])}</td><td class='num'>{demo_fmt_num(r['current_units'])}</td><td class='num'>{demo_fmt_num(r['current_sales'])}</td><td class='num'>{demo_fmt_num(r['compare_units'])}</td><td class='num'>{demo_fmt_num(r['compare_sales'])}</td><td class='num'>{demo_fmt_snum(r['sales_diff'])}</td><td class='num'>{demo_fmt_srate(r['sales_diff_rate'])}</td></tr>"
            for r in sorted_rows
        ]
        st.markdown(f"<table class='biz-table'><thead><tr><th>SKU</th><th>商品名</th><th class='num'>当期販売数</th><th class='num'>当期売上</th><th class='num'>{meta['compare_type_label']}販売数</th><th class='num'>{meta['compare_type_label']}売上</th><th class='num'>売上増減額</th><th class='num'>増減率</th></tr></thead><tbody>{''.join(rows)}</tbody></table>", unsafe_allow_html=True)
    else:
        rows = [
            f"<tr><td>{html.escape(r['store_name'])}</td><td class='num'>{demo_fmt_num(r['ad_spend'])}</td><td class='num'>{demo_fmt_num(r['clicks'])}</td><td class='num'>{demo_fmt_num(r['ad_orders'])}</td><td class='num'>{demo_fmt_num(r['ad_sales'])}</td></tr>"
            for r in report["ad_rows"]
        ]
        st.markdown(f"<table class='biz-table'><thead><tr><th>店舗名</th><th class='num'>広告費</th><th class='num'>クリック数</th><th class='num'>広告経由注文数</th><th class='num'>広告経由売上</th></tr></thead><tbody>{''.join(rows)}</tbody></table>", unsafe_allow_html=True)

    scope_key = (period_type, period_key, mall_id, store_id)
    _demo_sync_comments(scope_key)
    st.markdown('<div class="sec-heading">5. 担当者の記入欄</div>', unsafe_allow_html=True)
    c_f, c_n = st.columns(2)
    c_f.text_area("要因・評価", key="input_factor", height=100, on_change=_demo_save_comments, args=(scope_key,))
    c_n.text_area("次の対応", key="input_next_action", height=100, on_change=_demo_save_comments, args=(scope_key,))


# ==============================================================================
# 楽天市場 実データ作成モード
# ==============================================================================

def _rk_init_session_state() -> None:
    if "rk_csv_store" not in st.session_state:
        st.session_state["rk_csv_store"] = {}
    if "rk_inputs_store" not in st.session_state:
        st.session_state["rk_inputs_store"] = {}
    if "rk_current_scope" not in st.session_state:
        st.session_state["rk_current_scope"] = None


def _rk_load_widgets(scope_key: tuple) -> None:
    saved = st.session_state["rk_inputs_store"].get(scope_key)
    if saved is None:
        saved = _clone_default_inputs()
        st.session_state["rk_inputs_store"][scope_key] = saved

    st.session_state["rk_w_author"] = saved["author"]
    st.session_state["rk_w_submit_date"] = saved["submit_date"]
    st.session_state["rk_w_weekly_summary"] = saved["weekly_summary"]
    st.session_state["rk_w_weekly_prod"] = saved["weekly_product_analysis"]
    st.session_state["rk_w_monthly_grade"] = saved["monthly_grade"]
    st.session_state["rk_w_monthly_conclusion"] = saved["monthly_conclusion"]
    st.session_state["rk_w_monthly_carryover"] = saved["monthly_carryover"]
    st.session_state["rk_w_monthly_next_target"] = saved["monthly_next_target"]
    st.session_state["rk_w_monthly_next_focus"] = saved["monthly_next_focus_items"]
    st.session_state["rk_w_monthly_next_ad"] = saved["monthly_next_ad_policy"]
    st.session_state["rk_w_monthly_next_theme"] = saved["monthly_next_theme"]


def _rk_save_widgets(scope_key: tuple) -> None:
    saved = st.session_state["rk_inputs_store"].setdefault(scope_key, _clone_default_inputs())
    saved["author"] = st.session_state.get("rk_w_author", "")
    saved["submit_date"] = st.session_state.get("rk_w_submit_date", "")
    saved["weekly_summary"] = st.session_state.get("rk_w_weekly_summary", "")
    saved["weekly_product_analysis"] = st.session_state.get("rk_w_weekly_prod", "")
    saved["monthly_grade"] = st.session_state.get("rk_w_monthly_grade", "")
    saved["monthly_conclusion"] = st.session_state.get("rk_w_monthly_conclusion", "")
    saved["monthly_carryover"] = st.session_state.get("rk_w_monthly_carryover", "")
    saved["monthly_next_target"] = st.session_state.get("rk_w_monthly_next_target", "")
    saved["monthly_next_focus_items"] = st.session_state.get("rk_w_monthly_next_focus", "")
    saved["monthly_next_ad_policy"] = st.session_state.get("rk_w_monthly_next_ad", "")
    saved["monthly_next_theme"] = st.session_state.get("rk_w_monthly_next_theme", "")


def _rk_sync_scope(new_scope: tuple) -> None:
    prev = st.session_state.get("rk_current_scope")
    if prev is not None and prev != new_scope:
        _rk_save_widgets(prev)
        _rk_load_widgets(new_scope)
    elif prev is None:
        _rk_load_widgets(new_scope)
    st.session_state["rk_current_scope"] = new_scope


def _render_rk_ad_table(ad_rows: List[Dict[str, Any]], cur_agg: Dict[str, Any], kpi: Dict[str, Any]) -> str:
    rows = []
    total_spend = cur_agg["ad_spend"]
    for r in ad_rows:
        share = (r["spend"] / total_spend) if (r["spend"] is not None and total_spend) else None
        rows.append(
            f"<tr>"
            f"<td>{html.escape(r['channel'])}</td>"
            f"<td class='num'>{fmt_num(r['spend'])}</td>"
            f"<td class='num'>{fmt_num(r['ad_sales'])}</td>"
            f"<td class='num'>{fmt_pct(r['roas'])}</td>"
            f"<td class='num'>{fmt_pct(share)}</td>"
            f"</tr>"
        )
    return (
        "<table class='biz-table'><thead><tr>"
        "<th>広告媒体</th><th class='num'>広告費 (円)</th><th class='num'>広告経由売上 (円)</th>"
        "<th class='num'>ROAS</th><th class='num'>広告費構成比</th>"
        f"</tr></thead><tbody>{''.join(rows)}</tbody>"
        "<tfoot><tr>"
        "<td>合計</td>"
        f"<td class='num'>{fmt_num(cur_agg['ad_spend'])}</td>"
        f"<td class='num'>{fmt_num(cur_agg['ad_sales'])}</td>"
        f"<td class='num'>{fmt_pct(kpi['roas_current'])}</td>"
        f"<td class='num'>{'100.0%' if cur_agg['ad_spend'] is not None else '―'}</td>"
        "</tr></tfoot></table>"
        "<div class='ad-note'>※ 広告経由売上は店舗の総売上には加算していません。</div>"
    )


def render_rakuten_mode() -> None:
    _rk_init_session_state()

    st.markdown(
        """
        <div class="app-header">
          <div class="app-title-wrap">
            <h1 class="app-title">販促レポートナビ</h1>
            <span class="badge-prod">楽天市場</span>
          </div>
          <div class="header-sub">週次・月次 CSV直接取込・自動集計・Excelひな形出力</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # 1. 上段：対象選択・担当者・提出日
    st.markdown('<div class="sec-heading">1. レポートの対象選択</div>', unsafe_allow_html=True)
    c_type, c_year, c_month, c_period, c_author, c_date = st.columns([0.9, 0.85, 0.75, 2.2, 1.0, 1.0])

    with c_type:
        period_label_ui = st.radio("集計単位", ["週次", "月次"], horizontal=True, key="rk_period_type")
    period_type = "weekly" if period_label_ui == "週次" else "monthly"

    selected_ym = _render_year_month_inputs(c_year, c_month, "rk")

    if period_type == "weekly":
        weeks = generate_month_weeks(selected_ym[0], selected_ym[1])
        week_map = {w["key"]: w for w in weeks}
        with c_period:
            selected_period_key = st.selectbox(
                "対象週",
                options=[w["key"] for w in weeks],
                format_func=lambda k: week_map[k]["label"],
                key=f"rk_week_{selected_ym[0]}_{selected_ym[1]}",
            )
        period_info = week_map[selected_period_key]
    else:
        period_info = get_month_range(selected_ym[0], selected_ym[1])
        with c_period:
            st.text_input("対象月", value=f"{period_info['label']}（{period_info['start_date']} ～ {period_info['end_date']}）", disabled=True, key="rk_month_disp")

    scope_key = (period_type, period_info["key"])
    _rk_sync_scope(scope_key)

    with c_author:
        st.text_input("担当者", key="rk_w_author", on_change=_rk_save_widgets, args=(scope_key,))
    with c_date:
        st.text_input("提出日", key="rk_w_submit_date", on_change=_rk_save_widgets, args=(scope_key,))

    compare_label = "前週" if period_type == "weekly" else "前月"
    st.markdown(
        f"<div class='period-meta-bar'>対象期間：<strong>{fmt_date_ja(period_info['start_date'])} ～ {fmt_date_ja(period_info['end_date'])}</strong>"
        f" ／ {compare_label}比較：<strong>{fmt_date_ja(period_info['prev_start'])} ～ {fmt_date_ja(period_info['prev_end'])}</strong></div>",
        unsafe_allow_html=True,
    )

    # 2. CSV取込（折りたたみ可能）
    with st.expander("2. 楽天CSVの取込・取込済み一覧（アクセス・売上／RPP／RPP_EXP）", expanded=True):
        files = st.file_uploader(
            "楽天の3種類のCSVを選択してください（複数期間まとめて選択可・同期間同種別は自動で上書き置換）",
            type=["csv"],
            accept_multiple_files=True,
            key="rk_csv_uploader",
        )
        if files:
            for f in files:
                parsed = parse_rakuten_csv(f.getvalue(), f.name)
                if parsed["csv_type"] != "unknown" and parsed["period"] is not None:
                    s_dt, e_dt = parsed["period"]
                    st.session_state["rk_csv_store"][(parsed["csv_type"], s_dt, e_dt)] = parsed
                else:
                    st.warning(f"{f.name}：期間または列見出しを認識できませんでした。")

        csv_store = st.session_state["rk_csv_store"]
        if csv_store:
            st.caption("取込済みCSV一覧")
            list_rows = []
            for (ctype, s_dt, e_dt), doc in sorted(csv_store.items(), key=lambda x: (x[0][1], x[0][2], x[0][0])):
                list_rows.append(
                    f"<tr>"
                    f"<td>{s_dt.strftime('%Y/%m/%d')} ～ {e_dt.strftime('%Y/%m/%d')}</td>"
                    f"<td>{html.escape(RAKUTEN_CSV_LABELS.get(ctype, ctype))}</td>"
                    f"<td>{html.escape(doc['filename'])}</td>"
                    f"<td class='num'>{doc['row_count']:,}行</td>"
                    f"</tr>"
                )
            st.markdown(
                "<table class='biz-table'><thead><tr>"
                "<th>集計期間</th><th>CSV種類</th><th>ファイル名</th><th class='num'>明細行数</th>"
                f"</tr></thead><tbody>{''.join(list_rows)}</tbody></table>",
                unsafe_allow_html=True,
            )
            if st.button("取込済みCSVをクリア", key="rk_clear_csvs"):
                st.session_state["rk_csv_store"] = {}
                st.rerun()
        else:
            st.info("CSVがまだ取り込まれていません。")

    report = build_rakuten_report(st.session_state["rk_csv_store"], period_type, period_info)

    # 重複・不足アラート
    for wmsg in report["overlap_warnings"]:
        st.warning(wmsg)

    _render_export_stop_alerts(
        report,
        "必要なCSVが不足しているため、Excel出力を停止しています（取得済みの実績は下に表示しています）。",
    )

    # 3. 実績サマリー・要約
    st.markdown('<div class="sec-heading">3. 実績サマリー・自動要約</div>', unsafe_allow_html=True)
    kpi = report["kpi"]
    st.markdown(
        f"""
        <div class="kpi-strip">
          <div class="kpi-cell">
            <div class="kpi-label">店舗売上 / 注文数 / 個数</div>
            <div class="kpi-value">{fmt_yen(kpi['sales_current'])} / {fmt_num(kpi['orders_current'])}件 / {fmt_num(kpi['units_current'])}個</div>
          </div>
          <div class="kpi-cell">
            <div class="kpi-label">{html.escape(compare_label)}売上 / 客単価</div>
            <div class="kpi-value">{fmt_yen(kpi['sales_prev'])} / {fmt_yen(kpi['aov_current'])}</div>
          </div>
          <div class="kpi-cell">
            <div class="kpi-label">22期 月予算（対象月）</div>
            <div class="kpi-value">{fmt_yen(kpi['month_budget'])}</div>
          </div>
          <div class="kpi-cell">
            <div class="kpi-label">広告費合計（RPP+RPP_EXP）</div>
            <div class="kpi-value">{fmt_yen(kpi['ad_spend_current'])}</div>
          </div>
          <div class="kpi-cell">
            <div class="kpi-label">広告経由売上 / ROAS / 広告費率</div>
            <div class="kpi-value">{fmt_yen(kpi['ad_sales_current'])} / {fmt_pct(kpi['roas_current'])} / {fmt_pct(kpi['ad_rate_current'])}</div>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    summary_html = "".join(f"<p>{html.escape(line)}</p>" for line in report["auto_summary_lines"])
    st.markdown(f"<div class='summary-box'>{summary_html}</div>", unsafe_allow_html=True)

    # 4. 根拠明細
    st.markdown('<div class="sec-heading">4. 根拠明細</div>', unsafe_allow_html=True)
    detail_view = st.radio(
        "明細切替",
        options=["売上TOP10", "大幅変動商品", "全商品・元管理番号内訳", "広告内訳（RPP / RPP_EXP）"],
        horizontal=True,
        key="rk_detail_view",
        label_visibility="collapsed",
    )

    if detail_view == "売上TOP10":
        st.markdown(_render_ys_top10_table(report["top10_products"], compare_label), unsafe_allow_html=True)
    elif detail_view == "大幅変動商品":
        st.markdown(_render_ys_movers_table(report["mover_products"], compare_label), unsafe_allow_html=True)
    elif detail_view == "全商品・元管理番号内訳":
        if not report["products"]:
            st.info("アクセス・売上CSVを取り込むと、集約後の商品管理番号と元の商品管理番号が確認できます。")
        else:
            all_sorted = sorted(report["products"], key=lambda p: (p["current_sales"] or -1.0, p["base_code"]), reverse=True)[:100]
            rows_html = [
                f"<tr><td>{html.escape(p['base_code'])}</td><td>{html.escape(', '.join(p['raw_codes']))}</td>"
                f"<td>{html.escape(p['name'])}</td>"
                f"<td class='num'>{fmt_num(p['current_units'])}</td><td class='num'>{fmt_num(p['current_sales'])}</td></tr>"
                for p in all_sorted
            ]
            st.markdown(
                "<table class='biz-table'><thead><tr>"
                "<th>集約管理番号</th><th>元の商品管理番号</th><th>商品名</th>"
                "<th class='num'>売上個数</th><th class='num'>売上 (円)</th>"
                f"</tr></thead><tbody>{''.join(rows_html)}</tbody></table>",
                unsafe_allow_html=True,
            )
    else:
        st.markdown(_render_rk_ad_table(report["ad_breakdown_rows"], report["cur_agg"], kpi), unsafe_allow_html=True)

    # 5. 担当者入力欄
    st.markdown('<div class="sec-heading">5. 担当者入力欄（ひな形連動）</div>', unsafe_allow_html=True)
    if period_type == "weekly":
        c_sum, c_prd = st.columns(2)
        c_sum.text_area("総括（事実→原因）", key="rk_w_weekly_summary", height=110, on_change=_rk_save_widgets, args=(scope_key,))
        c_prd.text_area("商品分析（伸長・悪化の理由）", key="rk_w_weekly_prod", height=110, on_change=_rk_save_widgets, args=(scope_key,))
    else:
        c_g, c_c, c_o = st.columns([0.8, 2.2, 2.2])
        c_g.selectbox("総合評価", ["", "A", "B", "C", "D"], key="rk_w_monthly_grade", on_change=_rk_save_widgets, args=(scope_key,))
        c_c.text_area("月間総括（今月の結論）", key="rk_w_monthly_conclusion", height=110, on_change=_rk_save_widgets, args=(scope_key,))
        c_o.text_area("来月へ持ち越す課題", key="rk_w_monthly_carryover", height=110, on_change=_rk_save_widgets, args=(scope_key,))

    # 6. Excel出力（不足時は無効化）
    st.divider()
    _rk_save_widgets(scope_key)
    current_inputs = st.session_state["rk_inputs_store"][scope_key]

    if report["is_exportable"]:
        if period_type == "weekly":
            excel_bytes = export_weekly_excel(report, current_inputs)
            out_filename = f"週次レポート_楽天_{period_info['key']}.xlsx"
        else:
            excel_bytes = export_monthly_excel(report, current_inputs)
            out_filename = f"月次レポート_楽天_{period_info['key']}.xlsx"
    else:
        excel_bytes = b""
        out_filename = f"{'週次' if period_type == 'weekly' else '月次'}レポート_楽天_{period_info['key']}.xlsx"

    dl_col, info_col = st.columns([1.8, 5.0])
    with dl_col:
        st.download_button(
            label="Excel出力",
            data=excel_bytes,
            file_name=out_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            disabled=not report["is_exportable"],
            use_container_width=True,
            key="rk_download_btn",
        )
    with info_col:
        if report["is_exportable"]:
            st.caption(f"出力ファイル：{out_filename}（標準ひな形の数式・書式・プルダウンを保持して出力します）")
        else:
            st.caption("不足しているCSVを取り込むと、Excel出力ボタンが有効になります。")


# ==============================================================================
# Amazon 実データ作成モード（1号店・2号店合算）
# ==============================================================================

def _amz_init_session_state() -> None:
    if "amz_inputs_store" not in st.session_state:
        st.session_state["amz_inputs_store"] = {}
    if "amz_current_scope" not in st.session_state:
        st.session_state["amz_current_scope"] = None
    if "amz_file_store_overrides" not in st.session_state:
        st.session_state["amz_file_store_overrides"] = {}
    if "amz_parsed_cache" not in st.session_state:
        st.session_state["amz_parsed_cache"] = {}


def _amz_load_widgets(scope_key: tuple) -> None:
    saved = st.session_state["amz_inputs_store"].get(scope_key)
    if saved is None:
        saved = _clone_default_inputs()
        st.session_state["amz_inputs_store"][scope_key] = saved
    st.session_state["amz_w_author"] = saved["author"]
    st.session_state["amz_w_submit_date"] = saved["submit_date"]
    st.session_state["amz_w_weekly_summary"] = saved["weekly_summary"]
    st.session_state["amz_w_weekly_prod"] = saved["weekly_product_analysis"]
    st.session_state["amz_w_monthly_grade"] = saved["monthly_grade"]
    st.session_state["amz_w_monthly_conclusion"] = saved["monthly_conclusion"]
    st.session_state["amz_w_monthly_carryover"] = saved["monthly_carryover"]


def _amz_save_widgets(scope_key: tuple) -> None:
    saved = st.session_state["amz_inputs_store"].setdefault(scope_key, _clone_default_inputs())
    saved["author"] = st.session_state.get("amz_w_author", "")
    saved["submit_date"] = st.session_state.get("amz_w_submit_date", "")
    saved["weekly_summary"] = st.session_state.get("amz_w_weekly_summary", "")
    saved["weekly_product_analysis"] = st.session_state.get("amz_w_weekly_prod", "")
    saved["monthly_grade"] = st.session_state.get("amz_w_monthly_grade", "")
    saved["monthly_conclusion"] = st.session_state.get("amz_w_monthly_conclusion", "")
    saved["monthly_carryover"] = st.session_state.get("amz_w_monthly_carryover", "")


def _amz_sync_scope(new_scope: tuple) -> None:
    prev = st.session_state.get("amz_current_scope")
    if prev is not None and prev != new_scope:
        _amz_save_widgets(prev)
        _amz_load_widgets(new_scope)
    elif prev is None:
        _amz_load_widgets(new_scope)
    st.session_state["amz_current_scope"] = new_scope


def _assemble_amazon_data(parsed_items: List[Dict[str, Any]]) -> Dict[str, Any]:
    """
    同じ店舗・資料・期間を再取込しても二重計上しないよう、上書き統合する。
    """
    sales_mgmt: Dict[str, Any] = {}
    sales_mgmt_filenames: Dict[str, str] = {}
    ad_campaigns: Dict[str, Any] = {}
    weekly_by_store_period: Dict[tuple, list] = {}
    monthly_by_store_ym: Dict[tuple, list] = {}
    yoy_by_store_ym: Dict[tuple, list] = {}
    product_book_filenames: List[str] = []

    for item in parsed_items:
        ftype = item["file_type"]
        store = item["store"]
        data = item["data"]
        if not data:
            continue
        if ftype == "sales_mgmt" and store in AMAZON_STORES:
            sales_mgmt[store] = data
            if item.get("filename"):
                sales_mgmt_filenames[store] = item["filename"]
        elif ftype == "ad_campaign" and store in AMAZON_STORES:
            ad_campaigns[store] = data
        elif ftype == "product_sales":
            if item.get("filename") and item["filename"] not in product_book_filenames:
                product_book_filenames.append(item["filename"])
            for k, v in data.get("weekly_by_store_period", {}).items():
                weekly_by_store_period[k] = v
            for k, v in data.get("monthly_by_store_ym", {}).items():
                monthly_by_store_ym[k] = v
            for k, v in data.get("yoy_by_store_ym", {}).items():
                yoy_by_store_ym[k] = v

    return {
        "sales_mgmt": sales_mgmt,
        "sales_mgmt_filenames": sales_mgmt_filenames,
        "ad_campaigns": ad_campaigns,
        "product_book_filenames": product_book_filenames,
        "product_books": {
            "weekly_by_store_period": weekly_by_store_period,
            "monthly_by_store_ym": monthly_by_store_ym,
            "yoy_by_store_ym": yoy_by_store_ym,
        },
    }


def render_amazon_mode() -> None:
    _amz_init_session_state()

    st.markdown(
        """
        <div class="app-header">
          <div class="app-title-wrap">
            <h1 class="app-title">販促レポートナビ</h1>
            <span class="badge-prod">Amazon（1号店・2号店合算）</span>
          </div>
          <div class="header-sub">週次・月次 2店舗合算集計・Excelひな形出力</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # 1. 上段：対象選択（対象店舗プルダウンなし・常に1号店+2号店合算）
    st.markdown('<div class="sec-heading">1. レポートの対象選択</div>', unsafe_allow_html=True)
    c_type, c_year, c_month, c_period, c_author, c_date = st.columns([0.9, 0.85, 0.75, 2.2, 1.0, 1.0])

    with c_type:
        period_label_ui = st.radio("集計単位", ["週次", "月次"], horizontal=True, key="amz_period_type")
    period_type = "weekly" if period_label_ui == "週次" else "monthly"

    selected_ym = _render_year_month_inputs(c_year, c_month, "amz")

    if period_type == "weekly":
        weeks = generate_amazon_month_weeks(selected_ym[0], selected_ym[1])
        week_map = {w["key"]: w for w in weeks}
        with c_period:
            selected_period_key = st.selectbox(
                "対象週",
                options=[w["key"] for w in weeks],
                format_func=lambda k: week_map[k]["label"],
                key=f"amz_week_{selected_ym[0]}_{selected_ym[1]}",
            )
        period_info = week_map[selected_period_key]
    else:
        period_info = get_month_range(selected_ym[0], selected_ym[1])
        with c_period:
            st.text_input("対象月", value=f"{period_info['label']}（{period_info['start_date']} ～ {period_info['end_date']}）", disabled=True, key="amz_month_disp")

    scope_key = (period_type, period_info["key"])
    _amz_sync_scope(scope_key)

    with c_author:
        st.text_input("担当者", key="amz_w_author", on_change=_amz_save_widgets, args=(scope_key,))
    with c_date:
        st.text_input("提出日", key="amz_w_submit_date", on_change=_amz_save_widgets, args=(scope_key,))

    compare_label = "前週" if period_type == "weekly" else "前月"
    st.markdown(
        f"<div class='period-meta-bar'>対象期間：<strong>{fmt_date_ja(period_info['start_date'])} ～ {fmt_date_ja(period_info['end_date'])}</strong>"
        f" ／ {compare_label}比較：<strong>{fmt_date_ja(period_info['prev_start'])} ～ {fmt_date_ja(period_info['prev_end'])}</strong></div>",
        unsafe_allow_html=True,
    )

    # 2. ファイル取込（折りたたみ可能）
    with st.expander("2. Amazon実績ファイルの取込・読込結果（取込後は折りたためます）", expanded=True):
        files = st.file_uploader(
            "1・2号店の売上管理表、SP広告キャンペーン別、商品別売上ブックをまとめて選択してください",
            type=["xlsx", "xls"],
            accept_multiple_files=True,
            key="amz_multi_uploader",
        )
        parsed_items: List[Dict[str, Any]] = []
        if files:
            for f in files:
                raw_bytes = f.getvalue()
                cache_key = (f.name, len(raw_bytes))
                if cache_key not in st.session_state["amz_parsed_cache"]:
                    st.session_state["amz_parsed_cache"][cache_key] = parse_amazon_file(raw_bytes, f.name)
                base_parsed = st.session_state["amz_parsed_cache"][cache_key]
                ftype = base_parsed["file_type"]
                detected_store = base_parsed["store"]

                c1, c2, c3, c4 = st.columns([2.5, 1.5, 1.4, 1.2])
                with c1:
                    st.write(f.name)
                with c2:
                    st.write(AMAZON_FILE_LABELS.get(ftype, ftype))
                with c3:
                    # ファイル内情報で店舗を特定できない場合のみ画面で指定可能にする
                    if ftype in ("sales_mgmt", "ad_campaign") and detected_store not in AMAZON_STORES:
                        chosen_st = st.selectbox(
                            f"店舗指定({f.name})",
                            options=AMAZON_STORES,
                            key=f"amz_fstore_{f.name}",
                            label_visibility="collapsed",
                        )
                        resolved_store = chosen_st
                    else:
                        resolved_store = detected_store
                        st.write(resolved_store or "―")
                with c4:
                    st.write("読込済み" if ftype != "unknown" else "未対応形式")

                parsed_items.append({**base_parsed, "store": resolved_store})
        else:
            st.info("実績ファイルがまだ取り込まれていません。上の欄からExcelファイルを選択してください。")

    amz_data = _assemble_amazon_data(parsed_items)
    report = build_amazon_report(amz_data, period_type, period_info)

    # 必須データ不足アラート
    _render_export_stop_alerts(
        report,
        "必須資料が不足しているため、Excel出力を停止しています（取得済みの実績は下に表示しています）。",
    )

    # 3. 実績サマリー・要約
    st.markdown('<div class="sec-heading">3. 実績サマリー・自動要約</div>', unsafe_allow_html=True)
    kpi = report["kpi"]
    st.markdown(
        f"""
        <div class="kpi-strip">
          <div class="kpi-cell">
            <div class="kpi-label">店舗売上（1+2号店）</div>
            <div class="kpi-value">{fmt_yen(kpi['sales_current'])}</div>
          </div>
          <div class="kpi-cell">
            <div class="kpi-label">{html.escape(compare_label)}売上 / 注文数(発送数)</div>
            <div class="kpi-value">{fmt_yen(kpi['sales_prev'])} / {fmt_num(kpi['orders_current'])}件</div>
          </div>
          <div class="kpi-cell">
            <div class="kpi-label">月予算（2店舗合算）</div>
            <div class="kpi-value">{fmt_yen(kpi['month_budget'])}</div>
          </div>
          <div class="kpi-cell">
            <div class="kpi-label">広告費合計（売上管理表）</div>
            <div class="kpi-value">{fmt_yen(kpi['ad_spend_current'])}</div>
          </div>
          <div class="kpi-cell">
            <div class="kpi-label">広告経由売上 / ROAS / 広告費率</div>
            <div class="kpi-value">{fmt_yen(kpi['ad_sales_current'])} / {fmt_pct(kpi['roas_current'])} / {fmt_pct(kpi['ad_rate_current'])}</div>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    summary_html = "".join(f"<p>{html.escape(line)}</p>" for line in report["auto_summary_lines"])
    st.markdown(f"<div class='summary-box'>{summary_html}</div>", unsafe_allow_html=True)

    # 4. 根拠明細
    st.markdown('<div class="sec-heading">4. 根拠明細</div>', unsafe_allow_html=True)
    detail_view = st.radio(
        "明細切替",
        options=["売上TOP10", "大幅変動商品", "全商品・SKU/ASIN/店舗内訳", "広告キャンペーン内訳"],
        horizontal=True,
        key="amz_detail_view",
        label_visibility="collapsed",
    )

    if detail_view == "売上TOP10":
        st.markdown(_render_ys_top10_table(report["top10_products"], compare_label), unsafe_allow_html=True)
    elif detail_view == "大幅変動商品":
        st.markdown(_render_ys_movers_table(report["mover_products"], compare_label), unsafe_allow_html=True)
    elif detail_view == "全商品・SKU/ASIN/店舗内訳":
        if not report["products"]:
            st.info("商品別売上ブックを取り込むと、集約SKU別の元SKU・子ASIN・店舗別内訳が表示されます。")
        else:
            all_sorted = sorted(report["products"], key=lambda p: (p["current_sales"] or -1.0, p["base_code"]), reverse=True)[:100]
            sel_code = st.selectbox(
                "内訳を確認する集約SKU",
                options=[p["base_code"] for p in all_sorted],
                format_func=lambda c: next(f"{p['base_code']}｜{p['name']}" for p in all_sorted if p["base_code"] == c),
                key="amz_inspect_sku",
            )
            target_p = next(p for p in all_sorted if p["base_code"] == sel_code)
            d_rows = [
                f"<tr><td>{html.escape(d['period'])}</td><td>{html.escape(d['store'])}</td>"
                f"<td>{html.escape(d['raw_sku'])}</td><td>{html.escape(d['child_asin'])}</td>"
                f"<td class='num'>{fmt_num(d['units'])}</td><td class='num'>{fmt_num(d['sales'])}</td></tr>"
                for d in target_p["details"]
            ]
            st.markdown(
                "<table class='biz-table'><thead><tr>"
                "<th>期間</th><th>店舗</th><th>元SKU</th><th>（子）ASIN</th><th class='num'>注文点数</th><th class='num'>売上額 (円)</th>"
                f"</tr></thead><tbody>{''.join(d_rows)}</tbody></table>",
                unsafe_allow_html=True,
            )
    else:
        csum = report["campaign_summary"]
        if kpi["ad_spend_current"] is not None and csum["rows"]:
            diff_sp = kpi["ad_spend_current"] - csum["total_spend"]
            diff_sa = kpi["ad_sales_current"] - csum["total_sales"]
            st.caption(
                f"売上管理表合計（広告費 {fmt_yen(kpi['ad_spend_current'])} / 広告売上 {fmt_yen(kpi['ad_sales_current'])}）と"
                f"貼付キャンペーン合計（広告費 {fmt_yen(csum['total_spend'])} / 広告売上 {fmt_yen(csum['total_sales'])}）の差額："
                f"広告費 {fmt_yen(diff_sp)}、広告売上 {fmt_yen(diff_sa)}（KPIは売上管理表を正としています）"
            )
        c_rows = [
            f"<tr><td>{html.escape(r['campaign'])}</td><td class='num'>{fmt_num(r['ad_spend'])}</td>"
            f"<td class='num'>{fmt_num(r['ad_sales'])}</td><td class='num'>{fmt_pct(r['roas'])}</td>"
            f"<td class='num'>{fmt_num(r['clicks'])}</td><td class='num'>{fmt_num(r['conversions'])}</td></tr>"
            for r in csum["rows"]
        ]
        st.markdown(
            "<table class='biz-table'><thead><tr>"
            "<th>キャンペーン（SD含む全対象）</th><th class='num'>広告費 (円)</th><th class='num'>広告経由売上 (円)</th>"
            "<th class='num'>ROAS</th><th class='num'>クリック数</th><th class='num'>CV数</th>"
            f"</tr></thead><tbody>{''.join(c_rows)}</tbody>"
            "<tfoot><tr>"
            "<td>貼付明細合計</td>"
            f"<td class='num'>{fmt_num(csum['total_spend'])}</td>"
            f"<td class='num'>{fmt_num(csum['total_sales'])}</td>"
            f"<td class='num'>{fmt_pct(csum['total_sales'] / csum['total_spend'] if csum['total_spend'] else None)}</td>"
            "<td class='num'>―</td><td class='num'>―</td>"
            "</tr></tfoot></table>",
            unsafe_allow_html=True,
        )

    # 5. 担当者入力欄
    st.markdown('<div class="sec-heading">5. 担当者入力欄（ひな形連動）</div>', unsafe_allow_html=True)
    if period_type == "weekly":
        c_sum, c_prd = st.columns(2)
        c_sum.text_area("総括（事実→原因）", key="amz_w_weekly_summary", height=110, on_change=_amz_save_widgets, args=(scope_key,))
        c_prd.text_area("商品分析（伸長・悪化の理由）", key="amz_w_weekly_prod", height=110, on_change=_amz_save_widgets, args=(scope_key,))
    else:
        c_g, c_c, c_o = st.columns([0.8, 2.2, 2.2])
        c_g.selectbox("総合評価", ["", "A", "B", "C", "D"], key="amz_w_monthly_grade", on_change=_amz_save_widgets, args=(scope_key,))
        c_c.text_area("月間総括（今月の結論）", key="amz_w_monthly_conclusion", height=110, on_change=_amz_save_widgets, args=(scope_key,))
        c_o.text_area("来月へ持ち越す課題", key="amz_w_monthly_carryover", height=110, on_change=_amz_save_widgets, args=(scope_key,))

    # 6. Excel出力（不足時は停止）
    st.divider()
    _amz_save_widgets(scope_key)
    current_inputs = st.session_state["amz_inputs_store"][scope_key]

    if report["is_exportable"]:
        if period_type == "weekly":
            excel_bytes = export_weekly_excel(report, current_inputs)
            out_filename = f"週次レポート_Amazon_{period_info['key']}.xlsx"
        else:
            excel_bytes = export_monthly_excel(report, current_inputs)
            out_filename = f"月次レポート_Amazon_{period_info['key']}.xlsx"
    else:
        excel_bytes = b""
        out_filename = f"{'週次' if period_type == 'weekly' else '月次'}レポート_Amazon_{period_info['key']}.xlsx"

    dl_col, info_col = st.columns([1.8, 5.0])
    with dl_col:
        st.download_button(
            label="Excel出力",
            data=excel_bytes,
            file_name=out_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            disabled=not report["is_exportable"],
            use_container_width=True,
            key="amz_download_btn",
        )
    with info_col:
        if report["is_exportable"]:
            st.caption(f"出力ファイル：{out_filename}（標準ひな形の数式・書式・プルダウンを保持して出力します）")
        else:
            st.caption("不足している必須資料を取り込むと、Excel出力ボタンが有効になります。")


# ==============================================================================
# ヤフオク 実データ作成モード（併売1～5・競り1,3,4 計8区分合算）
# ==============================================================================

def _ya_init_session_state() -> None:
    if "ya_inputs_store" not in st.session_state:
        st.session_state["ya_inputs_store"] = {}
    if "ya_current_scope" not in st.session_state:
        st.session_state["ya_current_scope"] = None
    if "ya_parsed_cache" not in st.session_state:
        st.session_state["ya_parsed_cache"] = {}


def _ya_load_widgets(scope_key: tuple) -> None:
    saved = st.session_state["ya_inputs_store"].get(scope_key)
    if saved is None:
        saved = _clone_default_inputs()
        st.session_state["ya_inputs_store"][scope_key] = saved
    st.session_state["ya_w_author"] = saved["author"]
    st.session_state["ya_w_submit_date"] = saved["submit_date"]
    st.session_state["ya_w_weekly_summary"] = saved["weekly_summary"]
    st.session_state["ya_w_weekly_prod"] = saved["weekly_product_analysis"]
    st.session_state["ya_w_monthly_grade"] = saved["monthly_grade"]
    st.session_state["ya_w_monthly_conclusion"] = saved["monthly_conclusion"]
    st.session_state["ya_w_monthly_carryover"] = saved["monthly_carryover"]


def _ya_save_widgets(scope_key: tuple) -> None:
    saved = st.session_state["ya_inputs_store"].setdefault(scope_key, _clone_default_inputs())
    saved["author"] = st.session_state.get("ya_w_author", "")
    saved["submit_date"] = st.session_state.get("ya_w_submit_date", "")
    saved["weekly_summary"] = st.session_state.get("ya_w_weekly_summary", "")
    saved["weekly_product_analysis"] = st.session_state.get("ya_w_weekly_prod", "")
    saved["monthly_grade"] = st.session_state.get("ya_w_monthly_grade", "")
    saved["monthly_conclusion"] = st.session_state.get("ya_w_monthly_conclusion", "")
    saved["monthly_carryover"] = st.session_state.get("ya_w_monthly_carryover", "")


def _ya_sync_scope(new_scope: tuple) -> None:
    prev = st.session_state.get("ya_current_scope")
    if prev is not None and prev != new_scope:
        _ya_save_widgets(prev)
        _ya_load_widgets(new_scope)
    elif prev is None:
        _ya_load_widgets(new_scope)
    st.session_state["ya_current_scope"] = new_scope


def _assemble_ya_data(parsed_items: List[Dict[str, Any]]) -> Dict[str, Any]:
    """
    複数月の資料を併用しつつ、同じ資料・期間を再取込した場合は旧データを置き換える。
    """
    sales_by_store: Dict[str, Dict[dt.date, Dict[str, float]]] = {st: {} for st in YAHOO_AUCTION_STORES}
    formal_budgets: Dict[tuple, float] = {}
    ref_budgets: Dict[tuple, Dict[str, float]] = {}

    weekly_by_store_period: Dict[tuple, list] = {}
    weekly_confirmed: set = set()
    monthly_by_store_ym: Dict[tuple, list] = {}
    monthly_confirmed: set = set()

    ad_total_daily: Dict[dt.date, Dict[str, float]] = {}
    ad_store_daily: Dict[str, Dict[dt.date, Dict[str, float]]] = {st: {} for st in YAHOO_AUCTION_STORES}
    sales_mgmt_filenames: List[str] = []
    product_mgmt_filenames: List[str] = []
    ad_mgmt_filenames: List[str] = []

    for item in parsed_items:
        ftype = item["file_type"]
        data = item["data"]
        if not data:
            continue
        fname = item.get("filename", "")
        if ftype == "sales_mgmt":
            if fname and fname not in sales_mgmt_filenames:
                sales_mgmt_filenames.append(fname)
            for st_name, dmap in data.get("daily_by_store", {}).items():
                for d, vals in dmap.items():
                    sales_by_store[st_name][d] = vals
            formal_budgets.update(data.get("formal_budgets", {}))
            ref_budgets.update(data.get("ref_budgets", {}))
        elif ftype == "product_mgmt":
            if fname and fname not in product_mgmt_filenames:
                product_mgmt_filenames.append(fname)
            for k, v in data.get("weekly_by_store_period", {}).items():
                weekly_by_store_period[k] = v
            weekly_confirmed.update(data.get("weekly_confirmed", set()))
            for k, v in data.get("monthly_by_store_ym", {}).items():
                monthly_by_store_ym[k] = v
            monthly_confirmed.update(data.get("monthly_confirmed", set()))
        elif ftype == "ad_mgmt":
            if fname and fname not in ad_mgmt_filenames:
                ad_mgmt_filenames.append(fname)
            for d, vals in data.get("daily_total", {}).items():
                ad_total_daily[d] = vals
            for st_name, dmap in data.get("daily_by_store", {}).items():
                for d, vals in dmap.items():
                    ad_store_daily[st_name][d] = vals

    return {
        "sales_by_store": sales_by_store,
        "formal_budgets": formal_budgets,
        "ref_budgets": ref_budgets,
        "sales_mgmt_filenames": sales_mgmt_filenames,
        "product_mgmt_filenames": product_mgmt_filenames,
        "ad_mgmt_filenames": ad_mgmt_filenames,
        "product_mgmt": {
            "weekly_by_store_period": weekly_by_store_period,
            "weekly_confirmed": weekly_confirmed,
            "monthly_by_store_ym": monthly_by_store_ym,
            "monthly_confirmed": monthly_confirmed,
        },
        "ad_total_daily": ad_total_daily,
        "ad_store_daily": ad_store_daily,
    }


def render_yahoo_auction_mode() -> None:
    _ya_init_session_state()

    st.markdown(
        """
        <div class="app-header">
          <div class="app-title-wrap">
            <h1 class="app-title">販促レポートナビ</h1>
            <span class="badge-prod">ヤフオク（併売1～5・競り1,3,4）</span>
          </div>
          <div class="header-sub">週次・月次 8区分合算集計・Excelひな形出力</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # 1. 上段：対象選択（常に8区分合計）
    st.markdown('<div class="sec-heading">1. レポートの対象選択</div>', unsafe_allow_html=True)
    c_type, c_year, c_month, c_period, c_author, c_date = st.columns([0.9, 0.85, 0.75, 2.2, 1.0, 1.0])

    with c_type:
        period_label_ui = st.radio("集計単位", ["週次", "月次"], horizontal=True, key="ya_period_type")
    period_type = "weekly" if period_label_ui == "週次" else "monthly"

    selected_ym = _render_year_month_inputs(c_year, c_month, "ya")

    if period_type == "weekly":
        weeks = generate_amazon_month_weeks(selected_ym[0], selected_ym[1])
        week_map = {w["key"]: w for w in weeks}
        with c_period:
            selected_period_key = st.selectbox(
                "対象週",
                options=[w["key"] for w in weeks],
                format_func=lambda k: week_map[k]["label"],
                key=f"ya_week_{selected_ym[0]}_{selected_ym[1]}",
            )
        period_info = week_map[selected_period_key]
    else:
        period_info = get_month_range(selected_ym[0], selected_ym[1])
        with c_period:
            st.text_input("対象月", value=f"{period_info['label']}（{period_info['start_date']} ～ {period_info['end_date']}）", disabled=True, key="ya_month_disp")

    scope_key = (period_type, period_info["key"])
    _ya_sync_scope(scope_key)

    with c_author:
        st.text_input("担当者", key="ya_w_author", on_change=_ya_save_widgets, args=(scope_key,))
    with c_date:
        st.text_input("提出日", key="ya_w_submit_date", on_change=_ya_save_widgets, args=(scope_key,))

    compare_label = "前週" if period_type == "weekly" else "前月"
    st.markdown(
        f"<div class='period-meta-bar'>対象期間：<strong>{fmt_date_ja(period_info['start_date'])} ～ {fmt_date_ja(period_info['end_date'])}</strong>"
        f" ／ {compare_label}比較：<strong>{fmt_date_ja(period_info['prev_start'])} ～ {fmt_date_ja(period_info['prev_end'])}</strong></div>",
        unsafe_allow_html=True,
    )

    # 2. ファイル取込（折りたたみ可能）
    with st.expander("2. ヤフオク実績ファイルの取込・読込結果（複数月併用可・取込後は折りたためます）", expanded=True):
        files = st.file_uploader(
            "月次売上管理・商品別管理・広告管理のExcelを選択してください（複数月・複数ファイル可）",
            type=["xlsx", "xls"],
            accept_multiple_files=True,
            key="ya_multi_uploader",
        )
        parsed_items: List[Dict[str, Any]] = []
        if files:
            for f in files:
                raw_bytes = f.getvalue()
                cache_key = (f.name, len(raw_bytes))
                if cache_key not in st.session_state["ya_parsed_cache"]:
                    st.session_state["ya_parsed_cache"][cache_key] = parse_ya_file(raw_bytes, f.name)
                res = st.session_state["ya_parsed_cache"][cache_key]
                c1, c2, c3 = st.columns([2.8, 1.8, 1.2])
                c1.write(f.name)
                c2.write(YAHOO_AUCTION_FILE_LABELS.get(res["file_type"], res["file_type"]))
                c3.write("読込済み" if res["file_type"] != "unknown" else "未対応形式")
                parsed_items.append(res)
        else:
            st.info("実績ファイルがまだ取り込まれていません。上の欄からExcelファイルを選択してください。")

    ya_data = _assemble_ya_data(parsed_items)
    report = build_ya_report(ya_data, period_type, period_info)

    # 必須データ不足アラート
    _render_export_stop_alerts(
        report,
        "必須資料が不足しているため、Excel出力を停止しています（取得済みの実績は下に表示しています）。",
    )

    # 3. 実績サマリー・要約
    st.markdown('<div class="sec-heading">3. 実績サマリー・自動要約</div>', unsafe_allow_html=True)
    kpi = report["kpi"]
    st.markdown(
        f"""
        <div class="kpi-strip">
          <div class="kpi-cell">
            <div class="kpi-label">店舗売上（8区分合計）</div>
            <div class="kpi-value">{fmt_yen(kpi['sales_current'])}</div>
          </div>
          <div class="kpi-cell">
            <div class="kpi-label">{html.escape(compare_label)}売上 / 注文数合計</div>
            <div class="kpi-value">{fmt_yen(kpi['sales_prev'])} / {fmt_num(kpi['orders_current'])}件</div>
          </div>
          <div class="kpi-cell">
            <div class="kpi-label">全体正式予算</div>
            <div class="kpi-value">{fmt_yen(kpi['month_budget'])}</div>
          </div>
          <div class="kpi-cell">
            <div class="kpi-label">広告費合計（PR料）</div>
            <div class="kpi-value">{fmt_yen(kpi['ad_spend_current'])}</div>
          </div>
          <div class="kpi-cell">
            <div class="kpi-label">広告経由売上 / ROAS / 広告費率</div>
            <div class="kpi-value">{fmt_yen(kpi['ad_sales_current'])} / {fmt_pct(kpi['roas_current'])} / {fmt_pct(kpi['ad_rate_current'])}</div>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    summary_html = "".join(f"<p>{html.escape(line)}</p>" for line in report["auto_summary_lines"])
    st.markdown(f"<div class='summary-box'>{summary_html}</div>", unsafe_allow_html=True)

    # 4. 根拠明細（全体→併売／競り→各店舗、商品TOP10、増減、店舗寄与、PR広告）
    st.markdown('<div class="sec-heading">4. 根拠明細</div>', unsafe_allow_html=True)
    detail_view = st.radio(
        "明細切替",
        options=["店舗・区分内訳", "売上TOP10", "大幅変動商品", "商品別・店舗寄与内訳", "PR広告内訳"],
        horizontal=True,
        key="ya_detail_view",
        label_visibility="collapsed",
    )

    if detail_view == "店舗・区分内訳":
        cs = report["cur_sales"]
        ca = report["cur_ad"]
        ref_b = report["ref_budgets"]
        rows = [
            f"<tr><td><strong>全体（8区分合計）</strong></td><td class='num'><strong>{fmt_yen(cs['sales'])}</strong></td><td class='num'><strong>{fmt_num(cs['orders'])}</strong></td><td class='num'><strong>{fmt_yen(kpi['month_budget'])}</strong></td><td class='num'><strong>{fmt_yen(ca['ad_spend'])}</strong></td><td class='num'><strong>{fmt_yen(ca['ad_sales'])}</strong></td></tr>",
            f"<tr><td>　併売5店舗 小計</td><td class='num'>{fmt_yen(cs['heibai_sales'])}</td><td class='num'>{fmt_num(cs['heibai_orders'])}</td><td class='num'>{fmt_yen(ref_b.get('heibai'))}（参考）</td><td class='num'>{fmt_yen(ca['heibai_spend']) if ca['ad_spend'] is not None else '―'}</td><td class='num'>{fmt_yen(ca['heibai_sales']) if ca['ad_sales'] is not None else '―'}</td></tr>",
            f"<tr><td>　競り3店舗 小計</td><td class='num'>{fmt_yen(cs['seri_sales'])}</td><td class='num'>{fmt_num(cs['seri_orders'])}</td><td class='num'>{fmt_yen(ref_b.get('seri'))}（参考）</td><td class='num'>{fmt_yen(ca['seri_spend']) if ca['ad_spend'] is not None else '―'}</td><td class='num'>{fmt_yen(ca['seri_sales']) if ca['ad_sales'] is not None else '―'}</td></tr>",
        ]
        for st_name in YAHOO_AUCTION_STORES:
            st_s = cs["per_store"].get(st_name, {})
            st_a = ca["per_store"].get(st_name, {})
            rows.append(
                f"<tr><td>　　{st_name}</td><td class='num'>{fmt_yen(st_s.get('sales'))}</td><td class='num'>{fmt_num(st_s.get('orders'))}</td><td class='num'>―</td>"
                f"<td class='num'>{fmt_yen(st_a.get('ad_spend')) if ca['ad_spend'] is not None else '―'}</td>"
                f"<td class='num'>{fmt_yen(st_a.get('ad_sales')) if ca['ad_sales'] is not None else '―'}</td></tr>"
            )
        st.markdown(
            "<table class='biz-table'><thead><tr>"
            "<th>区分・店舗</th><th class='num'>店舗売上 (円)</th><th class='num'>注文数合計</th><th class='num'>予算／参考目標</th>"
            "<th class='num'>PR広告費 (円)</th><th class='num'>広告経由売上 (円)</th>"
            f"</tr></thead><tbody>{''.join(rows)}</tbody></table>",
            unsafe_allow_html=True,
        )
    elif detail_view == "売上TOP10":
        st.markdown(_render_ys_top10_table(report["top10_products"], compare_label), unsafe_allow_html=True)
    elif detail_view == "大幅変動商品":
        st.markdown(_render_ys_movers_table(report["mover_products"], compare_label), unsafe_allow_html=True)
    elif detail_view == "商品別・店舗寄与内訳":
        if not report["products"]:
            st.info("商品別管理ブックを取り込むと、商品番号（全文）別の店舗寄与内訳が表示されます。")
        else:
            all_sorted = sorted(report["products"], key=lambda p: (p["current_sales"] or -1.0, p["base_code"]), reverse=True)[:100]
            sel_code = st.selectbox(
                "内訳を確認する商品番号（全文）",
                options=[p["base_code"] for p in all_sorted],
                format_func=lambda c: next(f"{p['base_code']}｜{p['name']}" for p in all_sorted if p["base_code"] == c),
                key="ya_inspect_code",
            )
            target_p = next(p for p in all_sorted if p["base_code"] == sel_code)
            sb_rows = [
                f"<tr><td>{st_name}</td><td class='num'>{fmt_num(vals['current_units'])}</td><td class='num'>{fmt_num(vals['current_sales'])}</td>"
                f"<td class='num'>{fmt_num(vals['prev_units'])}</td><td class='num'>{fmt_num(vals['prev_sales'])}</td></tr>"
                for st_name, vals in sorted(target_p["store_breakdown"].items())
            ]
            st.markdown(
                "<table class='biz-table'><thead><tr>"
                "<th>店舗・販売区分</th><th class='num'>当期個数</th><th class='num'>当期売上 (円)</th>"
                f"<th class='num'>{compare_label}個数</th><th class='num'>{compare_label}売上 (円)</th>"
                f"</tr></thead><tbody>{''.join(sb_rows)}</tbody></table>",
                unsafe_allow_html=True,
            )
    else:
        ca = report["cur_ad"]
        st.caption("※ 全体KPIは「結果」シート、店舗別内訳は「店舗別日次」シートを参照しています（受注未一致分の按分・全体値上書きは行いません）。")
        ad_rows = [
            f"<tr><td><strong>全体（「結果」シート）</strong></td><td class='num'><strong>{fmt_yen(ca['ad_spend'])}</strong></td><td class='num'><strong>{fmt_yen(ca['ad_sales'])}</strong></td><td class='num'><strong>{fmt_pct(kpi['roas_current'])}</strong></td></tr>",
            f"<tr><td>　併売5店舗 小計</td><td class='num'>{fmt_yen(ca['heibai_spend']) if ca['ad_spend'] is not None else '―'}</td><td class='num'>{fmt_yen(ca['heibai_sales']) if ca['ad_sales'] is not None else '―'}</td><td class='num'>―</td></tr>",
            f"<tr><td>　競り3店舗 小計</td><td class='num'>{fmt_yen(ca['seri_spend']) if ca['ad_spend'] is not None else '―'}</td><td class='num'>{fmt_yen(ca['seri_sales']) if ca['ad_sales'] is not None else '―'}</td><td class='num'>―</td></tr>",
        ]
        st.markdown(
            "<table class='biz-table'><thead><tr>"
            "<th>区分</th><th class='num'>広告費 (円)</th><th class='num'>広告経由売上 (円)</th><th class='num'>ROAS</th>"
            f"</tr></thead><tbody>{''.join(ad_rows)}</tbody></table>",
            unsafe_allow_html=True,
        )

    # 5. 担当者入力欄
    st.markdown('<div class="sec-heading">5. 担当者入力欄（ひな形連動）</div>', unsafe_allow_html=True)
    if period_type == "weekly":
        c_sum, c_prd = st.columns(2)
        c_sum.text_area("総括（事実→原因）", key="ya_w_weekly_summary", height=110, on_change=_ya_save_widgets, args=(scope_key,))
        c_prd.text_area("商品分析（伸長・悪化の理由）", key="ya_w_weekly_prod", height=110, on_change=_ya_save_widgets, args=(scope_key,))
    else:
        c_g, c_c, c_o = st.columns([0.8, 2.2, 2.2])
        c_g.selectbox("総合評価", ["", "A", "B", "C", "D"], key="ya_w_monthly_grade", on_change=_ya_save_widgets, args=(scope_key,))
        c_c.text_area("月間総括（今月の結論）", key="ya_w_monthly_conclusion", height=110, on_change=_ya_save_widgets, args=(scope_key,))
        c_o.text_area("来月へ持ち越す課題", key="ya_w_monthly_carryover", height=110, on_change=_ya_save_widgets, args=(scope_key,))

    # 6. Excel出力（不足時は停止）
    st.divider()
    _ya_save_widgets(scope_key)
    current_inputs = st.session_state["ya_inputs_store"][scope_key]

    if report["is_exportable"]:
        if period_type == "weekly":
            excel_bytes = export_weekly_excel(report, current_inputs)
            out_filename = f"週次レポート_ヤフオク_{period_info['key']}.xlsx"
        else:
            excel_bytes = export_monthly_excel(report, current_inputs)
            out_filename = f"月次レポート_ヤフオク_{period_info['key']}.xlsx"
    else:
        excel_bytes = b""
        out_filename = f"{'週次' if period_type == 'weekly' else '月次'}レポート_ヤフオク_{period_info['key']}.xlsx"

    dl_col, info_col = st.columns([1.8, 5.0])
    with dl_col:
        st.download_button(
            label="Excel出力",
            data=excel_bytes,
            file_name=out_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            disabled=not report["is_exportable"],
            use_container_width=True,
            key="ya_download_btn",
        )
    with info_col:
        if report["is_exportable"]:
            st.caption(f"出力ファイル：{out_filename}（標準ひな形の数式・書式・プルダウンを保持して出力します）")
        else:
            st.caption("不足している必須資料を取り込むと、Excel出力ボタンが有効になります。")


def main() -> None:
    mode_options = [
        "Yahoo!ショッピング 実データ作成（YS1～5）",
        "楽天市場 実データ作成",
        "Amazon 実データ作成（1・2号店合算）",
        "ヤフオク 実データ作成（8区分合算）",
    ]
    if len(mode_options) == 1:
        mode = mode_options[0]
    else:
        mode = st.radio(
            "利用モード",
            options=mode_options,
            horizontal=True,
            key="app_mode_selector",
        )
    if mode.startswith("Yahoo!"):
        render_ys_mode()
    elif mode.startswith("楽天市場"):
        render_rakuten_mode()
    elif mode.startswith("Amazon"):
        render_amazon_mode()
    else:
        render_yahoo_auction_mode()


if __name__ == "__main__":
    main()
