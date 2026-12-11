"""
販促レポートナビ - 仮データ定義（サンプルデータ）

後から実CSV・Excel読込に差し替えられるよう、画面処理および集計エンジンから分離しています。
同じ構造（MALLS, PERIODS, ALL_PERIOD_META, BUDGETS, PRODUCT_RECORDS, AD_RECORDS）を返す
データソースに差し替えることで、集計・要約・画面描画ロジックをそのまま利用できます。
"""

IS_SAMPLE = True

MALLS = [
    {
        "id": "amazon",
        "name": "Amazon",
        "stores": [
            {"id": "amz-1", "name": "Amazon 1号店"},
            {"id": "amz-2", "name": "Amazon 2号店"},
        ],
    },
    {
        "id": "rakuten",
        "name": "楽天市場",
        "stores": [
            {"id": "rkt-1", "name": "楽天 本店"},
            {"id": "rkt-2", "name": "楽天 2号店"},
        ],
    },
    {
        "id": "yahoo",
        "name": "Yahoo!ショッピング",
        "stores": [
            {"id": "yho-1", "name": "Yahoo! ストア"},
        ],
    },
]

# 週次（月曜開始～日曜終了）と月次（暦月）の期間定義
PERIODS = {
    "weekly": [
        {
            "key": "2026-W49",
            "label": "2026年11月30日(月) ～ 2026年12月06日(日)",
            "start_date": "2026-11-30",
            "end_date": "2026-12-06",
            "compare_key": "2026-W48",
        },
        {
            "key": "2026-W48",
            "label": "2026年11月23日(月) ～ 2026年11月29日(日)",
            "start_date": "2026-11-23",
            "end_date": "2026-11-29",
            "compare_key": "2026-W47",
        },
        {
            "key": "2026-W47",
            "label": "2026年11月16日(月) ～ 2026年11月22日(日)",
            "start_date": "2026-11-16",
            "end_date": "2026-11-22",
            "compare_key": "2026-W46",
        },
    ],
    "monthly": [
        {
            "key": "2026-11",
            "label": "2026年11月（2026年11月01日 ～ 2026年11月30日）",
            "start_date": "2026-11-01",
            "end_date": "2026-11-30",
            "compare_key": "2026-10",
        },
        {
            "key": "2026-10",
            "label": "2026年10月（2026年10月01日 ～ 2026年10月31日）",
            "start_date": "2026-10-01",
            "end_date": "2026-10-31",
            "compare_key": "2026-09",
        },
        {
            "key": "2026-09",
            "label": "2026年09月（2026年09月01日 ～ 2026年09月30日）",
            "start_date": "2026-09-01",
            "end_date": "2026-09-30",
            "compare_key": "2026-08",
        },
    ],
}

ALL_PERIOD_META = {
    "weekly": {
        "2026-W49": {"start_date": "2026-11-30", "end_date": "2026-12-06", "label": "2026/11/30(月) ～ 2026/12/06(日)"},
        "2026-W48": {"start_date": "2026-11-23", "end_date": "2026-11-29", "label": "2026/11/23(月) ～ 2026/11/29(日)"},
        "2026-W47": {"start_date": "2026-11-16", "end_date": "2026-11-22", "label": "2026/11/16(月) ～ 2026/11/22(日)"},
        "2026-W46": {"start_date": "2026-11-09", "end_date": "2026-11-15", "label": "2026/11/09(月) ～ 2026/11/15(日)"},
    },
    "monthly": {
        "2026-11": {"start_date": "2026-11-01", "end_date": "2026-11-30", "label": "2026/11/01 ～ 2026/11/30"},
        "2026-10": {"start_date": "2026-10-01", "end_date": "2026-10-31", "label": "2026/10/01 ～ 2026/10/31"},
        "2026-09": {"start_date": "2026-09-01", "end_date": "2026-09-30", "label": "2026/09/01 ～ 2026/09/30"},
        "2026-08": {"start_date": "2026-08-01", "end_date": "2026-08-31", "label": "2026/08/01 ～ 2026/08/31"},
    },
}

BUDGETS = {
    "2026-W49": {"amz-1": 900000, "amz-2": 500000, "rkt-1": 750000, "rkt-2": 380000, "yho-1": 320000},
    "2026-W48": {"amz-1": 920000, "amz-2": 480000, "rkt-1": 740000, "rkt-2": 360000, "yho-1": 310000},
    "2026-W47": {"amz-1": 880000, "amz-2": 470000, "rkt-1": 720000, "rkt-2": 350000, "yho-1": 300000},
    "2026-W46": {"amz-1": 860000, "amz-2": 460000, "rkt-1": 700000, "rkt-2": 340000, "yho-1": 290000},
    "2026-11": {"amz-1": 3800000, "amz-2": 2100000, "rkt-1": 3200000, "rkt-2": 1600000, "yho-1": 1350000},
    "2026-10": {"amz-1": 3600000, "amz-2": 2000000, "rkt-1": 3000000, "rkt-2": 1500000, "yho-1": 1300000},
    "2026-09": {"amz-1": 3500000, "amz-2": 1950000, "rkt-1": 2950000, "rkt-2": 1480000, "yho-1": 1280000},
    "2026-08": {"amz-1": 3400000, "amz-2": 1900000, "rkt-1": 2900000, "rkt-2": 1450000, "yho-1": 1250000},
}

# 商品別実績: 店舗別売上・要約売上はこの明細の合計から算出するため、数値は常に完全一致する
PRODUCT_RECORDS = [
    # --- 2026-W49 ---
    {"period_key": "2026-W49", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-001", "name": "高保湿フェイスクリーム 50g", "units": 30, "sales": 180000},
    {"period_key": "2026-W49", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-002", "name": "ボタニカルシャンプー 480ml", "units": 110, "sales": 264000},
    {"period_key": "2026-W49", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-003", "name": "薬用美白セラム 30ml", "units": 65, "sales": 292500},
    {"period_key": "2026-W49", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-004", "name": "UVプロテクトミルク 60ml", "units": 42, "sales": 109200},
    {"period_key": "2026-W49", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-005", "name": "ナイトケアリップバーム（新商品）", "units": 28, "sales": 44800},
    {"period_key": "2026-W49", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-001", "name": "高保湿フェイスクリーム 50g", "units": 22, "sales": 132000},
    {"period_key": "2026-W49", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-002", "name": "ボタニカルシャンプー 480ml", "units": 78, "sales": 187200},
    {"period_key": "2026-W49", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-006", "name": "クレンジングオイル 200ml", "units": 58, "sales": 150800},
    {"period_key": "2026-W49", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-001", "name": "高保湿フェイスクリーム 50g", "units": 54, "sales": 324000},
    {"period_key": "2026-W49", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-002", "name": "ボタニカルヘアケアセット", "units": 62, "sales": 297600},
    {"period_key": "2026-W49", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-003", "name": "薬用美白セラム 30ml", "units": 38, "sales": 171000},
    {"period_key": "2026-W49", "mall_id": "rakuten", "store_id": "rkt-2", "sku": "R-001", "name": "高保湿フェイスクリーム 50g", "units": 26, "sales": 156000},
    {"period_key": "2026-W49", "mall_id": "rakuten", "store_id": "rkt-2", "sku": "R-004", "name": "トラベルスキンケアセット", "units": 82, "sales": 196800},
    {"period_key": "2026-W49", "mall_id": "yahoo", "store_id": "yho-1", "sku": "Y-001", "name": "高保湿フェイスクリーム 50g", "units": 24, "sales": 144000},
    {"period_key": "2026-W49", "mall_id": "yahoo", "store_id": "yho-1", "sku": "Y-002", "name": "ボタニカルシャンプー 480ml", "units": 70, "sales": 168000},

    # --- 2026-W48 ---
    {"period_key": "2026-W48", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-001", "name": "高保湿フェイスクリーム 50g", "units": 50, "sales": 300000},
    {"period_key": "2026-W48", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-002", "name": "ボタニカルシャンプー 480ml", "units": 100, "sales": 240000},
    {"period_key": "2026-W48", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-003", "name": "薬用美白セラム 30ml", "units": 72, "sales": 324000},
    {"period_key": "2026-W48", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-004", "name": "UVプロテクトミルク 60ml", "units": 46, "sales": 119600},
    {"period_key": "2026-W48", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-001", "name": "高保湿フェイスクリーム 50g", "units": 25, "sales": 150000},
    {"period_key": "2026-W48", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-002", "name": "ボタニカルシャンプー 480ml", "units": 72, "sales": 172800},
    {"period_key": "2026-W48", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-006", "name": "クレンジングオイル 200ml", "units": 52, "sales": 135200},
    {"period_key": "2026-W48", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-001", "name": "高保湿フェイスクリーム 50g", "units": 48, "sales": 288000},
    {"period_key": "2026-W48", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-002", "name": "ボタニカルヘアケアセット", "units": 55, "sales": 264000},
    {"period_key": "2026-W48", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-003", "name": "薬用美白セラム 30ml", "units": 40, "sales": 180000},
    {"period_key": "2026-W48", "mall_id": "rakuten", "store_id": "rkt-2", "sku": "R-001", "name": "高保湿フェイスクリーム 50g", "units": 30, "sales": 180000},
    {"period_key": "2026-W48", "mall_id": "rakuten", "store_id": "rkt-2", "sku": "R-004", "name": "トラベルスキンケアセット", "units": 75, "sales": 180000},
    {"period_key": "2026-W48", "mall_id": "yahoo", "store_id": "yho-1", "sku": "Y-001", "name": "高保湿フェイスクリーム 50g", "units": 28, "sales": 168000},
    {"period_key": "2026-W48", "mall_id": "yahoo", "store_id": "yho-1", "sku": "Y-002", "name": "ボタニカルシャンプー 480ml", "units": 64, "sales": 153600},

    # --- 2026-W47 ---
    {"period_key": "2026-W47", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-001", "name": "高保湿フェイスクリーム 50g", "units": 44, "sales": 264000},
    {"period_key": "2026-W47", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-002", "name": "ボタニカルシャンプー 480ml", "units": 95, "sales": 228000},
    {"period_key": "2026-W47", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-003", "name": "薬用美白セラム 30ml", "units": 68, "sales": 306000},
    {"period_key": "2026-W47", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-004", "name": "UVプロテクトミルク 60ml", "units": 40, "sales": 104000},
    {"period_key": "2026-W47", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-001", "name": "高保湿フェイスクリーム 50g", "units": 20, "sales": 120000},
    {"period_key": "2026-W47", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-002", "name": "ボタニカルシャンプー 480ml", "units": 68, "sales": 163200},
    {"period_key": "2026-W47", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-006", "name": "クレンジングオイル 200ml", "units": 48, "sales": 124800},
    {"period_key": "2026-W47", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-001", "name": "高保湿フェイスクリーム 50g", "units": 45, "sales": 270000},
    {"period_key": "2026-W47", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-002", "name": "ボタニカルヘアケアセット", "units": 50, "sales": 240000},
    {"period_key": "2026-W47", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-003", "name": "薬用美白セラム 30ml", "units": 36, "sales": 162000},
    {"period_key": "2026-W47", "mall_id": "rakuten", "store_id": "rkt-2", "sku": "R-001", "name": "高保湿フェイスクリーム 50g", "units": 25, "sales": 150000},
    {"period_key": "2026-W47", "mall_id": "rakuten", "store_id": "rkt-2", "sku": "R-004", "name": "トラベルスキンケアセット", "units": 70, "sales": 168000},
    {"period_key": "2026-W47", "mall_id": "yahoo", "store_id": "yho-1", "sku": "Y-001", "name": "高保湿フェイスクリーム 50g", "units": 22, "sales": 132000},
    {"period_key": "2026-W47", "mall_id": "yahoo", "store_id": "yho-1", "sku": "Y-002", "name": "ボタニカルシャンプー 480ml", "units": 60, "sales": 144000},

    # --- 2026-W46 ---
    {"period_key": "2026-W46", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-001", "name": "高保湿フェイスクリーム 50g", "units": 40, "sales": 240000},
    {"period_key": "2026-W46", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-002", "name": "ボタニカルシャンプー 480ml", "units": 90, "sales": 216000},
    {"period_key": "2026-W46", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-003", "name": "薬用美白セラム 30ml", "units": 62, "sales": 279000},
    {"period_key": "2026-W46", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-004", "name": "UVプロテクトミルク 60ml", "units": 38, "sales": 98800},
    {"period_key": "2026-W46", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-001", "name": "高保湿フェイスクリーム 50g", "units": 18, "sales": 108000},
    {"period_key": "2026-W46", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-002", "name": "ボタニカルシャンプー 480ml", "units": 65, "sales": 156000},
    {"period_key": "2026-W46", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-006", "name": "クレンジングオイル 200ml", "units": 45, "sales": 117000},
    {"period_key": "2026-W46", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-001", "name": "高保湿フェイスクリーム 50g", "units": 42, "sales": 252000},
    {"period_key": "2026-W46", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-002", "name": "ボタニカルヘアケアセット", "units": 48, "sales": 230400},
    {"period_key": "2026-W46", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-003", "name": "薬用美白セラム 30ml", "units": 34, "sales": 153000},
    {"period_key": "2026-W46", "mall_id": "rakuten", "store_id": "rkt-2", "sku": "R-001", "name": "高保湿フェイスクリーム 50g", "units": 22, "sales": 132000},
    {"period_key": "2026-W46", "mall_id": "rakuten", "store_id": "rkt-2", "sku": "R-004", "name": "トラベルスキンケアセット", "units": 65, "sales": 156000},
    {"period_key": "2026-W46", "mall_id": "yahoo", "store_id": "yho-1", "sku": "Y-001", "name": "高保湿フェイスクリーム 50g", "units": 20, "sales": 120000},
    {"period_key": "2026-W46", "mall_id": "yahoo", "store_id": "yho-1", "sku": "Y-002", "name": "ボタニカルシャンプー 480ml", "units": 58, "sales": 139200},

    # --- 2026-11 (月次) ---
    {"period_key": "2026-11", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-001", "name": "高保湿フェイスクリーム 50g", "units": 195, "sales": 1170000},
    {"period_key": "2026-11", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-002", "name": "ボタニカルシャンプー 480ml", "units": 430, "sales": 1032000},
    {"period_key": "2026-11", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-003", "name": "薬用美白セラム 30ml", "units": 280, "sales": 1260000},
    {"period_key": "2026-11", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-004", "name": "UVプロテクトミルク 60ml", "units": 165, "sales": 429000},
    {"period_key": "2026-11", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-005", "name": "ナイトケアリップバーム（新商品）", "units": 90, "sales": 144000},
    {"period_key": "2026-11", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-001", "name": "高保湿フェイスクリーム 50g", "units": 98, "sales": 588000},
    {"period_key": "2026-11", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-002", "name": "ボタニカルシャンプー 480ml", "units": 310, "sales": 744000},
    {"period_key": "2026-11", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-006", "name": "クレンジングオイル 200ml", "units": 245, "sales": 637000},
    {"period_key": "2026-11", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-001", "name": "高保湿フェイスクリーム 50g", "units": 215, "sales": 1290000},
    {"period_key": "2026-11", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-002", "name": "ボタニカルヘアケアセット", "units": 240, "sales": 1152000},
    {"period_key": "2026-11", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-003", "name": "薬用美白セラム 30ml", "units": 170, "sales": 765000},
    {"period_key": "2026-11", "mall_id": "rakuten", "store_id": "rkt-2", "sku": "R-001", "name": "高保湿フェイスクリーム 50g", "units": 112, "sales": 672000},
    {"period_key": "2026-11", "mall_id": "rakuten", "store_id": "rkt-2", "sku": "R-004", "name": "トラベルスキンケアセット", "units": 350, "sales": 840000},
    {"period_key": "2026-11", "mall_id": "yahoo", "store_id": "yho-1", "sku": "Y-001", "name": "高保湿フェイスクリーム 50g", "units": 110, "sales": 660000},
    {"period_key": "2026-11", "mall_id": "yahoo", "store_id": "yho-1", "sku": "Y-002", "name": "ボタニカルシャンプー 480ml", "units": 295, "sales": 708000},

    # --- 2026-10 (月次) ---
    {"period_key": "2026-10", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-001", "name": "高保湿フェイスクリーム 50g", "units": 175, "sales": 1050000},
    {"period_key": "2026-10", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-002", "name": "ボタニカルシャンプー 480ml", "units": 390, "sales": 936000},
    {"period_key": "2026-10", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-003", "name": "薬用美白セラム 30ml", "units": 295, "sales": 1327500},
    {"period_key": "2026-10", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-004", "name": "UVプロテクトミルク 60ml", "units": 210, "sales": 546000},
    {"period_key": "2026-10", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-001", "name": "高保湿フェイスクリーム 50g", "units": 90, "sales": 540000},
    {"period_key": "2026-10", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-002", "name": "ボタニカルシャンプー 480ml", "units": 280, "sales": 672000},
    {"period_key": "2026-10", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-006", "name": "クレンジングオイル 200ml", "units": 230, "sales": 598000},
    {"period_key": "2026-10", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-001", "name": "高保湿フェイスクリーム 50g", "units": 195, "sales": 1170000},
    {"period_key": "2026-10", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-002", "name": "ボタニカルヘアケアセット", "units": 215, "sales": 1032000},
    {"period_key": "2026-10", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-003", "name": "薬用美白セラム 30ml", "units": 160, "sales": 720000},
    {"period_key": "2026-10", "mall_id": "rakuten", "store_id": "rkt-2", "sku": "R-001", "name": "高保湿フェイスクリーム 50g", "units": 105, "sales": 630000},
    {"period_key": "2026-10", "mall_id": "rakuten", "store_id": "rkt-2", "sku": "R-004", "name": "トラベルスキンケアセット", "units": 325, "sales": 780000},
    {"period_key": "2026-10", "mall_id": "yahoo", "store_id": "yho-1", "sku": "Y-001", "name": "高保湿フェイスクリーム 50g", "units": 102, "sales": 612000},
    {"period_key": "2026-10", "mall_id": "yahoo", "store_id": "yho-1", "sku": "Y-002", "name": "ボタニカルシャンプー 480ml", "units": 270, "sales": 648000},

    # --- 2026-09 (月次) ---
    {"period_key": "2026-09", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-001", "name": "高保湿フェイスクリーム 50g", "units": 160, "sales": 960000},
    {"period_key": "2026-09", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-002", "name": "ボタニカルシャンプー 480ml", "units": 360, "sales": 864000},
    {"period_key": "2026-09", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-003", "name": "薬用美白セラム 30ml", "units": 270, "sales": 1215000},
    {"period_key": "2026-09", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-004", "name": "UVプロテクトミルク 60ml", "units": 240, "sales": 624000},
    {"period_key": "2026-09", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-001", "name": "高保湿フェイスクリーム 50g", "units": 82, "sales": 492000},
    {"period_key": "2026-09", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-002", "name": "ボタニカルシャンプー 480ml", "units": 265, "sales": 636000},
    {"period_key": "2026-09", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-006", "name": "クレンジングオイル 200ml", "units": 215, "sales": 559000},
    {"period_key": "2026-09", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-001", "name": "高保湿フェイスクリーム 50g", "units": 185, "sales": 1110000},
    {"period_key": "2026-09", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-002", "name": "ボタニカルヘアケアセット", "units": 205, "sales": 984000},
    {"period_key": "2026-09", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-003", "name": "薬用美白セラム 30ml", "units": 150, "sales": 675000},
    {"period_key": "2026-09", "mall_id": "rakuten", "store_id": "rkt-2", "sku": "R-001", "name": "高保湿フェイスクリーム 50g", "units": 98, "sales": 588000},
    {"period_key": "2026-09", "mall_id": "rakuten", "store_id": "rkt-2", "sku": "R-004", "name": "トラベルスキンケアセット", "units": 310, "sales": 744000},
    {"period_key": "2026-09", "mall_id": "yahoo", "store_id": "yho-1", "sku": "Y-001", "name": "高保湿フェイスクリーム 50g", "units": 95, "sales": 570000},
    {"period_key": "2026-09", "mall_id": "yahoo", "store_id": "yho-1", "sku": "Y-002", "name": "ボタニカルシャンプー 480ml", "units": 255, "sales": 612000},

    # --- 2026-08 (月次・比較元用) ---
    {"period_key": "2026-08", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-001", "name": "高保湿フェイスクリーム 50g", "units": 150, "sales": 900000},
    {"period_key": "2026-08", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-002", "name": "ボタニカルシャンプー 480ml", "units": 350, "sales": 840000},
    {"period_key": "2026-08", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-003", "name": "薬用美白セラム 30ml", "units": 260, "sales": 1170000},
    {"period_key": "2026-08", "mall_id": "amazon", "store_id": "amz-1", "sku": "A-004", "name": "UVプロテクトミルク 60ml", "units": 260, "sales": 676000},
    {"period_key": "2026-08", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-001", "name": "高保湿フェイスクリーム 50g", "units": 80, "sales": 480000},
    {"period_key": "2026-08", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-002", "name": "ボタニカルシャンプー 480ml", "units": 250, "sales": 600000},
    {"period_key": "2026-08", "mall_id": "amazon", "store_id": "amz-2", "sku": "A-006", "name": "クレンジングオイル 200ml", "units": 200, "sales": 520000},
    {"period_key": "2026-08", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-001", "name": "高保湿フェイスクリーム 50g", "units": 180, "sales": 1080000},
    {"period_key": "2026-08", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-002", "name": "ボタニカルヘアケアセット", "units": 195, "sales": 936000},
    {"period_key": "2026-08", "mall_id": "rakuten", "store_id": "rkt-1", "sku": "R-003", "name": "薬用美白セラム 30ml", "units": 145, "sales": 652500},
    {"period_key": "2026-08", "mall_id": "rakuten", "store_id": "rkt-2", "sku": "R-001", "name": "高保湿フェイスクリーム 50g", "units": 95, "sales": 570000},
    {"period_key": "2026-08", "mall_id": "rakuten", "store_id": "rkt-2", "sku": "R-004", "name": "トラベルスキンケアセット", "units": 300, "sales": 720000},
    {"period_key": "2026-08", "mall_id": "yahoo", "store_id": "yho-1", "sku": "Y-001", "name": "高保湿フェイスクリーム 50g", "units": 90, "sales": 540000},
    {"period_key": "2026-08", "mall_id": "yahoo", "store_id": "yho-1", "sku": "Y-002", "name": "ボタニカルシャンプー 480ml", "units": 245, "sales": 588000},
]

# 広告別実績: 広告経由売上は店舗売上には加算しない独立指標
AD_RECORDS = [
    {"period_key": "2026-W49", "mall_id": "amazon", "store_id": "amz-1", "ad_spend": 92000, "clicks": 2840, "ad_orders": 86, "ad_sales": 298000},
    {"period_key": "2026-W49", "mall_id": "amazon", "store_id": "amz-2", "ad_spend": 48000, "clicks": 1510, "ad_orders": 44, "ad_sales": 142000},
    {"period_key": "2026-W49", "mall_id": "rakuten", "store_id": "rkt-1", "ad_spend": 76000, "clicks": 2190, "ad_orders": 62, "ad_sales": 254000},
    {"period_key": "2026-W49", "mall_id": "rakuten", "store_id": "rkt-2", "ad_spend": 34000, "clicks": 980, "ad_orders": 29, "ad_sales": 108000},
    {"period_key": "2026-W49", "mall_id": "yahoo", "store_id": "yho-1", "ad_spend": 28000, "clicks": 890, "ad_orders": 24, "ad_sales": 86000},

    {"period_key": "2026-W48", "mall_id": "amazon", "store_id": "amz-1", "ad_spend": 98000, "clicks": 3120, "ad_orders": 94, "ad_sales": 332000},
    {"period_key": "2026-W48", "mall_id": "amazon", "store_id": "amz-2", "ad_spend": 46000, "clicks": 1420, "ad_orders": 41, "ad_sales": 134000},
    {"period_key": "2026-W48", "mall_id": "rakuten", "store_id": "rkt-1", "ad_spend": 72000, "clicks": 2050, "ad_orders": 58, "ad_sales": 238000},
    {"period_key": "2026-W48", "mall_id": "rakuten", "store_id": "rkt-2", "ad_spend": 35000, "clicks": 1020, "ad_orders": 31, "ad_sales": 114000},
    {"period_key": "2026-W48", "mall_id": "yahoo", "store_id": "yho-1", "ad_spend": 30000, "clicks": 940, "ad_orders": 26, "ad_sales": 92000},

    {"period_key": "2026-W47", "mall_id": "amazon", "store_id": "amz-1", "ad_spend": 89000, "clicks": 2760, "ad_orders": 82, "ad_sales": 284000},
    {"period_key": "2026-W47", "mall_id": "amazon", "store_id": "amz-2", "ad_spend": 44000, "clicks": 1360, "ad_orders": 39, "ad_sales": 126000},
    {"period_key": "2026-W47", "mall_id": "rakuten", "store_id": "rkt-1", "ad_spend": 70000, "clicks": 1980, "ad_orders": 55, "ad_sales": 226000},
    {"period_key": "2026-W47", "mall_id": "rakuten", "store_id": "rkt-2", "ad_spend": 32000, "clicks": 940, "ad_orders": 28, "ad_sales": 102000},
    {"period_key": "2026-W47", "mall_id": "yahoo", "store_id": "yho-1", "ad_spend": 27000, "clicks": 850, "ad_orders": 22, "ad_sales": 79000},

    {"period_key": "2026-11", "mall_id": "amazon", "store_id": "amz-1", "ad_spend": 385000, "clicks": 12100, "ad_orders": 368, "ad_sales": 1290000},
    {"period_key": "2026-11", "mall_id": "amazon", "store_id": "amz-2", "ad_spend": 195000, "clicks": 6180, "ad_orders": 178, "ad_sales": 584000},
    {"period_key": "2026-11", "mall_id": "rakuten", "store_id": "rkt-1", "ad_spend": 312000, "clicks": 9120, "ad_orders": 256, "ad_sales": 1045000},
    {"period_key": "2026-11", "mall_id": "rakuten", "store_id": "rkt-2", "ad_spend": 142000, "clicks": 4120, "ad_orders": 124, "ad_sales": 462000},
    {"period_key": "2026-11", "mall_id": "yahoo", "store_id": "yho-1", "ad_spend": 118000, "clicks": 3740, "ad_orders": 102, "ad_sales": 368000},

    {"period_key": "2026-10", "mall_id": "amazon", "store_id": "amz-1", "ad_spend": 372000, "clicks": 11640, "ad_orders": 352, "ad_sales": 1230000},
    {"period_key": "2026-10", "mall_id": "amazon", "store_id": "amz-2", "ad_spend": 184000, "clicks": 5820, "ad_orders": 168, "ad_sales": 548000},
    {"period_key": "2026-10", "mall_id": "rakuten", "store_id": "rkt-1", "ad_spend": 295000, "clicks": 8640, "ad_orders": 242, "ad_sales": 985000},
    {"period_key": "2026-10", "mall_id": "rakuten", "store_id": "rkt-2", "ad_spend": 138000, "clicks": 3980, "ad_orders": 118, "ad_sales": 438000},
    {"period_key": "2026-10", "mall_id": "yahoo", "store_id": "yho-1", "ad_spend": 112000, "clicks": 3540, "ad_orders": 96, "ad_sales": 344000},

    {"period_key": "2026-09", "mall_id": "amazon", "store_id": "amz-1", "ad_spend": 360000, "clicks": 11200, "ad_orders": 340, "ad_sales": 1180000},
    {"period_key": "2026-09", "mall_id": "amazon", "store_id": "amz-2", "ad_spend": 178000, "clicks": 5600, "ad_orders": 160, "ad_sales": 520000},
    {"period_key": "2026-09", "mall_id": "rakuten", "store_id": "rkt-1", "ad_spend": 285000, "clicks": 8300, "ad_orders": 230, "ad_sales": 940000},
    {"period_key": "2026-09", "mall_id": "rakuten", "store_id": "rkt-2", "ad_spend": 132000, "clicks": 3820, "ad_orders": 112, "ad_sales": 416000},
    {"period_key": "2026-09", "mall_id": "yahoo", "store_id": "yho-1", "ad_spend": 108000, "clicks": 3400, "ad_orders": 91, "ad_sales": 326000},
]
