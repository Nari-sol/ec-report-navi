# 販促レポートナビ

販売促進部の担当者が、Yahoo!ショッピング（YS1～YS5）の週次・月次レポートを作成するための Streamlit アプリケーションです。
日次商品実績・店舗売上管理表・各種広告/販促Excelを取り込むと、集計・商品ランキング・増減分析・広告内訳・定型文による事実要約を自動生成し、既存ひな形形式のExcelへ出力します（生成AI不使用）。

> [!NOTE]
> リポジトリには社内の売上・広告実績ファイルを含めません（`.gitignore` により除外）。実データはアプリ画面からアップロードして利用します。

---

## ファイル構成

- `app.py` : Streamlit アプリケーションのエントリーポイント（Yahoo!ショッピング実務モード／他モール架空デモモード）
- `ys_parsers.py` : 各種Excel・CSVの自動種別判定およびパース処理
- `ys_report_engine.py` : 週次・月次期間計算、未取得/0件判定、KPI・商品・広告集計、定型文要約生成
- `excel_exporter.py` : 既存ひな形（週次・月次）への値・コメント書込（数式・結合セル・書式・入力規則保持）
- `templates/` : デフォルトの週次・月次ひな形Excel（実データなし）
- `data/mock_data.py`, `report_engine.py` : 他モール用の架空サンプルデータおよびデモ集計エンジン
- `requirements.txt` : 依存パッケージ一覧
- `販促レポートナビ起動.bat` : Windows 用ローカル起動バッチファイル

---

## ローカルでの起動方法

```bash
pip install -r requirements.txt
streamlit run app.py
```

Windows では `販促レポートナビ起動.bat` をダブルクリックして起動できます。

---

## Streamlit Community Cloud へのデプロイ手順

1. 本リポジトリを GitHub にプッシュします（`各モール元データ/` や `.xlsx`/`.csv` 実データが含まれていないことを確認してください）。
2. [Streamlit Community Cloud](https://share.streamlit.io/) にサインインし、**New app** をクリックします。
3. 以下を指定して **Deploy** をクリックします。
   - **Repository**: GitHub リポジトリ
   - **Branch**: `main` 等
   - **Main file path**: `app.py`
