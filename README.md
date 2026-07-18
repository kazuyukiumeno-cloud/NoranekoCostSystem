# ノラネコ原価分析システム Ver5.0

仕入伝票PDFから商品明細を抽出し、重複を統合した商品マスターを作成します。

## インストール

PowerShellでこのフォルダを開き、次を実行します。

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
```

## 起動

```powershell
streamlit run app.py
```

## 操作手順

1. 対象年・対象月を設定
2. PDFを複数選択
3. 「PDFから商品明細を抽出」
4. 表示された明細を確認・修正
5. 「重複を統合して商品マスターを作成」
6. Excelをダウンロード

## 注意

OCR結果は100%正確ではありません。
商品名・数量・単価・金額は必ず確認してください。
