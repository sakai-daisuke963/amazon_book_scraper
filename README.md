# Amazon Book Scraper

Amazon URLのリストが入ったExcelファイルを読み込み、openBD・Google Books APIを使って書籍情報（書籍名・著者名・画像URL）を取得し、新しい列としてExcelに追記して出力するツールです。

## 機能

- Amazon URLからASINを自動抽出
- ASIN（ISBN-10形式）をISBN-13に変換
- openBD APIで書籍情報を取得（日本語書籍に強い）
- 情報が不足している場合はGoogle Books APIでフォールバック取得
- ExcelのURL列を自動検出（列名を指定不要）
- レートリミット対策（指数バックオフ・自動リトライ）

## 動作確認環境

- Python 3.10以上

## インストール

```bash
pip install -r requirements.txt
```

## 使い方

```bash
# 出力ファイルを自動生成（カレントディレクトリに「output.xlsx」を作成）
python3 amazon_book_scraper.py input.xlsx

# 出力ファイルを指定
python3 amazon_book_scraper.py input.xlsx output.xlsx

# Google Books APIキーを指定（画像URLを確実に取得したい場合に推奨）
python3 amazon_book_scraper.py input.xlsx output.xlsx --google-api-key YOUR_API_KEY
```

### オプション

| オプション | 説明 |
|-----------|------|
| `input` | 入力Excelファイル（`.xlsx`）。Amazon URLを含む列が必要 |
| `output` | 出力Excelファイル（省略可）。省略時はカレントディレクトリに `output.xlsx` を生成 |
| `--google-api-key KEY` | Google Books APIキー（省略可）。環境変数 `GOOGLE_BOOKS_API_KEY` でも設定可 |

## 入出力フォーマット

### 入力Excel（例）

| Amazon URL |
|------------|
| https://www.amazon.co.jp/dp/4873115655 |
| https://www.amazon.co.jp/dp/4048930745 |

- Amazon URLを含む列であれば列名は任意（自動検出）
- `amazon.co.jp` / `amazon.com` のURLに対応

### 出力Excel（例）

| Amazon URL | 書籍名 | 著者名 | 画像URL |
|------------|--------|--------|---------|
| https://www.amazon.co.jp/dp/4873115655 | リーダブルコード | Boswell,Dustin ... | https://... |
| https://www.amazon.co.jp/dp/4048930745 | Clean Agile : 基本に立ち戻れ | Martin,RobertC ... | https://... |

入力ファイルの全列はそのまま保持され、末尾に `書籍名` / `著者名` / `画像URL` の3列が追記されます。

## 対応ASINについて

- 数字10桁のASIN（ISBN-10形式）→ ISBN-13に変換して検索
- `B0...` で始まるKindle ASINは書籍情報を取得できません（スキップされます）

## Google Books APIキーの取得方法

APIキーなしでも動作しますが、連続リクエスト時に429エラー（レートリミット）が発生しやすくなります。無料で取得できるため、大量処理時は設定を推奨します。

1. [Google Cloud Console](https://console.cloud.google.com/) にアクセス
2. プロジェクトを作成（または既存のプロジェクトを選択）
3. 「APIとサービス」→「ライブラリ」から **Books API** を有効化
4. 「APIとサービス」→「認証情報」からAPIキーを作成

APIキーは環境変数で設定することもできます：

```bash
export GOOGLE_BOOKS_API_KEY=YOUR_API_KEY
python amazon_book_scraper.py input.xlsx
```

## 使用API

| API | 用途 | 料金 |
|-----|------|------|
| [openBD](https://openbd.jp/) | 書籍名・著者名の取得（日本語書籍に強い） | 無料・キー不要 |
| [Google Books API](https://developers.google.com/books) | フォールバック（書籍名・著者名・画像URL） | 無料枠あり |
