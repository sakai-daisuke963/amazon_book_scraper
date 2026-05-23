#!/usr/bin/env python3
"""
Amazon Book Data Scraper
Amazon URLからISBNを抽出し、openBD・Google Books APIで
書籍情報（書籍名・著者名・画像URL）を取得してExcelに追記する。

使い方:
    python amazon_book_scraper.py <入力Excel> [出力Excel]

    出力Excelを省略すると、カレントディレクトリに「output.xlsx」を生成する。

オプション:
    --google-api-key KEY    Google Books APIキー（省略可。環境変数 GOOGLE_BOOKS_API_KEY でも設定可）
                            ※ 画像URLを確実に取得したい場合はAPIキーを推奨（無料で取得可能）。
"""

import argparse
import os
import random
import re
import sys
import time
from pathlib import Path

import requests
import pandas as pd

HEADERS = {'User-Agent': 'Mozilla/5.0 (compatible; BookScraper/1.0)'}


# ── ISBN ユーティリティ ──────────────────────────────────────────────────────

def extract_asin_from_url(url: str) -> str | None:
    """Amazon URLからASINを抽出する"""
    for pattern in [
        r'/dp/([A-Z0-9]{10})',
        r'/gp/product/([A-Z0-9]{10})',
        r'/exec/obidos/ASIN/([A-Z0-9]{10})',
    ]:
        m = re.search(pattern, str(url))
        if m:
            return m.group(1)
    return None


def isbn10_to_isbn13(isbn10: str) -> str:
    """ISBN-10 → ISBN-13 変換"""
    base = '978' + isbn10[:9]
    total = sum((3 if i % 2 else 1) * int(d) for i, d in enumerate(base))
    check = (10 - (total % 10)) % 10
    return base + str(check)


def asin_to_isbn13(asin: str) -> str | None:
    """数字10桁のASINをISBN-13に変換。Kindle ASIN（B0XXX...）はNoneを返す"""
    asin = asin.strip().upper()
    if re.match(r'^\d{9}[\dX]$', asin):
        return isbn10_to_isbn13(asin)
    return None


# ── API クライアント ─────────────────────────────────────────────────────────

def fetch_openbd(isbn13: str) -> dict:
    """openBD API で書籍名・著者名を取得（日本語書籍に強い）"""
    try:
        resp = requests.get(
            f'https://api.openbd.jp/v1/get?isbn={isbn13}',
            headers=HEADERS, timeout=10,
        )
        resp.raise_for_status()
        data = resp.json()
        if data and data[0]:
            s = data[0].get('summary', {})
            return {
                'title':     s.get('title', ''),
                'author':    s.get('author', ''),
                'image_url': s.get('cover', ''),
            }
    except Exception as e:
        print(f"    [openBD] エラー: {e}")
    return {'title': '', 'author': '', 'image_url': ''}



def fetch_google_books(isbn13: str, api_key: str = '') -> dict:
    """
    Google Books API で書籍名・著者名・表紙画像URLを取得する（最終フォールバック）。
    APIキーなしでは連続リクエスト時に429が発生しやすい。
    APIキー取得: https://console.cloud.google.com/ (Books API を有効化)
    ref: https://developers.google.com/books/docs/v1/using
    """
    params = {'q': f'isbn:{isbn13}'}
    if api_key:
        params['key'] = api_key

    max_wait = 64
    wait = 2
    for attempt in range(5):
        try:
            resp = requests.get(
                'https://www.googleapis.com/books/v1/volumes',
                params=params, headers=HEADERS, timeout=10,
            )
            if resp.status_code == 429:
                jitter = random.uniform(0, wait * 0.5)
                actual_wait = wait + jitter
                print(f"    [Google Books] レートリミット。{actual_wait:.1f}秒後にリトライ ({attempt + 1}/5)...")
                time.sleep(actual_wait)
                wait = min(wait * 2, max_wait)
                continue
            resp.raise_for_status()
            items = resp.json().get('items', [])
            if items:
                vi = items[0].get('volumeInfo', {})
                links = vi.get('imageLinks', {})
                image_url = ''
                for key in ['large', 'medium', 'small', 'thumbnail', 'smallThumbnail']:
                    if key in links:
                        image_url = links[key].replace('http://', 'https://')
                        break
                return {
                    'title':     vi.get('title', ''),
                    'author':    ', '.join(vi.get('authors', [])),
                    'image_url': image_url,
                }
            return {'title': '', 'author': '', 'image_url': ''}
        except Exception as e:
            print(f"    [Google Books] エラー: {e}")
            break
    return {'title': '', 'author': '', 'image_url': ''}


# ── URL 列の自動検出 ─────────────────────────────────────────────────────────

def find_url_column(df: pd.DataFrame) -> str | None:
    """DataFrame の列のうち Amazon URL を含む列名を返す"""
    for col in df.columns:
        vals = df[col].dropna().astype(str)
        if vals.str.contains('amazon.co.jp', regex=False).any() or \
           vals.str.contains('amazon.com', regex=False).any():
            return col
    return None


# ── 出力ファイルパスの生成 ───────────────────────────────────────────────────

def make_output_path() -> str:
    """出力ファイルパスを自動生成する（カレントディレクトリに「output.xlsx」）"""
    return str(Path.cwd() / f'output.xlsx')


# ── メイン処理 ───────────────────────────────────────────────────────────────

def process(input_path: str, output_path: str, google_api_key: str = ''):
    print(f"\n読み込み中: {input_path}")
    df = pd.read_excel(input_path, dtype=str)
    print(f"  行数: {len(df)}, 列数: {len(df.columns)}")

    url_col = find_url_column(df)
    if url_col is None:
        print("エラー: Amazon URL を含む列が見つかりませんでした。")
        sys.exit(1)
    print(f"  URL列: '{url_col}'")
    print(f"  出力先: {output_path}\n")

    if google_api_key:
        print("  [Google Books] APIキーあり")
    else:
        print("  ヒント: 画像URLを確実に取得するには --google-api-key を指定してください。")
    print()

    titles, authors, images = [], [], []
    total = len(df)

    for i, row in df.iterrows():
        url = str(row[url_col]) if pd.notna(row[url_col]) else ''
        print(f"[{i + 1}/{total}] {url[:70]}")

        asin = extract_asin_from_url(url)
        if not asin:
            print("  → ASINを抽出できませんでした（スキップ）")
            titles.append(''); authors.append(''); images.append('')
            continue

        isbn13 = asin_to_isbn13(asin)
        if not isbn13:
            print(f"  → ASIN={asin} はISBNに変換できません（Kindle/非書籍ASINの可能性）")
            titles.append(''); authors.append(''); images.append('')
            continue

        print(f"  ASIN: {asin}  →  ISBN-13: {isbn13}")

        # ① openBD（書籍名・著者名。日本語書籍に強い）
        ob = fetch_openbd(isbn13)
        title  = ob['title']
        author = ob['author']
        image  = ob['image_url']

        # ② Google Books（書籍名・著者名・画像のフォールバック）
        if not title or not image:
            gb = fetch_google_books(isbn13, api_key=google_api_key)
            title  = title  or gb['title']
            author = author or gb['author']
            image  = image  or gb['image_url']

        print(f"  書籍名: {title  or '(取得失敗)'}")
        print(f"  著者名: {author or '(取得失敗)'}")
        print(f"  画像URL: {'あり' if image else 'なし'}")

        titles.append(title)
        authors.append(author)
        images.append(image)

        time.sleep(1.0)  # APIレートリミット対策（1秒待機）

    df['書籍名'] = titles
    df['著者名'] = authors
    df['画像URL'] = images

    df.to_excel(output_path, index=False)

    success = sum(1 for t in titles if t)
    img_success = sum(1 for img in images if img)
    print(f"\n完了: {output_path}")
    print(f"  処理件数: {total} 件  /  書籍情報取得: {success} 件  /  画像URL取得: {img_success} 件")


# ── エントリポイント ─────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description='Amazon URLリストから書籍情報を取得してExcelに追記するツール'
    )
    parser.add_argument('input', help='入力Excelファイル (.xlsx)')
    parser.add_argument('output', nargs='?', default=None,
                        help='出力Excelファイル (.xlsx)。省略時はカレントディレクトリに「output.xlsx」を生成')
    parser.add_argument('--google-api-key',
                        default=os.environ.get('GOOGLE_BOOKS_API_KEY', ''),
                        help='Google Books APIキー（https://console.cloud.google.com/ で取得）')
    args = parser.parse_args()

    output = args.output or make_output_path()
    process(args.input, output, google_api_key=args.google_api_key)


if __name__ == '__main__':
    main()
