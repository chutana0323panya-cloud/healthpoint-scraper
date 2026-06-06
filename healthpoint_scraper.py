#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Healthpoint.co.nz 施設情報収集ツール
=====================================================
対象サイト: https://www.healthpoint.co.nz/
取得情報: 施設名・メールアドレス・WebサイトURL・都市名・住所・電話番号・HealthpointURL
出力形式: CSV + Excel(xlsx)

【実行方法】
  python3 healthpoint_scraper.py

【再実行】
  同じコマンドを再度実行すると、前回の続きから再開します。
  最初からやり直す場合は healthpoint_progress.json を削除してください。

【必要ライブラリのインストール】
  pip install requests beautifulsoup4 openpyxl
"""

import requests
from bs4 import BeautifulSoup
import csv
import json
import time
import os
import re
import sys
from datetime import datetime

# ==================== 設定 ====================
BASE_URL = "https://www.healthpoint.co.nz"
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
}
REQUEST_DELAY = 1.5        # リクエスト間隔（秒）。短くするとアクセス負荷増
SAVE_INTERVAL = 20         # 何件ごとに進捗を保存するか
PROGRESS_FILE = "healthpoint_progress.json"

# 出力ファイル名（実行日時を付与）
_ts = datetime.now().strftime("%Y%m%d_%H%M%S")
OUTPUT_CSV  = f"healthpoint_{_ts}.csv"
OUTPUT_XLSX = f"healthpoint_{_ts}.xlsx"

CSV_FIELDS = [
    "施設名", "メールアドレス", "WebサイトURL",
    "都市名", "住所", "電話番号",
    "カテゴリー", "サブカテゴリー", "HealthpointURL",
]

# 情報系ページのURLプレフィックス（施設一覧でないページを除外）
INFO_PAGE_PREFIXES = (
    "what-", "where-", "why-", "how-", "related-",
    "about-", "information-", "information",
)

# ==================== ユーティリティ ====================

def decode_cf_email(encoded: str) -> str:
    """Cloudflare のメールアドレス難読化をデコードする"""
    try:
        key = int(encoded[:2], 16)
        return "".join(
            chr(int(encoded[i : i + 2], 16) ^ key)
            for i in range(2, len(encoded), 2)
        )
    except Exception:
        return ""


def fetch(session: requests.Session, url: str, retries: int = 3) -> BeautifulSoup | None:
    """URLを取得してBeautifulSoupを返す。失敗時は None"""
    for attempt in range(retries):
        try:
            time.sleep(REQUEST_DELAY)
            resp = session.get(url, timeout=30)
            if resp.status_code == 200:
                return BeautifulSoup(resp.text, "html.parser")
            if resp.status_code == 404:
                return None
            print(f"  [警告] HTTP {resp.status_code}: {url}")
            time.sleep(REQUEST_DELAY * 2)
        except requests.exceptions.RequestException as e:
            wait = REQUEST_DELAY * (attempt + 2)
            print(f"  [通信エラー] 試行 {attempt+1}/{retries}: {e} (再試行まで {wait:.0f}秒)")
            time.sleep(wait)
    print(f"  [失敗] {url}")
    return None


# ==================== 都市名の抽出 ====================

NZ_CITIES = [
    "Auckland", "Wellington", "Christchurch", "Hamilton", "Tauranga",
    "Napier", "Hastings", "Dunedin", "Palmerston North", "Nelson",
    "Rotorua", "New Plymouth", "Whangarei", "Invercargill", "Whanganui",
    "Gisborne", "Blenheim", "Pukekohe", "Timaru", "Taupo",
    "Masterton", "Levin", "Upper Hutt", "Lower Hutt", "Porirua",
    "Queenstown", "Wanaka", "Ashburton", "Gore", "Greymouth",
    "Hokitika", "Kaikoura", "Kerikeri", "Kaitaia", "Dargaville",
    "Thames", "Morrinsville", "Te Awamutu", "Cambridge", "Tokoroa",
    "Taumarunui", "Whakatane", "Opotiki", "Wairoa", "Dannevirke",
    "Feilding", "Foxton", "Otaki", "Carterton", "Picton", "Richmond",
    "Motueka", "Takaka", "Westport", "Reefton", "Rangiora", "Kaiapoi",
    "Rolleston", "Lincoln", "Darfield", "Methven", "Geraldine",
    "Temuka", "Oamaru", "Balclutha", "Milton", "Alexandra", "Clyde",
    "Cromwell", "Arrowtown", "Te Anau", "Riverton", "Bluff",
    "Winton", "Lumsden", "Mataura", "Tapanui",
    "Auckland Airport",
]


def extract_city(address_text: str) -> str:
    """住所テキストから都市名を抽出する"""
    for city in NZ_CITIES:
        if city.lower() in address_text.lower():
            return city
    # フォールバック: 改行で分割して後ろから2行目
    lines = [l.strip() for l in address_text.splitlines() if l.strip()]
    if len(lines) >= 2:
        return lines[-2]
    if lines:
        return lines[-1]
    return ""


# ==================== スクレイピング関数 ====================

def get_categories(session: requests.Session) -> list[dict]:
    """トップページからカテゴリー一覧を取得"""
    print("カテゴリー一覧を取得中...")
    soup = fetch(session, BASE_URL + "/")
    if not soup:
        sys.exit("トップページの取得に失敗しました。ネットワーク接続を確認してください。")

    categories = []
    branch_list = soup.find("ul", class_="branch-list")
    if branch_list:
        for a in branch_list.find_all("a", href=True):
            href = a["href"].strip()
            name = a.get_text(strip=True)
            if href.startswith("/") and len(href) > 1:
                categories.append({"name": name, "url": BASE_URL + href})
    return categories


def get_subcategory_links(session: requests.Session, category_url: str) -> list[dict]:
    """カテゴリーページからサブカテゴリーリンクを取得"""
    soup = fetch(session, category_url)
    if not soup:
        return []

    base_path = category_url.replace(BASE_URL, "").rstrip("/")
    links = []
    seen_hrefs = set()

    for section in soup.find_all("section", class_="result-list"):
        # GPs個人ページ(paginator-people)はスキップ
        if "people" in (section.get("id") or ""):
            continue
        for a in section.find_all("a", href=True):
            href = a["href"].strip()
            if not href.startswith(base_path + "/"):
                continue
            slug = href.rstrip("/").split("/")[-1]
            # 情報系ページは除外
            if any(slug.startswith(pfx) for pfx in INFO_PAGE_PREFIXES):
                continue
            if href in seen_hrefs:
                continue
            seen_hrefs.add(href)
            links.append({"name": a.get_text(strip=True), "url": BASE_URL + href})

    return links


def _facility_links_from_soup(soup: BeautifulSoup) -> list[str]:
    """施設一覧ページのBeautifulSoupから施設URLリストを抽出"""
    urls = []
    section = soup.find("section", id="paginator-services")
    if not section:
        return urls
    for h4 in section.find_all("h4"):
        a = h4.find("a", href=True)
        if a:
            href = a["href"].strip()
            # 詳細ページのURLは /cat/subcat/facility/ の3階層以上
            if href.startswith("/") and href.count("/") >= 3:
                urls.append(BASE_URL + href)
    return urls


def get_all_facility_urls(session: requests.Session, page_url: str) -> list[str]:
    """サブカテゴリーページの全施設URL（ページネーション対応）を取得"""
    soup = fetch(session, page_url)
    if not soup:
        return []

    # 施設一覧ページかチェック
    if not soup.find("section", id="paginator-services"):
        return []

    all_urls = _facility_links_from_soup(soup)

    # ページネーション取得
    pagination = soup.find("span", class_="pagination")
    if not pagination:
        return all_urls

    offsets = set()
    for a in pagination.find_all("a", class_="page"):
        m = re.search(r"services=(\d+)", a.get("href", ""))
        if m:
            offsets.add(int(m.group(1)))

    for offset in sorted(offsets):
        sep = "&" if "?" in page_url else "?"
        paged_url = f"{page_url}{sep}services={offset}"
        paged_soup = fetch(session, paged_url)
        if paged_soup:
            page_urls = _facility_links_from_soup(paged_soup)
            all_urls.extend(page_urls)
            print(f"      ページ(offset={offset}): {len(page_urls)}件取得")

    return all_urls


def get_facility_info(
    session: requests.Session,
    facility_url: str,
    category_name: str,
    subcategory_name: str,
) -> dict | None:
    """施設詳細ページから情報を抽出"""
    soup = fetch(session, facility_url)
    if not soup:
        return None

    info = {
        "施設名": "",
        "メールアドレス": "",
        "WebサイトURL": "",
        "都市名": "",
        "住所": "",
        "電話番号": "",
        "カテゴリー": category_name,
        "サブカテゴリー": subcategory_name,
        "HealthpointURL": facility_url,
    }

    # 施設名: タイトルタグから取得
    title_tag = soup.find("title")
    if title_tag:
        info["施設名"] = title_tag.get_text().split("•")[0].strip()

    # コンタクト情報: <h4 class="label-text">ラベル</h4> のパターン
    for li in soup.find_all("li"):
        label_el = li.find("h4", class_="label-text")
        if not label_el:
            continue
        label = label_el.get_text(strip=True)

        if label == "Email":
            cf = li.find("span", attrs={"data-cfemail": True})
            if cf:
                info["メールアドレス"] = decode_cf_email(cf["data-cfemail"])
            else:
                a = li.find("a", href=True)
                if a and "mailto:" in a.get("href", ""):
                    info["メールアドレス"] = a["href"].replace("mailto:", "").strip()

        elif label == "Website":
            a = li.find("a", href=True)
            if a and a["href"].startswith("http"):
                info["WebサイトURL"] = a["href"].strip()

        elif label == "Phone":
            a = li.find("a", href=True)
            if a:
                # tel: リンクのテキストから取得
                info["電話番号"] = a.get_text(strip=True)
            else:
                p = li.find("p")
                if p:
                    info["電話番号"] = p.get_text(strip=True)

    # 住所・都市: マップセクションの <p> テキストから取得
    map_section = soup.find("section", class_="service-map")
    if map_section:
        container = map_section.find("div", class_="js-map-container")
        if container:
            p = container.find("p")
            if p:
                addr_text = p.get_text(separator="\n", strip=True)
                info["住所"] = addr_text.replace("\n", ", ")
                info["都市名"] = extract_city(addr_text)

    return info


# ==================== 進捗管理 ====================

def load_progress() -> dict:
    if os.path.exists(PROGRESS_FILE):
        try:
            with open(PROGRESS_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except (json.JSONDecodeError, IOError):
            pass
    return {"completed_urls": [], "scraped_data": []}


def save_progress(progress: dict):
    with open(PROGRESS_FILE, "w", encoding="utf-8") as f:
        json.dump(progress, f, ensure_ascii=False, indent=2)


# ==================== 出力 ====================

def save_csv(data: list[dict], filename: str):
    with open(filename, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_FIELDS)
        writer.writeheader()
        writer.writerows(data)
    print(f"  CSV  → {filename}")


def save_xlsx(data: list[dict], filename: str):
    try:
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        from openpyxl.utils import get_column_letter
    except ImportError:
        print("  [スキップ] openpyxl がインストールされていません。")
        print("  インストール: pip install openpyxl")
        return

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "施設情報"

    # ヘッダースタイル
    hdr_fill = PatternFill(start_color="2E75B6", end_color="2E75B6", fill_type="solid")
    hdr_font = Font(color="FFFFFF", bold=True, size=11)
    hdr_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col_i, field in enumerate(CSV_FIELDS, 1):
        cell = ws.cell(row=1, column=col_i, value=field)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = hdr_align
        cell.border = border

    ws.row_dimensions[1].height = 22

    # データ行
    link_font = Font(color="0563C1", underline="single")
    alt_fill = PatternFill(start_color="EBF3FB", end_color="EBF3FB", fill_type="solid")

    for row_i, row in enumerate(data, 2):
        fill = alt_fill if row_i % 2 == 0 else None
        for col_i, field in enumerate(CSV_FIELDS, 1):
            val = row.get(field, "")
            cell = ws.cell(row=row_i, column=col_i, value=val)
            cell.alignment = Alignment(vertical="top", wrap_text=False)
            cell.border = border
            if fill:
                cell.fill = fill
            # URLはハイパーリンク
            if field in ("WebサイトURL", "HealthpointURL") and str(val).startswith("http"):
                cell.hyperlink = val
                cell.font = link_font

    # 列幅
    col_widths = [32, 32, 42, 16, 44, 18, 26, 32, 58]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # ヘッダー固定
    ws.freeze_panes = "A2"

    # オートフィルター
    ws.auto_filter.ref = ws.dimensions

    wb.save(filename)
    print(f"  Excel → {filename}")


# ==================== メイン ====================

def main():
    print("=" * 60)
    print("  Healthpoint.co.nz 施設情報収集ツール")
    print("=" * 60)
    print(f"  開始時刻: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print()

    # 依存ライブラリの確認
    missing = []
    for lib in ("requests", "bs4", "openpyxl"):
        try:
            __import__(lib)
        except ImportError:
            missing.append(lib if lib != "bs4" else "beautifulsoup4")
    if missing:
        print("[エラー] 以下のライブラリが不足しています:")
        for m in missing:
            print(f"  pip install {m}")
        sys.exit(1)

    # 進捗の読み込み（再実行対応）
    progress = load_progress()
    completed_urls: set[str] = set(progress.get("completed_urls", []))
    scraped_data: list[dict] = progress.get("scraped_data", [])
    seen_hp_urls: set[str] = {r["HealthpointURL"] for r in scraped_data}

    if completed_urls:
        print(f"前回の進捗を検出。取得済み施設数: {len(scraped_data)} 件")
        print("前回の続きから再開します。\n")

    session = requests.Session()

    # Step 1: カテゴリー取得
    categories = get_categories(session)
    print(f"カテゴリー数: {len(categories)}\n")

    new_count = 0

    # Step 2: 各カテゴリーを処理
    for cat_idx, cat in enumerate(categories, 1):
        print(f"[カテゴリー {cat_idx}/{len(categories)}] {cat['name']}")

        if cat["url"] in completed_urls:
            print("  → 処理済みのためスキップ\n")
            continue

        # Step 3: サブカテゴリー取得
        subcats = get_subcategory_links(session, cat["url"])

        if not subcats:
            # サブカテゴリーなし → カテゴリー自体が施設一覧の可能性
            subcats = [{"name": cat["name"], "url": cat["url"]}]

        print(f"  サブカテゴリー数: {len(subcats)}")

        for sc in subcats:
            sc_label = sc["name"] or sc["url"].split("/")[-2]
            print(f"  └─ {sc_label}")

            if sc["url"] in completed_urls:
                print("      → 処理済みのためスキップ")
                continue

            # Step 4: 施設URLの全件取得（ページネーション対応）
            fac_urls = get_all_facility_urls(session, sc["url"])
            new_in_subcat = [u for u in fac_urls if u not in seen_hp_urls]
            print(f"      施設数: {len(fac_urls)} 件 (新規: {len(new_in_subcat)} 件)")

            # Step 5: 各施設の詳細取得
            for i, fac_url in enumerate(fac_urls, 1):
                if fac_url in seen_hp_urls:
                    continue

                slug = fac_url.rstrip("/").split("/")[-1]
                print(f"      [{i}/{len(fac_urls)}] {slug}", end="", flush=True)

                info = get_facility_info(session, fac_url, cat["name"], sc_label)
                if info:
                    scraped_data.append(info)
                    seen_hp_urls.add(fac_url)
                    new_count += 1
                    name_short = (info["施設名"] or slug)[:35]
                    print(f" → {name_short}")
                else:
                    print(" → 取得失敗")

                # 定期的に進捗を保存
                if new_count > 0 and new_count % SAVE_INTERVAL == 0:
                    progress["scraped_data"] = scraped_data
                    save_progress(progress)
                    print(f"      [進捗保存] 累計 {len(scraped_data)} 件")

            completed_urls.add(sc["url"])
            progress["completed_urls"] = list(completed_urls)
            progress["scraped_data"] = scraped_data
            save_progress(progress)

        completed_urls.add(cat["url"])
        progress["completed_urls"] = list(completed_urls)
        save_progress(progress)
        print()

    # Step 6: 重複除去
    print("-" * 60)
    print(f"重複除去前: {len(scraped_data)} 件")
    seen_dedup: set[str] = set()
    unique_data: list[dict] = []
    for row in scraped_data:
        key = row["HealthpointURL"]
        if key not in seen_dedup:
            seen_dedup.add(key)
            unique_data.append(row)
    print(f"重複除去後: {len(unique_data)} 件")

    # Step 7: 出力
    print("\n出力ファイルを保存中...")
    save_csv(unique_data, OUTPUT_CSV)
    save_xlsx(unique_data, OUTPUT_XLSX)

    # 完了後に進捗ファイルをリネーム（次回は最初から実行可能）
    if os.path.exists(PROGRESS_FILE):
        done_file = PROGRESS_FILE.replace(".json", "_done.json")
        os.replace(PROGRESS_FILE, done_file)

    print()
    print("=" * 60)
    print(f"  完了！ 合計 {len(unique_data)} 件の施設情報を取得しました。")
    print(f"  終了時刻: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 60)


if __name__ == "__main__":
    main()
