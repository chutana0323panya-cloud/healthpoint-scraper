#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Healthpoint.co.nz 施設情報収集ツール  ─ デスクトップアプリ版
Mac / Windows 両対応（Python 3.10 以上）

【起動方法】
  python3 healthpoint_app.py   (Mac / Linux)
  python  healthpoint_app.py   (Windows)

【必要ライブラリ】
  pip install requests beautifulsoup4 openpyxl
  (tkinter は Python 標準搭載)
"""

# ────────────────────────────────────────────────
#  依存ライブラリの事前チェック
# ────────────────────────────────────────────────
import sys
import subprocess

REQUIRED = {"requests": "requests", "bs4": "beautifulsoup4", "openpyxl": "openpyxl"}
missing_libs = []
for mod, pkg in REQUIRED.items():
    try:
        __import__(mod)
    except ImportError:
        missing_libs.append(pkg)

if missing_libs:
    # tkinter でエラーダイアログを表示してから終了
    try:
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(
            "ライブラリ不足",
            "以下のライブラリをインストールしてください:\n\n"
            + "\n".join(f"  pip install {p}" for p in missing_libs)
            + "\n\nインストール後に再起動してください。",
        )
    except Exception:
        print("以下のライブラリをインストールしてください:")
        for p in missing_libs:
            print(f"  pip install {p}")
    sys.exit(1)

# ────────────────────────────────────────────────
#  標準 / サードパーティ インポート
# ────────────────────────────────────────────────
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext
import threading
import queue
import csv
import json
import time
import os
import re
from datetime import datetime
from pathlib import Path

import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ────────────────────────────────────────────────
#  定数
# ────────────────────────────────────────────────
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
PROGRESS_FILE = "healthpoint_progress.json"
CSV_FIELDS = [
    "施設名", "メールアドレス", "WebサイトURL",
    "都市名", "住所", "電話番号",
    "カテゴリー", "サブカテゴリー", "HealthpointURL",
]
INFO_PAGE_PREFIXES = (
    "what-", "where-", "why-", "how-",
    "related-", "about-", "information",
)
NZ_CITIES = [
    "Auckland Airport",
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
    "Winton", "Lumsden", "Mataura",
]

# ────────────────────────────────────────────────
#  スクレイピングロジック（ノンGUI）
# ────────────────────────────────────────────────

def decode_cf_email(encoded: str) -> str:
    try:
        key = int(encoded[:2], 16)
        return "".join(
            chr(int(encoded[i:i+2], 16) ^ key) for i in range(2, len(encoded), 2)
        )
    except Exception:
        return ""


def extract_city(text: str) -> str:
    for city in NZ_CITIES:
        if city.lower() in text.lower():
            return city
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    return lines[-2] if len(lines) >= 2 else (lines[-1] if lines else "")


def fetch_soup(session: requests.Session, url: str, delay: float, retries: int = 3):
    for attempt in range(retries):
        try:
            time.sleep(delay)
            r = session.get(url, timeout=30)
            if r.status_code == 200:
                return BeautifulSoup(r.text, "html.parser")
            if r.status_code == 404:
                return None
            time.sleep(delay * 2)
        except requests.exceptions.RequestException:
            time.sleep(delay * (attempt + 2))
    return None


def get_categories(session, delay):
    soup = fetch_soup(session, BASE_URL + "/", delay)
    if not soup:
        return []
    cats = []
    bl = soup.find("ul", class_="branch-list")
    if bl:
        for a in bl.find_all("a", href=True):
            href = a["href"].strip()
            if href.startswith("/") and len(href) > 1:
                cats.append({"name": a.get_text(strip=True), "url": BASE_URL + href})
    return cats


def get_subcategory_links(session, category_url, delay):
    soup = fetch_soup(session, category_url, delay)
    if not soup:
        return []
    base = category_url.replace(BASE_URL, "").rstrip("/")
    links, seen = [], set()
    for sec in soup.find_all("section", class_="result-list"):
        if "people" in (sec.get("id") or ""):
            continue
        for a in sec.find_all("a", href=True):
            href = a["href"].strip()
            if not href.startswith(base + "/"):
                continue
            slug = href.rstrip("/").split("/")[-1]
            if any(slug.startswith(p) for p in INFO_PAGE_PREFIXES):
                continue
            if href in seen:
                continue
            seen.add(href)
            links.append({"name": a.get_text(strip=True), "url": BASE_URL + href})
    return links


def _fac_links_from_soup(soup):
    urls = []
    sec = soup.find("section", id="paginator-services")
    if not sec:
        return urls
    for h4 in sec.find_all("h4"):
        a = h4.find("a", href=True)
        if a:
            href = a["href"].strip()
            if href.startswith("/") and href.count("/") >= 3:
                urls.append(BASE_URL + href)
    return urls


def get_all_facility_urls(session, page_url, delay, log_fn=None):
    soup = fetch_soup(session, page_url, delay)
    if not soup or not soup.find("section", id="paginator-services"):
        return []
    all_urls = _fac_links_from_soup(soup)
    pg = soup.find("span", class_="pagination")
    if pg:
        offsets = set()
        for a in pg.find_all("a", class_="page"):
            m = re.search(r"services=(\d+)", a.get("href", ""))
            if m:
                offsets.add(int(m.group(1)))
        for off in sorted(offsets):
            sep = "&" if "?" in page_url else "?"
            paged = fetch_soup(session, f"{page_url}{sep}services={off}", delay)
            if paged:
                pu = _fac_links_from_soup(paged)
                all_urls.extend(pu)
                if log_fn:
                    log_fn(f"      ページ offset={off}: {len(pu)}件")
    return all_urls


def get_facility_info(session, fac_url, cat_name, sc_name, delay):
    soup = fetch_soup(session, fac_url, delay)
    if not soup:
        return None
    info = {f: "" for f in CSV_FIELDS}
    info["カテゴリー"] = cat_name
    info["サブカテゴリー"] = sc_name
    info["HealthpointURL"] = fac_url
    t = soup.find("title")
    if t:
        info["施設名"] = t.get_text().split("•")[0].strip()
    for li in soup.find_all("li"):
        lbl_el = li.find("h4", class_="label-text")
        if not lbl_el:
            continue
        lbl = lbl_el.get_text(strip=True)
        if lbl == "Email":
            cf = li.find("span", attrs={"data-cfemail": True})
            if cf:
                info["メールアドレス"] = decode_cf_email(cf["data-cfemail"])
            else:
                a = li.find("a", href=True)
                if a and "mailto:" in a.get("href", ""):
                    info["メールアドレス"] = a["href"].replace("mailto:", "").strip()
        elif lbl == "Website":
            a = li.find("a", href=True)
            if a and a["href"].startswith("http"):
                info["WebサイトURL"] = a["href"].strip()
        elif lbl == "Phone":
            a = li.find("a", href=True)
            info["電話番号"] = a.get_text(strip=True) if a else ""
    ms = soup.find("section", class_="service-map")
    if ms:
        c = ms.find("div", class_="js-map-container")
        if c:
            p = c.find("p")
            if p:
                addr = p.get_text(separator="\n", strip=True)
                info["住所"] = addr.replace("\n", ", ")
                info["都市名"] = extract_city(addr)
    return info


def save_csv(data, path):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=CSV_FIELDS)
        w.writeheader()
        w.writerows(data)


def save_xlsx(data, path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "施設情報"
    hf = PatternFill(start_color="2E75B6", end_color="2E75B6", fill_type="solid")
    hfont = Font(color="FFFFFF", bold=True, size=11)
    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for ci, field in enumerate(CSV_FIELDS, 1):
        cell = ws.cell(row=1, column=ci, value=field)
        cell.fill = hf
        cell.font = hfont
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    ws.row_dimensions[1].height = 22
    alt = PatternFill(start_color="EBF3FB", end_color="EBF3FB", fill_type="solid")
    lf = Font(color="0563C1", underline="single")
    for ri, row in enumerate(data, 2):
        fill = alt if ri % 2 == 0 else None
        for ci, field in enumerate(CSV_FIELDS, 1):
            val = row.get(field, "")
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.alignment = Alignment(vertical="top")
            cell.border = border
            if fill:
                cell.fill = fill
            if field in ("WebサイトURL", "HealthpointURL") and str(val).startswith("http"):
                cell.hyperlink = val
                cell.font = lf
    for i, w in enumerate([32, 32, 42, 16, 44, 18, 26, 32, 58], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(path)


# ────────────────────────────────────────────────
#  GUI アプリケーション
# ────────────────────────────────────────────────

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Healthpoint 施設情報収集ツール")
        self.resizable(True, True)
        self._set_icon()
        self._build_ui()
        self._worker_thread = None
        self._stop_flag = threading.Event()
        self._queue = queue.Queue()
        self._poll_queue()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ── アイコン設定（エラーを無視） ──────────────
    def _set_icon(self):
        try:
            # Windows: .ico ファイルがある場合
            self.iconbitmap(default="healthpoint.ico")
        except Exception:
            pass

    # ── UI 構築 ───────────────────────────────────
    def _build_ui(self):
        PAD = 10
        self.configure(bg="#F0F4F8")

        # ── タイトル帯 ──
        title_frame = tk.Frame(self, bg="#2E75B6", pady=12)
        title_frame.pack(fill="x")
        tk.Label(
            title_frame,
            text="Healthpoint.co.nz 施設情報収集ツール",
            bg="#2E75B6", fg="white",
            font=("", 15, "bold"),
        ).pack()
        tk.Label(
            title_frame,
            text="全カテゴリーの施設情報を自動収集し、Excel / CSV に出力します",
            bg="#2E75B6", fg="#C7DCEF",
            font=("", 10),
        ).pack()

        # ── 設定エリア ──
        cfg_frame = tk.LabelFrame(self, text="設定", bg="#F0F4F8", padx=PAD, pady=PAD)
        cfg_frame.pack(fill="x", padx=PAD, pady=(PAD, 0))

        # 出力フォルダ
        tk.Label(cfg_frame, text="保存先フォルダ:", bg="#F0F4F8").grid(
            row=0, column=0, sticky="w"
        )
        self._out_dir = tk.StringVar(value=str(Path.home() / "Desktop"))
        tk.Entry(cfg_frame, textvariable=self._out_dir, width=50).grid(
            row=0, column=1, padx=(5, 2), sticky="ew"
        )
        tk.Button(
            cfg_frame, text="参照...", command=self._browse_dir,
            relief="groove",
        ).grid(row=0, column=2, padx=(2, 0))

        # リクエスト間隔
        tk.Label(cfg_frame, text="リクエスト間隔(秒):", bg="#F0F4F8").grid(
            row=1, column=0, sticky="w", pady=(6, 0)
        )
        self._delay = tk.DoubleVar(value=1.5)
        tk.Spinbox(
            cfg_frame, from_=0.5, to=5.0, increment=0.5,
            textvariable=self._delay, width=6,
        ).grid(row=1, column=1, sticky="w", padx=(5, 0), pady=(6, 0))
        tk.Label(
            cfg_frame,
            text="※短すぎるとサイトに負荷をかけます。1.5秒推奨。",
            bg="#F0F4F8", fg="#666",
        ).grid(row=1, column=2, sticky="w", padx=(8, 0), pady=(6, 0))

        cfg_frame.columnconfigure(1, weight=1)

        # ── 進捗表示エリア ──
        prog_frame = tk.LabelFrame(self, text="進捗", bg="#F0F4F8", padx=PAD, pady=PAD)
        prog_frame.pack(fill="x", padx=PAD, pady=(PAD, 0))

        # ステータステキスト
        self._status_var = tk.StringVar(value="待機中")
        tk.Label(
            prog_frame, textvariable=self._status_var,
            bg="#F0F4F8", font=("", 10, "bold"), anchor="w",
        ).pack(fill="x")

        # プログレスバー
        self._pb = ttk.Progressbar(prog_frame, mode="indeterminate", length=400)
        self._pb.pack(fill="x", pady=(4, 0))

        # カウンター
        count_row = tk.Frame(prog_frame, bg="#F0F4F8")
        count_row.pack(fill="x", pady=(6, 0))
        tk.Label(count_row, text="取得件数:", bg="#F0F4F8").pack(side="left")
        self._count_var = tk.StringVar(value="0")
        tk.Label(
            count_row, textvariable=self._count_var,
            bg="#F0F4F8", font=("", 12, "bold"), fg="#2E75B6",
        ).pack(side="left", padx=(4, 0))
        tk.Label(count_row, text="件", bg="#F0F4F8").pack(side="left")

        # ── ログエリア ──
        log_frame = tk.LabelFrame(self, text="ログ", bg="#F0F4F8", padx=PAD, pady=PAD)
        log_frame.pack(fill="both", expand=True, padx=PAD, pady=(PAD, 0))

        self._log = scrolledtext.ScrolledText(
            log_frame, height=16, state="disabled",
            font=("Courier", 9), bg="#1E1E2E", fg="#CDD6F4",
            insertbackground="white",
        )
        self._log.pack(fill="both", expand=True)

        # ── ボタンエリア ──
        btn_frame = tk.Frame(self, bg="#F0F4F8", pady=PAD)
        btn_frame.pack(fill="x", padx=PAD)

        self._start_btn = tk.Button(
            btn_frame, text="▶  収集開始",
            command=self._start, bg="#2E75B6", fg="white",
            font=("", 11, "bold"), relief="flat",
            padx=20, pady=8, cursor="hand2",
        )
        self._start_btn.pack(side="left", padx=(0, 8))

        self._stop_btn = tk.Button(
            btn_frame, text="■  停止",
            command=self._stop, bg="#C0392B", fg="white",
            font=("", 11, "bold"), relief="flat",
            padx=20, pady=8, cursor="hand2",
            state="disabled",
        )
        self._stop_btn.pack(side="left", padx=(0, 8))

        self._open_btn = tk.Button(
            btn_frame, text="📁  出力フォルダを開く",
            command=self._open_out_dir, bg="#27AE60", fg="white",
            font=("", 10), relief="flat",
            padx=16, pady=8, cursor="hand2",
        )
        self._open_btn.pack(side="left", padx=(0, 8))

        tk.Button(
            btn_frame, text="クリア",
            command=self._clear_log, bg="#7F8C8D", fg="white",
            font=("", 10), relief="flat",
            padx=12, pady=8, cursor="hand2",
        ).pack(side="left")

        # 進捗リセットボタン
        tk.Button(
            btn_frame, text="最初からやり直す",
            command=self._reset_progress, bg="#E67E22", fg="white",
            font=("", 9), relief="flat",
            padx=10, pady=8, cursor="hand2",
        ).pack(side="right")

        # ウィンドウサイズ
        self.minsize(700, 600)
        self.geometry("820x700")

    # ── ディレクトリ参照 ──
    def _browse_dir(self):
        d = filedialog.askdirectory(title="保存先フォルダを選択")
        if d:
            self._out_dir.set(d)

    # ── ログ書き込み（スレッドセーフ） ──
    def _log_write(self, msg: str):
        self._queue.put(("log", msg))

    def _count_update(self, n: int):
        self._queue.put(("count", n))

    def _status_update(self, msg: str):
        self._queue.put(("status", msg))

    def _done_signal(self, success: bool, files: list = None):
        self._queue.put(("done", (success, files or [])))

    # ── キューポーリング（メインスレッドで UI 更新） ──
    def _poll_queue(self):
        try:
            while True:
                msg_type, data = self._queue.get_nowait()
                if msg_type == "log":
                    self._log.configure(state="normal")
                    self._log.insert("end", data + "\n")
                    self._log.see("end")
                    self._log.configure(state="disabled")
                elif msg_type == "count":
                    self._count_var.set(str(data))
                elif msg_type == "status":
                    self._status_var.set(data)
                elif msg_type == "done":
                    success, files = data
                    self._pb.stop()
                    self._start_btn.configure(state="normal")
                    self._stop_btn.configure(state="disabled")
                    if success:
                        self._status_var.set("完了！")
                        msg = "収集が完了しました！\n\n出力ファイル:\n" + "\n".join(files)
                        messagebox.showinfo("完了", msg)
                    else:
                        self._status_var.set("停止しました")
                        messagebox.showwarning("停止", "収集を停止しました。\n再度「収集開始」を押すと続きから再開できます。")
        except queue.Empty:
            pass
        self.after(100, self._poll_queue)

    # ── 収集開始 ──
    def _start(self):
        if self._worker_thread and self._worker_thread.is_alive():
            return
        self._stop_flag.clear()
        self._start_btn.configure(state="disabled")
        self._stop_btn.configure(state="normal")
        self._pb.start(10)
        self._status_var.set("収集中...")

        delay = self._delay.get()
        out_dir = self._out_dir.get()
        self._worker_thread = threading.Thread(
            target=self._worker, args=(delay, out_dir), daemon=True
        )
        self._worker_thread.start()

    # ── 収集停止 ──
    def _stop(self):
        self._stop_flag.set()
        self._status_var.set("停止中... 現在のリクエスト完了後に停止します")
        self._stop_btn.configure(state="disabled")

    # ── ログクリア ──
    def _clear_log(self):
        self._log.configure(state="normal")
        self._log.delete("1.0", "end")
        self._log.configure(state="disabled")

    # ── 出力フォルダを開く ──
    def _open_out_dir(self):
        d = self._out_dir.get()
        if os.path.isdir(d):
            if sys.platform == "win32":
                os.startfile(d)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", d])
            else:
                subprocess.Popen(["xdg-open", d])

    # ── 進捗リセット ──
    def _reset_progress(self):
        if self._worker_thread and self._worker_thread.is_alive():
            messagebox.showwarning("実行中", "収集中はリセットできません。先に停止してください。")
            return
        if os.path.exists(PROGRESS_FILE):
            if messagebox.askyesno(
                "確認",
                "前回の進捗データを削除して最初からやり直しますか？\n"
                "（収集済みのデータも消去されます）"
            ):
                os.remove(PROGRESS_FILE)
                self._log_write("進捗データをリセットしました。次回実行時は最初から収集します。")
                self._count_var.set("0")
        else:
            messagebox.showinfo("情報", "リセットする進捗データがありません。")

    # ── ウィンドウ閉じる ──
    def _on_close(self):
        if self._worker_thread and self._worker_thread.is_alive():
            if messagebox.askyesno("確認", "収集中です。終了しますか？\n（進捗は自動保存されています）"):
                self._stop_flag.set()
                self.destroy()
        else:
            self.destroy()

    # ────────────────────────────────────────────────
    #  ワーカースレッド（スクレイピング本体）
    # ────────────────────────────────────────────────
    def _worker(self, delay: float, out_dir: str):
        log = self._log_write
        count_upd = self._count_update
        status_upd = self._status_update

        log("=" * 56)
        log("  Healthpoint 施設情報収集 開始")
        log(f"  開始時刻: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        log("=" * 56)

        # ── 進捗ロード ──
        progress = self._load_progress()
        completed_urls: set[str] = set(progress.get("completed_urls", []))
        scraped_data: list[dict] = progress.get("scraped_data", [])
        seen_hp: set[str] = {r["HealthpointURL"] for r in scraped_data}
        new_count = 0

        if completed_urls:
            log(f"前回の進捗を検出。取得済み: {len(scraped_data)} 件")
            log("続きから再開します。\n")

        count_upd(len(scraped_data))

        session = requests.Session()
        session.headers.update(HEADERS)

        # ── カテゴリー取得 ──
        status_upd("カテゴリー一覧を取得中...")
        log("カテゴリー一覧を取得中...")
        cats = get_categories(session, delay)
        if not cats:
            log("[エラー] カテゴリーを取得できませんでした。ネットワーク接続を確認してください。")
            self._done_signal(False)
            return
        log(f"カテゴリー数: {len(cats)}\n")

        # ── 各カテゴリー処理 ──
        for ci, cat in enumerate(cats, 1):
            if self._stop_flag.is_set():
                break

            log(f"[{ci}/{len(cats)}] カテゴリー: {cat['name']}")
            if cat["url"] in completed_urls:
                log("  → 処理済みのためスキップ\n")
                continue

            status_upd(f"[{ci}/{len(cats)}] {cat['name']} を処理中...")

            subcats = get_subcategory_links(session, cat["url"], delay)
            if not subcats:
                subcats = [{"name": cat["name"], "url": cat["url"]}]
            log(f"  サブカテゴリー数: {len(subcats)}")

            for sc in subcats:
                if self._stop_flag.is_set():
                    break
                sc_label = sc["name"] or sc["url"].split("/")[-2]
                log(f"  └─ {sc_label}")
                if sc["url"] in completed_urls:
                    log("      → 処理済みのためスキップ")
                    continue

                fac_urls = get_all_facility_urls(session, sc["url"], delay, log)
                new_in_sc = [u for u in fac_urls if u not in seen_hp]
                log(f"      施設数: {len(fac_urls)} 件 (新規: {len(new_in_sc)} 件)")

                for i, fac_url in enumerate(fac_urls, 1):
                    if self._stop_flag.is_set():
                        break
                    if fac_url in seen_hp:
                        continue
                    slug = fac_url.rstrip("/").split("/")[-1]
                    info = get_facility_info(session, fac_url, cat["name"], sc_label, delay)
                    if info:
                        scraped_data.append(info)
                        seen_hp.add(fac_url)
                        new_count += 1
                        nm = (info["施設名"] or slug)[:40]
                        log(f"      [{i}/{len(fac_urls)}] {nm}")
                        count_upd(len(scraped_data))
                    if new_count > 0 and new_count % 20 == 0:
                        progress["scraped_data"] = scraped_data
                        self._save_progress(progress)

                if not self._stop_flag.is_set():
                    completed_urls.add(sc["url"])
                progress["completed_urls"] = list(completed_urls)
                progress["scraped_data"] = scraped_data
                self._save_progress(progress)

            if not self._stop_flag.is_set():
                completed_urls.add(cat["url"])
                progress["completed_urls"] = list(completed_urls)
                self._save_progress(progress)
            log("")

        # ── 重複除去 ──
        log("-" * 56)
        log(f"重複除去前: {len(scraped_data)} 件")
        seen_d: set[str] = set()
        unique: list[dict] = []
        for row in scraped_data:
            k = row["HealthpointURL"]
            if k not in seen_d:
                seen_d.add(k)
                unique.append(row)
        log(f"重複除去後: {len(unique)} 件")
        count_upd(len(unique))

        # ── 保存 ──
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        csv_path  = os.path.join(out_dir, f"healthpoint_{ts}.csv")
        xlsx_path = os.path.join(out_dir, f"healthpoint_{ts}.xlsx")
        try:
            os.makedirs(out_dir, exist_ok=True)
            save_csv(unique, csv_path)
            save_xlsx(unique, xlsx_path)
            log(f"\n  CSV  → {csv_path}")
            log(f"  Excel→ {xlsx_path}")
        except Exception as e:
            log(f"[エラー] ファイル保存失敗: {e}")
            self._done_signal(False)
            return

        # 完了処理
        if not self._stop_flag.is_set() and os.path.exists(PROGRESS_FILE):
            os.replace(PROGRESS_FILE, PROGRESS_FILE.replace(".json", "_done.json"))

        log("\n" + "=" * 56)
        log(f"  完了！ 合計 {len(unique)} 件取得")
        log(f"  終了時刻: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        log("=" * 56)

        if self._stop_flag.is_set():
            self._done_signal(False)
        else:
            self._done_signal(True, [csv_path, xlsx_path])

    # ── 進捗管理 ──
    def _load_progress(self) -> dict:
        if os.path.exists(PROGRESS_FILE):
            try:
                with open(PROGRESS_FILE, "r", encoding="utf-8") as f:
                    return json.load(f)
            except (json.JSONDecodeError, IOError):
                pass
        return {"completed_urls": [], "scraped_data": []}

    def _save_progress(self, progress: dict):
        with open(PROGRESS_FILE, "w", encoding="utf-8") as f:
            json.dump(progress, f, ensure_ascii=False, indent=2)


# ────────────────────────────────────────────────
#  エントリーポイント
# ────────────────────────────────────────────────
if __name__ == "__main__":
    app = App()
    app.mainloop()
