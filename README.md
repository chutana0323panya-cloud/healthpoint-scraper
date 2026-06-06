# Healthpoint 施設情報収集ツール

ニュージーランドの医療機関・施設検索サイト [Healthpoint](https://www.healthpoint.co.nz/) から施設情報を自動収集するデスクトップアプリケーションです。

## 機能

- 全カテゴリー・全サブカテゴリーを自動巡回
- 施設名・メールアドレス・WebサイトURL・都市名・住所・電話番号・HealthpointURLを取得
- 重複データの自動除外
- 途中停止・再開機能（進捗の自動保存）
- Excel（.xlsx）＋ CSV の2形式で出力
- **Mac / Windows 両対応のGUIアプリ**

## 収集対象フィールド

| フィールド | 説明 |
|-----------|------|
| 施設名 | 病院名・クリニック名・会社名 |
| メールアドレス | 施設連絡先 |
| WebサイトURL | 公式サイト |
| 都市名 | Auckland / Wellington / Christchurch 等 |
| 住所 | 番地・区・都市・郵便番号 |
| 電話番号 | 施設電話番号 |
| カテゴリー | Healthpoint の大分類 |
| サブカテゴリー | Healthpoint の小分類 |
| HealthpointURL | 施設詳細ページのURL |

## 動作環境

- Python 3.10 以上
- macOS 11.0 以降 / Windows 10 以降

## セットアップ（初回のみ）

### Mac

```bash
chmod +x setup_mac.sh
./setup_mac.sh
```

### Windows

`setup_windows.bat` をダブルクリック

### 手動インストール

```bash
pip install -r requirements.txt
```

## 起動方法

### GUIアプリ（推奨）

```bash
python3 healthpoint_app.py       # Mac
python  healthpoint_app.py       # Windows
```

Windows では `起動.bat` をダブルクリックでも起動できます。

### コマンドライン版

```bash
python3 healthpoint_scraper.py
```

## ファイル構成

```
healthpoint_app.py       - GUIアプリ本体（Mac/Windows共通）
healthpoint_scraper.py   - コマンドライン版スクリプト
setup_mac.sh             - Macセットアップスクリプト
setup_windows.bat        - Windowsセットアップスクリプト
起動.bat                 - Windowsワンクリック起動
requirements.txt         - 必要ライブラリ
操作マニュアル.docx       - 操作マニュアル（日本語）
```

## 注意事項

- 本ツールはHealthpointの**公開情報**を収集するものです
- サイトへの過度なアクセスを避けるため、リクエスト間隔は1.5秒以上を推奨します
- 収集した情報の利用にあたっては、各施設・Healthpointの利用規約をご確認ください
- 収集件数・所要時間はサイトの規模によって異なります（全カテゴリーで数時間程度）

## ライセンス

MIT License
