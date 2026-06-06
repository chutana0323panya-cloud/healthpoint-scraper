#!/bin/bash
# ============================================================
#  Healthpoint 施設情報収集ツール - Mac セットアップスクリプト
# ============================================================
echo "======================================================"
echo "  Healthpoint 施設情報収集ツール セットアップ (Mac)"
echo "======================================================"
echo ""

# Python3 の確認
if ! command -v python3 &>/dev/null; then
    echo "[エラー] Python3 が見つかりません。"
    echo "https://www.python.org/downloads/ からインストールしてください。"
    exit 1
fi

PYVER=$(python3 -c "import sys; print(f'{sys.version_info.major}.{sys.version_info.minor}')")
echo "Python バージョン: $PYVER"

# pip でライブラリをインストール
echo ""
echo "必要なライブラリをインストールします..."
python3 -m pip install --upgrade pip --quiet
python3 -m pip install requests beautifulsoup4 openpyxl --quiet

echo ""
echo "インストール完了！"
echo ""
echo "======================================================"
echo "  起動するには次のコマンドを実行してください:"
echo ""
echo "    python3 healthpoint_app.py"
echo ""
echo "  または healthpoint_app.py をダブルクリックしてください。"
echo "======================================================"
