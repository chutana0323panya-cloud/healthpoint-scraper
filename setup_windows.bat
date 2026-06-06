@echo off
chcp 65001 > nul
echo ======================================================
echo   Healthpoint 施設情報収集ツール セットアップ (Windows)
echo ======================================================
echo.

REM Python の確認
python --version >nul 2>&1
if errorlevel 1 (
    echo [エラー] Python が見つかりません。
    echo https://www.python.org/downloads/ からインストールしてください。
    echo インストール時に「Add Python to PATH」にチェックを入れてください。
    pause
    exit /b 1
)

for /f "tokens=2" %%v in ('python --version 2^>^&1') do set PYVER=%%v
echo Python バージョン: %PYVER%
echo.

REM ライブラリのインストール
echo 必要なライブラリをインストールします...
python -m pip install --upgrade pip --quiet
python -m pip install requests beautifulsoup4 openpyxl --quiet

echo.
echo インストール完了！
echo.
echo ======================================================
echo   起動するには次のいずれかを実行してください:
echo.
echo   1. このフォルダ内の「起動.bat」をダブルクリック
echo   2. コマンドプロンプトで: python healthpoint_app.py
echo ======================================================
echo.
pause
