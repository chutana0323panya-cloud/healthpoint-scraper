@echo off
chcp 65001 > nul
python healthpoint_app.py
if errorlevel 1 (
    echo.
    echo [エラー] 起動に失敗しました。
    echo setup_windows.bat を先に実行してください。
    pause
)
