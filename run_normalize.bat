@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"

echo ========================================
echo 郵便番号データ正規化・システム出力
echo ========================================
echo.

where python >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python が見つかりません。PATH に python を追加してください。
    pause
    exit /b 1
)

echo [1/2] 依存パッケージを確認しています...
python -m pip install -r requirements.txt -q
if errorlevel 1 (
    echo [ERROR] pip install に失敗しました。
    pause
    exit /b 1
)

echo [2/2] 正規化と出力を実行しています...
python normalize_ken_all.py
if errorlevel 1 (
    echo [ERROR] 処理に失敗しました。
    pause
    exit /b 1
)

echo.
echo [OK] 完了しました。
echo   - utf_ken_all_normalized.csv
echo   - 郵便番号_system.csv
echo   - 郵便番号_system.xlsx
echo.
pause
endlocal
exit /b 0
