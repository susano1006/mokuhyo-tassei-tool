@echo off
rem 目標達成表 転記ツール を exe にするバッチ
rem  使い方: このファイルをダブルクリック（Python 3.10 以降が必要）
setlocal
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo [1/4] 仮想環境を作っています...
    python -m venv .venv
    if errorlevel 1 goto :err
)
set "PY=.venv\Scripts\python.exe"

echo [2/4] 必要なライブラリを入れています...
"%PY%" -m pip install --disable-pip-version-check -q -r requirements.txt
if errorlevel 1 goto :err

echo [3/4] テストを実行しています...
"%PY%" -m pytest -q
if errorlevel 1 (
    echo テストに失敗しました。exe は作りません。
    goto :err
)

echo [4/4] exe を作っています（数分かかります）...
"%PY%" -m PyInstaller --noconfirm --clean --onefile --windowed ^
    --name MokuhyoTassei ^
    --hidden-import xlwings ^
    --hidden-import pythoncom ^
    --hidden-import pywintypes ^
    --hidden-import win32com.client ^
    app.py
if errorlevel 1 goto :err

echo.
echo 完成しました: %~dp0dist\MokuhyoTassei.exe
pause
exit /b 0

:err
echo.
echo エラーで止まりました。上のメッセージを確認してください。
pause
exit /b 1
