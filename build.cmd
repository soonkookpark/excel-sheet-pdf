@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo 먼저 Python 가상 환경과 requirements-dev.txt를 설치해주세요.
  exit /b 1
)
.venv\Scripts\python.exe -m PyInstaller --noconfirm --clean --windowed --name SheetPDF --distpath 실행 --workpath build --icon "ui\assets\sheetpdf.ico" --add-data "ui;ui" --collect-all webview app.py
if errorlevel 1 exit /b 1
echo 실행\SheetPDF\SheetPDF.exe 빌드 완료
