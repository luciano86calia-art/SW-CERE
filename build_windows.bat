@echo off
setlocal
cd /d %~dp0
py -3.12 -m venv .venv
call .venv\Scripts\activate
python -m pip install --upgrade pip
pip install -r requirements.txt pyinstaller==6.11.1
pyinstaller --noconfirm --clean --windowed --name StoricoAlberiCera --collect-all PySide6 --collect-all cv2 --collect-all qrcode --add-data "assets;assets" src\app.py
if errorlevel 1 exit /b 1
echo Build completata: dist\StoricoAlberiCera\StoricoAlberiCera.exe
