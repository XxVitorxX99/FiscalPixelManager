@echo off
cd /d "%~dp0"
py -m venv .venv || goto erro
call .venv\Scripts\activate
pip install -r requirements.txt pyinstaller || goto erro
pyinstaller --noconfirm --onefile --windowed --name FiscalPixelManager --collect-all playwright --collect-all keyring --add-data "assets;assets" main.py || goto erro
echo Pronto: dist\FiscalPixelManager.exe
pause
exit /b
:erro
echo Falhou. Veja a mensagem acima.
pause
