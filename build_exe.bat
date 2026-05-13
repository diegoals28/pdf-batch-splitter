@echo off
REM Rebuild del .exe de Voucher Splitter
REM Salida: dist\VoucherSplitter.exe
cd /d "%~dp0"
py -m PyInstaller --noconfirm --onefile --windowed ^
    --add-data "templates;templates" ^
    --name "VoucherSplitter" ^
    launcher.py
echo.
echo Listo. Ejecutable en: %~dp0dist\VoucherSplitter.exe
pause
