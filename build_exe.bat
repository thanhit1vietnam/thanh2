@echo off
chcp 65001 >nul
title Dong goi BTP Tool Pro thanh file EXE
echo ===================================================
echo   TU DONG DONG GOI BTP TOOL PRO THANH FILE .EXE
echo ===================================================
echo.

python --version >nul 2>&1
if errorlevel 1 (
    echo [LOI] May ban chua cai Python hoac chua them vao PATH!
    echo Vui long tai Python 3.11+ tai: https://www.python.org/downloads/
    echo (Nho tich chon "Add Python to PATH" khi cai dat)
    pause
    exit /b 1
)

echo [1/3] Dang cai dat cac thu vien can thiet...
pip install --upgrade pip
pip install -r requirements.txt

echo.
echo [2/3] Dang bien dich ma nguon thanh 1 file .exe duy nhat (co quyen Admin)...
pyinstaller --noconfirm --onefile --windowed --uac-admin --name "BTP_Tool_Pro" main.py

echo.
if exist "dist\BTP_Tool_Pro.exe" (
    echo [3/3] THANH CONG!
    echo File EXE hoan chinh nam tai: %cd%\dist\BTP_Tool_Pro.exe
    explorer dist
) else (
    echo [LOI] Qua trinh dong goi gap su co. Vui long xem thong bao loi o tren.
)
pause
