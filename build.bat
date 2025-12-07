@echo off
echo ========================================
echo Building VTLotusAIO.exe
echo ========================================

REM Xóa các file build cũ
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist
if exist VTLotusAIO.spec del VTLotusAIO.spec

REM Build với PyInstaller
echo.
echo [1/3] Building executable...
pyinstaller --onefile ^
    --name="VTLotusAIO" ^
    --add-data "nhaplieuapihienportal.json;." ^
    --add-data "VTLotusAIO.ui;." ^
    --hidden-import=gspread ^
    --hidden-import=google.oauth2.service_account ^
    --hidden-import=google.generativeai ^
    --hidden-import=PIL ^
    --hidden-import=docx ^
    --hidden-import=mailmerge ^
    --hidden-import=lxml.etree ^
    --hidden-import=openpyxl ^
    --hidden-import=pandas ^
    --console ^
    Nhap02.py

if errorlevel 1 (
    echo.
    echo [ERROR] Build failed!
    pause
    exit /b 1
)

echo.
echo [2/3] Cleaning up...
rmdir /s /q build
del VTLotusAIO.spec

echo.
echo [3/3] Verifying output...
if exist "dist\VTLotusAIO.exe" (
    echo.
    echo ========================================
    echo BUILD SUCCESS!
    echo ========================================
    echo Output: dist\VTLotusAIO.exe
    echo Size: 
    dir "dist\VTLotusAIO.exe" | find "VTLotusAIO.exe"
    echo.
    echo All required files are packed inside the EXE.
    echo ========================================
) else (
    echo.
    echo [ERROR] Output file not found!
)

pause
