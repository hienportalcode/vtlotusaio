#!/bin/bash

echo "========================================"
echo "Building VTLotusAIO"
echo "========================================"

# Xóa các file build cũ
rm -rf build dist VTLotusAIO.spec

# Build với PyInstaller
echo ""
echo "[1/3] Building executable..."
pyinstaller --onefile \
    --name="VTLotusAIO" \
    --add-data "nhaplieuapihienportal.json:." \
    --add-data "VTLotusAIO.ui:." \
    --hidden-import=gspread \
    --hidden-import=google.oauth2.service_account \
    --hidden-import=google.generativeai \
    --hidden-import=PIL \
    --hidden-import=docx \
    --hidden-import=mailmerge \
    --hidden-import=lxml.etree \
    --hidden-import=openpyxl \
    --hidden-import=pandas \
    --console \
    Nhap02.py

if [ $? -ne 0 ]; then
    echo ""
    echo "[ERROR] Build failed!"
    exit 1
fi

echo ""
echo "[2/3] Cleaning up..."
rm -rf build VTLotusAIO.spec

echo ""
echo "[3/3] Verifying output..."
if [ -f "dist/VTLotusAIO" ]; then
    echo ""
    echo "========================================"
    echo "BUILD SUCCESS!"
    echo "========================================"
    echo "Output: dist/VTLotusAIO"
    ls -lh dist/VTLotusAIO
    echo ""
    echo "All required files are packed inside."
    echo "========================================"
else
    echo ""
    echo "[ERROR] Output file not found!"
    exit 1
fi
