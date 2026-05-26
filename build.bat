@echo off
title PyInstaller Builder
echo ====================================================
echo   BUILD SYSTEM: Brother QL-800 Manager Tool (.exe)
echo ====================================================
echo.

:: Membersihkan sisa build lama agar tidak bentrok
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist

echo [+] Menjalankan PyInstaller dengan Hak Akses Admin Spooler...
:: --uac-admin wajib ada agar .exe meminta permission administrator saat diklik user
:: --hidden-import memastikan win32print ikut dibundle tanpa terputus
python -m PyInstaller --onefile --noconsole --uac-admin --hidden-import=win32print --name "Brother_QL800_Manager" app.py

echo [+] Menyalin file konfigurasi...
if exist config.json copy config.json dist\config.json
echo.
echo ====================================================
if exist "dist\Brother_QL800_Manager.exe" (
    echo [SUKSES] File .exe berhasil dibuat!
    echo Lokasi: dist\Brother_QL800_Manager.exe
) else (
    echo [GAGAL] Terjadi error saat compile. 
    echo Silakan periksa log error di atas sebelum menutup jendela ini.
)
echo ====================================================
echo.
pause