@echo off
chcp 65001 > nul
echo ================================================
echo   BUILD EXE — PO Automation SAP ME21N
echo ================================================
echo.

:: Pastikan PyInstaller tersedia
pip show pyinstaller > nul 2>&1
if errorlevel 1 (
    echo [INFO] Menginstall PyInstaller...
    pip install pyinstaller
    if errorlevel 1 (
        echo [ERROR] Gagal install PyInstaller
        pause & exit /b 1
    )
)

:: Bersihkan hasil build sebelumnya
echo [INFO] Membersihkan build lama...
if exist dist\PO_Automation     rmdir /s /q dist\PO_Automation
if exist dist\PO_Automation.exe del /q dist\PO_Automation.exe
if exist build                  rmdir /s /q build
if exist PO_Automation.spec     del /q PO_Automation.spec

echo [INFO] Mulai build...
echo.

:: --onedir menghasilkan folder dist\PO_Automation\ berisi .exe + DLL terpisah
:: Ini jauh lebih jarang terkena false positive daripada --onefile
:: karena --onefile mengekstrak dirinya sendiri ke temp saat run (pola malware)
pyinstaller ^
    --onedir ^
    --console ^
    --name "PO_Automation" ^
    --hidden-import pyperclip ^
    --hidden-import pyautogui ^
    --hidden-import pyscreeze ^
    --hidden-import PIL ^
    --hidden-import win32gui ^
    --hidden-import win32con ^
    --hidden-import win32api ^
    --hidden-import win32print ^
    --hidden-import win32com ^
    --hidden-import win32com.client ^
    --hidden-import xlwings ^
    --hidden-import openpyxl ^
    --hidden-import openpyxl.styles ^
    --hidden-import pandas ^
    --hidden-import pandas.io.formats.excel ^
    main.py

echo.
if exist dist\PO_Automation\PO_Automation.exe (
    echo ================================================
    echo   BUILD BERHASIL!
    echo ================================================
    echo.

    :: Salin config.ini ke dalam folder dist\PO_Automation\
    copy config.ini dist\PO_Automation\config.ini > nul
    echo [INFO] config.ini disalin ke dist\PO_Automation\

    :: Buat folder logs
    if not exist dist\PO_Automation\logs mkdir dist\PO_Automation\logs

    echo.
    echo   Folder EXE : dist\PO_Automation\
    echo   File EXE   : dist\PO_Automation\PO_Automation.exe
    echo   Config     : dist\PO_Automation\config.ini  ^<-- edit jika path berubah
    echo   Log        : dist\PO_Automation\logs\automation.log
    echo.
    echo   Untuk distribusi: ZIP dan bagikan seluruh folder dist\PO_Automation\
    echo   Jangan hanya copy .exe saja — semua file di folder harus ikut!
    echo ================================================
) else (
    echo ================================================
    echo   BUILD GAGAL — cek pesan error di atas
    echo ================================================
)

echo.
pause