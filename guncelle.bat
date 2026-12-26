@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Saha El Kitabi yeniden derleniyor...
echo.
python build_handbook.py
echo.
if errorlevel 1 (
    echo [HATA] Derleme sirasinda bir sorun olustu.
) else (
    echo [BASARILI] saha_el_kitabi.html guncellendi.
)
echo.
pause
