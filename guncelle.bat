@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Uzak depo degisiklikleri kontrol ediliyor (git pull --rebase --autostash)...
git pull --rebase --autostash
if errorlevel 1 (
    echo [HATA] git pull --rebase sirasinda cakisma veya baglanti hatasi olustu.
    pause
    exit /b 1
)
echo.
echo Saha El Kitabi yeniden derleniyor...
echo.
python scripts/build_handbook.py
echo.
if errorlevel 1 (
    echo [HATA] Derleme sirasinda bir sorun olustu.
    pause
    exit /b 1
)
echo [BASARILI] saha_el_kitabi.html ve index.html guncellendi.
echo.
echo GitHub Pages'e gonderiliyor...
git add .
git diff --cached --quiet
if errorlevel 1 (
    git commit -m "Saha el kitabi guncellendi"
    git push
    if errorlevel 1 (
        echo [HATA] GitHub'a gonderirken bir sorun olustu.
    ) else (
        echo [BASARILI] GitHub Pages guncellendi.
    )
) else (
    echo [BILGI] Gonderilecek yeni degisiklik yok.
)
echo.
pause
