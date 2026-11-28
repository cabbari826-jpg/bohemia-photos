@echo off
chcp 65001 >nul
REM Сборка Inventa.exe. Нужен Python 3.10+ с python.org (галочка "Add to PATH").
cd /d "%~dp0"
python -m pip install -r requirements.txt || goto :err
python make_version_info.py || goto :err
python -m PyInstaller --noconfirm --onefile --windowed --name Inventa --add-data "VERSION;." --add-data "app.ico;." --add-data "app.png;." --add-data "fonts;fonts" --collect-all tkinterdnd2 --icon app.ico --version-file version_info.txt bohemia_gui.py || goto :err
python -m PyInstaller --noconfirm --onedir --windowed --name Inventa --distpath dist_dir --workpath build_dir --add-data "VERSION;." --add-data "app.ico;." --add-data "app.png;." --add-data "fonts;fonts" --collect-all tkinterdnd2 --icon app.ico --version-file version_info.txt bohemia_gui.py || goto :err
echo.
echo Готово: dist\Inventa.exe (один файл) и dist_dir\Inventa (папка для установщика)
pause
exit /b 0
:err
echo Ошибка сборки
pause
exit /b 1
