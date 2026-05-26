@echo off

echo =========================
echo Build Start
echo =========================

pyinstaller ^
--onefile ^
--windowed ^
--icon=icon/app.ico ^
--name GPXExcelConverter ^
src/gpx_converter_gui_pro.py

echo.
echo =========================
echo Build Complete
echo =========================

pause
