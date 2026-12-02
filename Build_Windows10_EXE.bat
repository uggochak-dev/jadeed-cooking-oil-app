@echo off
title Build Standalone Windows 10 .EXE
echo Installing PyInstaller and building standalone .EXE for Windows 10...
pip install pyinstaller matplotlib
pyinstaller --noconsole --onefile --name "Jadeed_Cooking_Oil_ERP" Jadeed_Oil_ERP.py
echo.
echo Done! Your standalone Windows 10 .exe file is inside the "dist" folder.
pause
