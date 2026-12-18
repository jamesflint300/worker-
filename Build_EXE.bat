@echo off
title Build Windows EXE - Factory Overtime Calculator
echo Installing required packages (openpyxl, pyinstaller)...
pip install openpyxl pyinstaller
echo Building standalone Windows EXE...
pyinstaller --noconfirm --onefile --windowed --name "FactoryOvertimeApp" overtime_calculator.py
echo.
echo ===================================================
echo Build Complete! Check the "dist" folder for:
echo   dist\FactoryOvertimeApp.exe
echo ===================================================
pause
