name: Build Windows EXE

on:
  push:
  workflow_dispatch:

jobs:
  build-exe:
    runs-on: windows-latest

    steps:
      - name: Checkout repository
        uses: actions/checkout@v4

      - name: Set up Python
        uses: actions/setup-python@v5
        with:
          python-version: '3.11'

      - name: Install dependencies
        run: pip install openpyxl pyinstaller

      - name: Build FactoryOvertimeApp.exe
        run: pyinstaller --noconfirm --onefile --windowed --name "FactoryOvertimeApp" overtime_calculator.py

      - name: Upload Windows EXE
        uses: actions/upload-artifact@v4
        with:
          name: FactoryOvertimeApp-Windows-EXE
          path: dist/FactoryOvertimeApp.exe
