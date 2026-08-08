@echo off
cd /d "%~dp0"
python -m pip install --upgrade pip
python -m pip install reportlab pypdf
python FinancePlus_360_LITE_PRO.py
pause
