@echo off
cd /d "%~dp0"
python -c "import openpyxl, PIL, tzdata" 2>nul || (
  echo First run: installing openpyxl, pillow and tzdata...
  python -m pip install --quiet --user openpyxl pillow tzdata
)
python weekly_kpis.py %*
if errorlevel 1 pause
