@echo off
REM Film Data Update Tool - Run Script

echo Checking for required packages...
python -m pip install -q openpyxl

echo Starting Film Data Update Tool...
python excel_film_update.py

pause

