@echo off
cd /d "%~dp0"
where python >nul 2>nul && (start "" /min python hwp_table_inserter.py) || (start "" /min py -3 hwp_table_inserter.py)
