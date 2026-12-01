@echo off
cd /d "%~dp0"
where python >nul 2>nul && (python prepare_github_upload.py) || (py -3 prepare_github_upload.py)
