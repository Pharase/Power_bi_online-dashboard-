@echo off
REM Activate the conda base environment from the current user profile and run the script from this folder
CALL "%USERPROFILE%\miniconda3\Scripts\activate.bat" base
cd /d "%~dp0"
python bi_phonereport_update.py %*
pause
