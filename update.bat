@echo off
REM Activate conda environment and run the script

CALL "C:\Users\<user>\miniconda3\Scripts\activate.bat" activate base
python "C:\reports\BI_dashboard_data\bi_phonereport_update.py"
pause
