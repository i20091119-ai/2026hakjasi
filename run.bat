@echo off
chcp 65001 > nul
cd /d "%~dp0"
python schoolinfo_collect.py "_수집체크표_전국시험수집.xlsx" %*
pause
