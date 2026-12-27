@echo off
chcp 65001 >nul
cd /d "%~dp0"
title Canh bao checklist bao tri sap qua 6h -^> Zalo
:loop
"%~dp0venv\Scripts\python.exe" canh_bao_6h.py
echo [%date% %time%] Script dung, khoi dong lai sau 60 giay... >> canh_bao_6h.log
timeout /t 60 /nobreak >nul
goto loop
