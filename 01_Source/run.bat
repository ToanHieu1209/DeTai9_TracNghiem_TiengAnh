@echo off
chcp 65001 >nul
cd /d "%~dp0"
title Trac nghiem tu vung tieng Anh - De tai 9
python main.py
if errorlevel 1 pause
