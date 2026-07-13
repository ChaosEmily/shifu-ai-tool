@echo off
setlocal
cd /d "%~dp0"
chcp 65001 >nul
py -3 demo.py
