@echo off
chcp 936 >nul
title PPT  µ ±‘§¿¿
set "PY=python"
if "%~1"=="" (
    "%PY%" "%~dp0live_preview.py" --dir "%CD%"
) else (
    "%PY%" "%~dp0live_preview.py" "%~1"
)
pause
