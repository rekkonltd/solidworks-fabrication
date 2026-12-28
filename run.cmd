@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
if /i "%~1"=="--selftest" goto selftest
python "%~dp0scripts\swfab.py" %*
exit /b %ERRORLEVEL%
:selftest
python "%~dp0scripts\selftest.py" %2 %3 %4 %5 %6 %7
exit /b %ERRORLEVEL%
