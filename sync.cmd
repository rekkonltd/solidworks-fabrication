@echo off
setlocal
cd /d "%~dp0"
git pull --rebase --autostash || exit /b 1
git push || exit /b 1
echo Synced with origin.
