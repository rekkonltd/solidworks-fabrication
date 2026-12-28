@echo off
setlocal
rem Mirror the skill from this repository into the live Qoder skills folder.
rem Excludes dev-only content (git, tests, docs, tooling) and purges stale files.
set "SRC=%~dp0."
set "DST=%USERPROFILE%\.qoder\skills\solidworks-fabrication"

robocopy "%SRC%" "%DST%" /MIR /XD .git tests docs __pycache__ /XF *.pyc *.log .gitignore README.md deploy.cmd sync.cmd /NFL /NDL /NJH /NJS /NP
set "RC=%ERRORLEVEL%"
if %RC% GEQ 8 (
  echo Deploy FAILED, robocopy code %RC%
  exit /b %RC%
)

if exist "%DST%\scripts\__pycache__" rmdir /s /q "%DST%\scripts\__pycache__"
if exist "%DST%\__pycache__" rmdir /s /q "%DST%\__pycache__"

echo Deployed to %DST%
exit /b 0
