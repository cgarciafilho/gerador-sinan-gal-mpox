@echo off
rem Launcher of the BI generator: drag the three files of the day onto this file.
rem sys.path (incl. app\) is fixed by python\python314._pth; the interpreter ignores PYTHONPATH/PYTHONHOME of the machine.
rem The call below stays outside any ( ) block: dragged file names often carry parentheses, as in "planilha (1).xlsx".
chcp 65001 >nul
cd /d "%~dp0"
"%~dp0python\python.exe" -m rodar_bi %*
echo.
pause
