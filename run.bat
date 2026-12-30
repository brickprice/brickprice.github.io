@echo off
REM Aggiorna l'Excel delle minifigure LEGO da BrickLink.
REM Esempi:
REM   run.bat                          (aggiorna tutti i fogli)
REM   run.bat --only "01,Disney 1"     (solo alcuni fogli)
REM   run.bat --verify                 (controlla credenziali e numeri di set)
REM   run.bat --list                   (elenca le serie)
REM   run.bat --format json            (dati per il sito in data\web invece dell'Excel)
REM   run.bat --format all             (Excel + dati per il sito)
cd /d "%~dp0"
call :findpy
if not defined PY goto :nopy
REM Al primo avvio installa le librerie necessarie
%PY% -c "import requests, requests_oauthlib, openpyxl, PIL" >nul 2>nul || %PY% -m pip install -r requirements.txt
%PY% bricklink_minifigs.py %*
if %ERRORLEVEL% neq 0 pause
exit /b %ERRORLEVEL%

:findpy
set "PY="
py -3 --version >nul 2>nul && (set "PY=py -3" & goto :eof)
python --version >nul 2>nul && (set "PY=python" & goto :eof)
python3 --version >nul 2>nul && (set "PY=python3" & goto :eof)
goto :eof

:nopy
echo.
echo [ERRORE] Python non e' installato.
echo Installalo da Microsoft Store (cerca "Python 3.12") oppure da
echo https://www.python.org/downloads/windows/  (spunta "Add python.exe to PATH").
echo Poi chiudi e riapri il terminale e rilancia il comando.
echo.
pause
exit /b 1
