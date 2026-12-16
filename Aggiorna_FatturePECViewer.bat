@echo off
setlocal
chcp 65001 >nul

set "TARGET_DIR=%~dp0"
if "%TARGET_DIR:~-1%"=="\" set "TARGET_DIR=%TARGET_DIR:~0,-1%"

set "NEW_EXE=%TARGET_DIR%\NuovaVersione\FatturePECViewer.exe"
if not exist "%NEW_EXE%" set "NEW_EXE=%TARGET_DIR%\FatturePECViewer_nuovo.exe"

echo ============================================================
echo   AGGIORNAMENTO FATTURE PEC VIEWER (MANTIENE DB E ARCHIVIO)
echo ============================================================
echo.

if not exist "%NEW_EXE%" (
    echo [ERRORE] Non ho trovato il nuovo file FatturePECViewer.exe!
    echo.
    echo Metti il nuovo FatturePECViewer.exe dentro:
    echo   "%TARGET_DIR%\NuovaVersione\FatturePECViewer.exe"
    echo oppure rinominalo "FatturePECViewer_nuovo.exe" nella cartella:
    echo   "%TARGET_DIR%"
    echo.
    pause
    exit /b 1
)

echo Chiudo eventuali copie aperte di FatturePECViewer.exe...
taskkill /F /IM FatturePECViewer.exe >nul 2>&1
timeout /t 2 /nobreak >nul

echo Copio il nuovo eseguibile in "%TARGET_DIR%\FatturePECViewer.exe"...
copy /Y "%NEW_EXE%" "%TARGET_DIR%\FatturePECViewer.exe" >nul
if errorlevel 1 (
    echo.
    echo [ATTENZIONE] Windows sta ancora bloccando il vecchio file .exe.
    echo Chiudi eventuali finestre di Esplora File sulla cartella o riavvia il PC,
    echo poi lancia di nuovo questo script.
    echo.
    pause
    exit /b 1
)

echo.
echo [OK] Aggiornamento completato!
echo I tuoi dati in "fatture.db" e "Archivio_Fatture" sono intatti.
echo.
pause
