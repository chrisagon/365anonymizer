@echo off
REM Lance l'application de bureau Anonymiseur : demarre le serveur local
REM s'il n'est pas deja actif, puis ouvre la fenetre de l'app.
curl -s -m 3 -o NUL http://localhost:8000/ 2>NUL
if errorlevel 1 (
    echo Demarrage du serveur local...
    start "serveur anonymiseur" /min cmd /c "cd /d E:\projetsIA\365anonymizer && uv run uvicorn src.anonymizer.server:app"
    timeout /t 6 /nobreak >NUL
)
REM 1. exe portable local (sans installation, sans admin) ;
REM 2. sinon app installee via Anonymiseur.msi.
if exist "%~dp0Anonymiseur.exe" (
    start "" "%~dp0Anonymiseur.exe"
) else if exist "%~dp0..\Anonymiseur.exe" (
    start "" "%~dp0..\Anonymiseur.exe"
) else (
    start "" "C:\Program Files\Anonymiseur\Anonymiseur.exe"
)
