@echo off
rem Abre Word con el panel de Yupana (arranca el servidor si no esta corriendo).
rem La key puede venir del .env de glm-excel: no hace falta un .env propio.
cd /d "%~dp0"
netstat -ano | findstr /R /C:":3012 .*LISTENING" >nul
if errorlevel 1 (
  start "Yupana Word" cmd /k npm start
  timeout /t 3 /nobreak >nul
)
rem Cache propia: la cache normal de npm da "Lock compromised" en esta maquina.
set "npm_config_cache=%LOCALAPPDATA%\npm-cache-glm"
call npx --yes office-addin-dev-settings sideload manifest.xml desktop
