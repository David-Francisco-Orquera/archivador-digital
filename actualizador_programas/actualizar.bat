@echo off
rem Doble clic: baja e instala la version nueva del programa (sus datos no se tocan).
rem Copia el actualizador a TEMP para que no se reemplace a si mismo y lo abre oculto.
copy /y "%~dp0actualizar.ps1" "%TEMP%\actualizar_programa.ps1" >nul
start "" powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "%TEMP%\actualizar_programa.ps1" -Carpeta "%~dp0."
