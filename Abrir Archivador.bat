@echo off
rem Abre la ventana del Archivador (version de desarrollo: usa el Python de este equipo).
rem En la Fase 7 se reemplaza por Archivador.exe, que no necesita Python.
cd /d "%~dp0"
start "" pythonw archivador.pyw
