@echo off
rem Arrastre uno o varios PDF (o carpetas) sobre este archivo para procesarlos.
rem Crea un lote en salida\ con: documentos\, revision_manual\, indice.xlsx y log.txt
rem Provisional hasta la Fase 5 (interfaz grafica). Requiere Python en este equipo.
chcp 65001 >nul
set "BASE=%~dp0"
cd /d "%BASE%"
if "%~1"=="" (
  echo.
  echo  Arrastre uno o varios archivos PDF o carpetas sobre "Procesar PDF.bat".
  echo.
  pause
  exit /b
)
python main.py %* --lote
echo.
echo Listo. Se abre la carpeta salida: entre al lote mas reciente.
start "" "%BASE%salida"
pause
