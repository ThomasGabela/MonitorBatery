@echo off
rem Genera el informe de todas las sesiones grabadas y lo abre en el navegador.
rem Lo mismo que el boton "Ver informe de todas las sesiones" de la ventana del monitor.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0analizar.ps1" %*
