@echo off
setlocal
rem Compila MonitorBateria.exe con el compilador de C# que ya trae Windows (.NET Framework 4)
rem y prepara para_compartir\MonitorBateria.zip, listo para pasarlo a otras personas.
cd /d "%~dp0"

set "CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if not exist "%CSC%" set "CSC=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe"
if not exist "%CSC%" (
  echo No se encontro el compilador de C# de Windows ^(csc.exe de .NET Framework 4^).
  pause
  exit /b 1
)

"%CSC%" /nologo /codepage:65001 /optimize+ /platform:x64 /target:winexe /r:System.Core.dll /r:System.Management.dll /r:System.Windows.Forms.dll /r:System.Drawing.dll /out:MonitorBateria.exe MonitorBateria.cs
if errorlevel 1 (
  echo.
  echo Error al compilar. Si el monitor esta abierto, cierralo y vuelve a intentarlo.
  pause
  exit /b 1
)
echo Listo: MonitorBateria.exe

echo.
echo Preparando el paquete para compartir...
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference = 'Stop'; $d = 'para_compartir\MonitorBateria'; if (Test-Path $d) { Remove-Item $d -Recurse -Force }; New-Item -ItemType Directory -Force $d | Out-Null; Copy-Item 'MonitorBateria.exe', 'analizar.ps1', 'Ver informe.bat', 'LEEME.txt' $d; Compress-Archive -Path $d -DestinationPath 'para_compartir\MonitorBateria.zip' -Force"
if errorlevel 1 (
  echo No se pudo crear el paquete.
  pause
  exit /b 1
)
echo Listo: para_compartir\MonitorBateria.zip
echo Ese .zip es lo que hay que pasar: tiene el monitor, el informe y el LEEME.
pause
