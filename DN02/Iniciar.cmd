@echo off
setlocal
cd /d "%~dp0"
where dotnet >nul 2>&1
if errorlevel 1 (
  echo Instala el SDK de .NET 10 para Windows y vuelve a abrir este archivo.
  pause
  exit /b 1
)
dotnet run --project "LibertyExpress.Escritorio\LibertyExpress.Escritorio.csproj"
if errorlevel 1 pause
