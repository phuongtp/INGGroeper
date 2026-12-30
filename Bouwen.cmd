@echo off
where msbuild >nul 2>nul
if errorlevel 1 (
 echo Open dit bestand vanuit de Developer Command Prompt voor Visual Studio 2022.
 pause
 exit /b 1
)
msbuild "%~dp0INGGroeper.sln" /p:Configuration=Release /m
pause
