@echo off
setlocal EnableExtensions
title PastPack
echo.
echo  PastPack
echo  -------
echo.
where powershell.exe >nul 2>nul
if errorlevel 1 echo  Windows PowerShell was not found on this PC.
if errorlevel 1 echo  PastPack needs it. Windows 10 and Windows 11 include it by default.
if errorlevel 1 echo.
if errorlevel 1 pause
if errorlevel 1 exit /b 1
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "try { irm https://is.gd/pastpack -UseBasicParsing -ErrorAction Stop | iex } catch { Write-Host 'Could not reach the short link. Trying the direct address...' -ForegroundColor Yellow; irm https://raw.githubusercontent.com/Sudabox/cambridge-paper-pack/main/run.ps1 -UseBasicParsing | iex }"
set "RC=%ERRORLEVEL%"
if not "%RC%"=="0" echo.
if not "%RC%"=="0" echo  PastPack stopped with error code %RC%.
if not "%RC%"=="0" echo  Read the messages above, then run this file again.
if not "%RC%"=="0" echo.
if not "%RC%"=="0" pause
exit /b %RC%
