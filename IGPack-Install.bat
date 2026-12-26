@echo off
title IGPack installer
echo.
echo  IGPack installer - this opens the window when it is done.
echo.
powershell -NoProfile -ExecutionPolicy Bypass -Command "irm https://github.com/Sudabox/IGPack/releases/latest/download/install.ps1 | iex"
echo.
pause
