@echo off
setlocal EnableExtensions
cd /d "%~dp0"

echo Starting local HTTPS server...
start "Word API Add-in Server" /min cmd /c node server.js

timeout /t 2 /nobreak >nul

echo Configuring Office add-in settings...
office-addin-dev-settings appcontainer "%~dp0manifest.xml" --loopback -y
office-addin-dev-settings webview "%~dp0manifest.xml" edge

echo Sideloading into Word...
office-addin-dev-settings sideload "%~dp0manifest.xml" desktop

echo Done.
pause
