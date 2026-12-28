@echo off
title Hoora HUB Live Dashboard
cd /d "%~dp0"
echo Starting Hoora HUB Live Dashboard...
start "" "http://localhost:4173"
node server.js
pause
