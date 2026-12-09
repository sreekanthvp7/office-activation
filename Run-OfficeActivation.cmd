@echo off
title Edify Office 2021 Activation
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Edify-OfficeActivation.ps1" %*
