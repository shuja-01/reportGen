@echo off
title EvidenceFlow - Excel Tool Builder
echo ========================================================================
echo   EvidenceFlow - Building EvidenceFlow.xlsm (with Native UserForms)
echo ========================================================================
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0build-evidenceflow.ps1"
echo.
pause
