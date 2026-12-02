@echo off
echo ============================================================================
echo   Creating BulkEvidenceUploader.xlsm from VBA modules...
echo ============================================================================
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0build-workbook.ps1"
echo.
pause
