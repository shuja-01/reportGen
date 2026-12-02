# =============================================================================
# Build-Workbook.ps1 — 1-Click Generator for BulkEvidenceUploader.xlsm
# Run on your Windows office laptop (requires Microsoft Excel installed).
# Note: Requires Excel Trust Center -> Macro Settings ->
#       "Trust access to the VBA project object model" enabled ONCE during build.
#       If locked by IT policy, follow the 30-second Manual Import steps in README.md.
# =============================================================================

$ErrorActionPreference = "Stop"

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$vbaDir = Join-Path $scriptDir "vba"
$outputPath = Join-Path $scriptDir "BulkEvidenceUploader.xlsm"

if (-not (Test-Path $vbaDir)) {
    Write-Error "VBA source folder not found: $vbaDir"
    exit 1
}

if (Test-Path $outputPath) {
    $backup = Join-Path $scriptDir ("BulkEvidenceUploader_backup_" + (Get-Date -Format "yyyyMMdd_HHmmss") + ".xlsm")
    Move-Item -Path $outputPath -Destination $backup -Force
    Write-Host "Existing workbook backed up to: $backup" -ForegroundColor Yellow
}

Write-Host "Creating BulkEvidenceUploader.xlsm using Excel COM..." -ForegroundColor Cyan

$excel = $null
$wb = $null

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    $wb = $excel.Workbooks.Add()

    $modules = @(
        "modGlobals.bas",
        "modAuth.bas",
        "modHttpJson.bas",
        "modJiraSearch.bas",
        "modEvidenceMatcher.bas",
        "modZephyr.bas",
        "modNormalize.bas",
        "modUploader.bas",
        "modGuideSheet.bas",
        "modWorkbookSetup.bas"
    )

    foreach ($mod in $modules) {
        $modPath = Join-Path $vbaDir $mod
        if (-not (Test-Path $modPath)) {
            throw "Missing VBA module: $modPath"
        }
        Write-Host "  Importing $mod..."
        [void]$wb.VBProject.VBComponents.Import($modPath)
    }

    Write-Host "Running InitializeWorkbookLayout macro..." -ForegroundColor Cyan
    $excel.Run("InitializeWorkbookLayout")

    # 52 = xlOpenXMLWorkbookMacroEnabled (.xlsm)
    $wb.SaveAs($outputPath, 52)
    $wb.Close($false)

    Write-Host ""
    Write-Host "SUCCESS! Created: $outputPath" -ForegroundColor Green
    Write-Host "Open BulkEvidenceUploader.xlsm, enable macros, and click '1. Login to Jira'." -ForegroundColor Green
}
catch {
    Write-Host ""
    Write-Host "AUTO-BUILD BLOCKED OR FAILED: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "If your office Excel blocks 'Trust access to the VBA project object model', use the 30-second Manual Import steps in README.md." -ForegroundColor Yellow
    exit 1
}
finally {
    if ($wb -ne $null) {
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null } catch {}
    }
    if ($excel -ne $null) {
        try { $excel.Quit() } catch {}
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
