# =============================================================================
# build-evidenceflow.ps1 - 1-Click Generator for EvidenceFlow.xlsm
# Run on your Windows office laptop (requires Microsoft Excel installed).
# Builds all VBA modules, all 3 native UserForms, ThisWorkbook events,
# and all 6 formatted worksheets (Start, Config, EvidenceUpload,
# EvidenceCreator, ManualExecution, HowToUse).
# =============================================================================

$ErrorActionPreference = "Stop"

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$vbaDir = Join-Path $scriptDir "vba"
$formsDir = Join-Path $scriptDir "forms"
$outputPath = Join-Path $scriptDir "EvidenceFlow.xlsm"

. (Join-Path $scriptDir "build-forms.ps1")

if (-not (Test-Path $vbaDir)) {
    Write-Error "VBA source folder not found: $vbaDir"
    exit 1
}

if (Test-Path $outputPath) {
    $backup = Join-Path $scriptDir ("EvidenceFlow_backup_" + (Get-Date -Format "yyyyMMdd_HHmmss") + ".xlsm")
    Move-Item -Path $outputPath -Destination $backup -Force
    Write-Host "Existing workbook backed up to: $backup" -ForegroundColor Yellow
}

Write-Host "Creating EvidenceFlow.xlsm using Excel COM..." -ForegroundColor Cyan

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
        "modClipboard.bas",
        "modHotkeyCapture.bas",
        "modCreatorMark.bas",
        "modEvidenceCreator.bas",
        "modEvidenceResult.bas",
        "modManualApi.bas",
        "modManualSession.bas",
        "modZephyr.bas",
        "modNormalize.bas",
        "modUpload.bas",
        "modAiConfig.bas",
        "modDocExtractor.bas",
        "modExcelExtractor.bas",
        "modTestSteps.bas",
        "modAiReview.bas",
        "modAiSheet.bas",
        "modJqlJson.bas",
        "modJqlApi.bas",
        "modZqlApi.bas",
        "modJqlAuditSheet.bas",
        "modJqlAuditRun.bas",
        "modAuditExport.bas",
        "modAuditEmail.bas",
        "modSheetActions.bas",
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

    Write-Host "  Building native UserForms (frmCredentials, frmEvidenceCreator, frmManualExecution)..." -ForegroundColor Cyan
    Build-AllEvidenceFlowForms -Workbook $wb -FormsDir $formsDir

    $thisWbCodePath = Join-Path $formsDir "ThisWorkbook_code.txt"
    if (Test-Path $thisWbCodePath) {
        Write-Host "  Adding ThisWorkbook Open/BeforeClose event handlers..."
        $twbCm = $wb.VBProject.VBComponents.Item("ThisWorkbook").CodeModule
        if ($twbCm.CountOfLines -gt 0) { $twbCm.DeleteLines(1, $twbCm.CountOfLines) }
        $twbCm.AddFromFile($thisWbCodePath)
    }

    Write-Host "  Running InitializeEvidenceFlowWorkbook..." -ForegroundColor Cyan
    $excel.Run("InitializeEvidenceFlowWorkbook")

    # Remove default empty Sheet1 if still present
    try {
        $s1 = $wb.Worksheets.Item("Sheet1")
        if ($s1 -ne $null -and $wb.Worksheets.Count -gt 1) {
            $s1.Delete()
        }
    } catch {}

    # 52 = xlOpenXMLWorkbookMacroEnabled (.xlsm)
    $wb.SaveAs($outputPath, 52)
    $wb.Close($false)

    Write-Host ""
    Write-Host "SUCCESS! Created: $outputPath" -ForegroundColor Green
    Write-Host "Open EvidenceFlow.xlsm, enable macros, set Jira Base URL in Config!B1, and start from the 'Start' tab." -ForegroundColor Green
}
catch {
    Write-Host ""
    Write-Host "AUTO-BUILD BLOCKED OR FAILED: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "If IT policy blocks 'Trust access to the VBA project object model', use Option B (Manual .bas Import) in README.md - all features work directly from worksheets with zero .frm errors!" -ForegroundColor Yellow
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
