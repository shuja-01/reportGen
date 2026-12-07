# =============================================================================
# build-forms.ps1 - Programmatically Constructs Native Excel UserForms
# Builds frmCredentials, frmEvidenceCreator, and frmManualExecution directly
# inside Excel so Office generates genuine binary form metadata (zero .frx bugs).
# =============================================================================

function Add-FormCtrl {
    param(
        $Designer,
        [string]$ProgId,
        [string]$Name,
        [double]$Left,
        [double]$Top,
        [double]$Width,
        [double]$Height,
        [string]$Caption = "",
        [bool]$Bold = $false,
        [string]$PasswordChar = "",
        [bool]$MultiLine = $false,
        [int]$ForeColor = -1
    )
    $ctrl = $Designer.Controls.Add($ProgId, $Name, $true)
    $ctrl.Left = $Left
    $ctrl.Top = $Top
    $ctrl.Width = $Width
    $ctrl.Height = $Height
    if ($Caption -ne "") { $ctrl.Caption = $Caption }
    if ($Bold) { $ctrl.Font.Bold = $true }
    if ($PasswordChar -ne "") { $ctrl.PasswordChar = $PasswordChar }
    if ($MultiLine) { $ctrl.MultiLine = $true }
    if ($ForeColor -ge 0) { $ctrl.ForeColor = $ForeColor }
    return $ctrl
}

function Build-AllEvidenceFlowForms {
    param($Workbook, [string]$FormsDir)

    # -------------------------------------------------------------------------
    # 1. frmCredentials (Bulk Evidence Uploader)
    # -------------------------------------------------------------------------
    $f1 = $Workbook.VBProject.VBComponents.Add(3) # vbext_ct_MSForm
    $f1.Name = "frmCredentials"
    $f1.Properties.Item("Caption").Value = "Upload Evidences in Bulk"
    $f1.Properties.Item("Width").Value = 410
    $f1.Properties.Item("Height").Value = 320
    $d1 = $f1.Designer

    $t1 = Add-FormCtrl $d1 "Forms.Label.1" "lblTitle" 18 12 365 24 "BULK EVIDENCE UPLOADER" $true
    $t1.Font.Size = 14
    $t1.ForeColor = 0x64381F

    Add-FormCtrl $d1 "Forms.Label.1" "lblRoot" 18 48 250 16 "Enter Root Folder Path (containing Jira Issue subfolders):" $true | Out-Null
    Add-FormCtrl $d1 "Forms.TextBox.1" "txtRootFolder" 18 66 365 22 | Out-Null
    Add-FormCtrl $d1 "Forms.CommandButton.1" "btnLoadFolders" 18 96 175 26 "Load Jira Issues & Folder Paths" $true | Out-Null
    Add-FormCtrl $d1 "Forms.CommandButton.1" "btnNormalizeEvidence" 208 96 175 26 "Normalize Evidence (>2MB)" $true | Out-Null

    Add-FormCtrl $d1 "Forms.Label.1" "lblUser" 18 136 160 16 "Jira Username:" $true | Out-Null
    Add-FormCtrl $d1 "Forms.TextBox.1" "txtUsername" 18 154 365 22 | Out-Null
    Add-FormCtrl $d1 "Forms.Label.1" "lblPass" 18 184 160 16 "Jira Password (Masked):" $true | Out-Null
    Add-FormCtrl $d1 "Forms.TextBox.1" "txtPassword" 18 202 365 22 "" $false "*" | Out-Null
    Add-FormCtrl $d1 "Forms.CheckBox.1" "chkAiRelevance" 18 228 280 18 "Run AI Relevance Check on uploaded evidences" $true | Out-Null

    Add-FormCtrl $d1 "Forms.CommandButton.1" "btnGetExecutionIDs" 18 256 125 28 "Get Execution IDs" $true | Out-Null
    Add-FormCtrl $d1 "Forms.CommandButton.1" "btnUploadEvidence" 153 256 135 28 "Upload Evidence" $true | Out-Null
    Add-FormCtrl $d1 "Forms.CommandButton.1" "btnCancel" 298 256 85 28 "Cancel" | Out-Null

    if ($f1.CodeModule.CountOfLines -gt 0) { $f1.CodeModule.DeleteLines(1, $f1.CodeModule.CountOfLines) }
    $f1.CodeModule.AddFromFile((Join-Path $FormsDir "frmCredentials_code.txt"))

    # -------------------------------------------------------------------------
    # 2. frmEvidenceCreator (Live Word Evidence Creator)
    # -------------------------------------------------------------------------
    $f2 = $Workbook.VBProject.VBComponents.Add(3)
    $f2.Name = "frmEvidenceCreator"
    $f2.Properties.Item("Caption").Value = "Evidence Creator"
    $f2.Properties.Item("Width").Value = 450
    $f2.Properties.Item("Height").Value = 310
    $d2 = $f2.Designer

    $t2 = Add-FormCtrl $d2 "Forms.Label.1" "lblCrTitle" 18 12 405 24 "EVIDENCE CREATOR" $true
    $t2.Font.Size = 14
    $t2.ForeColor = 0xA16903

    Add-FormCtrl $d2 "Forms.Label.1" "lblCrRoot" 18 46 200 16 "Root Folder Path:" $true | Out-Null
    Add-FormCtrl $d2 "Forms.TextBox.1" "txtCreatorRootFolder" 18 64 330 22 | Out-Null
    Add-FormCtrl $d2 "Forms.CommandButton.1" "btnBrowseCreatorFolder" 355 63 72 24 "Browse..." | Out-Null

    Add-FormCtrl $d2 "Forms.Label.1" "lblCrKey" 18 94 200 16 "JIRA Issue Key (e.g. TMRW-12345):" $true | Out-Null
    Add-FormCtrl $d2 "Forms.TextBox.1" "txtCreatorIssueKey" 18 112 409 22 | Out-Null

    Add-FormCtrl $d2 "Forms.Label.1" "lblCrNote" 18 142 200 16 "Screenshot Note (Optional):" $true | Out-Null
    Add-FormCtrl $d2 "Forms.TextBox.1" "txtScreenshotNote" 18 160 409 38 "" $false "" $true | Out-Null

    Add-FormCtrl $d2 "Forms.CommandButton.1" "btnStartEvidenceSession" 18 208 98 26 "Start Session" $true | Out-Null
    Add-FormCtrl $d2 "Forms.CommandButton.1" "btnAddScreenshot" 122 208 108 26 "Add Screenshot" $true | Out-Null
    Add-FormCtrl $d2 "Forms.CommandButton.1" "btnStopEvidenceSession" 236 208 98 26 "Stop Session" $true | Out-Null
    Add-FormCtrl $d2 "Forms.CommandButton.1" "btnCloseEvidenceCreator" 340 208 87 26 "Close" | Out-Null

    Add-FormCtrl $d2 "Forms.Label.1" "lblCrWarn" 18 242 409 24 "IMPORTANT: After taking a screenshot, do not copy anything else before clicking Add Screenshot." $false "" $false 0x0000B9 | Out-Null
    Add-FormCtrl $d2 "Forms.Label.1" "lblCreatorStatus" 18 270 409 18 "No active evidence session." $true | Out-Null

    if ($f2.CodeModule.CountOfLines -gt 0) { $f2.CodeModule.DeleteLines(1, $f2.CodeModule.CountOfLines) }
    $f2.CodeModule.AddFromFile((Join-Path $FormsDir "frmEvidenceCreator_code.txt"))

    # -------------------------------------------------------------------------
    # 3. frmManualExecution (Manual Test Evidence Uploader)
    # -------------------------------------------------------------------------
    $f3 = $Workbook.VBProject.VBComponents.Add(3)
    $f3.Name = "frmManualExecution"
    $f3.Properties.Item("Caption").Value = "Manual Test Evidence Uploader"
    $f3.Properties.Item("Width").Value = 470
    $f3.Properties.Item("Height").Value = 410
    $d3 = $f3.Designer

    $t3 = Add-FormCtrl $d3 "Forms.Label.1" "lblManTitle" 18 10 430 22 "MANUAL TEST EXECUTION" $true
    $t3.Font.Size = 13
    $t3.ForeColor = 0x6E760F

    Add-FormCtrl $d3 "Forms.Label.1" "lblManU" 18 38 180 14 "Jira Username:" $true | Out-Null
    Add-FormCtrl $d3 "Forms.TextBox.1" "txtManualUsername" 18 54 205 20 | Out-Null
    Add-FormCtrl $d3 "Forms.Label.1" "lblManP" 238 38 180 14 "Jira Password (Masked):" $true | Out-Null
    Add-FormCtrl $d3 "Forms.TextBox.1" "txtManualPassword" 238 54 205 20 "" $false "*" | Out-Null

    Add-FormCtrl $d3 "Forms.Label.1" "lblManK" 18 82 150 14 "JIRA Issue Key:" $true | Out-Null
    Add-FormCtrl $d3 "Forms.TextBox.1" "txtManualIssueKey" 18 98 150 20 | Out-Null
    Add-FormCtrl $d3 "Forms.Label.1" "lblManE" 178 82 140 14 "Execution ID:" $true | Out-Null
    Add-FormCtrl $d3 "Forms.TextBox.1" "txtManualExecutionId" 178 98 140 20 | Out-Null
    Add-FormCtrl $d3 "Forms.CommandButton.1" "btnFetchManualExecutionId" 328 96 115 24 "Fetch Execution ID" $true | Out-Null

    Add-FormCtrl $d3 "Forms.CommandButton.1" "btnStartManualExecution" 18 128 102 26 "Start Execution" $true | Out-Null
    Add-FormCtrl $d3 "Forms.CommandButton.1" "btnUploadClipboardNow" 126 128 125 26 "Upload Clipboard Now" $true | Out-Null
    Add-FormCtrl $d3 "Forms.CommandButton.1" "btnStopManualExecution" 257 128 102 26 "Stop Execution" $true | Out-Null
    Add-FormCtrl $d3 "Forms.CommandButton.1" "btnCloseManualExecution" 365 128 78 26 "Close" | Out-Null

    Add-FormCtrl $d3 "Forms.Label.1" "lblManWarn" 18 160 425 24 "IMPORTANT: After taking a screenshot (Win+Shift+S), click Upload Clipboard Now before copying anything else." $false "" $false 0x0000B9 | Out-Null

    Add-FormCtrl $d3 "Forms.Label.1" "lblManNote" 18 190 200 14 "Screenshot Note (Optional):" $true | Out-Null
    Add-FormCtrl $d3 "Forms.TextBox.1" "txtManualScreenshotNote" 18 206 425 34 "" $false "" $true | Out-Null

    Add-FormCtrl $d3 "Forms.Label.1" "lblManualScreenshotCount" 18 248 250 16 "Screenshots uploaded: 0" $true | Out-Null
    Add-FormCtrl $d3 "Forms.Label.1" "lblManualExecutionStatus" 18 266 425 16 "No active execution." | Out-Null
    Add-FormCtrl $d3 "Forms.Label.1" "lblManualMonitorStatus" 18 284 425 16 "Screenshot monitoring: OFF" $false "" $false 0x0000B9 | Out-Null

    Add-FormCtrl $d3 "Forms.Label.1" "lblManComm" 18 306 200 14 "Execution Comment (Optional):" $true | Out-Null
    Add-FormCtrl $d3 "Forms.TextBox.1" "txtManualExecutionComment" 18 322 425 36 "" $false "" $true | Out-Null
    Add-FormCtrl $d3 "Forms.CheckBox.1" "chkManualAiRelevance" 18 364 320 18 "Run AI Relevance Check on Stop Execution" $true | Out-Null

    if ($f3.CodeModule.CountOfLines -gt 0) { $f3.CodeModule.DeleteLines(1, $f3.CodeModule.CountOfLines) }
    $f3.CodeModule.AddFromFile((Join-Path $FormsDir "frmManualExecution_code.txt"))
}
