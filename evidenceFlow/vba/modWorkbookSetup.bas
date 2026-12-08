Attribute VB_Name = "modWorkbookSetup"
Option Explicit

' =============================================================================
' modWorkbookSetup - 1-Click Builder for All EvidenceFlow Sheets & Dashboards
' Run `InitializeEvidenceFlowWorkbook` via Alt+F8 after importing VBA modules.
' =============================================================================

Public Sub InitializeEvidenceFlowWorkbook()
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False

    Dim wsStart As Worksheet
    Dim wsCfg As Worksheet
    Dim wsUpload As Worksheet
    Dim wsCreator As Worksheet
    Dim wsManual As Worksheet

    Set wsStart = EnsureWorksheet(SHEET_START)
    Set wsCfg = EnsureWorksheet(SHEET_CONFIG)
    Set wsUpload = EnsureWorksheet(SHEET_UPLOAD)
    Set wsCreator = EnsureWorksheet(SHEET_CREATOR)
    Set wsManual = EnsureWorksheet(SHEET_MANUAL)

    BuildStartSheet wsStart
    BuildConfigSheet wsCfg
    BuildEvidenceUploadSheet wsUpload
    BuildEvidenceCreatorSheet wsCreator
    BuildManualExecutionSheet wsManual
    BuildAiAnalysisSheetInternal False
    BuildJqlAuditSheetInternal False
    BuildHowToUseGuideInternal False
    EnsureEvidenceFlowCreatorMark

    wsStart.Activate
    Application.ScreenUpdating = True
    MsgBox "EvidenceFlow workbook setup complete!" & vbCrLf & vbCrLf & _
           "1. Enter your Jira Base URL in Config!B1." & vbCrLf & _
           "2. Use the 'Start' tab to launch Evidence Creator, Manual Execution, or Bulk Uploader." & vbCrLf & _
           "3. See 'HowToUse' for full instructions.", vbInformation, "EvidenceFlow Ready"
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "Setup error: " & Err.Description, vbCritical, "EvidenceFlow Setup"
End Sub

Private Function EnsureWorksheet(ByVal sheetName As String) As Worksheet
    On Error Resume Next
    Set EnsureWorksheet = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    If EnsureWorksheet Is Nothing Then
        Set EnsureWorksheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        EnsureWorksheet.Name = sheetName
    End If
End Function

Private Sub BuildStartSheet(ByVal ws As Worksheet)
    Dim shp As Shape
    For Each shp In ws.Shapes: shp.Delete: Next shp
    ws.Cells.Clear

    ws.Range("A1:E1").Merge
    ws.Range("A1").Value = "EVIDENCEFLOW - TEST EVIDENCE AUTOMATION SUITE"
    StyleBanner ws.Range("A1:E1"), RGB(31, 56, 100), RGB(255, 255, 255), 14
    ws.Rows(1).RowHeight = 34

    ws.Range("A2:E2").Merge
    ws.Range("A2").Value = "Capture screenshots while testing, organize evidences by Jira folder, create Word evidence documents, and upload directly to Zephyr."
    ws.Range("A2").Font.Italic = True
    ws.Range("A2").Font.Color = RGB(75, 85, 99)

    ws.Range("A4:E4").Value = Array("Module", "Purpose", "When to Use", "Output / Target", "Quick Launch")
    StyleHeaderRow ws.Range("A4:E4")

    Dim cards As Variant
    cards = Array( _
        Array("1. Evidence Creator", "Create Word (.docx) evidence live while testing", "Capture screenshots via 1-key [F8] or clipboard into <RootFolder>\<JiraKey>\*.docx", "Local Word .docx in Jira subfolder", ""), _
        Array("2. Manual Test Execution", "Live screenshot upload to Zephyr + optional Word doc", "Snap & upload screenshots live via [F8], update PASS/FAIL, export Word doc & run AI Review", "Live Zephyr attachments + .docx + AI Review", ""), _
        Array("3. Bulk Evidence Uploader", "Upload folder-based evidences in bulk to Zephyr", "Load Jira issue folders, normalize >2MB Word/Text files, fetch Execution IDs, upload & update results", "Bulk Zephyr attachments + PASS/FAIL update", ""), _
        Array("4. AI Relevance Analysis", "Audit uploaded evidences against Jira Test Steps", "Fetches Jira Test Case + Zephyr Test Steps and uses internal Vision AI to score relevance (Images, Word, Excel, Text, PDF)", "AIAnalysis tab with KPIs & matched steps", ""), _
        Array("5. JQL Evidence Audit", "Audit already-attached Jira/Zephyr evidences by JQL", "Enter any JQL query to fetch test steps + attached evidences (Images, Word, Excel+Images, Text, PDF) and audit them with AI", "JQLAudit tab with verdicts, scores & gaps", "") _
    )

    Dim i As Long
    Dim r As Long
    For i = LBound(cards) To UBound(cards)
        r = 5 + i
        ws.Cells(r, 1).Value = cards(i)(0)
        ws.Cells(r, 1).Font.Bold = True
        ws.Cells(r, 2).Value = cards(i)(1)
        ws.Cells(r, 3).Value = cards(i)(2)
        ws.Cells(r, 4).Value = cards(i)(3)
        ws.Range(ws.Cells(r, 1), ws.Cells(r, 5)).WrapText = True
        ws.Range(ws.Cells(r, 1), ws.Cells(r, 5)).VerticalAlignment = xlCenter
        ws.Rows(r).RowHeight = 36
    Next i
    ApplyBorders ws.Range("A4:E9")

    ws.Columns("A").ColumnWidth = 26
    ws.Columns("B").ColumnWidth = 34
    ws.Columns("C").ColumnWidth = 48
    ws.Columns("D").ColumnWidth = 34
    ws.Columns("E").ColumnWidth = 26

    AddBtn ws, "btnLaunchCreator", "Open Evidence Creator", "LaunchEvidenceCreator", ws.Range("E5").Left + 6, ws.Range("E5").Top + 4, 155, 28, RGB(3, 105, 161)
    AddBtn ws, "btnLaunchManual", "Open Manual Execution", "LaunchManualExecution", ws.Range("E6").Left + 6, ws.Range("E6").Top + 4, 155, 28, RGB(15, 118, 110)
    AddBtn ws, "btnLaunchBulk", "Open Bulk Uploader", "LaunchEvidenceUploader", ws.Range("E7").Left + 6, ws.Range("E7").Top + 4, 155, 28, RGB(22, 128, 60)
    AddBtn ws, "btnLaunchAi", "Open AI Analysis", "EF_OpenAiAnalysisSheet", ws.Range("E8").Left + 6, ws.Range("E8").Top + 4, 155, 28, RGB(126, 34, 206)
    AddBtn ws, "btnLaunchJqlAudit", "Open JQL Audit", "EF_OpenJqlAuditSheet", ws.Range("E9").Left + 6, ws.Range("E9").Top + 4, 155, 28, RGB(180, 83, 9)

    Dim bTop As Double
    bTop = ws.Range("A11").Top
    AddBtn ws, "btnOpenGuide", "How to Use Guide", "EF_OpenHowToUseGuide", 12, bTop, 160, 28, RGB(79, 70, 229)
    AddBtn ws, "btnOpenConfig", "Configure Jira URL", "EF_GoToConfigSheet", 184, bTop, 160, 28, RGB(71, 85, 105)
    AddBtn ws, "btnCreatorMark", "Version Info", "CreatorMarkButton", 356, bTop, 130, 28, RGB(120, 120, 120)
End Sub

Private Sub BuildConfigSheet(ByVal ws As Worksheet)
    ws.Cells.Clear

    ws.Range("A1").Value = "Jira Base URL *"
    ws.Range("B1").Value = "https://jira.your-company.com"
    ws.Range("C1").Value = "Corporate Jira Data Center URL (NO trailing slash). Used by all modules."

    ws.Range("A2").Value = "Max File Size (MB)"
    ws.Range("B2").Value = 2
    ws.Range("C2").Value = "Maximum attachment size in MB (Word files larger than this are normalized to PDF/split PDFs)."

    ws.Range("A3").Value = "Default Root Evidence Folder"
    ws.Range("B3").Value = ""
    ws.Range("C3").Value = "Optional default parent folder containing Jira Issue Key subfolders (e.g. C:\Evidences)."

    ws.Range("A4").Value = "API Pacing (Seconds)"
    ws.Range("B4").Value = 1
    ws.Range("C4").Value = "Pause between Jira/Zephyr API requests to prevent HTTP 429 rate limiting."

    ws.Range("A5").Value = "1-Key Capture Hotkey"
    ws.Range("B5").Value = "F8"
    ws.Range("C5").Value = "Press this 1 key anywhere during a session to capture & auto-add/upload. Recommended: F8, F9, or INSERT (avoid F10 - Windows Menu key)."

    ws.Range("A6").Value = "AI Review Enabled?"
    ws.Range("B6").Value = "Yes"
    ws.Range("C6").Value = "Yes = enable AI Screenshot Relevance Analysis against Jira Test Steps (API key is hidden inside locked VBA modAiConfig)."

    ws.Range("A7").Value = "AI Base URL (Optional Override)"
    ws.Range("B7").Value = ""
    ws.Range("C7").Value = "Leave blank to use ADMIN_AI_BASE_URL hardcoded in modAiConfig."

    ws.Range("A8").Value = "AI Model (Optional Override)"
    ws.Range("B8").Value = ""
    ws.Range("C8").Value = "Leave blank to use ADMIN_AI_MODEL hardcoded in modAiConfig (e.g. llama4)."

    ws.Range("A9").Value = "AI Auto-Review on Upload?"
    ws.Range("B9").Value = "Yes"
    ws.Range("C9").Value = "Yes = auto-analyze screenshots on Stop Execution & Bulk Upload; No = run manually via AIAnalysis tab."

    ws.Range("A1:A9").Font.Bold = True
    ws.Range("A1:A9").Interior.Color = RGB(217, 225, 242)
    ws.Range("B1:B9").Interior.Color = RGB(255, 253, 231)
    ws.Range("C1:C9").Font.Color = RGB(80, 90, 110)
    ApplyBorders ws.Range("A1:C9")
    AddListValidation ws.Range("B5"), "F8,F9,F7,F6,F4,INSERT,SCROLLLOCK,PAUSE"
    AddListValidation ws.Range("B6"), "Yes,No"
    AddListValidation ws.Range("B9"), "Yes,No"

    ws.Columns("A").ColumnWidth = 30
    ws.Columns("B").ColumnWidth = 48
    ws.Columns("C").ColumnWidth = 74
    ws.Rows("1:9").RowHeight = 22
End Sub

Private Sub BuildEvidenceUploadSheet(ByVal ws As Worksheet)
    Dim shp As Shape
    For Each shp In ws.Shapes: shp.Delete: Next shp
    ws.Cells.Clear

    ws.Range("A1:G1").Value = Array( _
        "Jira Issue Key", "Folder Path", "Execution ID", _
        "Upload Status", "Status Details", "Execution Result", "Execution Comment" _
    )
    StyleHeaderRow ws.Range("A1:G1")
    ApplyBorders ws.Range("A1:G1")

    AddListValidation ws.Range("F2:F5000"), "PASS,FAIL,NO CHANGE"
    AddStatusConditionalFormatting ws.Range("D2:D5000")

    ws.Columns("A").ColumnWidth = 18
    ws.Columns("B").ColumnWidth = 46
    ws.Columns("C").ColumnWidth = 16
    ws.Columns("D").ColumnWidth = 18
    ws.Columns("E").ColumnWidth = 42
    ws.Columns("F").ColumnWidth = 16
    ws.Columns("G").ColumnWidth = 30
    ws.Columns("I").ColumnWidth = 24
    ws.Rows(1).RowHeight = 24

    ' Side action panel for direct worksheet usage (pure .bas mode)
    Dim bx As Double
    bx = ws.Range("I2").Left
    AddBtn ws, "btnUpPopup", "Open Upload Popup", "LaunchEvidenceUploader", bx, ws.Range("I2").Top, 165, 26, RGB(31, 56, 100)
    AddBtn ws, "btnUpLoad", "1. Load Issue Folders", "Sheet_BulkLoadFolders", bx, ws.Range("I4").Top, 165, 26, RGB(3, 105, 161)
    AddBtn ws, "btnUpNorm", "2. Normalize >2MB Docs", "NormalizeWordEvidence", bx, ws.Range("I6").Top, 165, 26, RGB(180, 83, 9)
    AddBtn ws, "btnUpLogin", "3. Login (Masked)", "Sheet_BulkLogin", bx, ws.Range("I8").Top, 165, 26, RGB(71, 85, 105)
    AddBtn ws, "btnUpExec", "4. Get Execution IDs", "GetExecutionIDs", bx, ws.Range("I10").Top, 165, 26, RGB(15, 118, 110)
    AddBtn ws, "btnUpRun", "5. Upload Evidences", "BulkUploadEvidence", bx, ws.Range("I12").Top, 165, 26, RGB(22, 128, 60)
    PlaceToggleButtonOnSheet ws, bx, ws.Range("I14").Top, 165, 26
    SyncAiToggleButtons

    On Error Resume Next
    ws.Activate
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.SplitRow = 1
        ActiveWindow.FreezePanes = True
    End If
    On Error GoTo 0
End Sub

Private Sub BuildEvidenceCreatorSheet(ByVal ws As Worksheet)
    Dim shp As Shape
    For Each shp In ws.Shapes: shp.Delete: Next shp
    ws.Cells.Clear

    ws.Range("A1:C1").Merge
    ws.Range("A1").Value = "EVIDENCE CREATOR - LIVE WORD DOCUMENT CAPTURE"
    StyleBanner ws.Range("A1:C1"), RGB(3, 105, 161), RGB(255, 255, 255), 12
    ws.Rows(1).RowHeight = 28

    ws.Range("A2:C2").Merge
    ws.Range("A2").Value = "1-KEY MODE: Start Session, then simply press [F8] anywhere (even in Chrome/App) to capture full screen & auto-add! (Or Win+Shift+S -> Add Screenshot for cropped area.)"
    ws.Range("A2").Font.Color = RGB(185, 28, 28)
    ws.Range("A2").Font.Bold = True

    ws.Range("A4").Value = "Root Folder Path *"
    ws.Range("A5").Value = "Jira Issue Key *"
    ws.Range("A6").Value = "Screenshot Note (Optional)"
    ws.Range("A7").Value = "Screenshots Added"
    ws.Range("A8").Value = "Session Status"
    ws.Range("B7").Value = 0
    ws.Range("B8").Value = "No active evidence session."
    ws.Range("A4:A8").Font.Bold = True
    ws.Range("A4:A8").Interior.Color = RGB(217, 225, 242)
    ws.Range("B4:B6").Interior.Color = RGB(255, 253, 231)
    ws.Range("B7:B8").Interior.Color = RGB(241, 245, 249)
    ApplyBorders ws.Range("A4:B8")

    ws.Columns("A").ColumnWidth = 28
    ws.Columns("B").ColumnWidth = 58
    ws.Columns("C").ColumnWidth = 22

    AddBtn ws, "btnCrBrowse", "Browse...", "Sheet_BrowseCreatorFolder", ws.Range("C4").Left + 4, ws.Range("C4").Top, 110, 20, RGB(71, 85, 105)
    Dim topPos As Double
    topPos = ws.Range("A10").Top
    AddBtn ws, "btnCrStart", "Start Session", "Sheet_StartEvidenceSession", 12, topPos, 145, 28, RGB(31, 56, 100)
    AddBtn ws, "btnCrAdd", "Add Screenshot", "Sheet_AddScreenshot", 168, topPos, 155, 28, RGB(22, 128, 60)
    AddBtn ws, "btnCrStop", "Stop Session", "Sheet_StopEvidenceSession", 334, topPos, 145, 28, RGB(185, 28, 28)
    AddBtn ws, "btnCrPopup", "Open Floating Form", "LaunchEvidenceCreator", 490, topPos, 150, 28, RGB(79, 70, 229)
End Sub

Private Sub BuildManualExecutionSheet(ByVal ws As Worksheet)
    Dim shp As Shape
    For Each shp In ws.Shapes: shp.Delete: Next shp
    ws.Cells.Clear

    ws.Range("A1:C1").Merge
    ws.Range("A1").Value = "MANUAL TEST EXECUTION - LIVE ZEPHYR SCREENSHOT UPLOADER"
    StyleBanner ws.Range("A1:C1"), RGB(15, 118, 110), RGB(255, 255, 255), 12
    ws.Rows(1).RowHeight = 28

    ws.Range("A2:C2").Merge
    ws.Range("A2").Value = "1-KEY MODE: Login -> Fetch Exec ID -> Start Execution -> press [F8] anywhere to capture full screen & auto-upload live! (Stop Execution creates optional Word doc.)"
    ws.Range("A2").Font.Italic = True

    ws.Range("A4:A10").Value = Application.Transpose(Array( _
        "Jira Login Status", "Jira Issue Key *", "Zephyr Execution ID", _
        "Screenshot Note (Optional)", "Execution Comment (Optional)", _
        "Screenshots Uploaded", "Execution Status" _
    ))
    ws.Range("B4").Value = "Not logged in (click '1. Login (Masked)')"
    ws.Range("B9").Value = 0
    ws.Range("B10").Value = "No active execution."

    ws.Range("A4:A10").Font.Bold = True
    ws.Range("A4:A10").Interior.Color = RGB(217, 225, 242)
    ws.Range("B5:B8").Interior.Color = RGB(255, 253, 231)
    ws.Range("B4,B9,B10").Interior.Color = RGB(241, 245, 249)
    ApplyBorders ws.Range("A4:B10")

    ws.Columns("A").ColumnWidth = 30
    ws.Columns("B").ColumnWidth = 56
    ws.Columns("C").ColumnWidth = 22

    Dim t As Double
    t = ws.Range("A12").Top
    AddBtn ws, "btnManLogin", "1. Login (Masked)", "Sheet_ManualLogin", 12, t, 145, 28, RGB(71, 85, 105)
    AddBtn ws, "btnManFetch", "2. Fetch Execution ID", "Sheet_FetchManualExecutionId", 168, t, 160, 28, RGB(31, 56, 100)
    AddBtn ws, "btnManStart", "3. Start Execution", "Sheet_StartManualExecution", 339, t, 145, 28, RGB(3, 105, 161)
    AddBtn ws, "btnManUp", "4. Upload Clipboard Now", "Sheet_UploadClipboardNow", 495, t, 175, 28, RGB(22, 128, 60)
    AddBtn ws, "btnManStop", "5. Stop Execution", "Sheet_StopManualExecution", 681, t, 145, 28, RGB(185, 28, 28)
    PlaceToggleButtonOnSheet ws, 837, t, 125, 28
    SyncAiToggleButtons
End Sub

Private Sub StyleBanner(ByVal rng As Range, ByVal bg As Long, ByVal fg As Long, ByVal fSize As Long)
    With rng
        .Interior.Color = bg
        .Font.Color = fg
        .Font.Bold = True
        .Font.Size = fSize
        .VerticalAlignment = xlCenter
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
    End With
End Sub

Private Sub StyleHeaderRow(ByVal rng As Range)
    With rng
        .Interior.Color = RGB(217, 225, 242)
        .Font.Color = RGB(31, 56, 100)
        .Font.Bold = True
        .VerticalAlignment = xlCenter
    End With
End Sub

Private Sub ApplyBorders(ByVal rng As Range)
    With rng.Borders
        .LineStyle = xlContinuous
        .Color = RGB(180, 194, 214)
        .Weight = xlThin
    End With
End Sub

Private Sub AddListValidation(ByVal rng As Range, ByVal csvList As String)
    On Error Resume Next
    rng.Validation.Delete
    rng.Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Formula1:=csvList
End Sub

Private Sub AddStatusConditionalFormatting(ByVal rng As Range)
    On Error Resume Next
    rng.FormatConditions.Delete
    AddHighlight rng, "SUCCESS", RGB(220, 252, 231), RGB(22, 101, 52)
    AddHighlight rng, "FAILED", RGB(254, 226, 226), RGB(153, 27, 27)
    AddHighlight rng, "PARTIAL SUCCESS", RGB(254, 243, 199), RGB(146, 64, 14)
    AddHighlight rng, "READY", RGB(204, 251, 241), RGB(17, 94, 89)
End Sub

Private Sub AddHighlight(ByVal rng As Range, ByVal txt As String, ByVal bg As Long, ByVal fg As Long)
    Dim fc As FormatCondition
    Set fc = rng.FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""" & txt & """")
    fc.Interior.Color = bg
    fc.Font.Color = fg
    fc.Font.Bold = True
End Sub

Private Sub AddBtn( _
    ByVal ws As Worksheet, ByVal shpName As String, ByVal captionText As String, _
    ByVal macroName As String, ByVal lPos As Double, ByVal tPos As Double, _
    ByVal w As Double, ByVal h As Double, ByVal bgColor As Long _
)
    Dim shp As Shape
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, lPos, tPos, w, h)
    With shp
        .Name = shpName
        .Fill.ForeColor.RGB = bgColor
        .Line.Visible = msoFalse
        .TextFrame2.TextRange.Text = captionText
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .TextFrame2.TextRange.Font.Bold = msoTrue
        .TextFrame2.TextRange.Font.Size = 9.5
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .OnAction = macroName
    End With
End Sub
