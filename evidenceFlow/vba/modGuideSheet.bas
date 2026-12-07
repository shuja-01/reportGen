Attribute VB_Name = "modGuideSheet"
Option Explicit

' =============================================================================
' modGuideSheet - Builds the "HowToUse" User Guide & Sheet Reference Tab
' =============================================================================

Public Sub EF_OpenHowToUseGuide()
    OpenHowToUseGuide
End Sub

Public Sub EF_GoToConfigSheet()
    GoToConfigSheet
End Sub

Public Sub EF_GoToStartSheet()
    GoToStartSheet
End Sub

Public Sub OpenHowToUseGuide()
    On Error Resume Next
    ThisWorkbook.Worksheets(SHEET_GUIDE).Activate
    If Err.Number <> 0 Then
        Err.Clear
        BuildHowToUseGuideInternal False
        ThisWorkbook.Worksheets(SHEET_GUIDE).Activate
    End If
End Sub

Public Sub GoToConfigSheet()
    On Error Resume Next
    ThisWorkbook.Worksheets(SHEET_CONFIG).Activate
End Sub

Public Sub GoToStartSheet()
    On Error Resume Next
    ThisWorkbook.Worksheets(SHEET_START).Activate
End Sub

Public Sub BuildHowToUseGuideInternal(ByVal showDoneMsg As Boolean)
    On Error GoTo ErrHandler
    Dim prevUpdating As Boolean
    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False

    Dim ws As Worksheet
    Dim shp As Shape
    Dim r As Long

    Set ws = EnsureGuideWs()
    For Each shp In ws.Shapes: shp.Delete: Next shp
    ws.Cells.Clear

    ws.Columns("A").ColumnWidth = 24
    ws.Columns("B").ColumnWidth = 30
    ws.Columns("C").ColumnWidth = 54
    ws.Columns("D").ColumnWidth = 46

    ws.Range("A1:D1").Merge
    ws.Range("A1").Value = "EVIDENCEFLOW - USER GUIDE & WORKSHEET OVERVIEW"
    With ws.Range("A1:D1")
        .Interior.Color = RGB(31, 56, 100)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .Font.Size = 13
        .VerticalAlignment = xlCenter
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
    End With
    ws.Rows(1).RowHeight = 30

    ws.Range("A2:D2").Merge
    ws.Range("A2").Value = "Complete reference for Evidence Creator, Manual Test Execution, and Bulk Evidence Uploader."
    ws.Range("A2").Font.Italic = True
    ws.Range("A2").Font.Color = RGB(75, 85, 99)

    r = 4
    WriteSecHdr ws, r, "1. WORKBOOK TABS - WHICH SHEET CONTAINS WHAT DATA"
    r = r + 1
    WriteTblHdr ws, r, Array("Sheet Name", "Role", "What Data It Contains", "What You Do Here")
    r = r + 1

    Dim sheetRows As Variant
    sheetRows = Array( _
        Array("Start", "Main Launcher Dashboard", "1-click launch buttons for all 3 EvidenceFlow modules + Guide, Config, and Version Info.", "Start here to launch Evidence Creator, Manual Execution, or Bulk Uploader."), _
        Array("Config", "Global Settings", "B1 = Jira Base URL (no trailing slash), B2 = Max File Size MB (default 2), B3 = Default Root Folder, B4 = API Pacing, B5 = 1-Key Capture Hotkey (default F8).", "Set Config!B1 to your corporate Jira URL before running any Zephyr/Jira action."), _
        Array("EvidenceUpload", "Bulk Upload Working Table", "Row 2+: Col A=Jira Issue Key, B=Folder Path, C=Execution ID, D=Upload Status, E=Status Details, F=Execution Result (PASS/FAIL/NO CHANGE), G=Execution Comment.", "Load issue folders, optionally fill Col F & G, then normalize, fetch Execution IDs, and upload."), _
        Array("EvidenceCreator", "Word Evidence Console", "Live screenshot-to-Word capture controls (also available as floating UserForm when auto-built).", "Enter Root Folder & Jira Issue Key, Start Session, capture clipboard screenshots, Stop Session."), _
        Array("ManualExecution", "Live Execution Console", "Live screenshot-to-Zephyr upload controls + PASS/FAIL update + end-of-test Word doc builder + optional AI review.", "Login, Fetch Execution ID, Start Execution, upload screenshots via [F8], Stop & generate Word doc / AI review."), _
        Array("AIAnalysis", "AI Evidence Relevance Dashboard", "Live KPIs (% Relevant, Avg Score, counts) + per-file rows covering Screenshots, Text/Logs, Word (.doc/.docx), PDF, and Excel files with Verdict, Matched Step(s), Reason, and Gaps.", "Auto-populates after Manual Execution or Bulk Upload, or click 'Run Batch AI Review' anytime."), _
        Array("HowToUse", "User Guide (This Tab)", "Full explanation of all sheets, folder layout conventions, 1-key capture, and AI review.", "Read-only reference.") _
    )
    r = WriteTblRows(ws, r, sheetRows)

    r = r + 1
    WriteSecHdr ws, r, "2. THE 3 EVIDENCEFLOW WORKFLOWS"
    r = r + 1
    WriteTblHdr ws, r, Array("Workflow", "Step-by-Step Process", "Folder / File Convention", "Tips")
    r = r + 1

    Dim wfRows As Variant
    wfRows = Array( _
        Array("Evidence Creator", _
              "1) Pick Root Folder & Jira Key -> 2) Start Session -> 3) Press [F8] anywhere (even in Chrome/App) for 1-key full screenshot + auto-add (or Win+Shift+S -> Add Screenshot) -> 4) Stop Session.", _
              "Creates <RootFolder>\<JiraKey>\<JiraKey>_Evidence_yyyyMMdd_HHmmss.docx automatically.", _
              "Listen for a subtle Beep confirming each 1-key [F8] capture! Change key anytime in Config!B5."), _
        Array("Manual Test Execution", _
              "1) Login & enter Jira Key -> 2) Fetch Execution ID -> 3) Start Execution -> 4) Press [F8] anywhere for 1-key full screenshot + live Zephyr upload (or Win+Shift+S -> Upload Clipboard Now) -> 5) Stop Execution.", _
              "Saves temporary PNG + note TXT files in %TEMP%\EvidenceFlowManualExecution\ and uploads live to Zephyr.", _
              "1-Key [F8] works even when Excel is minimized! At Stop Execution, choose YES to build a Word .docx."), _
        Array("Bulk Evidence Uploader", _
              "1) Enter Root Folder -> 2) Load Jira Issues & Folder Paths -> 3) Normalize Evidence (>2MB Word & Text) -> 4) Get Execution IDs -> 5) Upload Evidence.", _
              "Expects one subfolder per Jira Issue Key inside Root Folder (e.g. C:\Evidences\TMRW-12345\...).", _
              "Already SUCCESS rows and already loaded Execution IDs are skipped automatically on re-runs."), _
        Array("AI Relevance Analysis", _
              "Admin sets ADMIN_AI_* constants once in modAiConfig & locks VBA project. Testers simply run Manual Execution or Bulk Upload (or click Batch Review on AIAnalysis).", _
              "Fetches Jira Summary/Scenario + Zephyr Test Steps once per ticket (cached) and audits Images, Text/Log/JSON/CSV, Word (text + embedded images), PDF, and Excel files.", _
              "AI review is non-blocking: Jira uploads never fail if AI times out. 100% built-in Office/Windows only.") _
    )
    r = WriteTblRows(ws, r, wfRows)

    Dim btnStart As Shape
    Set btnStart = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("D1").Left + ws.Range("D1").Width - 152, 4, 146, 22)
    With btnStart
        .Name = "btnGoStart"
        .Fill.ForeColor.RGB = RGB(22, 128, 60)
        .Line.Visible = msoFalse
        .TextFrame2.TextRange.Text = "Back to Start ->"
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .TextFrame2.TextRange.Font.Bold = msoTrue
        .TextFrame2.TextRange.Font.Size = 9.5
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .OnAction = "EF_GoToStartSheet"
    End With

    Application.ScreenUpdating = prevUpdating
    If showDoneMsg Then
        MsgBox "HowToUse guide sheet refreshed.", vbInformation, "EvidenceFlow"
    End If
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = prevUpdating
End Sub

Private Function EnsureGuideWs() As Worksheet
    On Error Resume Next
    Set EnsureGuideWs = ThisWorkbook.Worksheets(SHEET_GUIDE)
    On Error GoTo 0
    If EnsureGuideWs Is Nothing Then
        Set EnsureGuideWs = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        EnsureGuideWs.Name = SHEET_GUIDE
    End If
End Function

Private Sub WriteSecHdr(ByVal ws As Worksheet, ByVal rowIdx As Long, ByVal txt As String)
    ws.Range(ws.Cells(rowIdx, 1), ws.Cells(rowIdx, 4)).Merge
    ws.Cells(rowIdx, 1).Value = txt
    With ws.Range(ws.Cells(rowIdx, 1), ws.Cells(rowIdx, 4))
        .Interior.Color = RGB(47, 85, 151)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .Font.Size = 10.5
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With
    ws.Rows(rowIdx).RowHeight = 23
End Sub

Private Sub WriteTblHdr(ByVal ws As Worksheet, ByVal rowIdx As Long, ByVal headers As Variant)
    ws.Range(ws.Cells(rowIdx, 1), ws.Cells(rowIdx, 4)).Value = headers
    With ws.Range(ws.Cells(rowIdx, 1), ws.Cells(rowIdx, 4))
        .Interior.Color = RGB(217, 225, 242)
        .Font.Color = RGB(31, 56, 100)
        .Font.Bold = True
        .VerticalAlignment = xlCenter
    End With
    With ws.Range(ws.Cells(rowIdx, 1), ws.Cells(rowIdx, 4)).Borders
        .LineStyle = xlContinuous
        .Color = RGB(180, 194, 214)
        .Weight = xlThin
    End With
    ws.Rows(rowIdx).RowHeight = 22
End Sub

Private Function WriteTblRows(ByVal ws As Worksheet, ByVal startRow As Long, ByVal rowsArr As Variant) As Long
    Dim i As Long
    Dim r As Long
    Dim rng As Range
    r = startRow
    For i = LBound(rowsArr) To UBound(rowsArr)
        ws.Cells(r, 1).Value = rowsArr(i)(0)
        ws.Cells(r, 2).Value = rowsArr(i)(1)
        ws.Cells(r, 3).Value = rowsArr(i)(2)
        ws.Cells(r, 4).Value = rowsArr(i)(3)

        Set rng = ws.Range(ws.Cells(r, 1), ws.Cells(r, 4))
        rng.WrapText = True
        rng.VerticalAlignment = xlTop
        rng.Font.Size = 9.5
        ws.Cells(r, 1).Font.Bold = True
        ws.Cells(r, 1).Font.Color = RGB(31, 56, 100)
        If (i Mod 2) = 1 Then rng.Interior.Color = RGB(248, 250, 252)
        With rng.Borders
            .LineStyle = xlContinuous
            .Color = RGB(180, 194, 214)
            .Weight = xlThin
        End With
        ws.Rows(r).EntireRow.AutoFit
        If ws.Rows(r).RowHeight < 24 Then ws.Rows(r).RowHeight = 24
        ws.Rows(r).RowHeight = ws.Rows(r).RowHeight + 6
        r = r + 1
    Next i
    WriteTblRows = r
End Function
