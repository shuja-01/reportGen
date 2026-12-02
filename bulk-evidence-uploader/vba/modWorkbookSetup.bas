Attribute VB_Name = "modWorkbookSetup"
Option Explicit

' =============================================================================
' modWorkbookSetup - 1-Click Workbook Layout, Formatting, KPIs & Buttons Builder
' Run `InitializeWorkbookLayout` once (Alt+F8) after importing VBA modules
' to automatically build Config, EvidenceUpload, UnmatchedFiles, and RunLog.
' =============================================================================

Public Sub InitializeWorkbookLayout()
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False

    Dim wsCfg As Worksheet
    Dim wsUp As Worksheet
    Dim wsUn As Worksheet
    Dim wsLog As Worksheet

    Set wsCfg = EnsureSheet(SHEET_CONFIG)
    Set wsUp = EnsureSheet(SHEET_UPLOAD)
    Set wsUn = EnsureSheet(SHEET_UNMATCHED)
    Set wsLog = EnsureSheet(SHEET_LOG)

    BuildHowToUseSheetInternal False
    BuildConfigSheet wsCfg
    BuildEvidenceUploadSheet wsUp
    BuildUnmatchedSheet wsUn
    BuildRunLogSheet wsLog

    wsCfg.Activate
    Application.ScreenUpdating = True
    MsgBox "Workbook setup complete!" & vbCrLf & vbCrLf & _
           "See the 'HowToUse' tab for a full overview of all 5 sheets, or fill in your Jira URL, JQL, and Evidence Folder on 'Config' and click buttons 1-6.", _
           vbInformation, "Bulk Evidence Uploader Ready"
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "Setup error: " & Err.Description, vbCritical, "Workbook Setup"
End Sub

Private Function EnsureSheet(ByVal sheetName As String) As Worksheet
    On Error Resume Next
    Set EnsureSheet = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    If EnsureSheet Is Nothing Then
        Set EnsureSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        EnsureSheet.Name = sheetName
    End If
End Function

Private Sub BuildConfigSheet(ByVal ws As Worksheet)
    Dim shp As Shape
    For Each shp In ws.Shapes: shp.Delete: Next shp
    ws.Cells.Clear

    ws.Range("A1:D1").Merge
    ws.Range("A1").Value = "JIRA & ZEPHYR BULK EVIDENCE UPLOADER - CONFIGURATION & WORKFLOW"
    StyleBanner ws.Range("A1:D1"), RGB(31, 56, 100), RGB(255, 255, 255), 13

    ws.Range("A2:D2").Merge
    ws.Range("A2").Value = "Credentials are NEVER saved in Excel cells - click '1. Login to Jira' to authenticate safely in RAM."
    ws.Range("A2").Font.Italic = True
    ws.Range("A2").Font.Color = RGB(80, 90, 110)

    Dim rowsData As Variant
    rowsData = Array( _
        Array("Jira Base URL *", "https://jira.your-company.com", "Corporate Jira Data Center base URL (no trailing slash)"), _
        Array("Auth Type *", "Basic", "Basic (Username + Password) or Bearer (Personal Access Token)"), _
        Array("JQL Query *", "project = ""TMRW"" AND issuetype = ""Test Cases""", "JQL to fetch up to 1,000+ test cases (fetches Key, Issue ID & Summary)"), _
        Array("Evidence Folder Path *", "", "Folder containing all evidence files (click Browse Folder button)"), _
        Array("Include Subfolders?", "Yes", "Yes = scan nested subfolders too; No = top folder only"), _
        Array("Zephyr Cycle Filter (Optional)", "", "Optional substring of Cycle Name if test case is in multiple cycles"), _
        Array("Max File Size (MB)", 2, "Text files (>limit) auto-split cleanly; Word >limit uses Step 5. Set 0 for no client cap"), _
        Array("API Pacing (Seconds)", 1, "Pause between Jira/Zephyr API calls to prevent HTTP 429 rate limits"), _
        Array("Checkpoint Auto-Save (Rows)", 25, "Auto-saves workbook every N rows so 1,000-row runs are resumable"), _
        Array("Default Execution Result", "", "Optional default for Column G: PASS, FAIL, WIP, BLOCKED, NO CHANGE, or blank") _
    )

    ws.Range("A3:C3").Value = Array("Setting", "Value", "Description / Tip")
    StyleHeaderRow ws.Range("A3:C3")

    Dim i As Long
    Dim r As Long
    For i = LBound(rowsData) To UBound(rowsData)
        r = 4 + i
        ws.Cells(r, 1).Value = rowsData(i)(0)
        ws.Cells(r, 1).Font.Bold = True
        ws.Cells(r, 2).Value = rowsData(i)(1)
        ws.Cells(r, 2).Interior.Color = RGB(255, 253, 231)
        ws.Cells(r, 3).Value = rowsData(i)(2)
        ws.Cells(r, 3).Font.Color = RGB(90, 100, 115)
    Next i

    ApplyBorders ws.Range("A3:C13")
    AddListValidation ws.Range(CFG_AUTH_TYPE), "Basic,Bearer"
    AddListValidation ws.Range(CFG_INCLUDE_SUBFOLDERS), "Yes,No"
    AddListValidation ws.Range(CFG_DEFAULT_RESULT), "PASS,FAIL,WIP,BLOCKED,NO CHANGE"

    ws.Columns("A").ColumnWidth = 30
    ws.Columns("B").ColumnWidth = 54
    ws.Columns("C").ColumnWidth = 56
    ws.Columns("D").ColumnWidth = 22
    ws.Rows(1).RowHeight = 28
    ws.Range("B6").WrapText = True

    ' Add clickable workflow buttons
    AddActionButton ws, "btnBrowse", "Browse Folder...", "BrowseEvidenceFolder", ws.Range("D7").Left + 4, ws.Range("D7").Top, 120, 20, RGB(71, 85, 105)

    Dim btnTop As Double
    btnTop = ws.Range("A15").Top
    AddActionButton ws, "btnStep1", "1. Login to Jira", "PromptAndLoginJira", 12, btnTop, 165, 30, RGB(31, 56, 100)
    AddActionButton ws, "btnStep2", "2. Fetch Test Cases (JQL)", "FetchTestCasesByJql", 188, btnTop, 185, 30, RGB(47, 85, 151)
    AddActionButton ws, "btnStep3", "3. Match Evidence Files", "MatchEvidenceFilesFromFolder", 384, btnTop, 185, 30, RGB(3, 105, 161)
    AddActionButton ws, "btnStep4", "4. Fetch Execution IDs", "FetchZephyrExecutionIds", 580, btnTop, 175, 30, RGB(15, 118, 110)

    btnTop = btnTop + 40
    AddActionButton ws, "btnStep5", "5. Normalize >Limit Files", "NormalizeOversizedWordEvidence", 12, btnTop, 165, 30, RGB(180, 83, 9)
    AddActionButton ws, "btnStep6", "6. Bulk Upload Evidences", "BulkUploadMatchedEvidences", 188, btnTop, 185, 30, RGB(22, 128, 60)
    AddActionButton ws, "btnStop", "Stop Current Run", "RequestStopRun", 384, btnTop, 145, 30, RGB(185, 28, 28)
    AddActionButton ws, "btnLogout", "Logout (Clear RAM)", "LogoutJira", 540, btnTop, 145, 30, RGB(100, 116, 139)
    AddActionButton ws, "btnGuide", "How to Use Guide", "OpenHowToUseSheet", 696, btnTop, 130, 30, RGB(79, 70, 229)
End Sub

Private Sub BuildEvidenceUploadSheet(ByVal ws As Worksheet)
    ws.Cells.Clear

    ws.Range("A1:J1").Merge
    ws.Range("A1").Value = "EVIDENCE UPLOAD WORKSPACE - RESUMABLE BULK UPLOADER"
    StyleBanner ws.Range("A1:J1"), RGB(31, 56, 100), RGB(255, 255, 255), 12

    ' Live KPI Summary Strip (Row 2)
    ws.Range("A2").Value = "Total TCs:"
    ws.Range("B2").Formula = "=COUNTA(A5:A10000)"
    ws.Range("C2").Value = "Matched:"
    ws.Range("D2").Formula = "=COUNTIF(E5:E10000,"">0"")"
    ws.Range("E2").Value = "Missing:"
    ws.Range("F2").Formula = "=COUNTIF(I5:I10000,""MISSING"")"
    ws.Range("G2").Value = "Uploaded (SUCCESS):"
    ws.Range("H2").Formula = "=COUNTIF(I5:I10000,""SUCCESS"")"
    ws.Range("I2").Value = "Failed/Partial:"
    ws.Range("J2").Formula = "=COUNTIF(I5:I10000,""FAILED"")+COUNTIF(I5:I10000,""PARTIAL SUCCESS"")"
    ws.Range("A2:J2").Font.Bold = True
    ws.Range("A2:J2").Interior.Color = RGB(238, 243, 251)
    ApplyBorders ws.Range("A2:J2")

    ws.Range("A4:J4").Value = Array( _
        "Jira Issue Key", "Jira Issue ID", "Test Case Summary", "Zephyr Execution ID", _
        "# Files", "Evidence File Path(s)", "Execution Result", "Execution Comment", _
        "Upload Status", "Details / Log" _
    )
    StyleHeaderRow ws.Range("A4:J4")
    ApplyBorders ws.Range("A4:J4")

    AddListValidation ws.Range("G5:G5000"), "PASS,FAIL,WIP,BLOCKED,NO CHANGE"
    AddStatusConditionalFormatting ws.Range("I5:I5000")

    ws.Columns("A").ColumnWidth = 16
    ws.Columns("B").ColumnWidth = 13
    ws.Columns("C").ColumnWidth = 38
    ws.Columns("D").ColumnWidth = 18
    ws.Columns("E").ColumnWidth = 9
    ws.Columns("F").ColumnWidth = 52
    ws.Columns("G").ColumnWidth = 16
    ws.Columns("H").ColumnWidth = 26
    ws.Columns("I").ColumnWidth = 17
    ws.Columns("J").ColumnWidth = 38
    ws.Rows(1).RowHeight = 25
    ws.Rows(4).RowHeight = 22

    On Error Resume Next
    ws.Activate
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.SplitRow = 4
        ActiveWindow.FreezePanes = True
    End If
    ws.Range("A4:J4").AutoFilter
    On Error GoTo 0
End Sub

Private Sub BuildUnmatchedSheet(ByVal ws As Worksheet)
    ws.Cells.Clear
    ws.Range("A1:D1").Value = Array("File Name", "Extracted Jira Key", "Full File Path", "Reason Unmatched")
    StyleHeaderRow ws.Range("A1:D1")
    ApplyBorders ws.Range("A1:D1")
    ws.Columns("A").ColumnWidth = 34
    ws.Columns("B").ColumnWidth = 18
    ws.Columns("C").ColumnWidth = 58
    ws.Columns("D").ColumnWidth = 44
End Sub

Private Sub BuildRunLogSheet(ByVal ws As Worksheet)
    ws.Cells.Clear
    ws.Range("A1:D1").Value = Array("Timestamp", "Stage", "Level", "Message")
    StyleHeaderRow ws.Range("A1:D1")
    ApplyBorders ws.Range("A1:D1")
    ws.Columns("A").ColumnWidth = 20
    ws.Columns("B").ColumnWidth = 14
    ws.Columns("C").ColumnWidth = 10
    ws.Columns("D").ColumnWidth = 90
End Sub

Private Sub StyleBanner(ByVal rng As Range, ByVal bgColor As Long, ByVal fgColor As Long, ByVal fontSize As Long)
    With rng
        .Interior.Color = bgColor
        .Font.Color = fgColor
        .Font.Bold = True
        .Font.Size = fontSize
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
    AddTextHighlight rng, "SUCCESS", RGB(220, 252, 231), RGB(22, 101, 52)
    AddTextHighlight rng, "FAILED", RGB(254, 226, 226), RGB(153, 27, 27)
    AddTextHighlight rng, "MISSING", RGB(254, 243, 199), RGB(146, 64, 14)
    AddTextHighlight rng, "MATCHED", RGB(219, 234, 254), RGB(30, 64, 175)
    AddTextHighlight rng, "READY", RGB(204, 251, 241), RGB(17, 94, 89)
End Sub

Private Sub AddTextHighlight(ByVal rng As Range, ByVal textVal As String, ByVal bg As Long, ByVal fg As Long)
    Dim fc As FormatCondition
    Set fc = rng.FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""" & textVal & """")
    fc.Interior.Color = bg
    fc.Font.Color = fg
    fc.Font.Bold = True
End Sub

Private Sub AddActionButton( _
    ByVal ws As Worksheet, ByVal shpName As String, ByVal captionText As String, _
    ByVal macroName As String, ByVal leftPos As Double, ByVal topPos As Double, _
    ByVal w As Double, ByVal h As Double, ByVal bgColor As Long _
)
    Dim shp As Shape
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, leftPos, topPos, w, h)
    With shp
        .Name = shpName
        .Fill.ForeColor.RGB = bgColor
        .Line.Visible = msoFalse
        .TextFrame2.TextRange.Text = captionText
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .TextFrame2.TextRange.Font.Bold = msoTrue
        .TextFrame2.TextRange.Font.Size = 10
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .OnAction = macroName
    End With
End Sub
