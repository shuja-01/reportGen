Attribute VB_Name = "modJqlAuditSheet"
Option Explicit

' =============================================================================
' modJqlAuditSheet - Builds & Manages the "JQLAudit" Evidence Relevance Tab
' Run `CreateJqlAuditSheet` via Alt+F8 anytime to add ONLY the JQLAudit sheet
' without overwriting your existing Config, EvidenceUpload, or AIAnalysis tabs.
' =============================================================================

Public Sub CreateJqlAuditSheet()
    BuildJqlAuditSheetInternal True
End Sub

Public Sub EF_OpenJqlAuditSheet()
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_JQL_AUDIT)
    If ws Is Nothing Then
        BuildJqlAuditSheetInternal False
        Set ws = ThisWorkbook.Worksheets(SHEET_JQL_AUDIT)
    End If
    If ws Is Nothing Then Exit Sub
    ws.Activate
    RefreshJqlLoginStatus ws
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.ScrollRow = 11
        ActiveWindow.ScrollColumn = 1
    End If
    ws.Range("B5").Select
End Sub

Public Sub JqlAudit_Login()
    On Error GoTo ErrHandler
    Dim jiraUrl As String
    Dim ws As Worksheet

    jiraUrl = GetConfiguredJiraUrl()
    If jiraUrl = "" Then
        MsgBox "Jira Base URL is blank in Config!B1.", vbExclamation, "EvidenceFlow JQL Audit"
        Exit Sub
    End If

    bCredentialsSubmitted = False
    If Not PromptMaskedJiraCredentials( _
        "EvidenceFlow JQL Audit - Jira Login", _
        "Jira URL: " & jiraUrl & vbCrLf & "Enter your Jira Username and Password (masked, RAM only).") Then
        Exit Sub
    End If

    If ValidateJiraLogin() Then
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(SHEET_JQL_AUDIT)
        If Not ws Is Nothing Then RefreshJqlLoginStatus ws
        On Error GoTo ErrHandler
        MsgBox "Login Successful as " & sUsernameInput & " (stored in RAM only).", vbInformation, "EvidenceFlow JQL Audit"
    Else
        sUsernameInput = ""
        sPasswordInput = ""
        bCredentialsSubmitted = False
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(SHEET_JQL_AUDIT)
        If Not ws Is Nothing Then RefreshJqlLoginStatus ws
    End If
    Exit Sub

ErrHandler:
    MsgBox "Login error: " & Err.Description, vbCritical, "EvidenceFlow JQL Audit"
End Sub

Public Sub RefreshJqlLoginStatus(ByVal ws As Worksheet)
    On Error Resume Next
    If Trim$(sUsernameInput) <> "" And Trim$(sPasswordInput) <> "" Then
        ws.Range("B4").Value = "Logged in (RAM only): " & sUsernameInput
        ws.Range("B4").Font.Color = RGB(22, 101, 52)
        ws.Range("B4").Font.Bold = True
    Else
        ws.Range("B4").Value = "Not logged in (click '1. Login (Masked)')"
        ws.Range("B4").Font.Color = RGB(153, 27, 27)
        ws.Range("B4").Font.Bold = False
    End If
End Sub

Public Sub ClearJqlAuditResults()
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_JQL_AUDIT)
    If ws Is Nothing Then Exit Sub
    If MsgBox("Clear all audit result rows on 'JQLAudit'?", vbYesNo + vbQuestion, "EvidenceFlow JQL Audit") = vbYes Then
        ws.Range("A11:N10000").ClearContents
        ws.Range("N11:N10000").Interior.ColorIndex = xlNone
        ws.Range("G6").Value = "Audit Status: Ready"
        ws.Activate
        If Not ActiveWindow Is Nothing Then
            ActiveWindow.ScrollRow = 11
            ActiveWindow.ScrollColumn = 1
        End If
        ws.Range("B5").Select
    End If
End Sub

Public Sub BuildJqlAuditSheetInternal(ByVal showDoneMsg As Boolean)
    On Error GoTo ErrHandler
    Dim prevUpdating As Boolean
    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False

    Dim ws As Worksheet
    Dim shp As Shape

    Set ws = EnsureJqlAuditSheet()
    For Each shp In ws.Shapes: shp.Delete: Next shp
    ws.Cells.Clear

    ' Row 1: Title Banner
    ws.Range("A1:N1").Merge
    ws.Range("A1").Value = "JQL EVIDENCE RELEVANCE AUDIT - CHECK ATTACHED JIRA & ZEPHYR EVIDENCES"
    With ws.Range("A1:N1")
        .Interior.Color = RGB(31, 56, 100)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .Font.Size = 13
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With
    ws.Rows(1).RowHeight = 30

    ' Row 2: Live KPI Strip
    ws.Range("A2").Value = "Files Audited:"
    ws.Range("B2").Formula = "=COUNTIFS(H11:H10000,""<>"",I11:I10000,""<>NO EVIDENCE"")"
    ws.Range("C2").Value = "Relevant:"
    ws.Range("D2").Formula = "=COUNTIF(I11:I10000,""RELEVANT"")"
    ws.Range("E2").Value = "Partial:"
    ws.Range("F2").Formula = "=COUNTIF(I11:I10000,""PARTIALLY RELEVANT"")"
    ws.Range("G2").Value = "Not Relevant:"
    ws.Range("H2").Formula = "=COUNTIF(I11:I10000,""NOT RELEVANT"")"
    ws.Range("I2").Value = "No Evidence:"
    ws.Range("J2").Formula = "=COUNTIF(I11:I10000,""NO EVIDENCE"")"
    ws.Range("K2").Value = "% Relevant:"
    ws.Range("L2").Formula = "=IF((D2+F2+H2)>0,ROUND((D2/(D2+F2+H2))*100,1)&""%"",""0%"")"
    ws.Range("M2:N2").Merge
    ws.Range("M2").Formula = "=""Avg Score: ""&IF(COUNT(J11:J10000)>0,ROUND(AVERAGE(J11:J10000),1)&""%"",""-"")"
    ws.Range("A2:N2").Font.Bold = True
    ws.Range("A2:N2").Interior.Color = RGB(238, 243, 251)
    ws.Rows(2).RowHeight = 22
    ApplyJqlBorders ws.Range("A2:N2")

    ' Rows 4-6: JQL Query & Scope Control Panel
    ws.Range("A4").Value = "Jira Login Status"
    ws.Range("B4:D4").Merge
    ws.Range("E4:N4").Merge
    ws.Range("E4").Value = "Credentials stay in RAM only and are shared with Bulk Uploader & Manual Execution."
    ws.Range("E4").Font.Italic = True
    ws.Range("E4").Font.Color = RGB(75, 85, 99)

    ws.Range("A5").Value = "JQL / ZQL Query *"
    ws.Range("B5:H5").Merge
    ws.Range("B5").Value = ""
    ws.Range("B5").WrapText = True
    ws.Range("I5:N5").Merge
    ws.Range("I5").Value = "Supports BOTH Jira JQL & Zephyr ZQL (e.g. project=""PROJ"" AND cycleId = 12345 AND executionStatus=""PASS"")"
    ws.Range("I5").Font.Italic = True
    ws.Range("I5").Font.Color = RGB(75, 85, 99)
    ws.Range("I5").WrapText = True

    ws.Range("A6").Value = "Evidence Scope"
    ws.Range("B6").Value = "Zephyr + Jira (All)"
    ws.Range("C6").Value = "Max Test Cases"
    ws.Range("D6").Value = 25
    ws.Range("E6").Value = "Max Files / Case"
    ws.Range("F6").Value = 10
    ws.Range("G6:N6").Merge
    ws.Range("G6").Value = "Audit Status: Ready"
    ws.Range("G6").Font.Bold = True
    ws.Range("G6").Font.Color = RGB(31, 56, 100)

    ws.Range("A4:A6,C6,E6").Font.Bold = True
    ws.Range("A4:A6,C6,E6").Interior.Color = RGB(217, 225, 242)
    ws.Range("B4:D4,G6:N6").Interior.Color = RGB(241, 245, 249)
    ws.Range("B5:H5,B6,D6,F6").Interior.Color = RGB(255, 253, 231)
    ApplyJqlBorders ws.Range("A4:N6")
    ws.Rows(4).RowHeight = 22
    ws.Rows(5).RowHeight = 36
    ws.Rows(6).RowHeight = 22
    ws.Range("A4:N6").VerticalAlignment = xlCenter

    On Error Resume Next
    ws.Range("B6").Validation.Delete
    ws.Range("B6").Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, _
        Formula1:="Zephyr + Jira (All),Zephyr Execution + Steps,Zephyr Execution Only,Jira Issue Only"
    ws.Range("D6").Validation.Delete
    ws.Range("D6").Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, _
        Formula1:="25,50,100,ALL"
    ws.Range("F6").Validation.Delete
    ws.Range("F6").Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, _
        Formula1:="10,20,50,ALL"
    On Error GoTo ErrHandler
    RefreshJqlLoginStatus ws

    ' Row 8: Action Buttons Strip
    ws.Rows(8).RowHeight = 34
    Dim bt As Double
    bt = ws.Range("A8").Top + 4
    AddJqlBtn ws, "btnJqlLogin", "1. Login (Masked)", "JqlAudit_Login", 10, bt, 130, 26, RGB(71, 85, 105)
    AddJqlBtn ws, "btnJqlRun", "2. Check Relevance (Run)", "RunJqlEvidenceRelevanceAudit", 148, bt, 185, 26, RGB(22, 128, 60)
    AddJqlBtn ws, "btnJqlStop", "Stop Audit", "CancelJqlAudit", 341, bt, 88, 26, RGB(185, 28, 28)
    AddJqlBtn ws, "btnJqlTestAi", "Test AI", "TestAiConnection", 437, bt, 80, 26, RGB(31, 56, 100)
    AddJqlBtn ws, "btnJqlExport", "Export Report (HTML/Word)", "ExportJqlAuditSignOffReport", 525, bt, 170, 26, RGB(3, 105, 161)
    AddJqlBtn ws, "btnJqlEmail", "Draft Email Summary", "DraftJqlAuditEmail", 703, bt, 140, 26, RGB(126, 34, 206)
    AddJqlBtn ws, "btnJqlClear", "Clear Results", "ClearJqlAuditResults", 851, bt, 100, 26, RGB(153, 27, 27)
    AddJqlBtn ws, "btnJqlStart", "Back to Start ->", "EF_GoToStartSheet", 959, bt, 115, 26, RGB(79, 70, 229)

    ' Row 10: Results Table Headers
    ws.Range("A10:N10").Value = Array( _
        "Timestamp", "Jira Issue Key", "Test Case Summary", "Execution ID", _
        "Total Steps", "Attachment Source", "File Type", "Evidence File", _
        "Relevance Verdict", "Score (%)", "Matched Step(s)", "AI Analysis / Reason", _
        "Missing / Gaps", "How to Improve Relevance (<70%)" _
    )
    With ws.Range("A10:N10")
        .Interior.Color = RGB(217, 225, 242)
        .Font.Color = RGB(31, 56, 100)
        .Font.Bold = True
        .VerticalAlignment = xlCenter
    End With
    ApplyJqlBorders ws.Range("A10:N10")
    ws.Rows(10).RowHeight = 24

    AddJqlVerdictFormatting ws.Range("I11:I5000")

    ws.Columns("A").ColumnWidth = 18
    ws.Columns("B").ColumnWidth = 15
    ws.Columns("C").ColumnWidth = 30
    ws.Columns("D").ColumnWidth = 13
    ws.Columns("E").ColumnWidth = 10
    ws.Columns("F").ColumnWidth = 18
    ws.Columns("G").ColumnWidth = 10
    ws.Columns("H").ColumnWidth = 28
    ws.Columns("I").ColumnWidth = 20
    ws.Columns("J").ColumnWidth = 10
    ws.Columns("K").ColumnWidth = 18
    ws.Columns("L").ColumnWidth = 44
    ws.Columns("M").ColumnWidth = 34
    ws.Columns("N").ColumnWidth = 44

    On Error Resume Next
    ws.Activate
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.SplitRow = 10
        ActiveWindow.FreezePanes = True
        ActiveWindow.ScrollRow = 11
        ActiveWindow.ScrollColumn = 1
    End If
    ws.Range("A10:N10").AutoFilter
    ws.Range("B5").Select
    On Error GoTo ErrHandler

    Application.ScreenUpdating = prevUpdating
    If showDoneMsg Then
        MsgBox "The 'JQLAudit' sheet is ready!" & vbCrLf & vbCrLf & _
               "1. Click '1. Login (Masked)'" & vbCrLf & _
               "2. Enter your JQL query in B5" & vbCrLf & _
               "3. Click '2. Check Relevance (Run JQL)' to audit attached evidences against Zephyr test steps.", _
               vbInformation, "EvidenceFlow JQL Audit"
    End If
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = prevUpdating
    MsgBox "Error building JQLAudit sheet: " & Err.Description, vbCritical, "EvidenceFlow JQL Audit"
End Sub

Public Sub AppendJqlAuditRow( _
    ByVal IssueKey As String, _
    ByVal TestSummary As String, _
    ByVal ExecutionId As String, _
    ByVal TotalSteps As Long, _
    ByVal AttSource As String, _
    ByVal FileType As String, _
    ByVal FileName As String, _
    ByVal Verdict As String, _
    ByVal ScoreVal As Variant, _
    ByVal MatchedSteps As String, _
    ByVal Reason As String, _
    ByVal Gaps As String, _
    Optional ByVal ImprovementTip As String = "-" _
)
    On Error Resume Next
    Dim ws As Worksheet
    Dim nextRow As Long

    Set ws = EnsureJqlAuditSheet()
    If ws.Range("A10").Value = "" Then BuildJqlAuditSheetInternal False
    ' Auto-add Column N header on existing JQLAudit sheets without requiring rebuild
    If Trim$(CStr(ws.Range("N10").Value)) = "" Then
        ws.Range("N10").Value = "How to Improve Relevance (<70%)"
        ws.Range("N10").Interior.Color = RGB(217, 225, 242)
        ws.Range("N10").Font.Color = RGB(31, 56, 100)
        ws.Range("N10").Font.Bold = True
        ws.Columns("N").ColumnWidth = 44
        ApplyJqlBorders ws.Range("N10")
    End If

    nextRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + 1
    If nextRow < 11 Then nextRow = 11

    ws.Cells(nextRow, 1).Value = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    ws.Cells(nextRow, 2).Value = IssueKey
    ws.Cells(nextRow, 3).Value = TestSummary
    ws.Cells(nextRow, 4).Value = ExecutionId
    ws.Cells(nextRow, 5).Value = TotalSteps
    ws.Cells(nextRow, 6).Value = AttSource
    ws.Cells(nextRow, 7).Value = FileType
    ws.Cells(nextRow, 8).Value = FileName
    ws.Cells(nextRow, 9).Value = Verdict
    ws.Cells(nextRow, 10).Value = ScoreVal
    ws.Cells(nextRow, 11).Value = MatchedSteps
    ws.Cells(nextRow, 12).Value = Reason
    ws.Cells(nextRow, 13).Value = Gaps
    ws.Cells(nextRow, 14).Value = IIf(Trim$(ImprovementTip) = "", "-", ImprovementTip)

    If Trim$(ImprovementTip) <> "" And Trim$(ImprovementTip) <> "-" Then
        ws.Cells(nextRow, 14).Interior.Color = RGB(255, 251, 235)
    End If

    ws.Range(ws.Cells(nextRow, 1), ws.Cells(nextRow, 14)).WrapText = True
    ws.Range(ws.Cells(nextRow, 1), ws.Cells(nextRow, 14)).VerticalAlignment = xlTop
    ApplyJqlBorders ws.Range(ws.Cells(nextRow, 1), ws.Cells(nextRow, 14))
    ws.Rows(nextRow).EntireRow.AutoFit
    If ws.Rows(nextRow).RowHeight < 22 Then ws.Rows(nextRow).RowHeight = 22
End Sub

Private Function EnsureJqlAuditSheet() As Worksheet
    On Error Resume Next
    Set EnsureJqlAuditSheet = ThisWorkbook.Worksheets(SHEET_JQL_AUDIT)
    On Error GoTo 0
    If EnsureJqlAuditSheet Is Nothing Then
        Set EnsureJqlAuditSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        EnsureJqlAuditSheet.Name = SHEET_JQL_AUDIT
    End If
End Function

Private Sub ApplyJqlBorders(ByVal rng As Range)
    With rng.Borders
        .LineStyle = xlContinuous
        .Color = RGB(180, 194, 214)
        .Weight = xlThin
    End With
End Sub

Private Sub AddJqlVerdictFormatting(ByVal rng As Range)
    On Error Resume Next
    rng.FormatConditions.Delete
    AddJqlHighlight rng, "RELEVANT", RGB(220, 252, 231), RGB(22, 101, 52)
    AddJqlHighlight rng, "PARTIALLY RELEVANT", RGB(254, 243, 199), RGB(146, 64, 14)
    AddJqlHighlight rng, "NOT RELEVANT", RGB(254, 226, 226), RGB(153, 27, 27)
    AddJqlHighlight rng, "NO EVIDENCE", RGB(254, 226, 226), RGB(153, 27, 27)
    AddJqlHighlight rng, "UNSUPPORTED", RGB(226, 232, 240), RGB(71, 85, 105)
    AddJqlHighlight rng, "SKIPPED", RGB(226, 232, 240), RGB(71, 85, 105)
    AddJqlHighlight rng, "DOWNLOAD ERROR", RGB(254, 215, 170), RGB(154, 52, 18)
    AddJqlHighlight rng, "AI ERROR", RGB(226, 232, 240), RGB(71, 85, 105)
    AddJqlHighlight rng, "BLOCKED", RGB(226, 232, 240), RGB(71, 85, 105)
End Sub

Private Sub AddJqlHighlight(ByVal rng As Range, ByVal txt As String, ByVal bg As Long, ByVal fg As Long)
    Dim fc As FormatCondition
    Set fc = rng.FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""" & txt & """")
    fc.Interior.Color = bg
    fc.Font.Color = fg
    fc.Font.Bold = True
End Sub

Private Sub AddJqlBtn( _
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
