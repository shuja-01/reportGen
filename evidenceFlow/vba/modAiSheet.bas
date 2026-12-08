Attribute VB_Name = "modAiSheet"
Option Explicit

' =============================================================================
' modAiSheet - Builds & Updates the "AIAnalysis" Relevance Dashboard Sheet
' Run `CreateAiAnalysisSheet` via Alt+F8 anytime to add ONLY the AIAnalysis
' tab without modifying your existing Config or EvidenceUpload data.
' =============================================================================

Public Sub CreateAiAnalysisSheet()
    BuildAiAnalysisSheetInternal True
End Sub

Public Sub EF_OpenAiAnalysisSheet()
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_AI)
    If ws Is Nothing Then
        BuildAiAnalysisSheetInternal False
        Set ws = ThisWorkbook.Worksheets(SHEET_AI)
    End If
    If ws Is Nothing Then Exit Sub
    ws.Activate
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.ScrollRow = 6
        ActiveWindow.ScrollColumn = 1
    End If
    ws.Range("A6").Select
End Sub

Public Sub ClearAiAnalysisRows()
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_AI)
    If ws Is Nothing Then Exit Sub
    If MsgBox("Clear all AI analysis rows on 'AIAnalysis'?", vbYesNo + vbQuestion, "EvidenceFlow AI") = vbYes Then
        ws.Range("A6:K10000").ClearContents
        ws.Activate
        If Not ActiveWindow Is Nothing Then
            ActiveWindow.ScrollRow = 6
            ActiveWindow.ScrollColumn = 1
        End If
        ws.Range("A6").Select
    End If
End Sub

Public Sub BuildAiAnalysisSheetInternal(ByVal showDoneMsg As Boolean)
    On Error GoTo ErrHandler
    Dim prevUpdating As Boolean
    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False

    Dim ws As Worksheet
    Dim shp As Shape

    Set ws = EnsureAiSheet()
    For Each shp In ws.Shapes: shp.Delete: Next shp
    ws.Cells.Clear

    ' Row 1: Title Banner
    ws.Range("A1:K1").Merge
    ws.Range("A1").Value = "AI EVIDENCE RELEVANCE ANALYSIS - SCREENSHOTS, WORD, TEXT, PDF & EXCEL"
    With ws.Range("A1:K1")
        .Interior.Color = RGB(31, 56, 100)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .Font.Size = 13
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With
    ws.Rows(1).RowHeight = 30

    ' Row 2: Live KPI Summary Strip
    ws.Range("A2").Value = "Total Analyzed:"
    ws.Range("B2").Formula = "=COUNTA(F6:F10000)"
    ws.Range("C2").Value = "Relevant:"
    ws.Range("D2").Formula = "=COUNTIF(G6:G10000,""RELEVANT"")"
    ws.Range("E2").Value = "Partial:"
    ws.Range("F2").Formula = "=COUNTIF(G6:G10000,""PARTIALLY RELEVANT"")"
    ws.Range("G2").Value = "Not Relevant:"
    ws.Range("H2").Formula = "=COUNTIF(G6:G10000,""NOT RELEVANT"")"
    ws.Range("I2").Value = "% Relevant:"
    ws.Range("J2").Formula = "=IF(B2>0,ROUND((D2/B2)*100,1)&""%"",""0%"")"
    ws.Range("K2").Formula = "=""Avg Score: ""&IF(COUNT(H6:H10000)>0,ROUND(AVERAGE(H6:H10000),1)&""%"",""-"")"
    ws.Range("A2:K2").Font.Bold = True
    ws.Range("A2:K2").Interior.Color = RGB(238, 243, 251)
    ws.Rows(2).RowHeight = 22
    ApplyAiBorders ws.Range("A2:K2")

    ' Row 3: Action Buttons Strip
    ws.Rows(3).RowHeight = 34
    AddAiBtn ws, "btnAiBatch", "1. Batch AI Review (Upload Sheet)", "RunBatchAiReviewOnUploadSheet", 10, ws.Range("A3").Top + 4, 215, 26, RGB(22, 128, 60)
    AddAiBtn ws, "btnAiManual", "2. Review Last Manual", "ReviewManualSessionScreenshots", 234, ws.Range("A3").Top + 4, 160, 26, RGB(15, 118, 110)
    AddAiBtn ws, "btnAiTest", "Test AI", "TestAiConnection", 403, ws.Range("A3").Top + 4, 80, 26, RGB(71, 85, 105)
    AddAiBtn ws, "btnAiExport", "Export Report (HTML/Word)", "ExportAiAnalysisSignOffReport", 492, ws.Range("A3").Top + 4, 175, 26, RGB(3, 105, 161)
    AddAiBtn ws, "btnAiEmail", "Draft Email", "DraftAiAnalysisEmail", 676, ws.Range("A3").Top + 4, 100, 26, RGB(126, 34, 206)
    AddAiBtn ws, "btnAiClear", "Clear Table", "ClearAiAnalysisRows", 785, ws.Range("A3").Top + 4, 92, 26, RGB(185, 28, 28)
    AddAiBtn ws, "btnAiStart", "Back to Start ->", "EF_GoToStartSheet", 886, ws.Range("A3").Top + 4, 115, 26, RGB(79, 70, 229)
    PlaceToggleButtonOnSheet ws, 1010, ws.Range("A3").Top + 4, 118, 26
    SyncAiToggleButtons

    ' Row 5: Analysis Table Headers
    ws.Range("A5:K5").Value = Array( _
        "Timestamp", "Source Mode & Type", "Jira Issue Key", "Test Case Summary", _
        "Total Steps", "Evidence File", "Relevance Verdict", "Score (%)", _
        "Matched Step(s)", "AI Analysis / Reason", "Missing / Gaps" _
    )
    With ws.Range("A5:K5")
        .Interior.Color = RGB(217, 225, 242)
        .Font.Color = RGB(31, 56, 100)
        .Font.Bold = True
        .VerticalAlignment = xlCenter
    End With
    ApplyAiBorders ws.Range("A5:K5")
    ws.Rows(5).RowHeight = 24

    AddAiVerdictFormatting ws.Range("G6:G5000")

    ws.Columns("A").ColumnWidth = 19
    ws.Columns("B").ColumnWidth = 16
    ws.Columns("C").ColumnWidth = 15
    ws.Columns("D").ColumnWidth = 34
    ws.Columns("E").ColumnWidth = 11
    ws.Columns("F").ColumnWidth = 30
    ws.Columns("G").ColumnWidth = 20
    ws.Columns("H").ColumnWidth = 11
    ws.Columns("I").ColumnWidth = 20
    ws.Columns("J").ColumnWidth = 48
    ws.Columns("K").ColumnWidth = 38

    On Error Resume Next
    ws.Activate
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.SplitRow = 5
        ActiveWindow.FreezePanes = True
        ActiveWindow.ScrollRow = 6
        ActiveWindow.ScrollColumn = 1
    End If
    ws.Range("A5:K5").AutoFilter
    ws.Range("A6").Select
    On Error GoTo ErrHandler

    Application.ScreenUpdating = prevUpdating
    If showDoneMsg Then
        MsgBox "The 'AIAnalysis' sheet is ready!" & vbCrLf & _
               "Admin: set ADMIN_AI_BASE_URL, ADMIN_AI_MODEL & ADMIN_AI_API_KEY inside modAiConfig (Alt+F11), click 'Test AI Connection', then lock VBA project before sharing.", _
               vbInformation, "EvidenceFlow AI"
    End If
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = prevUpdating
    MsgBox "Error building AIAnalysis sheet: " & Err.Description, vbCritical, "EvidenceFlow AI"
End Sub

Public Sub AppendAiAnalysisRow( _
    ByVal SourceMode As String, _
    ByVal IssueKey As String, _
    ByVal TestSummary As String, _
    ByVal TotalSteps As Long, _
    ByVal FileName As String, _
    ByVal Verdict As String, _
    ByVal Score As Long, _
    ByVal MatchedSteps As String, _
    ByVal Reason As String, _
    ByVal Gaps As String _
)
    On Error Resume Next
    Dim ws As Worksheet
    Dim nextRow As Long

    Set ws = EnsureAiSheet()
    If ws.Range("A5").Value = "" Then BuildAiAnalysisSheetInternal False

    nextRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + 1
    If nextRow < 6 Then nextRow = 6

    ws.Cells(nextRow, 1).Value = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    ws.Cells(nextRow, 2).Value = SourceMode
    ws.Cells(nextRow, 3).Value = IssueKey
    ws.Cells(nextRow, 4).Value = TestSummary
    ws.Cells(nextRow, 5).Value = TotalSteps
    ws.Cells(nextRow, 6).Value = FileName
    ws.Cells(nextRow, 7).Value = Verdict
    ws.Cells(nextRow, 8).Value = Score
    ws.Cells(nextRow, 9).Value = MatchedSteps
    ws.Cells(nextRow, 10).Value = Reason
    ws.Cells(nextRow, 11).Value = Gaps

    ws.Range(ws.Cells(nextRow, 1), ws.Cells(nextRow, 11)).WrapText = True
    ws.Range(ws.Cells(nextRow, 1), ws.Cells(nextRow, 11)).VerticalAlignment = xlTop
    ApplyAiBorders ws.Range(ws.Cells(nextRow, 1), ws.Cells(nextRow, 11))
    ws.Rows(nextRow).EntireRow.AutoFit
    If ws.Rows(nextRow).RowHeight < 22 Then ws.Rows(nextRow).RowHeight = 22
End Sub

Private Function EnsureAiSheet() As Worksheet
    On Error Resume Next
    Set EnsureAiSheet = ThisWorkbook.Worksheets(SHEET_AI)
    On Error GoTo 0
    If EnsureAiSheet Is Nothing Then
        Set EnsureAiSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        EnsureAiSheet.Name = SHEET_AI
    End If
End Function

Private Sub ApplyAiBorders(ByVal rng As Range)
    With rng.Borders
        .LineStyle = xlContinuous
        .Color = RGB(180, 194, 214)
        .Weight = xlThin
    End With
End Sub

Private Sub AddAiVerdictFormatting(ByVal rng As Range)
    On Error Resume Next
    rng.FormatConditions.Delete
    AddAiHighlight rng, "RELEVANT", RGB(220, 252, 231), RGB(22, 101, 52)
    AddAiHighlight rng, "PARTIALLY RELEVANT", RGB(254, 243, 199), RGB(146, 64, 14)
    AddAiHighlight rng, "NOT RELEVANT", RGB(254, 226, 226), RGB(153, 27, 27)
    AddAiHighlight rng, "AI ERROR", RGB(226, 232, 240), RGB(71, 85, 105)
    AddAiHighlight rng, "BLOCKED", RGB(226, 232, 240), RGB(71, 85, 105)
End Sub

Private Sub AddAiHighlight(ByVal rng As Range, ByVal txt As String, ByVal bg As Long, ByVal fg As Long)
    Dim fc As FormatCondition
    Set fc = rng.FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""" & txt & """")
    fc.Interior.Color = bg
    fc.Font.Color = fg
    fc.Font.Bold = True
End Sub

Private Sub AddAiBtn( _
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
