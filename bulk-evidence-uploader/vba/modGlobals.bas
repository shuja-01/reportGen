Attribute VB_Name = "modGlobals"
Option Explicit

' =============================================================================
' modGlobals - Shared Constants, RAM-Only Session State & Utility Helpers
' =============================================================================

' Worksheet Names
Public Const SHEET_GUIDE As String = "HowToUse"
Public Const SHEET_CONFIG As String = "Config"
Public Const SHEET_UPLOAD As String = "EvidenceUpload"
Public Const SHEET_UNMATCHED As String = "UnmatchedFiles"
Public Const SHEET_LOG As String = "RunLog"

' Config Sheet Cell Coordinates
Public Const CFG_JIRA_URL As String = "B4"
Public Const CFG_AUTH_TYPE As String = "B5"          ' "Basic" or "Bearer"
Public Const CFG_JQL As String = "B6"
Public Const CFG_EVIDENCE_FOLDER As String = "B7"
Public Const CFG_INCLUDE_SUBFOLDERS As String = "B8" ' "Yes" or "No"
Public Const CFG_CYCLE_FILTER As String = "B9"       ' Optional Zephyr Cycle Name filter
Public Const CFG_MAX_FILE_MB As String = "B10"       ' Default 2 MB
Public Const CFG_PACE_SECONDS As String = "B11"      ' Default 1 sec between API calls
Public Const CFG_CHECKPOINT_EVERY As String = "B12"  ' Default 25 rows auto-save
Public Const CFG_DEFAULT_RESULT As String = "B13"    ' Optional default PASS/FAIL/NO CHANGE

' EvidenceUpload Sheet Columns (Row 4 = Header, Data starts Row 5)
Public Const DATA_START_ROW As Long = 5
Public Const COL_ISSUE_KEY As Long = 1       ' A: Jira Issue Key (e.g. TMRW-37373)
Public Const COL_ISSUE_ID As Long = 2        ' B: Numeric Jira Issue ID (cached from JQL)
Public Const COL_SUMMARY As Long = 3         ' C: Test Case Summary
Public Const COL_EXEC_ID As Long = 4         ' D: Zephyr Execution ID
Public Const COL_FILE_COUNT As Long = 5      ' E: Matched Evidence Count
Public Const COL_FILE_PATHS As Long = 6      ' F: Matched Evidence Full File Path(s) (sep: | )
Public Const COL_EXEC_RESULT As Long = 7     ' G: Optional Result (PASS/FAIL/WIP/BLOCKED/NO CHANGE)
Public Const COL_EXEC_COMMENT As Long = 8    ' H: Optional Execution Comment
Public Const COL_STATUS As Long = 9          ' I: Processing Status (MATCHED/MISSING/READY/SUCCESS/FAILED)
Public Const COL_MESSAGE As Long = 10        ' J: Detailed Run Message / Timestamp

Public Const FILE_PATH_DELIMITER As String = " | "

' RAM-Only Session State (Never written to worksheet cells)
Public gUsername As String
Public gSecret As String                     ' Password or Personal Access Token (PAT)
Public gAuthType As String                   ' "Basic" or "Bearer"
Public gDisplayName As String
Public gLoggedIn As Boolean
Public gLoginSubmitted As Boolean
Public gStopRequested As Boolean

' -----------------------------------------------------------------------------
' Read a trimmed string value from the Config worksheet
' -----------------------------------------------------------------------------
Public Function GetConfigValue(ByVal cellAddress As String, Optional ByVal defaultVal As String = "") As String
    On Error GoTo ErrHandler
    Dim ws As Worksheet
    Dim rawVal As String
    Set ws = ThisWorkbook.Worksheets(SHEET_CONFIG)
    rawVal = Trim$(CStr(ws.Range(cellAddress).Value))
    If rawVal = "" Then
        GetConfigValue = defaultVal
    Else
        GetConfigValue = rawVal
    End If
    Exit Function
ErrHandler:
    GetConfigValue = defaultVal
End Function

Public Function GetConfigNumber(ByVal cellAddress As String, ByVal defaultVal As Double) As Double
    Dim rawVal As String
    rawVal = GetConfigValue(cellAddress, "")
    If IsNumeric(rawVal) Then
        GetConfigNumber = CDbl(rawVal)
    Else
        GetConfigNumber = defaultVal
    End If
End Function

Public Function GetJiraBaseUrl() As String
    Dim u As String
    u = GetConfigValue(CFG_JIRA_URL, "")
    Do While Len(u) > 0 And Right$(u, 1) = "/"
        u = Left$(u, Len(u) - 1)
    Loop
    GetJiraBaseUrl = u
End Function

' -----------------------------------------------------------------------------
' Non-blocking pause that keeps Excel responsive for status bar & Stop button
' -----------------------------------------------------------------------------
Public Sub PauseSeconds(ByVal secondsCount As Double)
    If secondsCount <= 0 Then Exit Sub
    Dim endTick As Double
    endTick = Timer + secondsCount
    Do While Timer < endTick
        DoEvents
        If gStopRequested Then Exit Sub
        ' Handle midnight Timer rollover cleanly
        If Timer < endTick - 80000 Then Exit Do
    Loop
End Sub

' -----------------------------------------------------------------------------
' Append timestamped entry to RunLog sheet (caps at 5,000 rows)
' -----------------------------------------------------------------------------
Public Sub WriteRunLog(ByVal stage As String, ByVal level As String, ByVal detail As String)
    On Error Resume Next
    Dim ws As Worksheet
    Dim nextRow As Long
    Set ws = ThisWorkbook.Worksheets(SHEET_LOG)
    If ws Is Nothing Then Exit Sub

    nextRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If nextRow < 2 Then nextRow = 2
    If nextRow > 5000 Then
        ws.Range("A2:D1001").Delete Shift:=xlUp
        nextRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    End If

    ws.Cells(nextRow, 1).Value = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    ws.Cells(nextRow, 2).Value = stage
    ws.Cells(nextRow, 3).Value = UCase$(level)
    ws.Cells(nextRow, 4).Value = Left$(detail, 3000)
End Sub

' -----------------------------------------------------------------------------
' Periodic workbook checkpoint save so long 1,000-row runs never lose progress
' -----------------------------------------------------------------------------
Public Sub CheckpointSave(ByVal processedCount As Long)
    On Error Resume Next
    Dim everyN As Long
    everyN = CLng(GetConfigNumber(CFG_CHECKPOINT_EVERY, 25))
    If everyN <= 0 Then Exit Sub
    If processedCount > 0 And (processedCount Mod everyN = 0) Then
        Application.StatusBar = "Checkpoint saving workbook at row " & processedCount & "..."
        DoEvents
        ThisWorkbook.Save
    End If
End Sub

' -----------------------------------------------------------------------------
' Request graceful stop during long loops
' -----------------------------------------------------------------------------
Public Sub RequestStopRun()
    gStopRequested = True
    Application.StatusBar = "Stop requested - finishing current item..."
    WriteRunLog "CONTROL", "WARN", "User requested graceful stop."
End Sub
