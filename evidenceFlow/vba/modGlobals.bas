Attribute VB_Name = "modGlobals"
Option Explicit

' =============================================================================
' modGlobals - Shared Constants, Session State & Safe Late-Bound Form Launcher
' =============================================================================

' Worksheet Names
Public Const SHEET_START As String = "Start"
Public Const SHEET_CONFIG As String = "Config"
Public Const SHEET_UPLOAD As String = "EvidenceUpload"
Public Const SHEET_CREATOR As String = "EvidenceCreator"
Public Const SHEET_MANUAL As String = "ManualExecution"
Public Const SHEET_AI As String = "AIAnalysis"
Public Const SHEET_JQL_AUDIT As String = "JQLAudit"
Public Const SHEET_GUIDE As String = "HowToUse"

' JQL/ZQL Audit Runtime Control & Smart Jira API Pacing
Public gJqlAuditCancelRequested As Boolean
Private gLastJiraApiTick As Double
' Bulk Uploader Credentials & Root Folder (RAM only)
Public sUsernameInput As String
Public sPasswordInput As String
Public bCredentialsSubmitted As Boolean
Public sRootFolderPath As String

' Active Evidence Creator Session Globals
Public gEvidenceSessionActive As Boolean
Public gEvidenceWordApp As Object
Public gEvidenceWordDoc As Object
Public gEvidenceRootFolder As String
Public gEvidenceIssueKey As String
Public gEvidenceIssueFolder As String
Public gEvidenceDocumentPath As String
Public gEvidenceScreenshotCount As Long

' Active Manual Test Execution Session Globals
Public gManualExecutionActive As Boolean
Public gManualClipboardMonitoring As Boolean
Public gManualJiraUrl As String
Public gManualUsername As String
Public gManualPassword As String
Public gManualIssueKey As String
Public gManualIssueId As String
Public gManualExecutionId As String
Public gManualScreenshotCount As Long
Public gManualSessionFolder As String

' -----------------------------------------------------------------------------
' Read Jira Base URL from Config!B1 (trimmed, no trailing slash)
' -----------------------------------------------------------------------------
Public Function GetConfiguredJiraUrl() As String
    On Error GoTo ErrHandler
    Dim rawUrl As String
    rawUrl = Trim$(CStr(ThisWorkbook.Worksheets(SHEET_CONFIG).Range("B1").Value))
    Do While Len(rawUrl) > 0 And Right$(rawUrl, 1) = "/"
        rawUrl = Left$(rawUrl, Len(rawUrl) - 1)
    Loop
    GetConfiguredJiraUrl = rawUrl
    Exit Function
ErrHandler:
    GetConfiguredJiraUrl = ""
End Function

' -----------------------------------------------------------------------------
' Read Max File Size (MB) from Config!B2 (defaults to 2 MB)
' -----------------------------------------------------------------------------
Public Function GetConfiguredMaxFileMb() As Double
    On Error GoTo ErrHandler
    Dim v As Variant
    v = ThisWorkbook.Worksheets(SHEET_CONFIG).Range("B2").Value
    If IsNumeric(v) And CDbl(v) > 0 Then
        GetConfiguredMaxFileMb = CDbl(v)
    Else
        GetConfiguredMaxFileMb = 2#
    End If
    Exit Function
ErrHandler:
    GetConfiguredMaxFileMb = 2#
End Function

' -----------------------------------------------------------------------------
' Safely launch a UserForm by name (late-bound so .bas-only imports compile!)
' Returns True if the UserForm existed and was shown; False if not installed.
' -----------------------------------------------------------------------------
Public Function TryShowUserForm(ByVal formName As String, Optional ByVal isModeless As Boolean = False) As Boolean
    On Error GoTo NotInstalled
    Dim uf As Object
    Set uf = VBA.UserForms.Add(formName)
    If isModeless Then
        uf.Show vbModeless
    Else
        uf.Show vbModal
    End If
    TryShowUserForm = True
    Exit Function
NotInstalled:
    Err.Clear
    TryShowUserForm = False
End Function

' -----------------------------------------------------------------------------
' Read API Pacing (Seconds) from Config!B4 (defaults to 1.0 sec)
' -----------------------------------------------------------------------------
Public Function GetConfiguredApiPacing() As Double
    On Error GoTo ErrHandler
    Dim v As Variant
    v = ThisWorkbook.Worksheets(SHEET_CONFIG).Range("B4").Value
    If IsNumeric(v) And CDbl(v) >= 0 Then
        GetConfiguredApiPacing = CDbl(v)
    Else
        GetConfiguredApiPacing = 1#
    End If
    Exit Function
ErrHandler:
    GetConfiguredApiPacing = 1#
End Function

' -----------------------------------------------------------------------------
' Smart Jira/Zephyr API Pacer: waits ONLY the remaining gap since last Jira call
' (If AI took 3s, next Jira call runs immediately with 0 wait; prevents 429s!)
' -----------------------------------------------------------------------------
Public Sub PaceJiraApiCall()
    Dim minGap As Double
    Dim elapsed As Double
    Dim targetTick As Double

    minGap = GetConfiguredApiPacing()
    If minGap <= 0 Then Exit Sub

    If gLastJiraApiTick > 0 Then
        elapsed = Timer - gLastJiraApiTick
        If elapsed < 0 Then elapsed = minGap ' Midnight rollover
        If elapsed < minGap Then
            targetTick = Timer + (minGap - elapsed)
            Do While Timer < targetTick
                If gJqlAuditCancelRequested Then Exit Do
                DoEvents
            Loop
        End If
    End If
    gLastJiraApiTick = Timer
End Sub

' -----------------------------------------------------------------------------
' Cancelable Countdown Pause (updates StatusBar & JQLAudit!G6 live every second)
' Returns False if user clicked "Stop Audit" during the wait.
' -----------------------------------------------------------------------------
Public Function PauseWithCancelCheck(ByVal Seconds As Long, ByVal ReasonPrefix As String) As Boolean
    Dim endTime As Date
    Dim remSec As Long
    Dim lastShown As Long
    Dim msg As String

    PauseWithCancelCheck = True
    If Seconds <= 0 Then Exit Function

    endTime = DateAdd("s", Seconds, Now)
    lastShown = -1
    Do While Now < endTime
        If gJqlAuditCancelRequested Then
            PauseWithCancelCheck = False
            Exit Function
        End If
        remSec = DateDiff("s", Now, endTime)
        If remSec < 0 Then remSec = 0
        If remSec <> lastShown Then
            lastShown = remSec
            msg = ReasonPrefix & " (" & remSec & "s left - click 'Stop Audit' to cancel)"
            Application.StatusBar = msg
            On Error Resume Next
            ThisWorkbook.Worksheets(SHEET_JQL_AUDIT).Range("G6").Value = msg
            On Error GoTo 0
        End If
        DoEvents
    Loop
End Function

' -----------------------------------------------------------------------------
' Read HTTP Retry-After header safely (clamped 5..60s) with progressive fallback
' -----------------------------------------------------------------------------
Public Function ReadRetryAfterSeconds(ByVal HttpObj As Object, ByVal AttemptNum As Long) As Long
    Dim hdr As String
    Dim parsed As Long

    On Error Resume Next
    hdr = Trim$(HttpObj.getResponseHeader("Retry-After"))
    On Error GoTo 0

    If hdr <> "" And IsNumeric(hdr) Then
        parsed = CLng(Val(hdr))
        If parsed < 5 Then parsed = 5
        If parsed > 60 Then parsed = 60
        ReadRetryAfterSeconds = parsed
        Exit Function
    End If

    ReadRetryAfterSeconds = AttemptNum * 15
    If ReadRetryAfterSeconds > 45 Then ReadRetryAfterSeconds = 45
End Function
