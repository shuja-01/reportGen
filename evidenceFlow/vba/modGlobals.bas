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
