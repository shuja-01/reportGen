Attribute VB_Name = "modSheetActions"
Option Explicit

' =============================================================================
' modSheetActions - Direct Worksheet Button Handlers (Pure .bas Fallback Mode)
' Ensures 100% of Evidence Creator, Manual Execution & Bulk Uploader features
' work straight from Excel sheets even when UserForms are not imported!
' =============================================================================

' --- Folder Picker Helper ---
Public Function PickFolderDialog(ByVal dialogTitle As String, Optional ByVal initialPath As String = "") As String
    On Error GoTo ErrHandler
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    With fd
        .Title = dialogTitle
        .AllowMultiSelect = False
        If Trim$(initialPath) <> "" Then
            If Right$(Trim$(initialPath), 1) <> "\" Then
                .InitialFileName = Trim$(initialPath) & "\"
            Else
                .InitialFileName = Trim$(initialPath)
            End If
        End If
        If .Show = -1 Then PickFolderDialog = .SelectedItems(1)
    End With
    Exit Function
ErrHandler:
    PickFolderDialog = ""
End Function

' --- EvidenceCreator Sheet Actions ---
Public Sub Sheet_BrowseCreatorFolder()
    Dim ws As Worksheet
    Dim chosen As String
    Set ws = ThisWorkbook.Worksheets(SHEET_CREATOR)
    chosen = PickFolderDialog("Select Root Evidence Folder", CStr(ws.Range("B4").Value))
    If chosen <> "" Then
        ws.Range("B4").Value = chosen
        ws.Range("B8").Value = "Root folder selected: " & chosen
    End If
End Sub

Public Sub Sheet_StartEvidenceSession()
    Dim ws As Worksheet
    Dim hk As String
    Dim warnF10 As String
    Set ws = ThisWorkbook.Worksheets(SHEET_CREATOR)
    If StartEvidenceSession(CStr(ws.Range("B4").Value), CStr(ws.Range("B5").Value)) Then
        ' Pause timer while confirmation MsgBox is open, then start cleanly after OK
        StopGlobalHotkeyMonitor
        hk = GetConfiguredHotkeyName()
        If hk = "F10" Then warnF10 = vbCrLf & "Tip: F10 activates Excel/Chrome Menu Bar; F8, F9, or INSERT is recommended in Config!B5."
        ws.Range("B7").Value = 0
        ws.Range("B8").Value = "ACTIVE - Press [" & hk & "] anywhere to capture & add! (" & gEvidenceDocumentPath & ")"
        MsgBox "Evidence session started!" & vbCrLf & vbCrLf & _
               "1-Key Quick Capture is ACTIVE: press [" & hk & "] anywhere (Chrome, App, Desktop) to capture & auto-add!" & warnF10 & vbCrLf & vbCrLf & _
               "File: " & gEvidenceDocumentPath, vbInformation, "Evidence Creator"
        StartGlobalHotkeyMonitor
    End If
End Sub

Public Sub Sheet_AddScreenshot()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_CREATOR)
    If AddScreenshotToSession(CStr(ws.Range("B6").Value)) Then
        ws.Range("B6").Value = ""
        ws.Range("B7").Value = gEvidenceScreenshotCount
        ws.Range("B8").Value = "Added screenshot #" & gEvidenceScreenshotCount & " at " & Format$(Now, "hh:nn:ss")
    End If
End Sub

Public Sub Sheet_StopEvidenceSession()
    Dim ws As Worksheet
    Dim docPath As String
    Dim shotCount As Long
    Set ws = ThisWorkbook.Worksheets(SHEET_CREATOR)
    docPath = gEvidenceDocumentPath
    shotCount = gEvidenceScreenshotCount
    If StopEvidenceSession() Then
        ws.Range("B8").Value = "COMPLETED (" & shotCount & " screenshots) - " & docPath
        MsgBox "Evidence session saved & closed!" & vbCrLf & "Screenshots: " & shotCount & vbCrLf & "Document: " & docPath, vbInformation, "Evidence Creator"
    End If
End Sub

' --- ManualExecution Sheet Actions ---
Public Sub Sheet_ManualLogin()
    Dim ws As Worksheet
    Dim outU As String
    Dim outP As String
    Set ws = ThisWorkbook.Worksheets(SHEET_MANUAL)
    gManualJiraUrl = GetConfiguredJiraUrl()
    If gManualJiraUrl = "" Then
        MsgBox "Enter Jira Base URL in Config!B1 first.", vbExclamation, "EvidenceFlow"
        Exit Sub
    End If
    If ShowWindowsMaskedPrompt("EvidenceFlow - Manual Execution Login", "Jira URL: " & gManualJiraUrl & vbCrLf & "Enter Jira Username and Password (masked, RAM only).", outU, outP) Then
        gManualUsername = Trim$(outU)
        gManualPassword = outP
        ws.Range("B4").Value = "Logged in (RAM only): " & gManualUsername
    End If
End Sub

Public Sub Sheet_FetchManualExecutionId()
    Dim ws As Worksheet
    Dim issueKey As String
    Dim issueId As String
    Dim execId As String

    Set ws = ThisWorkbook.Worksheets(SHEET_MANUAL)
    gManualJiraUrl = GetConfiguredJiraUrl()
    If gManualJiraUrl = "" Then
        MsgBox "Jira Base URL missing in Config!B1.", vbExclamation, "EvidenceFlow"
        Exit Sub
    End If
    If Trim$(gManualUsername) = "" Or Trim$(gManualPassword) = "" Then
        Sheet_ManualLogin
        If Trim$(gManualUsername) = "" Or Trim$(gManualPassword) = "" Then Exit Sub
    End If

    issueKey = UCase$(Trim$(CStr(ws.Range("B5").Value)))
    If issueKey = "" Or InStr(1, issueKey, "-") = 0 Then
        MsgBox "Enter a valid Jira Issue Key in B5 (e.g. TMRW-12345).", vbExclamation, "EvidenceFlow"
        Exit Sub
    End If

    ws.Range("B10").Value = "Fetching Jira Issue ID..."
    DoEvents
    issueId = GetManualIssueId(gManualJiraUrl, gManualUsername, gManualPassword, issueKey)
    If issueId = "" Or issueId = "RATE_LIMIT" Then
        ws.Range("B10").Value = "Issue lookup failed (" & issueId & ")"
        MsgBox "Could not retrieve Jira Issue ID for " & issueKey, vbCritical, "EvidenceFlow"
        Exit Sub
    End If

    ws.Range("B10").Value = "Fetching Zephyr Execution ID..."
    DoEvents
    execId = GetManualExecutionId(gManualJiraUrl, gManualUsername, gManualPassword, issueId)
    If execId = "" Or execId = "RATE_LIMIT" Then
        ws.Range("B10").Value = "Execution ID lookup failed (" & execId & ")"
        MsgBox "Could not retrieve Zephyr Execution ID for " & issueKey, vbCritical, "EvidenceFlow"
        Exit Sub
    End If

    gManualIssueKey = issueKey
    gManualIssueId = issueId
    gManualExecutionId = execId
    ws.Range("B6").Value = execId
    ws.Range("B10").Value = "Execution ID retrieved: " & execId
    MsgBox "Execution ID retrieved: " & execId, vbInformation, "EvidenceFlow"
End Sub

Public Sub Sheet_StartManualExecution()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_MANUAL)
    gManualJiraUrl = GetConfiguredJiraUrl()
    If Trim$(gManualUsername) = "" Or Trim$(gManualPassword) = "" Then
        Sheet_ManualLogin
        If Trim$(gManualUsername) = "" Or Trim$(gManualPassword) = "" Then Exit Sub
    End If
    gManualIssueKey = UCase$(Trim$(CStr(ws.Range("B5").Value)))
    gManualExecutionId = Trim$(CStr(ws.Range("B6").Value))

    If StartManualExecutionSession() Then
        Dim hk As String
        Dim warnF10 As String
        StopGlobalHotkeyMonitor
        hk = GetConfiguredHotkeyName()
        If hk = "F10" Then warnF10 = vbCrLf & "Tip: F10 activates Excel/Chrome Menu Bar; F8, F9, or INSERT is recommended in Config!B5."
        ws.Range("B9").Value = 0
        ws.Range("B10").Value = "ACTIVE - Press [" & hk & "] anywhere to capture & upload! (Exec " & gManualExecutionId & ")"
        MsgBox "Manual execution session started!" & vbCrLf & vbCrLf & _
               "1-Key Quick Capture is ACTIVE: press [" & hk & "] anywhere (Chrome, App, Desktop) to snap & auto-upload live to Zephyr!" & warnF10 & vbCrLf & _
               "(Or use Win+Shift+S + '4. Upload Clipboard Now' for cropped screenshots.)", vbInformation, "EvidenceFlow"
        StartGlobalHotkeyMonitor
    End If
End Sub

Public Sub Sheet_UploadClipboardNow()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_MANUAL)
    If CaptureAndUploadManualScreenshot(CStr(ws.Range("B7").Value)) Then
        ws.Range("B7").Value = ""
        ws.Range("B9").Value = gManualScreenshotCount
        ws.Range("B10").Value = "Uploaded screenshot #" & gManualScreenshotCount & " at " & Format$(Now, "hh:nn:ss")
    End If
End Sub

Public Sub Sheet_StopManualExecution()
    Dim ws As Worksheet
    Dim commentVal As String
    Dim statusChoice As VbMsgBoxResult
    Dim wordChoice As VbMsgBoxResult
    Dim outDir As String
    Dim docPath As String

    Set ws = ThisWorkbook.Worksheets(SHEET_MANUAL)
    If Not gManualExecutionActive Then
        MsgBox "No active manual execution session.", vbExclamation, "EvidenceFlow"
        Exit Sub
    End If

    commentVal = Trim$(CStr(ws.Range("B8").Value))
    statusChoice = MsgBox("Update Zephyr execution status?" & vbCrLf & vbCrLf & _
                          "YES    = Mark PASS" & vbCrLf & _
                          "NO     = Mark FAIL" & vbCrLf & _
                          "CANCEL = Leave status unchanged", vbYesNoCancel + vbQuestion, "EvidenceFlow")
    If statusChoice = vbYes Then
        UpdateManualExecutionStatus 1, commentVal
    ElseIf statusChoice = vbNo Then
        UpdateManualExecutionStatus 2, commentVal
    End If

    StopManualExecutionSession
    ws.Range("B10").Value = "STOPPED (" & gManualScreenshotCount & " screenshots uploaded)"

    If gManualScreenshotCount > 0 Then
        wordChoice = MsgBox("Create a consolidated Word (.docx) evidence document from all " & gManualScreenshotCount & " screenshot(s)?", vbYesNo + vbQuestion, "EvidenceFlow")
        If wordChoice = vbYes Then
            outDir = PickFolderDialog("Select Output Folder for Word Evidence Document", CStr(ThisWorkbook.Worksheets(SHEET_CONFIG).Range("B3").Value))
            If outDir <> "" Then
                docPath = CreateManualSessionWordDocument(outDir)
                If docPath <> "" Then
                    ws.Range("B10").Value = "Word doc created: " & docPath
                    MsgBox "Word evidence document created:" & vbCrLf & docPath, vbInformation, "EvidenceFlow"
                End If
            End If
        End If

        ' Optional / Auto AI Relevance Analysis against Jira Test Steps
        If IsAiAutoReviewEnabled() Then
            ReviewManualSessionScreenshots
        ElseIf IsAiReviewEnabled() Then
            If MsgBox("Run AI Screenshot Relevance Review against Jira Test Steps now?", vbYesNo + vbQuestion, "EvidenceFlow AI") = vbYes Then
                ReviewManualSessionScreenshots
            End If
        End If
    End If
End Sub

' --- Bulk Uploader Sheet Actions ---
Public Sub Sheet_BulkLoadFolders()
    Dim chosen As String
    chosen = PickFolderDialog("Select Root Folder Containing Jira Issue Subfolders", CStr(ThisWorkbook.Worksheets(SHEET_CONFIG).Range("B3").Value))
    If chosen = "" Then Exit Sub
    sRootFolderPath = chosen
    ThisWorkbook.Worksheets(SHEET_CONFIG).Range("B3").Value = chosen
    LoadFoldersFromRoot
End Sub

Public Sub Sheet_BulkLogin()
    Dim jiraUrl As String
    jiraUrl = GetConfiguredJiraUrl()
    If jiraUrl = "" Then
        MsgBox "Enter Jira Base URL in Config!B1 first.", vbExclamation, "EvidenceFlow"
        Exit Sub
    End If
    If PromptMaskedJiraCredentials("EvidenceFlow - Bulk Uploader Login", "Jira URL: " & jiraUrl & vbCrLf & "Enter Jira Username and Password (masked, RAM only).") Then
        If ValidateJiraLogin() Then
            MsgBox "Login Successful!", vbInformation, "EvidenceFlow"
        End If
    End If
End Sub
