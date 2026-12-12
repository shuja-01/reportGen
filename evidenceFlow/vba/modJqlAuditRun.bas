Attribute VB_Name = "modJqlAuditRun"
Option Explicit

' =============================================================================
' modJqlAuditRun - End-to-End JQL Evidence Relevance Audit Pipeline
' Architecture:
'   1. Search Jira via POST /rest/api/latest/search (summary, desc, Jira atts)
'   2. Per Test Case: fetch Zephyr Test Steps + Zephyr Executions + Attachments
'      (Execution, Step Result, and/or Jira Issue attachments per Scope)
'   3. Deduplicate split _part_* chunks & download each evidence to temp folder
'   4. Audit via AnalyzeEvidenceFileWithAi (Image, Text, Word+Imgs, Excel+Imgs, PDF)
'   5. Stream results live to 'JQLAudit' sheet & delete temp files immediately
' =============================================================================

Private Const MAX_DOWNLOAD_BYTES As Double = 15728640# ' 15 MB safety ceiling

Public Sub CancelJqlAudit()
    gJqlAuditCancelRequested = True
    Application.StatusBar = "Stopping JQL/ZQL Audit... please wait a moment."
    On Error Resume Next
    ThisWorkbook.Worksheets(SHEET_JQL_AUDIT).Range("G6").Value = "Stopping audit after current step..."
End Sub

Public Sub RunJqlEvidenceRelevanceAudit()
    On Error GoTo ErrHandler
    gJqlAuditCancelRequested = False

    Dim ws As Worksheet
    Dim jiraUrl As String
    Dim jqlQuery As String
    Dim scopeMode As String
    Dim maxCases As Long
    Dim maxFilesPerCase As Long
    Dim issuesCol As Collection
    Dim totalMatched As Long
    Dim queryMode As String
    Dim errMsg As String
    Dim tempRoot As String
    Dim fso As Object
    Dim iIdx As Long
    Dim issueObj As Object
    Dim analyzedFiles As Long
    Dim noEvidenceCount As Long
    Dim relCount As Long
    Dim partialCount As Long
    Dim notRelCount As Long

    Set ws = ThisWorkbook.Worksheets(SHEET_JQL_AUDIT)
    ws.Activate

    jiraUrl = GetConfiguredJiraUrl()
    If jiraUrl = "" Then
        MsgBox "Jira Base URL is blank in Config!B1.", vbExclamation, "EvidenceFlow JQL Audit"
        Exit Sub
    End If

    jqlQuery = Trim$(CStr(ws.Range("B5").Value))
    If jqlQuery = "" Then
        MsgBox "Please enter a JQL query in cell B5 first." & vbCrLf & vbCrLf & _
               "Example: project = PROJ AND issuetype = Test AND key in (PROJ-101, PROJ-102)", _
               vbExclamation, "EvidenceFlow JQL Audit"
        ws.Range("B5").Select
        Exit Sub
    End If

    If Not EnsureAiReady(True) Then Exit Sub
    If Not ValidateJiraLogin() Then Exit Sub
    RefreshJqlLoginStatus ws

    scopeMode = Trim$(CStr(ws.Range("B6").Value))
    If scopeMode = "" Then scopeMode = "Zephyr + Jira (All)"

    maxCases = ParseLimitSetting(ws.Range("D6").Value, 25)
    maxFilesPerCase = ParseLimitSetting(ws.Range("F6").Value, 10)

    ws.Range("G6").Value = "Audit Status: Searching Jira / Zephyr..."
    DoEvents

    If Not SearchIssuesAutoJqlOrZql(jiraUrl, sUsernameInput, sPasswordInput, jqlQuery, maxCases, issuesCol, totalMatched, queryMode, errMsg) Then
        ws.Range("G6").Value = "Audit Status: Query Failed (" & queryMode & ")"
        Application.StatusBar = False
        MsgBox errMsg, vbCritical, "EvidenceFlow JQL/ZQL Audit"
        Exit Sub
    End If

    If issuesCol.Count = 0 Then
        ws.Range("G6").Value = "Audit Status: 0 matches (" & queryMode & ")"
        Application.StatusBar = False
        MsgBox "No Jira issues / Zephyr executions matched your " & queryMode & " query.", vbInformation, "EvidenceFlow JQL/ZQL Audit"
        Exit Sub
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    tempRoot = Environ$("TEMP") & "\EF_JqlAudit_" & Format$(Now, "yyyyMMddHHmmss") & "_" & CLng(Timer * 100)
    fso.CreateFolder tempRoot

    analyzedFiles = 0
    noEvidenceCount = 0
    relCount = 0
    partialCount = 0
    notRelCount = 0

    For iIdx = 1 To issuesCol.Count
        If gJqlAuditCancelRequested Then Exit For
        Set issueObj = issuesCol(iIdx)
        AuditSingleTestCase _
            ws, jiraUrl, issueObj, iIdx, issuesCol.Count, scopeMode, maxFilesPerCase, tempRoot, _
            analyzedFiles, noEvidenceCount, relCount, partialCount, notRelCount
        DoEvents
    Next iIdx

    Dim wasCancelled As Boolean
    wasCancelled = gJqlAuditCancelRequested
    gJqlAuditCancelRequested = False

    If wasCancelled Then
        ws.Range("G6").Value = "Audit Stopped by User: " & analyzedFiles & " file(s) analyzed"
    Else
        ws.Range("G6").Value = "Audit Complete: " & issuesCol.Count & " issue(s), " & analyzedFiles & " file(s) analyzed"
    End If
    Application.StatusBar = False

    On Error Resume Next
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.ScrollRow = 11
        ActiveWindow.ScrollColumn = 1
    End If
    ws.Range("A11").Select
    On Error GoTo ErrHandler

    CleanupTempExtractDir tempRoot
    Set fso = Nothing

    MsgBox IIf(wasCancelled, "JQL/ZQL Audit Stopped by User!", "JQL/ZQL Evidence Relevance Audit Complete!") & vbCrLf & vbCrLf & _
           "Query Engine Used: " & queryMode & vbCrLf & _
           "Matched: " & totalMatched & " (Audited: " & IIf(wasCancelled, iIdx - 1, issuesCol.Count) & ")" & vbCrLf & _
           "Evidence Files Analyzed: " & analyzedFiles & vbCrLf & _
           "  - Relevant: " & relCount & vbCrLf & _
           "  - Partially Relevant: " & partialCount & vbCrLf & _
           "  - Not Relevant: " & notRelCount & vbCrLf & _
           "  - Cases With No Evidence: " & noEvidenceCount, _
           vbInformation, "EvidenceFlow JQL/ZQL Audit"
    Exit Sub

ErrHandler:
    gJqlAuditCancelRequested = False
    Application.StatusBar = False
    On Error Resume Next
    If tempRoot <> "" Then CleanupTempExtractDir tempRoot
    If Not ws Is Nothing Then ws.Range("G6").Value = "Audit Error: " & Left$(Err.Description, 90)
    MsgBox "JQL Audit Error: " & Err.Description, vbCritical, "EvidenceFlow JQL Audit"
End Sub

' -----------------------------------------------------------------------------
' Audit One Test Case: Fetch Steps -> Gather Attachments -> Download -> AI Check
' -----------------------------------------------------------------------------
Private Sub AuditSingleTestCase( _
    ByVal ws As Worksheet, _
    ByVal JiraUrl As String, _
    ByVal IssueObj As Object, _
    ByVal CurrentIdx As Long, _
    ByVal TotalCases As Long, _
    ByVal ScopeMode As String, _
    ByVal MaxFilesPerCase As Long, _
    ByVal TempRoot As String, _
    ByRef AnalyzedFiles As Long, _
    ByRef NoEvidenceCount As Long, _
    ByRef RelCount As Long, _
    ByRef PartialCount As Long, _
    ByRef NotRelCount As Long _
)
    Dim issueKey As String
    Dim issueId As String
    Dim summaryText As String
    Dim contextText As String
    Dim stepCount As Long
    Dim attachments As Collection
    Dim primaryExecId As String
    Dim attIdx As Long
    Dim att As Variant
    Dim fName As String
    Dim fCat As String
    Dim fSize As Double
    Dim localPath As String
    Dim dlErr As String
    Dim verdict As String
    Dim score As Long
    Dim matchedSteps As String
    Dim reason As String
    Dim gaps As String
    Dim improvementTip As String
    Dim seenNames As Object

    issueKey = CStr(IssueObj("key"))
    issueId = CStr(IssueObj("id"))
    summaryText = CStr(IssueObj("summary"))

    ws.Range("G6").Value = "Auditing [" & CurrentIdx & "/" & TotalCases & "] " & issueKey & " - Fetching steps & attachments..."
    Application.StatusBar = "JQL Audit [" & CurrentIdx & "/" & TotalCases & "] " & issueKey & ": fetching Zephyr test steps..."
    DoEvents

    FetchZephyrStepsAndBuildContext _
        JiraUrl, sUsernameInput, sPasswordInput, issueKey, issueId, _
        summaryText, CStr(IssueObj("description")), CStr(IssueObj("scenario")), CStr(IssueObj("subScenario")), _
        contextText, stepCount

    Set attachments = CollectAttachmentsForIssue(JiraUrl, IssueObj, ScopeMode, primaryExecId)
    If gJqlAuditCancelRequested Then Exit Sub

    If attachments.Count = 0 Then
        NoEvidenceCount = NoEvidenceCount + 1
        AppendJqlAuditRow issueKey, summaryText, primaryExecId, stepCount, "None", "NONE", _
                          "(No evidence attached)", "NO EVIDENCE", 0, "None", _
                          "No attachments found for scope: " & ScopeMode, "Attach test execution evidence.", _
                          "Capture and attach screenshots, logs, or output docs proving each Zephyr test step."
        Exit Sub
    End If

    Set seenNames = CreateObject("Scripting.Dictionary")
    seenNames.CompareMode = vbTextCompare

    attIdx = 0
    For Each att In attachments
        If gJqlAuditCancelRequested Then Exit For
        If MaxFilesPerCase > 0 And attIdx >= MaxFilesPerCase Then Exit For
        fName = CStr(att("fileName"))

        ' Skip redundant _part_2+ split chunks when earlier part was already reviewed
        If ShouldSkipDuplicateSplitAttachment(fName, seenNames) Then GoTo NextAtt
        attIdx = attIdx + 1

        fCat = GetEvidenceCategory(fName)
        If fCat = "OTHER" Then
            AppendJqlAuditRow issueKey, summaryText, CStr(att("execId")), stepCount, CStr(att("source")), _
                              "OTHER", fName, "UNSUPPORTED", "", "None", _
                              "Unsupported file type (supports Images, Word, Excel, Text/Logs, PDF)", "None", _
                              "Convert or attach evidence as PNG/JPG, Word (.docx), Excel (.xlsx), PDF, or TXT/LOG."
            GoTo NextAtt
        End If

        fSize = CDbl(Val(CStr(att("fileSize"))))
        If fSize > MAX_DOWNLOAD_BYTES Then
            AppendJqlAuditRow issueKey, summaryText, CStr(att("execId")), stepCount, CStr(att("source")), _
                              fCat, fName, "SKIPPED", "", "None", _
                              "File size exceeds 15 MB download limit (" & Format$(fSize / 1048576#, "0.0") & " MB)", "None", _
                              "Compress or split the evidence file under 15 MB so it can be audited."
            GoTo NextAtt
        End If

        ws.Range("G6").Value = "Auditing [" & CurrentIdx & "/" & TotalCases & "] " & issueKey & " (" & attIdx & "/" & attachments.Count & "): " & fName
        Application.StatusBar = "JQL Audit: Downloading & analyzing " & issueKey & " -> " & fName & "..."
        DoEvents

        localPath = TempRoot & "\" & issueKey & "_" & attIdx & "_" & SanitizeSafeFileName(fName)
        If Not DownloadAttachmentToFile(JiraUrl, sUsernameInput, sPasswordInput, att, localPath, dlErr) Then
            If gJqlAuditCancelRequested Then Exit For
            AppendJqlAuditRow issueKey, summaryText, CStr(att("execId")), stepCount, CStr(att("source")), _
                              fCat, fName, "DOWNLOAD ERROR", "", "None", dlErr, "Verify attachment permissions or retry", _
                              "Verify the attachment opens in Jira/Zephyr or re-upload the evidence file."
            GoTo NextAtt
        End If

        improvementTip = "-"
        AnalyzeEvidenceFileWithAi issueKey, contextText, localPath, _
            "Attached in " & CStr(att("source")) & " (Exec ID: " & CStr(att("execId")) & ")", _
            verdict, score, matchedSteps, reason, gaps, improvementTip

        On Error Resume Next
        If Dir$(localPath) <> "" Then Kill localPath
        On Error GoTo 0

        AnalyzedFiles = AnalyzedFiles + 1
        Select Case UCase$(Trim$(verdict))
            Case "RELEVANT": RelCount = RelCount + 1
            Case "PARTIALLY RELEVANT": PartialCount = PartialCount + 1
            Case "NOT RELEVANT": NotRelCount = NotRelCount + 1
        End Select

        AppendJqlAuditRow issueKey, summaryText, CStr(att("execId")), stepCount, CStr(att("source")), _
                          fCat, fName, verdict, score, matchedSteps, reason, gaps, improvementTip
NextAtt:
        DoEvents
    Next att
End Sub

' -----------------------------------------------------------------------------
' Collect Attached Evidences from Zephyr Executions, Step Results & Jira Issue
' -----------------------------------------------------------------------------
Private Function CollectAttachmentsForIssue( _
    ByVal JiraUrl As String, _
    ByVal IssueObj As Object, _
    ByVal ScopeMode As String, _
    ByRef OutPrimaryExecId As String _
) As Collection
    Dim allAtts As New Collection
    Dim dedup As Object
    Dim wantZephyr As Boolean
    Dim wantSteps As Boolean
    Dim wantJira As Boolean
    Dim issueId As String
    Dim execIds As Collection
    Dim eId As Variant
    Dim zAtts As Collection
    Dim srAtts As Collection
    Dim jAtts As Collection
    Dim att As Variant
    Dim dedupKey As String

    Set dedup = CreateObject("Scripting.Dictionary")
    dedup.CompareMode = vbTextCompare
    OutPrimaryExecId = "-"

    wantZephyr = (InStr(1, ScopeMode, "Zephyr", vbTextCompare) > 0)
    wantSteps = (InStr(1, ScopeMode, "Steps", vbTextCompare) > 0)
    wantJira = (InStr(1, ScopeMode, "Jira", vbTextCompare) > 0)
    issueId = CStr(IssueObj("id"))

    If wantZephyr And issueId <> "" Then
        Dim pinnedExec As String
        pinnedExec = ""
        If IssueObj.Exists("pinnedExecId") Then pinnedExec = Trim$(CStr(IssueObj("pinnedExecId")))

        If pinnedExec <> "" Then
            Set execIds = New Collection
            execIds.Add pinnedExec
        Else
            Set execIds = FetchZephyrExecutionsForIssue(JiraUrl, sUsernameInput, sPasswordInput, issueId, 3)
        End If
        If execIds.Count > 0 Then OutPrimaryExecId = CStr(execIds(1))

        For Each eId In execIds
            Set zAtts = FetchZephyrEntityAttachments(JiraUrl, sUsernameInput, sPasswordInput, CStr(eId), "EXECUTION", CStr(eId))
            For Each att In zAtts
                dedupKey = "Z:" & CStr(att("fileId"))
                If Not dedup.Exists(dedupKey) Then
                    dedup(dedupKey) = True
                    allAtts.Add att
                End If
            Next att

            ' Only query per-stepResult attachments when user explicitly picks "Zephyr Execution + Steps"
            ' (avoids firing up to 15 extra API calls per empty execution and tripping HTTP 429 limits!)
            If wantSteps Then
                Set srAtts = FetchZephyrStepResultAttachments(JiraUrl, sUsernameInput, sPasswordInput, CStr(eId))
                For Each att In srAtts
                    dedupKey = "ZS:" & CStr(att("fileId"))
                    If Not dedup.Exists(dedupKey) Then
                        dedup(dedupKey) = True
                        allAtts.Add att
                    End If
                Next att
            End If
        Next eId
    End If

    If wantJira Then
        Set jAtts = IssueObj("jiraAttachments")
        If Not jAtts Is Nothing Then
            For Each att In jAtts
                dedupKey = "J:" & CStr(att("fileId"))
                If Not dedup.Exists(dedupKey) Then
                    dedup(dedupKey) = True
                    allAtts.Add att
                End If
            Next att
        End If
    End If

    Set CollectAttachmentsForIssue = allAtts
End Function

Private Function ShouldSkipDuplicateSplitAttachment(ByVal FileName As String, ByVal SeenDict As Object) As Boolean
    Dim baseName As String
    Dim ext As String
    Dim partPos As Long
    Dim logicalKey As String

    baseName = LCase$(GetFileNameWithoutExtension(FileName))
    ext = LCase$(GetFileExtension(FileName))
    partPos = InStr(1, baseName, "_part_", vbTextCompare)
    If partPos > 0 Then
        logicalKey = Left$(baseName, partPos - 1) & "." & ext
        If SeenDict.Exists(logicalKey) Then
            ShouldSkipDuplicateSplitAttachment = True
            Exit Function
        End If
        SeenDict(logicalKey) = True
    Else
        SeenDict(baseName & "." & ext) = True
    End If
    ShouldSkipDuplicateSplitAttachment = False
End Function

' Returns 0 when user selects "ALL" (unlimited); otherwise positive limit or DefaultVal
Private Function ParseLimitSetting(ByVal RawVal As Variant, ByVal DefaultVal As Long) As Long
    Dim txt As String
    txt = UCase$(Trim$(CStr(RawVal)))
    If txt = "ALL" Then
        ParseLimitSetting = 0
        Exit Function
    End If
    If IsNumeric(RawVal) Then
        Dim v As Long
        v = CLng(Val(txt))
        If v > 0 Then
            ParseLimitSetting = v
            Exit Function
        End If
    End If
    ParseLimitSetting = DefaultVal
End Function
