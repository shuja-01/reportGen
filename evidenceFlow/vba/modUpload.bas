Attribute VB_Name = "modUpload"
Option Explicit

' =============================================================================
' modUpload - Bulk Evidence Uploader (Folder Loader, Execution IDs, Upload)
' =============================================================================

Public Sub PauseSeconds(ByVal Seconds As Long)
    Dim EndTime As Date
    EndTime = DateAdd("s", Seconds, Now)
    Do While Now < EndTime
        DoEvents
    Loop
End Sub

Public Function ReadFileBytes(ByVal FilePath As String) As Byte()
    Dim Stream As Object
    Set Stream = CreateObject("ADODB.Stream")
    Stream.Type = 1
    Stream.Open
    Stream.LoadFromFile FilePath
    ReadFileBytes = Stream.Read
    Stream.Close
    Set Stream = Nothing
End Function

' -----------------------------------------------------------------------------
' Upload Single Evidence File via Multipart POST to Zephyr Attachment API
' -----------------------------------------------------------------------------
Public Function UploadEvidenceFile( _
    ByVal ExecutionId As String, _
    ByVal FilePath As String _
) As String
    On Error GoTo ErrorHandler

    Dim Http As Object
    Dim Boundary As String
    Dim JiraUrl As String
    Dim AuthToken As String
    Dim FileNameOnly As String
    Dim HeaderText As String
    Dim FooterText As String
    Dim FileBytes() As Byte
    Dim HeaderBytes() As Byte
    Dim FooterBytes() As Byte
    Dim Body() As Byte
    Dim BodyStream As Object
    Dim RetryCount As Long

    Boundary = "----ExcelBoundary" & Format$(Now, "yyyymmddhhnnss") & CLng(Timer * 100)
    JiraUrl = GetConfiguredJiraUrl()
    AuthToken = EncodeBase64(sUsernameInput & ":" & sPasswordInput)
    FileNameOnly = Mid$(FilePath, InStrRev(FilePath, "\") + 1)
    FileBytes = ReadFileBytes(FilePath)

    HeaderText = "--" & Boundary & vbCrLf & _
                 "Content-Disposition: form-data; name=""file""; filename=""" & FileNameOnly & """" & vbCrLf & _
                 "Content-Type: application/octet-stream" & vbCrLf & vbCrLf
    FooterText = vbCrLf & "--" & Boundary & "--" & vbCrLf

    HeaderBytes = StrConv(HeaderText, vbFromUnicode)
    FooterBytes = StrConv(FooterText, vbFromUnicode)

    Set BodyStream = CreateObject("ADODB.Stream")
    BodyStream.Type = 1
    BodyStream.Open
    BodyStream.Write HeaderBytes
    BodyStream.Write FileBytes
    BodyStream.Write FooterBytes
    BodyStream.Position = 0
    Body = BodyStream.Read
    BodyStream.Close
    Set BodyStream = Nothing

    For RetryCount = 1 To 3
        Set Http = CreateObject("WinHttp.WinHttpRequest.5.1")
        Http.SetTimeouts 15000, 20000, 120000, 120000
        Http.Open "POST", JiraUrl & "/rest/zapi/latest/attachment?entityId=" & Trim$(ExecutionId) & "&entityType=Execution", False
        Http.setRequestHeader "Authorization", "Basic " & AuthToken
        Http.setRequestHeader "Accept", "application/json"
        Http.setRequestHeader "X-Atlassian-Token", "nocheck"
        Http.setRequestHeader "Content-Type", "multipart/form-data; boundary=" & Boundary

        PauseSeconds 1
        Http.Send Body

        If Http.Status <> 429 Then
            UploadEvidenceFile = "HTTP " & Http.Status & vbCrLf & Http.ResponseText
            Set Http = Nothing
            Exit Function
        End If

        Application.StatusBar = "Upload rate limited (HTTP 429). Waiting 60s (retry " & RetryCount & "/3)..."
        DoEvents
        Set Http = Nothing
        PauseSeconds 60
    Next RetryCount

    UploadEvidenceFile = "HTTP 429 Rate limit exceeded"
    Exit Function

ErrorHandler:
    Set Http = Nothing
    UploadEvidenceFile = "ERROR: " & Err.Description
End Function

' -----------------------------------------------------------------------------
' Bulk Upload All Evidence Files Listed on EvidenceUpload Sheet
' -----------------------------------------------------------------------------
Public Sub BulkUploadEvidence()
    On Error GoTo UploadError

    If Not ValidateJiraLogin() Then
        MsgBox "Login Failed", vbCritical, "EvidenceFlow"
        Exit Sub
    End If

    Dim ws As Worksheet
    Dim LastRow As Long
    Dim CurrentRow As Long
    Dim ExecutionId As String
    Dim FolderPath As String
    Dim FileName As String
    Dim FullFilePath As String
    Dim FileSizeMB As Double
    Dim MaxMB As Double
    Dim UploadCount As Long
    Dim SkipCount As Long
    Dim ResultText As String
    Dim UploadFiles As Collection
    Dim UploadFile As Variant
    Dim NormalizedPdfPath As String
    Dim ExecutionResultValue As String
    Dim ExecutionCommentValue As String
    Dim ExecutionUpdateMessage As String
    Dim CurrentIssueKey As String
    Dim AutoAiOn As Boolean
    Dim ReviewedOriginals As Object
    Dim AiReviewedCount As Long

    Set ws = ThisWorkbook.Worksheets(SHEET_UPLOAD)
    LastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    MaxMB = GetConfiguredMaxFileMb()
    AutoAiOn = IsAiAutoReviewEnabled()
    AiReviewedCount = 0
    If AutoAiOn Then EnsureAiReady True
    Set ReviewedOriginals = CreateObject("Scripting.Dictionary")
    ReviewedOriginals.CompareMode = vbTextCompare

    For CurrentRow = 2 To LastRow
        If UCase$(Trim$(CStr(ws.Cells(CurrentRow, 4).Value))) = "SUCCESS" Then
            GoTo NextRow
        End If

        CurrentIssueKey = Trim$(CStr(ws.Cells(CurrentRow, 1).Value))
        ExecutionId = Trim$(CStr(ws.Cells(CurrentRow, 3).Value))
        FolderPath = Trim$(CStr(ws.Cells(CurrentRow, 2).Value))
        ExecutionResultValue = Trim$(CStr(ws.Cells(CurrentRow, 6).Value))
        ExecutionCommentValue = Trim$(CStr(ws.Cells(CurrentRow, 7).Value))

        ws.Cells(CurrentRow, 5).Value = ""

        If ExecutionId = "" Then
            ws.Cells(CurrentRow, 4).Value = "FAILED"
            ws.Cells(CurrentRow, 5).Value = "Execution ID missing"
            GoTo NextRow
        End If

        If FolderPath = "" Then
            ws.Cells(CurrentRow, 4).Value = "FAILED"
            ws.Cells(CurrentRow, 5).Value = "Evidence folder path missing"
            GoTo NextRow
        End If

        If Dir$(FolderPath, vbDirectory) = "" Then
            ws.Cells(CurrentRow, 4).Value = "FAILED"
            ws.Cells(CurrentRow, 5).Value = "Evidence folder not found"
            GoTo NextRow
        End If

        If Right$(FolderPath, 1) <> "\" Then FolderPath = FolderPath & "\"
        ws.Cells(CurrentRow, 4).Value = "UPLOADING"
        UploadCount = 0
        SkipCount = 0

        Set UploadFiles = New Collection
        FileName = Dir$(FolderPath & "*.*")
        Do While FileName <> ""
            If Left$(FileName, 2) <> "~$" And LCase$(FileName) <> "thumbs.db" Then
                UploadFiles.Add FileName
            End If
            FileName = Dir$
        Loop

        For Each UploadFile In UploadFiles
            FileName = CStr(UploadFile)
            FullFilePath = FolderPath & FileName

            Application.StatusBar = "Row " & CurrentRow & " - Uploading: " & FileName
            ws.Cells(CurrentRow, 5).Value = "Uploading: " & FileName
            DoEvents

            ' Skip original Word doc if normalized PDF or PDF split parts already exist
            If LCase$(Right$(FileName, 5)) = ".docx" Or LCase$(Right$(FileName, 4)) = ".doc" Then
                NormalizedPdfPath = FolderPath & GetFileNameWithoutExtension(FileName) & ".pdf"
                If Dir$(NormalizedPdfPath) <> "" Or Dir$(FolderPath & GetFileNameWithoutExtension(FileName) & "_part_*.pdf") <> "" Then
                    GoTo NextFile
                End If
            End If

            ' Skip original oversized text file if normalized _part_* files already exist
            Dim fExt As String
            Dim fBase As String
            fExt = GetFileExtension(FileName)
            fBase = GetFileNameWithoutExtension(FileName)
            If IsSplittableTextExt(fExt) And InStr(1, LCase$(fBase), "_part_", vbTextCompare) = 0 Then
                If Dir$(FolderPath & fBase & "_part_*." & fExt) <> "" Then
                    GoTo NextFile
                End If
            End If

            FileSizeMB = FileLen(FullFilePath) / 1048576#
            If FileSizeMB > MaxMB Then
                ' Auto-split oversized text file on the fly if Normalize wasn't run yet
                If IsSplittableTextExt(fExt) Then
                    Dim autoParts As Long
                    Dim pIdx As Long
                    Dim pFile As String
                    autoParts = SplitTextFileIntoFolder(FullFilePath, FolderPath, fBase, fExt, MaxMB)
                    If autoParts > 0 Then
                        Dim splitUploaded As Boolean
                        splitUploaded = False
                        For pIdx = 1 To autoParts
                            pFile = FolderPath & fBase & "_part_" & pIdx & "." & fExt
                            If Dir$(pFile) <> "" Then
                                ResultText = UploadEvidenceFile(ExecutionId, pFile)
                                If InStr(1, ResultText, "HTTP 200", vbTextCompare) > 0 Or InStr(1, ResultText, "HTTP 201", vbTextCompare) > 0 Then
                                    UploadCount = UploadCount + 1
                                    splitUploaded = True
                                Else
                                    SkipCount = SkipCount + 1
                                End If
                            End If
                        Next pIdx
                        ' Review the original text file ONCE (smart head+tail preview) instead of per chunk
                        If splitUploaded And AutoAiOn And Not ReviewedOriginals.Exists(FullFilePath) Then
                            ReviewedOriginals(FullFilePath) = True
                            Application.StatusBar = "Row " & CurrentRow & " - AI Relevance Check: " & FileName
                            ws.Cells(CurrentRow, 5).Value = "AI checking: " & FileName
                            DoEvents
                            On Error Resume Next
                            ReviewSingleUploadedEvidence "BulkUpload", GetConfiguredJiraUrl(), sUsernameInput, sPasswordInput, _
                                                         CurrentIssueKey, "", FullFilePath, ""
                            AiReviewedCount = AiReviewedCount + 1
                            On Error GoTo UploadError
                        End If
                        GoTo NextFile
                    End If
                End If
                SkipCount = SkipCount + 1
                GoTo NextFile
            End If

            ResultText = UploadEvidenceFile(ExecutionId, FullFilePath)
            If InStr(1, ResultText, "HTTP 200", vbTextCompare) > 0 Or InStr(1, ResultText, "HTTP 201", vbTextCompare) > 0 Then
                UploadCount = UploadCount + 1
                ' Non-blocking AI Relevance Review for ALL supported files (Image, Text, Word, PDF, Excel)
                If AutoAiOn And IsAiReviewableEvidenceFile(FullFilePath) Then
                    ' For split _part_2+ chunks, avoid reviewing the same logical file repeatedly
                    Dim partTagPos As Long
                    Dim reviewTargetPath As String
                    reviewTargetPath = FullFilePath
                    partTagPos = InStr(1, LCase$(fBase), "_part_", vbTextCompare)
                    If partTagPos > 0 Then
                        Dim origBase As String
                        origBase = Left$(fBase, partTagPos - 1)
                        If Dir$(FolderPath & origBase & "." & fExt) <> "" Then
                            reviewTargetPath = FolderPath & origBase & "." & fExt
                        ElseIf Dir$(FolderPath & origBase & ".docx") <> "" Then
                            reviewTargetPath = FolderPath & origBase & ".docx"
                        End If
                    End If

                    If Not ReviewedOriginals.Exists(reviewTargetPath) Then
                        ReviewedOriginals(reviewTargetPath) = True
                        Application.StatusBar = "Row " & CurrentRow & " - AI Relevance Check: " & FileName
                        ws.Cells(CurrentRow, 5).Value = "AI checking: " & FileName
                        DoEvents
                        On Error Resume Next
                        ReviewSingleUploadedEvidence "BulkUpload", GetConfiguredJiraUrl(), sUsernameInput, sPasswordInput, _
                                                     CurrentIssueKey, "", reviewTargetPath, ""
                        AiReviewedCount = AiReviewedCount + 1
                        On Error GoTo UploadError
                    End If
                End If
            Else
                SkipCount = SkipCount + 1
            End If
NextFile:
        Next UploadFile

        ' Update execution result/comment only when at least one evidence file uploaded
        ExecutionUpdateMessage = ""
        If UploadCount > 0 Then
            If ExecutionResultValue <> "" Or ExecutionCommentValue <> "" Then
                ws.Cells(CurrentRow, 4).Value = "UPDATING RESULT"
                ws.Cells(CurrentRow, 5).Value = "Updating execution result/comment..."
                DoEvents
                ExecutionUpdateMessage = ProcessUploaderExecutionResult(ExecutionId, ExecutionResultValue, ExecutionCommentValue)
            Else
                ExecutionUpdateMessage = "No execution update requested"
            End If
        ElseIf ExecutionResultValue <> "" Or ExecutionCommentValue <> "" Then
            ExecutionUpdateMessage = "Execution update skipped because no evidence file uploaded"
        End If

        If UploadCount = 0 Then
            ws.Cells(CurrentRow, 4).Value = "FAILED"
            ws.Cells(CurrentRow, 5).Value = "0 uploaded, " & SkipCount & " skipped (> " & MaxMB & "MB or error) | " & ExecutionUpdateMessage
        ElseIf SkipCount > 0 Or InStr(1, ExecutionUpdateMessage, "failed", vbTextCompare) > 0 Or InStr(1, ExecutionUpdateMessage, "Invalid", vbTextCompare) > 0 Then
            ws.Cells(CurrentRow, 4).Value = "PARTIAL SUCCESS"
            ws.Cells(CurrentRow, 5).Value = "Uploaded: " & UploadCount & ", Skipped: " & SkipCount & " | " & ExecutionUpdateMessage
        Else
            ws.Cells(CurrentRow, 4).Value = "SUCCESS"
            ws.Cells(CurrentRow, 5).Value = "Uploaded: " & UploadCount & " | " & ExecutionUpdateMessage
        End If
NextRow:
        DoEvents
    Next CurrentRow

    Application.StatusBar = False
    If AiReviewedCount > 0 Then
        EF_OpenAiAnalysisSheet
        MsgBox "Bulk Upload Complete!" & vbCrLf & vbCrLf & _
               "AI Relevance Check analyzed " & AiReviewedCount & " evidence file(s)." & vbCrLf & _
               "See the 'AIAnalysis' sheet for verdicts, scores, matched steps, and gaps.", _
               vbInformation, "EvidenceFlow"
    Else
        MsgBox "Bulk Upload Complete!", vbInformation, "EvidenceFlow"
    End If
    Exit Sub

UploadError:
    Application.StatusBar = False
    MsgBox "Bulk Upload Error: " & Err.Description, vbCritical, "EvidenceFlow"
End Sub

' -----------------------------------------------------------------------------
' Fetch Zephyr Execution IDs for All Rows on EvidenceUpload
' -----------------------------------------------------------------------------
Public Sub GetExecutionIDs()
    On Error GoTo ErrHandler

    If Not ValidateJiraLogin() Then
        MsgBox "Login Failed", vbCritical, "EvidenceFlow"
        Exit Sub
    End If

    Dim ws As Worksheet
    Dim LastRow As Long
    Dim CurrentRow As Long
    Dim IssueKey As String
    Dim IssueId As String
    Dim ExecutionId As String

    Set ws = ThisWorkbook.Worksheets(SHEET_UPLOAD)
    LastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    For CurrentRow = 2 To LastRow
        IssueKey = Trim$(CStr(ws.Cells(CurrentRow, 1).Value))
        If IssueKey = "" Then GoTo NextRow

        If Trim$(CStr(ws.Cells(CurrentRow, 3).Value)) <> "" Then
            ws.Cells(CurrentRow, 4).Value = "READY"
            ws.Cells(CurrentRow, 5).Value = "Execution ID already loaded"
            GoTo NextRow
        End If

        ws.Cells(CurrentRow, 4).Value = "FETCHING"
        ws.Cells(CurrentRow, 5).Value = "Fetching Execution ID..."
        Application.StatusBar = "Fetching Execution ID for " & IssueKey & "..."
        DoEvents

        IssueId = GetIssueId(IssueKey)
        If IssueId = "" Then
            ws.Cells(CurrentRow, 4).Value = "FAILED"
            ws.Cells(CurrentRow, 5).Value = "Jira Issue ID not found"
            GoTo NextRow
        End If

        ExecutionId = GetExecutionId(IssueId)
        If ExecutionId = "RATE_LIMIT" Then
            ws.Cells(CurrentRow, 4).Value = "PENDING"
            ws.Cells(CurrentRow, 5).Value = "Rate limited. Retry later."
            GoTo NextRow
        ElseIf ExecutionId = "" Then
            ws.Cells(CurrentRow, 4).Value = "FAILED"
            ws.Cells(CurrentRow, 5).Value = "Execution ID not found"
            GoTo NextRow
        End If

        ws.Cells(CurrentRow, 3).Value = ExecutionId
        ws.Cells(CurrentRow, 4).Value = "READY"
        ws.Cells(CurrentRow, 5).Value = "Execution ID retrieved"
NextRow:
        DoEvents
    Next CurrentRow

    Application.StatusBar = False
    MsgBox "Execution ID retrieval complete!", vbInformation, "EvidenceFlow"
    Exit Sub

ErrHandler:
    Application.StatusBar = False
    MsgBox "Error fetching Execution IDs: " & Err.Description, vbCritical, "EvidenceFlow"
End Sub

Public Sub LaunchEvidenceUploader()
    If Not TryShowUserForm("frmCredentials", False) Then
        If ActiveSheet.Name = SHEET_UPLOAD Then
            MsgBox "Floating UserForms are only included when built via Create-EvidenceFlow.bat." & vbCrLf & vbCrLf & _
                   "Use buttons 1 through 5 right here on the 'EvidenceUpload' sheet!", _
                   vbInformation, "Bulk Evidence Uploader"
        Else
            On Error Resume Next
            ThisWorkbook.Worksheets(SHEET_UPLOAD).Activate
        End If
    End If
End Sub

' -----------------------------------------------------------------------------
' Load Jira Issue Keys & Subfolder Paths from sRootFolderPath into EvidenceUpload
' -----------------------------------------------------------------------------
Public Sub LoadFoldersFromRoot()
    Dim ws As Worksheet
    Dim RootPath As String
    Dim FolderName As String
    Dim CurrentRow As Long

    Set ws = ThisWorkbook.Worksheets(SHEET_UPLOAD)
    RootPath = Trim$(sRootFolderPath)
    If RootPath = "" Then
        RootPath = Trim$(CStr(ThisWorkbook.Worksheets(SHEET_CONFIG).Range("B3").Value))
    End If

    If RootPath = "" Then
        MsgBox "Root Folder Path is blank.", vbExclamation, "EvidenceFlow"
        Exit Sub
    End If

    If Right$(RootPath, 1) <> "\" Then RootPath = RootPath & "\"
    If Dir$(RootPath, vbDirectory) = "" Then
        MsgBox "Root folder does not exist:" & vbCrLf & RootPath, vbCritical, "EvidenceFlow"
        Exit Sub
    End If

    ws.Range("A2:G10000").ClearContents
    CurrentRow = 2
    FolderName = Dir$(RootPath & "*", vbDirectory)

    Do While FolderName <> ""
        If FolderName <> "." And FolderName <> ".." Then
            If (GetAttr(RootPath & FolderName) And vbDirectory) = vbDirectory Then
                ws.Cells(CurrentRow, 1).Value = FolderName
                ws.Cells(CurrentRow, 2).Value = RootPath & FolderName
                ws.Cells(CurrentRow, 4).Value = "PENDING"
                CurrentRow = CurrentRow + 1
            End If
        End If
        FolderName = Dir$
    Loop

    ws.Activate
    MsgBox (CurrentRow - 2) & " Jira issue folder(s) loaded into EvidenceUpload.", vbInformation, "EvidenceFlow"
End Sub
