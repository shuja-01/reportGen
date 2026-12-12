Attribute VB_Name = "modAiReview"
Option Explicit

' =============================================================================
' modAiReview - Multi-Format AI Evidence Relevance Analyzer
' Audits Screenshots (JPG/PNG/etc.), Text/Logs (TXT/LOG/CSV/JSON/XML/SQL),
' Word Docs (DOC/DOCX - text + embedded screenshots), PDFs (text + images),
' and Excel Workbooks (XLSX/XLS) against Jira Test Case + Zephyr Test Steps.
' =============================================================================

Public Function AnalyzeScreenshotWithAi( _
    ByVal IssueKey As String, _
    ByVal TestContextText As String, _
    ByVal ImagePath As String, _
    ByVal TesterNote As String, _
    ByRef OutVerdict As String, _
    ByRef OutScore As Long, _
    ByRef OutMatchedSteps As String, _
    ByRef OutReason As String, _
    ByRef OutGaps As String _
) As Boolean
    AnalyzeScreenshotWithAi = AnalyzeEvidenceFileWithAi( _
        IssueKey, TestContextText, ImagePath, TesterNote, _
        OutVerdict, OutScore, OutMatchedSteps, OutReason, OutGaps)
End Function

' -----------------------------------------------------------------------------
' Call Internal Corporate LLM to evaluate ANY evidence file vs Test Steps
' -----------------------------------------------------------------------------
Public Function AnalyzeEvidenceFileWithAi( _
    ByVal IssueKey As String, _
    ByVal TestContextText As String, _
    ByVal FilePath As String, _
    ByVal TesterNote As String, _
    ByRef OutVerdict As String, _
    ByRef OutScore As Long, _
    ByRef OutMatchedSteps As String, _
    ByRef OutReason As String, _
    ByRef OutGaps As String, _
    Optional ByRef OutImprovement As String = "" _
) As Boolean
    On Error GoTo ErrHandler

    Dim category As String
    Dim endpointUrl As String
    Dim modelName As String
    Dim authHeader As String
    Dim authScheme As String
    Dim apiKeyVal As String
    Dim sysPrompt As String
    Dim userPrompt As String
    Dim extractedText As String
    Dim embeddedImgs As Collection
    Dim tempDir As String
    Dim imgItemsJson As String
    Dim imgPathItem As Variant
    Dim b64Img As String
    Dim mimeType As String
    Dim userContentJson As String
    Dim reqBody As String
    Dim http As Object
    Dim respText As String
    Dim choicesPos As Long
    Dim aiContent As String

    AnalyzeEvidenceFileWithAi = False
    OutVerdict = "ERROR"
    OutScore = 0
    OutMatchedSteps = ""
    OutReason = ""
    OutGaps = ""
    OutImprovement = ""
    tempDir = ""

    category = GetEvidenceCategory(FilePath)
    If category = "OTHER" Then
        OutVerdict = "SKIPPED"
        OutReason = "Unsupported file type for AI review (supports Images, TXT/LOG/CSV/JSON/XML, Word, PDF, Excel)"
        Exit Function
    End If

    endpointUrl = GetAiChatEndpoint()
    modelName = GetAiModelName()
    If endpointUrl = "" Or modelName = "" Then
        OutVerdict = "CONFIG MISSING"
        OutReason = "Configure ADMIN_AI_BASE_URL and ADMIN_AI_MODEL inside modAiConfig"
        Exit Function
    End If

    ' Extract content according to evidence file type (100% built-in Office/Windows)
    imgItemsJson = ""
    extractedText = ""

    Select Case category
        Case "IMAGE"
            b64Img = EncodeFileToBase64(FilePath)
            If b64Img = "" Then
                OutVerdict = "ERROR"
                OutReason = "Could not read image file for Base64 encoding"
                GoTo CleanExit
            End If
            mimeType = GetImageMimeType(FilePath)
            imgItemsJson = ",{""type"":""image_url"",""image_url"":{""url"":""data:" & mimeType & ";base64," & b64Img & """}}"

        Case "TEXT"
            extractedText = ExtractTextFilePreview(FilePath, 6000)
            If Trim$(extractedText) = "" Then
                OutVerdict = "NOT RELEVANT"
                OutScore = 0
                OutReason = "Text/log evidence file is empty or unreadable"
                AnalyzeEvidenceFileWithAi = True
                GoTo CleanExit
            End If

        Case "EXCEL"
            If Not ExtractExcelContent(FilePath, 5000, 3, extractedText, embeddedImgs, tempDir) Then
                OutVerdict = "NOT RELEVANT"
                OutScore = 0
                OutReason = "Excel evidence workbook appears empty or unreadable"
                AnalyzeEvidenceFileWithAi = True
                GoTo CleanExit
            End If
            If Not embeddedImgs Is Nothing Then
                For Each imgPathItem In embeddedImgs
                    b64Img = EncodeFileToBase64(CStr(imgPathItem))
                    If b64Img <> "" Then
                        mimeType = GetImageMimeType(CStr(imgPathItem))
                        imgItemsJson = imgItemsJson & ",{""type"":""image_url"",""image_url"":{""url"":""data:" & mimeType & ";base64," & b64Img & """}}"
                    End If
                Next imgPathItem
                If Trim$(extractedText) = "" And embeddedImgs.Count > 0 Then
                    extractedText = "(Excel workbook contains " & embeddedImgs.Count & " embedded image(s)/screenshot(s) attached for visual inspection.)"
                End If
            End If

        Case "WORD", "PDF"
            If Not ExtractWordOrPdfContent(FilePath, 5000, 3, extractedText, embeddedImgs, tempDir) Then
                OutVerdict = "AI ERROR"
                OutReason = "Could not extract text or images from " & category & " file"
                GoTo CleanExit
            End If
            If Not embeddedImgs Is Nothing Then
                For Each imgPathItem In embeddedImgs
                    b64Img = EncodeFileToBase64(CStr(imgPathItem))
                    If b64Img <> "" Then
                        mimeType = GetImageMimeType(CStr(imgPathItem))
                        imgItemsJson = imgItemsJson & ",{""type"":""image_url"",""image_url"":{""url"":""data:" & mimeType & ";base64," & b64Img & """}}"
                    End If
                Next imgPathItem
            End If
    End Select

    sysPrompt = "You are a strict QA Test Evidence Auditor. Compare the provided test evidence (" & category & " file" & _
                IIf(imgItemsJson <> "", " including image(s)", "") & ") against the Jira Test Case and Zephyr Test Steps. " & _
                "Reply using ONLY these exact 6 lines (no markdown, no extra text):" & vbCrLf & _
                "VERDICT: RELEVANT or PARTIALLY RELEVANT or NOT RELEVANT" & vbCrLf & _
                "SCORE: <integer 0 to 100>" & vbCrLf & _
                "MATCHED_STEPS: <e.g. Step 1, Step 2 or None>" & vbCrLf & _
                "REASON: <one concise sentence explaining what the evidence shows vs the test case/steps>" & vbCrLf & _
                "GAPS: <missing evidence or mismatch, or None>" & vbCrLf & _
                "IMPROVEMENT: <if SCORE < 70, give 1-2 specific actionable instructions on what screenshots/logs/data the tester should add to raise relevance above 70%; if SCORE >= 70, write None>"

    userPrompt = TestContextText & vbCrLf & _
                 "Evidence File: " & GetManualFileName(FilePath) & " (Type: " & category & ")" & vbCrLf & _
                 IIf(Trim$(TesterNote) <> "", "Tester Note: " & Trim$(TesterNote) & vbCrLf, "")

    If Trim$(extractedText) <> "" Then
        userPrompt = userPrompt & vbCrLf & "--- EXTRACTED FILE CONTENT ---" & vbCrLf & _
                     extractedText & vbCrLf & "--- END FILE CONTENT ---" & vbCrLf
    End If
    userPrompt = userPrompt & "Evaluate how relevant this evidence is to the test case and its steps."

    If imgItemsJson <> "" Then
        userContentJson = "[{""type"":""text"",""text"":""" & EscapeManualJson(userPrompt) & """}" & imgItemsJson & "]"
    Else
        userContentJson = """" & EscapeManualJson(userPrompt) & """"
    End If

    reqBody = "{""model"":""" & EscapeManualJson(modelName) & """," & _
              """temperature"":0.01," & _
              """messages"":[" & _
              "{""role"":""system"",""content"":""" & EscapeManualJson(sysPrompt) & """}," & _
              "{""role"":""user"",""content"":" & userContentJson & "}" & _
              "]}"

    Dim aiAttempt As Long
    Dim aiStatus As Long
    Dim aiSendErr As String
    Dim aiWaitSec As Long

    apiKeyVal = GetAiApiKey()
    authHeader = GetAiAuthHeader()
    authScheme = GetAiAuthScheme()
    aiStatus = 0
    respText = ""
    aiSendErr = ""

    ' Retry up to 3 times on transient network/proxy glitches (e.g. unrecognized response) or 429/5xx
    For aiAttempt = 1 To 3
        If gJqlAuditCancelRequested Then
            OutVerdict = "AI ERROR"
            OutReason = "Cancelled by user"
            GoTo CleanExit
        End If

        aiStatus = 0
        respText = ""
        aiSendErr = ""

        Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
        ConfigureAiWinHttp http
        http.SetTimeouts 15000, 20000, 90000, 90000
        http.Open "POST", endpointUrl, False
        http.setRequestHeader "Accept", "application/json"
        http.setRequestHeader "Content-Type", "application/json"
        http.setRequestHeader "Connection", "close"
        http.setRequestHeader "User-Agent", "EvidenceFlow-AI-Auditor/1.2"
        If apiKeyVal <> "" Then
            If authScheme <> "" Then
                http.setRequestHeader authHeader, authScheme & " " & apiKeyVal
            Else
                http.setRequestHeader authHeader, apiKeyVal
            End If
        End If

        On Error Resume Next
        http.Send reqBody
        If Err.Number <> 0 Then
            aiSendErr = Err.Description
            Err.Clear
        Else
            aiStatus = http.Status
            respText = http.ResponseText
        End If
        On Error GoTo ErrHandler

        If aiSendErr = "" And aiStatus = 200 Then Exit For

        ' Only retry transient send errors or HTTP 429 / 500 / 502 / 503 / 504
        If aiSendErr <> "" Or aiStatus = 429 Or aiStatus = 500 Or aiStatus = 502 Or aiStatus = 503 Or aiStatus = 504 Then
            aiWaitSec = IIf(aiStatus = 429, ReadRetryAfterSeconds(http, aiAttempt), aiAttempt * 3)
            Set http = Nothing
            If aiAttempt < 3 Then
                If Not PauseWithCancelCheck(aiWaitSec, "AI gateway transient error - retry " & aiAttempt & "/3") Then
                    OutVerdict = "AI ERROR"
                    OutReason = "Cancelled by user"
                    GoTo CleanExit
                End If
            End If
        Else
            Exit For
        End If
    Next aiAttempt

    If aiSendErr <> "" Then
        OutVerdict = "AI ERROR"
        OutReason = "AI request error (after 3 attempts): " & aiSendErr
        GoTo CleanExit
    End If

    If aiStatus <> 200 Then
        OutVerdict = "AI ERROR"
        OutReason = "AI HTTP " & aiStatus & ": " & Left$(respText, 180)
        GoTo CleanExit
    End If

    If InStr(1, respText, """content_filter""", vbTextCompare) > 0 Then
        OutVerdict = "BLOCKED"
        OutReason = "AI response blocked by enterprise content_filter guardrails"
        GoTo CleanExit
    End If

    choicesPos = InStr(1, respText, """choices""", vbTextCompare)
    If choicesPos > 0 Then
        aiContent = ExtractFirstJsonString(Mid$(respText, choicesPos), "content")
    Else
        aiContent = ExtractFirstJsonString(respText, "content")
    End If

    If Trim$(aiContent) = "" Then
        OutVerdict = "AI ERROR"
        OutReason = "Empty response content from AI API"
        GoTo CleanExit
    End If

    ParseStructuredAiReply aiContent, OutVerdict, OutScore, OutMatchedSteps, OutReason, OutGaps
    OutImprovement = ExtractImprovementAdvice(aiContent, OutScore, OutGaps)
    AnalyzeEvidenceFileWithAi = True

CleanExit:
    Set http = Nothing
    If tempDir <> "" Then CleanupTempExtractDir tempDir
    Exit Function

ErrHandler:
    OutVerdict = "AI ERROR"
    OutReason = "AI request error: " & Err.Description
    AnalyzeEvidenceFileWithAi = False
    Resume CleanExit
End Function

' (ParseStructuredAiReply is provided in modAiConfig.bas)

' -----------------------------------------------------------------------------
' Review ANY single uploaded evidence file (Image/Text/Word/PDF/Excel)
' -----------------------------------------------------------------------------
Public Function ReviewSingleUploadedEvidence( _
    ByVal SourceMode As String, _
    ByVal JiraUrl As String, _
    ByVal Username As String, _
    ByVal Password As String, _
    ByVal IssueKey As String, _
    ByVal KnownIssueId As String, _
    ByVal FilePath As String, _
    Optional ByVal TesterNote As String = "" _
) As Boolean
    Dim category As String
    Dim summaryText As String
    Dim contextText As String
    Dim stepCount As Long
    Dim verdict As String
    Dim score As Long
    Dim matchedSteps As String
    Dim reason As String
    Dim gaps As String

    ReviewSingleUploadedEvidence = False
    category = GetEvidenceCategory(FilePath)
    If category = "OTHER" Then Exit Function
    If Not EnsureAiReady(False) Then Exit Function

    Application.StatusBar = "AI Review: Fetching test steps for " & IssueKey & "..."
    DoEvents
    FetchTestCaseAndSteps JiraUrl, Username, Password, IssueKey, KnownIssueId, summaryText, contextText, stepCount

    Application.StatusBar = "AI Review [" & category & "]: Analyzing " & GetManualFileName(FilePath) & "..."
    DoEvents
    ReviewSingleUploadedEvidence = AnalyzeEvidenceFileWithAi( _
        IssueKey, contextText, FilePath, TesterNote, _
        verdict, score, matchedSteps, reason, gaps)

    AppendAiAnalysisRow SourceMode & " (" & category & ")", IssueKey, summaryText, stepCount, _
                        GetManualFileName(FilePath), verdict, score, matchedSteps, reason, gaps
    Application.StatusBar = False
End Function

Public Function ReviewSingleUploadedImage( _
    ByVal SourceMode As String, ByVal JiraUrl As String, ByVal Username As String, _
    ByVal Password As String, ByVal IssueKey As String, ByVal KnownIssueId As String, _
    ByVal ImagePath As String, Optional ByVal TesterNote As String = "" _
) As Boolean
    ReviewSingleUploadedImage = ReviewSingleUploadedEvidence( _
        SourceMode, JiraUrl, Username, Password, IssueKey, KnownIssueId, ImagePath, TesterNote)
End Function

' -----------------------------------------------------------------------------
' Review ALL screenshots captured in the active/just-ended Manual Execution run
' -----------------------------------------------------------------------------
Public Sub ReviewManualSessionScreenshots()
    On Error GoTo ErrHandler

    If Trim$(gManualSessionFolder) = "" Or Dir$(gManualSessionFolder, vbDirectory) = "" Then
        MsgBox "No captured manual execution session screenshots found in memory.", vbInformation, "EvidenceFlow AI"
        Exit Sub
    End If
    If Not EnsureAiReady(True) Then Exit Sub

    Dim fileName As String
    Dim imgPath As String
    Dim notePath As String
    Dim noteText As String
    Dim filesCol As New Collection
    Dim item As Variant
    Dim reviewedCount As Long

    fileName = Dir$(gManualSessionFolder & "\*.*")
    Do While fileName <> ""
        If IsReviewableImageFile(fileName) Then
            filesCol.Add gManualSessionFolder & "\" & fileName
        End If
        fileName = Dir$
    Loop

    If filesCol.Count = 0 Then Exit Sub

    For Each item In filesCol
        imgPath = CStr(item)
        notePath = Left$(imgPath, InStrRev(imgPath, ".") - 1) & ".txt"
        noteText = ReadManualScreenshotNote(notePath)
        ReviewSingleUploadedEvidence "ManualExecution", gManualJiraUrl, gManualUsername, gManualPassword, _
                                     gManualIssueKey, gManualIssueId, imgPath, noteText
        reviewedCount = reviewedCount + 1
        DoEvents
    Next item

    Application.StatusBar = False
    EF_OpenAiAnalysisSheet
    MsgBox "AI Relevance Review complete for " & gManualIssueKey & "!" & vbCrLf & _
           "Screenshots analyzed: " & reviewedCount & vbCrLf & _
           "See the 'AIAnalysis' sheet for relevance verdicts, matched steps, and gaps.", _
           vbInformation, "EvidenceFlow AI Analysis"
    Exit Sub

ErrHandler:
    Application.StatusBar = False
    MsgBox "AI review error: " & Err.Description, vbExclamation, "EvidenceFlow AI"
End Sub

' -----------------------------------------------------------------------------
' Standalone Batch AI Review across ALL Issue Folders listed on EvidenceUpload
' Audits Images, Text/Log/JSON/CSV, Word (.doc/.docx), PDF, and Excel files!
' -----------------------------------------------------------------------------
Public Sub RunBatchAiReviewOnUploadSheet()
    On Error GoTo ErrHandler

    If Not EnsureAiReady(True) Then Exit Sub
    If Not ValidateJiraLogin() Then Exit Sub

    Dim wsUp As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim issueKey As String
    Dim folderPath As String
    Dim fileName As String
    Dim evFiles As Collection
    Dim fItem As Variant
    Dim fPath As String
    Dim fBase As String
    Dim fExt As String
    Dim totalReviewed As Long
    Dim jiraUrl As String

    jiraUrl = GetConfiguredJiraUrl()
    Set wsUp = ThisWorkbook.Worksheets(SHEET_UPLOAD)
    lastRow = wsUp.Cells(wsUp.Rows.Count, "A").End(xlUp).Row
    If lastRow < 2 Then
        MsgBox "No Jira Issue folders loaded on EvidenceUpload yet.", vbExclamation, "EvidenceFlow AI"
        Exit Sub
    End If

    For r = 2 To lastRow
        issueKey = Trim$(CStr(wsUp.Cells(r, 1).Value))
        folderPath = Trim$(CStr(wsUp.Cells(r, 2).Value))
        If issueKey = "" Or folderPath = "" Then GoTo NextRow
        If Dir$(folderPath, vbDirectory) = "" Then GoTo NextRow
        If Right$(folderPath, 1) <> "\" Then folderPath = folderPath & "\"

        Set evFiles = New Collection
        fileName = Dir$(folderPath & "*.*")
        Do While fileName <> ""
            If Left$(fileName, 2) <> "~$" And IsAiReviewableEvidenceFile(fileName) Then
                evFiles.Add folderPath & fileName
            End If
            fileName = Dir$
        Loop

        For Each fItem In evFiles
            fPath = CStr(fItem)
            fileName = GetManualFileName(fPath)
            fBase = GetFileNameWithoutExtension(fileName)
            fExt = GetFileExtension(fileName)

            ' Skip split _part_* text/pdf chunks if original source file exists in folder
            If InStr(1, LCase$(fBase), "_part_", vbTextCompare) > 0 Then
                GoTo NextEvFile
            End If
            ' Skip normalized .pdf if the original .docx/.doc is already in the same folder
            If fExt = "pdf" Then
                If Dir$(folderPath & fBase & ".docx") <> "" Or Dir$(folderPath & fBase & ".doc") <> "" Then
                    GoTo NextEvFile
                End If
            End If

            ReviewSingleUploadedEvidence "BulkUpload", jiraUrl, sUsernameInput, sPasswordInput, _
                                         issueKey, "", fPath, ""
            totalReviewed = totalReviewed + 1
NextEvFile:
            DoEvents
        Next fItem
NextRow:
    Next r

    Application.StatusBar = False
    EF_OpenAiAnalysisSheet
    MsgBox "Batch AI Relevance Review Complete!" & vbCrLf & _
           "Total Evidence Files Analyzed (Images/Docs/Text/Excel/PDF): " & totalReviewed, _
           vbInformation, "EvidenceFlow AI Analysis"
    Exit Sub

ErrHandler:
    Application.StatusBar = False
    MsgBox "Batch AI Review error: " & Err.Description, vbCritical, "EvidenceFlow AI"
End Sub
