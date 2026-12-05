Attribute VB_Name = "modAiReview"
Option Explicit

' =============================================================================
' modAiReview - Vision LLM Screenshot Relevance Analyzer
' Sends fetched Jira Test Case + Zephyr Test Steps + uploaded Screenshot (data URI)
' to your internal corporate OpenAI-compatible Vision LLM (/chat/completions),
' parses structured relevance verdict & score, and logs results to AIAnalysis.
' =============================================================================

' -----------------------------------------------------------------------------
' Call Corporate Internal Vision LLM to evaluate 1 screenshot vs Test Steps
' -----------------------------------------------------------------------------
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
    On Error GoTo ErrHandler

    Dim endpointUrl As String
    Dim modelName As String
    Dim authHeader As String
    Dim authScheme As String
    Dim b64Img As String
    Dim mimeType As String
    Dim sysPrompt As String
    Dim userPrompt As String
    Dim reqBody As String
    Dim http As Object
    Dim respText As String
    Dim aiContent As String

    AnalyzeScreenshotWithAi = False
    OutVerdict = "ERROR"
    OutScore = 0
    OutMatchedSteps = ""
    OutReason = ""
    OutGaps = ""

    If Not IsReviewableImageFile(ImagePath) Then
        OutVerdict = "SKIPPED"
        OutReason = "Non-image file (Vision AI reviews JPG/PNG/BMP/GIF screenshots only)"
        Exit Function
    End If

    endpointUrl = GetAiChatEndpoint()
    modelName = GetAiModelName()
    If endpointUrl = "" Or modelName = "" Then
        OutVerdict = "CONFIG MISSING"
        OutReason = "Configure ADMIN_AI_BASE_URL and ADMIN_AI_MODEL inside modAiConfig"
        Exit Function
    End If

    b64Img = EncodeFileToBase64(ImagePath)
    If b64Img = "" Then
        OutVerdict = "ERROR"
        OutReason = "Could not read screenshot file for Base64 encoding"
        Exit Function
    End If
    mimeType = GetImageMimeType(ImagePath)

    sysPrompt = "You are a strict QA Test Evidence Auditor. Compare the attached screenshot against the provided Jira Test Case and Zephyr Test Steps. " & _
                "Reply using ONLY these exact 5 lines (no markdown, no extra text):" & vbCrLf & _
                "VERDICT: RELEVANT or PARTIALLY RELEVANT or NOT RELEVANT" & vbCrLf & _
                "SCORE: <integer 0 to 100>" & vbCrLf & _
                "MATCHED_STEPS: <e.g. Step 1, Step 2 or None>" & vbCrLf & _
                "REASON: <one concise sentence explaining what the screenshot shows vs the test case/steps>" & vbCrLf & _
                "GAPS: <missing evidence or mismatch, or None>"

    userPrompt = TestContextText & vbCrLf & _
                 "Uploaded Screenshot Filename: " & GetManualFileName(ImagePath) & vbCrLf & _
                 IIf(Trim$(TesterNote) <> "", "Tester Note: " & Trim$(TesterNote) & vbCrLf, "") & _
                 "Evaluate how relevant this screenshot is to the test case and its steps."

    reqBody = "{""model"":""" & EscapeManualJson(modelName) & """," & _
              """temperature"":0.01," & _
              """messages"":[" & _
              "{""role"":""system"",""content"":""" & EscapeManualJson(sysPrompt) & """}," & _
              "{""role"":""user"",""content"":[" & _
              "{""type"":""text"",""text"":""" & EscapeManualJson(userPrompt) & """}," & _
              "{""type"":""image_url"",""image_url"":{""url"":""data:" & mimeType & ";base64," & b64Img & """}}" & _
              "]}]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    ConfigureAiWinHttp http
    http.SetTimeouts 15000, 20000, 90000, 90000
    http.Open "POST", endpointUrl, False
    http.setRequestHeader "Accept", "application/json"
    http.setRequestHeader "Content-Type", "application/json"
    http.setRequestHeader "User-Agent", "EvidenceFlow-AI-Auditor/1.0"

    Dim apiKeyVal As String
    apiKeyVal = GetAiApiKey()
    If apiKeyVal <> "" Then
        authHeader = GetAiAuthHeader()
        authScheme = GetAiAuthScheme()
        If authScheme <> "" Then
            http.setRequestHeader authHeader, authScheme & " " & apiKeyVal
        Else
            http.setRequestHeader authHeader, apiKeyVal
        End If
    End If

    http.Send reqBody

    If http.Status <> 200 Then
        OutVerdict = "AI ERROR"
        OutReason = "AI HTTP " & http.Status & ": " & Left$(http.ResponseText, 180)
        Set http = Nothing
        Exit Function
    End If

    respText = http.ResponseText
    Set http = Nothing

    If InStr(1, respText, """content_filter""", vbTextCompare) > 0 Then
        OutVerdict = "BLOCKED"
        OutReason = "AI response blocked by enterprise content_filter guardrails"
        Exit Function
    End If

    Dim choicesPos As Long
    choicesPos = InStr(1, respText, """choices""", vbTextCompare)
    If choicesPos > 0 Then
        aiContent = ExtractFirstJsonString(Mid$(respText, choicesPos), "content")
    Else
        aiContent = ExtractFirstJsonString(respText, "content")
    End If
    If Trim$(aiContent) = "" Then
        OutVerdict = "AI ERROR"
        OutReason = "Empty response content from AI API"
        Exit Function
    End If

    ParseStructuredAiReply aiContent, OutVerdict, OutScore, OutMatchedSteps, OutReason, OutGaps
    AnalyzeScreenshotWithAi = True
    Exit Function

ErrHandler:
    Set http = Nothing
    OutVerdict = "AI ERROR"
    OutReason = "AI request error: " & Err.Description
    AnalyzeScreenshotWithAi = False
End Function

' -----------------------------------------------------------------------------
' Parse the 5-line structured AI reply cleanly
' -----------------------------------------------------------------------------
Private Sub ParseStructuredAiReply( _
    ByVal aiContent As String, _
    ByRef OutVerdict As String, _
    ByRef OutScore As Long, _
    ByRef OutMatchedSteps As String, _
    ByRef OutReason As String, _
    ByRef OutGaps As String _
)
    Dim lines() As String
    Dim i As Long
    Dim ln As String
    Dim upperLn As String
    Dim rawScore As String

    OutVerdict = "REVIEWED"
    OutScore = 0
    OutMatchedSteps = "See Reason"
    OutReason = Left$(Replace$(aiContent, vbCrLf, " | "), 350)
    OutGaps = ""

    aiContent = Replace$(aiContent, vbCrLf, vbLf)
    aiContent = Replace$(aiContent, vbCr, vbLf)
    lines = Split(aiContent, vbLf)

    For i = LBound(lines) To UBound(lines)
        ln = Trim$(lines(i))
        ln = Replace$(ln, "**", "")
        upperLn = UCase$(ln)

        If Left$(upperLn, 8) = "VERDICT:" Then
            OutVerdict = NormalizeVerdict(Trim$(Mid$(ln, 9)))
        ElseIf Left$(upperLn, 6) = "SCORE:" Then
            rawScore = ExtractFirstInteger(Trim$(Mid$(ln, 7)))
            If IsNumeric(rawScore) Then
                OutScore = CLng(rawScore)
                If OutScore < 0 Then OutScore = 0
                If OutScore > 100 Then OutScore = 100
            End If
        ElseIf Left$(upperLn, 14) = "MATCHED_STEPS:" Then
            OutMatchedSteps = Trim$(Mid$(ln, 15))
        ElseIf Left$(upperLn, 7) = "REASON:" Then
            OutReason = Trim$(Mid$(ln, 8))
        ElseIf Left$(upperLn, 5) = "GAPS:" Then
            OutGaps = Trim$(Mid$(ln, 6))
        End If
    Next i
End Sub

Private Function NormalizeVerdict(ByVal rawText As String) As String
    Dim u As String
    u = UCase$(Trim$(rawText))
    If InStr(1, u, "NOT RELEVANT") > 0 Then
        NormalizeVerdict = "NOT RELEVANT"
    ElseIf InStr(1, u, "PARTIAL") > 0 Then
        NormalizeVerdict = "PARTIALLY RELEVANT"
    ElseIf InStr(1, u, "RELEVANT") > 0 Then
        NormalizeVerdict = "RELEVANT"
    Else
        NormalizeVerdict = Left$(u, 25)
    End If
End Function

Private Function ExtractFirstInteger(ByVal s As String) As String
    Dim i As Long
    Dim ch As String
    Dim digits As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "#" Then
            digits = digits & ch
        ElseIf digits <> "" Then
            Exit For
        End If
    Next i
    ExtractFirstInteger = digits
End Function

' -----------------------------------------------------------------------------
' Review a single uploaded image & append the result row to AIAnalysis sheet
' -----------------------------------------------------------------------------
Public Function ReviewSingleUploadedImage( _
    ByVal SourceMode As String, _
    ByVal JiraUrl As String, _
    ByVal Username As String, _
    ByVal Password As String, _
    ByVal IssueKey As String, _
    ByVal KnownIssueId As String, _
    ByVal ImagePath As String, _
    Optional ByVal TesterNote As String = "" _
) As Boolean
    Dim summaryText As String
    Dim contextText As String
    Dim stepCount As Long
    Dim verdict As String
    Dim score As Long
    Dim matchedSteps As String
    Dim reason As String
    Dim gaps As String

    ReviewSingleUploadedImage = False
    If Not IsReviewableImageFile(ImagePath) Then Exit Function
    If Not EnsureAiReady(False) Then Exit Function

    Application.StatusBar = "AI Review: Fetching test steps for " & IssueKey & "..."
    DoEvents
    FetchTestCaseAndSteps JiraUrl, Username, Password, IssueKey, KnownIssueId, summaryText, contextText, stepCount

    Application.StatusBar = "AI Review: Analyzing " & GetManualFileName(ImagePath) & " against " & stepCount & " step(s)..."
    DoEvents
    ReviewSingleUploadedImage = AnalyzeScreenshotWithAi( _
        IssueKey, contextText, ImagePath, TesterNote, _
        verdict, score, matchedSteps, reason, gaps)

    AppendAiAnalysisRow SourceMode, IssueKey, summaryText, stepCount, _
                        GetManualFileName(ImagePath), verdict, score, matchedSteps, reason, gaps
    Application.StatusBar = False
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
        ReviewSingleUploadedImage "ManualExecution", gManualJiraUrl, gManualUsername, gManualPassword, _
                                  gManualIssueKey, gManualIssueId, imgPath, noteText
        reviewedCount = reviewedCount + 1
        DoEvents
    Next item

    Application.StatusBar = False
    ThisWorkbook.Worksheets(SHEET_AI).Activate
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
    Dim imgFiles As Collection
    Dim fItem As Variant
    Dim totalImages As Long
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

        Set imgFiles = New Collection
        fileName = Dir$(folderPath & "*.*")
        Do While fileName <> ""
            If IsReviewableImageFile(fileName) Then imgFiles.Add folderPath & fileName
            fileName = Dir$
        Loop

        For Each fItem In imgFiles
            ReviewSingleUploadedImage "BulkUpload", jiraUrl, sUsernameInput, sPasswordInput, _
                                      issueKey, "", CStr(fItem), ""
            totalImages = totalImages + 1
            DoEvents
        Next fItem
NextRow:
    Next r

    Application.StatusBar = False
    ThisWorkbook.Worksheets(SHEET_AI).Activate
    MsgBox "Batch AI Relevance Review Complete!" & vbCrLf & _
           "Total Screenshots Analyzed: " & totalImages, vbInformation, "EvidenceFlow AI Analysis"
    Exit Sub

ErrHandler:
    Application.StatusBar = False
    MsgBox "Batch AI Review error: " & Err.Description, vbCritical, "EvidenceFlow AI"
End Sub
