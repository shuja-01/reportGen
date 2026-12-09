Attribute VB_Name = "modTestSteps"
Option Explicit

' =============================================================================
' modTestSteps - Cached Jira Test Case Details & Zephyr Test Steps Fetcher
' Fetches Issue Summary/Description/Scenario + Zephyr Test Steps ONCE per
' Jira Issue Key and caches in memory so multi-screenshot uploads don't hammer
' Jira/Zephyr with duplicate API calls.
' =============================================================================

Private gStepsCache As Object ' Scripting.Dictionary: ISSUE_KEY -> Array(Summary, StepsText, StepCount, IssueId)

Public Sub ClearTestStepsCache()
    Set gStepsCache = Nothing
End Sub

' -----------------------------------------------------------------------------
' Retrieve Test Case Summary, Description/Scenario & Zephyr Test Steps (cached)
' -----------------------------------------------------------------------------
Public Function FetchTestCaseAndSteps( _
    ByVal JiraUrl As String, _
    ByVal Username As String, _
    ByVal Password As String, _
    ByVal IssueKey As String, _
    ByVal KnownIssueId As String, _
    ByRef OutSummary As String, _
    ByRef OutContextText As String, _
    ByRef OutStepCount As Long _
) As Boolean
    On Error GoTo ErrHandler

    Dim cacheKey As String
    Dim cachedArr As Variant
    Dim issueJson As String
    Dim stepsJson As String
    Dim issueId As String
    Dim summaryText As String
    Dim descText As String
    Dim scenarioText As String
    Dim subScenarioText As String
    Dim formattedSteps As String
    Dim stepCount As Long
    Dim ctx As String

    FetchTestCaseAndSteps = False
    IssueKey = UCase$(Trim$(IssueKey))
    If IssueKey = "" Or Trim$(JiraUrl) = "" Then Exit Function
    If Right$(JiraUrl, 1) = "/" Then JiraUrl = Left$(JiraUrl, Len(JiraUrl) - 1)

    If gStepsCache Is Nothing Then
        Set gStepsCache = CreateObject("Scripting.Dictionary")
        gStepsCache.CompareMode = vbTextCompare
    End If

    cacheKey = IssueKey
    If gStepsCache.Exists(cacheKey) Then
        cachedArr = gStepsCache(cacheKey)
        OutSummary = CStr(cachedArr(0))
        OutContextText = CStr(cachedArr(1))
        OutStepCount = CLng(cachedArr(2))
        FetchTestCaseAndSteps = True
        Exit Function
    End If

    ' 1. Fetch Jira Issue fields (id, summary, description, scenario customfields)
    issueJson = JiraApiGetText( _
        JiraUrl & "/rest/api/latest/issue/" & IssueKey & "?fields=summary,description,customfield_18606,customfield_18608", _
        Username, Password)

    issueId = Trim$(KnownIssueId)
    If issueId = "" And issueJson <> "" Then
        issueId = ExtractFirstJsonString(issueJson, "id")
    End If

    summaryText = CleanPlainText(ExtractFirstJsonString(issueJson, "summary"))
    descText = Left$(CleanPlainText(ExtractFirstJsonString(issueJson, "description")), 600)
    scenarioText = Left$(CleanPlainText(ExtractFirstJsonString(issueJson, "customfield_18606")), 300)
    subScenarioText = Left$(CleanPlainText(ExtractFirstJsonString(issueJson, "customfield_18608")), 300)

    ' 2. Fetch Zephyr Test Steps via GET /rest/zapi/latest/teststep/{issueId}
    stepCount = 0
    formattedSteps = ""
    If issueId <> "" Then
        stepsJson = JiraApiGetText(JiraUrl & "/rest/zapi/latest/teststep/" & issueId, Username, Password)
        If stepsJson <> "" Then
            formattedSteps = ParseZephyrTestSteps(stepsJson, stepCount)
        End If
    End If

    ' Build compact, rich context block for the Vision LLM
    ctx = BuildTestCaseContextText(IssueKey, summaryText, scenarioText, subScenarioText, descText, formattedSteps, stepCount)

    OutSummary = summaryText
    OutContextText = ctx
    OutStepCount = stepCount
    gStepsCache(cacheKey) = Array(summaryText, ctx, stepCount, issueId)
    FetchTestCaseAndSteps = True
    Exit Function

ErrHandler:
    FetchTestCaseAndSteps = False
End Function

' -----------------------------------------------------------------------------
' Build Test Case Context from pre-fetched JQL fields + Zephyr Steps (saves 1 API call)
' -----------------------------------------------------------------------------
Public Function FetchZephyrStepsAndBuildContext( _
    ByVal JiraUrl As String, _
    ByVal Username As String, _
    ByVal Password As String, _
    ByVal IssueKey As String, _
    ByVal IssueId As String, _
    ByVal SummaryText As String, _
    ByVal DescText As String, _
    ByVal ScenarioText As String, _
    ByVal SubScenarioText As String, _
    ByRef OutContextText As String, _
    ByRef OutStepCount As Long _
) As Boolean
    On Error GoTo ErrHandler
    Dim stepsJson As String
    Dim formattedSteps As String
    Dim cacheKey As String
    Dim cachedArr As Variant

    FetchZephyrStepsAndBuildContext = False
    OutStepCount = 0
    formattedSteps = ""
    If Right$(JiraUrl, 1) = "/" Then JiraUrl = Left$(JiraUrl, Len(JiraUrl) - 1)

    cacheKey = UCase$(Trim$(IssueKey))
    If gStepsCache Is Nothing Then
        Set gStepsCache = CreateObject("Scripting.Dictionary")
        gStepsCache.CompareMode = vbTextCompare
    End If
    If cacheKey <> "" And gStepsCache.Exists(cacheKey) Then
        cachedArr = gStepsCache(cacheKey)
        OutContextText = CStr(cachedArr(1))
        OutStepCount = CLng(cachedArr(2))
        FetchZephyrStepsAndBuildContext = True
        Exit Function
    End If

    If Trim$(IssueId) <> "" Then
        stepsJson = JiraApiGetText(JiraUrl & "/rest/zapi/latest/teststep/" & Trim$(IssueId), Username, Password)
        If stepsJson <> "" Then
            formattedSteps = ParseZephyrTestSteps(stepsJson, OutStepCount)
        End If
    End If

    OutContextText = BuildTestCaseContextText( _
        IssueKey, CleanPlainText(SummaryText), Left$(CleanPlainText(ScenarioText), 300), _
        Left$(CleanPlainText(SubScenarioText), 300), Left$(CleanPlainText(DescText), 600), _
        formattedSteps, OutStepCount)
    If cacheKey <> "" Then gStepsCache(cacheKey) = Array(CleanPlainText(SummaryText), OutContextText, OutStepCount, IssueId)
    FetchZephyrStepsAndBuildContext = True
    Exit Function

ErrHandler:
    FetchZephyrStepsAndBuildContext = False
End Function

Public Function BuildTestCaseContextText( _
    ByVal IssueKey As String, _
    ByVal SummaryText As String, _
    ByVal ScenarioText As String, _
    ByVal SubScenarioText As String, _
    ByVal DescText As String, _
    ByVal FormattedSteps As String, _
    ByVal StepCount As Long _
) As String
    Dim ctx As String
    ctx = "Jira Test Case: " & IssueKey & vbCrLf
    If SummaryText <> "" Then ctx = ctx & "Summary: " & SummaryText & vbCrLf
    If ScenarioText <> "" Then ctx = ctx & "Scenario: " & ScenarioText & vbCrLf
    If SubScenarioText <> "" Then ctx = ctx & "Sub-Scenario: " & SubScenarioText & vbCrLf
    If DescText <> "" Then ctx = ctx & "Description: " & DescText & vbCrLf

    If StepCount > 0 Then
        ctx = ctx & "Test Steps (" & StepCount & " total):" & vbCrLf & FormattedSteps
    Else
        ctx = ctx & "Test Steps: (No structured Zephyr steps returned; evaluate against Summary/Scenario/Description above.)"
    End If

    If Len(ctx) > 3500 Then ctx = Left$(ctx, 3500) & vbCrLf & "...[truncated]"
    BuildTestCaseContextText = ctx
End Function

' -----------------------------------------------------------------------------
' Parse Zephyr /rest/zapi/latest/teststep/{issueId} JSON into numbered steps
' -----------------------------------------------------------------------------
Private Function ParseZephyrTestSteps(ByVal stepsJson As String, ByRef OutCount As Long) As String
    Dim pos As Long
    Dim nextPos As Long
    Dim stepBlock As String
    Dim stepAction As String
    Dim stepData As String
    Dim stepResult As String
    Dim sb As String
    Dim idx As Long

    OutCount = 0
    pos = InStr(1, stepsJson, """step""", vbTextCompare)
    Do While pos > 0 And idx < 40
        nextPos = InStr(pos + 6, stepsJson, """step""", vbTextCompare)
        If nextPos > 0 Then
            stepBlock = Mid$(stepsJson, pos, nextPos - pos)
        Else
            stepBlock = Mid$(stepsJson, pos)
        End If

        stepAction = CleanPlainText(ExtractFirstJsonString(stepBlock, "step"))
        stepData = CleanPlainText(ExtractFirstJsonString(stepBlock, "data"))
        stepResult = CleanPlainText(ExtractFirstJsonString(stepBlock, "result"))

        If stepAction <> "" Or stepResult <> "" Then
            idx = idx + 1
            sb = sb & "Step " & idx & ": " & Left$(stepAction, 220)
            If stepData <> "" Then sb = sb & " | Data: " & Left$(stepData, 100)
            If stepResult <> "" Then sb = sb & " | Expected: " & Left$(stepResult, 220)
            sb = sb & vbCrLf
        End If

        pos = nextPos
    Loop

    OutCount = idx
    ParseZephyrTestSteps = sb
End Function

' -----------------------------------------------------------------------------
' Resilient GET helper with 429 backoff
' -----------------------------------------------------------------------------
Private Function JiraApiGetText(ByVal url As String, ByVal Username As String, ByVal Password As String) As String
    On Error GoTo ErrHandler
    Dim http As Object
    Dim authToken As String
    Dim attempt As Long
    Dim waitSec As Long

    authToken = EncodeBase64(Username & ":" & Password)
    For attempt = 1 To 3
        If gJqlAuditCancelRequested Then Exit Function
        PaceJiraApiCall

        Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
        http.SetTimeouts 15000, 15000, 30000, 30000
        http.Open "GET", url, False
        http.setRequestHeader "Authorization", "Basic " & authToken
        http.setRequestHeader "Accept", "application/json"
        http.setRequestHeader "X-Atlassian-Token", "nocheck"
        http.Send

        If http.Status = 200 Then
            JiraApiGetText = http.ResponseText
            Set http = Nothing
            Exit Function
        End If

        If http.Status = 429 Then
            waitSec = ReadRetryAfterSeconds(http, attempt)
            Set http = Nothing
            If attempt < 3 Then
                If Not PauseWithCancelCheck(waitSec, "Zephyr teststep rate limit (HTTP 429) - retry " & attempt & "/3") Then Exit Function
            End If
        Else
            Set http = Nothing
            Exit Function
        End If
    Next attempt
    Exit Function

ErrHandler:
    Set http = Nothing
    JiraApiGetText = ""
End Function

' -----------------------------------------------------------------------------
' Safe JSON string extractor handling escaped quotes & unicode escapes
' -----------------------------------------------------------------------------
Public Function ExtractFirstJsonString(ByVal jsonText As String, ByVal keyName As String) As String
    Dim keyPos As Long
    Dim colonPos As Long
    Dim startQuote As Long
    Dim i As Long
    Dim ch As String
    Dim result As String

    keyPos = InStr(1, jsonText, """" & keyName & """", vbTextCompare)
    If keyPos = 0 Then Exit Function

    colonPos = InStr(keyPos + Len(keyName) + 2, jsonText, ":")
    If colonPos = 0 Then Exit Function

    startQuote = colonPos + 1
    Do While startQuote <= Len(jsonText) And (Mid$(jsonText, startQuote, 1) = " " Or Mid$(jsonText, startQuote, 1) = vbTab)
        startQuote = startQuote + 1
    Loop
    If startQuote > Len(jsonText) Or Mid$(jsonText, startQuote, 1) <> """" Then Exit Function

    i = startQuote + 1
    Do While i <= Len(jsonText)
        ch = Mid$(jsonText, i, 1)
        If ch = "\" And i < Len(jsonText) Then
            Dim nxt As String
            nxt = Mid$(jsonText, i + 1, 1)
            Select Case nxt
                Case """": result = result & """"
                Case "\": result = result & "\"
                Case "/": result = result & "/"
                Case "n": result = result & vbCrLf
                Case "r": result = result & ""
                Case "t": result = result & " "
                Case Else: result = result & nxt
            End Select
            i = i + 2
        ElseIf ch = """" Then
            Exit Do
        Else
            result = result & ch
            i = i + 1
        End If
    Loop

    ExtractFirstJsonString = result
End Function

Private Function CleanPlainText(ByVal rawText As String) As String
    Dim s As String
    s = rawText
    s = Replace$(s, "<br/>", " ")
    s = Replace$(s, "<br>", " ")
    s = Replace$(s, "<p>", " ")
    s = Replace$(s, "</p>", " ")
    s = Replace$(s, "&nbsp;", " ")
    s = Replace$(s, vbCrLf, " ")
    s = Replace$(s, vbCr, " ")
    s = Replace$(s, vbLf, " ")
    Do While InStr(1, s, "  ") > 0
        s = Replace$(s, "  ", " ")
    Loop
    CleanPlainText = Trim$(s)
End Function
