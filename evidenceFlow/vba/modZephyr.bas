Attribute VB_Name = "modZephyr"
Option Explicit

' =============================================================================
' modZephyr - Jira Issue ID & Zephyr Execution ID Lookup (Bulk Uploader)
' =============================================================================

Public Sub PauseSecondsZephyr(ByVal Seconds As Long)
    Dim EndTime As Date
    EndTime = DateAdd("s", Seconds, Now)
    Do While Now < EndTime
        DoEvents
    Loop
End Sub

Public Function GetIssueId(ByVal IssueKey As String) As String
    On Error GoTo ErrorHandler

    Dim Http As Object
    Dim JiraUrl As String
    Dim AuthToken As String
    Dim ResponseText As String

    JiraUrl = GetConfiguredJiraUrl()
    AuthToken = EncodeBase64(sUsernameInput & ":" & sPasswordInput)

    Set Http = CreateObject("WinHttp.WinHttpRequest.5.1")
    Http.SetTimeouts 15000, 15000, 30000, 30000
    Http.Open "GET", JiraUrl & "/rest/api/latest/issue/" & Trim$(IssueKey), False
    Http.setRequestHeader "Authorization", "Basic " & AuthToken
    Http.setRequestHeader "Accept", "application/json"

    PauseSecondsZephyr 1
    Http.Send

    If Http.Status <> 200 Then
        GetIssueId = ""
        Set Http = Nothing
        Exit Function
    End If

    ResponseText = Http.ResponseText
    Set Http = Nothing
    GetIssueId = ExtractJsonValue(ResponseText, "id")
    Exit Function

ErrorHandler:
    Set Http = Nothing
    GetIssueId = ""
End Function

Public Function ExtractJsonValue(ByVal JsonText As String, ByVal KeyName As String) As String
    Dim StartPos As Long
    Dim EndPos As Long
    Dim SearchKey As String

    SearchKey = """" & KeyName & """:"""
    StartPos = InStr(1, JsonText, SearchKey, vbTextCompare)
    If StartPos = 0 Then Exit Function

    StartPos = StartPos + Len(SearchKey)
    EndPos = InStr(StartPos, JsonText, """")
    If EndPos = 0 Then Exit Function

    ExtractJsonValue = Mid$(JsonText, StartPos, EndPos - StartPos)
End Function

Public Function GetExecutionId(ByVal IssueId As String) As String
    On Error GoTo ErrorHandler

    Dim Http As Object
    Dim JiraUrl As String
    Dim AuthToken As String
    Dim RequestUrl As String
    Dim ResponseText As String
    Dim RetryCount As Long

    JiraUrl = GetConfiguredJiraUrl()
    AuthToken = EncodeBase64(sUsernameInput & ":" & sPasswordInput)
    RequestUrl = JiraUrl & "/rest/zapi/latest/execution?issueId=" & Trim$(IssueId)

    For RetryCount = 1 To 4
        Set Http = CreateObject("WinHttp.WinHttpRequest.5.1")
        Http.SetTimeouts 15000, 15000, 30000, 30000
        Http.Open "GET", RequestUrl, False
        Http.setRequestHeader "Authorization", "Basic " & AuthToken
        Http.setRequestHeader "Accept", "application/json"
        Http.setRequestHeader "X-Atlassian-Token", "nocheck"

        PauseSecondsZephyr 1
        Http.Send

        If Http.Status = 200 Then
            ResponseText = Http.ResponseText
            Set Http = Nothing
            If InStr(1, ResponseText, "Rate limit exceeded", vbTextCompare) > 0 Then
                GetExecutionId = "RATE_LIMIT"
                Exit Function
            End If
            GetExecutionId = ExtractExecutionId(ResponseText)
            Exit Function
        End If

        If Http.Status = 429 Then
            Application.StatusBar = "Zephyr rate limited. Retry " & RetryCount & " of 4 (waiting 45s)..."
            DoEvents
            Set Http = Nothing
            PauseSecondsZephyr 45
        Else
            Set Http = Nothing
            GetExecutionId = ""
            Exit Function
        End If
    Next RetryCount

    GetExecutionId = "RATE_LIMIT"
    Exit Function

ErrorHandler:
    Set Http = Nothing
    GetExecutionId = ""
End Function

Public Function ExtractExecutionId(ByVal JsonText As String) As String
    Dim ExecPos As Long
    Dim IdPos As Long
    Dim EndPos As Long

    ExecPos = InStr(1, JsonText, """executions""", vbTextCompare)
    If ExecPos = 0 Then Exit Function

    IdPos = InStr(ExecPos, JsonText, """id"":", vbTextCompare)
    If IdPos = 0 Then Exit Function

    IdPos = IdPos + 5
    Do While IdPos <= Len(JsonText) And Mid$(JsonText, IdPos, 1) = " "
        IdPos = IdPos + 1
    Loop

    EndPos = IdPos
    Do While EndPos <= Len(JsonText) And Mid$(JsonText, EndPos, 1) Like "#"
        EndPos = EndPos + 1
    Loop

    If EndPos <= IdPos Then Exit Function
    ExtractExecutionId = Mid$(JsonText, IdPos, EndPos - IdPos)
End Function
