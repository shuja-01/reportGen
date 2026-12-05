Attribute VB_Name = "modManualApi"
Option Explicit

' =============================================================================
' modManualApi - Jira & Zephyr API Helpers for Live Manual Test Execution
' =============================================================================

Public Sub ManualPauseSeconds(ByVal Seconds As Long)
    Dim EndTime As Date
    EndTime = DateAdd("s", Seconds, Now)
    Do While Now < EndTime
        DoEvents
    Loop
End Sub

Public Function ManualEncodeBase64(ByVal PlainText As String) As String
    On Error GoTo ErrorHandler
    Dim DataBytes() As Byte
    Dim XmlDoc As Object
    Dim XmlNode As Object

    DataBytes = StrConv(PlainText, vbFromUnicode)
    Set XmlDoc = CreateObject("MSXML2.DOMDocument")
    Set XmlNode = XmlDoc.createElement("base64")
    XmlNode.DataType = "bin.base64"
    XmlNode.nodeTypedValue = DataBytes

    ManualEncodeBase64 = Replace$(Replace$(XmlNode.text, vbCr, ""), vbLf, "")

CleanExit:
    Set XmlNode = Nothing
    Set XmlDoc = Nothing
    Exit Function
ErrorHandler:
    ManualEncodeBase64 = ""
    Resume CleanExit
End Function

Public Function EscapeManualJson(ByVal InputText As String) As String
    InputText = Replace$(InputText, "\", "\\")
    InputText = Replace$(InputText, """", "\""")
    InputText = Replace$(InputText, vbCrLf, "\n")
    InputText = Replace$(InputText, vbCr, "\n")
    InputText = Replace$(InputText, vbLf, "\n")
    InputText = Replace$(InputText, vbTab, "\t")
    EscapeManualJson = InputText
End Function

Public Function ManualExtractJsonValue(ByVal JsonText As String, ByVal KeyName As String) As String
    Dim KeyPosition As Long
    Dim StartPosition As Long
    Dim EndPosition As Long
    Dim SearchKey As String

    SearchKey = """" & KeyName & """:"""
    KeyPosition = InStr(1, JsonText, SearchKey, vbTextCompare)
    If KeyPosition = 0 Then Exit Function

    StartPosition = KeyPosition + Len(SearchKey)
    EndPosition = InStr(StartPosition, JsonText, """")
    If EndPosition = 0 Then Exit Function

    ManualExtractJsonValue = Mid$(JsonText, StartPosition, EndPosition - StartPosition)
End Function

Public Function ManualExtractExecutionId(ByVal JsonText As String) As String
    Dim ExecutionsPosition As Long
    Dim IdPosition As Long
    Dim EndPosition As Long

    ExecutionsPosition = InStr(1, JsonText, """executions""", vbTextCompare)
    If ExecutionsPosition = 0 Then Exit Function

    IdPosition = InStr(ExecutionsPosition, JsonText, """id"":", vbTextCompare)
    If IdPosition = 0 Then Exit Function

    IdPosition = IdPosition + 5
    Do While IdPosition <= Len(JsonText) And Mid$(JsonText, IdPosition, 1) = " "
        IdPosition = IdPosition + 1
    Loop

    EndPosition = IdPosition
    Do While EndPosition <= Len(JsonText) And Mid$(JsonText, EndPosition, 1) Like "#"
        EndPosition = EndPosition + 1
    Loop

    If EndPosition <= IdPosition Then Exit Function
    ManualExtractExecutionId = Mid$(JsonText, IdPosition, EndPosition - IdPosition)
End Function

' -----------------------------------------------------------------------------
' Get Numeric Jira Issue ID for Manual Execution
' -----------------------------------------------------------------------------
Public Function GetManualIssueId( _
    ByVal JiraUrl As String, _
    ByVal Username As String, _
    ByVal Password As String, _
    ByVal IssueKey As String _
) As String
    On Error GoTo ErrorHandler

    Dim Http As Object
    Dim RequestUrl As String
    Dim AuthToken As String
    Dim RetryCount As Long
    Dim HttpStatus As Long
    Dim ResponseText As String

    JiraUrl = Trim$(JiraUrl)
    IssueKey = Trim$(IssueKey)
    If Right$(JiraUrl, 1) = "/" Then JiraUrl = Left$(JiraUrl, Len(JiraUrl) - 1)

    RequestUrl = JiraUrl & "/rest/api/latest/issue/" & IssueKey
    AuthToken = ManualEncodeBase64(Username & ":" & Password)

    For RetryCount = 1 To 3
        Set Http = CreateObject("WinHttp.WinHttpRequest.5.1")
        Http.SetTimeouts 15000, 15000, 30000, 30000
        Http.Open "GET", RequestUrl, False
        Http.setRequestHeader "Authorization", "Basic " & AuthToken
        Http.setRequestHeader "Accept", "application/json"
        Http.setRequestHeader "X-Atlassian-Token", "nocheck"

        ManualPauseSeconds 1
        Http.Send

        HttpStatus = Http.Status
        ResponseText = Http.ResponseText
        Set Http = Nothing

        If HttpStatus = 200 Then
            GetManualIssueId = ManualExtractJsonValue(ResponseText, "id")
            Exit Function
        End If

        If HttpStatus = 429 Then
            Application.StatusBar = "Jira rate limit reached. Retry " & RetryCount & " of 3..."
            DoEvents
            ManualPauseSeconds 30
        Else
            Exit Function
        End If
    Next RetryCount

    GetManualIssueId = "RATE_LIMIT"
    Exit Function

ErrorHandler:
    Set Http = Nothing
    GetManualIssueId = ""
End Function

' -----------------------------------------------------------------------------
' Get Zephyr Execution ID for Manual Execution
' -----------------------------------------------------------------------------
Public Function GetManualExecutionId( _
    ByVal JiraUrl As String, _
    ByVal Username As String, _
    ByVal Password As String, _
    ByVal IssueId As String _
) As String
    On Error GoTo ErrorHandler

    Dim Http As Object
    Dim RequestUrl As String
    Dim AuthToken As String
    Dim RetryCount As Long
    Dim HttpStatus As Long
    Dim ResponseText As String

    JiraUrl = Trim$(JiraUrl)
    IssueId = Trim$(IssueId)
    If Right$(JiraUrl, 1) = "/" Then JiraUrl = Left$(JiraUrl, Len(JiraUrl) - 1)

    RequestUrl = JiraUrl & "/rest/zapi/latest/execution?issueId=" & IssueId
    AuthToken = ManualEncodeBase64(Username & ":" & Password)

    For RetryCount = 1 To 3
        Set Http = CreateObject("WinHttp.WinHttpRequest.5.1")
        Http.SetTimeouts 15000, 15000, 30000, 30000
        Http.Open "GET", RequestUrl, False
        Http.setRequestHeader "Authorization", "Basic " & AuthToken
        Http.setRequestHeader "Accept", "application/json"
        Http.setRequestHeader "X-Atlassian-Token", "nocheck"

        ManualPauseSeconds 1
        Http.Send

        HttpStatus = Http.Status
        ResponseText = Http.ResponseText
        Set Http = Nothing

        If HttpStatus = 200 Then
            If InStr(1, ResponseText, "Rate limit exceeded", vbTextCompare) > 0 Then
                GetManualExecutionId = "RATE_LIMIT"
                Exit Function
            End If
            GetManualExecutionId = ManualExtractExecutionId(ResponseText)
            Exit Function
        End If

        If HttpStatus = 429 Then
            Application.StatusBar = "Zephyr rate limit reached. Retry " & RetryCount & " of 3..."
            DoEvents
            ManualPauseSeconds 30
        Else
            Exit Function
        End If
    Next RetryCount

    GetManualExecutionId = "RATE_LIMIT"
    Exit Function

ErrorHandler:
    Set Http = Nothing
    GetManualExecutionId = ""
End Function

' -----------------------------------------------------------------------------
' Update Manual Execution Status (1 = PASS, 2 = FAIL) & Optional Comment
' -----------------------------------------------------------------------------
Public Function UpdateManualExecutionStatus( _
    ByVal StatusId As Long, _
    ByVal ExecutionComment As String _
) As Boolean
    On Error GoTo ErrorHandler

    Dim Http As Object
    Dim RequestUrl As String
    Dim RequestBody As String
    Dim AuthToken As String
    Dim HttpStatus As Long
    Dim ResponseText As String
    Dim RetryCount As Long

    UpdateManualExecutionStatus = False

    If Trim$(gManualJiraUrl) = "" Or Trim$(gManualUsername) = "" Or Trim$(gManualPassword) = "" Or Trim$(gManualExecutionId) = "" Then
        MsgBox "Manual execution session credentials or Execution ID are missing.", vbExclamation, "EvidenceFlow"
        Exit Function
    End If

    If StatusId <> 1 And StatusId <> 2 Then
        MsgBox "Invalid execution status. Only 1 (PASS) or 2 (FAIL) are supported.", vbExclamation, "EvidenceFlow"
        Exit Function
    End If

    AuthToken = ManualEncodeBase64(gManualUsername & ":" & gManualPassword)
    RequestUrl = gManualJiraUrl & "/rest/zapi/latest/execution/" & Trim$(gManualExecutionId) & "/execute"
    RequestBody = "{""status"":" & CStr(StatusId) & ",""comment"":""" & EscapeManualJson(Trim$(ExecutionComment)) & """}"

    For RetryCount = 1 To 3
        Set Http = CreateObject("WinHttp.WinHttpRequest.5.1")
        Http.SetTimeouts 15000, 15000, 30000, 30000
        Http.Open "PUT", RequestUrl, False
        Http.setRequestHeader "Authorization", "Basic " & AuthToken
        Http.setRequestHeader "Content-Type", "application/json"
        Http.setRequestHeader "Accept", "application/json"
        Http.setRequestHeader "X-Atlassian-Token", "nocheck"

        Application.StatusBar = "EvidenceFlow: updating execution status..."
        DoEvents
        ManualPauseSeconds 1
        Http.Send RequestBody

        HttpStatus = Http.Status
        ResponseText = Http.ResponseText
        Set Http = Nothing

        If HttpStatus = 200 Then
            UpdateManualExecutionStatus = True
            Exit For
        End If

        If HttpStatus = 429 Then
            Application.StatusBar = "EvidenceFlow: status update rate limited. Retry " & RetryCount & " of 3..."
            DoEvents
            ManualPauseSeconds 30
        Else
            Exit For
        End If
    Next RetryCount

    Application.StatusBar = False
    If Not UpdateManualExecutionStatus Then
        MsgBox "The execution status could not be updated." & vbCrLf & vbCrLf & _
               "HTTP Status: " & HttpStatus & vbCrLf & Left$(ResponseText, 300), vbCritical, "EvidenceFlow"
    End If

CleanExit:
    Set Http = Nothing
    Application.StatusBar = False
    Exit Function

ErrorHandler:
    UpdateManualExecutionStatus = False
    MsgBox "The execution status could not be updated." & vbCrLf & Err.Description, vbCritical, "EvidenceFlow"
    Resume CleanExit
End Function
