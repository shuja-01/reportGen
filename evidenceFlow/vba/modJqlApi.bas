Attribute VB_Name = "modJqlApi"
Option Explicit

' =============================================================================
' modJqlApi - Jira JQL Search & Jira/Zephyr Attachment Discovery + Download
' Built strictly on Windows WinHTTP + ADODB.Stream (zero third-party tools).
' JSON parsing & filename utilities live in modJqlJson.bas.
' =============================================================================

Public Function SearchJiraIssuesByJql( _
    ByVal JiraUrl As String, _
    ByVal Username As String, _
    ByVal Password As String, _
    ByVal JqlQuery As String, _
    ByVal MaxIssues As Long, _
    ByRef OutIssues As Collection, _
    ByRef OutTotalMatched As Long, _
    ByRef OutErrorMsg As String _
) As Boolean
    On Error GoTo ErrHandler

    Dim startAt As Long
    Dim pageSize As Long
    Dim reqBody As String
    Dim respText As String
    Dim httpStatus As Long
    Dim issuesArrJson As String
    Dim issueObjs As Collection
    Dim issueRaw As Variant
    Dim issueDict As Object
    Dim totalVal As String

    SearchJiraIssuesByJql = False
    Set OutIssues = New Collection
    OutTotalMatched = 0
    OutErrorMsg = ""

    If Right$(JiraUrl, 1) = "/" Then JiraUrl = Left$(JiraUrl, Len(JiraUrl) - 1)

    ' MaxIssues <= 0 means ALL (paginate until every matching Jira issue is fetched)
    startAt = 0
    Do While (MaxIssues <= 0) Or (OutIssues.Count < MaxIssues)
        If MaxIssues <= 0 Then
            pageSize = 50
        Else
            pageSize = MaxIssues - OutIssues.Count
            If pageSize > 50 Then pageSize = 50
        End If

        reqBody = "{""jql"":""" & EscapeManualJson(Trim$(JqlQuery)) & """," & _
                  """startAt"":" & startAt & "," & _
                  """maxResults"":" & pageSize & "," & _
                  """fields"":[""summary"",""description"",""attachment"",""customfield_18606"",""customfield_18608""]}"

        Application.StatusBar = "JQL Audit: Searching Jira issues (fetched " & OutIssues.Count & ")..."
        DoEvents

        If Not JqlHttpRequest("POST", JiraUrl & "/rest/api/latest/search", Username, Password, reqBody, httpStatus, respText) Then
            OutErrorMsg = "Network error calling Jira /rest/api/latest/search."
            Exit Function
        End If

        If httpStatus <> 200 Then
            OutErrorMsg = "Jira JQL search failed (HTTP " & httpStatus & "): " & Left$(respText, 300)
            Exit Function
        End If

        totalVal = ExtractFirstJsonNumberOrString(respText, "total")
        If IsNumeric(totalVal) Then OutTotalMatched = CLng(totalVal)

        issuesArrJson = ExtractJsonBalanced(respText, "issues", "[", "]")
        If issuesArrJson = "" Then Exit Do

        Set issueObjs = SplitTopLevelJsonObjects(issuesArrJson)
        If issueObjs.Count = 0 Then Exit Do

        For Each issueRaw In issueObjs
            Set issueDict = ParseJiraIssueObject(CStr(issueRaw))
            If Not issueDict Is Nothing Then
                If CStr(issueDict("key")) <> "" Then OutIssues.Add issueDict
            End If
            If MaxIssues > 0 And OutIssues.Count >= MaxIssues Then Exit For
        Next issueRaw

        startAt = startAt + issueObjs.Count
        If OutTotalMatched > 0 And startAt >= OutTotalMatched Then Exit Do
        If issueObjs.Count < pageSize Then Exit Do
    Loop

    SearchJiraIssuesByJql = True
    Exit Function

ErrHandler:
    OutErrorMsg = "JQL search error: " & Err.Description
    SearchJiraIssuesByJql = False
End Function

' -----------------------------------------------------------------------------
' Fetch Zephyr Execution IDs for a Jira Issue ID (returns up to MaxExecs IDs)
' -----------------------------------------------------------------------------
Public Function FetchZephyrExecutionsForIssue( _
    ByVal JiraUrl As String, _
    ByVal Username As String, _
    ByVal Password As String, _
    ByVal IssueId As String, _
    Optional ByVal MaxExecs As Long = 3 _
) As Collection
    Dim res As New Collection
    On Error GoTo CleanExit

    Dim httpStatus As Long
    Dim respText As String
    Dim execArrJson As String
    Dim execObjs As Collection
    Dim obj As Variant
    Dim execId As String

    If Trim$(IssueId) = "" Then GoTo CleanExit
    If Right$(JiraUrl, 1) = "/" Then JiraUrl = Left$(JiraUrl, Len(JiraUrl) - 1)

    If Not JqlHttpRequest("GET", JiraUrl & "/rest/zapi/latest/execution?issueId=" & Trim$(IssueId), _
                          Username, Password, "", httpStatus, respText) Then GoTo CleanExit
    If httpStatus <> 200 Then GoTo CleanExit

    execArrJson = ExtractJsonBalanced(respText, "executions", "[", "]")
    If execArrJson = "" Then GoTo CleanExit

    Set execObjs = SplitTopLevelJsonObjects(execArrJson)
    For Each obj In execObjs
        If res.Count >= MaxExecs Then Exit For
        execId = ExtractFirstJsonNumberOrString(CStr(obj), "id")
        If execId <> "" Then res.Add execId
    Next obj

CleanExit:
    Set FetchZephyrExecutionsForIssue = res
End Function

' -----------------------------------------------------------------------------
' Fetch Zephyr Attachments for an Execution or TestStepResult entity
' -----------------------------------------------------------------------------
Public Function FetchZephyrEntityAttachments( _
    ByVal JiraUrl As String, _
    ByVal Username As String, _
    ByVal Password As String, _
    ByVal EntityId As String, _
    ByVal EntityType As String, _
    ByVal DisplayExecId As String _
) As Collection
    Dim res As New Collection
    On Error GoTo CleanExit

    Dim httpStatus As Long
    Dim respText As String
    Dim dataArrJson As String
    Dim attObjs As Collection
    Dim obj As Variant
    Dim att As Object
    Dim fId As String
    Dim fName As String
    Dim fSizeStr As String

    If Trim$(EntityId) = "" Then GoTo CleanExit
    If Right$(JiraUrl, 1) = "/" Then JiraUrl = Left$(JiraUrl, Len(JiraUrl) - 1)

    If Not JqlHttpRequest("GET", JiraUrl & "/rest/zapi/latest/attachment/attachmentsByEntity?entityId=" & _
                          Trim$(EntityId) & "&entityType=" & UCase$(Trim$(EntityType)), _
                          Username, Password, "", httpStatus, respText) Then GoTo CleanExit
    If httpStatus <> 200 Then GoTo CleanExit

    dataArrJson = ExtractJsonBalanced(respText, "data", "[", "]")
    If dataArrJson = "" Then GoTo CleanExit

    Set attObjs = SplitTopLevelJsonObjects(dataArrJson)
    For Each obj In attObjs
        fId = ExtractFirstJsonNumberOrString(CStr(obj), "fileId")
        If fId = "" Then fId = ExtractFirstJsonNumberOrString(CStr(obj), "id")
        fName = ExtractFirstJsonString(CStr(obj), "fileName")
        If fName = "" Then fName = ExtractFirstJsonString(CStr(obj), "name")
        fSizeStr = ExtractFirstJsonNumberOrString(CStr(obj), "fileSize")
        If fSizeStr = "" Then fSizeStr = ExtractFirstJsonNumberOrString(CStr(obj), "size")

        If fId <> "" And fName <> "" Then
            Set att = CreateObject("Scripting.Dictionary")
            att("source") = IIf(UCase$(EntityType) = "EXECUTION", "Zephyr Execution", "Zephyr Step Result")
            att("execId") = DisplayExecId
            att("fileId") = fId
            att("fileName") = fName
            att("fileSize") = IIf(IsNumeric(fSizeStr), CDbl(Val(fSizeStr)), 0#)
            att("downloadUrl") = ExtractFirstJsonString(CStr(obj), "url")
            att("isZephyr") = True
            res.Add att
        End If
    Next obj

CleanExit:
    Set FetchZephyrEntityAttachments = res
End Function

' -----------------------------------------------------------------------------
' Fetch Zephyr Step Result Attachments for an Execution ID (optional deep check)
' -----------------------------------------------------------------------------
Public Function FetchZephyrStepResultAttachments( _
    ByVal JiraUrl As String, _
    ByVal Username As String, _
    ByVal Password As String, _
    ByVal ExecutionId As String _
) As Collection
    Dim res As New Collection
    On Error GoTo CleanExit

    Dim httpStatus As Long
    Dim respText As String
    Dim srObjs As Collection
    Dim srObj As Variant
    Dim srId As String
    Dim srAtts As Collection
    Dim attItem As Variant
    Dim checkedCount As Long

    If Trim$(ExecutionId) = "" Then GoTo CleanExit
    If Right$(JiraUrl, 1) = "/" Then JiraUrl = Left$(JiraUrl, Len(JiraUrl) - 1)

    If Not JqlHttpRequest("GET", JiraUrl & "/rest/zapi/latest/stepResult?executionId=" & Trim$(ExecutionId), _
                          Username, Password, "", httpStatus, respText) Then GoTo CleanExit
    If httpStatus <> 200 Then GoTo CleanExit

    Set srObjs = SplitTopLevelJsonObjects(respText)
    checkedCount = 0
    For Each srObj In srObjs
        If checkedCount >= 15 Then Exit For
        srId = ExtractFirstJsonNumberOrString(CStr(srObj), "id")
        If srId <> "" Then
            checkedCount = checkedCount + 1
            Set srAtts = FetchZephyrEntityAttachments(JiraUrl, Username, Password, srId, "TESTSTEPRESULT", ExecutionId)
            For Each attItem In srAtts
                res.Add attItem
            Next attItem
        End If
    Next srObj

CleanExit:
    Set FetchZephyrStepResultAttachments = res
End Function

' -----------------------------------------------------------------------------
' Download Attachment Binary to Local Temp File (with Zephyr endpoint fallbacks)
' -----------------------------------------------------------------------------
Public Function DownloadAttachmentToFile( _
    ByVal JiraUrl As String, _
    ByVal Username As String, _
    ByVal Password As String, _
    ByVal AttInfo As Object, _
    ByVal DestPath As String, _
    ByRef OutFailReason As String _
) As Boolean
    Dim urls As New Collection
    Dim rawUrl As String
    Dim fId As String
    Dim fName As String
    Dim isZeph As Boolean
    Dim uItem As Variant
    Dim candidateUrl As String
    Dim lastErr As String

    DownloadAttachmentToFile = False
    OutFailReason = ""
    If Right$(JiraUrl, 1) = "/" Then JiraUrl = Left$(JiraUrl, Len(JiraUrl) - 1)

    rawUrl = Trim$(CStr(AttInfo("downloadUrl")))
    fId = Trim$(CStr(AttInfo("fileId")))
    fName = Trim$(CStr(AttInfo("fileName")))
    isZeph = CBool(AttInfo("isZephyr"))

    If rawUrl <> "" Then
        If Left$(rawUrl, 1) = "/" Then rawUrl = JiraUrl & rawUrl
        urls.Add rawUrl
    End If

    If isZeph And fId <> "" Then
        urls.Add JiraUrl & "/rest/zapi/latest/attachment/" & fId & "/file"
        urls.Add JiraUrl & "/rest/zapi/latest/attachment/" & fId
        urls.Add JiraUrl & "/plugins/servlet/schedule/viewAttachmentDialog?id=" & fId & "&name=" & UrlEncodeComponent(fName)
    End If

    lastErr = "No download URL available"
    For Each uItem In urls
        candidateUrl = CStr(uItem)
        If TryDownloadBinaryUrl(candidateUrl, Username, Password, fName, DestPath, lastErr) Then
            DownloadAttachmentToFile = True
            Exit Function
        End If
    Next uItem

    OutFailReason = lastErr
End Function

Private Function TryDownloadBinaryUrl( _
    ByVal Url As String, _
    ByVal Username As String, _
    ByVal Password As String, _
    ByVal FileName As String, _
    ByVal DestPath As String, _
    ByRef OutErr As String _
) As Boolean
    On Error GoTo ErrHandler
    Dim http As Object
    Dim stm As Object
    Dim authToken As String
    Dim cType As String
    Dim ext As String
    Dim bodyVar As Variant
    Dim bytes() As Byte
    Dim headTxt As String
    Dim lb As Long
    Dim ub As Long
    Dim maxPeek As Long
    Dim k As Long

    TryDownloadBinaryUrl = False
    authToken = EncodeBase64(Username & ":" & Password)

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.SetTimeouts 15000, 20000, 90000, 90000
    http.Open "GET", Url, False
    http.setRequestHeader "Authorization", "Basic " & authToken
    http.setRequestHeader "Accept", "*/*"
    http.setRequestHeader "X-Atlassian-Token", "nocheck"
    http.Send

    If http.Status <> 200 Then
        OutErr = "HTTP " & http.Status & " downloading attachment"
        GoTo CleanExit
    End If

    On Error Resume Next
    cType = LCase$(http.getResponseHeader("Content-Type"))
    On Error GoTo ErrHandler

    bodyVar = http.ResponseBody
    If Not IsArray(bodyVar) Then
        OutErr = "Empty non-binary response"
        GoTo CleanExit
    End If
    bytes = bodyVar
    lb = LBound(bytes)
    ub = UBound(bytes)
    If ub < lb Then
        OutErr = "Empty 0-byte response"
        GoTo CleanExit
    End If

    ext = LCase$(GetFileExtension(FileName))
    If ext <> "html" And ext <> "htm" And ext <> "xml" Then
        If InStr(1, cType, "text/html", vbTextCompare) > 0 Then
            OutErr = "Received HTML page instead of attachment binary"
            GoTo CleanExit
        End If
        maxPeek = lb + 79
        If maxPeek > ub Then maxPeek = ub
        headTxt = ""
        For k = lb To maxPeek
            If bytes(k) >= 32 And bytes(k) <= 126 Then headTxt = headTxt & Chr$(bytes(k))
        Next k
        headTxt = LCase$(headTxt)
        If InStr(1, headTxt, "<!doctype html") > 0 Or InStr(1, headTxt, "<html") > 0 Then
            OutErr = "Received HTML login/error page instead of file"
            GoTo CleanExit
        End If
    End If

    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1
    stm.Open
    stm.Write bytes
    stm.SaveToFile DestPath, 2
    stm.Close
    Set stm = Nothing

    TryDownloadBinaryUrl = (Dir$(DestPath) <> "" And FileLen(DestPath) > 0)

CleanExit:
    On Error Resume Next
    If Not stm Is Nothing Then stm.Close
    Set stm = Nothing
    Set http = Nothing
    Exit Function

ErrHandler:
    OutErr = "Download error: " & Err.Description
    TryDownloadBinaryUrl = False
    Resume CleanExit
End Function

' -----------------------------------------------------------------------------
' Resilient WinHTTP GET/POST Helper with Automatic 429 Rate-Limit Backoff
' -----------------------------------------------------------------------------
Private Function JqlHttpRequest( _
    ByVal Method As String, _
    ByVal Url As String, _
    ByVal Username As String, _
    ByVal Password As String, _
    ByVal JsonBody As String, _
    ByRef OutStatus As Long, _
    ByRef OutText As String _
) As Boolean
    On Error GoTo ErrHandler
    Dim http As Object
    Dim authToken As String
    Dim attempt As Long

    JqlHttpRequest = False
    OutStatus = 0
    OutText = ""
    authToken = EncodeBase64(Username & ":" & Password)

    For attempt = 1 To 3
        Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
        http.SetTimeouts 15000, 20000, 60000, 60000
        http.Open UCase$(Method), Url, False
        http.setRequestHeader "Authorization", "Basic " & authToken
        http.setRequestHeader "Accept", "application/json"
        http.setRequestHeader "X-Atlassian-Token", "nocheck"
        If UCase$(Method) = "POST" Then
            http.setRequestHeader "Content-Type", "application/json"
            http.Send JsonBody
        Else
            http.Send
        End If

        OutStatus = http.Status
        OutText = http.ResponseText
        Set http = Nothing

        If OutStatus <> 429 Then
            JqlHttpRequest = True
            Exit Function
        End If

        Application.StatusBar = "Jira/Zephyr rate limited (HTTP 429). Waiting 30s (retry " & attempt & "/3)..."
        DoEvents
        PauseSeconds 30
    Next attempt

    JqlHttpRequest = True
    Exit Function

ErrHandler:
    Set http = Nothing
    JqlHttpRequest = False
End Function
