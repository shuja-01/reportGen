Attribute VB_Name = "modJqlApi"
Option Explicit

' =============================================================================
' modJqlApi - Jira JQL Search & Jira/Zephyr Attachment Discovery + Download
' Built strictly on Windows WinHTTP + ADODB.Stream (zero third-party tools).
' JSON parsing & filename utilities live in modJqlJson.bas.
' =============================================================================

Private gWorkingZephUrlPattern As Long ' 0=auto, 1=/file, 2=direct, 3=servlet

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

' (FetchZephyrStepResultAttachments lives in modZqlApi.bas)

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
    Dim patIds As New Collection
    Dim rawUrl As String
    Dim fId As String
    Dim fName As String
    Dim isZeph As Boolean
    Dim idx As Long
    Dim candidateUrl As String
    Dim lastErr As String
    Dim firstErr As String
    Dim httpCode As Long

    DownloadAttachmentToFile = False
    OutFailReason = ""
    If Right$(JiraUrl, 1) = "/" Then JiraUrl = Left$(JiraUrl, Len(JiraUrl) - 1)

    rawUrl = Trim$(CStr(AttInfo("downloadUrl")))
    fId = Trim$(CStr(AttInfo("fileId")))
    fName = Trim$(CStr(AttInfo("fileName")))
    isZeph = CBool(AttInfo("isZephyr"))

    If rawUrl <> "" Then
        If Left$(rawUrl, 1) = "/" Then rawUrl = JiraUrl & rawUrl
        urls.Add rawUrl: patIds.Add 0&
    End If

    If isZeph And fId <> "" Then
        If gWorkingZephUrlPattern = 2 Then
            urls.Add JiraUrl & "/rest/zapi/latest/attachment/" & fId: patIds.Add 2&
            urls.Add JiraUrl & "/rest/zapi/latest/attachment/" & fId & "/file": patIds.Add 1&
            urls.Add JiraUrl & "/plugins/servlet/schedule/viewAttachmentDialog?id=" & fId & "&name=" & UrlEncodeComponent(fName): patIds.Add 3&
        ElseIf gWorkingZephUrlPattern = 3 Then
            urls.Add JiraUrl & "/plugins/servlet/schedule/viewAttachmentDialog?id=" & fId & "&name=" & UrlEncodeComponent(fName): patIds.Add 3&
            urls.Add JiraUrl & "/rest/zapi/latest/attachment/" & fId & "/file": patIds.Add 1&
        Else
            urls.Add JiraUrl & "/rest/zapi/latest/attachment/" & fId & "/file": patIds.Add 1&
            If gWorkingZephUrlPattern = 0 Then
                urls.Add JiraUrl & "/rest/zapi/latest/attachment/" & fId: patIds.Add 2&
                urls.Add JiraUrl & "/plugins/servlet/schedule/viewAttachmentDialog?id=" & fId & "&name=" & UrlEncodeComponent(fName): patIds.Add 3&
            End If
        End If
    End If

    firstErr = ""
    lastErr = "No download URL available"
    For idx = 1 To urls.Count
        If gJqlAuditCancelRequested Then
            OutFailReason = "Cancelled by user"
            Exit Function
        End If
        candidateUrl = CStr(urls(idx))
        httpCode = 0
        If TryDownloadBinaryUrl(candidateUrl, Username, Password, fName, DestPath, httpCode, lastErr) Then
            If CLng(patIds(idx)) > 0 Then gWorkingZephUrlPattern = CLng(patIds(idx))
            DownloadAttachmentToFile = True
            Exit Function
        End If
        If firstErr = "" Then firstErr = lastErr
        ' Never mask a rate limit (429), auth error (401/403), or cancel with fallback 404s
        If httpCode = 429 Or httpCode = 401 Or httpCode = 403 Or gJqlAuditCancelRequested Then Exit For
    Next idx

    OutFailReason = IIf(firstErr <> "", firstErr, lastErr)
End Function

Private Function TryDownloadBinaryUrl( _
    ByVal Url As String, _
    ByVal Username As String, _
    ByVal Password As String, _
    ByVal FileName As String, _
    ByVal DestPath As String, _
    ByRef OutHttpCode As Long, _
    ByRef OutErr As String _
) As Boolean
    On Error GoTo ErrHandler
    Dim http As Object
    Dim stm As Object
    Dim authToken As String
    Dim attempt As Long
    Dim waitSec As Long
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
    OutHttpCode = 0
    authToken = EncodeBase64(Username & ":" & Password)

    For attempt = 1 To 3
        If gJqlAuditCancelRequested Then
            OutErr = "Cancelled by user"
            GoTo CleanExit
        End If

        PaceJiraApiCall
        Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
        http.SetTimeouts 15000, 20000, 90000, 90000
        http.Open "GET", Url, False
        http.setRequestHeader "Authorization", "Basic " & authToken
        http.setRequestHeader "Accept", "*/*"
        http.setRequestHeader "X-Atlassian-Token", "nocheck"
        http.Send

        OutHttpCode = http.Status
        If OutHttpCode = 200 Then Exit For

        If OutHttpCode = 429 Then
            waitSec = ReadRetryAfterSeconds(http, attempt)
            Set http = Nothing
            OutErr = "HTTP 429 rate limited downloading attachment"
            If attempt < 3 Then
                If Not PauseWithCancelCheck(waitSec, "Rate limit (HTTP 429) downloading " & FileName & " - retry " & attempt & "/3") Then
                    OutErr = "Cancelled by user"
                    GoTo CleanExit
                End If
            End If
        Else
            OutErr = "HTTP " & OutHttpCode & " downloading attachment"
            GoTo CleanExit
        End If
    Next attempt

    If OutHttpCode <> 200 Or http Is Nothing Then GoTo CleanExit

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
' Resilient WinHTTP GET/POST Helper with Smart Pacing & Cancelable 429 Backoff
' -----------------------------------------------------------------------------
Public Function JqlHttpRequest( _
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
    Dim waitSec As Long

    JqlHttpRequest = False
    OutStatus = 0
    OutText = ""
    authToken = EncodeBase64(Username & ":" & Password)

    For attempt = 1 To 3
        If gJqlAuditCancelRequested Then Exit Function
        PaceJiraApiCall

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
        If OutStatus <> 429 Then
            Set http = Nothing
            JqlHttpRequest = True
            Exit Function
        End If

        waitSec = ReadRetryAfterSeconds(http, attempt)
        Set http = Nothing
        If attempt < 3 Then
            If Not PauseWithCancelCheck(waitSec, "Jira/Zephyr rate limit (HTTP 429) - retry " & attempt & "/3") Then
                Exit Function
            End If
        End If
    Next attempt

    JqlHttpRequest = True
    Exit Function

ErrHandler:
    Set http = Nothing
    JqlHttpRequest = False
End Function
