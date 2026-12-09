Attribute VB_Name = "modZqlApi"
Option Explicit

' =============================================================================
' modZqlApi - Zephyr ZQL Execution Search & Auto JQL/ZQL Router
' Supports queries from BOTH Jira "Search Issues" (JQL) AND Zephyr
' "Search Test Executions" (ZQL - cycleId, cycleName, executionStatus, etc.).
' Uses GET /rest/zapi/latest/zql/executeSearch + batch Jira metadata enrichment.
' =============================================================================

Public Function SearchIssuesAutoJqlOrZql( _
    ByVal JiraUrl As String, _
    ByVal Username As String, _
    ByVal Password As String, _
    ByVal QueryText As String, _
    ByVal MaxItems As Long, _
    ByRef OutItems As Collection, _
    ByRef OutTotalMatched As Long, _
    ByRef OutQueryMode As String, _
    ByRef OutErrorMsg As String _
) As Boolean
    Dim jqlErr As String
    Dim zqlErr As String

    If IsLikelyZqlQuery(QueryText) Then
        OutQueryMode = "ZQL"
        SearchIssuesAutoJqlOrZql = SearchZephyrExecutionsByZql( _
            JiraUrl, Username, Password, QueryText, MaxItems, OutItems, OutTotalMatched, OutErrorMsg)
        Exit Function
    End If

    ' Try standard Jira JQL first
    OutQueryMode = "JQL"
    If SearchJiraIssuesByJql(JiraUrl, Username, Password, QueryText, MaxItems, OutItems, OutTotalMatched, jqlErr) Then
        SearchIssuesAutoJqlOrZql = True
        Exit Function
    End If

    ' Auto-fallback to Zephyr ZQL if Jira rejected a ZQL-specific field (HTTP 400)
    If InStr(1, jqlErr, "HTTP 400", vbTextCompare) > 0 Then
        Application.StatusBar = "JQL rejected field; retrying automatically as Zephyr ZQL..."
        DoEvents
        If SearchZephyrExecutionsByZql(JiraUrl, Username, Password, QueryText, MaxItems, OutItems, OutTotalMatched, zqlErr) Then
            OutQueryMode = "ZQL"
            OutErrorMsg = ""
            SearchIssuesAutoJqlOrZql = True
            Exit Function
        End If
        OutErrorMsg = "Query failed as both Jira JQL and Zephyr ZQL." & vbCrLf & vbCrLf & _
                      "JQL: " & jqlErr & vbCrLf & "ZQL: " & zqlErr
    Else
        OutErrorMsg = jqlErr
    End If

    SearchIssuesAutoJqlOrZql = False
End Function

' -----------------------------------------------------------------------------
' Search Zephyr Test Executions via ZQL (GET /rest/zapi/latest/zql/executeSearch)
' Supports MaxItems <= 0 for ALL executions with automatic pagination.
' -----------------------------------------------------------------------------
Public Function SearchZephyrExecutionsByZql( _
    ByVal JiraUrl As String, _
    ByVal Username As String, _
    ByVal Password As String, _
    ByVal ZqlQuery As String, _
    ByVal MaxItems As Long, _
    ByRef OutItems As Collection, _
    ByRef OutTotalMatched As Long, _
    ByRef OutErrorMsg As String _
) As Boolean
    On Error GoTo ErrHandler

    Dim offsetVal As Long
    Dim pageSize As Long
    Dim url As String
    Dim httpStatus As Long
    Dim respText As String
    Dim totalStr As String
    Dim execArrJson As String
    Dim execObjs As Collection
    Dim eRaw As Variant
    Dim eJson As String
    Dim d As Object
    Dim execId As String
    Dim issueId As String
    Dim issueKey As String
    Dim summaryText As String

    SearchZephyrExecutionsByZql = False
    Set OutItems = New Collection
    OutTotalMatched = 0
    OutErrorMsg = ""

    If Right$(JiraUrl, 1) = "/" Then JiraUrl = Left$(JiraUrl, Len(JiraUrl) - 1)

    offsetVal = 0
    Do While (MaxItems <= 0) Or (OutItems.Count < MaxItems)
        If MaxItems <= 0 Then
            pageSize = 50
        Else
            pageSize = MaxItems - OutItems.Count
            If pageSize > 50 Then pageSize = 50
        End If

        url = JiraUrl & "/rest/zapi/latest/zql/executeSearch?zqlQuery=" & _
              UrlEncodeComponent(Trim$(ZqlQuery)) & "&offset=" & offsetVal & "&maxRecords=" & pageSize

        Application.StatusBar = "ZQL Audit: Searching Zephyr executions (fetched " & OutItems.Count & ")..."
        DoEvents

        If Not JqlHttpRequest("GET", url, Username, Password, "", httpStatus, respText) Then
            OutErrorMsg = "Network error calling Zephyr /rest/zapi/latest/zql/executeSearch."
            Exit Function
        End If

        If httpStatus <> 200 Then
            OutErrorMsg = "Zephyr ZQL search failed (HTTP " & httpStatus & "): " & Left$(respText, 300)
            Exit Function
        End If

        totalStr = ExtractTopLevelJsonScalar(respText, "totalCount")
        If totalStr = "" Then totalStr = ExtractFirstJsonNumberOrString(respText, "totalCount")
        If IsNumeric(totalStr) Then OutTotalMatched = CLng(totalStr)

        execArrJson = ExtractJsonBalanced(respText, "executions", "[", "]")
        If execArrJson = "" Then Exit Do

        Set execObjs = SplitTopLevelJsonObjects(execArrJson)
        If execObjs.Count = 0 Then Exit Do

        For Each eRaw In execObjs
            eJson = CStr(eRaw)
            execId = ExtractTopLevelJsonScalar(eJson, "id")
            issueId = ExtractTopLevelJsonScalar(eJson, "issueId")
            issueKey = ExtractTopLevelJsonScalar(eJson, "issueKey")
            summaryText = ExtractTopLevelJsonScalar(eJson, "summary")
            If summaryText = "" Then summaryText = ExtractTopLevelJsonScalar(eJson, "issueSummary")

            If issueKey <> "" Then
                Set d = CreateObject("Scripting.Dictionary")
                d("id") = issueId
                d("key") = issueKey
                d("summary") = summaryText
                d("description") = ""
                d("scenario") = ""
                d("subScenario") = ""
                d("pinnedExecId") = execId
                d("cycleName") = ExtractTopLevelJsonScalar(eJson, "cycleName")
                Set d("jiraAttachments") = New Collection
                OutItems.Add d
            End If

            If MaxItems > 0 And OutItems.Count >= MaxItems Then Exit For
        Next eRaw

        offsetVal = offsetVal + execObjs.Count
        If OutTotalMatched > 0 And offsetVal >= OutTotalMatched Then Exit Do
        If OutTotalMatched = 0 And execObjs.Count < pageSize Then Exit Do
    Loop

    If OutItems.Count > 0 Then
        EnrichZqlItemsWithJiraFields JiraUrl, Username, Password, OutItems
    End If

    SearchZephyrExecutionsByZql = True
    Exit Function

ErrHandler:
    OutErrorMsg = "Zephyr ZQL search error: " & Err.Description
    SearchZephyrExecutionsByZql = False
End Function

' -----------------------------------------------------------------------------
' Batch-enrich ZQL execution records with Jira description, scenarios & Jira
' issue attachments (40 unique keys per single Jira search call).
' -----------------------------------------------------------------------------
Private Sub EnrichZqlItemsWithJiraFields( _
    ByVal JiraUrl As String, _
    ByVal Username As String, _
    ByVal Password As String, _
    ByVal ItemsCol As Collection _
)
    On Error Resume Next
    Dim uniqueKeys As Object
    Dim keyList As New Collection
    Dim itemObj As Object
    Dim k As String
    Dim idx As Long
    Dim batchKeys As String
    Dim batchCount As Long
    Dim jiraItems As Collection
    Dim dummyTotal As Long
    Dim dummyErr As String
    Dim metaMap As Object
    Dim jObj As Object

    Set uniqueKeys = CreateObject("Scripting.Dictionary")
    uniqueKeys.CompareMode = vbTextCompare
    Set metaMap = CreateObject("Scripting.Dictionary")
    metaMap.CompareMode = vbTextCompare

    For Each itemObj In ItemsCol
        k = CStr(itemObj("key"))
        If k <> "" And Not uniqueKeys.Exists(k) Then
            uniqueKeys(k) = True
            keyList.Add k
        End If
    Next itemObj

    idx = 1
    Do While idx <= keyList.Count
        batchKeys = ""
        batchCount = 0
        Do While idx <= keyList.Count And batchCount < 40
            If batchKeys <> "" Then batchKeys = batchKeys & ","
            batchKeys = batchKeys & """" & CStr(keyList(idx)) & """"
            idx = idx + 1
            batchCount = batchCount + 1
        Loop

        If batchKeys <> "" Then
            If SearchJiraIssuesByJql(JiraUrl, Username, Password, "key in (" & batchKeys & ")", _
                                     batchCount, jiraItems, dummyTotal, dummyErr) Then
                For Each jObj In jiraItems
                    Set metaMap(CStr(jObj("key"))) = jObj
                Next jObj
            End If
        End If
    Loop

    For Each itemObj In ItemsCol
        k = CStr(itemObj("key"))
        If metaMap.Exists(k) Then
            Set jObj = metaMap(k)
            If CStr(itemObj("id")) = "" Then itemObj("id") = CStr(jObj("id"))
            If CStr(itemObj("summary")) = "" Then itemObj("summary") = CStr(jObj("summary"))
            itemObj("description") = CStr(jObj("description"))
            itemObj("scenario") = CStr(jObj("scenario"))
            itemObj("subScenario") = CStr(jObj("subScenario"))
            Set itemObj("jiraAttachments") = jObj("jiraAttachments")
        End If
    Next itemObj
End Sub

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
        If gJqlAuditCancelRequested Or checkedCount >= 15 Then Exit For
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
