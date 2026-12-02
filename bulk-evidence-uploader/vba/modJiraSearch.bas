Attribute VB_Name = "modJiraSearch"
Option Explicit

' =============================================================================
' modJiraSearch - Paginated JQL Test Case Fetcher (1,000+ Test Cases)
' Fetches Issue Key, Numeric Issue ID, and Summary in a single paginated
' POST /rest/api/latest/search flow, eliminating 1,000 individual Jira calls.
' =============================================================================

Public Sub FetchTestCasesByJql()
    On Error GoTo ErrHandler

    Dim jql As String
    Dim jiraUrl As String
    Dim ws As Worksheet
    Dim startAt As Long
    Dim pageSize As Long
    Dim totalIssues As Long
    Dim fetchedCount As Long
    Dim currentRow As Long
    Dim respStatus As Long
    Dim respText As String
    Dim reqBody As String
    Dim pageItems As Collection
    Dim item As Variant
    Dim defaultResult As String
    Dim existingLastRow As Long
    Dim confirmClear As VbMsgBoxResult

    gStopRequested = False

    If Not EnsureJiraLogin() Then Exit Sub

    jiraUrl = GetJiraBaseUrl()
    jql = GetConfigValue(CFG_JQL, "")
    If jql = "" Then
        jql = Trim$(InputBox("Enter JQL query to fetch Test Cases:" & vbCrLf & _
                             "Example: project = ""TMRW"" AND issuetype = ""Test Cases""", _
                             "Fetch Test Cases by JQL"))
        If jql = "" Then Exit Sub
        ThisWorkbook.Worksheets(SHEET_CONFIG).Range(CFG_JQL).Value = jql
    End If

    Set ws = ThisWorkbook.Worksheets(SHEET_UPLOAD)
    existingLastRow = ws.Cells(ws.Rows.Count, COL_ISSUE_KEY).End(xlUp).Row
    If existingLastRow >= DATA_START_ROW Then
        confirmClear = MsgBox("EvidenceUpload already has " & (existingLastRow - DATA_START_ROW + 1) & _
                              " row(s)." & vbCrLf & vbCrLf & _
                              "Clear existing rows and fetch fresh results from JQL?", _
                              vbYesNo + vbQuestion, "Confirm Refresh")
        If confirmClear <> vbYes Then Exit Sub
        ws.Range(ws.Cells(DATA_START_ROW, 1), ws.Cells(existingLastRow, COL_MESSAGE)).ClearContents
    End If

    Application.ScreenUpdating = False
    defaultResult = UCase$(GetConfigValue(CFG_DEFAULT_RESULT, ""))
    pageSize = 100
    startAt = 0
    totalIssues = -1
    fetchedCount = 0
    currentRow = DATA_START_ROW

    WriteRunLog "JQL", "INFO", "Starting JQL search: " & jql

    Do
        If gStopRequested Then Exit Do

        Application.StatusBar = "Fetching test cases from Jira (" & fetchedCount & _
                                IIf(totalIssues > 0, " / " & totalIssues, "") & ")..."
        DoEvents

        reqBody = "{""jql"":""" & EscapeJsonString(jql) & """," & _
                  """startAt"":" & startAt & "," & _
                  """maxResults"":" & pageSize & "," & _
                  """fields"":[""summary""]}"

        respStatus = HttpJsonRequest("POST", jiraUrl & "/rest/api/latest/search", reqBody, respText, 4)
        If respStatus <> 200 Then
            WriteRunLog "JQL", "ERROR", "JQL search failed (HTTP " & respStatus & "): " & Left$(respText, 400)
            Application.ScreenUpdating = True
            Application.StatusBar = False
            MsgBox "JQL Search Failed (HTTP " & respStatus & ")." & vbCrLf & vbCrLf & _
                   Left$(respText, 500), vbCritical, "JQL Error"
            Exit Sub
        End If

        If totalIssues < 0 Then
            Dim totStr As String
            totStr = ExtractJsonNumber(respText, "total", 1)
            If IsNumeric(totStr) Then totalIssues = CLng(totStr) Else totalIssues = 0
        End If

        Set pageItems = ParseSearchIssuesPage(respText)
        If pageItems.Count = 0 Then Exit Do

        For Each item In pageItems
            ws.Cells(currentRow, COL_ISSUE_KEY).Value = item(0) ' Key
            ws.Cells(currentRow, COL_ISSUE_ID).Value = item(1)  ' Numeric Issue ID
            ws.Cells(currentRow, COL_SUMMARY).Value = item(2)   ' Summary
            ws.Cells(currentRow, COL_EXEC_ID).Value = ""
            ws.Cells(currentRow, COL_FILE_COUNT).Value = 0
            ws.Cells(currentRow, COL_FILE_PATHS).Value = ""
            If defaultResult <> "" Then ws.Cells(currentRow, COL_EXEC_RESULT).Value = defaultResult
            ws.Cells(currentRow, COL_STATUS).Value = "FETCHED"
            ws.Cells(currentRow, COL_MESSAGE).Value = "Fetched from JQL"
            currentRow = currentRow + 1
            fetchedCount = fetchedCount + 1
        Next item

        startAt = startAt + pageItems.Count
        If totalIssues > 0 And fetchedCount >= totalIssues Then Exit Do
    Loop

    Application.ScreenUpdating = True
    Application.StatusBar = False
    ws.Activate
    ThisWorkbook.Save

    WriteRunLog "JQL", "INFO", "Fetched " & fetchedCount & " of " & totalIssues & " test cases."
    MsgBox "Fetched " & fetchedCount & " test case(s) from Jira!" & vbCrLf & vbCrLf & _
           "Next Step: Click '3. Match Evidence Files' to map evidence files from your folder.", _
           vbInformation, "JQL Fetch Complete"
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = True
    Application.StatusBar = False
    WriteRunLog "JQL", "ERROR", "FetchTestCasesByJql error: " & Err.Description
    MsgBox "Error fetching test cases: " & Err.Description, vbCritical, "JQL Error"
End Sub

' -----------------------------------------------------------------------------
' Parse the `"issues":[{...}, ...]` array from Jira search JSON into
' Collection of Array(issueKey, numericIssueId, summary)
' -----------------------------------------------------------------------------
Private Function ParseSearchIssuesPage(ByVal jsonText As String) As Collection
    Dim results As New Collection
    Dim issuesPos As Long
    Dim searchPos As Long
    Dim expandPos As Long
    Dim nextBlockPos As Long
    Dim blockText As String
    Dim issueId As String
    Dim issueKey As String
    Dim summaryText As String
    Dim keyPos As Long
    Dim idPos As Long

    Set ParseSearchIssuesPage = results
    issuesPos = InStr(1, jsonText, """issues""", vbTextCompare)
    If issuesPos = 0 Then Exit Function

    searchPos = InStr(issuesPos, jsonText, "[")
    If searchPos = 0 Then Exit Function

    Do
        ' Every Jira search issue object contains `"id":"...","self":"...","key":"..."`
        keyPos = InStr(searchPos, jsonText, """key"":""", vbTextCompare)
        If keyPos = 0 Then Exit Do

        ' Look back up to 400 chars for the issue's numeric `"id":"..."`
        Dim lookBackStart As Long
        lookBackStart = keyPos - 400
        If lookBackStart < searchPos Then lookBackStart = searchPos
        idPos = InStrRev(Left$(jsonText, keyPos), """id"":""", -1, vbTextCompare)
        If idPos >= lookBackStart Then
            issueId = ExtractJsonNumber(jsonText, "id", idPos)
        Else
            issueId = ""
        End If

        issueKey = ExtractJsonString(jsonText, "key", keyPos)

        ' Find next issue marker so summary extraction stays strictly within this issue
        nextBlockPos = InStr(keyPos + 10, jsonText, """key"":""", vbTextCompare)
        If nextBlockPos = 0 Then
            blockText = Mid$(jsonText, keyPos)
        Else
            blockText = Mid$(jsonText, keyPos, nextBlockPos - keyPos)
        End If

        summaryText = ExtractJsonString(blockText, "summary", 1)

        If issueKey <> "" Then
            results.Add Array(UCase$(Trim$(issueKey)), Trim$(issueId), Trim$(summaryText))
        End If

        If nextBlockPos = 0 Then Exit Do
        searchPos = nextBlockPos
    Loop
End Function
