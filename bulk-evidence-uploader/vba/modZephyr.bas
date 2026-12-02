Attribute VB_Name = "modZephyr"
Option Explicit

' =============================================================================
' modZephyr - Resumable Zephyr Execution ID Lookup (with optional Cycle filter)
' & Execution Status / Comment Updater
' =============================================================================

Public Sub FetchZephyrExecutionIds()
    On Error GoTo ErrHandler

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim issueKey As String
    Dim issueId As String
    Dim execId As String
    Dim cycleFilter As String
    Dim retrievedCount As Long
    Dim cachedCount As Long
    Dim failedCount As Long
    Dim skippedNoFile As Long
    Dim processed As Long

    gStopRequested = False
    If Not EnsureJiraLogin() Then Exit Sub

    Set ws = ThisWorkbook.Worksheets(SHEET_UPLOAD)
    lastRow = ws.Cells(ws.Rows.Count, COL_ISSUE_KEY).End(xlUp).Row
    If lastRow < DATA_START_ROW Then
        MsgBox "No test cases found on EvidenceUpload. Fetch JQL first.", vbExclamation, "No Rows"
        Exit Sub
    End If

    cycleFilter = GetConfigValue(CFG_CYCLE_FILTER, "")
    WriteRunLog "ZEPHYR", "INFO", "Fetching Execution IDs for rows " & DATA_START_ROW & " to " & lastRow & _
                                  IIf(cycleFilter <> "", " (Cycle filter: " & cycleFilter & ")", "")

    For r = DATA_START_ROW To lastRow
        If gStopRequested Then Exit For

        issueKey = Trim$(CStr(ws.Cells(r, COL_ISSUE_KEY).Value))
        If issueKey = "" Then GoTo NextRow

        ' Skip rows already succeeded
        If UCase$(Trim$(CStr(ws.Cells(r, COL_STATUS).Value))) = "SUCCESS" Then
            cachedCount = cachedCount + 1
            GoTo NextRow
        End If

        ' Skip rows that already have a cached Execution ID
        If Trim$(CStr(ws.Cells(r, COL_EXEC_ID).Value)) <> "" Then
            cachedCount = cachedCount + 1
            If Trim$(CStr(ws.Cells(r, COL_FILE_PATHS).Value)) <> "" Then
                ws.Cells(r, COL_STATUS).Value = "READY"
                ws.Cells(r, COL_MESSAGE).Value = "Execution ID cached - ready to upload"
            End If
            GoTo NextRow
        End If

        ' Skip rows with no matched evidence to save API calls
        If Trim$(CStr(ws.Cells(r, COL_FILE_PATHS).Value)) = "" Then
            skippedNoFile = skippedNoFile + 1
            GoTo NextRow
        End If

        Application.StatusBar = "Fetching Execution ID (" & (r - DATA_START_ROW + 1) & "/" & (lastRow - DATA_START_ROW + 1) & "): " & issueKey
        DoEvents

        ' Reuse numeric Issue ID already fetched during JQL search (saves 1,000 Jira API calls!)
        issueId = Trim$(CStr(ws.Cells(r, COL_ISSUE_ID).Value))
        If issueId = "" Then
            issueId = LookupJiraIssueId(issueKey)
            If issueId <> "" Then ws.Cells(r, COL_ISSUE_ID).Value = issueId
        End If

        If issueId = "" Then
            ws.Cells(r, COL_STATUS).Value = "FAILED"
            ws.Cells(r, COL_MESSAGE).Value = "Jira numeric Issue ID not found for " & issueKey
            failedCount = failedCount + 1
            GoTo NextRow
        End If

        execId = LookupZephyrExecutionId(issueId, cycleFilter)
        If execId = "RATE_LIMIT" Then
            ws.Cells(r, COL_STATUS).Value = "PENDING"
            ws.Cells(r, COL_MESSAGE).Value = "Rate limited by Zephyr - re-run to resume"
            failedCount = failedCount + 1
            GoTo NextRow
        ElseIf execId = "" Then
            ws.Cells(r, COL_STATUS).Value = "FAILED"
            ws.Cells(r, COL_MESSAGE).Value = "Execution ID not found" & IIf(cycleFilter <> "", " in cycle '" & cycleFilter & "'", "")
            failedCount = failedCount + 1
            GoTo NextRow
        End If

        ws.Cells(r, COL_EXEC_ID).Value = execId
        ws.Cells(r, COL_STATUS).Value = "READY"
        ws.Cells(r, COL_MESSAGE).Value = "Execution ID retrieved - ready to upload"
        retrievedCount = retrievedCount + 1
        processed = processed + 1
        CheckpointSave processed

NextRow:
    Next r

    Application.StatusBar = False
    ThisWorkbook.Save
    WriteRunLog "ZEPHYR", "INFO", "Execution ID fetch done | New: " & retrievedCount & " | Cached: " & cachedCount & _
                                  " | Missing File Skipped: " & skippedNoFile & " | Failed: " & failedCount

    MsgBox IIf(gStopRequested, "Stopped by user." & vbCrLf & vbCrLf, "Execution ID Retrieval Complete!" & vbCrLf & vbCrLf) & _
           "Newly Retrieved : " & retrievedCount & vbCrLf & _
           "Already Cached  : " & cachedCount & vbCrLf & _
           "Skipped (No File): " & skippedNoFile & vbCrLf & _
           "Failed / Pending: " & failedCount, vbInformation, "Execution IDs"
    Exit Sub

ErrHandler:
    Application.StatusBar = False
    WriteRunLog "ZEPHYR", "ERROR", "FetchZephyrExecutionIds error: " & Err.Description
    MsgBox "Error fetching Execution IDs: " & Err.Description, vbCritical, "Zephyr Error"
End Sub

Public Function LookupJiraIssueId(ByVal issueKey As String) As String
    Dim respStatus As Long
    Dim respText As String
    respStatus = HttpJsonRequest("GET", GetJiraBaseUrl() & "/rest/api/latest/issue/" & issueKey & "?fields=summary", "", respText, 3)
    If respStatus = 200 Then
        LookupJiraIssueId = ExtractJsonNumber(respText, "id", 1)
    End If
End Function

Public Function LookupZephyrExecutionId(ByVal issueId As String, Optional ByVal cycleNameFilter As String = "") As String
    Dim url As String
    Dim respStatus As Long
    Dim respText As String

    url = GetJiraBaseUrl() & "/rest/zapi/latest/execution?issueId=" & issueId & "&action=expand&limit=100&offset=0"
    respStatus = HttpJsonRequest("GET", url, "", respText, 4)

    If respStatus = 429 Or InStr(1, respText, "Rate limit exceeded", vbTextCompare) > 0 Then
        LookupZephyrExecutionId = "RATE_LIMIT"
        Exit Function
    End If
    If respStatus <> 200 Then Exit Function

    LookupZephyrExecutionId = ParseExecutionIdFromJson(respText, cycleNameFilter)
End Function

Private Function ParseExecutionIdFromJson(ByVal jsonText As String, ByVal cycleNameFilter As String) As String
    Dim execArrPos As Long
    Dim searchPos As Long
    Dim idPos As Long
    Dim nextIdPos As Long
    Dim execId As String
    Dim chunk As String
    Dim cycName As String
    Dim firstExecId As String

    execArrPos = InStr(1, jsonText, """executions""", vbTextCompare)
    If execArrPos = 0 Then Exit Function
    searchPos = execArrPos

    Do
        idPos = InStr(searchPos, jsonText, """id"":", vbTextCompare)
        If idPos = 0 Then Exit Do

        execId = ExtractJsonNumber(jsonText, "id", idPos)
        If execId <> "" And firstExecId = "" Then firstExecId = execId

        If Trim$(cycleNameFilter) = "" Then
            ParseExecutionIdFromJson = firstExecId
            Exit Function
        End If

        nextIdPos = InStr(idPos + 6, jsonText, """id"":", vbTextCompare)
        If nextIdPos = 0 Then chunk = Mid$(jsonText, idPos) Else chunk = Mid$(jsonText, idPos, nextIdPos - idPos)
        cycName = ExtractJsonString(chunk, "cycleName", 1)
        If InStr(1, cycName, cycleNameFilter, vbTextCompare) > 0 Then
            ParseExecutionIdFromJson = execId
            Exit Function
        End If

        If nextIdPos = 0 Then Exit Do
        searchPos = nextIdPos
    Loop

    ' Fallback to first execution if cycle filter was blank
    If Trim$(cycleNameFilter) = "" Then ParseExecutionIdFromJson = firstExecId
End Function

' -----------------------------------------------------------------------------
' Update Zephyr Execution Status & Comment (PASS=1, FAIL=2, WIP=3, BLOCKED=4)
' -----------------------------------------------------------------------------
Public Function ProcessExecutionResultUpdate( _
    ByVal executionId As String, _
    ByVal resultSelection As String, _
    ByVal executionComment As String _
) As String
    Dim sel As String
    Dim cmt As String
    Dim statusId As Long
    Dim ok As Boolean

    executionId = Trim$(executionId)
    sel = UCase$(Trim$(resultSelection))
    cmt = Trim$(executionComment)

    If executionId = "" Then
        ProcessExecutionResultUpdate = "Execution update skipped (missing Execution ID)"
        Exit Function
    End If
    If sel = "" And cmt = "" Then
        ProcessExecutionResultUpdate = "No status/comment update requested"
        Exit Function
    End If

    Select Case sel
        Case "PASS": statusId = 1
        Case "FAIL": statusId = 2
        Case "WIP", "IN PROGRESS": statusId = 3
        Case "BLOCKED": statusId = 4
        Case "NO CHANGE", ""
            If cmt = "" Then
                ProcessExecutionResultUpdate = "Status unchanged; no comment"
                Exit Function
            End If
            statusId = GetCurrentExecutionStatusId(executionId)
            If statusId = -999 Then
                ProcessExecutionResultUpdate = "Comment update failed (could not read current status)"
                Exit Function
            End If
        Case Else
            ProcessExecutionResultUpdate = "Invalid execution result: " & sel
            Exit Function
    End Select

    ok = ExecuteZephyrStatusUpdate(executionId, statusId, cmt)
    If ok Then
        ProcessExecutionResultUpdate = "Execution updated (" & IIf(sel = "" Or sel = "NO CHANGE", "Status kept + comment", sel) & ")"
    Else
        ProcessExecutionResultUpdate = "Execution status/comment update failed"
    End If
End Function

Private Function GetCurrentExecutionStatusId(ByVal executionId As String) As Long
    Dim respStatus As Long
    Dim respText As String
    Dim stStr As String
    GetCurrentExecutionStatusId = -999
    respStatus = HttpJsonRequest("GET", GetJiraBaseUrl() & "/rest/zapi/latest/execution/" & executionId, "", respText, 3)
    If respStatus = 200 Then
        stStr = ExtractJsonNumber(respText, "executionStatus", 1)
        If IsNumeric(stStr) Then GetCurrentExecutionStatusId = CLng(stStr)
    End If
End Function

Private Function ExecuteZephyrStatusUpdate(ByVal executionId As String, ByVal statusId As Long, ByVal commentText As String) As Boolean
    Dim url As String
    Dim body As String
    Dim respStatus As Long
    Dim respText As String

    url = GetJiraBaseUrl() & "/rest/zapi/latest/execution/" & executionId & "/execute"
    body = "{""status"":" & CStr(statusId) & ",""comment"":""" & EscapeJsonString(commentText) & """}"
    respStatus = HttpJsonRequest("PUT", url, body, respText, 3)
    ExecuteZephyrStatusUpdate = (respStatus = 200)
End Function
