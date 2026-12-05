Attribute VB_Name = "modEvidenceResult"
Option Explicit

' =============================================================================
' modEvidenceResult - Zephyr Execution Result & Comment Updater for Bulk Upload
' Supports PASS (1), FAIL (2), NO CHANGE (keeps current status, updates comment)
' =============================================================================

Public Sub EvidenceResultPause(ByVal Seconds As Long)
    Dim EndTime As Date
    EndTime = DateAdd("s", Seconds, Now)
    Do While Now < EndTime
        DoEvents
    Loop
End Sub

Private Function EscapeEvidenceResultJson(ByVal InputText As String) As String
    InputText = Replace$(InputText, "\", "\\")
    InputText = Replace$(InputText, """", "\""")
    InputText = Replace$(InputText, vbCrLf, "\n")
    InputText = Replace$(InputText, vbCr, "\n")
    InputText = Replace$(InputText, vbLf, "\n")
    InputText = Replace$(InputText, vbTab, "\t")
    EscapeEvidenceResultJson = InputText
End Function

' -----------------------------------------------------------------------------
' Update Execution Status and Comment (StatusId: 1 = PASS, 2 = FAIL)
' -----------------------------------------------------------------------------
Public Function UpdateUploaderExecutionResult( _
    ByVal ExecutionId As String, _
    ByVal StatusId As Long, _
    ByVal ExecutionComment As String _
) As Boolean
    On Error GoTo ErrorHandler

    Dim Http As Object
    Dim JiraUrl As String
    Dim RequestUrl As String
    Dim RequestBody As String
    Dim AuthToken As String
    Dim HttpStatus As Long
    Dim ResponseText As String
    Dim RetryCount As Long

    UpdateUploaderExecutionResult = False
    ExecutionId = Trim$(ExecutionId)
    ExecutionComment = Trim$(ExecutionComment)

    If ExecutionId = "" Then Exit Function
    If StatusId < -1 Then Exit Function

    JiraUrl = GetConfiguredJiraUrl()
    If JiraUrl = "" Then Exit Function
    If Trim$(sUsernameInput) = "" Or Trim$(sPasswordInput) = "" Then Exit Function

    AuthToken = EncodeBase64(sUsernameInput & ":" & sPasswordInput)
    RequestUrl = JiraUrl & "/rest/zapi/latest/execution/" & ExecutionId & "/execute"
    RequestBody = "{""status"":" & CStr(StatusId) & ",""comment"":""" & EscapeEvidenceResultJson(ExecutionComment) & """}"

    For RetryCount = 1 To 3
        Set Http = CreateObject("WinHttp.WinHttpRequest.5.1")
        Http.SetTimeouts 15000, 15000, 30000, 30000
        Http.Open "PUT", RequestUrl, False
        Http.setRequestHeader "Authorization", "Basic " & AuthToken
        Http.setRequestHeader "Content-Type", "application/json"
        Http.setRequestHeader "Accept", "application/json"
        Http.setRequestHeader "X-Atlassian-Token", "nocheck"

        EvidenceResultPause 1
        Http.Send RequestBody

        HttpStatus = Http.Status
        ResponseText = Http.ResponseText
        Set Http = Nothing

        If HttpStatus = 200 Then
            UpdateUploaderExecutionResult = True
            Exit For
        End If

        If HttpStatus = 429 Then
            Application.StatusBar = "EvidenceFlow: execution update rate limited. Retry " & RetryCount & " of 3..."
            DoEvents
            EvidenceResultPause 30
        Else
            Exit For
        End If
    Next RetryCount

CleanExit:
    Set Http = Nothing
    Application.StatusBar = False
    Exit Function

ErrorHandler:
    UpdateUploaderExecutionResult = False
    Resume CleanExit
End Function

' -----------------------------------------------------------------------------
' Update Execution Comment Only (via PUT /rest/zapi/latest/execution/{id})
' -----------------------------------------------------------------------------
Public Function UpdateUploaderExecutionComment( _
    ByVal ExecutionId As String, _
    ByVal ExecutionComment As String _
) As Boolean
    On Error GoTo ErrorHandler

    Dim Http As Object
    Dim JiraUrl As String
    Dim RequestUrl As String
    Dim RequestBody As String
    Dim AuthToken As String
    Dim HttpStatus As Long
    Dim RetryCount As Long

    UpdateUploaderExecutionComment = False
    ExecutionId = Trim$(ExecutionId)
    ExecutionComment = Trim$(ExecutionComment)

    If ExecutionId = "" Or ExecutionComment = "" Then Exit Function
    JiraUrl = GetConfiguredJiraUrl()
    If JiraUrl = "" Then Exit Function
    If Trim$(sUsernameInput) = "" Or Trim$(sPasswordInput) = "" Then Exit Function

    AuthToken = EncodeBase64(sUsernameInput & ":" & sPasswordInput)
    RequestUrl = JiraUrl & "/rest/zapi/latest/execution/" & ExecutionId
    RequestBody = "{""comment"":""" & EscapeEvidenceResultJson(ExecutionComment) & """}"

    For RetryCount = 1 To 3
        Set Http = CreateObject("WinHttp.WinHttpRequest.5.1")
        Http.SetTimeouts 15000, 15000, 30000, 30000
        Http.Open "PUT", RequestUrl, False
        Http.setRequestHeader "Authorization", "Basic " & AuthToken
        Http.setRequestHeader "Content-Type", "application/json"
        Http.setRequestHeader "Accept", "application/json"
        Http.setRequestHeader "X-Atlassian-Token", "nocheck"

        EvidenceResultPause 1
        Http.Send RequestBody

        HttpStatus = Http.Status
        Set Http = Nothing

        If HttpStatus = 200 Then
            UpdateUploaderExecutionComment = True
            Exit For
        End If

        If HttpStatus = 429 Then
            Application.StatusBar = "EvidenceFlow: comment update rate limited. Retry " & RetryCount & " of 3..."
            DoEvents
            EvidenceResultPause 30
        Else
            Exit For
        End If
    Next RetryCount

CleanExit:
    Set Http = Nothing
    Application.StatusBar = False
    Exit Function

ErrorHandler:
    UpdateUploaderExecutionComment = False
    Resume CleanExit
End Function

' -----------------------------------------------------------------------------
' Process Execution Result Selection from EvidenceUpload Sheet
' Expected values: PASS, FAIL, NO CHANGE, or blank
' -----------------------------------------------------------------------------
Public Function ProcessUploaderExecutionResult( _
    ByVal ExecutionId As String, _
    ByVal ResultSelection As String, _
    ByVal ExecutionComment As String _
) As String
    On Error GoTo ErrorHandler

    Dim UpdateSuccessful As Boolean
    Dim CurrentStatusId As Long

    ExecutionId = Trim$(ExecutionId)
    ResultSelection = UCase$(Trim$(ResultSelection))
    ExecutionComment = Trim$(ExecutionComment)

    If ExecutionId = "" Then
        ProcessUploaderExecutionResult = "Execution status not updated: Execution ID missing"
        Exit Function
    End If

    If ResultSelection = "" And ExecutionComment = "" Then
        ProcessUploaderExecutionResult = "No execution update requested"
        Exit Function
    End If

    If ResultSelection = "PASS" Then
        UpdateSuccessful = UpdateUploaderExecutionResult(ExecutionId, 1, ExecutionComment)
        If UpdateSuccessful Then
            ProcessUploaderExecutionResult = "Execution updated to PASS" & IIf(ExecutionComment <> "", " with comment", "")
        Else
            ProcessUploaderExecutionResult = "Execution PASS update failed"
        End If
        Exit Function
    End If

    If ResultSelection = "FAIL" Then
        UpdateSuccessful = UpdateUploaderExecutionResult(ExecutionId, 2, ExecutionComment)
        If UpdateSuccessful Then
            ProcessUploaderExecutionResult = "Execution updated to FAIL" & IIf(ExecutionComment <> "", " with comment", "")
        Else
            ProcessUploaderExecutionResult = "Execution FAIL update failed"
        End If
        Exit Function
    End If

    If ResultSelection = "NO CHANGE" Or ResultSelection = "" Then
        If ExecutionComment = "" Then
            ProcessUploaderExecutionResult = "Execution status unchanged; no comment supplied"
            Exit Function
        End If

        CurrentStatusId = GetUploaderCurrentExecutionStatus(ExecutionId)
        If CurrentStatusId = -999 Then
            ProcessUploaderExecutionResult = "Execution comment update failed: current status could not be retrieved"
            Exit Function
        End If

        UpdateSuccessful = UpdateUploaderExecutionResult(ExecutionId, CurrentStatusId, ExecutionComment)
        If UpdateSuccessful Then
            ProcessUploaderExecutionResult = "Execution status unchanged; comment updated"
        Else
            ProcessUploaderExecutionResult = "Execution comment update failed"
        End If
        Exit Function
    End If

    ProcessUploaderExecutionResult = "Invalid execution result: " & ResultSelection
    Exit Function

ErrorHandler:
    ProcessUploaderExecutionResult = "Execution update error: " & Err.Description
End Function

' -----------------------------------------------------------------------------
' Get Current Execution Status ID (returns -999 on failure; supports -1, 1, 2..)
' -----------------------------------------------------------------------------
Public Function GetUploaderCurrentExecutionStatus(ByVal ExecutionId As String) As Long
    On Error GoTo ErrorHandler

    Dim Http As Object
    Dim JiraUrl As String
    Dim RequestUrl As String
    Dim AuthToken As String
    Dim HttpStatus As Long
    Dim ResponseText As String
    Dim RetryCount As Long
    Dim StatusPosition As Long
    Dim ValuePosition As Long
    Dim EndPosition As Long
    Dim StatusText As String

    GetUploaderCurrentExecutionStatus = -999
    ExecutionId = Trim$(ExecutionId)
    If ExecutionId = "" Then Exit Function

    JiraUrl = GetConfiguredJiraUrl()
    If JiraUrl = "" Then Exit Function
    If Trim$(sUsernameInput) = "" Or Trim$(sPasswordInput) = "" Then Exit Function

    AuthToken = EncodeBase64(sUsernameInput & ":" & sPasswordInput)
    RequestUrl = JiraUrl & "/rest/zapi/latest/execution/" & ExecutionId

    For RetryCount = 1 To 3
        Set Http = CreateObject("WinHttp.WinHttpRequest.5.1")
        Http.SetTimeouts 15000, 15000, 30000, 30000
        Http.Open "GET", RequestUrl, False
        Http.setRequestHeader "Authorization", "Basic " & AuthToken
        Http.setRequestHeader "Accept", "application/json"
        Http.setRequestHeader "X-Atlassian-Token", "nocheck"

        EvidenceResultPause 1
        Http.Send

        HttpStatus = Http.Status
        ResponseText = Http.ResponseText
        Set Http = Nothing

        If HttpStatus = 200 Then Exit For
        If HttpStatus = 429 Then
            Application.StatusBar = "EvidenceFlow: status lookup rate limited. Retry " & RetryCount & " of 3..."
            DoEvents
            EvidenceResultPause 30
        Else
            GoTo CleanExit
        End If
    Next RetryCount

    If HttpStatus <> 200 Then GoTo CleanExit

    StatusPosition = InStr(1, ResponseText, """executionStatus""", vbTextCompare)
    If StatusPosition = 0 Then GoTo CleanExit

    ValuePosition = InStr(StatusPosition, ResponseText, ":")
    If ValuePosition = 0 Then GoTo CleanExit
    ValuePosition = ValuePosition + 1

    Do While ValuePosition <= Len(ResponseText) And Mid$(ResponseText, ValuePosition, 1) = " "
        ValuePosition = ValuePosition + 1
    Loop
    If Mid$(ResponseText, ValuePosition, 1) = """" Then ValuePosition = ValuePosition + 1

    EndPosition = ValuePosition
    If Mid$(ResponseText, EndPosition, 1) = "-" Then EndPosition = EndPosition + 1
    Do While EndPosition <= Len(ResponseText) And Mid$(ResponseText, EndPosition, 1) Like "#"
        EndPosition = EndPosition + 1
    Loop

    StatusText = Mid$(ResponseText, ValuePosition, EndPosition - ValuePosition)
    If StatusText <> "" Then GetUploaderCurrentExecutionStatus = CLng(StatusText)

CleanExit:
    Set Http = Nothing
    Application.StatusBar = False
    Exit Function

ErrorHandler:
    GetUploaderCurrentExecutionStatus = -999
    Resume CleanExit
End Function
