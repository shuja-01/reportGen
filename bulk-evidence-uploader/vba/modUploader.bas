Attribute VB_Name = "modUploader"
Option Explicit

' =============================================================================
' modUploader - Resumable Bulk Evidence Uploader to Zephyr Data Center
' Uploads 1 or multiple matched evidence files per Jira Test Case row via
' POST /rest/zapi/latest/attachment?entityId={ExecId}&entityType=Execution
' Automatically splits oversized text files (.txt/.log/.csv/.json/.xml/etc.)
' under Config!B10 (Max File Size MB) and optionally updates Execution Result.
' =============================================================================

Public Sub BulkUploadMatchedEvidences()
    On Error GoTo FatalErr

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim execId As String
    Dim rawPaths As String
    Dim filePaths() As String
    Dim i As Long
    Dim filePath As String
    Dim fileName As String
    Dim ext As String
    Dim maxMb As Double
    Dim sizeMb As Double
    Dim uploadOkCount As Long
    Dim skipCount As Long
    Dim skipNotes As String
    Dim splitParts As Collection
    Dim partItem As Variant
    Dim partPath As String
    Dim partName As String
    Dim rowResultText As String
    Dim execResultVal As String
    Dim execCommentVal As String
    Dim statusMsg As String
    Dim totalSuccessRows As Long
    Dim totalFailedRows As Long
    Dim totalSkippedRows As Long
    Dim processed As Long

    gStopRequested = False
    If Not EnsureJiraLogin() Then Exit Sub

    Set ws = ThisWorkbook.Worksheets(SHEET_UPLOAD)
    lastRow = ws.Cells(ws.Rows.Count, COL_ISSUE_KEY).End(xlUp).Row
    If lastRow < DATA_START_ROW Then
        MsgBox "No rows found on EvidenceUpload.", vbExclamation, "Bulk Upload"
        Exit Sub
    End If

    maxMb = GetConfigNumber(CFG_MAX_FILE_MB, 2)
    WriteRunLog "UPLOAD", "INFO", "Starting Bulk Upload (rows " & DATA_START_ROW & " to " & lastRow & ", max " & IIf(maxMb > 0, maxMb & " MB", "Unlimited") & ")"

    For r = DATA_START_ROW To lastRow
        If gStopRequested Then Exit For

        ' Skip already succeeded rows for 100% resumability
        If UCase$(Trim$(CStr(ws.Cells(r, COL_STATUS).Value))) = "SUCCESS" Then
            totalSkippedRows = totalSkippedRows + 1
            GoTo NextRow
        End If

        execId = Trim$(CStr(ws.Cells(r, COL_EXEC_ID).Value))
        rawPaths = Trim$(CStr(ws.Cells(r, COL_FILE_PATHS).Value))
        execResultVal = UCase$(Trim$(CStr(ws.Cells(r, COL_EXEC_RESULT).Value)))
        execCommentVal = Trim$(CStr(ws.Cells(r, COL_EXEC_COMMENT).Value))

        If rawPaths = "" Then
            ws.Cells(r, COL_STATUS).Value = "MISSING"
            ws.Cells(r, COL_MESSAGE).Value = "No evidence file path matched"
            totalSkippedRows = totalSkippedRows + 1
            GoTo NextRow
        End If

        If execId = "" Then
            ws.Cells(r, COL_STATUS).Value = "FAILED"
            ws.Cells(r, COL_MESSAGE).Value = "Execution ID missing - run '4. Fetch Execution IDs' first"
            totalFailedRows = totalFailedRows + 1
            GoTo NextRow
        End If

        ws.Cells(r, COL_STATUS).Value = "UPLOADING"
        uploadOkCount = 0
        skipCount = 0
        skipNotes = ""
        filePaths = Split(rawPaths, FILE_PATH_DELIMITER)

        For i = LBound(filePaths) To UBound(filePaths)
            If gStopRequested Then Exit For
            filePath = Trim$(filePaths(i))
            If filePath = "" Then GoTo NextFile

            If Dir$(filePath) = "" Then
                skipCount = skipCount + 1
                skipNotes = AppendNote(skipNotes, "Missing: " & filePath)
                WriteRunLog "UPLOAD", "WARN", "Row " & r & " file missing on disk: " & filePath
                GoTo NextFile
            End If

            fileName = Mid$(filePath, InStrRev(filePath, "\") + 1)
            If FileLen(filePath) = 0 Then
                skipCount = skipCount + 1
                skipNotes = AppendNote(skipNotes, "Empty 0B: " & fileName)
                WriteRunLog "UPLOAD", "WARN", "Row " & r & " skipped (0-byte empty file): " & fileName
                GoTo NextFile
            End If

            ext = GetFileExtension(filePath)
            sizeMb = FileLen(filePath) / 1048576#

            ' If file exceeds Max File Size (MB), auto-split text files cleanly into parts
            If maxMb > 0 And sizeMb > maxMb Then
                If IsSplittableTextExt(ext) Then
                    Application.StatusBar = "Row " & r & "/" & lastRow & " - Auto-splitting " & fileName & " (" & Format$(sizeMb, "0.00") & " MB)..."
                    ws.Cells(r, COL_MESSAGE).Value = "Auto-splitting >" & maxMb & "MB text: " & fileName
                    DoEvents

                    Set splitParts = SplitTextFileBySize(filePath, maxMb)
                    If splitParts.Count > 0 Then
                        WriteRunLog "UPLOAD", "INFO", "Row " & r & " auto-split " & fileName & " (" & Format$(sizeMb, "0.00") & " MB) into " & splitParts.Count & " part(s)"
                        For Each partItem In splitParts
                            If gStopRequested Then Exit For
                            partPath = CStr(partItem)
                            partName = Mid$(partPath, InStrRev(partPath, "\") + 1)
                            Application.StatusBar = "Row " & r & "/" & lastRow & " - Uploading " & partName & "..."
                            ws.Cells(r, COL_MESSAGE).Value = "Uploading: " & partName
                            DoEvents

                            rowResultText = UploadSingleAttachment(execId, partPath)
                            If Left$(rowResultText, 8) = "HTTP 200" Or Left$(rowResultText, 8) = "HTTP 201" Then
                                uploadOkCount = uploadOkCount + 1
                            Else
                                skipCount = skipCount + 1
                                skipNotes = AppendNote(skipNotes, partName & " failed (" & Left$(rowResultText, 40) & ")")
                                WriteRunLog "UPLOAD", "ERROR", "Row " & r & " failed (" & partName & "): " & Left$(rowResultText, 250)
                            End If
                        Next partItem
                    Else
                        skipCount = skipCount + 1
                        skipNotes = AppendNote(skipNotes, "Split failed: " & fileName)
                    End If
                    GoTo NextFile
                Else
                    skipCount = skipCount + 1
                    skipNotes = AppendNote(skipNotes, ">" & maxMb & "MB: " & fileName & " (" & Format$(sizeMb, "0.00") & " MB)")
                    WriteRunLog "UPLOAD", "WARN", "Row " & r & " skipped (> " & maxMb & " MB): " & fileName & " (" & Format$(sizeMb, "0.00") & " MB). Run Step 5 Normalize or raise Config!B10."
                    GoTo NextFile
                End If
            End If

            Application.StatusBar = "Row " & r & "/" & lastRow & " - Uploading " & fileName & "..."
            ws.Cells(r, COL_MESSAGE).Value = "Uploading: " & fileName
            DoEvents

            rowResultText = UploadSingleAttachment(execId, filePath)
            If Left$(rowResultText, 8) = "HTTP 200" Or Left$(rowResultText, 8) = "HTTP 201" Then
                uploadOkCount = uploadOkCount + 1
            Else
                skipCount = skipCount + 1
                skipNotes = AppendNote(skipNotes, fileName & " (" & Left$(rowResultText, 40) & ")")
                WriteRunLog "UPLOAD", "ERROR", "Row " & r & " failed (" & fileName & "): " & Left$(rowResultText, 250)
            End If
NextFile:
        Next i

        If gStopRequested Then
            ws.Cells(r, COL_STATUS).Value = "STOPPED"
            Exit For
        End If

        ' Optionally update Execution Result & Comment only when at least 1 file uploaded
        statusMsg = ""
        If uploadOkCount > 0 And (execResultVal <> "" Or execCommentVal <> "") Then
            ws.Cells(r, COL_STATUS).Value = "UPDATING RESULT"
            DoEvents
            statusMsg = ProcessExecutionResultUpdate(execId, execResultVal, execCommentVal)
        End If

        If uploadOkCount = 0 Then
            ws.Cells(r, COL_STATUS).Value = "FAILED"
            ws.Cells(r, COL_MESSAGE).Value = "0 uploaded, " & skipCount & " skipped/failed" & IIf(skipNotes <> "", " [" & skipNotes & "]", "")
            totalFailedRows = totalFailedRows + 1
        ElseIf skipCount > 0 Or InStr(1, statusMsg, "failed", vbTextCompare) > 0 Or InStr(1, statusMsg, "invalid", vbTextCompare) > 0 Then
            ws.Cells(r, COL_STATUS).Value = "PARTIAL SUCCESS"
            ws.Cells(r, COL_MESSAGE).Value = "Uploaded " & uploadOkCount & ", Skipped " & skipCount & _
                IIf(skipNotes <> "", " [" & skipNotes & "]", "") & IIf(statusMsg <> "", " | " & statusMsg, "")
            totalFailedRows = totalFailedRows + 1
        Else
            ws.Cells(r, COL_STATUS).Value = "SUCCESS"
            ws.Cells(r, COL_MESSAGE).Value = "Uploaded " & uploadOkCount & " file(s) at " & Format$(Now, "hh:nn:ss") & IIf(statusMsg <> "", " | " & statusMsg, "")
            totalSuccessRows = totalSuccessRows + 1
        End If

        processed = processed + 1
        CheckpointSave processed
NextRow:
        DoEvents
    Next r

    Application.StatusBar = False
    ThisWorkbook.Save
    WriteRunLog "UPLOAD", "INFO", "Bulk upload finished | Success: " & totalSuccessRows & " | Failed/Partial: " & totalFailedRows & " | Skipped: " & totalSkippedRows

    MsgBox IIf(gStopRequested, "Bulk Upload Stopped by User." & vbCrLf & vbCrLf, "Bulk Evidence Upload Complete!" & vbCrLf & vbCrLf) & _
           "Success Rows         : " & totalSuccessRows & vbCrLf & _
           "Failed / Partial Rows: " & totalFailedRows & vbCrLf & _
           "Skipped (Done/NoFile): " & totalSkippedRows, vbInformation, "Bulk Evidence Upload"
    Exit Sub

FatalErr:
    Application.StatusBar = False
    WriteRunLog "UPLOAD", "ERROR", "BulkUploadMatchedEvidences fatal error: " & Err.Description
    MsgBox "Bulk upload error: " & Err.Description, vbCritical, "Upload Error"
End Sub

Private Function AppendNote(ByVal existing As String, ByVal addition As String) As String
    If existing = "" Then
        AppendNote = addition
    Else
        AppendNote = existing & "; " & addition
    End If
End Function

' -----------------------------------------------------------------------------
' Upload one binary file via multipart/form-data to Zephyr Execution Attachment API
' -----------------------------------------------------------------------------
Public Function UploadSingleAttachment(ByVal executionId As String, ByVal filePath As String) As String
    On Error GoTo ErrHandler

    Dim http As Object
    Dim boundary As String
    Dim fileNameOnly As String
    Dim headerText As String
    Dim footerText As String
    Dim headerBytes() As Byte
    Dim fileBytes() As Byte
    Dim footerBytes() As Byte
    Dim body() As Byte
    Dim pos As Long
    Dim i As Long
    Dim attempt As Long
    Dim waitSec As Double
    Dim retryAfter As String
    Dim paceSec As Double

    boundary = "----ExcelBulkBoundary" & Format$(Now, "yyyymmddhhnnss") & CLng(Timer * 100)
    fileNameOnly = Mid$(filePath, InStrRev(filePath, "\") + 1)
    fileBytes = ReadFileBytes(filePath)

    headerText = "--" & boundary & vbCrLf & _
                 "Content-Disposition: form-data; name=""file""; filename=""" & fileNameOnly & """" & vbCrLf & _
                 "Content-Type: application/octet-stream" & vbCrLf & vbCrLf
    footerText = vbCrLf & "--" & boundary & "--" & vbCrLf

    headerBytes = StrConv(headerText, vbFromUnicode)
    footerBytes = StrConv(footerText, vbFromUnicode)

    ReDim body(0 To (UBound(headerBytes) - LBound(headerBytes) + 1) + _
                    (UBound(fileBytes) - LBound(fileBytes) + 1) + _
                    (UBound(footerBytes) - LBound(footerBytes) + 1) - 1)

    pos = 0
    For i = LBound(headerBytes) To UBound(headerBytes): body(pos) = headerBytes(i): pos = pos + 1: Next i
    For i = LBound(fileBytes) To UBound(fileBytes): body(pos) = fileBytes(i): pos = pos + 1: Next i
    For i = LBound(footerBytes) To UBound(footerBytes): body(pos) = footerBytes(i): pos = pos + 1: Next i

    paceSec = GetConfigNumber(CFG_PACE_SECONDS, 1)

    For attempt = 1 To 3
        If gStopRequested Then
            UploadSingleAttachment = "STOPPED"
            Exit Function
        End If

        Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
        http.SetTimeouts 15000, 20000, 120000, 120000
        http.Open "POST", GetJiraBaseUrl() & "/rest/zapi/latest/attachment?entityId=" & executionId & "&entityType=Execution", False
        http.SetRequestHeader "Authorization", BuildAuthHeaderValue()
        http.SetRequestHeader "Accept", "application/json"
        http.SetRequestHeader "X-Atlassian-Token", "nocheck"
        http.SetRequestHeader "Content-Type", "multipart/form-data; boundary=" & boundary

        If paceSec > 0 Then PauseSeconds paceSec
        http.Send body

        If http.Status <> 429 Then
            UploadSingleAttachment = "HTTP " & http.Status & vbCrLf & http.ResponseText
            Set http = Nothing
            Exit Function
        End If

        waitSec = 30 * attempt
        On Error Resume Next
        retryAfter = http.GetResponseHeader("Retry-After")
        On Error GoTo ErrHandler
        If IsNumeric(retryAfter) And CDbl(retryAfter) > 0 Then waitSec = CDbl(retryAfter) + 2
        If waitSec > 60 Then waitSec = 60

        Application.StatusBar = "Upload rate limited (HTTP 429). Waiting " & CLng(waitSec) & "s..."
        Set http = Nothing
        PauseSeconds waitSec
    Next attempt

    UploadSingleAttachment = "HTTP 429 Rate limit exceeded after retries"
    Exit Function

ErrHandler:
    UploadSingleAttachment = "ERROR: " & Err.Description
    Set http = Nothing
End Function
