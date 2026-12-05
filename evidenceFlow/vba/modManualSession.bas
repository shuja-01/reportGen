Attribute VB_Name = "modManualSession"
Option Explicit

' =============================================================================
' modManualSession - Live Screenshot Upload & Consolidated Word Doc Generator
' Captures clipboard screenshots -> saves PNG + optional Note -> uploads live
' to Zephyr Execution -> optionally compiles a Word .docx at end of test!
' =============================================================================

Public Sub LaunchManualExecution()
    If gManualExecutionActive Then
        If TryShowUserForm("frmManualExecution", True) Then
            MsgBox "A manual execution session is already active.", vbInformation, "EvidenceFlow"
            Exit Sub
        End If
    End If

    If Not TryShowUserForm("frmManualExecution", True) Then
        On Error Resume Next
        ThisWorkbook.Worksheets(SHEET_MANUAL).Activate
    End If
End Sub

' -----------------------------------------------------------------------------
' Start Manual Execution Session (creates unique temporary session folder)
' -----------------------------------------------------------------------------
Public Function StartManualExecutionSession() As Boolean
    On Error GoTo ErrorHandler

    Dim FileSystem As Object
    Dim TempRootFolder As String
    Dim SessionFolderName As String

    StartManualExecutionSession = False

    If Trim$(gManualJiraUrl) = "" Then
        MsgBox "Jira URL is missing.", vbExclamation, "EvidenceFlow"
        Exit Function
    End If
    If Trim$(gManualUsername) = "" Then
        MsgBox "Jira username is missing.", vbExclamation, "EvidenceFlow"
        Exit Function
    End If
    If Trim$(gManualPassword) = "" Then
        MsgBox "Jira password is missing.", vbExclamation, "EvidenceFlow"
        Exit Function
    End If
    If Trim$(gManualIssueKey) = "" Then
        MsgBox "Jira issue key is missing.", vbExclamation, "EvidenceFlow"
        Exit Function
    End If
    If Trim$(gManualExecutionId) = "" Then
        MsgBox "Execution ID is missing. Fetch the Execution ID before starting.", vbExclamation, "EvidenceFlow"
        Exit Function
    End If

    Set FileSystem = CreateObject("Scripting.FileSystemObject")
    TempRootFolder = Environ$("TEMP") & "\EvidenceFlowManualExecution"
    If Not FileSystem.FolderExists(TempRootFolder) Then
        FileSystem.CreateFolder TempRootFolder
    End If

    SessionFolderName = Trim$(gManualIssueKey) & "_" & Format$(Now, "yyyyMMdd_HHmmss")
    gManualSessionFolder = TempRootFolder & "\" & SessionFolderName
    If FileSystem.FolderExists(gManualSessionFolder) Then
        gManualSessionFolder = gManualSessionFolder & "_" & Format$(Timer * 100, "0")
    End If
    FileSystem.CreateFolder gManualSessionFolder

    gManualScreenshotCount = 0
    gManualExecutionActive = True
    gManualClipboardMonitoring = True
    StartGlobalHotkeyMonitor
    StartManualExecutionSession = True

CleanExit:
    Set FileSystem = Nothing
    Exit Function

ErrorHandler:
    gManualExecutionActive = False
    gManualClipboardMonitoring = False
    StartManualExecutionSession = False
    MsgBox "The manual execution session could not be started." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, vbCritical, "EvidenceFlow"
    Resume CleanExit
End Function

' (SaveManualClipboardImage is now provided in modClipboard.bas)

' -----------------------------------------------------------------------------
' Read binary file into Byte array using ADODB.Stream
' -----------------------------------------------------------------------------
Public Function ReadManualFileBytes(ByVal FilePath As String) As Byte()
    On Error GoTo ErrorHandler
    Dim Stream As Object
    Set Stream = CreateObject("ADODB.Stream")
    Stream.Type = 1
    Stream.Open
    Stream.LoadFromFile FilePath
    ReadManualFileBytes = Stream.Read
CleanExit:
    On Error Resume Next
    If Not Stream Is Nothing Then Stream.Close
    Set Stream = Nothing
    Exit Function
ErrorHandler:
    Resume CleanExit
End Function

' -----------------------------------------------------------------------------
' Upload a single PNG screenshot to Zephyr Execution Attachment API
' -----------------------------------------------------------------------------
Public Function UploadManualScreenshot( _
    ByVal ExecutionId As String, _
    ByVal ScreenshotPath As String _
) As String
    On Error GoTo ErrorHandler

    Dim Http As Object
    Dim Boundary As String
    Dim AuthToken As String
    Dim FileNameOnly As String
    Dim RequestUrl As String
    Dim HeaderText As String
    Dim FooterText As String
    Dim FileBytes() As Byte
    Dim HeaderBytes() As Byte
    Dim FooterBytes() As Byte
    Dim RequestBody() As Byte
    Dim BodyStream As Object
    Dim MimeType As String
    Dim RetryCount As Long

    If Trim$(ExecutionId) = "" Then
        UploadManualScreenshot = "ERROR: Execution ID is missing."
        Exit Function
    End If
    If Dir$(ScreenshotPath) = "" Then
        UploadManualScreenshot = "ERROR: Screenshot file does not exist."
        Exit Function
    End If

    Boundary = "----EvidenceFlowBoundary" & Format$(Now, "yyyyMMddHHmmss") & CLng(Timer * 100)
    AuthToken = ManualEncodeBase64(gManualUsername & ":" & gManualPassword)
    FileNameOnly = GetManualFileName(ScreenshotPath)
    RequestUrl = gManualJiraUrl & "/rest/zapi/latest/attachment?entityId=" & Trim$(ExecutionId) & "&entityType=Execution"
    FileBytes = ReadManualFileBytes(ScreenshotPath)

    If LCase$(Right$(FileNameOnly, 4)) = ".jpg" Or LCase$(Right$(FileNameOnly, 5)) = ".jpeg" Then
        MimeType = "image/jpeg"
    Else
        MimeType = "image/png"
    End If

    HeaderText = "--" & Boundary & vbCrLf & _
                 "Content-Disposition: form-data; name=""file""; filename=""" & FileNameOnly & """" & vbCrLf & _
                 "Content-Type: " & MimeType & vbCrLf & vbCrLf
    FooterText = vbCrLf & "--" & Boundary & "--" & vbCrLf

    HeaderBytes = StrConv(HeaderText, vbFromUnicode)
    FooterBytes = StrConv(FooterText, vbFromUnicode)

    ' Instant binary assembly via ADODB.Stream (<2ms instead of byte-by-byte loop!)
    Set BodyStream = CreateObject("ADODB.Stream")
    BodyStream.Type = 1
    BodyStream.Open
    BodyStream.Write HeaderBytes
    BodyStream.Write FileBytes
    BodyStream.Write FooterBytes
    BodyStream.Position = 0
    RequestBody = BodyStream.Read
    BodyStream.Close
    Set BodyStream = Nothing

    For RetryCount = 1 To 3
        Set Http = CreateObject("WinHttp.WinHttpRequest.5.1")
        Http.SetTimeouts 15000, 20000, 90000, 90000
        Http.Open "POST", RequestUrl, False
        Http.setRequestHeader "Authorization", "Basic " & AuthToken
        Http.setRequestHeader "Accept", "application/json"
        Http.setRequestHeader "X-Atlassian-Token", "nocheck"
        Http.setRequestHeader "Content-Type", "multipart/form-data; boundary=" & Boundary

        Http.Send RequestBody

        If Http.Status <> 429 Then
            UploadManualScreenshot = "HTTP " & Http.Status & vbCrLf & Http.ResponseText
            Set Http = Nothing
            Exit Function
        End If

        Application.StatusBar = "EvidenceFlow: upload rate limited. Retry " & RetryCount & " of 3..."
        DoEvents
        Set Http = Nothing
        ManualPauseSeconds 30
    Next RetryCount

    UploadManualScreenshot = "HTTP 429 Rate limit exceeded"
    Exit Function

ErrorHandler:
    Set Http = Nothing
    UploadManualScreenshot = "ERROR: " & Err.Description
End Function

' -----------------------------------------------------------------------------
' Capture Clipboard Screenshot -> Save PNG + Optional Note -> Upload to Zephyr
' -----------------------------------------------------------------------------
Public Function CaptureAndUploadManualScreenshot(ByVal ScreenshotNote As String) As Boolean
    On Error GoTo ErrorHandler

    Dim ScreenshotNumber As Long
    Dim ScreenshotPath As String
    Dim NoteFilePath As String
    Dim UploadResult As String
    Dim FileNumber As Integer

    CaptureAndUploadManualScreenshot = False

    If Not gManualExecutionActive Then
        MsgBox "No manual execution session is active.", vbExclamation, "EvidenceFlow"
        Exit Function
    End If

    ScreenshotNumber = gManualScreenshotCount + 1
    ScreenshotPath = gManualSessionFolder & "\" & gManualIssueKey & "_Shot_" & _
                     Format$(ScreenshotNumber, "000") & "_" & Format$(Now, "yyyyMMdd_HHmmss") & ".png"

    If Not SaveManualClipboardImage(ScreenshotPath) Then
        MsgBox "The clipboard does not contain a screenshot." & vbCrLf & vbCrLf & _
               "Press Win + Shift + S, select an area, then click 'Upload Clipboard Now'.", _
               vbExclamation, "EvidenceFlow"
        Exit Function
    End If

    If Trim$(ScreenshotNote) <> "" Then
        NoteFilePath = Left$(ScreenshotPath, Len(ScreenshotPath) - 4) & ".txt"
        FileNumber = FreeFile
        Open NoteFilePath For Output As #FileNumber
        Print #FileNumber, Trim$(ScreenshotNote)
        Close #FileNumber
    End If

    UploadResult = UploadManualScreenshot(gManualExecutionId, ScreenshotPath)
    If InStr(1, UploadResult, "HTTP 200", vbTextCompare) = 0 And InStr(1, UploadResult, "HTTP 201", vbTextCompare) = 0 Then
        MsgBox "The screenshot was saved locally but could not be uploaded." & vbCrLf & vbCrLf & _
               "File: " & ScreenshotPath & vbCrLf & Left$(UploadResult, 300), vbCritical, "EvidenceFlow"
        Exit Function
    End If

    gManualScreenshotCount = ScreenshotNumber
    CaptureAndUploadManualScreenshot = True
    Exit Function

ErrorHandler:
    On Error Resume Next
    If FileNumber > 0 Then Close #FileNumber
    On Error GoTo 0
    MsgBox "The screenshot could not be processed." & vbCrLf & Err.Description, vbCritical, "EvidenceFlow"
End Function

' -----------------------------------------------------------------------------
' Fast Upload of a pre-captured image (JPG/PNG) into Manual Execution session
' -----------------------------------------------------------------------------
Public Function UploadPreCapturedManualImage(ByVal SourceImagePath As String, ByVal ScreenshotNote As String) As Boolean
    On Error GoTo ErrorHandler

    Dim ScreenshotNumber As Long
    Dim Ext As String
    Dim ScreenshotPath As String
    Dim NoteFilePath As String
    Dim UploadResult As String
    Dim FileNumber As Integer

    UploadPreCapturedManualImage = False
    If Not gManualExecutionActive Then Exit Function
    If Dir$(SourceImagePath) = "" Then Exit Function

    Ext = LCase$(Mid$(SourceImagePath, InStrRev(SourceImagePath, ".")))
    ScreenshotNumber = gManualScreenshotCount + 1
    ScreenshotPath = gManualSessionFolder & "\" & gManualIssueKey & "_Shot_" & _
                     Format$(ScreenshotNumber, "000") & "_" & Format$(Now, "yyyyMMdd_HHmmss") & Ext

    FileCopy SourceImagePath, ScreenshotPath

    If Trim$(ScreenshotNote) <> "" Then
        NoteFilePath = Left$(ScreenshotPath, InStrRev(ScreenshotPath, ".") - 1) & ".txt"
        FileNumber = FreeFile
        Open NoteFilePath For Output As #FileNumber
        Print #FileNumber, Trim$(ScreenshotNote)
        Close #FileNumber
    End If

    UploadResult = UploadManualScreenshot(gManualExecutionId, ScreenshotPath)
    If InStr(1, UploadResult, "HTTP 200", vbTextCompare) = 0 And InStr(1, UploadResult, "HTTP 201", vbTextCompare) = 0 Then
        Application.StatusBar = "EvidenceFlow: Screenshot saved locally but upload failed (" & Left$(UploadResult, 80) & ")"
        Exit Function
    End If

    gManualScreenshotCount = ScreenshotNumber
    UploadPreCapturedManualImage = True
    Exit Function

ErrorHandler:
    On Error Resume Next
    If FileNumber > 0 Then Close #FileNumber
    UploadPreCapturedManualImage = False
End Function

Public Function CaptureFullScreenAndUploadManual(ByVal ScreenshotNote As String) As Boolean
    Dim tempImg As String
    tempImg = Environ$("TEMP") & "\EF_Man_" & Format$(Now, "yyyyMMdd_HHmmss") & "_" & CLng(Timer * 100) & ".jpg"
    If CaptureFullScreenToImage(tempImg) Then
        CaptureFullScreenAndUploadManual = UploadPreCapturedManualImage(tempImg, ScreenshotNote)
    End If
    On Error Resume Next
    If Dir$(tempImg) <> "" Then Kill tempImg
End Function

Public Function StopManualExecutionSession() As Boolean
    On Error GoTo ErrorHandler
    StopManualExecutionSession = False

    If Not gManualExecutionActive Then
        MsgBox "No manual execution session is active.", vbExclamation, "EvidenceFlow"
        Exit Function
    End If

    ' Stop hotkey timer first and flush any queued 1-key screenshots before ending
    If Not gEvidenceSessionActive Then StopGlobalHotkeyMonitor
    ProcessQueuedCaptures

    gManualClipboardMonitoring = False
    gManualExecutionActive = False
    Application.StatusBar = False
    StopManualExecutionSession = True
    Exit Function

ErrorHandler:
    gManualClipboardMonitoring = False
    gManualExecutionActive = False
    Application.StatusBar = False
    MsgBox "The manual execution session could not be stopped." & vbCrLf & Err.Description, vbCritical, "EvidenceFlow"
End Function

Public Function GetManualFileName(ByVal FullFilePath As String) As String
    GetManualFileName = Mid$(FullFilePath, InStrRev(FullFilePath, "\") + 1)
End Function

Public Function ReadManualScreenshotNote(ByVal NoteFilePath As String) As String
    On Error GoTo ErrorHandler
    Dim FileNumber As Integer
    Dim CurrentLine As String
    Dim NoteText As String

    If Dir$(NoteFilePath) = "" Then Exit Function
    FileNumber = FreeFile
    Open NoteFilePath For Input As #FileNumber
    Do While Not EOF(FileNumber)
        Line Input #FileNumber, CurrentLine
        If NoteText <> "" Then NoteText = NoteText & vbCrLf
        NoteText = NoteText & CurrentLine
    Loop
    Close #FileNumber
    ReadManualScreenshotNote = NoteText
    Exit Function
ErrorHandler:
    On Error Resume Next
    If FileNumber > 0 Then Close #FileNumber
    ReadManualScreenshotNote = ""
End Function

' -----------------------------------------------------------------------------
' Create Consolidated Word Document from All Captured Session Screenshots
' -----------------------------------------------------------------------------
Public Function CreateManualSessionWordDocument(ByVal OutputFolder As String) As String
    On Error GoTo ErrorHandler

    Dim WordApp As Object
    Dim WordDoc As Object
    Dim InsertRange As Object
    Dim InlineImage As Object
    Dim ScreenshotFiles As Collection
    Dim FileName As String
    Dim DocumentPath As String
    Dim ScreenshotItem As Variant
    Dim ScreenshotPath As String
    Dim NoteFilePath As String
    Dim ScreenshotNote As String
    Dim ScreenshotNumber As Long

    CreateManualSessionWordDocument = ""
    OutputFolder = Trim$(OutputFolder)
    If OutputFolder = "" Or Dir$(OutputFolder, vbDirectory) = "" Then
        MsgBox "The selected output folder does not exist.", vbCritical, "EvidenceFlow"
        Exit Function
    End If
    If Right$(OutputFolder, 1) = "\" Then OutputFolder = Left$(OutputFolder, Len(OutputFolder) - 1)

    If Trim$(gManualSessionFolder) = "" Then
        MsgBox "The temporary execution folder is missing.", vbExclamation, "EvidenceFlow"
        Exit Function
    End If

    Set ScreenshotFiles = New Collection
    FileName = Dir$(gManualSessionFolder & "\*.*")
    Do While FileName <> ""
        Dim lowerF As String
        lowerF = LCase$(FileName)
        If Right$(lowerF, 4) = ".jpg" Or Right$(lowerF, 5) = ".jpeg" Or Right$(lowerF, 4) = ".png" Then
            ScreenshotFiles.Add gManualSessionFolder & "\" & FileName
        End If
        FileName = Dir$
    Loop

    If ScreenshotFiles.Count = 0 Then
        MsgBox "No screenshots were found for this session.", vbExclamation, "EvidenceFlow"
        Exit Function
    End If

    DocumentPath = OutputFolder & "\" & gManualIssueKey & "_ManualExecution_" & Format$(Now, "yyyyMMdd_HHmmss") & ".docx"

    Set WordApp = CreateObject("Word.Application")
    WordApp.Visible = False
    WordApp.DisplayAlerts = 0
    Set WordDoc = WordApp.Documents.Add

    Set InsertRange = WordDoc.Content
    InsertRange.InsertAfter "Manual Test Execution Evidence" & vbCrLf
    InsertRange.Collapse 0
    InsertRange.InsertAfter "Jira Issue Key: " & gManualIssueKey & vbCrLf
    InsertRange.Collapse 0
    InsertRange.InsertAfter "Execution ID: " & gManualExecutionId & vbCrLf
    InsertRange.Collapse 0
    InsertRange.InsertAfter "Document Created: " & Format$(Now, "dd-mmm-yyyy hh:mm:ss") & vbCrLf
    InsertRange.Collapse 0
    InsertRange.InsertAfter String$(60, "-") & vbCrLf & vbCrLf

    ScreenshotNumber = 0
    For Each ScreenshotItem In ScreenshotFiles
        ScreenshotNumber = ScreenshotNumber + 1
        ScreenshotPath = CStr(ScreenshotItem)
        NoteFilePath = Left$(ScreenshotPath, InStrRev(ScreenshotPath, ".") - 1) & ".txt"
        ScreenshotNote = ReadManualScreenshotNote(NoteFilePath)

        Application.StatusBar = "EvidenceFlow: adding screenshot " & ScreenshotNumber & " of " & ScreenshotFiles.Count & " to Word..."
        DoEvents

        Set InsertRange = WordDoc.Content
        InsertRange.Collapse 0
        InsertRange.InsertAfter "Screenshot #" & ScreenshotNumber & vbCrLf
        InsertRange.Collapse 0
        InsertRange.InsertAfter "Image File: " & GetManualFileName(ScreenshotPath) & vbCrLf
        If Trim$(ScreenshotNote) <> "" Then
            InsertRange.Collapse 0
            InsertRange.InsertAfter "Note: " & Trim$(ScreenshotNote) & vbCrLf
        End If
        InsertRange.Collapse 0
        Set InlineImage = WordDoc.InlineShapes.AddPicture(FileName:=ScreenshotPath, LinkToFile:=False, SaveWithDocument:=True, Range:=InsertRange)
        If Not InlineImage Is Nothing Then
            InlineImage.LockAspectRatio = True
            If InlineImage.Width > 460 Then InlineImage.Width = 460
        End If

        Set InsertRange = WordDoc.Content
        InsertRange.Collapse 0
        InsertRange.InsertAfter vbCrLf & String$(50, "-") & vbCrLf & vbCrLf
    Next ScreenshotItem

    Set InsertRange = WordDoc.Content
    InsertRange.Collapse 0
    InsertRange.InsertAfter "Manual Execution Evidence Completed" & vbCrLf
    InsertRange.Collapse 0
    InsertRange.InsertAfter "Total Screenshots Included: " & ScreenshotFiles.Count & vbCrLf

    WordDoc.SaveAs2 DocumentPath, 16
    WordDoc.Close False
    WordApp.Quit

    Application.StatusBar = False
    CreateManualSessionWordDocument = DocumentPath
    Exit Function

ErrorHandler:
    On Error Resume Next
    If Not WordDoc Is Nothing Then WordDoc.Close False
    If Not WordApp Is Nothing Then WordApp.Quit
    Application.StatusBar = False
    On Error GoTo 0
    MsgBox "The Word evidence document could not be created." & vbCrLf & Err.Description, vbCritical, "EvidenceFlow"
End Function
