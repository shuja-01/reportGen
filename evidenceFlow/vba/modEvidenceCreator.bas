Attribute VB_Name = "modEvidenceCreator"
Option Explicit

' =============================================================================
' modEvidenceCreator - Live Word Evidence Document Session Manager
' Lets testers start an evidence session for a Jira Issue Key, paste clipboard
' screenshots with notes into a Word .docx inside <RootFolder>\<IssueKey>\,
' and close with a completion summary.
' =============================================================================

Public Sub LaunchEvidenceCreator()
    If Not TryShowUserForm("frmEvidenceCreator", True) Then
        If ActiveSheet.Name = SHEET_CREATOR Then
            MsgBox "Floating UserForms are only included when built via Create-EvidenceFlow.bat." & vbCrLf & vbCrLf & _
                   "Use the buttons right here on the 'EvidenceCreator' sheet (Browse, Start Session, Add Screenshot, Stop Session).", _
                   vbInformation, "Evidence Creator"
        Else
            On Error Resume Next
            ThisWorkbook.Worksheets(SHEET_CREATOR).Activate
        End If
    End If
End Sub

' -----------------------------------------------------------------------------
' Start a new Word evidence document session
' -----------------------------------------------------------------------------
Public Function StartEvidenceSession( _
    ByVal RootFolder As String, _
    ByVal IssueKey As String _
) As Boolean
    On Error GoTo ErrorHandler

    Dim FileSystem As Object
    Dim DocumentName As String

    StartEvidenceSession = False
    RootFolder = Trim$(RootFolder)
    IssueKey = UCase$(Trim$(IssueKey))

    ' Validate inputs
    If RootFolder = "" Then
        MsgBox "Root Folder is required.", vbExclamation, "Evidence Creator"
        Exit Function
    End If

    If IssueKey = "" Then
        MsgBox "Jira Issue Key is required.", vbExclamation, "Evidence Creator"
        Exit Function
    End If

    If InStr(1, IssueKey, "-", vbTextCompare) = 0 Then
        MsgBox "Enter a valid Jira Issue Key." & vbCrLf & "Example: TMRW-12345", vbExclamation, "Evidence Creator"
        Exit Function
    End If

    Set FileSystem = CreateObject("Scripting.FileSystemObject")

    If Not FileSystem.FolderExists(RootFolder) Then
        MsgBox "The selected root folder does not exist:" & vbCrLf & RootFolder, vbCritical, "Evidence Creator"
        Exit Function
    End If

    If Right$(RootFolder, 1) = "\" Then
        RootFolder = Left$(RootFolder, Len(RootFolder) - 1)
    End If

    ' Create or reuse Jira Issue subfolder
    gEvidenceIssueFolder = RootFolder & "\" & IssueKey
    If Not FileSystem.FolderExists(gEvidenceIssueFolder) Then
        FileSystem.CreateFolder gEvidenceIssueFolder
    End If

    ' Create unique Word filename
    DocumentName = IssueKey & "_Evidence_" & Format$(Now, "yyyyMMdd_HHmmss") & ".docx"
    gEvidenceDocumentPath = gEvidenceIssueFolder & "\" & DocumentName

    If FileSystem.FileExists(gEvidenceDocumentPath) Then
        gEvidenceDocumentPath = gEvidenceIssueFolder & "\" & IssueKey & "_Evidence_" & _
                                Format$(Now, "yyyyMMdd_HHmmss") & "_" & Format$(Timer * 100, "0") & ".docx"
    End If

    ' Start hidden Word instance
    Set gEvidenceWordApp = CreateObject("Word.Application")
    gEvidenceWordApp.Visible = False
    gEvidenceWordApp.DisplayAlerts = 0

    Set gEvidenceWordDoc = gEvidenceWordApp.Documents.Add

    ' Add document header
    With gEvidenceWordDoc.Content
        .InsertAfter "Test Evidence" & vbCrLf
        .InsertAfter "Jira Issue Key: " & IssueKey & vbCrLf
        .InsertAfter "Session Started: " & Format$(Now, "dd-mmm-yyyy hh:mm:ss") & vbCrLf
        .InsertAfter String$(60, "-") & vbCrLf & vbCrLf
    End With

    ' 16 = standard DOCX format (wdFormatXMLDocument)
    gEvidenceWordDoc.SaveAs2 gEvidenceDocumentPath, 16

    ' Save active session values
    gEvidenceRootFolder = RootFolder
    gEvidenceIssueKey = IssueKey
    gEvidenceScreenshotCount = 0
    gEvidenceSessionActive = True

    ' Automatically activate 1-Key global full-screen capture hotkey (default: F8)
    StartGlobalHotkeyMonitor

    StartEvidenceSession = True
    Set FileSystem = Nothing
    Exit Function

ErrorHandler:
    StartEvidenceSession = False
    gEvidenceSessionActive = False

    On Error Resume Next
    If Not gEvidenceWordDoc Is Nothing Then gEvidenceWordDoc.Close False
    If Not gEvidenceWordApp Is Nothing Then gEvidenceWordApp.Quit
    Set gEvidenceWordDoc = Nothing
    Set gEvidenceWordApp = Nothing
    Set FileSystem = Nothing
    On Error GoTo 0

    MsgBox "The evidence session could not be started." & vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, vbCritical, "Evidence Creator"
End Function

' -----------------------------------------------------------------------------
' Capture current clipboard screenshot and append to active Word document
' -----------------------------------------------------------------------------
Public Function AddScreenshotToSession(Optional ByVal ScreenshotNote As String = "") As Boolean
    On Error GoTo ErrorHandler

    Dim endRange As Object
    Dim tempPng As String
    Dim newPic As Object
    Dim nextShotNum As Long

    AddScreenshotToSession = False

    If Not gEvidenceSessionActive Then
        MsgBox "No active evidence session. Click 'Start Session' first.", vbExclamation, "Evidence Creator"
        Exit Function
    End If

    If gEvidenceWordDoc Is Nothing Then
        MsgBox "The active evidence document is not available.", vbCritical, "Evidence Creator"
        Exit Function
    End If

    Dim beforeShapes As Long
    Dim addedViaWordPaste As Boolean

    ' Export clipboard image cleanly to temp PNG; if that fails, try direct Word paste
    tempPng = Environ$("TEMP") & "\EF_Shot_" & Format$(Now, "yyyyMMdd_HHmmss") & "_" & CLng(Timer * 100) & ".png"
    nextShotNum = gEvidenceScreenshotCount + 1
    ScreenshotNote = Trim$(ScreenshotNote)

    If SaveManualClipboardImage(tempPng) Then
        Set endRange = gEvidenceWordDoc.Content
        endRange.Collapse 0
        endRange.InsertAfter "Screenshot #" & nextShotNum & " (" & Format$(Now, "dd-mmm-yyyy hh:mm:ss") & ")" & vbCrLf
        If ScreenshotNote <> "" Then
            endRange.Collapse 0
            endRange.InsertAfter "Note: " & ScreenshotNote & vbCrLf
        End If
        endRange.Collapse 0
        Set newPic = gEvidenceWordDoc.InlineShapes.AddPicture(FileName:=tempPng, LinkToFile:=False, SaveWithDocument:=True, Range:=endRange)
        If Not newPic Is Nothing Then
            newPic.LockAspectRatio = True
            If newPic.Width > 460 Then newPic.Width = 460
        End If
    Else
        beforeShapes = gEvidenceWordDoc.InlineShapes.Count
        Set endRange = gEvidenceWordDoc.Content
        endRange.Collapse 0
        On Error Resume Next
        endRange.Paste
        On Error GoTo ErrorHandler
        If gEvidenceWordDoc.InlineShapes.Count > beforeShapes Then
            addedViaWordPaste = True
            Set newPic = gEvidenceWordDoc.InlineShapes(gEvidenceWordDoc.InlineShapes.Count)
            newPic.LockAspectRatio = True
            If newPic.Width > 460 Then newPic.Width = 460
            endRange.InsertBefore "Screenshot #" & nextShotNum & " (" & Format$(Now, "dd-mmm-yyyy hh:mm:ss") & ")" & vbCrLf & _
                                  IIf(ScreenshotNote <> "", "Note: " & ScreenshotNote & vbCrLf, "")
        Else
            MsgBox "The clipboard does not contain a screenshot." & vbCrLf & vbCrLf & _
                   "Take a screenshot (Win + Shift + S or PrtScn), do not copy anything else, then click 'Add Screenshot'.", _
                   vbExclamation, "Evidence Creator"
            Exit Function
        End If
    End If

    Set endRange = gEvidenceWordDoc.Content
    endRange.Collapse 0
    endRange.InsertAfter vbCrLf & String$(50, "-") & vbCrLf & vbCrLf

    gEvidenceWordDoc.Save
    gEvidenceScreenshotCount = nextShotNum
    AddScreenshotToSession = True

    On Error Resume Next
    If Dir$(tempPng) <> "" Then Kill tempPng
    Set newPic = Nothing
    Set endRange = Nothing
    Exit Function

ErrorHandler:
    AddScreenshotToSession = False
    On Error Resume Next
    If tempPng <> "" And Dir$(tempPng) <> "" Then Kill tempPng
    On Error GoTo 0
    MsgBox "Could not add screenshot to evidence document." & vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, vbCritical, "Evidence Creator"
End Function

' -----------------------------------------------------------------------------
' Stop active Word evidence session cleanly and write summary footer
' -----------------------------------------------------------------------------
Public Function StopEvidenceSession() As Boolean
    On Error GoTo ErrorHandler

    Dim endRange As Object
    StopEvidenceSession = False

    If Not gEvidenceSessionActive Then
        MsgBox "No active evidence session.", vbExclamation, "Evidence Creator"
        Exit Function
    End If

    If gEvidenceWordDoc Is Nothing Then
        MsgBox "The active evidence document is not available.", vbCritical, "Evidence Creator"
        Exit Function
    End If

    ' Stop hotkey timer first and flush any queued 1-key screenshots before saving
    If Not gManualExecutionActive Then StopGlobalHotkeyMonitor
    ProcessQueuedCaptures

    Set endRange = gEvidenceWordDoc.Content
    endRange.Collapse 0
    endRange.InsertAfter vbCrLf & String$(60, "-") & vbCrLf
    endRange.Collapse 0
    endRange.InsertAfter "Evidence Session Completed" & vbCrLf
    endRange.Collapse 0
    endRange.InsertAfter "Session Ended: " & Format$(Now, "dd-mmm-yyyy hh:mm:ss") & vbCrLf
    endRange.Collapse 0
    endRange.InsertAfter "Total Screenshots: " & gEvidenceScreenshotCount & vbCrLf

    gEvidenceWordDoc.Save
    gEvidenceWordDoc.Close False
    Set gEvidenceWordDoc = Nothing

    If Not gEvidenceWordApp Is Nothing Then
        gEvidenceWordApp.Quit
        Set gEvidenceWordApp = Nothing
    End If

    Set endRange = Nothing
    gEvidenceSessionActive = False
    If Not gManualExecutionActive Then StopGlobalHotkeyMonitor
    StopEvidenceSession = True
    Exit Function

ErrorHandler:
    StopEvidenceSession = False
    MsgBox "The evidence session could not be stopped cleanly." & vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, vbCritical, "Evidence Creator"
End Function

' -----------------------------------------------------------------------------
' Emergency cleanup when workbook closes while a session is open
' -----------------------------------------------------------------------------
Public Sub CleanupEvidenceSession()
    On Error Resume Next
    Application.StatusBar = "Closing the active evidence session..."
    DoEvents

    If Not gEvidenceWordDoc Is Nothing Then
        gEvidenceWordDoc.Save
        gEvidenceWordDoc.Close False
        Set gEvidenceWordDoc = Nothing
    End If

    If Not gEvidenceWordApp Is Nothing Then
        gEvidenceWordApp.Quit
        Set gEvidenceWordApp = Nothing
    End If

    gEvidenceSessionActive = False
    StopGlobalHotkeyMonitor
    Application.StatusBar = False
End Sub

' -----------------------------------------------------------------------------
' Fast Append of a pre-captured image file (JPG/PNG) into active Word doc
' Auto-saves every 5 shots (and always on Stop/Close) to avoid 2s per-shot lag!
' -----------------------------------------------------------------------------
Public Function AppendImageFileToEvidenceDoc(ByVal ImagePath As String, Optional ByVal ScreenshotNote As String = "") As Boolean
    On Error GoTo ErrorHandler

    Dim endRange As Object
    Dim newPic As Object
    Dim nextShotNum As Long

    AppendImageFileToEvidenceDoc = False
    If Not gEvidenceSessionActive Or gEvidenceWordDoc Is Nothing Then Exit Function
    If Dir$(ImagePath) = "" Then Exit Function

    nextShotNum = gEvidenceScreenshotCount + 1
    ScreenshotNote = Trim$(ScreenshotNote)

    Set endRange = gEvidenceWordDoc.Content
    endRange.Collapse 0
    endRange.InsertAfter "Screenshot #" & nextShotNum & " (" & Format$(Now, "dd-mmm-yyyy hh:mm:ss") & ")" & vbCrLf & _
                         IIf(ScreenshotNote <> "", "Note: " & ScreenshotNote & vbCrLf, "")

    endRange.Collapse 0
    Set newPic = gEvidenceWordDoc.InlineShapes.AddPicture(FileName:=ImagePath, LinkToFile:=False, SaveWithDocument:=True, Range:=endRange)
    If Not newPic Is Nothing Then
        newPic.LockAspectRatio = True
        If newPic.Width > 460 Then newPic.Width = 460
    End If

    Set endRange = gEvidenceWordDoc.Content
    endRange.Collapse 0
    endRange.InsertAfter vbCrLf & String$(50, "-") & vbCrLf & vbCrLf

    gEvidenceScreenshotCount = nextShotNum
    ' Checkpoint-save Word doc every 5 shots (full save also runs on Stop/Close)
    If (nextShotNum Mod 5) = 0 Then gEvidenceWordDoc.Save

    AppendImageFileToEvidenceDoc = True
    Set newPic = Nothing
    Set endRange = Nothing
    Exit Function

ErrorHandler:
    AppendImageFileToEvidenceDoc = False
End Function

Public Function CaptureFullScreenToEvidenceDoc(Optional ByVal ScreenshotNote As String = "") As Boolean
    Dim tempImg As String
    tempImg = Environ$("TEMP") & "\EF_Full_" & Format$(Now, "yyyyMMdd_HHmmss") & "_" & CLng(Timer * 100) & ".jpg"
    If CaptureFullScreenToImage(tempImg) Then
        CaptureFullScreenToEvidenceDoc = AppendImageFileToEvidenceDoc(tempImg, ScreenshotNote)
    End If
    On Error Resume Next
    If Dir$(tempImg) <> "" Then Kill tempImg
End Function
