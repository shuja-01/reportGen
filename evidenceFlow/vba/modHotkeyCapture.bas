Attribute VB_Name = "modHotkeyCapture"
Option Explicit

' =============================================================================
' modHotkeyCapture - Instant 1-Key Global Full-Screen Capture (35ms SetTimer)
' Uses 100% built-in Windows OS DLLs (user32, gdi32, gdiplus, ole32):
'   - Polls physical key state bit 15 (&H8000) every 35ms via SetTimer so
'     Chrome, Excel, Notepad, or any app can NEVER steal the keypress!
'   - Edge-triggered (fires once per press; never repeats while held).
'   - Snaps full screen to fast ~120KB JPEG (~25ms) + instant Beep, then
'     queues upload/Word-append safely onto Excel's main macro loop.
' =============================================================================

Private Const SRCCOPY As Long = &HCC0020
Private Const DESKTOPVERTRES As Long = 117
Private Const DESKTOPHORZRES As Long = 118
Private Const SM_CXSCREEN As Long = 0
Private Const SM_CYSCREEN As Long = 1
Private Const JPEG_ENCODER_CLSID As String = "{557CF401-1A04-11D3-9A73-0000F81EF32E}"
Private Const PNG_ENCODER_CLSID As String = "{557CF406-1A04-11D3-9A73-0000F81EF32E}"
Private Const POLL_INTERVAL_MS As Long = 35
Private Const CAPTURE_COOLDOWN_SEC As Double = 1.2

Private Type GUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

#If VBA7 Then
    Private Type GdiplusStartupInput
        GdiplusVersion As Long
        DebugEventCallback As LongPtr
        SuppressBackgroundThread As Long
        SuppressExternalCodecs As Long
    End Type

    Private Declare PtrSafe Function SetTimer Lib "user32.dll" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
    Private Declare PtrSafe Function KillTimer Lib "user32.dll" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr) As Long
    Private Declare PtrSafe Function GetAsyncKeyState Lib "user32.dll" (ByVal vKey As Long) As Integer
    Private Declare PtrSafe Function GetDC Lib "user32.dll" (ByVal hWnd As LongPtr) As LongPtr
    Private Declare PtrSafe Function ReleaseDC Lib "user32.dll" (ByVal hWnd As LongPtr, ByVal hDC As LongPtr) As Long
    Private Declare PtrSafe Function GetSystemMetrics Lib "user32.dll" (ByVal nIndex As Long) As Long

    Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32.dll" (ByVal hDC As LongPtr, ByVal nIndex As Long) As Long
    Private Declare PtrSafe Function CreateCompatibleDC Lib "gdi32.dll" (ByVal hDC As LongPtr) As LongPtr
    Private Declare PtrSafe Function CreateCompatibleBitmap Lib "gdi32.dll" (ByVal hDC As LongPtr, ByVal nWidth As Long, ByVal nHeight As Long) As LongPtr
    Private Declare PtrSafe Function SelectObject Lib "gdi32.dll" (ByVal hDC As LongPtr, ByVal hObject As LongPtr) As LongPtr
    Private Declare PtrSafe Function BitBlt Lib "gdi32.dll" (ByVal hDestDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As LongPtr, ByVal xSrc As Long, ByVal ySrc As Long, ByVal dwRop As Long) As Long
    Private Declare PtrSafe Function DeleteObject Lib "gdi32.dll" (ByVal hObject As LongPtr) As Long
    Private Declare PtrSafe Function DeleteDC Lib "gdi32.dll" (ByVal hDC As LongPtr) As Long

    Private Declare PtrSafe Function GdiplusStartup Lib "gdiplus.dll" (ByRef token As LongPtr, ByRef inputBuf As GdiplusStartupInput, Optional ByVal outputBuf As LongPtr = 0) As Long
    Private Declare PtrSafe Sub GdiplusShutdown Lib "gdiplus.dll" (ByVal token As LongPtr)
    Private Declare PtrSafe Function GdipCreateBitmapFromHBITMAP Lib "gdiplus.dll" (ByVal hbm As LongPtr, ByVal hPal As LongPtr, ByRef bitmap As LongPtr) As Long
    Private Declare PtrSafe Function GdipSaveImageToFile Lib "gdiplus.dll" (ByVal image As LongPtr, ByVal fileName As LongPtr, ByRef clsidEncoder As GUID, ByVal encoderParams As LongPtr) As Long
    Private Declare PtrSafe Function GdipDisposeImage Lib "gdiplus.dll" (ByVal image As LongPtr) As Long
    Private Declare PtrSafe Function CLSIDFromString Lib "ole32.dll" (ByVal strPtrVal As LongPtr, ByRef id As GUID) As Long

    Private gTimerId As LongPtr
#Else
    Private Type GdiplusStartupInput
        GdiplusVersion As Long
        DebugEventCallback As Long
        SuppressBackgroundThread As Long
        SuppressExternalCodecs As Long
    End Type

    Private Declare Function SetTimer Lib "user32.dll" (ByVal hWnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long
    Private Declare Function KillTimer Lib "user32.dll" (ByVal hWnd As Long, ByVal nIDEvent As Long) As Long
    Private Declare Function GetAsyncKeyState Lib "user32.dll" (ByVal vKey As Long) As Integer
    Private Declare Function GetDC Lib "user32.dll" (ByVal hWnd As Long) As Long
    Private Declare Function ReleaseDC Lib "user32.dll" (ByVal hWnd As Long, ByVal hDC As Long) As Long
    Private Declare Function GetSystemMetrics Lib "user32.dll" (ByVal nIndex As Long) As Long

    Private Declare Function GetDeviceCaps Lib "gdi32.dll" (ByVal hDC As Long, ByVal nIndex As Long) As Long
    Private Declare Function CreateCompatibleDC Lib "gdi32.dll" (ByVal hDC As Long) As Long
    Private Declare Function CreateCompatibleBitmap Lib "gdi32.dll" (ByVal hDC As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
    Private Declare Function SelectObject Lib "gdi32.dll" (ByVal hDC As Long, ByVal hObject As Long) As Long
    Private Declare Function BitBlt Lib "gdi32.dll" (ByVal hDestDC As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal dwRop As Long) As Long
    Private Declare Function DeleteObject Lib "gdi32.dll" (ByVal hObject As Long) As Long
    Private Declare Function DeleteDC Lib "gdi32.dll" (ByVal hDC As Long) As Long

    Private Declare Function GdiplusStartup Lib "gdiplus.dll" (ByRef token As Long, ByRef inputBuf As GdiplusStartupInput, Optional ByVal outputBuf As Long = 0) As Long
    Private Declare Sub GdiplusShutdown Lib "gdiplus.dll" (ByVal token As Long)
    Private Declare Function GdipCreateBitmapFromHBITMAP Lib "gdiplus.dll" (ByVal hbm As Long, ByVal hPal As Long, ByRef bitmap As Long) As Long
    Private Declare Function GdipSaveImageToFile Lib "gdiplus.dll" (ByVal image As Long, ByVal fileName As Long, ByRef clsidEncoder As GUID, ByVal encoderParams As Long) As Long
    Private Declare Function GdipDisposeImage Lib "gdiplus.dll" (ByVal image As Long) As Long
    Private Declare Function CLSIDFromString Lib "ole32.dll" (ByVal strPtrVal As Long, ByRef id As GUID) As Long

    Private gTimerId As Long
#End If

' Hotkey Watcher & Asynchronous Queue State
Public gHotkeyMonitorActive As Boolean
Private gWatchedVKey As Long
Private gWatchedKeyLabel As String
Private gPrevKeyDown As Boolean
Private gInTimerCallback As Boolean
Private gProcessingQueue As Boolean
Private gQueueScheduled As Boolean
Private gCaptureQueue As Collection
Private gSnapSeq As Long
Private gLastCaptureTimer As Double
Private gLastSnapSignature As String

' -----------------------------------------------------------------------------
' Read configured hotkey label from Config!B5 (default: F8)
' -----------------------------------------------------------------------------
Public Function GetConfiguredHotkeyName() As String
    On Error GoTo Fallback
    Dim rawKey As String
    rawKey = UCase$(Trim$(CStr(ThisWorkbook.Worksheets(SHEET_CONFIG).Range("B5").Value)))
    If rawKey = "" Then rawKey = "F8"
    GetConfiguredHotkeyName = rawKey
    Exit Function
Fallback:
    GetConfiguredHotkeyName = "F8"
End Function

Public Function GetConfiguredHotkeyVKey() As Long
    Select Case GetConfiguredHotkeyName()
        Case "F2": GetConfiguredHotkeyVKey = &H71
        Case "F4": GetConfiguredHotkeyVKey = &H73
        Case "F6": GetConfiguredHotkeyVKey = &H75
        Case "F7": GetConfiguredHotkeyVKey = &H76
        Case "F8": GetConfiguredHotkeyVKey = &H77
        Case "F9": GetConfiguredHotkeyVKey = &H78
        Case "F10": GetConfiguredHotkeyVKey = &H79
        Case "INSERT", "INS": GetConfiguredHotkeyVKey = &H2D
        Case "SCROLLLOCK", "SCROLL": GetConfiguredHotkeyVKey = &H91
        Case "PAUSE", "BREAK": GetConfiguredHotkeyVKey = &H13
        Case Else: GetConfiguredHotkeyVKey = &H77 ' Default F8
    End Select
End Function

' -----------------------------------------------------------------------------
' Capture full primary screen directly to JPG (fast, ~120KB) or PNG via GDI+
' Works even when Excel is minimized or behind Chrome (zero UI flicker!)
' -----------------------------------------------------------------------------
Public Function CaptureFullScreenToImage(ByVal OutputImagePath As String) As Boolean
    On Error GoTo ErrHandler

    Dim screenW As Long
    Dim screenH As Long
    Dim startupIn As GdiplusStartupInput
    Dim encClsid As GUID
    Dim clsidStr As String
    Dim gdiStatus As Long

#If VBA7 Then
    Dim hScreenDC As LongPtr
    Dim hMemDC As LongPtr
    Dim hBmp As LongPtr
    Dim hOldBmp As LongPtr
    Dim gdipToken As LongPtr
    Dim gdipBitmap As LongPtr
#Else
    Dim hScreenDC As Long
    Dim hMemDC As Long
    Dim hBmp As Long
    Dim hOldBmp As Long
    Dim gdipToken As Long
    Dim gdipBitmap As Long
#End If

    CaptureFullScreenToImage = False

    hScreenDC = GetDC(0)
    If hScreenDC = 0 Then Exit Function

    ' True physical pixels so 125%/150% DPI Windows 11 displays are never cropped
    screenW = GetDeviceCaps(hScreenDC, DESKTOPHORZRES)
    screenH = GetDeviceCaps(hScreenDC, DESKTOPVERTRES)
    If screenW <= 0 Then screenW = GetSystemMetrics(SM_CXSCREEN)
    If screenH <= 0 Then screenH = GetSystemMetrics(SM_CYSCREEN)
    If screenW <= 0 Or screenH <= 0 Then GoTo CleanExit

    hMemDC = CreateCompatibleDC(hScreenDC)
    If hMemDC = 0 Then GoTo CleanExit

    hBmp = CreateCompatibleBitmap(hScreenDC, screenW, screenH)
    If hBmp = 0 Then GoTo CleanExit

    hOldBmp = SelectObject(hMemDC, hBmp)
    BitBlt hMemDC, 0, 0, screenW, screenH, hScreenDC, 0, 0, SRCCOPY
    SelectObject hMemDC, hOldBmp

    If LCase$(Right$(OutputImagePath, 4)) = ".png" Then
        clsidStr = PNG_ENCODER_CLSID
    Else
        clsidStr = JPEG_ENCODER_CLSID
    End If

    startupIn.GdiplusVersion = 1
    gdiStatus = GdiplusStartup(gdipToken, startupIn, 0)
    If gdiStatus = 0 And gdipToken <> 0 Then
        If CLSIDFromString(StrPtr(clsidStr), encClsid) = 0 Then
            If GdipCreateBitmapFromHBITMAP(hBmp, 0, gdipBitmap) = 0 And gdipBitmap <> 0 Then
                If Dir$(OutputImagePath) <> "" Then Kill OutputImagePath
                If GdipSaveImageToFile(gdipBitmap, StrPtr(OutputImagePath), encClsid, 0) = 0 Then
                    If Dir$(OutputImagePath) <> "" Then
                        If FileLen(OutputImagePath) > 0 Then CaptureFullScreenToImage = True
                    End If
                End If
                GdipDisposeImage gdipBitmap
            End If
        End If
        GdiplusShutdown gdipToken
    End If

CleanExit:
    On Error Resume Next
    If hBmp <> 0 Then DeleteObject hBmp
    If hMemDC <> 0 Then DeleteDC hMemDC
    If hScreenDC <> 0 Then ReleaseDC 0, hScreenDC
    Exit Function

ErrHandler:
    CaptureFullScreenToImage = False
    Resume CleanExit
End Function

Public Function CaptureFullScreenToPng(ByVal OutputPngPath As String) As Boolean
    CaptureFullScreenToPng = CaptureFullScreenToImage(OutputPngPath)
End Function

' -----------------------------------------------------------------------------
' Start / Stop 35ms Native Windows SetTimer Global Hotkey Monitor
' -----------------------------------------------------------------------------
Public Sub StartGlobalHotkeyMonitor()
    StopGlobalHotkeyMonitor

    gWatchedKeyLabel = GetConfiguredHotkeyName()
    gWatchedVKey = GetConfiguredHotkeyVKey()
    gPrevKeyDown = ((GetAsyncKeyState(gWatchedVKey) And &H8000) <> 0)
    gInTimerCallback = False
    gQueueScheduled = False
    gLastCaptureTimer = 0
    gLastSnapSignature = ""
    Set gCaptureQueue = New Collection

    gHotkeyMonitorActive = True
    gManualClipboardMonitoring = gManualExecutionActive
    gTimerId = SetTimer(0, 0, POLL_INTERVAL_MS, AddressOf HotkeyTimerProc)
End Sub

Public Sub StopGlobalHotkeyMonitor()
    On Error Resume Next
    gHotkeyMonitorActive = False
    gManualClipboardMonitoring = False
    If gTimerId <> 0 Then
        KillTimer 0, gTimerId
        gTimerId = 0
    End If
    gInTimerCallback = False
    gPrevKeyDown = False
    Application.StatusBar = False
End Sub

' -----------------------------------------------------------------------------
' 35ms Windows Timer Callback: Edge-triggered physical key check (&H8000)
' Chrome & Excel CANNOT steal bit 15! Snaps JPEG (~25ms) + Beep + queues upload.
' -----------------------------------------------------------------------------
#If VBA7 Then
Public Sub HotkeyTimerProc(ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal idEvent As LongPtr, ByVal dwTime As Long)
#Else
Public Sub HotkeyTimerProc(ByVal hWnd As Long, ByVal uMsg As Long, ByVal idEvent As Long, ByVal dwTime As Long)
#End If
    On Error GoTo SafeExit

    If gInTimerCallback Then Exit Sub
    If Not gHotkeyMonitorActive Then
        StopGlobalHotkeyMonitor
        Exit Sub
    End If
    If Not gEvidenceSessionActive And Not gManualExecutionActive Then
        StopGlobalHotkeyMonitor
        Exit Sub
    End If

    Dim isDown As Boolean
    isDown = ((GetAsyncKeyState(gWatchedVKey) And &H8000) <> 0)

    ' Rising-edge trigger + 1.2s cooldown: fires once per press, prevents bounce/repeats
    If isDown And Not gPrevKeyDown Then
        gPrevKeyDown = True

        Dim nowT As Double
        Dim elapsed As Double
        nowT = Timer
        elapsed = nowT - gLastCaptureTimer
        If elapsed < 0 Then elapsed = elapsed + 86400# ' midnight rollover
        If gLastCaptureTimer > 0 And elapsed < CAPTURE_COOLDOWN_SEC Then
            GoTo SafeExit
        End If

        gInTimerCallback = True
        gLastCaptureTimer = nowT

        Dim snapPath As String
        Dim sig As String
        gSnapSeq = gSnapSeq + 1
        snapPath = Environ$("TEMP") & "\EF_Snap_" & Format$(Now, "yyyyMMdd_HHmmss") & "_" & gSnapSeq & ".jpg"

        If CaptureFullScreenToImage(snapPath) Then
            sig = ComputeImageSignature(snapPath)
            If sig <> "" And sig = gLastSnapSignature Then
                ' Identical screen content - discard duplicate instead of re-uploading!
                On Error Resume Next
                Kill snapPath
                Application.StatusBar = "EvidenceFlow [" & gWatchedKeyLabel & "]: Skipped duplicate screenshot (screen unchanged)."
                On Error GoTo SafeExit
            Else
                gLastSnapSignature = sig
                Beep
                If gCaptureQueue Is Nothing Then Set gCaptureQueue = New Collection
                gCaptureQueue.Add snapPath
                ScheduleQueueDrain
            End If
        End If

        gInTimerCallback = False
    ElseIf Not isDown Then
        gPrevKeyDown = False
    End If

    ' Self-healing retry if an earlier OnTime drain was deferred by a modal dialog
    If Not gCaptureQueue Is Nothing Then
        If gCaptureQueue.Count > 0 And Not gProcessingQueue And Not gQueueScheduled Then
            ScheduleQueueDrain
        End If
    End If

SafeExit:
    gInTimerCallback = False
End Sub

Private Sub ScheduleQueueDrain()
    On Error Resume Next
    If gQueueScheduled Then Exit Sub
    Err.Clear
    Application.OnTime EarliestTime:=Now, Procedure:="'" & ThisWorkbook.Name & "'!ProcessQueuedCaptures", Schedule:=True
    If Err.Number = 0 Then
        gQueueScheduled = True
    Else
        Err.Clear
        gQueueScheduled = False
    End If
End Sub

' -----------------------------------------------------------------------------
' Drain Queued Screenshots Safely on Excel Main Macro Context
' (Uploads to Zephyr and/or appends to Word doc + updates UI counters)
' -----------------------------------------------------------------------------
Public Sub ProcessQueuedCaptures()
    On Error GoTo ErrHandler

    gQueueScheduled = False
    If gProcessingQueue Then Exit Sub
    If gCaptureQueue Is Nothing Then Exit Sub
    If gCaptureQueue.Count = 0 Then Exit Sub

    gProcessingQueue = True

    Dim snapPath As String
    Dim keyLabel As String
    Dim uf As Object
    Dim anySuccess As Boolean

    keyLabel = gWatchedKeyLabel
    If keyLabel = "" Then keyLabel = GetConfiguredHotkeyName()

    Do While gCaptureQueue.Count > 0
        snapPath = CStr(gCaptureQueue(1))
        gCaptureQueue.Remove 1

        If Dir$(snapPath) = "" Then GoTo NextQueued
        anySuccess = False

        Application.StatusBar = "EvidenceFlow [" & keyLabel & "]: Processing screenshot (" & gCaptureQueue.Count & " more queued)..."
        DoEvents

        ' 1. Manual Test Execution -> Upload live to Zephyr
        If gManualExecutionActive Then
            Dim manualNote As String
            manualNote = Trim$(CStr(ThisWorkbook.Worksheets(SHEET_MANUAL).Range("B7").Value))
            For Each uf In VBA.UserForms
                If uf.Name = "frmManualExecution" Then
                    manualNote = Trim$(CStr(uf.txtManualScreenshotNote.Value))
                End If
            Next uf

            If UploadPreCapturedManualImage(snapPath, manualNote) Then
                anySuccess = True
                ThisWorkbook.Worksheets(SHEET_MANUAL).Range("B7").Value = ""
                ThisWorkbook.Worksheets(SHEET_MANUAL).Range("B9").Value = gManualScreenshotCount
                ThisWorkbook.Worksheets(SHEET_MANUAL).Range("B10").Value = "Uploaded #" & gManualScreenshotCount & " via [" & keyLabel & "] at " & Format$(Now, "hh:nn:ss")
                For Each uf In VBA.UserForms
                    If uf.Name = "frmManualExecution" Then
                        uf.txtManualScreenshotNote.Value = ""
                        uf.lblManualScreenshotCount.Caption = "Screenshots uploaded: " & gManualScreenshotCount
                        uf.lblManualExecutionStatus.Caption = "Uploaded #" & gManualScreenshotCount & " via [" & keyLabel & "] at " & Format$(Now, "hh:nn:ss")
                    End If
                Next uf
            End If
        End If

        ' 2. Evidence Creator -> Append straight into active Word .docx
        If gEvidenceSessionActive Then
            Dim creatorNote As String
            creatorNote = Trim$(CStr(ThisWorkbook.Worksheets(SHEET_CREATOR).Range("B6").Value))
            For Each uf In VBA.UserForms
                If uf.Name = "frmEvidenceCreator" Then
                    creatorNote = Trim$(CStr(uf.txtScreenshotNote.Text))
                End If
            Next uf

            If AppendImageFileToEvidenceDoc(snapPath, creatorNote) Then
                anySuccess = True
                ThisWorkbook.Worksheets(SHEET_CREATOR).Range("B6").Value = ""
                ThisWorkbook.Worksheets(SHEET_CREATOR).Range("B7").Value = gEvidenceScreenshotCount
                ThisWorkbook.Worksheets(SHEET_CREATOR).Range("B8").Value = "Added #" & gEvidenceScreenshotCount & " via [" & keyLabel & "] at " & Format$(Now, "hh:nn:ss")
                For Each uf In VBA.UserForms
                    If uf.Name = "frmEvidenceCreator" Then
                        uf.txtScreenshotNote.Text = ""
                        uf.lblCreatorStatus.Caption = "Active: " & gEvidenceIssueKey & " | Added #" & gEvidenceScreenshotCount & " via [" & keyLabel & "]"
                    End If
                Next uf
            End If
        End If

        On Error Resume Next
        If Dir$(snapPath) <> "" Then Kill snapPath
        On Error GoTo ErrHandler

        If anySuccess Then
            Application.StatusBar = "EvidenceFlow [" & keyLabel & "]: Done at " & Format$(Now, "hh:nn:ss")
        End If
NextQueued:
        DoEvents
    Loop

CleanExit:
    gProcessingQueue = False
    Exit Sub

ErrHandler:
    gProcessingQueue = False
    Application.StatusBar = "EvidenceFlow [" & keyLabel & "] queue error: " & Err.Description
End Sub
