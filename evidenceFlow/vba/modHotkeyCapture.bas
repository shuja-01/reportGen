Attribute VB_Name = "modHotkeyCapture"
Option Explicit

' =============================================================================
' modHotkeyCapture - 1-Key Global Full-Screen Screenshot & Auto-Add/Upload
' Uses 100% built-in Windows OS DLLs (user32, gdi32, gdiplus, ole32):
'   - Captures full screen at true physical DPI resolution without stealing
'     focus from Chrome/App and without touching Excel sheets or clipboard.
'   - Polls configured single key (default: F8 in Config!B5) via safe
'     Application.OnTime + GetAsyncKeyState bit 0 (catches brief taps even
'     when Excel is in the background or minimized).
' =============================================================================

Private Const SRCCOPY As Long = &HCC0020
Private Const DESKTOPVERTRES As Long = 117
Private Const DESKTOPHORZRES As Long = 118
Private Const SM_CXSCREEN As Long = 0
Private Const SM_CYSCREEN As Long = 1
Private Const JPEG_ENCODER_CLSID As String = "{557CF401-1A04-11D3-9A73-0000F81EF32E}"
Private Const PNG_ENCODER_CLSID As String = "{557CF406-1A04-11D3-9A73-0000F81EF32E}"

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
#Else
    Private Type GdiplusStartupInput
        GdiplusVersion As Long
        DebugEventCallback As Long
        SuppressBackgroundThread As Long
        SuppressExternalCodecs As Long
    End Type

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
#End If

' Global Hotkey Polling State
Public gHotkeyMonitorActive As Boolean
Private gHotkeyNextRun As Date
Private gHotkeyBusy As Boolean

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
' Works even when Excel is minimized or in the background (zero UI flicker!)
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

    ' Use true physical screen pixels so 125%/150% DPI displays are never cropped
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

    ' Encode HBITMAP directly via built-in gdiplus.dll (~25ms for JPEG!)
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
' Start / Stop Global 1-Key Capture Listener (Application.OnTime)
' -----------------------------------------------------------------------------
Public Sub StartGlobalHotkeyMonitor()
    Dim vKey As Long
    vKey = GetConfiguredHotkeyVKey()

    ' Flush any prior key press before starting
    Call GetAsyncKeyState(vKey)

    gHotkeyBusy = False
    gHotkeyMonitorActive = True
    gManualClipboardMonitoring = gManualExecutionActive
    ScheduleNextHotkeyPoll
End Sub

Public Sub StopGlobalHotkeyMonitor()
    On Error Resume Next
    gHotkeyMonitorActive = False
    gManualClipboardMonitoring = False
    If gHotkeyNextRun <> 0 Then
        Application.OnTime EarliestTime:=gHotkeyNextRun, Procedure:="PollGlobalCaptureHotkey", Schedule:=False
        gHotkeyNextRun = 0
    End If
    Application.StatusBar = False
End Sub

Private Sub ScheduleNextHotkeyPoll()
    On Error Resume Next
    If Not gHotkeyMonitorActive Then Exit Sub
    If Not gEvidenceSessionActive And Not gManualExecutionActive Then
        StopGlobalHotkeyMonitor
        Exit Sub
    End If
    gHotkeyNextRun = Now + TimeSerial(0, 0, 1)
    Application.OnTime EarliestTime:=gHotkeyNextRun, Procedure:="PollGlobalCaptureHotkey", Schedule:=True
End Sub

' -----------------------------------------------------------------------------
' Timer Callback: Checks if hotkey was pressed since last poll (bit 0 or bit 15)
' -----------------------------------------------------------------------------
Public Sub PollGlobalCaptureHotkey()
    On Error GoTo ErrHandler

    Dim vKey As Long
    Dim keyState As Integer

    gHotkeyNextRun = 0

    If Not gHotkeyMonitorActive Then Exit Sub
    If Not gEvidenceSessionActive And Not gManualExecutionActive Then
        StopGlobalHotkeyMonitor
        Exit Sub
    End If

    If Not gHotkeyBusy Then
        vKey = GetConfiguredHotkeyVKey()
        keyState = GetAsyncKeyState(vKey)
        If (keyState And &H8001) <> 0 Then
            gHotkeyBusy = True
            HandleOneKeyFullScreenCapture
            ' Flush key state so a slightly held key never double-triggers
            Call GetAsyncKeyState(vKey)
            gHotkeyBusy = False
        End If
    End If

    ScheduleNextHotkeyPoll
    Exit Sub

ErrHandler:
    gHotkeyBusy = False
    ScheduleNextHotkeyPoll
End Sub

' -----------------------------------------------------------------------------
' Execute Instant 1-Key Full-Screen Capture for whichever session(s) are active
' -----------------------------------------------------------------------------
Public Sub HandleOneKeyFullScreenCapture()
    On Error GoTo ErrHandler

    Dim keyLabel As String
    Dim capturedAny As Boolean
    Dim uf As Object

    keyLabel = GetConfiguredHotkeyName()
    ' Snap screen ONCE into a fast ~120KB JPEG (~25ms) and Beep IMMEDIATELY
    ' so the tester can move to the next screen right away!
    Dim sharedSnapPath As String
    sharedSnapPath = Environ$("TEMP") & "\EF_Snap_" & Format$(Now, "yyyyMMdd_HHmmss") & "_" & CLng(Timer * 100) & ".jpg"
    If Not CaptureFullScreenToImage(sharedSnapPath) Then
        Application.StatusBar = "EvidenceFlow [" & keyLabel & "]: Screen capture failed."
        Exit Sub
    End If
    Beep

    Application.StatusBar = "EvidenceFlow [" & keyLabel & "]: Captured! Saving/uploading..."
    DoEvents

    ' 1. Live Manual Test Execution -> Copy fast JPEG & upload directly to Zephyr
    If gManualExecutionActive Then
        Dim manualNote As String
        manualNote = Trim$(CStr(ThisWorkbook.Worksheets(SHEET_MANUAL).Range("B7").Value))
        For Each uf In VBA.UserForms
            If uf.Name = "frmManualExecution" Then
                manualNote = Trim$(CStr(uf.txtManualScreenshotNote.Value))
            End If
        Next uf

        If UploadPreCapturedManualImage(sharedSnapPath, manualNote) Then
            capturedAny = True
            ThisWorkbook.Worksheets(SHEET_MANUAL).Range("B7").Value = ""
            ThisWorkbook.Worksheets(SHEET_MANUAL).Range("B9").Value = gManualScreenshotCount
            ThisWorkbook.Worksheets(SHEET_MANUAL).Range("B10").Value = "Auto-uploaded #" & gManualScreenshotCount & " via [" & keyLabel & "] at " & Format$(Now, "hh:nn:ss")
            For Each uf In VBA.UserForms
                If uf.Name = "frmManualExecution" Then
                    uf.txtManualScreenshotNote.Value = ""
                    uf.lblManualScreenshotCount.Caption = "Screenshots uploaded: " & gManualScreenshotCount
                    uf.lblManualExecutionStatus.Caption = "Uploaded #" & gManualScreenshotCount & " via [" & keyLabel & "] at " & Format$(Now, "hh:nn:ss")
                End If
            Next uf
        End If
    End If

    ' 2. Evidence Creator -> Append fast JPEG straight into active Word .docx
    If gEvidenceSessionActive Then
        Dim creatorNote As String
        creatorNote = Trim$(CStr(ThisWorkbook.Worksheets(SHEET_CREATOR).Range("B6").Value))
        For Each uf In VBA.UserForms
            If uf.Name = "frmEvidenceCreator" Then
                creatorNote = Trim$(CStr(uf.txtScreenshotNote.Text))
            End If
        Next uf

        If AppendImageFileToEvidenceDoc(sharedSnapPath, creatorNote) Then
            capturedAny = True
            ThisWorkbook.Worksheets(SHEET_CREATOR).Range("B6").Value = ""
            ThisWorkbook.Worksheets(SHEET_CREATOR).Range("B7").Value = gEvidenceScreenshotCount
            ThisWorkbook.Worksheets(SHEET_CREATOR).Range("B8").Value = "Auto-added #" & gEvidenceScreenshotCount & " via [" & keyLabel & "] at " & Format$(Now, "hh:nn:ss")
            For Each uf In VBA.UserForms
                If uf.Name = "frmEvidenceCreator" Then
                    uf.txtScreenshotNote.Text = ""
                    uf.lblCreatorStatus.Caption = "Active: " & gEvidenceIssueKey & " | Added #" & gEvidenceScreenshotCount & " via [" & keyLabel & "]"
                End If
            Next uf
        End If
    End If

    On Error Resume Next
    If Dir$(sharedSnapPath) <> "" Then Kill sharedSnapPath
    On Error GoTo ErrHandler

    If capturedAny Then
        Application.StatusBar = "EvidenceFlow [" & keyLabel & "]: Screenshot done at " & Format$(Now, "hh:nn:ss")
    Else
        Application.StatusBar = "EvidenceFlow [" & keyLabel & "]: Save/upload failed - check session status."
    End If
    Exit Sub

ErrHandler:
    Application.StatusBar = "EvidenceFlow [" & keyLabel & "] error: " & Err.Description
End Sub
