Attribute VB_Name = "modClipboard"
Option Explicit

' =============================================================================
' modClipboard - Reliable Windows 10/11 & Excel 365 Clipboard Image Exporter
' Works from ANY active worksheet and supports Win+Shift+S (PNG/DIBv5),
' PrtScn (Bitmap), and browser/app copied images without third-party tools.
' Includes fast binary signature helper & clipboard clear to prevent duplicates.
' =============================================================================

#If VBA7 Then
    Private Declare PtrSafe Function OpenClipboard Lib "user32.dll" (ByVal hWnd As LongPtr) As Long
    Private Declare PtrSafe Function EmptyClipboard Lib "user32.dll" () As Long
    Private Declare PtrSafe Function CloseClipboard Lib "user32.dll" () As Long
#Else
    Private Declare Function OpenClipboard Lib "user32.dll" (ByVal hWnd As Long) As Long
    Private Declare Function EmptyClipboard Lib "user32.dll" () As Long
    Private Declare Function CloseClipboard Lib "user32.dll" () As Long
#End If

Public Function GetManualFileName(ByVal FullFilePath As String) As String
    GetManualFileName = Mid$(FullFilePath, InStrRev(FullFilePath, "\") + 1)
End Function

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

Public Sub ClearWindowsClipboard()
    On Error Resume Next
    If OpenClipboard(0) <> 0 Then
        EmptyClipboard
        CloseClipboard
    End If
End Sub

' -----------------------------------------------------------------------------
' Fast content signature (<1ms) to detect byte-identical duplicate screenshots
' -----------------------------------------------------------------------------
Public Function ComputeImageSignature(ByVal FilePath As String) As String
    On Error GoTo ErrHandler
    Dim bytes() As Byte
    Dim n As Long
    Dim i As Long
    Dim stepSz As Long
    Dim h1 As Double
    Dim h2 As Double

    If Dir$(FilePath) = "" Then Exit Function
    n = FileLen(FilePath)
    If n <= 0 Then Exit Function

    bytes = ReadManualFileBytes(FilePath)
    stepSz = n \ 2048
    If stepSz < 1 Then stepSz = 1

    h1 = 2166136261#
    h2 = n
    For i = LBound(bytes) To UBound(bytes) Step stepSz
        h1 = ((h1 * 31#) + bytes(i)) Mod 2147483647#
        h2 = ((h2 * 131#) + bytes(i) + i) Mod 2147483647#
    Next i

    ComputeImageSignature = CStr(n) & ":" & CStr(CLng(h1)) & ":" & CStr(CLng(h2))
    Exit Function
ErrHandler:
    ComputeImageSignature = ""
End Function

Public Function SaveManualClipboardImage(ByVal OutputFilePath As String) As Boolean
    On Error GoTo ErrorHandler

    Dim prevSheet As Object
    Dim prevUpdating As Boolean
    Dim wsTemp As Worksheet
    Dim chartContainer As Object
    Dim pastedShape As Object
    Dim sheetShape As Object
    Dim beforeCount As Long
    Dim imgW As Double
    Dim imgH As Double
    Dim pastedToChart As Boolean

    SaveManualClipboardImage = False
    prevUpdating = Application.ScreenUpdating
    Set prevSheet = ActiveSheet

    Application.ScreenUpdating = False
    Set wsTemp = ThisWorkbook.Worksheets(SHEET_UPLOAD)
    wsTemp.Activate

    ' --- Stage 1: Paste onto worksheet first (handles Windows 11 PNG/DIBv5 snips) ---
    beforeCount = wsTemp.Shapes.Count
    wsTemp.Range("Z1").Select
    On Error Resume Next
    wsTemp.Paste
    DoEvents
    On Error GoTo ErrorHandler

    If wsTemp.Shapes.Count > beforeCount Then
        Set sheetShape = wsTemp.Shapes(wsTemp.Shapes.Count)
        imgW = sheetShape.Width
        imgH = sheetShape.Height
        If imgW < 20 Then imgW = 400
        If imgH < 20 Then imgH = 300

        Set chartContainer = wsTemp.ChartObjects.Add( _
            Left:=wsTemp.Range("Z1").Left, _
            Top:=wsTemp.Range("Z1").Top, _
            Width:=imgW, Height:=imgH)

        sheetShape.CopyPicture Appearance:=xlScreen, Format:=xlBitmap
        DoEvents
        chartContainer.Activate
        DoEvents
        On Error Resume Next
        chartContainer.Chart.Paste
        DoEvents
        On Error GoTo ErrorHandler

        If chartContainer.Chart.Shapes.Count > 0 Then
            Set pastedShape = chartContainer.Chart.Shapes(1)
            pastedShape.Left = 0
            pastedShape.Top = 0
            pastedToChart = True
        End If
    End If

    ' --- Stage 2: Direct Chart.Paste fallback ---
    If Not pastedToChart Then
        If chartContainer Is Nothing Then
            Set chartContainer = wsTemp.ChartObjects.Add( _
                Left:=wsTemp.Range("Z1").Left, _
                Top:=wsTemp.Range("Z1").Top, _
                Width:=640, Height:=400)
        End If
        chartContainer.Activate
        DoEvents
        On Error Resume Next
        chartContainer.Chart.Paste
        DoEvents
        On Error GoTo ErrorHandler

        If chartContainer.Chart.Shapes.Count > 0 Then
            Set pastedShape = chartContainer.Chart.Shapes(1)
            chartContainer.Width = pastedShape.Width
            chartContainer.Height = pastedShape.Height
            pastedShape.Left = 0
            pastedShape.Top = 0
            pastedToChart = True
        End If
    End If

    If Not pastedToChart Then GoTo CleanExit

    If Dir$(OutputFilePath) <> "" Then Kill OutputFilePath
    chartContainer.Chart.Export FileName:=OutputFilePath, FilterName:="PNG"
    DoEvents

    If Dir$(OutputFilePath) <> "" Then
        If FileLen(OutputFilePath) > 0 Then
            SaveManualClipboardImage = True
            ClearWindowsClipboard
        End If
    End If

CleanExit:
    On Error Resume Next
    If Not sheetShape Is Nothing Then sheetShape.Delete
    If Not chartContainer Is Nothing Then chartContainer.Delete
    Set pastedShape = Nothing
    Set sheetShape = Nothing
    Set chartContainer = Nothing
    If Not prevSheet Is Nothing Then prevSheet.Activate
    Application.ScreenUpdating = prevUpdating
    Set prevSheet = Nothing
    Set wsTemp = Nothing
    Exit Function

ErrorHandler:
    SaveManualClipboardImage = False
    Resume CleanExit
End Function
