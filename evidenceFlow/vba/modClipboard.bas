Attribute VB_Name = "modClipboard"
Option Explicit

' =============================================================================
' modClipboard - Reliable Windows 10/11 & Excel 365 Clipboard Image Exporter
' Works from ANY active worksheet and supports Win+Shift+S (PNG/DIBv5),
' PrtScn (Bitmap), and browser/app copied images without third-party tools.
' =============================================================================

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
