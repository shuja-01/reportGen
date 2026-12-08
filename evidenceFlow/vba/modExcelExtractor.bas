Attribute VB_Name = "modExcelExtractor"
Option Explicit

' =============================================================================
' modExcelExtractor - Built-In Excel Evidence Extractor (Cell Data + Images)
'   - Modern .xlsx / .xlsm: Native Windows Shell ZIP + MSXML2.DOMDocument
'       * Reads xl/workbook.xml, xl/sharedStrings.xml, xl/worksheets/sheet*.xml
'       * Extracts up to MaxImages embedded screenshots/images from xl/media/*
'       * ZERO Excel COM Workbooks.Open / ZERO Sensitivity-Label or OLE hangs!
'   - Legacy .xls / .xlsb: Safe read-only Workbooks.Open fallback for cell data
' =============================================================================

Public Function ExtractExcelContent( _
    ByVal FilePath As String, _
    ByVal MaxChars As Long, _
    ByVal MaxImages As Long, _
    ByRef OutText As String, _
    ByRef OutImagePaths As Collection, _
    ByRef OutTempDir As String _
) As Boolean
    Dim ext As String
    Dim dotPos As Long

    ExtractExcelContent = False
    OutText = ""
    OutTempDir = ""
    Set OutImagePaths = New Collection

    If Dir$(FilePath) = "" Then Exit Function
    If LCase$(FilePath) = LCase$(ThisWorkbook.FullName) Then
        OutText = "(Skipped: active EvidenceFlow workbook)"
        Exit Function
    End If

    dotPos = InStrRev(FilePath, ".")
    If dotPos > 0 Then ext = LCase$(Mid$(FilePath, dotPos + 1))

    ' Fast, OLE-free ZIP + MSXML extraction for modern .xlsx / .xlsm (data + images!)
    If ext = "xlsx" Or ext = "xlsm" Then
        If ExtractXlsxViaZip(FilePath, MaxChars, MaxImages, OutText, OutImagePaths, OutTempDir) Then
            ExtractExcelContent = True
            Exit Function
        End If
    End If

    ' Fallback for legacy binary .xls / .xlsb (read-only table extraction)
    OutText = ExtractLegacyExcelPreview(FilePath, MaxChars)
    ExtractExcelContent = (Trim$(OutText) <> "")
End Function

Public Function ExtractExcelFilePreview(ByVal FilePath As String, Optional ByVal MaxChars As Long = 6000) As String
    Dim outText As String
    Dim imgs As Collection
    Dim tmpDir As String

    If ExtractExcelContent(FilePath, MaxChars, 0, outText, imgs, tmpDir) Then
        ExtractExcelFilePreview = outText
    End If
    If tmpDir <> "" Then CleanupTempExtractDir tmpDir
End Function

' -----------------------------------------------------------------------------
' Native Windows ZIP + MSXML XLSX/XLSM Extractor (Tables + Embedded Images)
' -----------------------------------------------------------------------------
Private Function ExtractXlsxViaZip( _
    ByVal XlsxPath As String, _
    ByVal MaxChars As Long, _
    ByVal MaxImages As Long, _
    ByRef OutText As String, _
    ByRef OutImagePaths As Collection, _
    ByRef OutTempDir As String _
) As Boolean
    On Error GoTo ErrHandler

    Dim fso As Object
    Dim shApp As Object
    Dim zipPath As Variant
    Dim outDir As Variant
    Dim srcNs As Object
    Dim dstNs As Object
    Dim waitUntil As Date
    Dim settleUntil As Date
    Dim wbXmlPath As String
    Dim ssXmlPath As String
    Dim sheetsDir As String
    Dim mediaDir As String
    Dim sharedStrings() As String
    Dim hasSharedStrings As Boolean
    Dim sheetNames As Collection
    Dim sheetIdx As Long
    Dim sheetPath As String
    Dim sName As String
    Dim accText As String

    ExtractXlsxViaZip = False
    Set fso = CreateObject("Scripting.FileSystemObject")

    OutTempDir = Environ$("TEMP") & "\EF_Xlsx_" & Format$(Now, "yyyyMMddHHmmss") & "_" & CLng(Timer * 100)
    fso.CreateFolder OutTempDir
    outDir = OutTempDir & "\unpacked"
    fso.CreateFolder CStr(outDir)
    zipPath = OutTempDir & "\book.zip"
    fso.CopyFile XlsxPath, CStr(zipPath), True

    Set shApp = CreateObject("Shell.Application")
    Set srcNs = shApp.NameSpace(zipPath)
    Set dstNs = shApp.NameSpace(outDir)
    If srcNs Is Nothing Or dstNs Is Nothing Then GoTo CleanExit
    If srcNs.Items.Count = 0 Then GoTo CleanExit

    ' 4 (no progress UI) + 16 (Yes to All) + 1024 (no error UI) = 1044
    dstNs.CopyHere srcNs.Items, 1044

    wbXmlPath = CStr(outDir) & "\xl\workbook.xml"
    sheetsDir = CStr(outDir) & "\xl\worksheets"
    waitUntil = DateAdd("s", 6, Now)
    Do While (Dir$(wbXmlPath) = "" Or Not fso.FolderExists(sheetsDir)) And Now < waitUntil
        DoEvents
    Loop

    ' Brief settle so xl\media\* and worksheet XMLs finish flushing to disk
    settleUntil = DateAdd("s", 1, Now)
    Do While Now < settleUntil
        DoEvents
    Loop

    ssXmlPath = CStr(outDir) & "\xl\sharedStrings.xml"
    hasSharedStrings = LoadXlsxSharedStrings(ssXmlPath, sharedStrings)
    Set sheetNames = LoadXlsxSheetNames(wbXmlPath)

    accText = ""
    For sheetIdx = 1 To 5
        If Len(accText) >= MaxChars Then Exit For
        sheetPath = sheetsDir & "\sheet" & sheetIdx & ".xml"
        If Dir$(sheetPath) = "" Then Exit For

        If sheetIdx <= sheetNames.Count Then
            sName = CStr(sheetNames(sheetIdx))
        Else
            sName = "Sheet" & sheetIdx
        End If

        accText = accText & ParseXlsxSheetXml(sheetPath, sName, sharedStrings, hasSharedStrings, MaxChars - Len(accText))
    Next sheetIdx

    OutText = Left$(SanitizeExtractedText(accText), MaxChars)

    mediaDir = CStr(outDir) & "\xl\media"
    If MaxImages > 0 And fso.FolderExists(mediaDir) Then
        CollectExtractedImages fso.GetFolder(mediaDir), MaxImages, OutImagePaths
    End If

    ExtractXlsxViaZip = (Trim$(OutText) <> "" Or OutImagePaths.Count > 0)

CleanExit:
    Set dstNs = Nothing
    Set srcNs = Nothing
    Set shApp = Nothing
    Set fso = Nothing
    Exit Function

ErrHandler:
    ExtractXlsxViaZip = False
    Resume CleanExit
End Function

Private Function LoadXlsxSharedStrings(ByVal XmlPath As String, ByRef OutStrings() As String) As Boolean
    On Error GoTo ErrHandler
    Dim xmlDoc As Object
    Dim siNodes As Object
    Dim cnt As Long
    Dim i As Long

    LoadXlsxSharedStrings = False
    If Dir$(XmlPath) = "" Then Exit Function

    Set xmlDoc = CreateObject("MSXML2.DOMDocument")
    xmlDoc.async = False
    xmlDoc.validateOnParse = False
    If Not xmlDoc.Load(XmlPath) Then Exit Function

    Set siNodes = xmlDoc.getElementsByTagName("si")
    cnt = siNodes.Length
    If cnt = 0 Then Exit Function

    ReDim OutStrings(0 To cnt - 1)
    For i = 0 To cnt - 1
        OutStrings(i) = CStr(siNodes.Item(i).text)
    Next i
    LoadXlsxSharedStrings = True

CleanExit:
    Set siNodes = Nothing
    Set xmlDoc = Nothing
    Exit Function
ErrHandler:
    LoadXlsxSharedStrings = False
    Resume CleanExit
End Function

Private Function LoadXlsxSheetNames(ByVal XmlPath As String) As Collection
    Dim res As New Collection
    On Error GoTo CleanExit
    If Dir$(XmlPath) = "" Then GoTo CleanExit

    Dim xmlDoc As Object
    Dim nodes As Object
    Dim n As Object
    Dim nm As Variant

    Set xmlDoc = CreateObject("MSXML2.DOMDocument")
    xmlDoc.async = False
    xmlDoc.validateOnParse = False
    If xmlDoc.Load(XmlPath) Then
        Set nodes = xmlDoc.getElementsByTagName("sheet")
        For Each n In nodes
            nm = n.getAttribute("name")
            If Not IsNull(nm) Then res.Add CStr(nm)
        Next n
    End If

CleanExit:
    Set nodes = Nothing
    Set xmlDoc = Nothing
    Set LoadXlsxSheetNames = res
End Function

Private Function ParseXlsxSheetXml( _
    ByVal SheetXmlPath As String, _
    ByVal SheetName As String, _
    ByRef SharedStrings() As String, _
    ByVal HasSharedStrings As Boolean, _
    ByVal BudgetChars As Long _
) As String
    On Error GoTo ErrHandler
    Dim xmlDoc As Object
    Dim rowNodes As Object
    Dim rNode As Object
    Dim cNodes As Object
    Dim cNode As Object
    Dim vNodes As Object
    Dim rowCount As Long
    Dim colCount As Long
    Dim cellType As String
    Dim rawVal As String
    Dim cellText As String
    Dim ssIdx As Long
    Dim rowLine As String
    Dim sb As String

    If BudgetChars <= 40 Then Exit Function

    Set xmlDoc = CreateObject("MSXML2.DOMDocument")
    xmlDoc.async = False
    xmlDoc.validateOnParse = False
    If Not xmlDoc.Load(SheetXmlPath) Then Exit Function

    Set rowNodes = xmlDoc.getElementsByTagName("row")
    sb = ""
    rowCount = 0

    For Each rNode In rowNodes
        If rowCount >= 40 Or Len(sb) >= BudgetChars Then Exit For
        Set cNodes = rNode.getElementsByTagName("c")
        rowLine = ""
        colCount = 0

        For Each cNode In cNodes
            colCount = colCount + 1
            If colCount > 15 Then Exit For

            cellType = ""
            If Not IsNull(cNode.getAttribute("t")) Then cellType = LCase$(CStr(cNode.getAttribute("t")))

            cellText = ""
            If cellType = "inlinestr" Then
                cellText = Trim$(CStr(cNode.text))
            Else
                Set vNodes = cNode.getElementsByTagName("v")
                If vNodes.Length > 0 Then
                    rawVal = Trim$(CStr(vNodes.Item(0).text))
                    If cellType = "s" And HasSharedStrings And IsNumeric(rawVal) Then
                        ssIdx = CLng(rawVal)
                        If ssIdx >= LBound(SharedStrings) And ssIdx <= UBound(SharedStrings) Then
                            cellText = Trim$(SharedStrings(ssIdx))
                        End If
                    ElseIf cellType = "b" Then
                        cellText = IIf(rawVal = "1", "TRUE", "FALSE")
                    Else
                        cellText = rawVal
                    End If
                End If
            End If

            cellText = Replace$(Replace$(cellText, vbCr, " "), vbLf, " ")
            If Len(cellText) > 90 Then cellText = Left$(cellText, 90) & "..."
            If cellText <> "" Then
                If rowLine <> "" Then rowLine = rowLine & " | "
                rowLine = rowLine & cellText
            End If
        Next cNode

        If rowLine <> "" Then
            rowCount = rowCount + 1
            sb = sb & rowLine & vbCrLf
        End If
    Next rNode

    If sb <> "" Then
        ParseXlsxSheetXml = "=== Sheet: " & SheetName & " ===" & vbCrLf & sb & vbCrLf
    End If

CleanExit:
    Set vNodes = Nothing
    Set cNodes = Nothing
    Set rowNodes = Nothing
    Set xmlDoc = Nothing
    Exit Function

ErrHandler:
    ParseXlsxSheetXml = ""
    Resume CleanExit
End Function

' -----------------------------------------------------------------------------
' Safe Read-Only Fallback for Legacy Binary Excel Files (.xls / .xlsb)
' -----------------------------------------------------------------------------
Private Function ExtractLegacyExcelPreview(ByVal FilePath As String, ByVal MaxChars As Long) As String
    On Error GoTo ErrHandler

    Dim prevEvents As Boolean
    Dim prevAlerts As Boolean
    Dim prevUpdating As Boolean
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim rng As Range
    Dim sIdx As Long
    Dim maxR As Long
    Dim maxC As Long
    Dim r As Long
    Dim c As Long
    Dim rowLine As String
    Dim cellVal As String
    Dim outText As String

    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    prevUpdating = Application.ScreenUpdating

    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False

    Set wb = Workbooks.Open( _
        FileName:=FilePath, UpdateLinks:=0, ReadOnly:=True, _
        IgnoreReadOnlyRecommended:=True, Notify:=False)

    sIdx = 0
    For Each ws In wb.Worksheets
        sIdx = sIdx + 1
        If sIdx > 5 Or Len(outText) >= MaxChars Then Exit For

        outText = outText & "=== Sheet: " & ws.Name & " ===" & vbCrLf
        Set rng = ws.UsedRange
        If Not rng Is Nothing Then
            maxR = rng.Rows.Count
            maxC = rng.Columns.Count
            If maxR > 40 Then maxR = 40
            If maxC > 15 Then maxC = 15

            For r = 1 To maxR
                rowLine = ""
                For c = 1 To maxC
                    On Error Resume Next
                    cellVal = Trim$(CStr(rng.Cells(r, c).Text))
                    If Err.Number <> 0 Then Err.Clear: cellVal = ""
                    On Error GoTo ErrHandler
                    If Len(cellVal) > 80 Then cellVal = Left$(cellVal, 80) & "..."
                    If c > 1 Then rowLine = rowLine & " | "
                    rowLine = rowLine & cellVal
                Next c
                If Replace$(Replace$(rowLine, "|", ""), " ", "") <> "" Then
                    outText = outText & rowLine & vbCrLf
                End If
                If Len(outText) >= MaxChars Then Exit For
            Next r
        End If
        outText = outText & vbCrLf
    Next ws

CleanExit:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    Set wb = Nothing
    Application.EnableEvents = prevEvents
    Application.DisplayAlerts = prevAlerts
    Application.ScreenUpdating = prevUpdating
    ExtractLegacyExcelPreview = Left$(SanitizeExtractedText(outText), MaxChars)
    Exit Function

ErrHandler:
    Resume CleanExit
End Function
