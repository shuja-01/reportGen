Attribute VB_Name = "modDocExtractor"
Option Explicit

' =============================================================================
' modDocExtractor - 100% Built-In Office/Windows Evidence Content Extractor
' Extracts reviewable text (and embedded images for Word/PDF) from:
'   - Text / Logs / Data : .txt, .log, .csv, .json, .xml, .sql, .html, .htm, .md
'   - Word & PDF         : .docx, .doc, .rtf, .pdf (text + up to 3 embedded images)
'   - Excel Workbooks    : .xlsx, .xls, .xlsm, .xlsb (up to 5 sheets table preview)
'   - Images             : .jpg, .jpeg, .png, .bmp, .gif, .webp
' Zero third-party tools or external libraries.
' =============================================================================

Public Function GetEvidenceCategory(ByVal FilePath As String) As String
    Dim dotPos As Long
    Dim ext As String

    dotPos = InStrRev(FilePath, ".")
    If dotPos = 0 Then
        GetEvidenceCategory = "OTHER"
        Exit Function
    End If

    ext = LCase$(Mid$(FilePath, dotPos + 1))
    Select Case ext
        Case "jpg", "jpeg", "png", "bmp", "gif", "webp"
            GetEvidenceCategory = "IMAGE"
        Case "txt", "log", "csv", "json", "xml", "sql", "html", "htm", "md", "yaml", "yml"
            GetEvidenceCategory = "TEXT"
        Case "docx", "doc", "rtf"
            GetEvidenceCategory = "WORD"
        Case "pdf"
            GetEvidenceCategory = "PDF"
        Case "xlsx", "xls", "xlsm", "xlsb"
            GetEvidenceCategory = "EXCEL"
        Case Else
            GetEvidenceCategory = "OTHER"
    End Select
End Function

Public Function IsAiReviewableEvidenceFile(ByVal FilePath As String) As Boolean
    IsAiReviewableEvidenceFile = (GetEvidenceCategory(FilePath) <> "OTHER")
End Function

' -----------------------------------------------------------------------------
' Extract clean text preview from plain-text/log/JSON/CSV/XML files
' For large files, samples BOTH start (head) and end (tail) so headers & final
' results/errors are both visible to the AI without exceeding token limits.
' -----------------------------------------------------------------------------
Public Function ExtractTextFilePreview(ByVal FilePath As String, Optional ByVal MaxChars As Long = 6000) As String
    On Error GoTo ErrHandler

    Dim stm As Object
    Dim fullText As String
    Dim headLen As Long
    Dim tailLen As Long

    If Dir$(FilePath) = "" Then Exit Function
    If FileLen(FilePath) = 0 Then
        ExtractTextFilePreview = "(Empty 0-byte text file)"
        Exit Function
    End If

    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2 ' adTypeText
    stm.Charset = "utf-8"
    stm.Open
    stm.LoadFromFile FilePath
    fullText = stm.ReadText(-1)
    stm.Close
    Set stm = Nothing

    fullText = SanitizeExtractedText(fullText)
    If Len(fullText) <= MaxChars Then
        ExtractTextFilePreview = fullText
    Else
        headLen = CLng(MaxChars * 0.6)
        tailLen = MaxChars - headLen
        ExtractTextFilePreview = Left$(fullText, headLen) & vbCrLf & _
            "...[middle truncated; total " & Len(fullText) & " chars]..." & vbCrLf & _
            Right$(fullText, tailLen)
    End If
    Exit Function

ErrHandler:
    On Error Resume Next
    If Not stm Is Nothing Then stm.Close
    Set stm = Nothing
    ExtractTextFilePreview = ReadTextFallback(FilePath, MaxChars)
End Function

Private Function ReadTextFallback(ByVal FilePath As String, ByVal MaxChars As Long) As String
    On Error GoTo ErrHandler
    Dim fNum As Integer
    Dim ln As String
    Dim acc As String
    fNum = FreeFile
    Open FilePath For Input As #fNum
    Do While Not EOF(fNum) And Len(acc) < MaxChars
        Line Input #fNum, ln
        acc = acc & ln & vbCrLf
    Loop
    Close #fNum
    ReadTextFallback = Left$(SanitizeExtractedText(acc), MaxChars)
    Exit Function
ErrHandler:
    On Error Resume Next
    If fNum > 0 Then Close #fNum
    ReadTextFallback = ""
End Function

' -----------------------------------------------------------------------------
' Extract structured table preview from Excel (.xlsx/.xls/.xlsm/.xlsb) files
' Opens read-only with events & link updates disabled so external macros never run.
' -----------------------------------------------------------------------------
Public Function ExtractExcelFilePreview(ByVal FilePath As String, Optional ByVal MaxChars As Long = 6000) As String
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

    If Dir$(FilePath) = "" Then Exit Function
    If LCase$(FilePath) = LCase$(ThisWorkbook.FullName) Then
        ExtractExcelFilePreview = "(Skipped: active tool workbook)"
        Exit Function
    End If

    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    prevUpdating = Application.ScreenUpdating

    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False

    Set wb = Workbooks.Open( _
        FileName:=FilePath, _
        UpdateLinks:=0, _
        ReadOnly:=True, _
        IgnoreReadOnlyRecommended:=True, _
        Notify:=False)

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
                    If Err.Number <> 0 Then
                        Err.Clear
                        cellVal = ""
                    End If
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
    ExtractExcelFilePreview = Left$(SanitizeExtractedText(outText), MaxChars)
    Exit Function

ErrHandler:
    Resume CleanExit
End Function

' -----------------------------------------------------------------------------
' Extract text + up to MaxImages embedded screenshots from Word (.doc/.docx/.rtf)
' or PDF (.pdf) using built-in Microsoft Word (hidden, read-only).
' Caller must invoke CleanupTempExtractDir(OutTempDir) when finished.
' -----------------------------------------------------------------------------
Public Function ExtractWordOrPdfContent( _
    ByVal FilePath As String, _
    ByVal MaxChars As Long, _
    ByVal MaxImages As Long, _
    ByRef OutText As String, _
    ByRef OutImagePaths As Collection, _
    ByRef OutTempDir As String _
) As Boolean
    On Error GoTo ErrHandler

    Dim wdApp As Object
    Dim wdDoc As Object
    Dim fso As Object
    Dim rawText As String
    Dim shapeCount As Long
    Dim tempHtml As String
    Dim subFld As Object
    Dim f As Object
    Dim fSize As Long

    ExtractWordOrPdfContent = False
    OutText = ""
    OutTempDir = ""
    Set OutImagePaths = New Collection

    If Dir$(FilePath) = "" Then Exit Function

    Set wdApp = CreateObject("Word.Application")
    wdApp.Visible = False
    wdApp.DisplayAlerts = 0

    ' ConfirmConversions:=False, ReadOnly:=True (natively opens .docx, .doc, .rtf, and .pdf!)
    Set wdDoc = wdApp.Documents.Open(FilePath, False, True)
    rawText = SanitizeExtractedText(CStr(wdDoc.Content.Text))

    If Len(rawText) > MaxChars Then
        OutText = Left$(rawText, CLng(MaxChars * 0.6)) & vbCrLf & _
                  "...[middle truncated]..." & vbCrLf & _
                  Right$(rawText, MaxChars - CLng(MaxChars * 0.6))
    Else
        OutText = rawText
    End If

    shapeCount = 0
    On Error Resume Next
    shapeCount = wdDoc.InlineShapes.Count + wdDoc.Shapes.Count
    On Error GoTo ErrHandler

    ' Export embedded screenshots via Word Filtered HTML (format 10) if images exist
    If shapeCount > 0 And MaxImages > 0 Then
        Set fso = CreateObject("Scripting.FileSystemObject")
        OutTempDir = Environ$("TEMP") & "\EF_DocImg_" & Format$(Now, "yyyyMMddHHmmss") & "_" & CLng(Timer * 100)
        If Not fso.FolderExists(OutTempDir) Then fso.CreateFolder OutTempDir
        tempHtml = OutTempDir & "\extracted.htm"

        On Error Resume Next
        wdDoc.SaveAs2 FileName:=tempHtml, FileFormat:=10 ' wdFormatFilteredHTML
        On Error GoTo ErrHandler

        If fso.FolderExists(OutTempDir) Then
            CollectExtractedImages fso.GetFolder(OutTempDir), MaxImages, OutImagePaths
            For Each subFld In fso.GetFolder(OutTempDir).SubFolders
                If OutImagePaths.Count >= MaxImages Then Exit For
                CollectExtractedImages subFld, MaxImages, OutImagePaths
            Next subFld
        End If
    End If

    ExtractWordOrPdfContent = (Trim$(OutText) <> "" Or OutImagePaths.Count > 0)

CleanExit:
    On Error Resume Next
    If Not wdDoc Is Nothing Then wdDoc.Close False
    If Not wdApp Is Nothing Then wdApp.Quit
    Set wdDoc = Nothing
    Set wdApp = Nothing
    Set fso = Nothing
    Exit Function

ErrHandler:
    ExtractWordOrPdfContent = False
    Resume CleanExit
End Function

Private Sub CollectExtractedImages(ByVal fld As Object, ByVal MaxImages As Long, ByVal TargetCol As Collection)
    Dim f As Object
    Dim fSize As Long
    For Each f In fld.Files
        If TargetCol.Count >= MaxImages Then Exit For
        If GetEvidenceCategory(f.Path) = "IMAGE" Then
            fSize = FileLen(f.Path)
            ' Ignore tiny bullet/icon images (<5KB) and oversized >2.5MB blobs
            If fSize >= 5120 And fSize <= 2621440 Then
                TargetCol.Add f.Path
            End If
        End If
    Next f
End Sub

Public Sub CleanupTempExtractDir(ByVal TempDir As String)
    On Error Resume Next
    If Trim$(TempDir) = "" Then Exit Sub
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(TempDir) Then fso.DeleteFolder TempDir, True
    Set fso = Nothing
End Sub

Private Function SanitizeExtractedText(ByVal rawText As String) As String
    Dim s As String
    s = rawText
    s = Replace$(s, Chr$(0), "")
    s = Replace$(s, Chr$(7), " | ") ' Word table cell marker
    s = Replace$(s, Chr$(12), vbCrLf)
    s = Replace$(s, vbCrLf, vbLf)
    s = Replace$(s, vbCr, vbLf)
    Do While InStr(1, s, vbLf & vbLf & vbLf) > 0
        s = Replace$(s, vbLf & vbLf & vbLf, vbLf & vbLf)
    Loop
    SanitizeExtractedText = Trim$(Replace$(s, vbLf, vbCrLf))
End Function
