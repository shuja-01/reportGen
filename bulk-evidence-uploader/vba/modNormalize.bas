Attribute VB_Name = "modNormalize"
Option Explicit

' =============================================================================
' modNormalize — Optional Oversized Word (.doc/.docx) to PDF Normalizer
' Converts matched Word evidence files exceeding Config!B10 (default 2 MB)
' into PDF (and splits into 2-page PDF parts if still over the limit),
' then automatically updates the row's Evidence File Path(s) column.
' =============================================================================

Public Sub NormalizeOversizedWordEvidence()
    On Error GoTo ErrHandler

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim maxMb As Double
    Dim rawPaths As String
    Dim pathParts() As String
    Dim i As Long
    Dim singlePath As String
    Dim ext As String
    Dim sizeMb As Double
    Dim wdApp As Object
    Dim convertedCount As Long
    Dim splitCount As Long
    Dim updatedPaths As Collection
    Dim pItem As Variant
    Dim joined As String
    Dim rowChanged As Boolean

    gStopRequested = False
    Set ws = ThisWorkbook.Worksheets(SHEET_UPLOAD)
    lastRow = ws.Cells(ws.Rows.Count, COL_ISSUE_KEY).End(xlUp).Row
    If lastRow < DATA_START_ROW Then
        MsgBox "No rows found on EvidenceUpload sheet.", vbExclamation, "Normalize Evidence"
        Exit Sub
    End If

    maxMb = GetConfigNumber(CFG_MAX_FILE_MB, 2)
    Set wdApp = CreateObject("Word.Application")
    wdApp.Visible = False
    wdApp.DisplayAlerts = 0

    WriteRunLog "NORMALIZE", "INFO", "Starting oversized Word normalization (limit: " & maxMb & " MB)"

    For r = DATA_START_ROW To lastRow
        If gStopRequested Then Exit For
        If UCase$(Trim$(CStr(ws.Cells(r, COL_STATUS).Value))) = "SUCCESS" Then GoTo NextRow

        rawPaths = Trim$(CStr(ws.Cells(r, COL_FILE_PATHS).Value))
        If rawPaths = "" Then GoTo NextRow

        pathParts = Split(rawPaths, FILE_PATH_DELIMITER)
        Set updatedPaths = New Collection
        rowChanged = False

        For i = LBound(pathParts) To UBound(pathParts)
            singlePath = Trim$(pathParts(i))
            If singlePath = "" Then GoTo NextPath
            If Dir$(singlePath) = "" Then
                updatedPaths.Add singlePath
                GoTo NextPath
            End If

            ext = LCase$(Mid$(singlePath, InStrRev(singlePath, ".") + 1))
            sizeMb = FileLen(singlePath) / 1048576#

            If (ext = "docx" Or ext = "doc") And sizeMb > maxMb Then
                Application.StatusBar = "Normalizing row " & r & ": " & Mid$(singlePath, InStrRev(singlePath, "\") + 1)
                DoEvents

                Dim pdfPath As String
                pdfPath = StripExtension(singlePath) & "_NORMALIZED.pdf"

                If ConvertWordToPdf(wdApp, singlePath, pdfPath) Then
                    convertedCount = convertedCount + 1
                    rowChanged = True

                    If (FileLen(pdfPath) / 1048576#) > maxMb Then
                        Dim splitParts As Collection
                        Set splitParts = SplitWordToPdfParts(wdApp, singlePath, StripExtension(singlePath) & "_PART", 2)
                        If splitParts.Count > 0 Then
                            On Error Resume Next
                            Kill pdfPath
                            On Error GoTo ErrHandler
                            For Each pItem In splitParts
                                updatedPaths.Add CStr(pItem)
                            Next pItem
                            splitCount = splitCount + splitParts.Count
                        Else
                            updatedPaths.Add pdfPath
                        End If
                    Else
                        updatedPaths.Add pdfPath
                    End If
                Else
                    updatedPaths.Add singlePath
                End If
            Else
                updatedPaths.Add singlePath
            End If
NextPath:
        Next i

        If rowChanged Then
            joined = ""
            For Each pItem In updatedPaths
                If joined <> "" Then joined = joined & FILE_PATH_DELIMITER
                joined = joined & CStr(pItem)
            Next pItem
            ws.Cells(r, COL_FILE_COUNT).Value = updatedPaths.Count
            ws.Cells(r, COL_FILE_PATHS).Value = joined
            ws.Cells(r, COL_MESSAGE).Value = "Normalized oversized Word file(s) to PDF"
        End If
NextRow:
    Next r

CleanExit:
    On Error Resume Next
    If Not wdApp Is Nothing Then wdApp.Quit
    Set wdApp = Nothing
    Application.StatusBar = False
    ThisWorkbook.Save
    WriteRunLog "NORMALIZE", "INFO", "Normalization complete | PDFs created: " & convertedCount & " | Split parts: " & splitCount
    MsgBox "Normalization Complete!" & vbCrLf & vbCrLf & _
           "Word Docs Converted to PDF : " & convertedCount & vbCrLf & _
           "Split PDF Parts Created    : " & splitCount, vbInformation, "Normalize Evidence"
    Exit Sub

ErrHandler:
    WriteRunLog "NORMALIZE", "ERROR", "NormalizeOversizedWordEvidence error: " & Err.Description
    MsgBox "Normalization error: " & Err.Description, vbCritical, "Normalize Error"
    Resume CleanExit
End Sub

Private Function ConvertWordToPdf(ByVal wdApp As Object, ByVal srcPath As String, ByVal pdfPath As String) As Boolean
    On Error GoTo ConvErr
    Dim wdDoc As Object
    Set wdDoc = wdApp.Documents.Open(srcPath, False, True)
    wdDoc.ExportAsFixedFormat OutputFileName:=pdfPath, ExportFormat:=17
    wdDoc.Close False
    Set wdDoc = Nothing
    ConvertWordToPdf = (Dir$(pdfPath) <> "")
    Exit Function
ConvErr:
    On Error Resume Next
    If Not wdDoc Is Nothing Then wdDoc.Close False
    Set wdDoc = Nothing
    ConvertWordToPdf = False
End Function

Private Function SplitWordToPdfParts( _
    ByVal wdApp As Object, _
    ByVal srcPath As String, _
    ByVal outputPrefix As String, _
    ByVal pagesPerPart As Long _
) As Collection
    On Error GoTo SplitErr
    Dim parts As New Collection
    Dim wdDoc As Object
    Dim totalPages As Long
    Dim startPage As Long
    Dim endPage As Long
    Dim partNum As Long
    Dim outPdf As String

    Set SplitWordToPdfParts = parts
    Set wdDoc = wdApp.Documents.Open(srcPath, False, True)
    wdDoc.Repaginate
    totalPages = wdDoc.ComputeStatistics(2) ' wdStatisticPages

    partNum = 1
    startPage = 1
    Do While startPage <= totalPages
        endPage = startPage + pagesPerPart - 1
        If endPage > totalPages Then endPage = totalPages
        outPdf = outputPrefix & "_" & partNum & ".pdf"

        wdDoc.ExportAsFixedFormat _
            OutputFileName:=outPdf, _
            ExportFormat:=17, _
            Range:=3, _
            From:=startPage, _
            To:=endPage, _
            OpenAfterExport:=False

        If Dir$(outPdf) <> "" Then parts.Add outPdf
        partNum = partNum + 1
        startPage = endPage + 1
        DoEvents
    Loop

    wdDoc.Close False
    Set wdDoc = Nothing
    Exit Function

SplitErr:
    On Error Resume Next
    If Not wdDoc Is Nothing Then wdDoc.Close False
    Set wdDoc = Nothing
End Function

Private Function StripExtension(ByVal fullPath As String) As String
    Dim dotPos As Long
    dotPos = InStrRev(fullPath, ".")
    If dotPos > InStrRev(fullPath, "\") Then
        StripExtension = Left$(fullPath, dotPos - 1)
    Else
        StripExtension = fullPath
    End If
End Function
