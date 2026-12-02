Attribute VB_Name = "modNormalize"
Option Explicit

' =============================================================================
' modNormalize - Oversized Evidence Normalizer (Word -> PDF & Text Auto-Split)
' Handles matched evidence files exceeding Config!B10 (Max File Size MB):
'   1. Word (.doc / .docx) -> converts to PDF (and splits into 2-page PDFs if needed)
'   2. Text (.txt/.log/.csv/.json/.xml/.sql/.html/.htm/.md) -> splits cleanly
'      along line boundaries into <= limit parts inside _normalized_parts\
' =============================================================================

Public Const NORMALIZED_SUBFOLDER As String = "_normalized_parts"

Public Function IsSplittableTextExt(ByVal ext As String) As Boolean
    Select Case LCase$(Trim$(ext))
        Case "txt", "log", "csv", "json", "xml", "sql", "html", "htm", "md"
            IsSplittableTextExt = True
        Case Else
            IsSplittableTextExt = False
    End Select
End Function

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
    Dim textSplitFiles As Long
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
    If maxMb <= 0 Then
        MsgBox "Max File Size (MB) is set to 0 (no size limit). Nothing to normalize.", vbInformation, "Normalize Evidence"
        Exit Sub
    End If

    WriteRunLog "NORMALIZE", "INFO", "Starting oversized file normalization (limit: " & maxMb & " MB)"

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

            ext = GetFileExtension(singlePath)
            sizeMb = FileLen(singlePath) / 1048576#

            If (ext = "docx" Or ext = "doc") And sizeMb > maxMb Then
                Application.StatusBar = "Normalizing Word row " & r & ": " & Mid$(singlePath, InStrRev(singlePath, "\") + 1)
                DoEvents

                If wdApp Is Nothing Then
                    Set wdApp = CreateObject("Word.Application")
                    wdApp.Visible = False
                    wdApp.DisplayAlerts = 0
                End If

                Dim pdfPath As String
                pdfPath = BuildNormalizedOutputBase(singlePath) & "_NORMALIZED.pdf"

                If ConvertWordToPdf(wdApp, singlePath, pdfPath) Then
                    convertedCount = convertedCount + 1
                    rowChanged = True

                    If (FileLen(pdfPath) / 1048576#) > maxMb Then
                        Dim splitParts As Collection
                        Set splitParts = SplitWordToPdfParts(wdApp, singlePath, BuildNormalizedOutputBase(singlePath) & "_PART", 2)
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
            ElseIf IsSplittableTextExt(ext) And sizeMb > maxMb Then
                Application.StatusBar = "Splitting text file row " & r & ": " & Mid$(singlePath, InStrRev(singlePath, "\") + 1)
                DoEvents

                Dim txtParts As Collection
                Set txtParts = SplitTextFileBySize(singlePath, maxMb)
                If txtParts.Count > 0 Then
                    textSplitFiles = textSplitFiles + 1
                    splitCount = splitCount + txtParts.Count
                    rowChanged = True
                    For Each pItem In txtParts
                        updatedPaths.Add CStr(pItem)
                    Next pItem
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
            ws.Cells(r, COL_MESSAGE).Value = "Normalized oversized file(s) under " & maxMb & " MB"
        End If
NextRow:
    Next r

CleanExit:
    On Error Resume Next
    If Not wdApp Is Nothing Then wdApp.Quit
    Set wdApp = Nothing
    Application.StatusBar = False
    ThisWorkbook.Save
    WriteRunLog "NORMALIZE", "INFO", "Normalization complete | Word->PDF: " & convertedCount & " | Text files split: " & textSplitFiles & " | Total parts: " & splitCount
    MsgBox "Normalization Complete!" & vbCrLf & vbCrLf & _
           "Word Docs Converted to PDF : " & convertedCount & vbCrLf & _
           "Text Files Split           : " & textSplitFiles & vbCrLf & _
           "Split Parts Created        : " & splitCount, vbInformation, "Normalize Evidence"
    Exit Sub

ErrHandler:
    WriteRunLog "NORMALIZE", "ERROR", "NormalizeOversizedWordEvidence error: " & Err.Description
    MsgBox "Normalization error: " & Err.Description, vbCritical, "Normalize Error"
    Resume CleanExit
End Sub

' -----------------------------------------------------------------------------
' Split an oversized text file (.txt/.log/.csv/.json/.xml/etc.) into <= maxMb
' parts inside <parent>\_normalized_parts\, breaking cleanly on line endings.
' -----------------------------------------------------------------------------
Public Function SplitTextFileBySize(ByVal srcPath As String, ByVal maxMb As Double) As Collection
    On Error GoTo SplitErr
    Dim parts As New Collection
    Dim allBytes() As Byte
    Dim totalLen As Long
    Dim maxChunkBytes As Long
    Dim offset As Long
    Dim endIdx As Long
    Dim scanIdx As Long
    Dim scanLimit As Long
    Dim chunkLen As Long
    Dim chunk() As Byte
    Dim partNum As Long
    Dim outBase As String
    Dim ext As String
    Dim outPath As String
    Dim fNum As Integer
    Dim i As Long

    Set SplitTextFileBySize = parts
    If maxMb <= 0 Then Exit Function
    If Dir$(srcPath) = "" Then Exit Function

    allBytes = ReadFileBytes(srcPath)
    totalLen = UBound(allBytes) - LBound(allBytes) + 1
    If totalLen <= 0 Then Exit Function

    ' Leave ~8% headroom under maxMb so multipart upload stays safely below Jira limit
    maxChunkBytes = CLng(maxMb * 1048576# * 0.92)
    If maxChunkBytes < 65536 Then maxChunkBytes = 65536

    outBase = BuildNormalizedOutputBase(srcPath)
    ext = GetFileExtension(srcPath)

    offset = LBound(allBytes)
    partNum = 1

    Do While offset <= UBound(allBytes)
        endIdx = offset + maxChunkBytes - 1
        If endIdx >= UBound(allBytes) Then
            endIdx = UBound(allBytes)
        Else
            ' Prefer splitting cleanly right after a LF (byte 10) within the last 16 KB
            scanLimit = endIdx - 16384
            If scanLimit < offset + 1024 Then scanLimit = offset + 1024
            For scanIdx = endIdx To scanLimit Step -1
                If allBytes(scanIdx) = 10 Then
                    endIdx = scanIdx
                    Exit For
                End If
            Next scanIdx
        End If

        chunkLen = endIdx - offset + 1
        ReDim chunk(0 To chunkLen - 1)
        For i = 0 To chunkLen - 1
            chunk(i) = allBytes(offset + i)
        Next i

        outPath = outBase & "_PART_" & partNum & "." & ext
        If Dir$(outPath) <> "" Then Kill outPath
        fNum = FreeFile
        Open outPath For Binary Access Write As #fNum
        Put #fNum, , chunk
        Close #fNum

        If Dir$(outPath) <> "" Then parts.Add outPath
        partNum = partNum + 1
        offset = endIdx + 1
        DoEvents
    Loop

    Exit Function

SplitErr:
    On Error Resume Next
    If fNum > 0 Then Close #fNum
    WriteRunLog "NORMALIZE", "ERROR", "SplitTextFileBySize failed for " & srcPath & ": " & Err.Description
End Function

Private Function BuildNormalizedOutputBase(ByVal srcPath As String) As String
    Dim fso As Object
    Dim parentDir As String
    Dim outDir As String
    Dim baseName As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    parentDir = fso.GetParentFolderName(srcPath)
    If LCase$(fso.GetFileName(parentDir)) = LCase$(NORMALIZED_SUBFOLDER) Then
        outDir = parentDir
    Else
        outDir = parentDir & "\" & NORMALIZED_SUBFOLDER
        If Not fso.FolderExists(outDir) Then fso.CreateFolder outDir
    End If

    baseName = fso.GetBaseName(srcPath)
    BuildNormalizedOutputBase = outDir & "\" & baseName
End Function

Public Function GetFileExtension(ByVal fullPath As String) As String
    Dim dotPos As Long
    Dim slashPos As Long
    dotPos = InStrRev(fullPath, ".")
    slashPos = InStrRev(fullPath, "\")
    If dotPos > slashPos Then
        GetFileExtension = LCase$(Mid$(fullPath, dotPos + 1))
    Else
        GetFileExtension = ""
    End If
End Function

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
    totalPages = wdDoc.ComputeStatistics(2)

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
