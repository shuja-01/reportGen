Attribute VB_Name = "modNormalize"
Option Explicit

' =============================================================================
' modNormalize - Oversized Evidence Normalizer (Word -> PDF & Text Auto-Split)
' Scans every issue folder on EvidenceUpload for files exceeding Config!B2 MB:
'   1. Word (.doc / .docx) -> converts to PDF (or 2-page PDF parts if still > limit)
'   2. Text (.txt/.log/.csv/.json/.xml/.sql/.html/.htm/.md) -> splits cleanly
'      along line endings into <name>_part_1.<ext>, <name>_part_2.<ext>, ...
' =============================================================================

Public Function IsSplittableTextExt(ByVal ext As String) As Boolean
    Select Case LCase$(Trim$(ext))
        Case "txt", "log", "csv", "json", "xml", "sql", "html", "htm", "md"
            IsSplittableTextExt = True
        Case Else
            IsSplittableTextExt = False
    End Select
End Function

Public Function GetFileExtension(ByVal FileName As String) As String
    Dim DotPos As Long
    DotPos = InStrRev(FileName, ".")
    If DotPos > 0 Then
        GetFileExtension = LCase$(Mid$(FileName, DotPos + 1))
    Else
        GetFileExtension = ""
    End If
End Function

Public Sub NormalizeWordEvidence()
    On Error GoTo ErrorHandler

    Dim ws As Worksheet
    Dim LastRow As Long
    Dim CurrentRow As Long
    Dim FolderPath As String
    Dim FileName As String
    Dim SourceFile As String
    Dim PdfFile As String
    Dim Ext As String
    Dim BaseName As String
    Dim FileSizeMB As Double
    Dim PdfSizeMB As Double
    Dim MaxMB As Double
    Dim wdApp As Object
    Dim wdDoc As Object
    Dim AllFiles As Collection
    Dim FileItem As Variant
    Dim WordConverted As Long
    Dim PdfSplit As Long
    Dim TextSplit As Long
    Dim PartsCreated As Long
    Dim UnhandledOversized As String
    Dim TotalWordConverted As Long
    Dim TotalTextSplit As Long
    Dim TotalParts As Long
    Dim TotalWithinLimit As Long
    Dim DetailParts As String

    Set ws = ThisWorkbook.Worksheets(SHEET_UPLOAD)
    LastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If LastRow < 2 Then
        MsgBox "No rows found on EvidenceUpload. Click '1. Load Issue Folders' first.", vbExclamation, "EvidenceFlow"
        Exit Sub
    End If

    MaxMB = GetConfiguredMaxFileMb()

    For CurrentRow = 2 To LastRow
        If UCase$(Trim$(CStr(ws.Cells(CurrentRow, 4).Value))) = "SUCCESS" Then
            GoTo NextRow
        End If

        FolderPath = Trim$(CStr(ws.Cells(CurrentRow, 2).Value))
        If FolderPath = "" Then GoTo NextRow

        If Dir$(FolderPath, vbDirectory) = "" Then
            ws.Cells(CurrentRow, 4).Value = "FAILED"
            ws.Cells(CurrentRow, 5).Value = "Evidence folder not found"
            GoTo NextRow
        End If

        If Right$(FolderPath, 1) <> "\" Then FolderPath = FolderPath & "\"

        ws.Cells(CurrentRow, 4).Value = "NORMALIZING"
        ws.Cells(CurrentRow, 5).Value = "Scanning folder for files > " & MaxMB & " MB..."
        DoEvents

        Set AllFiles = New Collection
        FileName = Dir$(FolderPath & "*.*")
        Do While FileName <> ""
            If Left$(FileName, 2) <> "~$" And LCase$(FileName) <> "thumbs.db" And LCase$(FileName) <> "desktop.ini" Then
                AllFiles.Add FileName
            End If
            FileName = Dir$
        Loop

        If AllFiles.Count = 0 Then
            ws.Cells(CurrentRow, 4).Value = "NORMALIZED"
            ws.Cells(CurrentRow, 5).Value = "Folder is empty - nothing to normalize"
            TotalWithinLimit = TotalWithinLimit + 1
            GoTo NextRow
        End If

        WordConverted = 0
        PdfSplit = 0
        TextSplit = 0
        PartsCreated = 0
        UnhandledOversized = ""

        For Each FileItem In AllFiles
            FileName = CStr(FileItem)
            SourceFile = FolderPath & FileName
            Ext = GetFileExtension(FileName)
            BaseName = GetFileNameWithoutExtension(FileName)
            FileSizeMB = FileLen(SourceFile) / 1048576#

            ' Skip already generated _part_ outputs
            If InStr(1, LCase$(BaseName), "_part_", vbTextCompare) > 0 Then
                GoTo NextFile
            End If

            If FileSizeMB <= MaxMB Then
                GoTo NextFile
            End If

            Application.StatusBar = "Normalizing " & FileName & " (" & Format$(FileSizeMB, "0.00") & " MB)..."
            DoEvents

            If Ext = "docx" Or Ext = "doc" Then
                If wdApp Is Nothing Then
                    Set wdApp = CreateObject("Word.Application")
                    wdApp.Visible = False
                    wdApp.DisplayAlerts = 0
                End If

                PdfFile = FolderPath & BaseName & ".pdf"
                ws.Cells(CurrentRow, 5).Value = "Converting Word to PDF: " & FileName
                DoEvents

                Set wdDoc = wdApp.Documents.Open(SourceFile, False, True)
                wdDoc.ExportAsFixedFormat OutputFileName:=PdfFile, ExportFormat:=17
                wdDoc.Close False
                Set wdDoc = Nothing

                If Dir$(PdfFile) <> "" Then
                    WordConverted = WordConverted + 1
                    TotalWordConverted = TotalWordConverted + 1
                    PdfSizeMB = FileLen(PdfFile) / 1048576#

                    If PdfSizeMB > MaxMB Then
                        ws.Cells(CurrentRow, 5).Value = "PDF >" & MaxMB & "MB (" & Format$(PdfSizeMB, "0.00") & " MB). Splitting..."
                        DoEvents
                        Dim pdfParts As Long
                        pdfParts = SplitWordToPdfParts(wdApp, SourceFile, FolderPath & BaseName & "_part", 2, ws, CurrentRow)
                        PdfSplit = PdfSplit + 1
                        PartsCreated = PartsCreated + pdfParts
                        TotalParts = TotalParts + pdfParts
                        On Error Resume Next
                        If Dir$(PdfFile) <> "" Then Kill PdfFile
                        On Error GoTo ErrorHandler
                    End If
                End If
            ElseIf IsSplittableTextExt(Ext) Then
                ws.Cells(CurrentRow, 5).Value = "Splitting >" & MaxMB & "MB text file: " & FileName & "..."
                DoEvents

                Dim txtPartCount As Long
                txtPartCount = SplitTextFileIntoFolder(SourceFile, FolderPath, BaseName, Ext, MaxMB)
                If txtPartCount > 0 Then
                    TextSplit = TextSplit + 1
                    TotalTextSplit = TotalTextSplit + 1
                    PartsCreated = PartsCreated + txtPartCount
                    TotalParts = TotalParts + txtPartCount
                End If
            Else
                If UnhandledOversized <> "" Then UnhandledOversized = UnhandledOversized & "; "
                UnhandledOversized = UnhandledOversized & FileName & " (" & Format$(FileSizeMB, "0.00") & " MB)"
            End If
NextFile:
        Next FileItem

        If UnhandledOversized <> "" Then
            ws.Cells(CurrentRow, 4).Value = "OVERSIZED FILE"
            ws.Cells(CurrentRow, 5).Value = "Cannot auto-split >" & MaxMB & "MB: " & UnhandledOversized
        ElseIf WordConverted > 0 Or TextSplit > 0 Then
            DetailParts = ""
            If WordConverted > 0 Then DetailParts = "Word->PDF: " & WordConverted
            If TextSplit > 0 Then
                If DetailParts <> "" Then DetailParts = DetailParts & " | "
                DetailParts = DetailParts & "Text split: " & TextSplit
            End If
            If PartsCreated > 0 Then DetailParts = DetailParts & " (" & PartsCreated & " parts created)"
            ws.Cells(CurrentRow, 4).Value = "NORMALIZED"
            ws.Cells(CurrentRow, 5).Value = DetailParts
        Else
            ws.Cells(CurrentRow, 4).Value = "NORMALIZED"
            ws.Cells(CurrentRow, 5).Value = "All " & AllFiles.Count & " file(s) already <= " & MaxMB & " MB (ready)"
            TotalWithinLimit = TotalWithinLimit + 1
        End If
NextRow:
    Next CurrentRow

CleanExit:
    On Error Resume Next
    If Not wdDoc Is Nothing Then wdDoc.Close False
    If Not wdApp Is Nothing Then wdApp.Quit
    Set wdDoc = Nothing
    Set wdApp = Nothing
    Application.StatusBar = False
    MsgBox "Normalization Complete!" & vbCrLf & vbCrLf & _
           "Word Docs Converted to PDF : " & TotalWordConverted & vbCrLf & _
           "Text Files Split (>" & MaxMB & "MB)  : " & TotalTextSplit & vbCrLf & _
           "Split Parts Created        : " & TotalParts & vbCrLf & _
           "Folders Already <= Limit   : " & TotalWithinLimit, vbInformation, "EvidenceFlow"
    Exit Sub

ErrorHandler:
    MsgBox "Normalization Error: " & Err.Description, vbCritical, "EvidenceFlow"
    Resume CleanExit
End Sub

' -----------------------------------------------------------------------------
' Split an oversized text file cleanly along LF line breaks into <= MaxMB parts
' Saves <BaseName>_part_1.<Ext>, <BaseName>_part_2.<Ext> in FolderPath.
' -----------------------------------------------------------------------------
Public Function SplitTextFileIntoFolder( _
    ByVal SourceFile As String, _
    ByVal FolderPath As String, _
    ByVal BaseName As String, _
    ByVal Ext As String, _
    ByVal MaxMB As Double _
) As Long
    On Error GoTo SplitErr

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
    Dim outPath As String
    Dim oldPart As String
    Dim fNum As Integer
    Dim i As Long

    SplitTextFileIntoFolder = 0
    If MaxMB <= 0 Or Dir$(SourceFile) = "" Then Exit Function
    If Right$(FolderPath, 1) <> "\" Then FolderPath = FolderPath & "\"

    ' Remove stale parts from any previous run
    oldPart = Dir$(FolderPath & BaseName & "_part_*." & Ext)
    Do While oldPart <> ""
        On Error Resume Next
        Kill FolderPath & oldPart
        On Error GoTo SplitErr
        oldPart = Dir$
    Loop

    allBytes = ReadFileBytes(SourceFile)
    totalLen = UBound(allBytes) - LBound(allBytes) + 1
    If totalLen <= 0 Then Exit Function

    ' ~8% headroom so multipart HTTP payload stays strictly under Jira limit
    maxChunkBytes = CLng(MaxMB * 1048576# * 0.92)
    If maxChunkBytes < 65536 Then maxChunkBytes = 65536

    offset = LBound(allBytes)
    partNum = 0

    Do While offset <= UBound(allBytes)
        endIdx = offset + maxChunkBytes - 1
        If endIdx >= UBound(allBytes) Then
            endIdx = UBound(allBytes)
        Else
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

        partNum = partNum + 1
        outPath = FolderPath & BaseName & "_part_" & partNum & "." & Ext
        fNum = FreeFile
        Open outPath For Binary Access Write As #fNum
        Put #fNum, , chunk
        Close #fNum

        offset = endIdx + 1
        DoEvents
    Loop

    SplitTextFileIntoFolder = partNum
    Exit Function

SplitErr:
    On Error Resume Next
    If fNum > 0 Then Close #fNum
    SplitTextFileIntoFolder = 0
End Function

Public Function GetFileNameWithoutExtension(ByVal FileName As String) As String
    Dim DotPos As Long
    DotPos = InStrRev(FileName, ".")
    If DotPos > 0 Then
        GetFileNameWithoutExtension = Left$(FileName, DotPos - 1)
    Else
        GetFileNameWithoutExtension = FileName
    End If
End Function

Public Function SplitWordToPdfParts( _
    ByVal wdApp As Object, _
    ByVal DocPath As String, _
    ByVal OutputPrefix As String, _
    ByVal PagesPerPart As Long, _
    ByVal ws As Worksheet, _
    ByVal CurrentRow As Long _
) As Long
    On Error GoTo SplitErr

    Dim wdDoc As Object
    Dim TotalPages As Long
    Dim StartPage As Long
    Dim EndPage As Long
    Dim PartNum As Long
    Dim OutputPdf As String

    Set wdDoc = wdApp.Documents.Open(DocPath, False, True)
    wdDoc.Repaginate
    TotalPages = wdDoc.ComputeStatistics(2)

    PartNum = 0
    StartPage = 1

    Do While StartPage <= TotalPages
        EndPage = StartPage + PagesPerPart - 1
        If EndPage > TotalPages Then EndPage = TotalPages

        PartNum = PartNum + 1
        OutputPdf = OutputPrefix & "_" & PartNum & ".pdf"
        ws.Cells(CurrentRow, 5).Value = "Splitting PDF part " & PartNum & " (pages " & StartPage & "-" & EndPage & ")..."
        Application.StatusBar = "Creating " & Mid$(OutputPdf, InStrRev(OutputPdf, "\") + 1)
        DoEvents

        wdDoc.ExportAsFixedFormat _
            OutputFileName:=OutputPdf, _
            ExportFormat:=17, _
            Range:=3, _
            From:=StartPage, _
            To:=EndPage, _
            OpenAfterExport:=False

        StartPage = EndPage + 1
    Loop

    wdDoc.Close False
    Set wdDoc = Nothing
    SplitWordToPdfParts = PartNum
    Exit Function

SplitErr:
    On Error Resume Next
    If Not wdDoc Is Nothing Then wdDoc.Close False
    Set wdDoc = Nothing
    SplitWordToPdfParts = 0
End Function
