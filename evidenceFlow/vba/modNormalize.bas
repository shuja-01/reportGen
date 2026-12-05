Attribute VB_Name = "modNormalize"
Option Explicit

' =============================================================================
' modNormalize - Oversized Word (.docx > 2 MB) to PDF & Multi-Part PDF Splitter
' =============================================================================

Public Sub NormalizeWordEvidence()
    On Error GoTo ErrorHandler

    Dim ws As Worksheet
    Dim LastRow As Long
    Dim CurrentRow As Long
    Dim FolderPath As String
    Dim FileName As String
    Dim SourceFile As String
    Dim PdfFile As String
    Dim FileSizeMB As Double
    Dim PdfSizeMB As Double
    Dim MaxMB As Double
    Dim wdApp As Object
    Dim wdDoc As Object
    Dim DocFiles As Collection
    Dim DocItem As Variant
    Dim ConvertedCount As Long
    Dim SplitCount As Long

    Set ws = ThisWorkbook.Worksheets(SHEET_UPLOAD)
    LastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If LastRow < 2 Then
        MsgBox "No rows found on EvidenceUpload. Click 'Load Jira Issues and Folder Paths' first.", vbExclamation, "EvidenceFlow"
        Exit Sub
    End If

    MaxMB = GetConfiguredMaxFileMb()
    Set wdApp = CreateObject("Word.Application")
    wdApp.Visible = False
    wdApp.DisplayAlerts = 0

    For CurrentRow = 2 To LastRow
        FolderPath = Trim$(CStr(ws.Cells(CurrentRow, 2).Value))
        If FolderPath = "" Then GoTo NextRow
        If Right$(FolderPath, 1) <> "\" Then FolderPath = FolderPath & "\"

        ws.Cells(CurrentRow, 4).Value = "NORMALIZING"
        ws.Cells(CurrentRow, 5).Value = "Scanning folder for >" & MaxMB & "MB Word docs..."
        DoEvents

        Set DocFiles = New Collection
        FileName = Dir$(FolderPath & "*.docx")
        Do While FileName <> ""
            If Left$(FileName, 2) <> "~$" Then DocFiles.Add FileName
            FileName = Dir$
        Loop

        ConvertedCount = 0
        SplitCount = 0

        For Each DocItem In DocFiles
            FileName = CStr(DocItem)
            SourceFile = FolderPath & FileName
            FileSizeMB = FileLen(SourceFile) / 1048576#

            Application.StatusBar = "Checking " & FileName & " (" & Format$(FileSizeMB, "0.00") & " MB)..."
            DoEvents

            If FileSizeMB > MaxMB Then
                PdfFile = FolderPath & GetFileNameWithoutExtension(FileName) & ".pdf"
                Application.StatusBar = "Converting to PDF: " & FileName
                DoEvents

                Set wdDoc = wdApp.Documents.Open(SourceFile, False, True)
                wdDoc.ExportAsFixedFormat OutputFileName:=PdfFile, ExportFormat:=17
                wdDoc.Close False
                Set wdDoc = Nothing

                If Dir$(PdfFile) <> "" Then
                    ConvertedCount = ConvertedCount + 1
                    PdfSizeMB = FileLen(PdfFile) / 1048576#

                    If PdfSizeMB > MaxMB Then
                        ws.Cells(CurrentRow, 5).Value = "PDF still >" & MaxMB & "MB (" & Format$(PdfSizeMB, "0.00") & " MB). Splitting..."
                        DoEvents
                        SplitWordToPdfParts wdApp, SourceFile, FolderPath & GetFileNameWithoutExtension(FileName) & "_part", 2, ws, CurrentRow
                        SplitCount = SplitCount + 1
                        On Error Resume Next
                        If Dir$(PdfFile) <> "" Then Kill PdfFile
                        On Error GoTo ErrorHandler
                        ws.Cells(CurrentRow, 4).Value = "PDF SPLIT"
                    Else
                        ws.Cells(CurrentRow, 4).Value = "PDF CREATED"
                        ws.Cells(CurrentRow, 5).Value = "Converted " & FileName & " -> PDF (" & Format$(PdfSizeMB, "0.00") & " MB)"
                    End If
                Else
                    ws.Cells(CurrentRow, 4).Value = "FAILED"
                    ws.Cells(CurrentRow, 5).Value = "PDF not created for " & FileName
                End If
            Else
                ws.Cells(CurrentRow, 4).Value = "DOCX <= " & MaxMB & "MB"
                ws.Cells(CurrentRow, 5).Value = FileName & " is within size limit (" & Format$(FileSizeMB, "0.00") & " MB)"
            End If
        Next DocItem

        If DocFiles.Count > 0 And ConvertedCount > 0 Then
            ws.Cells(CurrentRow, 4).Value = "NORMALIZED"
            ws.Cells(CurrentRow, 5).Value = "Converted: " & ConvertedCount & " | Split: " & SplitCount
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
    MsgBox "Normalization Complete!", vbInformation, "EvidenceFlow"
    Exit Sub

ErrorHandler:
    MsgBox "Normalization Error: " & Err.Description, vbCritical, "EvidenceFlow"
    Resume CleanExit
End Sub

Public Function GetFileNameWithoutExtension(ByVal FileName As String) As String
    Dim DotPos As Long
    DotPos = InStrRev(FileName, ".")
    If DotPos > 0 Then
        GetFileNameWithoutExtension = Left$(FileName, DotPos - 1)
    Else
        GetFileNameWithoutExtension = FileName
    End If
End Function

Public Sub SplitWordToPdfParts( _
    ByVal wdApp As Object, _
    ByVal DocPath As String, _
    ByVal OutputPrefix As String, _
    ByVal PagesPerPart As Long, _
    ByVal ws As Worksheet, _
    ByVal CurrentRow As Long _
)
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

    PartNum = 1
    StartPage = 1

    Do While StartPage <= TotalPages
        EndPage = StartPage + PagesPerPart - 1
        If EndPage > TotalPages Then EndPage = TotalPages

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

        PartNum = PartNum + 1
        StartPage = EndPage + 1
    Loop

    wdDoc.Close False
    Set wdDoc = Nothing
    Exit Sub

SplitErr:
    On Error Resume Next
    If Not wdDoc Is Nothing Then wdDoc.Close False
    Set wdDoc = Nothing
End Sub
