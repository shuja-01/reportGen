Attribute VB_Name = "modEvidenceMatcher"
Option Explicit

' =============================================================================
' modEvidenceMatcher - High-Speed O(N) Evidence File Indexer & Jira Key Matcher
'
' Scans a single folder (or nested subfolders) ONCE, extracts all Jira Issue Keys
' matching [A-Z][A-Z0-9]+-\d+ from every filename using VBScript.RegExp with
' strict boundary checks (so TMRW-373 NEVER falsely matches TMRW-37373), and
' maps matched file path(s) directly in front of each Jira ticket on EvidenceUpload.
' =============================================================================

Public Sub BrowseEvidenceFolder()
    On Error GoTo ErrHandler
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    With fd
        .Title = "Select Folder Containing Test Evidence Files"
        .AllowMultiSelect = False
        If .Show = -1 Then
            ThisWorkbook.Worksheets(SHEET_CONFIG).Range(CFG_EVIDENCE_FOLDER).Value = .SelectedItems(1)
        End If
    End With
    Exit Sub
ErrHandler:
    MsgBox "Could not open folder picker: " & Err.Description, vbExclamation, "Folder Picker"
End Sub

Public Sub MatchEvidenceFilesFromFolder()
    On Error GoTo ErrHandler

    Dim folderPath As String
    Dim includeSubfolders As Boolean
    Dim ws As Worksheet
    Dim wsUnmatched As Worksheet
    Dim fso As Object
    Dim regex As Object
    Dim fileIndex As Object          ' Scripting.Dictionary: JIRA_KEY -> Collection of file paths
    Dim unmatchedList As Collection
    Dim allScannedFiles As Long
    Dim lastRow As Long
    Dim r As Long
    Dim issueKey As String
    Dim matchedCount As Long
    Dim missingCount As Long
    Dim multiFileCount As Long
    Dim usedFiles As Object          ' Scripting.Dictionary: fullPath -> True

    folderPath = GetConfigValue(CFG_EVIDENCE_FOLDER, "")
    If folderPath = "" Then
        BrowseEvidenceFolder
        folderPath = GetConfigValue(CFG_EVIDENCE_FOLDER, "")
        If folderPath = "" Then Exit Sub
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then
        MsgBox "Evidence folder does not exist:" & vbCrLf & folderPath, vbCritical, "Folder Not Found"
        Exit Sub
    End If

    Set ws = ThisWorkbook.Worksheets(SHEET_UPLOAD)
    lastRow = ws.Cells(ws.Rows.Count, COL_ISSUE_KEY).End(xlUp).Row
    If lastRow < DATA_START_ROW Then
        MsgBox "No Jira Test Cases found on EvidenceUpload sheet." & vbCrLf & _
               "Please run '2. Fetch Test Cases (JQL)' first.", vbExclamation, "No Test Cases"
        Exit Sub
    End If

    includeSubfolders = (UCase$(GetConfigValue(CFG_INCLUDE_SUBFOLDERS, "Yes")) = "YES")

    Application.ScreenUpdating = False
    Application.StatusBar = "Indexing evidence files in " & folderPath & "..."
    DoEvents

    ' Strict boundary Jira Key pattern:
    ' Matches TMRW-37373 in: abcd_TMRW-37373_fdhehd.doc, TMRW-37373.txt, abcd-TMRW-37373.xlsx
    ' Prevents partial digit match (TMRW-373 will NOT match TMRW-37373)
    Set regex = CreateObject("VBScript.RegExp")
    regex.Global = True
    regex.IgnoreCase = True
    regex.Pattern = "(^|[^A-Z0-9])([A-Z][A-Z0-9]{1,15}-\d+)(?![0-9])"

    Set fileIndex = CreateObject("Scripting.Dictionary")
    fileIndex.CompareMode = vbTextCompare
    Set unmatchedList = New Collection
    Set usedFiles = CreateObject("Scripting.Dictionary")
    usedFiles.CompareMode = vbTextCompare

    allScannedFiles = 0
    IndexFolderRecursive fso.GetFolder(folderPath), includeSubfolders, regex, fileIndex, unmatchedList, allScannedFiles

    ' Map indexed files onto each Jira Test Case row in O(1) dictionary lookup
    matchedCount = 0
    missingCount = 0
    multiFileCount = 0

    For r = DATA_START_ROW To lastRow
        issueKey = UCase$(Trim$(CStr(ws.Cells(r, COL_ISSUE_KEY).Value)))
        If issueKey = "" Then GoTo NextRow

        If fileIndex.Exists(issueKey) Then
            Dim pathsCol As Collection
            Dim joinedPaths As String
            Dim pItem As Variant
            Dim fileIdx As Long

            Set pathsCol = fileIndex(issueKey)
            joinedPaths = ""
            fileIdx = 0
            For Each pItem In pathsCol
                fileIdx = fileIdx + 1
                usedFiles(CStr(pItem)) = True
                If joinedPaths <> "" Then joinedPaths = joinedPaths & FILE_PATH_DELIMITER
                joinedPaths = joinedPaths & CStr(pItem)
            Next pItem

            ws.Cells(r, COL_FILE_COUNT).Value = pathsCol.Count
            ws.Cells(r, COL_FILE_PATHS).Value = joinedPaths
            If UCase$(Trim$(CStr(ws.Cells(r, COL_STATUS).Value))) <> "SUCCESS" Then
                ws.Cells(r, COL_STATUS).Value = "MATCHED"
                ws.Cells(r, COL_MESSAGE).Value = "Matched " & pathsCol.Count & " evidence file(s)"
            End If

            matchedCount = matchedCount + 1
            If pathsCol.Count > 1 Then multiFileCount = multiFileCount + 1
        Else
            ws.Cells(r, COL_FILE_COUNT).Value = 0
            ws.Cells(r, COL_FILE_PATHS).Value = ""
            If UCase$(Trim$(CStr(ws.Cells(r, COL_STATUS).Value))) <> "SUCCESS" Then
                ws.Cells(r, COL_STATUS).Value = "MISSING"
                ws.Cells(r, COL_MESSAGE).Value = "No evidence file found containing " & issueKey
            End If
            missingCount = missingCount + 1
        End If
NextRow:
    Next r

    ' Populate UnmatchedFiles sheet with files that had no Jira key OR belonged to tickets not in JQL
    WriteUnmatchedSheet fileIndex, usedFiles, unmatchedList

    Application.ScreenUpdating = True
    Application.StatusBar = False
    ws.Activate
    ThisWorkbook.Save

    WriteRunLog "MATCH", "INFO", "Scanned " & allScannedFiles & " files | Matched: " & matchedCount & _
                                 " (multi-file: " & multiFileCount & ") | Missing: " & missingCount

    MsgBox "Evidence Matching Complete!" & vbCrLf & vbCrLf & _
           "Total Files Scanned : " & allScannedFiles & vbCrLf & _
           "Test Cases Matched  : " & matchedCount & " (" & multiFileCount & " with multiple files)" & vbCrLf & _
           "Test Cases Missing  : " & missingCount & vbCrLf & vbCrLf & _
           "Tip: Check the 'UnmatchedFiles' tab for any files whose filename did not match a fetched Jira ID.", _
           vbInformation, "Evidence Matching Complete"
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = True
    Application.StatusBar = False
    WriteRunLog "MATCH", "ERROR", "MatchEvidenceFilesFromFolder error: " & Err.Description
    MsgBox "Error matching evidence files: " & Err.Description, vbCritical, "Matching Error"
End Sub

' -----------------------------------------------------------------------------
' Recursively scan folder and index all files by every Jira key in filename
' -----------------------------------------------------------------------------
Private Sub IndexFolderRecursive( _
    ByVal fld As Object, _
    ByVal includeSubfolders As Boolean, _
    ByVal regex As Object, _
    ByVal fileIndex As Object, _
    ByVal unmatchedList As Collection, _
    ByRef scannedCount As Long _
)
    Dim f As Object
    Dim subFld As Object
    Dim fileName As String
    Dim matches As Object
    Dim m As Object
    Dim foundKey As String
    Dim addedKeysForFile As Object
    Dim col As Collection

    For Each f In fld.Files
        fileName = f.Name
        ' Skip Office temporary lock files (~$...) and hidden system files
        If Left$(fileName, 2) = "~$" Or LCase$(fileName) = "thumbs.db" Or LCase$(fileName) = "desktop.ini" Then
            GoTo NextFile
        End If

        scannedCount = scannedCount + 1
        Set matches = regex.Execute(fileName)

        If matches.Count = 0 Then
            unmatchedList.Add Array(fileName, f.Path, "No Jira key pattern (e.g. TMRW-12345) found in filename")
        Else
            Set addedKeysForFile = CreateObject("Scripting.Dictionary")
            addedKeysForFile.CompareMode = vbTextCompare

            For Each m In matches
                foundKey = UCase$(Trim$(m.SubMatches(1)))
                If foundKey <> "" And Not addedKeysForFile.Exists(foundKey) Then
                    addedKeysForFile(foundKey) = True
                    If Not fileIndex.Exists(foundKey) Then
                        Set col = New Collection
                        fileIndex.Add foundKey, col
                    End If
                    fileIndex(foundKey).Add f.Path
                End If
            Next m
        End If
NextFile:
    Next f

    If includeSubfolders Then
        For Each subFld In fld.SubFolders
            If LCase$(subFld.Name) <> LCase$(NORMALIZED_SUBFOLDER) Then
                IndexFolderRecursive subFld, True, regex, fileIndex, unmatchedList, scannedCount
            End If
        Next subFld
    End If
End Sub

Private Sub WriteUnmatchedSheet(ByVal fileIndex As Object, ByVal usedFiles As Object, ByVal noKeyList As Collection)
    On Error Resume Next
    Dim ws As Worksheet
    Dim outRow As Long
    Dim item As Variant
    Dim k As Variant
    Dim p As Variant

    Set ws = ThisWorkbook.Worksheets(SHEET_UNMATCHED)
    If ws Is Nothing Then Exit Sub

    ws.Range("A2:D10000").ClearContents
    outRow = 2

    For Each item In noKeyList
        ws.Cells(outRow, 1).Value = item(0)
        ws.Cells(outRow, 2).Value = ""
        ws.Cells(outRow, 3).Value = item(1)
        ws.Cells(outRow, 4).Value = item(2)
        outRow = outRow + 1
    Next item

    For Each k In fileIndex.Keys
        For Each p In fileIndex(k)
            If Not usedFiles.Exists(CStr(p)) Then
                ws.Cells(outRow, 1).Value = Mid$(CStr(p), InStrRev(CStr(p), "\") + 1)
                ws.Cells(outRow, 2).Value = CStr(k)
                ws.Cells(outRow, 3).Value = CStr(p)
                ws.Cells(outRow, 4).Value = "Jira key found in filename, but not in fetched JQL list"
                outRow = outRow + 1
            End If
        Next p
    Next k
End Sub
