Attribute VB_Name = "modGuideSheet"
Option Explicit

' =============================================================================
' modGuideSheet - Builds the "HowToUse" User Guide & Sheet Reference Tab
' Run `CreateHowToUseSheet` via Alt+F8 anytime to add or refresh the HowToUse
' tab WITHOUT touching your existing Config, EvidenceUpload, or RunLog data.
' =============================================================================

Public Sub CreateHowToUseSheet()
    BuildHowToUseSheetInternal True
End Sub

Public Sub OpenHowToUseSheet()
    On Error Resume Next
    ThisWorkbook.Worksheets(SHEET_GUIDE).Activate
    If Err.Number <> 0 Then
        Err.Clear
        BuildHowToUseSheetInternal False
        ThisWorkbook.Worksheets(SHEET_GUIDE).Activate
    End If
End Sub

Public Sub GoToConfigSheet()
    On Error Resume Next
    ThisWorkbook.Worksheets(SHEET_CONFIG).Activate
End Sub

Public Sub BuildHowToUseSheetInternal(ByVal showDoneMsg As Boolean)
    On Error GoTo ErrHandler
    Dim prevUpdating As Boolean
    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False

    Dim ws As Worksheet
    Dim shp As Shape
    Dim r As Long

    Set ws = EnsureGuideSheet()
    For Each shp In ws.Shapes: shp.Delete: Next shp
    ws.Cells.Clear

    ' Set final column widths BEFORE writing rows so AutoFit calculates exact heights
    ws.Columns("A").ColumnWidth = 22
    ws.Columns("B").ColumnWidth = 28
    ws.Columns("C").ColumnWidth = 54
    ws.Columns("D").ColumnWidth = 48

    ' Top Title Banner
    ws.Range("A1:D1").Merge
    ws.Range("A1").Value = "BULK EVIDENCE UPLOADER - PROCESS GUIDE & SHEET REFERENCE"
    With ws.Range("A1:D1")
        .Interior.Color = RGB(31, 56, 100)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .Font.Size = 13
        .VerticalAlignment = xlCenter
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
    End With
    ws.Rows(1).RowHeight = 30

    ws.Range("A2:D2").Merge
    ws.Range("A2").Value = "Use this tab as a quick reference for what each worksheet stores, how to run a 1,000+ test case bulk upload, file naming rules, and status codes."
    With ws.Range("A2")
        .Font.Italic = True
        .Font.Color = RGB(75, 85, 99)
        .WrapText = True
    End With
    ws.Rows(2).RowHeight = 20

    ' =========================================================================
    ' SECTION 1: WHICH SHEET CONTAINS WHAT DATA
    ' =========================================================================
    r = 4
    WriteSectionHeader ws, r, "1. WORKBOOK SHEETS - WHICH SHEET CONTAINS WHAT DATA"
    r = r + 1
    WriteTableHeaders ws, r, Array("Sheet Name", "Role", "What Data It Contains", "What You Should Do Here")
    r = r + 1

    Dim sheetsData As Variant
    sheetsData = Array( _
        Array("HowToUse", "User Guide (This Tab)", _
              "Complete overview of all 5 worksheets, step-by-step upload workflow, filename matching rules, oversized file handling, and status troubleshooting.", _
              "Read-only reference. Click 'Go to Config ->' to start working."), _
        Array("Config", "Settings & Control Panel", _
              "Jira Base URL (B4), Auth Type Basic/Bearer (B5), JQL Query (B6), Evidence Folder Path (B7), Include Subfolders (B8), Optional Cycle Filter (B9), Max File Size MB (B10), API Pacing sec (B11), Auto-Save interval (B12), Default Result (B13), and workflow buttons 1-6.", _
              "Fill the yellow cells (B4:B13), then click workflow buttons 1 through 6 in order. Passwords are NEVER stored here."), _
        Array("EvidenceUpload", "Main Working Queue (1,000+ TCs)", _
              "Row 2: Live KPI summary counters. Row 5+: One row per Jira Test Case with Col A=Issue Key, B=Numeric Issue ID, C=Summary, D=Zephyr Execution ID, E=# Files, F=Matched File Path(s) separated by ' | ', G=Execution Result, H=Comment, I=Upload Status, J=Detailed Message.", _
              "Verify matched file paths after Step 3. Optionally set Col G (PASS/FAIL/WIP/BLOCKED/NO CHANGE) and Col H (Comment) before Step 6."), _
        Array("UnmatchedFiles", "Filename Audit / Typo Catcher", _
              "Lists every file found inside your Evidence Folder that either had NO Jira key pattern (e.g. TMRW-12345) in its filename OR contained a Jira key that was not in your JQL query results.", _
              "Check after Step 3. Rename any misspelled files in your folder and re-click Step 3 to pick them up cleanly."), _
        Array("RunLog", "Timestamped Audit Trail", _
              "Chronological log of every login verification, JQL page fetch, folder match summary, Zephyr Execution ID lookup, file split/normalization, HTTP 429 rate-limit retry, and upload result.", _
              "Inspect if any row shows FAILED or PARTIAL SUCCESS to see the exact HTTP status or file skip reason.") _
    )
    r = WriteTableRows(ws, r, sheetsData, True)

    ' =========================================================================
    ' SECTION 2: STEP-BY-STEP PROCESS
    ' =========================================================================
    r = r + 1
    WriteSectionHeader ws, r, "2. STEP-BY-STEP BULK UPLOAD PROCESS"
    r = r + 1
    WriteTableHeaders ws, r, Array("Step", "Button / Action (on Config)", "What Happens Behind the Scenes", "Tips & Best Practices")
    r = r + 1

    Dim stepsData As Variant
    stepsData = Array( _
        Array("Step 0", "Fill Config Cells (B4:B13)", _
              "Sets your Jira server URL, Auth Type, JQL query to pull target test cases, and the local folder containing all evidence files.", _
              "Use 'Browse Folder...' for B7. Keep API Pacing >= 1 sec to avoid Jira HTTP 429 rate limits."), _
        Array("Step 1", "1. Login to Jira", _
              "Opens Windows' native Windows Security dialog with a masked password box (****). Verifies credentials against /rest/api/latest/myself.", _
              "Credentials stay strictly in RAM and clear on Logout or closing Excel. For Bearer PAT, enter any label in User name and paste PAT in Password."), _
        Array("Step 2", "2. Fetch Test Cases (JQL)", _
              "Runs paginated Jira Search (100 tickets per page) and writes Issue Key, numeric Issue ID, and Summary to EvidenceUpload.", _
              "Caching the numeric Issue ID here saves 1,000 separate Jira API calls during Step 4."), _
        Array("Step 3", "3. Match Evidence Files", _
              "Scans your evidence folder once in <1 sec, matches Jira keys in filenames using strict boundaries, and fills Col E (# Files) & Col F (File Paths).", _
              "Supports multiple files per ticket (separated by ' | '). TMRW-373 will NEVER falsely match TMRW-37373."), _
        Array("Step 4", "4. Fetch Execution IDs", _
              "Calls Zephyr API for each matched row to fetch its Execution ID (filtered by Config!B9 Cycle Name if provided) and auto-saves checkpoints.", _
              "Rows with no matched files or an already cached Execution ID are skipped automatically so re-runs are fast."), _
        Array("Step 5", "5. Normalize >Limit Files (Optional)", _
              "Converts oversized Word (.doc/.docx) files to PDF/multi-part PDFs and splits oversized text files into _normalized_parts\ under Config!B10 MB.", _
              "Required only for oversized Word docs. Oversized text files (.txt/.log/.csv/.json/.xml) also auto-split during Step 6."), _
        Array("Step 6", "6. Bulk Upload Evidences", _
              "Uploads every matched file (and auto-split text parts) via Zephyr Attachment API, optionally updates Execution Result & Comment, and saves checkpoints.", _
              "100% resumable: click 'Stop Current Run' anytime, then re-click Step 6 later - already SUCCESS rows are skipped.") _
    )
    r = WriteTableRows(ws, r, stepsData, True)

    ' =========================================================================
    ' SECTION 3: FILE NAMING & OVERSIZED FILE RULES
    ' =========================================================================
    r = r + 1
    WriteSectionHeader ws, r, "3. FILE NAMING RULES & FILE SIZE HANDLING"
    r = r + 1
    WriteTableHeaders ws, r, Array("Topic", "Rule / Behavior", "Examples", "Notes")
    r = r + 1

    Dim rulesData As Variant
    rulesData = Array( _
        Array("Jira Key Anywhere in Name", _
              "Put the Jira Issue Key anywhere in the filename separated by start/end or non-alphanumeric chars (_, -, space, dot).", _
              "abcd_TMRW-37373_log.txt | TMRW-37373.png | shot TMRW-37373.docx", _
              "Case-insensitive matching. Office temp lock files (~$...) and thumbs.db are ignored."), _
        Array("Multiple Files Per Ticket", _
              "Every file containing the same Jira key is grouped onto that ticket's row and uploaded sequentially.", _
              "TMRW-780671_req.txt + shot_TMRW-780671.png -> both uploaded", _
              "Check Col E (# Files) on EvidenceUpload to confirm expected attachment count."), _
        Array("Oversized Text Files (>Limit)", _
              "Text files (.txt, .log, .csv, .json, .xml, .sql, .html, .md) larger than Config!B10 MB are auto-split along line breaks into <= limit parts.", _
              "2.16 MB .txt with 2 MB limit -> _PART_1.txt + _PART_2.txt", _
              "Split parts are saved inside <EvidenceFolder>\_normalized_parts\ so your original files stay untouched."), _
        Array("Oversized Word / Other Files", _
              "Word docs (.doc/.docx) > limit convert to PDF via Step 5. To upload larger files unsplit (if Jira allows), raise Config!B10 or set it to 0.", _
              "Config!B10 = 2 (default), 5 (5 MB cap), or 0 (no client cap)", _
              "If a non-text file exceeds Config!B10, Col J shows the exact filename and size skipped.") _
    )
    r = WriteTableRows(ws, r, rulesData, True)

    ' =========================================================================
    ' SECTION 4: UPLOAD STATUS CODES & QUICK TROUBLESHOOTING
    ' =========================================================================
    r = r + 1
    WriteSectionHeader ws, r, "4. EVIDENCEUPLOAD STATUS LEGEND & TROUBLESHOOTING"
    r = r + 1
    WriteTableHeaders ws, r, Array("Status (Col I)", "Meaning", "Common Cause", "Recommended Action")
    r = r + 1

    Dim statusData As Variant
    statusData = Array( _
        Array("PENDING", "Fetched from Jira JQL, not yet matched.", "Step 2 finished; Step 3 not run yet.", "Run Step 3 (Match Evidence Files)."), _
        Array("MATCHED", "1 or more evidence files mapped in Col F.", "Step 3 succeeded; Execution ID not fetched yet.", "Run Step 4 (Fetch Execution IDs)."), _
        Array("READY", "Execution ID cached & evidence paths ready.", "Step 4 succeeded; ready to upload.", "Run Step 6 (Bulk Upload Evidences)."), _
        Array("SUCCESS", "All files uploaded (and optional result updated).", "Row completed cleanly.", "No action needed. Automatically skipped on re-runs."), _
        Array("PARTIAL SUCCESS", "At least 1 file uploaded, but another was skipped/failed.", "Non-text file > Config!B10 MB, missing file, or status update error.", "Read Col J & RunLog tab, fix issue (or run Step 5), then re-run Step 6."), _
        Array("FAILED", "0 files uploaded or Execution ID not found.", "Missing Execution ID, wrong Cycle Filter, or HTTP error.", "Check Col J & RunLog tab. Clear Cycle Filter (Config!B9) if too strict."), _
        Array("MISSING", "No evidence file matched this Jira key.", "File missing from folder or Jira key typo in filename.", "Check UnmatchedFiles tab, rename/add file, then re-run Step 3."), _
        Array("STOPPED", "Paused safely by clicking Stop Current Run.", "Manual pause during a large batch.", "Click Step 6 again anytime to resume from remaining rows.") _
    )
    r = WriteTableRows(ws, r, statusData, True)

    ' Add quick navigation button at top-right of banner
    Dim navBtn As Shape
    Set navBtn = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("D1").Left + ws.Range("D1").Width - 152, 4, 146, 22)
    With navBtn
        .Name = "btnGoConfig"
        .Fill.ForeColor.RGB = RGB(22, 128, 60)
        .Line.Visible = msoFalse
        .TextFrame2.TextRange.Text = "Go to Config Sheet ->"
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .TextFrame2.TextRange.Font.Bold = msoTrue
        .TextFrame2.TextRange.Font.Size = 9.5
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .OnAction = "GoToConfigSheet"
    End With

    ws.Activate
    On Error Resume Next
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.DisplayGridlines = False
        ActiveWindow.SplitRow = 2
        ActiveWindow.FreezePanes = True
    End If
    On Error GoTo ErrHandler

    ws.Range("A1").Select
    Application.ScreenUpdating = prevUpdating

    If showDoneMsg Then
        MsgBox "The 'HowToUse' guide sheet has been created/refreshed!" & vbCrLf & vbCrLf & _
               "None of your existing Config or EvidenceUpload data was changed.", _
               vbInformation, "HowToUse Sheet Ready"
    End If
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = prevUpdating
    MsgBox "Error building HowToUse sheet: " & Err.Description, vbCritical, "HowToUse Error"
End Sub

Private Function EnsureGuideSheet() As Worksheet
    On Error Resume Next
    Set EnsureGuideSheet = ThisWorkbook.Worksheets(SHEET_GUIDE)
    On Error GoTo 0
    If EnsureGuideSheet Is Nothing Then
        Set EnsureGuideSheet = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
        EnsureGuideSheet.Name = SHEET_GUIDE
    End If
End Function

Private Sub WriteSectionHeader(ByVal ws As Worksheet, ByVal rowIdx As Long, ByVal titleText As String)
    ws.Range(ws.Cells(rowIdx, 1), ws.Cells(rowIdx, 4)).Merge
    ws.Cells(rowIdx, 1).Value = titleText
    With ws.Range(ws.Cells(rowIdx, 1), ws.Cells(rowIdx, 4))
        .Interior.Color = RGB(47, 85, 151)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .Font.Size = 10.5
        .VerticalAlignment = xlCenter
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
    End With
    ws.Rows(rowIdx).RowHeight = 23
End Sub

Private Sub WriteTableHeaders(ByVal ws As Worksheet, ByVal rowIdx As Long, ByVal headers As Variant)
    ws.Range(ws.Cells(rowIdx, 1), ws.Cells(rowIdx, 4)).Value = headers
    With ws.Range(ws.Cells(rowIdx, 1), ws.Cells(rowIdx, 4))
        .Interior.Color = RGB(217, 225, 242)
        .Font.Color = RGB(31, 56, 100)
        .Font.Bold = True
        .Font.Size = 10
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
    ApplyGuideBorders ws.Range(ws.Cells(rowIdx, 1), ws.Cells(rowIdx, 4))
    ws.Rows(rowIdx).RowHeight = 22
End Sub

Private Function WriteTableRows(ByVal ws As Worksheet, ByVal startRow As Long, ByVal rowsArr As Variant, ByVal boldFirstCol As Boolean) As Long
    Dim i As Long
    Dim r As Long
    Dim rngRow As Range

    r = startRow
    For i = LBound(rowsArr) To UBound(rowsArr)
        ws.Cells(r, 1).Value = rowsArr(i)(0)
        ws.Cells(r, 2).Value = rowsArr(i)(1)
        ws.Cells(r, 3).Value = rowsArr(i)(2)
        ws.Cells(r, 4).Value = rowsArr(i)(3)

        Set rngRow = ws.Range(ws.Cells(r, 1), ws.Cells(r, 4))
        rngRow.WrapText = True
        rngRow.VerticalAlignment = xlTop
        rngRow.Font.Size = 9.5

        If boldFirstCol Then
            ws.Cells(r, 1).Font.Bold = True
            ws.Cells(r, 1).Font.Color = RGB(31, 56, 100)
        End If

        If (i Mod 2) = 1 Then
            rngRow.Interior.Color = RGB(248, 250, 252)
        Else
            rngRow.Interior.Color = RGB(255, 255, 255)
        End If

        ApplyGuideBorders rngRow
        ws.Rows(r).EntireRow.AutoFit
        If ws.Rows(r).RowHeight < 24 Then ws.Rows(r).RowHeight = 24
        ws.Rows(r).RowHeight = ws.Rows(r).RowHeight + 6
        r = r + 1
    Next i

    WriteTableRows = r
End Function

Private Sub ApplyGuideBorders(ByVal rng As Range)
    With rng.Borders
        .LineStyle = xlContinuous
        .Color = RGB(180, 194, 214)
        .Weight = xlThin
    End With
End Sub
