Attribute VB_Name = "modAuditExport"
Option Explicit

' =============================================================================
' modAuditExport - 1-Click QA Audit Sign-Off Report Exporter (HTML & Word)
' Supports BOTH 'JQLAudit' and 'AIAnalysis' worksheets!
'   - Generates management-ready Executive KPIs, Readiness Verdict, Test-Case
'     Roll-Up Table, Action Required / Gaps Table, and Detailed File Table.
'   - Exports standalone .html (Edge/Chrome/PDF/Confluence) and Word-native
'     Landscape .doc (opens directly in Microsoft Word with ZERO COM/OLE hang!).
'   - 100% built-in Windows/Office components only (ADODB.Stream, Scripting).
' =============================================================================

Public Sub ExportJqlAuditSignOffReport()
    ExportAuditReportForSheet SHEET_JQL_AUDIT
End Sub

Public Sub ExportAiAnalysisSignOffReport()
    ExportAuditReportForSheet SHEET_AI
End Sub

Public Sub ExportAuditReportForSheet(ByVal SheetName As String)
    On Error GoTo ErrHandler

    Dim model As Object
    Dim choice As String
    Dim wantHtml As Boolean
    Dim wantWord As Boolean
    Dim outFolder As String
    Dim baseName As String
    Dim htmlPath As String
    Dim wordPath As String
    Dim savedList As String

    Set model = CollectAuditReportModel(SheetName)
    If model Is Nothing Then
        MsgBox "Sheet '" & SheetName & "' not found or contains no audit rows to export yet.", _
               vbExclamation, "EvidenceFlow Sign-Off Export"
        Exit Sub
    End If

    If CLng(model("totalRows")) = 0 Then
        MsgBox "No audit result rows found on '" & SheetName & "' yet." & vbCrLf & _
               "Run an audit first, then click Export Sign-Off Report.", _
               vbExclamation, "EvidenceFlow Sign-Off Export"
        Exit Sub
    End If

    choice = Trim$(InputBox( _
        "Choose Sign-Off Report export format:" & vbCrLf & vbCrLf & _
        "  1 = HTML Report (.html - Browser / Print-to-PDF / Confluence)" & vbCrLf & _
        "  2 = Word Report (.doc - Landscape Microsoft Word, zero OLE hang)" & vbCrLf & _
        "  3 = BOTH HTML + Word (.html & .doc)" & vbCrLf & _
        "  4 = Draft Outlook Email Summary (with HTML report attached)", _
        "EvidenceFlow - 1-Click Sign-Off Export", "3"))
    If choice = "" Then Exit Sub

    If choice = "4" Then
        DraftAuditEmailForSheet SheetName
        Exit Sub
    End If

    wantHtml = (choice = "1" Or choice = "3")
    wantWord = (choice = "2" Or choice = "3")
    If Not wantHtml And Not wantWord Then
        MsgBox "Invalid choice. Please enter 1, 2, 3, or 4.", vbExclamation, "EvidenceFlow Sign-Off Export"
        Exit Sub
    End If

    outFolder = PickExportFolder()
    If outFolder = "" Then Exit Sub
    If Right$(outFolder, 1) <> "\" Then outFolder = outFolder & "\"

    baseName = "EvidenceFlow_SignOff_" & SheetName & "_" & Format$(Now, "yyyyMMdd_HHmmss")
    savedList = ""

    If wantHtml Then
        htmlPath = outFolder & baseName & ".html"
        WriteUtf8TextFile htmlPath, BuildFullHtmlReport(model, False)
        savedList = savedList & "  - HTML: " & htmlPath & vbCrLf
    End If

    If wantWord Then
        wordPath = outFolder & baseName & ".doc"
        WriteUtf8TextFile wordPath, BuildFullHtmlReport(model, True)
        savedList = savedList & "  - Word: " & wordPath & vbCrLf
    End If

    If MsgBox("Audit Sign-Off Report exported successfully!" & vbCrLf & vbCrLf & _
              savedList & vbCrLf & _
              "Cases: " & model("uniqueCases") & " | Files: " & model("filesAudited") & _
              " | Readiness: " & model("readinessLabel") & vbCrLf & vbCrLf & _
              "Open the exported report now?", _
              vbYesNo + vbInformation, "EvidenceFlow Sign-Off Export") = vbYes Then
        On Error Resume Next
        If wantWord And wordPath <> "" Then
            ThisWorkbook.FollowHyperlink wordPath
        ElseIf wantHtml And htmlPath <> "" Then
            ThisWorkbook.FollowHyperlink htmlPath
        End If
        On Error GoTo ErrHandler
    End If
    Exit Sub

ErrHandler:
    MsgBox "Sign-Off Export error: " & Err.Description, vbCritical, "EvidenceFlow Sign-Off Export"
End Sub

' -----------------------------------------------------------------------------
' Collect & Aggregate Audit Rows from JQLAudit or AIAnalysis into a Report Model
' -----------------------------------------------------------------------------
Public Function CollectAuditReportModel(ByVal SheetName As String) As Object
    On Error GoTo ErrHandler
    Dim ws As Worksheet
    Dim isJql As Boolean
    Dim startRow As Long
    Dim lastRow As Long
    Dim r As Long
    Dim model As Object
    Dim rowsCol As New Collection
    Dim gapsCol As New Collection
    Dim caseMap As Object
    Dim caseOrder As New Collection
    Dim rowDict As Object
    Dim cDict As Object
    Dim issueKey As String
    Dim verdict As String
    Dim scoreNum As Double
    Dim hasScore As Boolean
    Dim scoreSum As Double
    Dim scoreCnt As Long
    Dim filesAudited As Long
    Dim relCnt As Long
    Dim partialCnt As Long
    Dim notRelCnt As Long
    Dim noEvCnt As Long
    Dim otherCnt As Long

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SheetName)
    On Error GoTo ErrHandler
    If ws Is Nothing Then Exit Function

    isJql = (UCase$(SheetName) = UCase$(SHEET_JQL_AUDIT))
    startRow = IIf(isJql, 11, 6)
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If lastRow < startRow Then
        Set model = CreateObject("Scripting.Dictionary")
        model("totalRows") = 0
        Set CollectAuditReportModel = model
        Exit Function
    End If

    Set caseMap = CreateObject("Scripting.Dictionary")
    caseMap.CompareMode = vbTextCompare

    For r = startRow To lastRow
        If Trim$(CStr(ws.Cells(r, 1).Value)) = "" And Trim$(CStr(ws.Cells(r, 2).Value)) = "" Then GoTo NextR

        Set rowDict = CreateObject("Scripting.Dictionary")
        If isJql Then
            rowDict("timestamp") = Trim$(CStr(ws.Cells(r, 1).Value))
            rowDict("issueKey") = Trim$(CStr(ws.Cells(r, 2).Value))
            rowDict("summary") = Trim$(CStr(ws.Cells(r, 3).Value))
            rowDict("execId") = Trim$(CStr(ws.Cells(r, 4).Value))
            rowDict("totalSteps") = Trim$(CStr(ws.Cells(r, 5).Value))
            rowDict("source") = Trim$(CStr(ws.Cells(r, 6).Value))
            rowDict("fileType") = Trim$(CStr(ws.Cells(r, 7).Value))
            rowDict("fileName") = Trim$(CStr(ws.Cells(r, 8).Value))
            rowDict("verdict") = UCase$(Trim$(CStr(ws.Cells(r, 9).Value)))
            rowDict("scoreRaw") = Trim$(CStr(ws.Cells(r, 10).Value))
            rowDict("matchedSteps") = Trim$(CStr(ws.Cells(r, 11).Value))
            rowDict("reason") = Trim$(CStr(ws.Cells(r, 12).Value))
            rowDict("gaps") = Trim$(CStr(ws.Cells(r, 13).Value))
            rowDict("improvement") = Trim$(CStr(ws.Cells(r, 14).Value))
        Else
            rowDict("timestamp") = Trim$(CStr(ws.Cells(r, 1).Value))
            rowDict("source") = Trim$(CStr(ws.Cells(r, 2).Value))
            rowDict("issueKey") = Trim$(CStr(ws.Cells(r, 3).Value))
            rowDict("summary") = Trim$(CStr(ws.Cells(r, 4).Value))
            rowDict("totalSteps") = Trim$(CStr(ws.Cells(r, 5).Value))
            rowDict("fileName") = Trim$(CStr(ws.Cells(r, 6).Value))
            rowDict("verdict") = UCase$(Trim$(CStr(ws.Cells(r, 7).Value)))
            rowDict("scoreRaw") = Trim$(CStr(ws.Cells(r, 8).Value))
            rowDict("matchedSteps") = Trim$(CStr(ws.Cells(r, 9).Value))
            rowDict("reason") = Trim$(CStr(ws.Cells(r, 10).Value))
            rowDict("gaps") = Trim$(CStr(ws.Cells(r, 11).Value))
            rowDict("improvement") = "-"
            rowDict("execId") = "-"
            rowDict("fileType") = ExtractModeTypeLabel(CStr(rowDict("source")))
        End If

        issueKey = CStr(rowDict("issueKey"))
        verdict = CStr(rowDict("verdict"))
        hasScore = (rowDict("scoreRaw") <> "" And IsNumeric(rowDict("scoreRaw")))
        If hasScore Then
            scoreNum = CDbl(Val(rowDict("scoreRaw")))
            scoreSum = scoreSum + scoreNum
            scoreCnt = scoreCnt + 1
        Else
            scoreNum = -1
        End If

        If verdict <> "NO EVIDENCE" Then filesAudited = filesAudited + 1
        Select Case verdict
            Case "RELEVANT": relCnt = relCnt + 1
            Case "PARTIALLY RELEVANT": partialCnt = partialCnt + 1: gapsCol.Add rowDict
            Case "NOT RELEVANT": notRelCnt = notRelCnt + 1: gapsCol.Add rowDict
            Case "NO EVIDENCE": noEvCnt = noEvCnt + 1: gapsCol.Add rowDict
            Case Else: otherCnt = otherCnt + 1: gapsCol.Add rowDict
        End Select

        rowsCol.Add rowDict

        If issueKey <> "" Then
            If Not caseMap.Exists(issueKey) Then
                Set cDict = CreateObject("Scripting.Dictionary")
                cDict("issueKey") = issueKey
                cDict("summary") = CStr(rowDict("summary"))
                cDict("totalSteps") = CStr(rowDict("totalSteps"))
                cDict("fileCount") = 0&
                cDict("relCount") = 0&
                cDict("partialCount") = 0&
                cDict("notRelCount") = 0&
                cDict("noEvCount") = 0&
                cDict("scoreSum") = 0#
                cDict("scoreCnt") = 0&
                cDict("stepsAcc") = ""
                Set caseMap(issueKey) = cDict
                caseOrder.Add issueKey
            Else
                Set cDict = caseMap(issueKey)
            End If

            If verdict <> "NO EVIDENCE" Then cDict("fileCount") = CLng(cDict("fileCount")) + 1
            If verdict = "RELEVANT" Then cDict("relCount") = CLng(cDict("relCount")) + 1
            If verdict = "PARTIALLY RELEVANT" Then cDict("partialCount") = CLng(cDict("partialCount")) + 1
            If verdict = "NOT RELEVANT" Then cDict("notRelCount") = CLng(cDict("notRelCount")) + 1
            If verdict = "NO EVIDENCE" Then cDict("noEvCount") = CLng(cDict("noEvCount")) + 1
            If hasScore Then
                cDict("scoreSum") = CDbl(cDict("scoreSum")) + scoreNum
                cDict("scoreCnt") = CLng(cDict("scoreCnt")) + 1
            End If
            If CStr(rowDict("matchedSteps")) <> "" And UCase$(CStr(rowDict("matchedSteps"))) <> "NONE" Then
                If InStr(1, CStr(cDict("stepsAcc")), CStr(rowDict("matchedSteps")), vbTextCompare) = 0 Then
                    cDict("stepsAcc") = IIf(CStr(cDict("stepsAcc")) = "", CStr(rowDict("matchedSteps")), _
                                            CStr(cDict("stepsAcc")) & "; " & CStr(rowDict("matchedSteps")))
                End If
            End If
        End If
NextR:
    Next r

    Dim scoredTotal As Long
    Dim pctRel As Double
    Dim avgScore As Double
    Dim readinessLabel As String
    Dim readinessColor As String

    scoredTotal = relCnt + partialCnt + notRelCnt
    pctRel = IIf(scoredTotal > 0, Round((relCnt / scoredTotal) * 100, 1), 0#)
    avgScore = IIf(scoreCnt > 0, Round(scoreSum / scoreCnt, 1), 0#)

    If scoredTotal > 0 And pctRel >= 85 And noEvCnt = 0 And notRelCnt = 0 Then
        readinessLabel = "READY FOR SIGN-OFF"
        readinessColor = "#166534"
    ElseIf scoredTotal > 0 And avgScore >= 50 And noEvCnt = 0 Then
        readinessLabel = "CONDITIONAL - REVIEW GAPS"
        readinessColor = "#92400E"
    Else
        readinessLabel = "ACTION REQUIRED"
        readinessColor = "#991B1B"
    End If

    Set model = CreateObject("Scripting.Dictionary")
    model("sheetName") = SheetName
    model("isJql") = isJql
    model("generatedAt") = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    model("auditor") = IIf(Trim$(sUsernameInput) <> "", sUsernameInput, Environ$("USERNAME"))
    model("jiraUrl") = GetConfiguredJiraUrl()
    model("jqlQuery") = IIf(isJql, Trim$(CStr(ws.Range("B5").Value)), "N/A (Upload / Manual Execution Audit)")
    model("scope") = IIf(isJql, Trim$(CStr(ws.Range("B6").Value)), "Local Upload & Manual Session")
    model("totalRows") = rowsCol.Count
    model("uniqueCases") = caseOrder.Count
    model("filesAudited") = filesAudited
    model("relCnt") = relCnt
    model("partialCnt") = partialCnt
    model("notRelCnt") = notRelCnt
    model("noEvCnt") = noEvCnt
    model("otherCnt") = otherCnt
    model("pctRel") = pctRel
    model("avgScore") = avgScore
    model("readinessLabel") = readinessLabel
    model("readinessColor") = readinessColor
    Set model("rows") = rowsCol
    Set model("gaps") = gapsCol
    Set model("caseMap") = caseMap
    Set model("caseOrder") = caseOrder

    Set CollectAuditReportModel = model
    Exit Function

ErrHandler:
    Set CollectAuditReportModel = Nothing
End Function

' -----------------------------------------------------------------------------
' Build Executive Management-Ready HTML / Word-Native Landscape Document
' -----------------------------------------------------------------------------
Public Function BuildFullHtmlReport(ByVal model As Object, ByVal ForWordDoc As Boolean) As String
    Dim h As String
    Dim jiraUrl As String
    Dim keyItem As Variant
    Dim cDict As Object
    Dim rowDict As Variant
    Dim caseStatus As String
    Dim caseAvg As String

    jiraUrl = CStr(model("jiraUrl"))

    If ForWordDoc Then
        h = "<html xmlns:o='urn:schemas-microsoft-com:office:office' " & _
            "xmlns:w='urn:schemas-microsoft-com:office:word' " & _
            "xmlns='http://www.w3.org/TR/REC-html40'><head><meta charset='utf-8'>" & _
            "<title>EvidenceFlow QA Audit Sign-Off Report</title>" & _
            "<!--[if gte mso 9]><xml><w:WordDocument><w:View>Print</w:View><w:Zoom>90</w:Zoom></w:WordDocument></xml><![endif]-->"
    Else
        h = "<!DOCTYPE html><html lang='en'><head><meta charset='utf-8'>" & _
            "<title>EvidenceFlow QA Audit Sign-Off Report</title>"
    End If

    h = h & "<style>" & _
        "@page Section1{size:11in 8.5in;mso-page-orientation:landscape;margin:0.45in;}" & _
        "div.Section1{page:Section1;}" & _
        "body{font-family:Segoe UI,Calibri,Arial,sans-serif;font-size:10pt;color:#1E293B;margin:18px;background:#F8FAFC;}" & _
        ".wrap{background:#FFFFFF;border:1px solid #CBD5E1;padding:20px;}" & _
        ".banner{background:#1F3864;color:#FFFFFF;padding:14px 18px;}" & _
        ".banner h1{margin:0;font-size:16pt;}" & _
        ".banner p{margin:4px 0 0 0;font-size:9.5pt;color:#DBEAFE;}" & _
        ".meta{width:100%;border-collapse:collapse;margin:12px 0;font-size:9pt;}" & _
        ".meta td{padding:5px 8px;border:1px solid #E2E8F0;background:#F8FAFC;}" & _
        ".kpis{width:100%;border-collapse:collapse;margin:14px 0;}" & _
        ".kpis td{border:1px solid #CBD5E1;padding:10px;text-align:center;background:#F1F5F9;}" & _
        ".kval{font-size:15pt;font-weight:bold;color:#0F172A;}" & _
        ".klbl{font-size:8.5pt;color:#475569;text-transform:uppercase;}" & _
        "h2{color:#1F3864;font-size:12pt;border-bottom:2px solid #1F3864;padding-bottom:4px;margin-top:18px;}" & _
        "table.data{width:100%;border-collapse:collapse;font-size:8.5pt;margin-top:8px;}" & _
        "table.data th{background:#D9E1F2;color:#1F3864;padding:6px;border:1px solid #B4C2D6;text-align:left;}" & _
        "table.data td{padding:6px;border:1px solid #CBD5E1;vertical-align:top;}" & _
        ".pill{display:inline-block;padding:2px 7px;font-weight:bold;font-size:8pt;border-radius:3px;}" & _
        ".signoff{margin-top:20px;width:100%;border-collapse:collapse;font-size:9pt;}" & _
        ".signoff td{border:1px solid #CBD5E1;padding:10px;background:#F8FAFC;}" & _
        "@media print{body{background:#FFF;margin:0;}.wrap{border:none;padding:0;}}" & _
        "</style></head><body><div class='Section1'><div class='wrap'>"

    h = h & "<div class='banner'><h1>QA TEST EVIDENCE RELEVANCE AUDIT - SIGN-OFF REPORT</h1>" & _
        "<p>Generated by EvidenceFlow | Source: " & HtmlEsc(CStr(model("sheetName"))) & _
        " | Date: " & HtmlEsc(CStr(model("generatedAt"))) & _
        " | Auditor: " & HtmlEsc(CStr(model("auditor"))) & "</p></div>"

    h = h & "<table class='meta'><tr>" & _
        "<td><b>Audit Readiness:</b> <span style='color:" & CStr(model("readinessColor")) & ";font-weight:bold;'>" & _
        HtmlEsc(CStr(model("readinessLabel"))) & "</span></td>" & _
        "<td><b>Evidence Scope:</b> " & HtmlEsc(CStr(model("scope"))) & "</td>" & _
        "<td><b>Jira Instance:</b> " & HtmlEsc(jiraUrl) & "</td></tr>" & _
        "<tr><td colspan='3'><b>JQL / Filter:</b> " & HtmlEsc(CStr(model("jqlQuery"))) & "</td></tr></table>"

    h = h & "<table class='kpis'><tr>" & _
        "<td><div class='kval'>" & model("uniqueCases") & "</div><div class='klbl'>Test Cases</div></td>" & _
        "<td><div class='kval'>" & model("filesAudited") & "</div><div class='klbl'>Files Audited</div></td>" & _
        "<td style='background:#DCFCE7;'><div class='kval' style='color:#166534;'>" & model("relCnt") & "</div><div class='klbl'>Relevant</div></td>" & _
        "<td style='background:#FEF3C7;'><div class='kval' style='color:#92400E;'>" & model("partialCnt") & "</div><div class='klbl'>Partial</div></td>" & _
        "<td style='background:#FEE2E2;'><div class='kval' style='color:#991B1B;'>" & model("notRelCnt") & "</div><div class='klbl'>Not Relevant</div></td>" & _
        "<td style='background:#FEE2E2;'><div class='kval' style='color:#991B1B;'>" & model("noEvCnt") & "</div><div class='klbl'>No Evidence</div></td>" & _
        "<td><div class='kval'>" & model("pctRel") & "%</div><div class='klbl'>% Relevant</div></td>" & _
        "<td><div class='kval'>" & model("avgScore") & "%</div><div class='klbl'>Avg Score</div></td>" & _
        "</tr></table>"

    ' Section 1: Test-Case Roll-Up
    h = h & "<h2>1. Test-Case Sign-Off Roll-Up (" & model("uniqueCases") & " Cases)</h2>" & _
        "<table class='data'><tr><th>Jira Key</th><th>Test Case Summary</th><th>Steps</th>" & _
        "<th>Files</th><th>Relevant / Partial / Not Rel</th><th>Avg Score</th><th>Matched Steps</th><th>Case Status</th></tr>"

    For Each keyItem In model("caseOrder")
        Set cDict = model("caseMap")(CStr(keyItem))
        caseStatus = DeriveCaseRollupStatus(cDict)
        caseAvg = IIf(CLng(cDict("scoreCnt")) > 0, Round(CDbl(cDict("scoreSum")) / CLng(cDict("scoreCnt")), 1) & "%", "-")
        h = h & "<tr><td>" & FormatJiraKeyLink(jiraUrl, CStr(cDict("issueKey"))) & "</td>" & _
            "<td>" & HtmlEsc(CStr(cDict("summary"))) & "</td>" & _
            "<td>" & HtmlEsc(CStr(cDict("totalSteps"))) & "</td>" & _
            "<td>" & cDict("fileCount") & "</td>" & _
            "<td>" & cDict("relCount") & " / " & cDict("partialCount") & " / " & cDict("notRelCount") & "</td>" & _
            "<td><b>" & caseAvg & "</b></td>" & _
            "<td>" & HtmlEsc(IIf(CStr(cDict("stepsAcc")) = "", "None", CStr(cDict("stepsAcc")))) & "</td>" & _
            "<td>" & FormatVerdictBadge(caseStatus) & "</td></tr>"
    Next keyItem
    h = h & "</table>"

    ' Section 2: Action Required / Gaps Only
    h = h & "<h2>2. Action Required &amp; Evidence Gaps (" & model("gaps").Count & " Item(s))</h2>"
    If model("gaps").Count = 0 Then
        h = h & "<p style='color:#166534;font-weight:bold;'>No gaps or non-relevant evidences detected. All audited evidences matched test steps.</p>"
    Else
        h = h & "<table class='data'><tr><th>Jira Key</th><th>Evidence File</th><th>Type</th>" & _
            "<th>Verdict</th><th>Score</th><th>AI Reason</th><th>Missing / Gaps</th><th>How to Improve (&lt;70%)</th></tr>"
        For Each rowDict In model("gaps")
            h = h & "<tr><td>" & FormatJiraKeyLink(jiraUrl, CStr(rowDict("issueKey"))) & "</td>" & _
                "<td>" & HtmlEsc(CStr(rowDict("fileName"))) & "</td>" & _
                "<td>" & HtmlEsc(CStr(rowDict("fileType"))) & "</td>" & _
                "<td>" & FormatVerdictBadge(CStr(rowDict("verdict"))) & "</td>" & _
                "<td>" & HtmlEsc(CStr(rowDict("scoreRaw"))) & "</td>" & _
                "<td>" & HtmlEsc(CStr(rowDict("reason"))) & "</td>" & _
                "<td>" & HtmlEsc(CStr(rowDict("gaps"))) & "</td>" & _
                "<td style='background:#FFFBEB;'>" & HtmlEsc(IIf(CStr(rowDict("improvement")) = "", "-", CStr(rowDict("improvement")))) & "</td></tr>"
        Next rowDict
        h = h & "</table>"
    End If

    ' Section 3: Full Detailed File-by-File Table
    h = h & "<h2>3. Complete Evidence Audit Log (" & model("totalRows") & " Row(s))</h2>" & _
        "<table class='data'><tr><th>Timestamp</th><th>Jira Key</th><th>Exec ID</th><th>Source</th>" & _
        "<th>Type</th><th>Evidence File</th><th>Verdict</th><th>Score</th><th>Matched Steps</th><th>AI Analysis</th></tr>"
    For Each rowDict In model("rows")
        h = h & "<tr><td>" & HtmlEsc(CStr(rowDict("timestamp"))) & "</td>" & _
            "<td>" & FormatJiraKeyLink(jiraUrl, CStr(rowDict("issueKey"))) & "</td>" & _
            "<td>" & HtmlEsc(CStr(rowDict("execId"))) & "</td>" & _
            "<td>" & HtmlEsc(CStr(rowDict("source"))) & "</td>" & _
            "<td>" & HtmlEsc(CStr(rowDict("fileType"))) & "</td>" & _
            "<td>" & HtmlEsc(CStr(rowDict("fileName"))) & "</td>" & _
            "<td>" & FormatVerdictBadge(CStr(rowDict("verdict"))) & "</td>" & _
            "<td>" & HtmlEsc(CStr(rowDict("scoreRaw"))) & "</td>" & _
            "<td>" & HtmlEsc(CStr(rowDict("matchedSteps"))) & "</td>" & _
            "<td>" & HtmlEsc(CStr(rowDict("reason"))) & "</td></tr>"
    Next rowDict
    h = h & "</table>"

    ' Sign-Off Block
    h = h & "<table class='signoff'><tr>" & _
        "<td><b>Prepared By (QA):</b> " & HtmlEsc(CStr(model("auditor"))) & "<br><b>Date:</b> " & Format$(Now, "yyyy-mm-dd") & "</td>" & _
        "<td><b>Reviewed By (QA Lead):</b> _______________________<br><b>Sign-Off Status:</b> [ ] Approved &nbsp; [ ] Rework Required</td>" & _
        "</tr></table></div></div></body></html>"

    BuildFullHtmlReport = h
End Function

' (Shared HTML/file helpers live in modAuditEmail.bas)

Private Function PickExportFolder() As String
    On Error GoTo Fallback
    Dim fd As FileDialog
    Dim initPath As String

    initPath = Trim$(CStr(ThisWorkbook.Worksheets(SHEET_CONFIG).Range("B3").Value))
    If initPath = "" Then initPath = ThisWorkbook.Path
    If initPath = "" Then initPath = Environ$("USERPROFILE") & "\Documents"

    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    fd.Title = "Select Folder to Save QA Audit Sign-Off Report"
    fd.AllowMultiSelect = False
    If Dir$(initPath, vbDirectory) <> "" Then fd.InitialFileName = initPath & "\"
    If fd.Show = -1 Then
        PickExportFolder = fd.SelectedItems(1)
    End If
    Exit Function

Fallback:
    PickExportFolder = Environ$("USERPROFILE") & "\Documents"
End Function

Private Function ExtractModeTypeLabel(ByVal SourceText As String) As String
    Dim p1 As Long
    Dim p2 As Long
    p1 = InStr(1, SourceText, "(")
    p2 = InStr(p1 + 1, SourceText, ")")
    If p1 > 0 And p2 > p1 Then
        ExtractModeTypeLabel = Trim$(Mid$(SourceText, p1 + 1, p2 - p1 - 1))
    Else
        ExtractModeTypeLabel = "FILE"
    End If
End Function
