Attribute VB_Name = "modAuditEmail"
Option Explicit

' =============================================================================
' modAuditEmail - 1-Click QA Audit Sign-Off Email Summary Drafter
'   - Opens a pre-formatted Outlook draft email (Display only - never auto-sends!)
'     with Outlook-safe inline CSS KPI cards, Test-Case Roll-Up, Gaps table,
'     and the full standalone HTML Sign-Off Report attached.
'   - Graceful fallback if Outlook Desktop COM is blocked / unavailable:
'     copies plain-text summary to clipboard & opens HTML summary in browser.
' =============================================================================

Public Sub DraftJqlAuditEmail()
    DraftAuditEmailForSheet SHEET_JQL_AUDIT
End Sub

Public Sub DraftAiAnalysisEmail()
    DraftAuditEmailForSheet SHEET_AI
End Sub

Public Sub DraftAuditEmailForSheet(ByVal SheetName As String)
    On Error GoTo ErrHandler

    Dim model As Object
    Dim emailSubject As String
    Dim emailHtml As String
    Dim attachPath As String
    Dim outDir As String
    Dim outlookOk As Boolean
    Dim plainText As String

    Set model = CollectAuditReportModel(SheetName)
    If model Is Nothing Then
        MsgBox "Sheet '" & SheetName & "' not found or contains no audit rows yet.", _
               vbExclamation, "EvidenceFlow Email Summary"
        Exit Sub
    End If

    If CLng(model("totalRows")) = 0 Then
        MsgBox "No audit result rows found on '" & SheetName & "' yet." & vbCrLf & _
               "Run an audit first, then click Draft Email Summary.", _
               vbExclamation, "EvidenceFlow Email Summary"
        Exit Sub
    End If

    emailSubject = "QA Evidence Relevance Audit Sign-Off [" & CStr(model("readinessLabel")) & "] - " & _
                   CStr(model("uniqueCases")) & " Case(s) (" & Format$(Now, "yyyy-mm-dd") & ")"
    emailHtml = BuildOutlookSafeEmailHtml(model)

    attachPath = Environ$("TEMP") & "\EvidenceFlow_SignOff_" & SheetName & "_" & Format$(Now, "yyyyMMdd_HHmmss") & ".html"
    WriteUtf8TextFile attachPath, BuildFullHtmlReport(model, False)

    outlookOk = TryOpenOutlookDraft(emailSubject, emailHtml, attachPath)
    If outlookOk Then
        Exit Sub
    End If

    ' Fallback when Outlook Desktop COM is unavailable (e.g., New Outlook / Webmail)
    outDir = ThisWorkbook.Path
    If outDir = "" Then outDir = Environ$("USERPROFILE") & "\Documents"
    If Right$(outDir, 1) <> "\" Then outDir = outDir & "\"

    Dim fallbackHtml As String
    fallbackHtml = outDir & "EvidenceFlow_EmailSummary_" & SheetName & "_" & Format$(Now, "yyyyMMdd_HHmmss") & ".html"
    WriteUtf8TextFile fallbackHtml, "<!DOCTYPE html><html><head><meta charset='utf-8'><title>" & _
                                    HtmlEsc(emailSubject) & "</title></head><body>" & emailHtml & "</body></html>"

    plainText = BuildPlainTextSummary(model, emailSubject)
    CopyPlainTextToClipboard plainText

    MsgBox "Outlook Desktop COM is not available on this machine (e.g. New Outlook or IT policy)." & vbCrLf & vbCrLf & _
           "Fallback completed:" & vbCrLf & _
           "  1. Executive summary copied to your Clipboard (paste into Email/Teams)." & vbCrLf & _
           "  2. Formatted HTML Email Summary saved & opened in browser (Ctrl+A -> Ctrl+C -> paste into Outlook):" & vbCrLf & _
           "     " & fallbackHtml, _
           vbInformation, "EvidenceFlow Email Summary"

    On Error Resume Next
    ThisWorkbook.FollowHyperlink fallbackHtml
    Exit Sub

ErrHandler:
    MsgBox "Email Summary error: " & Err.Description, vbCritical, "EvidenceFlow Email Summary"
End Sub

Private Function TryOpenOutlookDraft( _
    ByVal SubjectText As String, _
    ByVal HtmlBody As String, _
    ByVal AttachmentPath As String _
) As Boolean
    On Error GoTo Failed
    Dim olApp As Object
    Dim olMail As Object

    TryOpenOutlookDraft = False
    On Error Resume Next
    Set olApp = GetObject(, "Outlook.Application")
    On Error GoTo Failed
    If olApp Is Nothing Then
        Set olApp = CreateObject("Outlook.Application")
    End If
    If olApp Is Nothing Then Exit Function

    Set olMail = olApp.CreateItem(0) ' olMailItem
    With olMail
        .Subject = SubjectText
        .HTMLBody = HtmlBody
        If Trim$(AttachmentPath) <> "" And Dir$(AttachmentPath) <> "" Then
            .Attachments.Add AttachmentPath
        End If
        .Display
    End With

    TryOpenOutlookDraft = True
    Exit Function

Failed:
    TryOpenOutlookDraft = False
End Function

' -----------------------------------------------------------------------------
' Build Outlook-Safe Inline-CSS Executive Email Summary
' -----------------------------------------------------------------------------
Private Function BuildOutlookSafeEmailHtml(ByVal model As Object) As String
    Dim h As String
    Dim jiraUrl As String
    Dim keyItem As Variant
    Dim cDict As Object
    Dim rowDict As Variant
    Dim caseStatus As String
    Dim caseAvg As String
    Dim shownGaps As Long

    jiraUrl = CStr(model("jiraUrl"))

    h = "<div style='font-family:Calibri,Segoe UI,Arial,sans-serif;font-size:10.5pt;color:#1E293B;'>" & _
        "<p>Hi Team,</p>" & _
        "<p>Please find below the <b>QA Test Evidence Relevance Audit Sign-Off Summary</b> generated via EvidenceFlow. " & _
        "The complete file-by-file HTML audit report is attached for reference.</p>"

    h = h & "<table style='width:100%;border-collapse:collapse;margin:10px 0;font-size:9.5pt;'>" & _
        "<tr><td colspan='4' style='background:#1F3864;color:#FFFFFF;padding:8px 12px;font-weight:bold;font-size:11pt;'>" & _
        "AUDIT SUMMARY &amp; READINESS</td></tr>" & _
        "<tr>" & _
        "<td style='border:1px solid #CBD5E1;padding:7px;background:#F8FAFC;'><b>Readiness:</b><br>" & _
        "<span style='color:" & CStr(model("readinessColor")) & ";font-weight:bold;'>" & HtmlEsc(CStr(model("readinessLabel"))) & "</span></td>" & _
        "<td style='border:1px solid #CBD5E1;padding:7px;background:#F8FAFC;'><b>Test Cases / Files:</b><br>" & _
        model("uniqueCases") & " case(s) / " & model("filesAudited") & " file(s)</td>" & _
        "<td style='border:1px solid #CBD5E1;padding:7px;background:#F8FAFC;'><b>Relevant / Partial / Not Rel:</b><br>" & _
        "<span style='color:#166534;font-weight:bold;'>" & model("relCnt") & "</span> / " & _
        "<span style='color:#92400E;font-weight:bold;'>" & model("partialCnt") & "</span> / " & _
        "<span style='color:#991B1B;font-weight:bold;'>" & model("notRelCnt") & "</span> (No Ev: " & model("noEvCnt") & ")</td>" & _
        "<td style='border:1px solid #CBD5E1;padding:7px;background:#F8FAFC;'><b>% Relevant / Avg Score:</b><br>" & _
        "<b>" & model("pctRel") & "%</b> / <b>" & model("avgScore") & "%</b></td>" & _
        "</tr>" & _
        "<tr><td colspan='4' style='border:1px solid #CBD5E1;padding:6px;background:#FFFFFF;font-size:9pt;color:#475569;'>" & _
        "<b>Source:</b> " & HtmlEsc(CStr(model("sheetName"))) & " | <b>Scope:</b> " & HtmlEsc(CStr(model("scope"))) & _
        " | <b>JQL:</b> " & HtmlEsc(CStr(model("jqlQuery"))) & "</td></tr></table>"

    ' Test Case Roll-Up Table
    h = h & "<p style='color:#1F3864;font-weight:bold;margin:14px 0 4px 0;'>Test-Case Roll-Up (" & model("uniqueCases") & " Cases)</p>" & _
        "<table style='width:100%;border-collapse:collapse;font-size:9pt;'>" & _
        "<tr style='background:#D9E1F2;color:#1F3864;'>" & _
        "<th style='border:1px solid #B4C2D6;padding:5px;text-align:left;'>Jira Key</th>" & _
        "<th style='border:1px solid #B4C2D6;padding:5px;text-align:left;'>Summary</th>" & _
        "<th style='border:1px solid #B4C2D6;padding:5px;text-align:center;'>Files</th>" & _
        "<th style='border:1px solid #B4C2D6;padding:5px;text-align:center;'>Avg Score</th>" & _
        "<th style='border:1px solid #B4C2D6;padding:5px;text-align:left;'>Status</th></tr>"

    For Each keyItem In model("caseOrder")
        Set cDict = model("caseMap")(CStr(keyItem))
        caseStatus = DeriveCaseRollupStatus(cDict)
        caseAvg = IIf(CLng(cDict("scoreCnt")) > 0, Round(CDbl(cDict("scoreSum")) / CLng(cDict("scoreCnt")), 1) & "%", "-")
        h = h & "<tr>" & _
            "<td style='border:1px solid #CBD5E1;padding:5px;'>" & FormatJiraKeyLink(jiraUrl, CStr(cDict("issueKey"))) & "</td>" & _
            "<td style='border:1px solid #CBD5E1;padding:5px;'>" & HtmlEsc(Left$(CStr(cDict("summary")), 110)) & "</td>" & _
            "<td style='border:1px solid #CBD5E1;padding:5px;text-align:center;'>" & cDict("fileCount") & "</td>" & _
            "<td style='border:1px solid #CBD5E1;padding:5px;text-align:center;'><b>" & caseAvg & "</b></td>" & _
            "<td style='border:1px solid #CBD5E1;padding:5px;'>" & FormatVerdictBadge(caseStatus) & "</td></tr>"
    Next keyItem
    h = h & "</table>"

    ' Top Gaps / Action Items (up to 25 rows inline so email stays crisp)
    If model("gaps").Count > 0 Then
        h = h & "<p style='color:#991B1B;font-weight:bold;margin:14px 0 4px 0;'>Action Required / Gaps (" & model("gaps").Count & " Item(s))</p>" & _
            "<table style='width:100%;border-collapse:collapse;font-size:9pt;'>" & _
            "<tr style='background:#FEE2E2;color:#991B1B;'>" & _
            "<th style='border:1px solid #FCA5A5;padding:5px;text-align:left;'>Jira Key</th>" & _
            "<th style='border:1px solid #FCA5A5;padding:5px;text-align:left;'>Evidence File</th>" & _
            "<th style='border:1px solid #FCA5A5;padding:5px;text-align:left;'>Verdict</th>" & _
            "<th style='border:1px solid #FCA5A5;padding:5px;text-align:left;'>Gap / Missing Evidence</th>" & _
            "<th style='border:1px solid #FCA5A5;padding:5px;text-align:left;'>How to Improve (&lt;70%)</th></tr>"

        shownGaps = 0
        For Each rowDict In model("gaps")
            shownGaps = shownGaps + 1
            If shownGaps > 25 Then Exit For
            h = h & "<tr>" & _
                "<td style='border:1px solid #E2E8F0;padding:5px;'>" & FormatJiraKeyLink(jiraUrl, CStr(rowDict("issueKey"))) & "</td>" & _
                "<td style='border:1px solid #E2E8F0;padding:5px;'>" & HtmlEsc(CStr(rowDict("fileName"))) & "</td>" & _
                "<td style='border:1px solid #E2E8F0;padding:5px;'>" & FormatVerdictBadge(CStr(rowDict("verdict"))) & "</td>" & _
                "<td style='border:1px solid #E2E8F0;padding:5px;'>" & HtmlEsc(CStr(rowDict("gaps"))) & "</td>" & _
                "<td style='border:1px solid #E2E8F0;padding:5px;background:#FFFBEB;'>" & HtmlEsc(IIf(CStr(rowDict("improvement")) = "", "-", CStr(rowDict("improvement")))) & "</td></tr>"
        Next rowDict
        h = h & "</table>"
        If model("gaps").Count > 25 Then
            h = h & "<p style='font-size:9pt;color:#64748B;'>Showing first 25 gaps. See attached HTML report for all " & model("gaps").Count & " items.</p>"
        End If
    End If

    h = h & "<p style='margin-top:14px;'>Regards,<br><b>" & HtmlEsc(CStr(model("auditor"))) & "</b></p></div>"
    BuildOutlookSafeEmailHtml = h
End Function

Private Function BuildPlainTextSummary(ByVal model As Object, ByVal SubjectLine As String) As String
    Dim s As String
    s = SubjectLine & vbCrLf & String(60, "-") & vbCrLf & _
        "Readiness    : " & CStr(model("readinessLabel")) & vbCrLf & _
        "Test Cases   : " & model("uniqueCases") & " | Files Audited: " & model("filesAudited") & vbCrLf & _
        "Verdicts     : Relevant=" & model("relCnt") & ", Partial=" & model("partialCnt") & _
        ", Not Relevant=" & model("notRelCnt") & ", No Evidence=" & model("noEvCnt") & vbCrLf & _
        "% Relevant   : " & model("pctRel") & "% | Avg Score: " & model("avgScore") & "%" & vbCrLf & _
        "JQL / Filter : " & CStr(model("jqlQuery")) & vbCrLf
    BuildPlainTextSummary = s
End Function

Private Sub CopyPlainTextToClipboard(ByVal TextToCopy As String)
    On Error Resume Next
    Dim htmlObj As Object
    Set htmlObj = CreateObject("htmlfile")
    htmlObj.ParentWindow.ClipboardData.SetData "text", TextToCopy
    Set htmlObj = Nothing
End Sub

' -----------------------------------------------------------------------------
' Shared HTML / Roll-Up / UTF-8 File Helpers (used by modAuditExport & Email)
' -----------------------------------------------------------------------------
Public Function DeriveCaseRollupStatus(ByVal cDict As Object) As String
    If CLng(cDict("noEvCount")) > 0 And CLng(cDict("fileCount")) = 0 Then
        DeriveCaseRollupStatus = "NO EVIDENCE"
    ElseIf CLng(cDict("relCount")) > 0 And CLng(cDict("notRelCount")) = 0 And CLng(cDict("partialCount")) = 0 Then
        DeriveCaseRollupStatus = "RELEVANT"
    ElseIf CLng(cDict("relCount")) > 0 Or CLng(cDict("partialCount")) > 0 Then
        DeriveCaseRollupStatus = "PARTIALLY RELEVANT"
    Else
        DeriveCaseRollupStatus = "NOT RELEVANT"
    End If
End Function

Public Function FormatVerdictBadge(ByVal Verdict As String) As String
    Dim bg As String
    Dim fg As String
    Select Case UCase$(Trim$(Verdict))
        Case "RELEVANT": bg = "#DCFCE7": fg = "#166534"
        Case "PARTIALLY RELEVANT": bg = "#FEF3C7": fg = "#92400E"
        Case "NOT RELEVANT", "NO EVIDENCE": bg = "#FEE2E2": fg = "#991B1B"
        Case "DOWNLOAD ERROR": bg = "#FED7AA": fg = "#9A3412"
        Case Else: bg = "#E2E8F0": fg = "#475569"
    End Select
    FormatVerdictBadge = "<span class='pill' style='background:" & bg & ";color:" & fg & ";padding:2px 6px;font-weight:bold;'>" & _
                         HtmlEsc(Verdict) & "</span>"
End Function

Public Function FormatJiraKeyLink(ByVal JiraUrl As String, ByVal IssueKey As String) As String
    If Trim$(JiraUrl) <> "" And Trim$(IssueKey) <> "" Then
        FormatJiraKeyLink = "<a href='" & HtmlEsc(JiraUrl & "/browse/" & IssueKey) & _
                            "' style='color:#1D4ED8;font-weight:bold;text-decoration:none;'>" & HtmlEsc(IssueKey) & "</a>"
    Else
        FormatJiraKeyLink = "<b>" & HtmlEsc(IssueKey) & "</b>"
    End If
End Function

Public Function HtmlEsc(ByVal Txt As String) As String
    Dim s As String
    s = Replace$(Txt, "&", "&amp;")
    s = Replace$(s, "<", "&lt;")
    s = Replace$(s, ">", "&gt;")
    s = Replace$(s, """", "&quot;")
    s = Replace$(s, vbCrLf, "<br>")
    s = Replace$(s, vbLf, "<br>")
    HtmlEsc = s
End Function

Public Sub WriteUtf8TextFile(ByVal FilePath As String, ByVal Content As String)
    Dim stm As Object
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "utf-8"
    stm.Open
    stm.WriteText Content
    stm.SaveToFile FilePath, 2
    stm.Close
    Set stm = Nothing
End Sub
