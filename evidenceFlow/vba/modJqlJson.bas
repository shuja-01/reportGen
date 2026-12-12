Attribute VB_Name = "modJqlJson"
Option Explicit

' =============================================================================
' modJqlJson - String-Aware JSON & Filename Utilities for JQL Evidence Audit
' Handles nested Jira issue JSON objects, attachment arrays, and safe filenames.
' =============================================================================

Public Function ParseJiraIssueObject(ByVal IssueJson As String) As Object
    On Error GoTo ErrHandler
    Dim d As Object
    Dim fieldsPos As Long
    Dim headerPart As String
    Dim fieldsPart As String
    Dim attArrJson As String
    Dim attObjs As Collection
    Dim attObj As Variant
    Dim jiraAtts As New Collection
    Dim att As Object
    Dim fName As String
    Dim contentUrl As String
    Dim fSizeStr As String

    Set d = CreateObject("Scripting.Dictionary")
    fieldsPos = InStr(1, IssueJson, """fields""", vbTextCompare)
    If fieldsPos > 1 Then
        headerPart = Left$(IssueJson, fieldsPos - 1)
    Else
        headerPart = IssueJson
    End If
    fieldsPart = ExtractJsonBalanced(IssueJson, "fields", "{", "}")

    d("id") = ExtractFirstJsonNumberOrString(headerPart, "id")
    d("key") = ExtractFirstJsonString(headerPart, "key")
    d("summary") = ExtractFirstJsonString(fieldsPart, "summary")
    d("description") = ExtractFirstJsonString(fieldsPart, "description")
    d("scenario") = ExtractFirstJsonString(fieldsPart, "customfield_18606")
    d("subScenario") = ExtractFirstJsonString(fieldsPart, "customfield_18608")

    attArrJson = ExtractJsonBalanced(fieldsPart, "attachment", "[", "]")
    If attArrJson <> "" Then
        Set attObjs = SplitTopLevelJsonObjects(attArrJson)
        For Each attObj In attObjs
            fName = ExtractFirstJsonString(CStr(attObj), "filename")
            contentUrl = ExtractFirstJsonString(CStr(attObj), "content")
            fSizeStr = ExtractFirstJsonNumberOrString(CStr(attObj), "size")
            If fName <> "" And contentUrl <> "" Then
                Set att = CreateObject("Scripting.Dictionary")
                att("source") = "Jira Issue"
                att("execId") = "-"
                att("fileId") = ExtractFirstJsonNumberOrString(CStr(attObj), "id")
                att("fileName") = fName
                att("fileSize") = IIf(IsNumeric(fSizeStr), CDbl(Val(fSizeStr)), 0#)
                att("downloadUrl") = contentUrl
                att("isZephyr") = False
                jiraAtts.Add att
            End If
        Next attObj
    End If

    Set d("jiraAttachments") = jiraAtts
    Set ParseJiraIssueObject = d
    Exit Function

ErrHandler:
    Set ParseJiraIssueObject = Nothing
End Function

Public Function ExtractJsonBalanced( _
    ByVal JsonText As String, _
    ByVal KeyName As String, _
    ByVal OpenCh As String, _
    ByVal CloseCh As String _
) As String
    Dim keyPos As Long
    Dim colonPos As Long
    Dim startPos As Long
    Dim i As Long
    Dim ch As String
    Dim inStrFlag As Boolean
    Dim escFlag As Boolean
    Dim depth As Long

    keyPos = InStr(1, JsonText, """" & KeyName & """", vbTextCompare)
    If keyPos = 0 Then Exit Function
    colonPos = InStr(keyPos + Len(KeyName) + 2, JsonText, ":")
    If colonPos = 0 Then Exit Function

    startPos = colonPos + 1
    Do While startPos <= Len(JsonText)
        ch = Mid$(JsonText, startPos, 1)
        If ch <> " " And ch <> vbTab And ch <> vbCr And ch <> vbLf Then Exit Do
        startPos = startPos + 1
    Loop
    If startPos > Len(JsonText) Or Mid$(JsonText, startPos, 1) <> OpenCh Then Exit Function

    depth = 0
    inStrFlag = False
    escFlag = False
    For i = startPos To Len(JsonText)
        ch = Mid$(JsonText, i, 1)
        If inStrFlag Then
            If escFlag Then
                escFlag = False
            ElseIf ch = "\" Then
                escFlag = True
            ElseIf ch = """" Then
                inStrFlag = False
            End If
        Else
            If ch = """" Then
                inStrFlag = True
            ElseIf ch = OpenCh Then
                depth = depth + 1
            ElseIf ch = CloseCh Then
                depth = depth - 1
                If depth = 0 Then
                    ExtractJsonBalanced = Mid$(JsonText, startPos, i - startPos + 1)
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

Public Function SplitTopLevelJsonObjects(ByVal ArrayJson As String) As Collection
    Dim res As New Collection
    Dim i As Long
    Dim ch As String
    Dim inStrFlag As Boolean
    Dim escFlag As Boolean
    Dim depth As Long
    Dim objStart As Long

    inStrFlag = False
    escFlag = False
    depth = 0
    objStart = 0

    For i = 1 To Len(ArrayJson)
        ch = Mid$(ArrayJson, i, 1)
        If inStrFlag Then
            If escFlag Then
                escFlag = False
            ElseIf ch = "\" Then
                escFlag = True
            ElseIf ch = """" Then
                inStrFlag = False
            End If
        Else
            If ch = """" Then
                inStrFlag = True
            ElseIf ch = "{" Then
                If depth = 0 Then objStart = i
                depth = depth + 1
            ElseIf ch = "}" Then
                depth = depth - 1
                If depth = 0 And objStart > 0 Then
                    res.Add Mid$(ArrayJson, objStart, i - objStart + 1)
                    objStart = 0
                End If
            End If
        End If
    Next i

    Set SplitTopLevelJsonObjects = res
End Function

Public Function ExtractFirstJsonNumberOrString(ByVal JsonText As String, ByVal KeyName As String) As String
    Dim sVal As String
    sVal = ExtractFirstJsonString(JsonText, KeyName)
    If sVal <> "" Then
        ExtractFirstJsonNumberOrString = sVal
        Exit Function
    End If

    Dim keyPos As Long
    Dim colonPos As Long
    Dim p As Long
    Dim endPos As Long
    Dim ch As String

    keyPos = InStr(1, JsonText, """" & KeyName & """", vbTextCompare)
    If keyPos = 0 Then Exit Function
    colonPos = InStr(keyPos + Len(KeyName) + 2, JsonText, ":")
    If colonPos = 0 Then Exit Function

    p = colonPos + 1
    Do While p <= Len(JsonText) And (Mid$(JsonText, p, 1) = " " Or Mid$(JsonText, p, 1) = vbTab)
        p = p + 1
    Loop
    endPos = p
    Do While endPos <= Len(JsonText)
        ch = Mid$(JsonText, endPos, 1)
        If (ch >= "0" And ch <= "9") Or ch = "-" Then
            endPos = endPos + 1
        Else
            Exit Do
        End If
    Loop
    If endPos > p Then ExtractFirstJsonNumberOrString = Mid$(JsonText, p, endPos - p)
End Function

Public Function SanitizeSafeFileName(ByVal RawName As String) As String
    Dim s As String
    Dim badChars As Variant
    Dim c As Variant
    s = Trim$(RawName)
    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For Each c In badChars
        s = Replace$(s, CStr(c), "_")
    Next c
    If s = "" Then s = "evidence_file.bin"
    If Len(s) > 120 Then
        Dim ext As String
        ext = GetFileExtension(s)
        s = Left$(s, 110) & IIf(ext <> "", "." & ext, "")
    End If
    SanitizeSafeFileName = s
End Function

Public Function UrlEncodeComponent(ByVal Txt As String) As String
    Dim i As Long
    Dim ch As String
    Dim code As Long
    Dim outStr As String
    For i = 1 To Len(Txt)
        ch = Mid$(Txt, i, 1)
        code = Asc(ch)
        If (code >= 48 And code <= 57) Or (code >= 65 And code <= 90) Or (code >= 97 And code <= 122) _
           Or ch = "-" Or ch = "_" Or ch = "." Or ch = "~" Then
            outStr = outStr & ch
        Else
            outStr = outStr & "%" & Right$("0" & Hex$(code), 2)
        End If
    Next i
    UrlEncodeComponent = outStr
End Function

' -----------------------------------------------------------------------------
' Detect whether a user query uses Zephyr ZQL-only execution fields
' -----------------------------------------------------------------------------
Public Function IsLikelyZqlQuery(ByVal QueryText As String) As Boolean
    Dim q As String
    Dim tokens As Variant
    Dim tok As Variant
    q = " " & LCase$(QueryText) & " "
    tokens = Array( _
        "cycleid", "cyclename", "executionstatus", "executedby", _
        "executedon", "foldername", "folderid", "executionworkflowstatus", _
        "assignedto" _
    )
    For Each tok In tokens
        If InStr(1, q, CStr(tok), vbTextCompare) > 0 Then
            IsLikelyZqlQuery = True
            Exit Function
        End If
    Next tok
    IsLikelyZqlQuery = False
End Function

' -----------------------------------------------------------------------------
' Extract a top-level (depth = 1) string or numeric value from a JSON object
' Prevents colliding with nested "status": {"id": 1} when reading execution "id"
' -----------------------------------------------------------------------------
Public Function ExtractTopLevelJsonScalar(ByVal ObjJson As String, ByVal KeyName As String) As String
    Dim i As Long
    Dim ch As String
    Dim inStrFlag As Boolean
    Dim escFlag As Boolean
    Dim depth As Long
    Dim keyToken As String
    Dim tokenLen As Long
    Dim p As Long
    Dim endPos As Long
    Dim outVal As String

    keyToken = """" & KeyName & """"
    tokenLen = Len(keyToken)
    depth = 0
    inStrFlag = False
    escFlag = False

    For i = 1 To Len(ObjJson)
        ch = Mid$(ObjJson, i, 1)
        If inStrFlag Then
            If escFlag Then
                escFlag = False
            ElseIf ch = "\" Then
                escFlag = True
            ElseIf ch = """" Then
                inStrFlag = False
            End If
        Else
            If ch = "{" Or ch = "[" Then
                depth = depth + 1
            ElseIf ch = "}" Or ch = "]" Then
                depth = depth - 1
            ElseIf ch = """" Then
                If depth = 1 And StrComp(Mid$(ObjJson, i, tokenLen), keyToken, vbTextCompare) = 0 Then
                    p = i + tokenLen
                    Do While p <= Len(ObjJson) And (Mid$(ObjJson, p, 1) = " " Or Mid$(ObjJson, p, 1) = vbTab)
                        p = p + 1
                    Loop
                    If p <= Len(ObjJson) And Mid$(ObjJson, p, 1) = ":" Then
                        p = p + 1
                        Do While p <= Len(ObjJson) And (Mid$(ObjJson, p, 1) = " " Or Mid$(ObjJson, p, 1) = vbTab)
                            p = p + 1
                        Loop
                        If p <= Len(ObjJson) Then
                            If Mid$(ObjJson, p, 1) = """" Then
                                ExtractTopLevelJsonScalar = ExtractFirstJsonString(Mid$(ObjJson, i), KeyName)
                                Exit Function
                            Else
                                endPos = p
                                Do While endPos <= Len(ObjJson)
                                    ch = Mid$(ObjJson, endPos, 1)
                                    If (ch >= "0" And ch <= "9") Or ch = "-" Or ch = "." Then
                                        endPos = endPos + 1
                                    Else
                                        Exit Do
                                    End If
                                Loop
                                outVal = Mid$(ObjJson, p, endPos - p)
                                If outVal <> "" Then
                                    ExtractTopLevelJsonScalar = outVal
                                    Exit Function
                                End If
                            End If
                        End If
                    End If
                End If
                inStrFlag = True
            End If
        End If
    Next i
End Function

' -----------------------------------------------------------------------------
' Extract actionable IMPROVEMENT advice from structured AI reply (for Score < 70)
' Kept outside modAiConfig so corporate hardcoded AI credentials stay untouched.
' -----------------------------------------------------------------------------
Public Function ExtractImprovementAdvice( _
    ByVal AiContent As String, _
    ByVal ScoreVal As Long, _
    ByVal GapsText As String _
) As String
    Dim lines() As String
    Dim i As Long
    Dim ln As String
    Dim uLn As String
    Dim tip As String

    If ScoreVal >= 70 Then
        ExtractImprovementAdvice = "-"
        Exit Function
    End If

    AiContent = Replace$(Replace$(AiContent, vbCrLf, vbLf), vbCr, vbLf)
    lines = Split(AiContent, vbLf)
    For i = LBound(lines) To UBound(lines)
        ln = Replace$(Trim$(lines(i)), "**", "")
        uLn = UCase$(ln)
        If Left$(uLn, 12) = "IMPROVEMENT:" Then
            tip = Trim$(Mid$(ln, 13))
            Exit For
        End If
    Next i

    If tip = "" Or UCase$(tip) = "NONE" Or UCase$(tip) = "N/A" Then
        If Trim$(GapsText) <> "" And UCase$(Trim$(GapsText)) <> "NONE" Then
            tip = "Capture and attach evidence specifically covering: " & Trim$(GapsText)
        Else
            tip = "Attach clearer screenshots, logs, or data showing each expected test step and output."
        End If
    End If

    ExtractImprovementAdvice = tip
End Function
