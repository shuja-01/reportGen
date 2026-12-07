Attribute VB_Name = "modAiConfig"
Option Explicit

' =============================================================================
' modAiConfig - Admin-Configured Internal Corporate LLM Settings
'
' ADMIN SETUP (Do this ONCE on your office laptop before sharing workbook):
'   1. Replace ADMIN_AI_BASE_URL, ADMIN_AI_MODEL, and ADMIN_AI_API_KEY below
'      with your internal corporate LLM values.
'   2. In VBA Editor, go to Tools -> VBAProject Properties -> Protection ->
'      check "Lock project for viewing" and set a password, then save .xlsm.
'   -> End-user testers will NEVER see or be asked for the AI API key!
' =============================================================================

Private Const ADMIN_AI_ENABLED As Boolean = True
Private Const ADMIN_AI_BASE_URL As String = "https://llm.your-company.com"
Private Const ADMIN_AI_MODEL As String = "llama4"
Private Const ADMIN_AI_API_KEY As String = "PASTE_YOUR_INTERNAL_LLM_API_KEY_HERE"
Private Const ADMIN_AI_AUTH_HEADER As String = "Authorization"
Private Const ADMIN_AI_AUTH_SCHEME As String = "Bearer"
Private Const ADMIN_AI_AUTO_REVIEW As Boolean = True
' Set True if your internal corporate LLM uses a private CA cert (e.g. internal-ca.pem)
' not installed in Windows Trusted Root store. Set False if installed in certmgr.msc.
Private Const ADMIN_AI_TRUST_INTERNAL_CA As Boolean = True

' Optional Config worksheet cells (fallback / toggle if admin leaves defaults)
Public Const CFG_AI_ENABLED As String = "B6"       ' Yes / No (optional override)
Public Const CFG_AI_BASE_URL As String = "B7"      ' Optional Base URL override
Public Const CFG_AI_MODEL As String = "B8"         ' Optional Model override
Public Const CFG_AI_AUTO_REVIEW As String = "B9"   ' Yes / No (optional override)

Public Function GetAiConfigText(ByVal cellAddr As String, Optional ByVal defaultVal As String = "") As String
    On Error GoTo ErrHandler
    Dim v As String
    v = Trim$(CStr(ThisWorkbook.Worksheets(SHEET_CONFIG).Range(cellAddr).Value))
    If v = "" Then GetAiConfigText = defaultVal Else GetAiConfigText = v
    Exit Function
ErrHandler:
    GetAiConfigText = defaultVal
End Function

Public Function IsAiReviewEnabled() As Boolean
    Dim sheetVal As String
    sheetVal = UCase$(GetAiConfigText(CFG_AI_ENABLED, ""))
    If sheetVal = "NO" Then
        IsAiReviewEnabled = False
    ElseIf sheetVal = "YES" Then
        IsAiReviewEnabled = True
    Else
        IsAiReviewEnabled = ADMIN_AI_ENABLED
    End If
End Function

Public Function IsAiAutoReviewEnabled() As Boolean
    If Not IsAiReviewEnabled() Then Exit Function
    Dim sheetVal As String
    sheetVal = UCase$(GetAiConfigText(CFG_AI_AUTO_REVIEW, ""))
    If sheetVal = "NO" Then
        IsAiAutoReviewEnabled = False
    ElseIf sheetVal = "YES" Then
        IsAiAutoReviewEnabled = True
    Else
        IsAiAutoReviewEnabled = ADMIN_AI_AUTO_REVIEW
    End If
End Function

' -----------------------------------------------------------------------------
' 1-Click User Toggle for AI Relevance Check (ON <-> OFF)
' Updates Config!B6 & B9 and syncs button label/color across all sheets!
' -----------------------------------------------------------------------------
Public Sub ToggleAiRelevanceCheck()
    On Error GoTo ErrHandler
    Dim newEnabled As Boolean
    Dim wsCfg As Worksheet

    newEnabled = Not IsAiAutoReviewEnabled()
    Set wsCfg = ThisWorkbook.Worksheets(SHEET_CONFIG)
    wsCfg.Range(CFG_AI_ENABLED).Value = IIf(newEnabled, "Yes", "No")
    wsCfg.Range(CFG_AI_AUTO_REVIEW).Value = IIf(newEnabled, "Yes", "No")

    SyncAiToggleButtons
    Application.StatusBar = "EvidenceFlow: AI Relevance Check turned " & IIf(newEnabled, "ON", "OFF")
    Exit Sub

ErrHandler:
    MsgBox "Could not toggle AI Relevance Check: " & Err.Description, vbExclamation, "EvidenceFlow AI"
End Sub

Public Sub SetAiRelevanceState(ByVal enableAi As Boolean)
    On Error Resume Next
    Dim wsCfg As Worksheet
    Set wsCfg = ThisWorkbook.Worksheets(SHEET_CONFIG)
    If Not wsCfg Is Nothing Then
        wsCfg.Range(CFG_AI_ENABLED).Value = IIf(enableAi, "Yes", "No")
        wsCfg.Range(CFG_AI_AUTO_REVIEW).Value = IIf(enableAi, "Yes", "No")
    End If
    SyncAiToggleButtons
End Sub

Public Sub SyncAiToggleButtons()
    On Error Resume Next
    Dim isOn As Boolean
    Dim captionTxt As String
    Dim bgCol As Long
    Dim sheetNames As Variant
    Dim sName As Variant
    Dim ws As Worksheet
    Dim shp As Shape

    isOn = IsAiAutoReviewEnabled()
    captionTxt = IIf(isOn, "AI Check: ON", "AI Check: OFF")
    bgCol = IIf(isOn, RGB(22, 128, 60), RGB(100, 116, 139))

    sheetNames = Array(SHEET_UPLOAD, SHEET_MANUAL, SHEET_AI)
    For Each sName In sheetNames
        Set ws = ThisWorkbook.Worksheets(CStr(sName))
        If Not ws Is Nothing Then
            For Each shp In ws.Shapes
                If shp.Name = "btnAiToggle" Then
                    shp.Fill.ForeColor.RGB = bgCol
                    shp.TextFrame2.TextRange.Text = captionTxt
                End If
            Next shp
        End If
        Set ws = Nothing
    Next sName
End Sub

' -----------------------------------------------------------------------------
' Run via Alt+F8 anytime to add/refresh the 1-click AI Check ON/OFF toggle on
' EvidenceUpload, ManualExecution, and AIAnalysis without resetting any data!
' -----------------------------------------------------------------------------
Public Sub AddAiToggleButtons()
    On Error GoTo ErrHandler
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SHEET_UPLOAD)
    On Error GoTo ErrHandler
    If Not ws Is Nothing Then
        PlaceToggleButtonOnSheet ws, ws.Range("I14").Left, ws.Range("I14").Top, 165, 26
    End If

    Set ws = Nothing
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SHEET_MANUAL)
    On Error GoTo ErrHandler
    If Not ws Is Nothing Then
        PlaceToggleButtonOnSheet ws, 837, ws.Range("A12").Top, 125, 28
    End If

    Set ws = Nothing
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SHEET_AI)
    On Error GoTo ErrHandler
    If Not ws Is Nothing Then
        PlaceToggleButtonOnSheet ws, 860, ws.Range("A3").Top + 4, 120, 26
    End If

    SyncAiToggleButtons
    MsgBox "1-click 'AI Check: ON / OFF' toggle button added to EvidenceUpload, ManualExecution, and AIAnalysis!", _
           vbInformation, "EvidenceFlow AI Toggle"
    Exit Sub

ErrHandler:
    MsgBox "Error adding AI toggle buttons: " & Err.Description, vbExclamation, "EvidenceFlow AI"
End Sub

Public Sub PlaceToggleButtonOnSheet( _
    ByVal ws As Worksheet, ByVal lPos As Double, ByVal tPos As Double, _
    ByVal w As Double, ByVal h As Double _
)
    On Error Resume Next
    ws.Shapes("btnAiToggle").Delete
    On Error GoTo 0

    Dim shp As Shape
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, lPos, tPos, w, h)
    With shp
        .Name = "btnAiToggle"
        .Line.Visible = msoFalse
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .TextFrame2.TextRange.Font.Bold = msoTrue
        .TextFrame2.TextRange.Font.Size = 9.5
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .OnAction = "ToggleAiRelevanceCheck"
    End With
End Sub

Public Function GetAiBaseUrl() As String
    Dim urlVal As String
    urlVal = Trim$(ADMIN_AI_BASE_URL)
    If urlVal = "" Or InStr(1, urlVal, "your-company.com", vbTextCompare) > 0 Then
        urlVal = GetAiConfigText(CFG_AI_BASE_URL, "")
    End If
    Do While Len(urlVal) > 0 And Right$(urlVal, 1) = "/"
        urlVal = Left$(urlVal, Len(urlVal) - 1)
    Loop
    GetAiBaseUrl = urlVal
End Function

Public Function GetAiChatEndpoint() As String
    Dim baseUrl As String
    baseUrl = GetAiBaseUrl()
    If baseUrl = "" Then Exit Function
    If LCase$(Right$(baseUrl, 17)) = "/chat/completions" Then
        GetAiChatEndpoint = baseUrl
    Else
        GetAiChatEndpoint = baseUrl & "/chat/completions"
    End If
End Function

Public Function GetAiModelName() As String
    Dim m As String
    m = Trim$(ADMIN_AI_MODEL)
    If m = "" Then m = GetAiConfigText(CFG_AI_MODEL, "llama4")
    GetAiModelName = m
End Function

Public Function GetAiApiKey() As String
    Dim k As String
    k = Trim$(ADMIN_AI_API_KEY)
    If k = "PASTE_YOUR_INTERNAL_LLM_API_KEY_HERE" Then k = ""
    GetAiApiKey = k
End Function

Public Function GetAiAuthHeader() As String
    If Trim$(ADMIN_AI_AUTH_HEADER) <> "" Then
        GetAiAuthHeader = Trim$(ADMIN_AI_AUTH_HEADER)
    Else
        GetAiAuthHeader = "Authorization"
    End If
End Function

Public Function GetAiAuthScheme() As String
    GetAiAuthScheme = Trim$(ADMIN_AI_AUTH_SCHEME)
End Function

Public Function EnsureAiReady(Optional ByVal showMessageOnFail As Boolean = True) As Boolean
    Dim endpointUrl As String
    Dim modelName As String

    EnsureAiReady = False
    endpointUrl = GetAiChatEndpoint()
    modelName = GetAiModelName()

    If endpointUrl = "" Or InStr(1, endpointUrl, "your-company.com", vbTextCompare) > 0 Then
        If showMessageOnFail Then
            MsgBox "AI Base URL is still a placeholder." & vbCrLf & vbCrLf & _
                   "Open VBA Editor (Alt+F11) -> modAiConfig -> set ADMIN_AI_BASE_URL, ADMIN_AI_MODEL, and ADMIN_AI_API_KEY.", _
                   vbExclamation, "EvidenceFlow AI Setup Needed"
        End If
        Exit Function
    End If

    If modelName = "" Then
        If showMessageOnFail Then
            MsgBox "ADMIN_AI_MODEL is blank in modAiConfig.", vbExclamation, "EvidenceFlow AI Setup Needed"
        End If
        Exit Function
    End If

    If Trim$(ADMIN_AI_API_KEY) = "PASTE_YOUR_INTERNAL_LLM_API_KEY_HERE" Then
        If showMessageOnFail Then
            MsgBox "AI API Key is not set yet." & vbCrLf & vbCrLf & _
                   "Open VBA Editor (Alt+F11) -> modAiConfig -> paste your token into ADMIN_AI_API_KEY (leave empty string """" only if your internal LLM needs no key).", _
                   vbExclamation, "EvidenceFlow AI Setup Needed"
        End If
        Exit Function
    End If

    EnsureAiReady = True
End Function

Public Sub ConfigureAiWinHttp(ByVal http As Object)
    On Error Resume Next
    ' WinHttpRequestOption_SecureProtocols (9) = TLS 1.2 (2048)
    http.Option(9) = 2048
    ' WinHttpRequestOption_SslErrorIgnoreFlags (4) = 13056 (&H3300) for internal corporate CA
    If ADMIN_AI_TRUST_INTERNAL_CA Then
        http.Option(4) = 13056
    End If
    On Error GoTo 0
End Sub

' -----------------------------------------------------------------------------
' Quick 1-Click AI Gateway Connectivity Check (for Admin Verification)
' -----------------------------------------------------------------------------
Public Sub TestAiConnection()
    On Error GoTo ErrHandler

    If Not EnsureAiReady(True) Then Exit Sub

    Dim endpointUrl As String
    Dim modelName As String
    Dim apiKey As String
    Dim authHdr As String
    Dim authSch As String
    Dim http As Object
    Dim body As String
    Dim replyText As String

    endpointUrl = GetAiChatEndpoint()
    modelName = GetAiModelName()
    apiKey = GetAiApiKey()
    authHdr = GetAiAuthHeader()
    authSch = GetAiAuthScheme()

    body = "{""model"":""" & EscapeManualJson(modelName) & """,""temperature"":0.01," & _
           """messages"":[{""role"":""user"",""content"":""Reply with exactly: AI_OK""}]}"

    Application.StatusBar = "Testing AI connection to " & endpointUrl & "..."
    DoEvents

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    ConfigureAiWinHttp http
    http.SetTimeouts 15000, 15000, 45000, 45000
    http.Open "POST", endpointUrl, False
    http.setRequestHeader "Accept", "application/json"
    http.setRequestHeader "Content-Type", "application/json"
    If apiKey <> "" Then
        If authSch <> "" Then
            http.setRequestHeader authHdr, authSch & " " & apiKey
        Else
            http.setRequestHeader authHdr, apiKey
        End If
    End If
    http.Send body

    Application.StatusBar = False
    If http.Status = 200 Then
        replyText = ExtractFirstJsonString(http.ResponseText, "content")
        MsgBox "AI Connection Successful! (HTTP 200)" & vbCrLf & vbCrLf & _
               "Endpoint: " & endpointUrl & vbCrLf & _
               "Model   : " & modelName & vbCrLf & _
               "Reply   : " & Left$(replyText, 120), vbInformation, "EvidenceFlow AI Connected"
    Else
        MsgBox "AI Connection Failed (HTTP " & http.Status & ")" & vbCrLf & vbCrLf & _
               "Endpoint: " & endpointUrl & vbCrLf & _
               "Response: " & Left$(http.ResponseText, 300), vbCritical, "EvidenceFlow AI Error"
    End If

    Set http = Nothing
    Exit Sub

ErrHandler:
    Application.StatusBar = False
    Set http = Nothing
    MsgBox "AI Connection Error: " & Err.Description, vbCritical, "EvidenceFlow AI Error"
End Sub

' -----------------------------------------------------------------------------
' Base64-encode a binary image file for OpenAI-compatible image_url data URI
' -----------------------------------------------------------------------------
Public Function EncodeFileToBase64(ByVal FilePath As String) As String
    On Error GoTo ErrHandler
    Dim stm As Object
    Dim bytes() As Byte
    Dim xmlDoc As Object
    Dim xmlNode As Object

    If Dir$(FilePath) = "" Then Exit Function
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1
    stm.Open
    stm.LoadFromFile FilePath
    bytes = stm.Read
    stm.Close
    Set stm = Nothing

    Set xmlDoc = CreateObject("MSXML2.DOMDocument")
    Set xmlNode = xmlDoc.createElement("b64")
    xmlNode.DataType = "bin.base64"
    xmlNode.nodeTypedValue = bytes
    EncodeFileToBase64 = Replace$(Replace$(xmlNode.text, vbCr, ""), vbLf, "")

CleanExit:
    Set xmlNode = Nothing
    Set xmlDoc = Nothing
    Set stm = Nothing
    Exit Function
ErrHandler:
    EncodeFileToBase64 = ""
    Resume CleanExit
End Function

Public Function IsReviewableImageFile(ByVal FilePath As String) As Boolean
    Dim ext As String
    ext = LCase$(Mid$(FilePath, InStrRev(FilePath, ".") + 1))
    Select Case ext
        Case "jpg", "jpeg", "png", "bmp", "gif", "webp"
            IsReviewableImageFile = True
        Case Else
            IsReviewableImageFile = False
    End Select
End Function

Public Function GetImageMimeType(ByVal FilePath As String) As String
    Dim ext As String
    ext = LCase$(Mid$(FilePath, InStrRev(FilePath, ".") + 1))
    Select Case ext
        Case "jpg", "jpeg": GetImageMimeType = "image/jpeg"
        Case "png": GetImageMimeType = "image/png"
        Case "gif": GetImageMimeType = "image/gif"
        Case "webp": GetImageMimeType = "image/webp"
        Case Else: GetImageMimeType = "image/png"
    End Select
End Function

' -----------------------------------------------------------------------------
' Parse the 5-line structured AI reply cleanly
' -----------------------------------------------------------------------------
Public Sub ParseStructuredAiReply( _
    ByVal aiContent As String, _
    ByRef OutVerdict As String, _
    ByRef OutScore As Long, _
    ByRef OutMatchedSteps As String, _
    ByRef OutReason As String, _
    ByRef OutGaps As String _
)
    Dim lines() As String
    Dim i As Long
    Dim ln As String
    Dim upperLn As String
    Dim rawScore As String

    OutVerdict = "REVIEWED"
    OutScore = 0
    OutMatchedSteps = "See Reason"
    OutReason = Left$(Replace$(aiContent, vbCrLf, " | "), 350)
    OutGaps = ""

    aiContent = Replace$(aiContent, vbCrLf, vbLf)
    aiContent = Replace$(aiContent, vbCr, vbLf)
    lines = Split(aiContent, vbLf)

    For i = LBound(lines) To UBound(lines)
        ln = Replace$(Trim$(lines(i)), "**", "")
        upperLn = UCase$(ln)
        If Left$(upperLn, 8) = "VERDICT:" Then
            OutVerdict = NormalizeVerdict(Trim$(Mid$(ln, 9)))
        ElseIf Left$(upperLn, 6) = "SCORE:" Then
            rawScore = ExtractFirstInteger(Trim$(Mid$(ln, 7)))
            If IsNumeric(rawScore) Then
                OutScore = CLng(rawScore)
                If OutScore < 0 Then OutScore = 0
                If OutScore > 100 Then OutScore = 100
            End If
        ElseIf Left$(upperLn, 14) = "MATCHED_STEPS:" Then
            OutMatchedSteps = Trim$(Mid$(ln, 15))
        ElseIf Left$(upperLn, 7) = "REASON:" Then
            OutReason = Trim$(Mid$(ln, 8))
        ElseIf Left$(upperLn, 5) = "GAPS:" Then
            OutGaps = Trim$(Mid$(ln, 6))
        End If
    Next i
End Sub

Private Function NormalizeVerdict(ByVal rawText As String) As String
    Dim u As String
    u = UCase$(Trim$(rawText))
    If InStr(1, u, "NOT RELEVANT") > 0 Then
        NormalizeVerdict = "NOT RELEVANT"
    ElseIf InStr(1, u, "PARTIAL") > 0 Then
        NormalizeVerdict = "PARTIALLY RELEVANT"
    ElseIf InStr(1, u, "RELEVANT") > 0 Then
        NormalizeVerdict = "RELEVANT"
    Else
        NormalizeVerdict = Left$(u, 25)
    End If
End Function

Private Function ExtractFirstInteger(ByVal s As String) As String
    Dim i As Long
    Dim ch As String
    Dim digits As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "#" Then
            digits = digits & ch
        ElseIf digits <> "" Then
            Exit For
        End If
    Next i
    ExtractFirstInteger = digits
End Function
