Attribute VB_Name = "modAiConfig"
Option Explicit

' =============================================================================
' modAiConfig - Corporate Internal LLM Configuration & RAM-Only API Key Helper
' Follows OpenAI-compatible /chat/completions convention (e.g. Llama 4 Vision).
' API Key is kept strictly in RAM (masked Windows Security prompt) - never saved.
' =============================================================================

Public Const CFG_AI_ENABLED As String = "B6"       ' Yes / No
Public Const CFG_AI_BASE_URL As String = "B7"      ' e.g. https://llm.your-company.com
Public Const CFG_AI_MODEL As String = "B8"         ' e.g. llama4
Public Const CFG_AI_AUTH_HEADER As String = "B9"   ' Default: Authorization
Public Const CFG_AI_AUTH_SCHEME As String = "B10"  ' Default: Bearer (or blank for raw key)
Public Const CFG_AI_AUTO_REVIEW As String = "B11"  ' Yes = auto-analyze on upload; No = manual batch only

' RAM-Only AI API Key (Never written to worksheet cells)
Public gAiApiKey As String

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
    IsAiReviewEnabled = (UCase$(GetAiConfigText(CFG_AI_ENABLED, "No")) = "YES")
End Function

Public Function IsAiAutoReviewEnabled() As Boolean
    IsAiAutoReviewEnabled = IsAiReviewEnabled() And (UCase$(GetAiConfigText(CFG_AI_AUTO_REVIEW, "Yes")) = "YES")
End Function

' -----------------------------------------------------------------------------
' Build /chat/completions endpoint URL (matches corporate ai-client.js logic)
' -----------------------------------------------------------------------------
Public Function GetAiChatEndpoint() As String
    Dim baseUrl As String
    baseUrl = GetAiConfigText(CFG_AI_BASE_URL, "")
    Do While Len(baseUrl) > 0 And Right$(baseUrl, 1) = "/"
        baseUrl = Left$(baseUrl, Len(baseUrl) - 1)
    Loop
    If baseUrl = "" Then Exit Function
    If LCase$(Right$(baseUrl, 17)) = "/chat/completions" Then
        GetAiChatEndpoint = baseUrl
    Else
        GetAiChatEndpoint = baseUrl & "/chat/completions"
    End If
End Function

' -----------------------------------------------------------------------------
' Prompt for Internal LLM API Key using masked Windows Security dialog (RAM only)
' -----------------------------------------------------------------------------
Public Sub PromptSetAiApiKey()
    Dim endpointUrl As String
    Dim modelName As String
    Dim outLabel As String
    Dim outKey As String

    endpointUrl = GetAiChatEndpoint()
    modelName = GetAiConfigText(CFG_AI_MODEL, "llama4")

    If endpointUrl = "" Or InStr(1, endpointUrl, "your-company.com", vbTextCompare) > 0 Then
        MsgBox "Please enter your corporate AI Base URL in Config!B7 (and Model in Config!B8) first.", _
               vbExclamation, "EvidenceFlow AI Config"
        Exit Sub
    End If

    If ShowWindowsMaskedPrompt( _
        "EvidenceFlow - Internal AI API Key (Masked)", _
        "Endpoint: " & endpointUrl & " (Model: " & modelName & ")" & vbCrLf & _
        "Type any label (e.g. APIKEY) in User name and paste your AI API Key in Password (masked, RAM only).", _
        outLabel, outKey) Then

        If Trim$(outKey) <> "" Then
            gAiApiKey = Trim$(outKey)
            MsgBox "AI API Key saved in RAM for this session.", vbInformation, "EvidenceFlow AI"
        End If
    End If
End Sub

Public Sub ClearAiApiKey()
    gAiApiKey = ""
    MsgBox "AI API Key cleared from memory.", vbInformation, "EvidenceFlow AI"
End Sub

Public Function EnsureAiReady(Optional ByVal promptIfMissing As Boolean = True) As Boolean
    Dim endpointUrl As String
    Dim modelName As String

    EnsureAiReady = False
    endpointUrl = GetAiChatEndpoint()
    modelName = GetAiConfigText(CFG_AI_MODEL, "")

    If endpointUrl = "" Or InStr(1, endpointUrl, "your-company.com", vbTextCompare) > 0 Then
        If promptIfMissing Then
            MsgBox "AI Base URL is not configured in Config!B7.", vbExclamation, "EvidenceFlow AI"
        End If
        Exit Function
    End If

    If modelName = "" Then
        If promptIfMissing Then
            MsgBox "AI Model Name is blank in Config!B8 (e.g. llama4).", vbExclamation, "EvidenceFlow AI"
        End If
        Exit Function
    End If

    If Trim$(gAiApiKey) = "" And promptIfMissing Then
        PromptSetAiApiKey
    End If

    ' Note: some internal gateways allow empty API key on intranet; proceed if URL+Model exist
    EnsureAiReady = True
End Function

' -----------------------------------------------------------------------------
' Base64-encode a binary file on disk for OpenAI-compatible image_url data URI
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
