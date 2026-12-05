Attribute VB_Name = "modAuth"
Option Explicit

' =============================================================================
' modAuth - Base64 Encoding, Masked Windows Security Login & Jira Verification
' Uses native Windows CredUIPromptForWindowsCredentialsW (credui.dll) for a
' masked password dialog (****) with zero .frm/.frx dependency (32 & 64-bit).
' =============================================================================

Private Const CREDUIWIN_GENERIC As Long = &H1
Private Const ERROR_SUCCESS As Long = 0
Private Const ERROR_CANCELLED As Long = 1223

#If VBA7 Then
    Private Type CREDUI_INFO
        cbSize As Long
        hwndParent As LongPtr
        pszMessageText As LongPtr
        pszCaptionText As LongPtr
        hbmBanner As LongPtr
    End Type

    Private Declare PtrSafe Function CredUIPromptForWindowsCredentialsW Lib "credui.dll" ( _
        ByRef pUiInfo As CREDUI_INFO, _
        ByVal dwAuthError As Long, _
        ByRef pulAuthPackage As Long, _
        ByVal pvInAuthBuffer As LongPtr, _
        ByVal ulInAuthBufferSize As Long, _
        ByRef ppvOutAuthBuffer As LongPtr, _
        ByRef pulOutAuthBufferSize As Long, _
        ByRef pfSave As Long, _
        ByVal dwFlags As Long _
    ) As Long

    Private Declare PtrSafe Function CredUnPackAuthenticationBufferW Lib "credui.dll" ( _
        ByVal dwFlags As Long, _
        ByVal pAuthBuffer As LongPtr, _
        ByVal cbAuthBuffer As Long, _
        ByVal pszUserName As LongPtr, _
        ByRef pcchMaxUserName As Long, _
        ByVal pszDomainName As LongPtr, _
        ByRef pcchMaxDomainName As Long, _
        ByVal pszPassword As LongPtr, _
        ByRef pcchMaxPassword As Long _
    ) As Long

    Private Declare PtrSafe Sub CoTaskMemFree Lib "ole32.dll" ( _
        ByVal pv As LongPtr _
    )
    Private Declare PtrSafe Function GetForegroundWindow Lib "user32.dll" () As LongPtr
#Else
    Private Type CREDUI_INFO
        cbSize As Long
        hwndParent As Long
        pszMessageText As Long
        pszCaptionText As Long
        hbmBanner As Long
    End Type

    Private Declare Function CredUIPromptForWindowsCredentialsW Lib "credui.dll" ( _
        ByRef pUiInfo As CREDUI_INFO, _
        ByVal dwAuthError As Long, _
        ByRef pulAuthPackage As Long, _
        ByVal pvInAuthBuffer As Long, _
        ByVal ulInAuthBufferSize As Long, _
        ByRef ppvOutAuthBuffer As Long, _
        ByRef pulOutAuthBufferSize As Long, _
        ByRef pfSave As Long, _
        ByVal dwFlags As Long _
    ) As Long

    Private Declare Function CredUnPackAuthenticationBufferW Lib "credui.dll" ( _
        ByVal dwFlags As Long, _
        ByVal pAuthBuffer As Long, _
        ByVal cbAuthBuffer As Long, _
        ByVal pszUserName As Long, _
        ByRef pcchMaxUserName As Long, _
        ByVal pszDomainName As Long, _
        ByRef pcchMaxDomainName As Long, _
        ByVal pszPassword As Long, _
        ByRef pcchMaxPassword As Long _
    ) As Long

    Private Declare Sub CoTaskMemFree Lib "ole32.dll" ( _
        ByVal pv As Long _
    )
    Private Declare Function GetForegroundWindow Lib "user32.dll" () As Long
#End If

Public Function EncodeBase64(ByVal plainText As String) As String
    On Error GoTo ErrHandler
    Dim arrData() As Byte
    Dim objXML As Object
    Dim objNode As Object

    arrData = StrConv(plainText, vbFromUnicode)
    Set objXML = CreateObject("MSXML2.DOMDocument")
    Set objNode = objXML.createElement("b64")
    objNode.DataType = "bin.base64"
    objNode.nodeTypedValue = arrData

    EncodeBase64 = Replace$(Replace$(objNode.Text, vbCr, ""), vbLf, "")

CleanExit:
    Set objNode = Nothing
    Set objXML = Nothing
    Exit Function
ErrHandler:
    EncodeBase64 = ""
    Resume CleanExit
End Function

' -----------------------------------------------------------------------------
' Build Authorization header value for active session (Basic or Bearer PAT)
' -----------------------------------------------------------------------------
Public Function BuildAuthHeaderValue() As String
    Dim mode As String
    mode = LCase$(Trim$(gAuthType))
    If mode = "" Then mode = LCase$(GetConfigValue(CFG_AUTH_TYPE, "Basic"))

    If InStr(1, mode, "bearer", vbTextCompare) > 0 Or InStr(1, mode, "pat", vbTextCompare) > 0 Then
        BuildAuthHeaderValue = "Bearer " & gSecret
    Else
        BuildAuthHeaderValue = "Basic " & EncodeBase64(gUsername & ":" & gSecret)
    End If
End Function

' -----------------------------------------------------------------------------
' Validate credentials against GET /rest/api/latest/myself
' -----------------------------------------------------------------------------
Public Function ValidateJiraLogin(Optional ByVal showMessageOnFail As Boolean = True) As Boolean
    On Error GoTo ErrHandler
    Dim jiraUrl As String
    Dim respStatus As Long
    Dim respText As String
    Dim displayName As String

    ValidateJiraLogin = False
    jiraUrl = GetJiraBaseUrl()
    If jiraUrl = "" Then
        If showMessageOnFail Then
            MsgBox "Please enter your Jira Base URL in Config!" & CFG_JIRA_URL & " first.", vbExclamation, "Bulk Evidence Uploader"
        End If
        Exit Function
    End If

    If Trim$(gSecret) = "" Then
        If showMessageOnFail Then
            MsgBox "Credentials are empty. Please click '1. Login to Jira' first.", vbExclamation, "Bulk Evidence Uploader"
        End If
        Exit Function
    End If

    If LCase$(Trim$(gAuthType)) <> "bearer" And Trim$(gUsername) = "" Then
        If showMessageOnFail Then
            MsgBox "Username is required for Basic authentication.", vbExclamation, "Bulk Evidence Uploader"
        End If
        Exit Function
    End If

    respStatus = HttpJsonRequest("GET", jiraUrl & "/rest/api/latest/myself", "", respText, 2)
    If respStatus = 200 Then
        displayName = ExtractJsonString(respText, "displayName")
        If displayName = "" Then displayName = ExtractJsonString(respText, "name")
        If displayName = "" Then displayName = gUsername

        gDisplayName = displayName
        gLoggedIn = True
        ValidateJiraLogin = True
        WriteRunLog "AUTH", "INFO", "Connected to Jira as " & gDisplayName & " (" & gAuthType & ")"
        Exit Function
    End If

    gLoggedIn = False
    WriteRunLog "AUTH", "ERROR", "Jira login failed (HTTP " & respStatus & "): " & Left$(respText, 300)
    If showMessageOnFail Then
        MsgBox "Jira login failed (HTTP " & respStatus & ")." & vbCrLf & vbCrLf & _
               "Check Jira Base URL, Auth Type (Basic vs Bearer), and credentials.", vbCritical, "Login Failed"
    End If
    Exit Function

ErrHandler:
    gLoggedIn = False
    WriteRunLog "AUTH", "ERROR", "Login exception: " & Err.Description
    If showMessageOnFail Then
        MsgBox "Unable to connect to Jira: " & Err.Description, vbCritical, "Connection Error"
    End If
End Function

' -----------------------------------------------------------------------------
' Ensure an active Jira session exists; prompts if not yet logged in
' -----------------------------------------------------------------------------
Public Function EnsureJiraLogin() As Boolean
    If gLoggedIn And Trim$(gSecret) <> "" Then
        EnsureJiraLogin = True
        Exit Function
    End If
    EnsureJiraLogin = PromptAndLoginJira()
End Function

' -----------------------------------------------------------------------------
' Show native Windows Security credential dialog (password is masked as ****)
' -----------------------------------------------------------------------------
Private Function ShowMaskedCredentialDialog( _
    ByVal captionText As String, _
    ByVal messageText As String, _
    ByRef outUser As String, _
    ByRef outPassword As String _
) As Boolean
    On Error GoTo ErrHandler

    Dim uiInfo As CREDUI_INFO
    Dim authPackage As Long
    Dim outBufSize As Long
    Dim saveFlag As Long
    Dim apiRes As Long
    Dim unpackOk As Long
    Dim userBuf As String
    Dim domainBuf As String
    Dim passBuf As String
    Dim userLen As Long
    Dim domainLen As Long
    Dim passLen As Long

#If VBA7 Then
    Dim outBufPtr As LongPtr
#Else
    Dim outBufPtr As Long
#End If

    ShowMaskedCredentialDialog = False
    outUser = ""
    outPassword = ""

    uiInfo.cbSize = LenB(uiInfo)
    uiInfo.hwndParent = GetForegroundWindow()
    uiInfo.pszCaptionText = StrPtr(captionText)
    uiInfo.pszMessageText = StrPtr(messageText)
    uiInfo.hbmBanner = 0

    authPackage = 0
    outBufPtr = 0
    outBufSize = 0
    saveFlag = 0

    apiRes = CredUIPromptForWindowsCredentialsW( _
        uiInfo, 0, authPackage, 0, 0, outBufPtr, outBufSize, saveFlag, CREDUIWIN_GENERIC)

    If apiRes = ERROR_CANCELLED Then
        GoTo CleanExit
    End If

    If apiRes <> ERROR_SUCCESS Or outBufPtr = 0 Or outBufSize = 0 Then
        uiInfo.hwndParent = 0
        outBufPtr = 0
        outBufSize = 0
        apiRes = CredUIPromptForWindowsCredentialsW( _
            uiInfo, 0, authPackage, 0, 0, outBufPtr, outBufSize, saveFlag, CREDUIWIN_GENERIC)
    End If

    If apiRes = ERROR_CANCELLED Then
        GoTo CleanExit
    End If

    If apiRes <> ERROR_SUCCESS Or outBufPtr = 0 Or outBufSize = 0 Then
        WriteRunLog "AUTH", "WARN", "Windows Credential dialog returned code " & apiRes
        MsgBox "Windows Security credential dialog returned error code " & apiRes & ".", vbExclamation, "Jira Login"
        GoTo CleanExit
    End If

    userLen = 256
    domainLen = 256
    passLen = 512
    userBuf = String$(userLen, vbNullChar)
    domainBuf = String$(domainLen, vbNullChar)
    passBuf = String$(passLen, vbNullChar)

    unpackOk = CredUnPackAuthenticationBufferW( _
        0, outBufPtr, outBufSize, _
        StrPtr(userBuf), userLen, _
        StrPtr(domainBuf), domainLen, _
        StrPtr(passBuf), passLen)

    If unpackOk <> 0 Then
        outUser = StripNullChars(userBuf)
        outPassword = StripNullChars(passBuf)
        ShowMaskedCredentialDialog = True
    Else
        WriteRunLog "AUTH", "ERROR", "Failed to unpack credentials buffer from Windows Security dialog."
    End If

CleanExit:
    If outBufPtr <> 0 Then CoTaskMemFree outBufPtr
    Exit Function

ErrHandler:
    WriteRunLog "AUTH", "ERROR", "ShowMaskedCredentialDialog error: " & Err.Description
    Resume CleanExit
End Function

Private Function StripNullChars(ByVal rawText As String) As String
    Dim nullPos As Long
    nullPos = InStr(1, rawText, vbNullChar)
    If nullPos > 0 Then
        StripNullChars = Left$(rawText, nullPos - 1)
    Else
        StripNullChars = rawText
    End If
End Function

' -----------------------------------------------------------------------------
' Prompt user for Jira credentials via masked Windows Security prompt (RAM only)
' -----------------------------------------------------------------------------
Public Function PromptAndLoginJira() As Boolean
    Dim jiraUrl As String
    Dim authMode As String
    Dim captionText As String
    Dim promptMsg As String
    Dim userVal As String
    Dim secretVal As String

    PromptAndLoginJira = False

    jiraUrl = GetJiraBaseUrl()
    If jiraUrl = "" Or InStr(1, jiraUrl, "your-company.com", vbTextCompare) > 0 Then
        jiraUrl = Trim$(InputBox("Enter your Jira Base URL (no trailing slash):", "Step 1: Jira Base URL", jiraUrl))
        If jiraUrl = "" Then Exit Function
        ThisWorkbook.Worksheets(SHEET_CONFIG).Range(CFG_JIRA_URL).Value = jiraUrl
    End If

    authMode = Trim$(GetConfigValue(CFG_AUTH_TYPE, "Basic"))
    If LCase$(authMode) <> "bearer" Then authMode = "Basic"
    gAuthType = authMode

    If LCase$(authMode) = "bearer" Then
        captionText = "Jira Login - Bearer PAT (Masked)"
        promptMsg = "Jira URL: " & jiraUrl & vbCrLf & _
                    "Enter any label (e.g. PAT) in User name and paste your Personal Access Token in Password. Kept in RAM only."
    Else
        captionText = "Jira Login - Basic Auth (Masked)"
        promptMsg = "Jira URL: " & jiraUrl & vbCrLf & _
                    "Enter your Jira Username and Password (masked). Credentials are kept in RAM only and never saved to Excel."
    End If

    If Not ShowMaskedCredentialDialog(captionText, promptMsg, userVal, secretVal) Then
        Exit Function
    End If

    If LCase$(authMode) <> "bearer" Then
        userVal = Trim$(userVal)
        If userVal = "" Then
            MsgBox "Username cannot be empty for Basic authentication.", vbExclamation, "Jira Login"
            Exit Function
        End If
        gUsername = userVal
    End If

    If Trim$(secretVal) = "" Then
        MsgBox "Password / Token cannot be empty.", vbExclamation, "Jira Login"
        Exit Function
    End If

    gSecret = secretVal
    gLoginSubmitted = True

    If ValidateJiraLogin(True) Then
        PromptAndLoginJira = True
        MsgBox "Connected to Jira successfully!" & vbCrLf & vbCrLf & _
               "User: " & gDisplayName & vbCrLf & _
               "Auth: " & gAuthType, vbInformation, "Jira Login Successful"
    End If
End Function

' -----------------------------------------------------------------------------
' Clear RAM credentials cleanly
' -----------------------------------------------------------------------------
Public Sub LogoutJira()
    gUsername = ""
    gSecret = ""
    gDisplayName = ""
    gLoggedIn = False
    gLoginSubmitted = False
    WriteRunLog "AUTH", "INFO", "Session disconnected and credentials cleared from memory."
    MsgBox "Disconnected. Credentials cleared from memory.", vbInformation, "Bulk Evidence Uploader"
End Sub
