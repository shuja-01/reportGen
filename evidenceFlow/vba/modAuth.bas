Attribute VB_Name = "modAuth"
Option Explicit

' =============================================================================
' modAuth - Base64 Encoding, Jira Login Validation & Masked Windows Security UI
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

    Private Declare PtrSafe Sub CoTaskMemFree Lib "ole32.dll" (ByVal pv As LongPtr)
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

    Private Declare Sub CoTaskMemFree Lib "ole32.dll" (ByVal pv As Long)
    Private Declare Function GetForegroundWindow Lib "user32.dll" () As Long
#End If

' -----------------------------------------------------------------------------
' Test Jira Login (opens frmCredentials if available, else native masked prompt)
' -----------------------------------------------------------------------------
Public Sub TestJiraLogin()
    bCredentialsSubmitted = False

    If Not TryShowUserForm("frmCredentials", False) Then
        If Not PromptMaskedJiraCredentials("EvidenceFlow - Jira Login", "Enter your Jira Username and Password (masked, RAM only).") Then
            MsgBox "User Cancelled", vbInformation, "EvidenceFlow"
            Exit Sub
        End If
    End If

    If Not bCredentialsSubmitted Then
        MsgBox "User Cancelled", vbInformation, "EvidenceFlow"
        Exit Sub
    End If

    If ValidateJiraLogin() Then
        MsgBox "Login Successful", vbInformation, "EvidenceFlow"
    Else
        MsgBox "Login Failed", vbCritical, "EvidenceFlow"
    End If
End Sub

' -----------------------------------------------------------------------------
' Encode plain text string to Base64
' -----------------------------------------------------------------------------
Public Function EncodeBase64(ByVal text As String) As String
    On Error GoTo ErrHandler
    Dim arrData() As Byte
    Dim objXML As Object
    Dim objNode As Object

    arrData = StrConv(text, vbFromUnicode)
    Set objXML = CreateObject("MSXML2.DOMDocument")
    Set objNode = objXML.createElement("b64")
    objNode.DataType = "bin.base64"
    objNode.nodeTypedValue = arrData

    EncodeBase64 = Replace$(Replace$(objNode.text, vbCr, ""), vbLf, "")

CleanExit:
    Set objNode = Nothing
    Set objXML = Nothing
    Exit Function
ErrHandler:
    EncodeBase64 = ""
    Resume CleanExit
End Function

' -----------------------------------------------------------------------------
' Validate credentials against GET /rest/api/latest/myself
' -----------------------------------------------------------------------------
Public Function ValidateJiraLogin() As Boolean
    Dim Http As Object
    Dim JiraUrl As String
    Dim AuthToken As String

    On Error GoTo ErrorHandler
    ValidateJiraLogin = False

    JiraUrl = GetConfiguredJiraUrl()
    If JiraUrl = "" Then
        MsgBox "Jira Base URL is blank in Config!B1.", vbExclamation, "EvidenceFlow"
        Exit Function
    End If

    If Trim$(sUsernameInput) = "" Or Trim$(sPasswordInput) = "" Then
        If Not PromptMaskedJiraCredentials("EvidenceFlow - Jira Login", "Jira URL: " & JiraUrl & vbCrLf & "Enter your Jira Username and Password (masked, RAM only).") Then
            Exit Function
        End If
    End If

    AuthToken = EncodeBase64(sUsernameInput & ":" & sPasswordInput)
    Set Http = CreateObject("WinHttp.WinHttpRequest.5.1")
    Http.SetTimeouts 15000, 15000, 30000, 30000
    Http.Open "GET", JiraUrl & "/rest/api/latest/myself", False
    Http.setRequestHeader "Authorization", "Basic " & AuthToken
    Http.setRequestHeader "Accept", "application/json"
    Http.Send

    If Http.Status = 200 Then
        ValidateJiraLogin = True
    Else
        MsgBox "Login Failed." & vbCrLf & _
               "Status: " & Http.Status & vbCrLf & _
               Left$(Http.ResponseText, 300), vbCritical, "EvidenceFlow"
        ValidateJiraLogin = False
    End If

    Set Http = Nothing
    Exit Function

ErrorHandler:
    MsgBox "Unable to connect to Jira: " & Err.Description, vbCritical, "EvidenceFlow"
    Set Http = Nothing
    ValidateJiraLogin = False
End Function

' -----------------------------------------------------------------------------
' Native Windows Security Credential Prompt (Masked Password, RAM Only)
' -----------------------------------------------------------------------------
Public Function PromptMaskedJiraCredentials( _
    ByVal captionText As String, _
    ByVal messageText As String _
) As Boolean
    Dim outUser As String
    Dim outPass As String

    If ShowWindowsMaskedPrompt(captionText, messageText, outUser, outPass) Then
        If Trim$(outUser) <> "" And Trim$(outPass) <> "" Then
            sUsernameInput = Trim$(outUser)
            sPasswordInput = outPass
            bCredentialsSubmitted = True
            PromptMaskedJiraCredentials = True
        End If
    End If
End Function

Public Function ShowWindowsMaskedPrompt( _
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

    ShowWindowsMaskedPrompt = False
    outUser = ""
    outPassword = ""

    uiInfo.cbSize = LenB(uiInfo)
    uiInfo.hwndParent = GetForegroundWindow()
    uiInfo.pszCaptionText = StrPtr(captionText)
    uiInfo.pszMessageText = StrPtr(messageText)
    uiInfo.hbmBanner = 0

    apiRes = CredUIPromptForWindowsCredentialsW( _
        uiInfo, 0, authPackage, 0, 0, outBufPtr, outBufSize, saveFlag, CREDUIWIN_GENERIC)
    If apiRes = ERROR_CANCELLED Then
        GoTo CleanExit
    End If
    If apiRes <> ERROR_SUCCESS Or outBufPtr = 0 Or outBufSize = 0 Then
        ' Retry once with hwndParent = 0 in case window handle was rejected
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
        MsgBox "Windows Security credential dialog returned error code " & apiRes & ".", vbExclamation, "EvidenceFlow Login"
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
        outUser = StripNull(userBuf)
        outPassword = StripNull(passBuf)
        ShowWindowsMaskedPrompt = True
    End If

CleanExit:
    If outBufPtr <> 0 Then CoTaskMemFree outBufPtr
    Exit Function
ErrHandler:
    Resume CleanExit
End Function

Private Function StripNull(ByVal s As String) As String
    Dim p As Long
    p = InStr(1, s, vbNullChar)
    If p > 0 Then StripNull = Left$(s, p - 1) Else StripNull = s
End Function
