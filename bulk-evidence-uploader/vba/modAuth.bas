Attribute VB_Name = "modAuth"
Option Explicit

' =============================================================================
' modAuth — Base64 Encoding, Basic / Bearer PAT Auth & Jira Login Verification
' Pure .bas implementation (zero .frm/.frx dependency — compiles on every Excel)
' =============================================================================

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
' Prompt user for Jira credentials (RAM only — never written to any cell)
' -----------------------------------------------------------------------------
Public Function PromptAndLoginJira() As Boolean
    Dim jiraUrl As String
    Dim authMode As String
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

    If LCase$(authMode) <> "bearer" Then
        userVal = Trim$(InputBox("Jira URL: " & jiraUrl & vbCrLf & _
                                 "Auth Mode: Basic" & vbCrLf & vbCrLf & _
                                 "Enter your Jira Username / Login ID:", _
                                 "Jira Login (1 of 2)", gUsername))
        If userVal = "" Then Exit Function
        gUsername = userVal
    End If

    secretVal = InputBox("Jira URL: " & jiraUrl & vbCrLf & _
                         "Auth Mode: " & authMode & IIf(LCase$(authMode) <> "bearer", " (" & gUsername & ")", "") & vbCrLf & vbCrLf & _
                         "Enter your " & IIf(LCase$(authMode) = "bearer", "Personal Access Token (PAT):", "Jira Password:") & vbCrLf & _
                         "(Stored in RAM only — never saved to Excel)", _
                         "Jira Login (Credentials)")
    If Trim$(secretVal) = "" Then Exit Function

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
