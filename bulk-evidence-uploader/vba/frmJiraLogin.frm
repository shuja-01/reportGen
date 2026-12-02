VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmJiraLogin 
   Caption         =   "Jira & Zephyr Login (RAM Only)"
   ClientHeight    =   3720
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5880
   StartUpPosition =   1  'CenterOwner
   Begin MSForms.Label lblTitle 
      Caption         =   "Connect to Jira Data Center"
      Height          =   300
      Left            =   240
      Top             =   180
      Width           =   5400
      FontName        =   "Segoe UI"
      FontEffects     =   1073741825
      FontHeight      =   220
      ForeColor       =   6567967
   End
   Begin MSForms.Label lblUrl 
      Caption         =   "Jira Base URL:"
      Height          =   240
      Left            =   240
      Top             =   600
      Width           =   1800
   End
   Begin MSForms.TextBox txtJiraUrl 
      Height          =   320
      Left            =   240
      TabIndex        =   0
      Top             =   840
      Width           =   5400
   End
   Begin MSForms.Label lblAuth 
      Caption         =   "Auth Type (Basic or Bearer):"
      Height          =   240
      Left            =   240
      Top             =   1260
      Width           =   2400
   End
   Begin MSForms.ComboBox cboAuthType 
      Height          =   320
      Left            =   240
      TabIndex        =   1
      Top             =   1500
      Width           =   2200
   End
   Begin MSForms.Label lblUser 
      Caption         =   "Username / Login ID (Basic only):"
      Height          =   240
      Left            =   240
      Top             =   1920
      Width           =   2600
   End
   Begin MSForms.TextBox txtUsername 
      Height          =   320
      Left            =   240
      TabIndex        =   2
      Top             =   2160
      Width           =   2580
   End
   Begin MSForms.Label lblSecret 
      Caption         =   "Password / PAT Token:"
      Height          =   240
      Left            =   3060
      Top             =   1920
      Width           =   2580
   End
   Begin MSForms.TextBox txtSecret 
      Height          =   320
      Left            =   3060
      PasswordChar    =   "*"
      TabIndex        =   3
      Top             =   2160
      Width           =   2580
   End
   Begin MSForms.Label lblNote 
      Caption         =   "Credentials are stored strictly in memory and cleared when Excel closes."
      Height          =   240
      Left            =   240
      Top             =   2600
      Width           =   5400
      ForeColor       =   6316128
   End
   Begin MSForms.CommandButton btnLogin 
      Caption         =   "Login & Verify"
      Default         =   -1  'True
      Height          =   420
      Left            =   240
      TabIndex        =   4
      Top             =   3000
      Width           =   2580
   End
   Begin MSForms.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   420
      Left            =   3060
      TabIndex        =   5
      Top             =   3000
      Width           =   2580
   End
End
Attribute VB_Name = "frmJiraLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub UserForm_Initialize()
    cboAuthType.Clear
    cboAuthType.AddItem "Basic"
    cboAuthType.AddItem "Bearer"

    txtJiraUrl.Text = GetJiraBaseUrl()
    Dim cfgAuth As String
    cfgAuth = GetConfigValue(CFG_AUTH_TYPE, "Basic")
    If LCase$(cfgAuth) = "bearer" Then
        cboAuthType.ListIndex = 1
    Else
        cboAuthType.ListIndex = 0
    End If
    txtUsername.Text = gUsername
    txtSecret.Text = ""
End Sub

Private Sub btnLogin_Click()
    Dim u As String
    u = Trim$(txtJiraUrl.Text)
    If u = "" Then
        MsgBox "Please enter Jira Base URL.", vbExclamation, "Jira Login"
        txtJiraUrl.SetFocus
        Exit Sub
    End If
    If Trim$(txtSecret.Text) = "" Then
        MsgBox "Please enter your Password or PAT Token.", vbExclamation, "Jira Login"
        txtSecret.SetFocus
        Exit Sub
    End If
    If cboAuthType.Text = "Basic" And Trim$(txtUsername.Text) = "" Then
        MsgBox "Please enter your Jira Username for Basic auth.", vbExclamation, "Jira Login"
        txtUsername.SetFocus
        Exit Sub
    End If

    ThisWorkbook.Worksheets(SHEET_CONFIG).Range(CFG_JIRA_URL).Value = u
    ThisWorkbook.Worksheets(SHEET_CONFIG).Range(CFG_AUTH_TYPE).Value = cboAuthType.Text

    gAuthType = cboAuthType.Text
    gUsername = Trim$(txtUsername.Text)
    gSecret = txtSecret.Text
    gLoginSubmitted = True
    Me.Hide
End Sub

Private Sub btnCancel_Click()
    gLoginSubmitted = False
    Me.Hide
End Sub
