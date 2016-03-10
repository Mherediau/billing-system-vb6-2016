VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmLogin 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Billing System - Login"
   ClientHeight    =   3495
   ClientLeft      =   2835
   ClientTop       =   3480
   ClientWidth     =   5670
   Icon            =   "frmLogin.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2062.764
   ScaleMode       =   0  'User
   ScaleWidth      =   5323.781
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtPassword 
      Height          =   345
      IMEMode         =   3  'DISABLE
      Left            =   1950
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   1260
      Width           =   3300
   End
   Begin VB.TextBox txtUsername 
      Height          =   345
      Left            =   1950
      TabIndex        =   0
      Top             =   720
      Width           =   3300
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "Aceptar"
      Default         =   -1  'True
      Height          =   390
      Left            =   1950
      TabIndex        =   2
      Top             =   2040
      Width           =   1200
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancelar"
      Height          =   390
      Left            =   3300
      TabIndex        =   3
      Top             =   2040
      Width           =   1200
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   330
      Left            =   0
      TabIndex        =   4
      Top             =   3165
      Width           =   5670
      _ExtentX        =   10001
      _ExtentY        =   582
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Text            =   "Billing System v1.0 - 2016"
            TextSave        =   "Billing System v1.0 - 2016"
         EndProperty
      EndProperty
   End
   Begin VB.Label lblLabels 
      Caption         =   "Password:"
      Height          =   270
      Index           =   1
      Left            =   480
      TabIndex        =   6
      Top             =   1320
      Width           =   1080
   End
   Begin VB.Label lblLabels 
      Caption         =   "User:"
      Height          =   270
      Index           =   0
      Left            =   480
      TabIndex        =   5
      Top             =   780
      Width           =   1080
   End
End
Attribute VB_Name = "frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancel_Click()
    'Exit application
    End
End Sub

Private Sub cmdOK_Click()
    Dim db As clsDatabase
    Dim rs As ADODB.Recordset
    Dim strSQL As String
    
    On Error GoTo ErrorHandler
    
    'Validate fields
    If Trim(txtUsername.Text) = "" Then
        MsgBox "Please enter the username.", vbExclamation, "Validation"
        txtUsername.SetFocus
        Exit Sub
    End If
    
    If Trim(txtPassword.Text) = "" Then
        MsgBox "Please enter the password.", vbExclamation, "Validation"
        txtPassword.SetFocus
        Exit Sub
    End If
    
    'Initialize database
    Set db = New clsDatabase
    If Not db.OpenConnection Then
        MsgBox "Error connecting to database.", vbCritical, "Error"
        Exit Sub
    End If
    
    'Validate username and password
    strSQL = "SELECT UserID, Username, FullName, UserRole, IsActive " & _
             "FROM Users " & _
             "WHERE Username = '" & Replace(txtUsername.Text, "'", "''") & "' " & _
             "AND Password = '" & EncryptPassword(txtPassword.Text) & "' " & _
             "AND IsActive = 1"
    
    Set rs = db.ExecuteQuery(strSQL)
    
    If Not rs.EOF Then
        'Successful login
        gUserID = rs("UserID")
        gUsername = rs("Username")
        gFullName = rs("FullName")
        gUserRole = rs("UserRole")
        
        'Log login to audit
        LogAuditEvent "LOGIN", "User connected: " & gUsername
        
        rs.Close
        db.CloseConnection
        Set rs = Nothing
        Set db = Nothing
        
        'Open main form
        Me.Hide
        frmMain.Show
    Else
        MsgBox "Incorrect username or password.", vbExclamation, "Access Denied"
        txtPassword.Text = ""
        txtPassword.SetFocus
        
        'Log failed attempt
        LogAuditEvent "LOGIN_FAILED", "Failed attempt for user: " & txtUsername.Text
    End If
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error validating credentials: " & Err.Description, vbCritical, "Error"
End Sub

Private Function EncriptarPassword(strPassword As String) As String
    'Simple MD5 encryption (use better algorithm in production)
    Dim i As Integer
    Dim strEncrypted As String
    
    For i = 1 To Len(strPassword)
        strEncrypted = strEncrypted & Chr(Asc(Mid(strPassword, i, 1)) Xor 157)
    Next i
    
    EncryptPassword = strEncrypted
End Function

Private Sub Form_Load()
    'Center form
    Me.Move (Screen.Width - Me.Width) / 2, (Screen.Height - Me.Height) / 2
End Sub

Private Sub txtPassword_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then 'Enter
        cmdOK_Click
    End If
End Sub

Private Sub txtUsername_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then 'Enter
        txtPassword.SetFocus
    End If
End Sub
