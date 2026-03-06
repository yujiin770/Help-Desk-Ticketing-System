VERSION 5.00
Begin VB.Form frmMain 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   5745
   ClientLeft      =   0
   ClientTop       =   4590
   ClientWidth     =   12615
   LinkTopic       =   "Form1"
   ScaleHeight     =   5745
   ScaleWidth      =   12615
   ShowInTaskbar   =   0   'False
   Begin VB.CheckBox chkShowPassword 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Check1"
      Height          =   195
      Left            =   4440
      TabIndex        =   9
      Top             =   3000
      Width           =   255
   End
   Begin VB.TextBox txtPassword 
      BeginProperty Font 
         Name            =   "Arial Rounded MT Bold"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   2280
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   2880
      Width           =   1935
   End
   Begin VB.TextBox txtUsername 
      BeginProperty Font 
         Name            =   "Helvetica"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2280
      TabIndex        =   0
      Top             =   2160
      Width           =   1935
   End
   Begin VB.Line Line1 
      BorderColor     =   &H000C0082&
      X1              =   2400
      X2              =   3960
      Y1              =   3600
      Y2              =   3600
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Forgot Password"
      BeginProperty Font 
         Name            =   "Century Gothic"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000C0082&
      Height          =   255
      Left            =   2400
      TabIndex        =   11
      Top             =   3360
      Width           =   1695
   End
   Begin VB.Label lblShowHide 
      BackStyle       =   0  'Transparent
      Caption         =   "Show"
      BeginProperty Font 
         Name            =   "Century Gothic"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000C0082&
      Height          =   255
      Left            =   4800
      TabIndex        =   10
      Top             =   2925
      Width           =   855
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "DATAMEX COLLEGE OF SAINT ADELINE CALOOCAN BRANCH"
      BeginProperty Font 
         Name            =   "Century Gothic"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000C0082&
      Height          =   1695
      Left            =   6720
      TabIndex        =   8
      Top             =   120
      Width           =   5295
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "HELP DESK TICKETING SYSTEM"
      BeginProperty Font 
         Name            =   "Century Gothic"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000C0082&
      Height          =   1095
      Left            =   480
      TabIndex        =   7
      Top             =   120
      Width           =   4935
   End
   Begin VB.Shape Shape1 
      BorderColor     =   &H000C0082&
      Height          =   5655
      Left            =   6240
      Top             =   0
      Width           =   6135
   End
   Begin VB.Label BtnExit 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Exit"
      BeginProperty Font 
         Name            =   "Century Gothic"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000C0082&
      Height          =   375
      Left            =   1440
      TabIndex        =   6
      Top             =   4590
      Width           =   975
   End
   Begin VB.Label LoginBtn 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Login"
      BeginProperty Font 
         Name            =   "Century Gothic"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000C0082&
      Height          =   375
      Left            =   3360
      TabIndex        =   5
      Top             =   4590
      Width           =   855
   End
   Begin VB.Image Image1 
      Height          =   3375
      Left            =   6720
      Picture         =   "Form1.frx":0000
      Stretch         =   -1  'True
      Top             =   1920
      Width           =   5415
   End
   Begin VB.Label lblMessage 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Century Gothic"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000C0082&
      Height          =   495
      Left            =   120
      TabIndex        =   4
      Top             =   3840
      Width           =   5880
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Password:"
      BeginProperty Font 
         Name            =   "Century Gothic"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000C0082&
      Height          =   255
      Left            =   840
      TabIndex        =   3
      Top             =   2880
      Width           =   1215
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Username:"
      BeginProperty Font 
         Name            =   "Century Gothic"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000C0082&
      Height          =   255
      Left            =   720
      TabIndex        =   2
      Top             =   2160
      Width           =   1215
   End
   Begin VB.Shape ShapeLogoutBtn 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H000C0082&
      FillColor       =   &H00CFEDF0&
      Height          =   615
      Left            =   1320
      Shape           =   4  'Rounded Rectangle
      Top             =   4440
      Width           =   1215
   End
   Begin VB.Shape ShapeLogin 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H000C0082&
      FillColor       =   &H00CFEDF0&
      Height          =   615
      Left            =   3240
      Shape           =   4  'Rounded Rectangle
      Top             =   4440
      Width           =   1095
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim loginAttempts As Integer ' Track login attempts

Private Sub BtnExit_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
BtnExit.BackColor = RGB(130, 0, 12)
BtnExit.ForeColor = vbWhite
ShapeLogoutBtn.BackColor = RGB(130, 0, 12)



End Sub

Private Sub Check1_Click()

End Sub

Private Sub chkShowPassword_Click()
    If chkShowPassword.Value = 1 Then
        txtPassword.PasswordChar = ""   ' Show password
        lblShowHide.Caption = "Hide"
    Else
        txtPassword.PasswordChar = "*"  ' Hide password
        lblShowHide.Caption = "Show"
    End If
End Sub

Private Sub Form_Load()
    ' Initialize database connection
    If Not ConnectToDB() Then
        MsgBox "Cannot connect to database", vbCritical
        Unload Me
    End If

    ' Center form
    Me.Move (Screen.Width - Me.Width) \ 2, (Screen.Height - Me.Height) \ 2
    
    loginAttempts = 0 ' Initialize login attempts
    
     ' Default: hide password
    txtPassword.PasswordChar = "*"
    
    ' Make sure checkbox starts unchecked
    chkShowPassword.Value = 0
 
End Sub

Private Sub cmdLogin_Click()
    AttemptLogin
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
LoginBtn.BackColor = vbWhite
LoginBtn.ForeColor = RGB(130, 0, 12)
ShapeLogin.BackColor = vbWhite
ShapeLogin.BorderColor = RGB(130, 0, 12)

BtnExit.BackColor = vbWhite
BtnExit.ForeColor = RGB(130, 0, 12)
ShapeLogoutBtn.BackColor = vbWhite
ShapeLogoutBtn.BorderColor = RGB(130, 0, 12)



End Sub

Private Sub LoginBtn_Click()
    AttemptLogin
End Sub

Private Sub AttemptLogin()
    Dim rs As ADODB.Recordset
    Dim sql As String

    ' Validate inputs
    If Trim(txtUsername.text) = "" Or Trim(txtPassword.text) = "" Then
        lblMessage.Caption = "Please enter username and password"
        Exit Sub
    End If

    ' Check credentials against database
    sql = "SELECT * FROM Users WHERE Username='" & EscapeSQL(txtUsername.text) & "'"
    Set rs = GetRecordset(sql)

    If rs.EOF Then
         lblMessage.Caption = "Invalid username. You have " & (2 - loginAttempts) & " attempts remaining."
        loginAttempts = loginAttempts + 1
    Else
        If rs("Password") = txtPassword.text Then
            ' Login successful
            Unload Me
            frmDashboard.Show
            frmDashboard.lblWelcome.Caption = "Welcome, " & rs("FullName")
            frmNewTicket.CurrentUser.Caption = rs("FullName")
            rs.Close
            Exit Sub
        Else
            lblMessage.Caption = "Invalid password. You have " & (2 - loginAttempts) & " attempts remaining."
            loginAttempts = loginAttempts + 1
        End If
    End If

    txtUsername.text = ""
    txtPassword.text = ""
    txtUsername.SetFocus

    rs.Close

    If loginAttempts >= 3 Then
        MsgBox "Too many failed attempts. The application will now close.", vbCritical, "Access Denied"
        End
    End If
End Sub

Private Sub LoginBtn_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
LoginBtn.BackColor = RGB(130, 0, 12)
LoginBtn.ForeColor = vbWhite
ShapeLogin.BackColor = RGB(130, 0, 12)



End Sub

Private Sub ShowHideBtn_Click()

End Sub

Private Sub txtUsername_KeyPress(KeyAscii As Integer)
    HandleEnterKey KeyAscii
End Sub

Private Sub txtPassword_KeyPress(KeyAscii As Integer)
    HandleEnterKey KeyAscii
End Sub

Private Sub HandleEnterKey(KeyAscii As Integer)
    If KeyAscii = 13 Then
        AttemptLogin
        KeyAscii = 0
    End If
End Sub

Private Sub BtnExit_Click()
    Dim answer As VbMsgBoxResult
    answer = MsgBox("Are you sure you want to exit?", vbQuestion + vbYesNo, "Confirm Exit")
    If answer = vbYes Then End
  
    
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Function EscapeSQL(text As String) As String
    EscapeSQL = Replace(text, "'", "''")
End Function

