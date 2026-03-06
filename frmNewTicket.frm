VERSION 5.00
Begin VB.Form frmNewTicket 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "New Ticket"
   ClientHeight    =   5145
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   5625
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5145
   ScaleWidth      =   5625
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtTitle 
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
      Left            =   2040
      MaxLength       =   100
      TabIndex        =   5
      Top             =   720
      Width           =   2655
   End
   Begin VB.TextBox txtDescription 
      BeginProperty Font 
         Name            =   "Helvetica"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   2040
      MaxLength       =   100
      MultiLine       =   -1  'True
      TabIndex        =   4
      Top             =   1320
      Width           =   2655
   End
   Begin VB.ComboBox cmbPriority 
      BeginProperty Font 
         Name            =   "Helvetica"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   2040
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   2640
      Width           =   2655
   End
   Begin VB.ComboBox cmbStatus 
      BeginProperty Font 
         Name            =   "Helvetica"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   2040
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   3240
      Width           =   2655
   End
   Begin VB.Label cmdSubmit 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Caption         =   "Submit Ticket"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000C0082&
      Height          =   255
      Left            =   3360
      TabIndex        =   11
      Top             =   4200
      Width           =   1215
   End
   Begin VB.Label cmdcancel 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Caption         =   "Cancel"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000C0082&
      Height          =   255
      Left            =   1320
      TabIndex        =   10
      Top             =   4200
      Width           =   1215
   End
   Begin VB.Line Line1 
      BorderColor     =   &H000C0082&
      BorderWidth     =   3
      X1              =   1800
      X2              =   3960
      Y1              =   480
      Y2              =   480
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Title: "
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
      Left            =   1200
      TabIndex        =   9
      Top             =   720
      Width           =   855
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Description: "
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
      TabIndex        =   8
      Top             =   1320
      Width           =   1335
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Priority: "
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
      Left            =   1080
      TabIndex        =   7
      Top             =   2640
      Width           =   975
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Status: "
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
      Left            =   1200
      TabIndex        =   6
      Top             =   3240
      Width           =   855
   End
   Begin VB.Label CurrentUser 
      Height          =   135
      Left            =   4800
      TabIndex        =   1
      Top             =   720
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Shape ShapeCancel 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H000C0082&
      FillColor       =   &H00CFEDF0&
      Height          =   495
      Left            =   1080
      Shape           =   4  'Rounded Rectangle
      Top             =   4080
      Width           =   1695
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Caption         =   "Add New Ticket"
      BeginProperty Font 
         Name            =   "Helvetica"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000C0082&
      Height          =   495
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5655
   End
   Begin VB.Shape ShapeSubmit 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H000C0082&
      FillColor       =   &H00CFEDF0&
      Height          =   495
      Left            =   3120
      Shape           =   4  'Rounded Rectangle
      Top             =   4080
      Width           =   1695
   End
End
Attribute VB_Name = "frmNewTicket"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdcancel_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
cmdcancel.BackColor = RGB(130, 6, 12)
cmdcancel.ForeColor = vbWhite
ShapeCancel.BackColor = RGB(130, 6, 12)



End Sub

Private Sub cmdSubmit_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
cmdSubmit.BackColor = RGB(130, 6, 12)
cmdSubmit.ForeColor = vbWhite
ShapeSubmit.BackColor = RGB(130, 6, 12)


End Sub

Private Sub Form_Load()
    ' Load priorities
    
    ConnectToDB
    cmbPriority.AddItem "Low"
    cmbPriority.AddItem "Medium"
    cmbPriority.AddItem "High"
    cmbPriority.AddItem "Urgent"
    cmbPriority.ListIndex = 1  ' Default: Medium
    
    ' Set default status (assuming new tickets are "Open")
    cmbStatus.AddItem "Open"
    cmbStatus.AddItem "In Progress"
    cmbStatus.ListIndex = 0  ' Default: Open
End Sub

' Apply consistent colors to controls
Private Sub SetControlColors(frm As Form)
    Dim ctl As Control
    For Each ctl In frm.Controls
        If TypeOf ctl Is Label Then
            ctl.ForeColor = vbWhite
            ctl.BackColor = RGB(128, 0, 0)
        ElseIf TypeOf ctl Is TextBox Or TypeOf ctl Is ComboBox Then
            ctl.ForeColor = vbBlack
            ctl.BackColor = vbWhite
        End If
    Next
End Sub

Private Sub cmdSubmit_Click()
    Dim gCurrentUser As String
    gCurrentUser = CurrentUser.Caption
    ' Validate inputs
    If Trim(txtTitle.text) = "" Then
        MsgBox "Please enter a title", vbExclamation
        txtTitle.SetFocus
        Exit Sub
    End If
    
    If Trim(txtDescription.text) = "" Then
        MsgBox "Please enter a description", vbExclamation
        txtDescription.SetFocus
        Exit Sub
    End If
    
    ' Insert into database
    Dim sql As String
    sql = "INSERT INTO Tickets (Title, Description, Priority, Status, CreatedDate, CreatedBy) " & _
          "VALUES ('" & EscapeSQL(txtTitle.text) & "', " & _
          "'" & EscapeSQL(txtDescription.text) & "', " & _
          "'" & cmbPriority.text & "', " & _
          "'" & cmbStatus.text & "', " & _
          "#" & Format(Now, "yyyy-mm-dd hh:nn:ss") & "#, " & _
          "'" & gCurrentUser & "')"  ' Default assignment
    
    ExecuteSQL sql
    Call DisconnectDB
    MsgBox "Ticket Created successfully!", vbInformation
    Unload Me
End Sub


Private Sub cmdCancel_Click()
    Unload Me
End Sub

' Helper function to prevent SQL injection
Private Function EscapeSQL(text As String) As String
    EscapeSQL = Replace(text, "'", "''")
End Function

Private Sub LogOutBtn_Click()
    Unload Me
End Sub

Private Sub Label6_Click()

End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
cmdSubmit.BackColor = vbWhite
cmdSubmit.ForeColor = RGB(130, 6, 12)
ShapeSubmit.BackColor = vbWhite
ShapeSubmit.BorderColor = RGB(130, 6, 12)


cmdcancel.BackColor = vbWhite
cmdcancel.ForeColor = RGB(130, 6, 12)
ShapeCancel.BackColor = vbWhite
ShapeCancel.BorderColor = RGB(130, 6, 12)



End Sub
