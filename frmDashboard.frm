VERSION 5.00
Begin VB.Form frmDashboard 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "v"
   ClientHeight    =   5430
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12615
   LinkTopic       =   "Form1"
   ScaleHeight     =   5430
   ScaleWidth      =   12615
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Image Image2 
      Height          =   1335
      Left            =   0
      Picture         =   "frmDashboard.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1455
   End
   Begin VB.Label LogOutBtn 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Caption         =   "Logout"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000C0082&
      Height          =   375
      Left            =   5520
      TabIndex        =   6
      Top             =   4440
      Width           =   1695
   End
   Begin VB.Label lblRespondTickets 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Caption         =   "Done/Resolved Ticket"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000C0082&
      Height          =   375
      Left            =   7200
      TabIndex        =   5
      Top             =   2760
      Width           =   3285
   End
   Begin VB.Label lblManageTickets 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Caption         =   "Manage Ticket"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000C0082&
      Height          =   375
      Left            =   2400
      TabIndex        =   4
      Top             =   2760
      Width           =   3285
   End
   Begin VB.Label lblCheckTickets 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Caption         =   "Check All Ticket"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000C0082&
      Height          =   375
      Left            =   7200
      TabIndex        =   3
      Top             =   1920
      Width           =   3405
   End
   Begin VB.Label lblNewTicket 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Caption         =   "Add New Ticket"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000C0082&
      Height          =   375
      Left            =   2400
      TabIndex        =   2
      Top             =   1920
      Width           =   3285
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "Datamex College of Saint Adeline Help Desk"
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
      Height          =   660
      Left            =   1560
      TabIndex        =   1
      Top             =   0
      Width           =   10605
   End
   Begin VB.Label lblWelcome 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "Welcome,"
      BeginProperty Font 
         Name            =   "Helvetica"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000040&
      Height          =   405
      Left            =   5400
      TabIndex        =   0
      Top             =   1080
      Width           =   1305
   End
   Begin VB.Shape ShapeDone 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H000C0082&
      FillColor       =   &H00CFEDF0&
      Height          =   615
      Left            =   7080
      Shape           =   4  'Rounded Rectangle
      Top             =   2640
      Width           =   3615
   End
   Begin VB.Shape SShapeManage 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H000C0082&
      FillColor       =   &H00CFEDF0&
      Height          =   615
      Left            =   2280
      Shape           =   4  'Rounded Rectangle
      Top             =   2640
      Width           =   3615
   End
   Begin VB.Shape ShapeNew 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H000C0082&
      FillColor       =   &H00CFEDF0&
      Height          =   615
      Left            =   2280
      Shape           =   4  'Rounded Rectangle
      Top             =   1800
      Width           =   3615
   End
   Begin VB.Shape ShapeCheck 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H000C0082&
      FillColor       =   &H00CFEDF0&
      Height          =   615
      Left            =   7080
      Shape           =   4  'Rounded Rectangle
      Top             =   1800
      Width           =   3615
   End
   Begin VB.Shape ShapeLogoutBtn 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H000C0082&
      FillColor       =   &H00CFEDF0&
      Height          =   615
      Left            =   5280
      Shape           =   4  'Rounded Rectangle
      Top             =   4320
      Width           =   2175
   End
End
Attribute VB_Name = "frmDashboard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' frmDashboard.frm
Option Explicit



Private Sub Command1_Click()
    
End Sub

Private Sub Label2_Click()

End Sub

Private Sub lblCheckTickets_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblCheckTickets.BackColor = RGB(130, 0, 12)
lblCheckTickets.ForeColor = vbWhite
ShapeCheck.BackColor = RGB(130, 0, 12)


End Sub

Private Sub lblManageTickets_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblManageTickets.BackColor = RGB(130, 0, 12)
lblManageTickets.ForeColor = vbWhite
SShapeManage.BackColor = RGB(130, 0, 12)


End Sub

' --- Mouse Hover Effects ---
Private Sub lblNewTicket_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblNewTicket.BackColor = RGB(130, 0, 12)
lblNewTicket.ForeColor = vbWhite
ShapeNew.BackColor = RGB(130, 0, 12)

End Sub

' Reset colors when mouse leaves
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   lblNewTicket.BackColor = vbWhite
   lblNewTicket.ForeColor = RGB(130, 0, 12)
   ShapeNew.BackColor = vbWhite
   ShapeNew.BorderColor = RGB(130, 0, 12)
   
   lblCheckTickets.BackColor = vbWhite
   lblCheckTickets.ForeColor = RGB(130, 0, 12)
   ShapeCheck.BackColor = vbWhite
   ShapeCheck.BorderColor = RGB(130, 0, 12)
   
   lblManageTickets.BackColor = vbWhite
   lblManageTickets.ForeColor = RGB(130, 0, 12)
   SShapeManage.BackColor = vbWhite
   SShapeManage.BorderColor = RGB(130, 0, 12)
   
   lblRespondTickets.BackColor = vbWhite
   lblRespondTickets.ForeColor = RGB(130, 0, 12)
   ShapeDone.BackColor = vbWhite
   ShapeDone.BorderColor = RGB(130, 0, 12)
   
   LogOutBtn.BackColor = vbWhite
   LogOutBtn.ForeColor = RGB(130, 0, 12)
   ShapeLogoutBtn.BackColor = vbWhite
   ShapeLogoutBtn.BorderColor = RGB(130, 0, 12)
   
   
   
   
   
   
   
   
   
End Sub

Private Sub ResetLabelColors()
   
End Sub

' --- Label Click Actions ---
Private Sub lblNewTicket_Click()
    frmNewTicket.Show vbModal  ' You'll need to create this form
    ResetLabelColors
End Sub

Private Sub lblCheckTickets_Click()
    frmViewTickets.Show vbModal  ' Create this form for ticket browsing
    ResetLabelColors
End Sub

Private Sub lblManageTickets_Click()
    frmManageTickets.Show vbModal  ' Form for updating tickets
    ResetLabelColors
End Sub

Private Sub lblRespondTickets_Click()
    frmTicketResponse.Show vbModal  ' Form for closing/resolving tickets
    ResetLabelColors
End Sub

Private Sub lblRespondTickets_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblRespondTickets.BackColor = RGB(130, 0, 12)
lblRespondTickets.ForeColor = vbWhite
ShapeDone.BackColor = RGB(130, 0, 12)


End Sub

Private Sub LogOutBtn_Click()
  Dim answer As VbMsgBoxResult
    
    answer = MsgBox("Are you sure you want to exit?", vbQuestion + vbYesNo, "Confirm Exit")
    
    If answer = vbYes Then
        Unload Me
        frmMain.Show
    End If

    
End Sub

Private Sub LogOutBtn_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
LogOutBtn.BackColor = RGB(130, 6, 12)
LogOutBtn.ForeColor = vbWhite
ShapeLogoutBtn.BackColor = RGB(130, 6, 12)




End Sub
