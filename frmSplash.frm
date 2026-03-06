VERSION 5.00
Begin VB.Form frmSplash 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form2"
   ClientHeight    =   5625
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12615
   LinkTopic       =   "Form2"
   ScaleHeight     =   5625
   ScaleWidth      =   12615
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer tmrLoad 
      Enabled         =   0   'False
      Interval        =   100
      Left            =   2640
      Top             =   1800
   End
   Begin VB.Shape progressbar1 
      BackColor       =   &H000C0082&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00FFFFFF&
      Height          =   375
      Left            =   120
      Shape           =   4  'Rounded Rectangle
      Top             =   5040
      Width           =   615
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H000C0082&
      Caption         =   "HELP DESK TICKETING SYSTEM "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   12615
   End
   Begin VB.Label lblStatus 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Caption         =   "Loading..."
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
      Left            =   240
      TabIndex        =   0
      Top             =   4200
      Width           =   12135
   End
   Begin VB.Image Image1 
      Height          =   3375
      Left            =   4080
      Picture         =   "frmSplash.frx":0000
      Stretch         =   -1  'True
      Top             =   720
      Width           =   4335
   End
End
Attribute VB_Name = "frmSplash"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' frmSplash.frm
Option Explicit

Private Sub Form_Load()
    ' Start loading process
    tmrLoad.Enabled = True
End Sub

Private Sub tmrLoad_Timer()
  progressbar1.Width = progressbar1.Width + 400
    If progressbar1.Width >= 12500 Then
        tmrLoad.Enabled = False
    
        progressbar1.Visible = False
          Me.Hide
        frmMain.Show
        Me.Hide
    End If
    
  
End Sub
