VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmTicketResponse 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   5745
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12615
   LinkTopic       =   "Form1"
   ScaleHeight     =   5745
   ScaleWidth      =   12615
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin MSDataGridLib.DataGrid dgResponses 
      Height          =   3855
      Left            =   720
      TabIndex        =   1
      Top             =   840
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   6800
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   13321
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   13321
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Label cmdback 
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
      Left            =   10440
      TabIndex        =   2
      Top             =   5040
      Width           =   1215
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Caption         =   "All Done and Closed Tickets"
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
      Left            =   -240
      TabIndex        =   0
      Top             =   0
      Width           =   13095
   End
   Begin VB.Shape ShapeCancel 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H000C0082&
      FillColor       =   &H00CFEDF0&
      Height          =   495
      Left            =   10200
      Shape           =   4  'Rounded Rectangle
      Top             =   4920
      Width           =   1695
   End
End
Attribute VB_Name = "frmTicketResponse"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ===== frmTicketResponse.frm =====
Option Explicit

Private Sub cmdBack_Click()
    Unload Me
End Sub

Private Sub cmdback_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
cmdback.BackColor = RGB(130, 6, 12)
cmdback.ForeColor = vbWhite
ShapeCancel.BackColor = RGB(130, 6, 12)

End Sub

Private Sub Form_Load()
    Call ConnectToDB
    LoadResponses
End Sub

Private Sub LoadResponses()
    Dim rs As ADODB.Recordset
    Dim sql As String
    
    sql = "SELECT " & _
          "T.TicketID, T.Title, T.Description, T.CreatedDate, T.CreatedBy, " & _
          "R.ResponseDate " & _
          "FROM Tickets AS T INNER JOIN Responses AS R " & _
          "ON T.TicketID = R.TicketID " & _
          "WHERE T.Status IN ('Resolved', 'Closed') " & _
          "ORDER BY T.CreatedDate DESC"
    
    Set rs = GetRecordset(sql)
    
    Set dgResponses.DataSource = rs
    dgResponses.Refresh
    
    Call SetupResponseGrid
End Sub

Private Sub SetupResponseGrid()
    With dgResponses
        ' General settings
        .AllowUpdate = False
        .HeadLines = 1
        .RowHeight = 500 ' Multiline effect
        
        ' Set column widths
        .Columns(0).Width = 800    ' TicketID
        .Columns(1).Width = 2000   ' Title
        .Columns(2).Width = 4000   ' Description
        .Columns(3).Width = 1800   ' CreatedDate
        .Columns(4).Width = 1800   ' CreatedBy
        .Columns(5).Width = 1800   ' ResponseDate
        
        ' Set column captions
        .Columns(0).Caption = "Ticket ID"
        .Columns(1).Caption = "Title"
        .Columns(2).Caption = "Description"
        .Columns(3).Caption = "Created On"
        .Columns(4).Caption = "Created By"
        .Columns(5).Caption = "Response Date"
        
        ' Set alignment
        .Columns(0).Alignment = dbgCenter
        .Columns(1).Alignment = dbgLeft
        .Columns(2).Alignment = dbgLeft
        .Columns(3).Alignment = dbgCenter
        .Columns(4).Alignment = dbgLeft
        .Columns(5).Alignment = dbgCenter
    End With
End Sub


Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
cmdback.BackColor = vbWhite
cmdback.ForeColor = RGB(130, 6, 12)
ShapeCancel.BackColor = vbWhite
ShapeCancel.BorderColor = RGB(130, 6, 12)

End Sub
