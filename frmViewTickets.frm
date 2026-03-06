VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmViewTickets 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   4845
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10560
   LinkTopic       =   "Form1"
   ScaleHeight     =   4845
   ScaleWidth      =   10560
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSearch 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Search"
      BeginProperty Font 
         Name            =   "Century Gothic"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   8520
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   840
      Width           =   1575
   End
   Begin VB.TextBox txtSearch 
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
      Left            =   1200
      MaxLength       =   100
      TabIndex        =   1
      Top             =   840
      Width           =   7095
   End
   Begin MSDataGridLib.DataGrid dgTickets 
      Height          =   2535
      Left            =   120
      TabIndex        =   4
      Top             =   1440
      Width           =   10215
      _ExtentX        =   18018
      _ExtentY        =   4471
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
   Begin VB.Label btnBack 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Back"
      BeginProperty Font 
         Name            =   "Century Gothic"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000C0082&
      Height          =   465
      Left            =   8880
      TabIndex        =   5
      Top             =   4200
      Width           =   1185
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Search: "
      BeginProperty Font 
         Name            =   "Century Gothic"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000C0082&
      Height          =   345
      Left            =   0
      TabIndex        =   2
      Top             =   840
      Width           =   1230
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Caption         =   "All Tickets"
      BeginProperty Font 
         Name            =   "Century Gothic"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000C0082&
      Height          =   495
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10575
   End
   Begin VB.Shape ShapeLogin 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H000C0082&
      FillColor       =   &H00CFEDF0&
      Height          =   615
      Left            =   8880
      Shape           =   4  'Rounded Rectangle
      Top             =   4080
      Width           =   1215
   End
End
Attribute VB_Name = "frmViewTickets"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnBack_Click()
    Set rs = Nothing
    Unload Me
End Sub

Private Sub btnBack_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
btnBack.BackColor = RGB(130, 0, 12)
btnBack.ForeColor = vbWhite
ShapeLogin.BackColor = RGB(130, 0, 12)

End Sub

Private Sub cmdDeleteAll_Click()
 Dim confirmDelete As VbMsgBoxResult
    confirmDelete = MsgBox("Are you sure you want to delete ALL tickets one by one?", vbYesNo + vbCritical, "Confirm Deletion")

    If confirmDelete = vbYes Then
        On Error GoTo DeleteError

        Dim rs As ADODB.Recordset
        Dim sql As String
        Dim TicketID As Long

        ' Get the same data currently shown in the grid
        sql = "SELECT TicketID FROM Tickets ORDER BY CreatedDate DESC"
        Set rs = GetRecordset(sql)

        Do While Not rs.EOF
            TicketID = rs!TicketID

            ' Delete ticket one by one
            ExecuteSQL "DELETE FROM Tickets WHERE TicketID = " & TicketID

            rs.MoveNext
        Loop

        rs.Close
        Set rs = Nothing

        LoadTickets ' Refresh the grid after deletion

        MsgBox "All tickets have been deleted one by one.", vbInformation
        Exit Sub
    End If

    Exit Sub

DeleteError:
    MsgBox "Error deleting tickets: " & Err.Description, vbCritical
End Sub

Private Sub Form_Load()
    Call ConnectToDB
    Call LoadTickets
End Sub
Private Sub SetupGrid()
    With dgTickets
        ' General grid settings
        .AllowUpdate = False
        .HeadLines = 1
        .RowHeight = 500 ' Make row taller because of description
        
        ' Resize columns manually
        .Columns(0).Width = 800    ' TicketID
        .Columns(1).Width = 2000   ' Title
        .Columns(2).Width = 4000   ' Description
        .Columns(3).Width = 1200   ' Status
        .Columns(4).Width = 1800   ' CreatedDate
        
        ' Column Titles
        .Columns(0).Caption = "Ticket ID"
        .Columns(1).Caption = "Title"
        .Columns(2).Caption = "Description"
        .Columns(3).Caption = "Status"
        .Columns(4).Caption = "Created On"
        
        ' Alignment
        .Columns(0).Alignment = dbgCenter
        .Columns(1).Alignment = dbgLeft
        .Columns(2).Alignment = dbgLeft
        .Columns(3).Alignment = dbgCenter
        .Columns(4).Alignment = dbgCenter
    End With
End Sub


Private Sub LoadTickets()
    Dim rs As ADODB.Recordset
    Dim sql As String
    
    sql = "SELECT TicketID, Title, Description, Status, CreatedDate FROM Tickets ORDER BY CreatedDate DESC"
    
    Set rs = GetRecordset(sql)
    
    Set dgTickets.DataSource = rs
    dgTickets.Refresh
    
    Call SetupGrid
End Sub



Private Sub cmdSearch_Click()
    Dim rs As ADODB.Recordset
    Dim sql As String
    
    If Trim(txtSearch.text) = "" Then
        Call LoadTickets
        Exit Sub
    End If
    
    If IsNumeric(txtSearch.text) Then
        sql = "SELECT * FROM Tickets WHERE TicketID = " & txtSearch.text
    Else
        sql = "SELECT * FROM Tickets WHERE Title LIKE '%" & EscapeSQL(txtSearch.text) & "%'"
    End If
    
    Set rs = GetRecordset(sql)
    Set dgTickets.DataSource = rs
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
btnBack.BackColor = vbWhite
btnBack.ForeColor = RGB(130, 0, 12)
ShapeLogin.BackColor = vbWhite
ShapeLogin.BorderColor = RGB(130, 0, 12)


End Sub
