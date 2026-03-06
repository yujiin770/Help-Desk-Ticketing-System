VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmManageTickets 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7230
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12690
   LinkTopic       =   "Form1"
   ScaleHeight     =   7230
   ScaleWidth      =   12690
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cmbTicketID 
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
      Left            =   9480
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Top             =   1080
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
      Left            =   9480
      MaxLength       =   100
      MultiLine       =   -1  'True
      TabIndex        =   0
      Top             =   1680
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
      Height          =   390
      Left            =   9480
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   3000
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
      Height          =   390
      Left            =   9480
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   3600
      Width           =   2655
   End
   Begin MSDataGridLib.DataGrid dgTickets 
      Height          =   6015
      Left            =   240
      TabIndex        =   8
      Top             =   840
      Width           =   7095
      _ExtentX        =   12515
      _ExtentY        =   10610
      _Version        =   393216
      BackColor       =   16777215
      HeadLines       =   1
      RowHeight       =   21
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
         Name            =   "Century Gothic"
         Size            =   9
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
   Begin VB.CommandButton cmdSave 
      Appearance      =   0  'Flat
      Caption         =   "Save"
      BeginProperty Font 
         Name            =   "Helvetica"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   5640
      TabIndex        =   7
      Top             =   5040
      Width           =   1575
   End
   Begin VB.CommandButton cmdBack 
      Appearance      =   0  'Flat
      Caption         =   "Back"
      BeginProperty Font 
         Name            =   "Helvetica"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   5400
      TabIndex        =   10
      Top             =   5040
      Width           =   1575
   End
   Begin VB.Line Line1 
      BorderColor     =   &H000C0082&
      BorderWidth     =   3
      X1              =   5280
      X2              =   7440
      Y1              =   480
      Y2              =   480
   End
   Begin VB.Label BtnBack 
      Alignment       =   2  'Center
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
      Height          =   375
      Left            =   9240
      TabIndex        =   13
      Top             =   6360
      Width           =   1095
   End
   Begin VB.Label BtnSave 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Save"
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
      Height          =   375
      Left            =   10800
      TabIndex        =   12
      Top             =   6360
      Width           =   1095
   End
   Begin VB.Label Label7 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "ID: "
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
      Height          =   375
      Left            =   8640
      TabIndex        =   9
      Top             =   1080
      Width           =   855
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Description: "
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
      Height          =   375
      Left            =   7800
      TabIndex        =   6
      Top             =   1560
      Width           =   1695
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Priority: "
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
      Height          =   375
      Left            =   8400
      TabIndex        =   5
      Top             =   3000
      Width           =   975
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Status: "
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
      Height          =   375
      Left            =   8400
      TabIndex        =   4
      Top             =   3600
      Width           =   975
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Caption         =   "Manage Ticket"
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
      Left            =   120
      TabIndex        =   3
      Top             =   0
      Width           =   12375
   End
   Begin VB.Shape ShapeSave 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H000C0082&
      FillColor       =   &H00CFEDF0&
      Height          =   615
      Left            =   10680
      Shape           =   4  'Rounded Rectangle
      Top             =   6240
      Width           =   1335
   End
   Begin VB.Shape ShapeBack 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H000C0082&
      FillColor       =   &H00CFEDF0&
      Height          =   615
      Left            =   9120
      Shape           =   4  'Rounded Rectangle
      Top             =   6240
      Width           =   1335
   End
End
Attribute VB_Name = "frmManageTickets"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnBack_Click()
Call DisconnectDB
    Unload Me
End Sub

Private Sub BtnBack_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
BtnBack.BackColor = RGB(130, 6, 12)
BtnBack.ForeColor = vbWhite
ShapeBack.BackColor = RGB(130, 6, 12)
End Sub

Private Sub BtnSave_Click()
On Error GoTo UpdateError

    If cmbTicketID.ListIndex = -1 Then
        MsgBox "Please select a ticket.", vbExclamation
        Exit Sub
    End If

    Dim TicketID As Long
    TicketID = Val(cmbTicketID.text) ' Get TicketID from the combobox

    If Trim(txtTitle.text) = "" Then
        MsgBox "Title cannot be empty", vbExclamation
        Exit Sub
    End If

    ' --- Build the update SQL
    Dim sql As String
    sql = "UPDATE Tickets SET " & _
          "Title = '" & EscapeSQL(txtTitle.text) & "', " & _
          "Description = '" & EscapeSQL(txtDescription.text) & "', " & _
          "Priority = '" & EscapeSQL(cmbPriority.text) & "', " & _
          "Status = '" & EscapeSQL(cmbStatus.text) & "' " & _
          "WHERE TicketID = " & TicketID

    Debug.Print "Executing SQL: " & sql
    ExecuteSQL sql

    ' --- If Resolved or Closed, insert into Responses
    If cmbStatus.text = "Resolved" Or cmbStatus.text = "Closed" Then
        Dim responseSQL As String
        responseSQL = "INSERT INTO Responses (TicketID, ResponseDate) " & _
                      "VALUES (" & TicketID & ", #" & Format(Now, "yyyy-mm-dd hh:nn:ss") & "#)"
        
        Debug.Print "Executing Response Insert SQL: " & responseSQL
        ExecuteSQL responseSQL
    End If

    ' Reload both the grid and ticket IDs
    LoadTickets
    LoadTicketIDs

    MsgBox "Ticket #" & TicketID & " updated successfully.", vbInformation
    Exit Sub

UpdateError:
    MsgBox "Error updating ticket: " & Err.Description, vbCritical
End Sub

Private Sub BtnSave_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
BtnSave.BackColor = RGB(130, 6, 12)
BtnSave.ForeColor = vbWhite
ShapeSave.BackColor = RGB(130, 6, 12)
End Sub

Private Sub cmdBack_Click()
    Call DisconnectDB
    Unload Me
End Sub

Private Sub cmdDeleteAll_Click()
Dim confirmDelete As VbMsgBoxResult
    confirmDelete = MsgBox("Are you sure you want to delete ALL open and in-progress tickets?", vbYesNo + vbExclamation, "Confirm Deletion")

    If confirmDelete = vbYes Then
        On Error GoTo DeleteError
        
        Dim sql As String
        sql = "DELETE FROM Tickets WHERE Status = 'Open' OR Status = 'In Progress'"

        ExecuteSQL sql
        
        LoadTickets
        LoadTicketIDs

        MsgBox "All open and in-progress tickets have been deleted.", vbInformation
        Exit Sub
    End If

    Exit Sub

DeleteError:
    MsgBox "Error deleting tickets: " & Err.Description, vbCritical
End Sub

Private Sub Form_Load()
    Call ConnectToDB
    InitializeDropdowns
    Call LoadTicketIDs
    Call LoadTickets ' Load the tickets when the form is loaded
End Sub
Private Sub LoadTicketIDs()
    Dim rs As ADODB.Recordset
    Dim sql As String

    cmbTicketID.Clear ' clear old items first

    sql = "SELECT TicketID FROM Tickets " & _
          "WHERE Status = 'Open' OR Status = 'In Progress' " & _
          "ORDER BY TicketID"

    Set rs = GetRecordset(sql)

    Do While Not rs.EOF
        cmbTicketID.AddItem rs!TicketID
        rs.MoveNext
    Loop

    rs.Close
    Set rs = Nothing
End Sub

Private Sub InitializeDropdowns()
    With cmbPriority
        .AddItem "Low"
        .AddItem "Medium"
        .AddItem "High"
        .AddItem "Urgent"
    End With
    
    With cmbStatus
        .AddItem "Open"
        .AddItem "In Progress"
        .AddItem "Resolved"
        .AddItem "Closed"
    End With
End Sub

Private Sub SetupGrid()
    With dgTickets
        ' General grid settings
        .AllowUpdate = False
        .HeadLines = 1
        .RowHeight = 500 ' Make row taller because of description
        
        ' Resize columns manually
        .Columns(0).Width = 800
        .Columns(1).Width = 1500
        .Columns(2).Width = 1500
        .Columns(3).Width = 2000
        
        ' Column Titles
        .Columns(0).Caption = "Ticket ID"
        .Columns(1).Caption = "Title"
        .Columns(2).Caption = "Status"
        .Columns(3).Caption = "Created Date"
        
        ' Alignment
        .Columns(0).Alignment = dbgCenter
        .Columns(1).Alignment = dbgLeft
        .Columns(2).Alignment = dbgLeft
        .Columns(3).Alignment = dbgCenter
    End With
End Sub

Private Sub LoadTickets()
    Dim rs As ADODB.Recordset
    Dim sql As String
    
    sql = "SELECT TicketID, Title, Status, CreatedDate FROM Tickets " & _
      "WHERE Status = 'Open' OR Status = 'In Progress' " & _
      "ORDER BY TicketID"
    
    Set rs = GetRecordset(sql)
    
    Set dgTickets.DataSource = rs
    dgTickets.Refresh
    
    Call SetupGrid
End Sub

Private Sub cmdSave_Click()
    On Error GoTo UpdateError

    If cmbTicketID.ListIndex = -1 Then
        MsgBox "Please select a ticket.", vbExclamation
        Exit Sub
    End If

    Dim TicketID As Long
    TicketID = Val(cmbTicketID.text) ' Get TicketID from the combobox

    If Trim(txtTitle.text) = "" Then
        MsgBox "Title cannot be empty", vbExclamation
        Exit Sub
    End If

    ' --- Build the update SQL
    Dim sql As String
    sql = "UPDATE Tickets SET " & _
          "Title = '" & EscapeSQL(txtTitle.text) & "', " & _
          "Description = '" & EscapeSQL(txtDescription.text) & "', " & _
          "Priority = '" & EscapeSQL(cmbPriority.text) & "', " & _
          "Status = '" & EscapeSQL(cmbStatus.text) & "' " & _
          "WHERE TicketID = " & TicketID

    Debug.Print "Executing SQL: " & sql
    ExecuteSQL sql

    ' --- If Resolved or Closed, insert into Responses
    If cmbStatus.text = "Resolved" Or cmbStatus.text = "Closed" Then
        Dim responseSQL As String
        responseSQL = "INSERT INTO Responses (TicketID, ResponseDate) " & _
                      "VALUES (" & TicketID & ", #" & Format(Now, "yyyy-mm-dd hh:nn:ss") & "#)"
        
        Debug.Print "Executing Response Insert SQL: " & responseSQL
        ExecuteSQL responseSQL
    End If

    ' Reload both the grid and ticket IDs
    LoadTickets
    LoadTicketIDs

    MsgBox "Ticket #" & TicketID & " updated successfully.", vbInformation
    Exit Sub

UpdateError:
    MsgBox "Error updating ticket: " & Err.Description, vbCritical
End Sub




' Helper function to prevent SQL injection
Private Function EscapeSQL(text As String) As String
    If IsNull(text) Then
        EscapeSQL = ""
    Else
        EscapeSQL = Replace(text, "'", "''")
    End If
End Function


Private Sub Label8_Click()
   On Error GoTo UpdateError

    If cmbTicketID.ListIndex = -1 Then
        MsgBox "Please select a ticket.", vbExclamation
        Exit Sub
    End If

    Dim TicketID As Long
    TicketID = Val(cmbTicketID.text) ' Get TicketID from the combobox

    If Trim(txtTitle.text) = "" Then
        MsgBox "Title cannot be empty", vbExclamation
        Exit Sub
    End If

    ' --- Build the update SQL
    Dim sql As String
    sql = "UPDATE Tickets SET " & _
          "Title = '" & EscapeSQL(txtTitle.text) & "', " & _
          "Description = '" & EscapeSQL(txtDescription.text) & "', " & _
          "Priority = '" & EscapeSQL(cmbPriority.text) & "', " & _
          "Status = '" & EscapeSQL(cmbStatus.text) & "' " & _
          "WHERE TicketID = " & TicketID

    Debug.Print "Executing SQL: " & sql
    ExecuteSQL sql

    ' --- If Resolved or Closed, insert into Responses
    If cmbStatus.text = "Resolved" Or cmbStatus.text = "Closed" Then
        Dim responseSQL As String
        responseSQL = "INSERT INTO Responses (TicketID, ResponseDate) " & _
                      "VALUES (" & TicketID & ", #" & Format(Now, "yyyy-mm-dd hh:nn:ss") & "#)"
        
        Debug.Print "Executing Response Insert SQL: " & responseSQL
        ExecuteSQL responseSQL
    End If

    ' Reload both the grid and ticket IDs
    LoadTickets
    LoadTicketIDs

    MsgBox "Ticket #" & TicketID & " updated successfully.", vbInformation
    Exit Sub

UpdateError:
    MsgBox "Error updating ticket: " & Err.Description, vbCritical
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
BtnSave.BackColor = vbWhite
BtnSave.ForeColor = RGB(130, 0, 12)
ShapeSave.BackColor = vbWhite
ShapeSave.BorderColor = RGB(130, 0, 12)

BtnBack.BackColor = vbWhite
BtnBack.ForeColor = RGB(130, 6, 12)
ShapeBack.BackColor = vbWhite
ShapeBack.BorderColor = RGB(130, 6, 12)








End Sub
