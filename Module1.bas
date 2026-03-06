Attribute VB_Name = "Module1"
' Module1.bas
Option Explicit

' Global Database Connection
Public gConn As ADODB.Connection

' Connect to MDB Database
Public Function ConnectToDB() As Boolean
  
    Dim dbPath As String
    
    ' Initialize connection
    Set gConn = New ADODB.Connection
    dbPath = App.Path & "\HelpDeskDB.mdb"  ' Ensure this file exists!
    
    ' Connection string for MDB (Access 2003)
    gConn.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & dbPath & ";"
    gConn.Open
    
    ConnectToDB = True
    Exit Function
    
ErrorHandler:
    MsgBox "Database Error #" & Err.Number & ": " & Err.Description & vbCrLf & _
           "Make sure:" & vbCrLf & _
           "1. The database exists at: " & dbPath & vbCrLf & _
           "2. Microsoft Jet 4.0 is installed", _
           vbCritical, "Connection Failed"
    ConnectToDB = False
End Function

' Close Database Connection
Public Sub DisconnectDB()
    On Error Resume Next
    If Not gConn Is Nothing Then
        If gConn.State = adStateOpen Then
            gConn.Close
        End If
        Set gConn = Nothing
    End If
End Sub

' Execute SQL Query (For INSERT/UPDATE/DELETE)
Public Sub ExecuteSQL(sqlQuery As String)
    On Error GoTo ErrorHandler
    If gConn.State <> adStateOpen Then ConnectToDB
    gConn.Execute sqlQuery
    Exit Sub
    
ErrorHandler:
    MsgBox "SQL Error: " & Err.Description, vbCritical
End Sub

' Get Recordset (For SELECT queries)
Public Function GetRecordset(sqlQuery As String) As ADODB.Recordset
    On Error GoTo ErrorHandler
    Dim rs As New ADODB.Recordset
    
    If gConn.State <> adStateOpen Then ConnectToDB
    rs.CursorLocation = adUseClient
    rs.Open sqlQuery, gConn, adOpenStatic, adLockReadOnly
    Set GetRecordset = rs
    Exit Function
    
ErrorHandler:
    MsgBox "Recordset Error: " & Err.Description, vbCritical
    Set GetRecordset = Nothing
End Function

Public Function UserLogin(username As String, password As String) As Boolean
    ' (Alternative centralized login function)
    Dim rs As ADODB.Recordset
    Dim sql As String
    
    sql = "SELECT 1 FROM Users WHERE Username='" & EscapeSQL(username) & "' AND Password='" & EscapeSQL(password) & "'"
    Set rs = GetRecordset(sql)
    
    UserLogin = Not rs.EOF
    rs.Close
End Function

Public Function EscapeSQL(strText As String) As String
    EscapeSQL = Replace(strText, "'", "''")
End Function

