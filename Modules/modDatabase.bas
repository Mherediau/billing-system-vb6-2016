Attribute VB_Name = "modDatabase"
Option Explicit

'=== DATABASE FUNCTIONS ===

Public Function GetConnectionString() As String
    'Build connection string
    GetConnectionString = "Provider=SQLOLEDB;" & _
                         "Data Source=" & DB_SERVER & ";" & _
                         "Initial Catalog=" & DB_NAME & ";" & _
                         "User ID=" & DB_USER & ";" & _
                         "Password=" & DB_PASSWORD & ";"
End Function

Public Function TestConnection() As Boolean
    'Test database connection
    Dim conn As New ADODB.Connection
    
    On Error GoTo ErrorHandler
    
    conn.ConnectionString = GetConnectionString()
    conn.Open
    conn.Close
    
    TestConnection = True
    Exit Function
    
ErrorHandler:
    TestConnection = False
End Function

Public Function ExecuteScalar(strSQL As String) As Variant
    'Execute query and return single value
    Dim conn As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    
    On Error GoTo ErrorHandler
    
    conn.ConnectionString = GetConnectionString()
    conn.Open
    
    Set rs = conn.Execute(strSQL)
    
    If Not rs.EOF Then
        ExecuteScalar = rs(0)
    Else
        ExecuteScalar = Null
    End If
    
    rs.Close
    conn.Close
    
    Exit Function
    
ErrorHandler:
    ExecuteScalar = Null
End Function

Public Function BackupDatabase(strBackupPath As String) As Boolean
    'Perform database backup
    Dim conn As New ADODB.Connection
    Dim strSQL As String
    
    On Error GoTo ErrorHandler
    
    conn.ConnectionString = GetConnectionString()
    conn.Open
    
    strSQL = "BACKUP DATABASE " & DB_NAME & " TO DISK = '" & strBackupPath & "'"
    conn.Execute strSQL
    
    conn.Close
    BackupDatabase = True
    
    Exit Function
    
ErrorHandler:
    BackupDatabase = False
End Function

Public Function RestoreDatabase(strBackupPath As String) As Boolean
    'Restore database from backup
    Dim conn As New ADODB.Connection
    Dim strSQL As String
    
    On Error GoTo ErrorHandler
    
    conn.ConnectionString = GetConnectionString()
    conn.Open
    
    'Close active connections
    strSQL = "ALTER DATABASE " & DB_NAME & " SET SINGLE_USER WITH ROLLBACK IMMEDIATE"
    conn.Execute strSQL
    
    'Restore
    strSQL = "RESTORE DATABASE " & DB_NAME & " FROM DISK = '" & strBackupPath & "' WITH REPLACE"
    conn.Execute strSQL
    
    'Return to multi-user mode
    strSQL = "ALTER DATABASE " & DB_NAME & " SET MULTI_USER"
    conn.Execute strSQL
    
    conn.Close
    RestoreDatabase = True
    
    Exit Function
    
ErrorHandler:
    RestoreDatabase = False
End Function

Public Sub CompactDatabase()
    'Compact database
    Dim conn As New ADODB.Connection
    
    On Error Resume Next
    
    conn.ConnectionString = GetConnectionString()
    conn.Open
    
    conn.Execute "DBCC SHRINKDATABASE(" & DB_NAME & ")"
    conn.Close
End Sub

Public Function GetDatabaseSize() As Double
    'Get database size in MB
    Dim strSQL As String
    
    strSQL = "SELECT SUM(size) * 8 / 1024 AS SizeMB " & _
             "FROM sys.master_files " & _
             "WHERE database_id = DB_ID('" & DB_NAME & "')"
    
    GetDatabaseSize = ExecuteScalar(strSQL)
End Function

Public Function GetTableRecordCount(strTableName As String) As Long
    'Get record count from table
    Dim strSQL As String
    
    strSQL = "SELECT COUNT(*) FROM " & strTableName
    GetTableRecordCount = ExecuteScalar(strSQL)
End Function

Public Sub ClearTable(strTableName As String)
    'Empty table (DELETE)
    Dim conn As New ADODB.Connection
    
    On Error Resume Next
    
    conn.ConnectionString = GetConnectionString()
    conn.Open
    conn.Execute "DELETE FROM " & strTableName
    conn.Close
End Sub

Public Sub TruncateTable(strTableName As String)
    'Truncate table (TRUNCATE)
    Dim conn As New ADODB.Connection
    
    On Error Resume Next
    
    conn.ConnectionString = GetConnectionString()
    conn.Open
    conn.Execute "TRUNCATE TABLE " & strTableName
    conn.Close
End Sub
