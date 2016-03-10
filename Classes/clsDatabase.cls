VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsDatabase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ========================================
' DATABASE MANAGEMENT CLASS
' ========================================
' Handles all database operations
' with transactions and connection pooling
' ========================================

Private m_Connection As ADODB.Connection
Private m_IsConnected As Boolean

'=== PROPERTIES ===
Public Property Get IsConnected() As Boolean
    IsConnected = m_IsConnected
End Property

'=== PUBLIC METHODS ===

Public Function OpenConnection() As Boolean
    'Open database connection
    On Error GoTo ErrorHandler
    
    Set m_Connection = New ADODB.Connection
    m_Connection.ConnectionString = GetConnectionString()
    m_Connection.ConnectionTimeout = 30
    m_Connection.CommandTimeout = 120
    m_Connection.Open
    
    m_IsConnected = True
    OpenConnection = True
    
    Exit Function
    
ErrorHandler:
    m_IsConnected = False
    OpenConnection = False
    Err.Raise Err.Number, "clsDatabase.OpenConnection", Err.Description
End Function

Public Sub CloseConnection()
    'Close connection
    On Error Resume Next
    
    If Not m_Connection Is Nothing Then
        If m_Connection.State = adStateOpen Then
            m_Connection.Close
        End If
        Set m_Connection = Nothing
    End If
    
    m_IsConnected = False
End Sub

Public Function ExecuteQuery(strSQL As String) As ADODB.Recordset
    'Execute SELECT query and return recordset
    Dim rs As New ADODB.Recordset
    
    On Error GoTo ErrorHandler
    
    If Not m_IsConnected Then
        Err.Raise vbObjectError + 1000, "clsDatabase.ExecuteQuery", "No active connection available"
    End If
    
    rs.CursorLocation = adUseClient
    rs.Open strSQL, m_Connection, adOpenStatic, adLockReadOnly
    
    Set ExecuteQuery = rs
    Exit Function
    
ErrorHandler:
    Err.Raise Err.Number, "clsDatabase.ExecuteQuery", Err.Description
End Function

Public Function ExecuteNonQuery(strSQL As String) As Long
    'Execute INSERT, UPDATE, DELETE command and return affected rows
    Dim lngRecordsAffected As Long
    
    On Error GoTo ErrorHandler
    
    If Not m_IsConnected Then
        Err.Raise vbObjectError + 1000, "clsDatabase.ExecuteNonQuery", "No active connection available"
    End If
    
    m_Connection.Execute strSQL, lngRecordsAffected
    ExecuteNonQuery = lngRecordsAffected
    
    Exit Function
    
ErrorHandler:
    ExecuteNonQuery = -1
    Err.Raise Err.Number, "clsDatabase.ExecuteNonQuery", Err.Description
End Function

Public Function ExecuteStoredProcedure(strProcName As String, ParamArray Params() As Variant) As ADODB.Recordset
    'Execute stored procedure with parameters
    Dim cmd As New ADODB.Command
    Dim rs As New ADODB.Recordset
    Dim i As Integer
    Dim prm As ADODB.Parameter
    
    On Error GoTo ErrorHandler
    
    If Not m_IsConnected Then
        Err.Raise vbObjectError + 1000, "clsDatabase.ExecuteStoredProcedure", "No active connection available"
    End If
    
    With cmd
        .ActiveConnection = m_Connection
        .CommandType = adCmdStoredProc
        .CommandText = strProcName
        .CommandTimeout = 120
        
        'Add parameters
        For i = LBound(Params) To UBound(Params) Step 2
            Set prm = .CreateParameter(Params(i), adVarChar, adParamInput, 255, Params(i + 1))
            .Parameters.Append prm
        Next i
        
        Set rs = .Execute
    End With
    
    Set ExecuteStoredProcedure = rs
    Exit Function
    
ErrorHandler:
    Err.Raise Err.Number, "clsDatabase.ExecuteStoredProcedure", Err.Description
End Function

Public Function BeginTransaction() As Boolean
    'Start transaction
    On Error GoTo ErrorHandler
    
    If Not m_IsConnected Then
        Err.Raise vbObjectError + 1000, "clsDatabase.BeginTransaction", "No active connection available"
    End If
    
    m_Connection.BeginTrans
    BeginTransaction = True
    
    Exit Function
    
ErrorHandler:
    BeginTransaction = False
    Err.Raise Err.Number, "clsDatabase.BeginTransaction", Err.Description
End Function

Public Function CommitTransaction() As Boolean
    'Commit transaction
    On Error GoTo ErrorHandler
    
    If Not m_IsConnected Then
        Err.Raise vbObjectError + 1000, "clsDatabase.CommitTransaction", "No active connection available"
    End If
    
    m_Connection.CommitTrans
    CommitTransaction = True
    
    Exit Function
    
ErrorHandler:
    CommitTransaction = False
    Err.Raise Err.Number, "clsDatabase.CommitTransaction", Err.Description
End Function

Public Function RollbackTransaction() As Boolean
    'Rollback transaction
    On Error GoTo ErrorHandler
    
    If Not m_IsConnected Then
        Err.Raise vbObjectError + 1000, "clsDatabase.RollbackTransaction", "No active connection available"
    End If
    
    m_Connection.RollbackTrans
    RollbackTransaction = True
    
    Exit Function
    
ErrorHandler:
    RollbackTransaction = False
    Err.Raise Err.Number, "clsDatabase.RollbackTransaction", Err.Description
End Function

Public Function GetLastInsertedID() As Long
    'Get last inserted ID
    Dim rs As ADODB.Recordset
    
    On Error GoTo ErrorHandler
    
    Set rs = ExecuteQuery("SELECT @@IDENTITY AS LastID")
    
    If Not rs.EOF Then
        GetLastInsertedID = rs("LastID")
    Else
        GetLastInsertedID = 0
    End If
    
    rs.Close
    Exit Function
    
ErrorHandler:
    GetLastInsertedID = 0
End Function

Public Function SQLEscape(strValue As String) As String
    'Escape single quotes in SQL values
    SQLEscape = Replace(strValue, "'", "''")
End Function

'=== CLEANUP EVENT ===
Private Sub Class_Terminate()
    ' Close connection when object is destroyed
    CloseConnection
End Sub
