Attribute VB_Name = "modGlobal"
Option Explicit

'=== GLOBAL USER VARIABLES ===
Public gUserID As Long
Public gUsername As String
Public gFullName As String
Public gUserRole As String

Attribute VB_Name = "modGlobal"
Option Explicit

'========================================
'=== APPLICATION CONSTANTS ===
'========================================
Public Const APP_NAME As String = "Billing System"
Public Const APP_VERSION As String = "1.0"
Public Const APP_YEAR As String = "2016"

'=== DATABASE CONSTANTS ===
Public Const DB_SERVER As String = "(local)"
Public Const DB_NAME As String = "BillingDB"
Public Const DB_USER As String = "sa"
Public Const DB_PASSWORD As String = "Admin123"

'=== CONSTANTES DE IMPRESORA ===
Public Const PRINTER_NAME As String = "\\SERVIDOR\TicketPrinter"

'=== FUNCIONES GLOBALES ===

Public Function LogAuditEvent(strEventType As String, strDescription As String) As Boolean
    'Register event in audit table
    Dim db As clsDatabase
    Dim strSQL As String
    
    On Error GoTo ErrorHandler
    
    Set db = New clsDatabase
    db.OpenConnection
    
    strSQL = "INSERT INTO AuditLog (EventType, EventDescription, UserID, EventDate) " & _
             "VALUES ('" & strEventType & "', " & _
             "'" & Replace(strDescription, "'", "''") & "', " & _
             gUserID & ", GETDATE())"
    
    db.ExecuteNonQuery strSQL
    db.CloseConnection
    
    LogAuditEvent = True
    Exit Function
    
ErrorHandler:
    LogAuditEvent = False
End Function

Public Function ValidateRUC(strRUC As String) As Boolean
    'Validate RUC format (11 numeric digits)
    Dim i As Integer
    
    ValidateRUC = False
    
    If Len(strRUC) <> 11 Then Exit Function
    
    For i = 1 To Len(strRUC)
        If Not IsNumeric(Mid(strRUC, i, 1)) Then Exit Function
    Next i
    
    ValidateRUC = True
End Function

Public Function ValidateDNI(strDNI As String) As Boolean
    'Validate DNI format (8 numeric digits)
    Dim i As Integer
    
    ValidateDNI = False
    
    If Len(strDNI) <> 8 Then Exit Function
    
    For i = 1 To Len(strDNI)
        If Not IsNumeric(Mid(strDNI, i, 1)) Then Exit Function
    Next i
    
    ValidateDNI = True
End Function

Public Function FormatCurrency(dblAmount As Double) As String
    'Formatear monto como moneda
    FormatCurrency = "S/. " & Format(dblAmount, "###,##0.00")
End Function

Public Function NumberToWords(dblNumber As Double) As String
    'Convert number to words for invoice printing
    Dim lngEntero As Long
    Dim intDecimal As Integer
    Dim strResult As String
    
    lngEntero = Fix(dblNumber)
    intDecimal = (dblNumber - lngEntero) * 100
    
    strResult = ConvertirEnteroALetras(lngEntero)
    
    If intDecimal > 0 Then
        strResult = strResult & " AND " & Format(intDecimal, "00") & "/100"
    Else
        strResult = strResult & " AND 00/100"
    End If
    
    NumberToWords = UCase(strResult) & " SOLES"
End Function

Private Function ConvertirEnteroALetras(lngNumero As Long) As String
    'Simplified implementation
    Dim strUnidades() As String
    Dim strDecenas() As String
    Dim strCentenas() As String
    
    strUnidades = Split("CERO,UNO,DOS,TRES,CUATRO,CINCO,SEIS,SIETE,OCHO,NUEVE", ",")
    
    'Basic implementation for numbers up to 999
    If lngNumero >= 0 And lngNumero <= 9 Then
        ConvertirEnteroALetras = strUnidades(lngNumero)
    ElseIf lngNumero >= 10 And lngNumero <= 99 Then
        ConvertirEnteroALetras = "VALUE BETWEEN 10 AND 99"
    Else
        ConvertirEnteroALetras = "VALOR MAYOR A 99"
    End If
End Function

Public Function ValidateEmail(strEmail As String) As Boolean
    'Validate email format
    ValidateEmail = False
    
    If InStr(strEmail, "@") > 0 And InStr(strEmail, ".") > 0 Then
        ValidateEmail = True
    End If
End Function

Public Function GetConfigValue(strKey As String) As String
    'Get configuration value from DB
    Dim db As clsDatabase
    Dim rs As ADODB.Recordset
    Dim strSQL As String
    
    On Error GoTo ErrorHandler
    
    Set db = New clsDatabase
    db.OpenConnection
    
    strSQL = "SELECT ConfigValue FROM Configuration WHERE ConfigKey = '" & strKey & "'"
    Set rs = db.ExecuteQuery(strSQL)
    
    If Not rs.EOF Then
        GetConfigValue = rs("ConfigValue")
    Else
        GetConfigValue = ""
    End If
    
    rs.Close
    db.CloseConnection
    
    Exit Function
    
ErrorHandler:
    GetConfigValue = ""
End Function

Public Sub SetConfigValue(strKey As String, strValue As String)
    'Save configuration value in DB
    Dim db As clsDatabase
    Dim strSQL As String
    
    On Error Resume Next
    
    Set db = New clsDatabase
    db.OpenConnection
    
    strSQL = "UPDATE Configuration SET ConfigValue = '" & strValue & "' " & _
             "WHERE ConfigKey = '" & strKey & "'"
    
    If db.ExecuteNonQuery(strSQL) = 0 Then
        strSQL = "INSERT INTO Configuration (ConfigKey, ConfigValue) " & _
                 "VALUES ('" & strKey & "', '" & strValue & "')"
        db.ExecuteNonQuery strSQL
    End If
    
    db.CloseConnection
End Sub

Public Function GenerateBarcode(strCode As String) As String
    'Generate barcode (simplified implementation)
    GenerateBarcode = "*" & strCode & "*"
End Function

Public Function CheckStock(lngProductID As Long, dblQuantity As Double) As Boolean
    'Verificar disponibilidad de stock
    Dim db As clsDatabase
    Dim rs As ADODB.Recordset
    Dim strSQL As String
    Dim dblAvailableStock As Double
    
    On Error GoTo ErrorHandler
    
    Set db = New clsDatabase
    db.OpenConnection
    
    strSQL = "SELECT StockQuantity FROM Products WHERE ProductID = " & lngProductID
    Set rs = db.ExecuteQuery(strSQL)
    
    If Not rs.EOF Then
        dblAvailableStock = rs("StockQuantity")
        CheckStock = (dblAvailableStock >= dblQuantity)
    Else
        CheckStock = False
    End If
    
    rs.Close
    db.CloseConnection
    
    Exit Function
    
ErrorHandler:
    CheckStock = False
End Function

Public Sub UpdateStock(lngProductID As Long, dblQuantity As Double, strMovementType As String)
    'Update product stock
    Dim db As clsDatabase
    Dim strSQL As String
    
    On Error Resume Next
    
    Set db = New clsDatabase
    db.OpenConnection
    
    If UCase(strMovementType) = "OUT" Then
        strSQL = "UPDATE Products SET StockQuantity = StockQuantity - " & dblQuantity & " " & _
                 "WHERE ProductID = " & lngProductID
    Else
        strSQL = "UPDATE Products SET StockQuantity = StockQuantity + " & dblQuantity & " " & _
                 "WHERE ProductID = " & lngProductID
    End If
    
    db.ExecuteNonQuery strSQL
    
    'Log movement to kardex
    strSQL = "INSERT INTO StockMovements (ProductID, MovementType, Quantity, MovementDate, UserID) " & _
             "VALUES (" & lngProductID & ", '" & strMovementType & "', " & dblQuantity & ", GETDATE(), " & gUserID & ")"
    
    db.ExecuteNonQuery strSQL
    db.CloseConnection
End Sub
