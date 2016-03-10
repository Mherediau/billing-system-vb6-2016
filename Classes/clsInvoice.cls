VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsInvoice"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'=== INVOICE MANAGEMENT CLASS ===

'=== PRIVATE PROPERTIES ===
Private m_InvoiceID As Long
Private m_InvoiceNumber As String
Private m_InvoiceDate As Date
Private m_CustomerID As Long
Private m_PaymentTerm As String
Private m_Subtotal As Double
Private m_TaxAmount As Double
Private m_TotalAmount As Double
Private m_Status As String
Private m_CreatedBy As Long
Private m_CreatedDate As Date

'Items collection
Private m_Items As Collection

'=== PUBLIC PROPERTIES ===
Public Property Get InvoiceID() As Long
    InvoiceID = m_InvoiceID
End Property

Public Property Let InvoiceID(Value As Long)
    m_InvoiceID = Value
End Property

Public Property Get InvoiceNumber() As String
    InvoiceNumber = m_InvoiceNumber
End Property

Public Property Let InvoiceNumber(Value As String)
    m_InvoiceNumber = Value
End Property

Public Property Get InvoiceDate() As Date
    InvoiceDate = m_InvoiceDate
End Property

Public Property Let InvoiceDate(Value As Date)
    m_InvoiceDate = Value
End Property

Public Property Get CustomerID() As Long
    CustomerID = m_CustomerID
End Property

Public Property Let CustomerID(Value As Long)
    m_CustomerID = Value
End Property

Public Property Get PaymentTerm() As String
    PaymentTerm = m_PaymentTerm
End Property

Public Property Let PaymentTerm(Value As String)
    m_PaymentTerm = Value
End Property

Public Property Get Subtotal() As Double
    Subtotal = m_Subtotal
End Property

Public Property Let Subtotal(Value As Double)
    m_Subtotal = Value
End Property

Public Property Get TaxAmount() As Double
    TaxAmount = m_TaxAmount
End Property

Public Property Let TaxAmount(Value As Double)
    m_TaxAmount = Value
End Property

Public Property Get TotalAmount() As Double
    TotalAmount = m_TotalAmount
End Property

Public Property Let TotalAmount(Value As Double)
    m_TotalAmount = Value
End Property

Public Property Get Status() As String
    Status = m_Status
End Property

Public Property Let Status(Value As String)
    m_Status = Value
End Property

Public Property Get CreatedBy() As Long
    CreatedBy = m_CreatedBy
End Property

Public Property Let CreatedBy(Value As Long)
    m_CreatedBy = Value
End Property

'=== PUBLIC METHODS ===

Public Sub AddItem(strProductCode As String, dblQuantity As Double, _
                   dblUnitPrice As Double, dblDiscount As Double, dblTaxRate As Double)
    'Add item to invoice
    Dim objItem As New clsInvoiceItem
    
    objItem.ProductCode = strProductCode
    objItem.Quantity = dblQuantity
    objItem.UnitPrice = dblUnitPrice
    objItem.Discount = dblDiscount
    objItem.TaxRate = dblTaxRate
    objItem.CalculateTotal
    
    m_Items.Add objItem
End Sub

Public Sub RemoveItem(intIndex As Integer)
    'Remove item from invoice
    m_Items.Remove intIndex
End Sub

Public Function GetItem(intIndex As Integer) As clsInvoiceItem
    'Get item by index
    Set GetItem = m_Items(intIndex)
End Function

Public Property Get ItemCount() As Integer
    'Get item count
    ItemCount = m_Items.Count
End Property

Public Function Save() As Long
    'Save invoice to database
    Dim db As clsDatabase
    Dim strSQL As String
    Dim lngInvoiceID As Long
    Dim i As Integer
    Dim objItem As clsInvoiceItem
    
    On Error GoTo ErrorHandler
    
    Set db = New clsDatabase
    db.OpenConnection
    db.BeginTransaction
    
    'Insert invoice header
    strSQL = "INSERT INTO Invoices (InvoiceNumber, InvoiceDate, CustomerID, " & _
             "PaymentTerm, Subtotal, TaxAmount, TotalAmount, Status, CreatedBy, CreatedDate) " & _
             "VALUES ('" & m_InvoiceNumber & "', " & _
             "'" & Format(m_InvoiceDate, "YYYY-MM-DD") & "', " & _
             m_CustomerID & ", " & _
             "'" & m_PaymentTerm & "', " & _
             m_Subtotal & ", " & _
             m_TaxAmount & ", " & _
             m_TotalAmount & ", " & _
             "'ACTIVE', " & _
             m_CreatedBy & ", GETDATE())"
    
    db.ExecuteNonQuery strSQL
    lngInvoiceID = db.GetLastInsertedID()
    
    'Insert invoice items
    For i = 1 To m_Items.Count
        Set objItem = m_Items(i)
        
        strSQL = "INSERT INTO InvoiceDetails (InvoiceID, ProductCode, Quantity, " & _
                 "UnitPrice, Discount, TaxRate, LineTotal) " & _
                 "VALUES (" & lngInvoiceID & ", " & _
                 "'" & objItem.ProductCode & "', " & _
                 objItem.Quantity & ", " & _
                 objItem.UnitPrice & ", " & _
                 objItem.Discount & ", " & _
                 objItem.TaxRate & ", " & _
                 objItem.LineTotal & ")"
        
        db.ExecuteNonQuery strSQL
        
        'Update stock
        UpdateStock GetProductIDByCode(objItem.ProductCode), objItem.Quantity, "OUT"
    Next i
    
    db.CommitTransaction
    db.CloseConnection
    
    m_InvoiceID = lngInvoiceID
    Save = lngInvoiceID
    
    Exit Function
    
ErrorHandler:
    db.RollbackTransaction
    db.CloseConnection
    Save = 0
    Err.Raise Err.Number, "clsInvoice.Save", Err.Description
End Function

Public Function Load(lngInvoiceID As Long) As Boolean
    'Load invoice from database
    Dim db As clsDatabase
    Dim rs As ADODB.Recordset
    Dim rsDetails As ADODB.Recordset
    Dim strSQL As String
    
    On Error GoTo ErrorHandler
    
    Set db = New clsDatabase
    db.OpenConnection
    
    'Load header
    strSQL = "SELECT * FROM Invoices WHERE InvoiceID = " & lngInvoiceID
    Set rs = db.ExecuteQuery(strSQL)
    
    If Not rs.EOF Then
        m_InvoiceID = rs("InvoiceID")
        m_InvoiceNumber = rs("InvoiceNumber")
        m_InvoiceDate = rs("InvoiceDate")
        m_CustomerID = rs("CustomerID")
        m_PaymentTerm = rs("PaymentTerm")
        m_Subtotal = rs("Subtotal")
        m_TaxAmount = rs("TaxAmount")
        m_TotalAmount = rs("TotalAmount")
        m_Status = rs("Status")
        m_CreatedBy = rs("CreatedBy")
        m_CreatedDate = rs("CreatedDate")
    Else
        Load = False
        Exit Function
    End If
    
    rs.Close
    
    'Load details
    m_Items.Clear
    strSQL = "SELECT * FROM InvoiceDetails WHERE InvoiceID = " & lngInvoiceID
    Set rsDetails = db.ExecuteQuery(strSQL)
    
    While Not rsDetails.EOF
        AddItem rsDetails("ProductCode"), _
                rsDetails("Quantity"), _
                rsDetails("UnitPrice"), _
                rsDetails("Discount"), _
                rsDetails("TaxRate")
        rsDetails.MoveNext
    Wend
    
    rsDetails.Close
    db.CloseConnection
    
    Load = True
    Exit Function
    
ErrorHandler:
    Load = False
    db.CloseConnection
End Function

Public Function Delete() As Boolean
    'Delete invoice (mark as canceled)
    Dim db As clsDatabase
    Dim strSQL As String
    
    On Error GoTo ErrorHandler
    
    Set db = New clsDatabase
    db.OpenConnection
    
    strSQL = "UPDATE Invoices SET Status = 'CANCELLED' WHERE InvoiceID = " & m_InvoiceID
    db.ExecuteNonQuery strSQL
    
    'Log audit event
    LogAuditEvent "INVOICE_CANCEL", "Invoice cancelled: " & m_InvoiceNumber
    
    db.CloseConnection
    Delete = True
    
    Exit Function
    
ErrorHandler:
    Delete = False
    db.CloseConnection
End Function

Public Sub CalculateTotals()
    'Calculate invoice totals
    Dim i As Integer
    Dim objItem As clsInvoiceItem
    
    m_Subtotal = 0
    m_TaxAmount = 0
    
    For i = 1 To m_Items.Count
        Set objItem = m_Items(i)
        m_Subtotal = m_Subtotal + objItem.LineTotal
    Next i
    
    m_TaxAmount = m_Subtotal * 0.18 'IGV 18%
    m_TotalAmount = m_Subtotal + m_TaxAmount
End Sub

'=== AUXILIARY FUNCTIONS ===

Private Function GetProductIDByCode(strProductCode As String) As Long
    Dim db As clsDatabase
    Dim rs As ADODB.Recordset
    Dim strSQL As String
    
    Set db = New clsDatabase
    db.OpenConnection
    
    strSQL = "SELECT ProductID FROM Products WHERE ProductCode = '" & strProductCode & "'"
    Set rs = db.ExecuteQuery(strSQL)
    
    If Not rs.EOF Then
        GetProductIDByCode = rs("ProductID")
    Else
        GetProductIDByCode = 0
    End If
    
    rs.Close
    db.CloseConnection
End Function

'=== INITIALIZATION ===

Private Sub Class_Initialize()
    'Initialize items collection
    Set m_Items = New Collection
    m_Status = "PENDING"
    m_InvoiceDate = Date
End Sub

Private Sub Class_Terminate()
    'Clear collection
    Set m_Items = Nothing
End Sub
