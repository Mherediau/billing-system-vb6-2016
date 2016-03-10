VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmInvoice 
   Caption         =   "New Invoice"
   ClientHeight    =   9060
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   14400
   LinkTopic       =   "Form1"
   ScaleHeight     =   9000
   ScaleWidth      =   14400
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraEncabezado 
      Caption         =   "Invoice Header"
      Height          =   2055
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   14175
      Begin VB.ComboBox cboCliente 
         Height          =   315
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   360
         Width           =   4695
      End
      Begin VB.TextBox txtNumeroFactura 
         Enabled         =   0   'False
         Height          =   315
         Left            =   9000
         Locked          =   -1  'True
         TabIndex        =   2
         Top             =   360
         Width           =   1815
      End
      Begin VB.TextBox txtFecha 
         Enabled         =   0   'False
         Height          =   315
         Left            =   11640
         Locked          =   -1  'True
         TabIndex        =   3
         Top             =   360
         Width           =   2295
      End
      Begin VB.TextBox txtRUC 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   4
         Top             =   840
         Width           =   2295
      End
      Begin VB.TextBox txtDireccion 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1680
         Locked          =   -1  'True
         TabIndex        =   5
         Top             =   1320
         Width           =   7095
      End
      Begin VB.TextBox txtTelefono 
         Enabled         =   0   'False
         Height          =   315
         Left            =   9720
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   1320
         Width           =   2295
      End
      Begin VB.ComboBox cboCondicionPago 
         Height          =   315
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   1800
         Width           =   2295
      End
      Begin VB.Label lblLabels 
         Caption         =   "Cliente:"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   14
         Top             =   420
         Width           =   975
      End
      Begin VB.Label lblLabels 
         Caption         =   "Invoice No.:"
         Height          =   255
         Index           =   1
         Left            =   7920
         TabIndex        =   13
         Top             =   420
         Width           =   1095
      End
      Begin VB.Label lblLabels 
         Caption         =   "Date:"
         Height          =   255
         Index           =   2
         Left            =   11040
         TabIndex        =   12
         Top             =   420
         Width           =   615
      End
      Begin VB.Label lblLabels 
         Caption         =   "RUC/DNI:"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   11
         Top             =   900
         Width           =   855
      End
      Begin VB.Label lblLabels 
         Caption         =   "Address:"
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   10
         Top             =   1380
         Width           =   975
      End
      Begin VB.Label lblLabels 
         Caption         =   "Phone:"
         Height          =   255
         Index           =   5
         Left            =   8880
         TabIndex        =   9
         Top             =   1380
         Width           =   855
      End
      Begin VB.Label lblLabels 
         Caption         =   "Condición Pago:"
         Height          =   255
         Index           =   6
         Left            =   240
         TabIndex        =   8
         Top             =   1860
         Width           =   1335
      End
   End
   Begin VB.Frame fraDetalle 
      Caption         =   "Invoice Details"
      Height          =   4335
      Left            =   120
      TabIndex        =   15
      Top             =   2400
      Width           =   14175
      Begin MSComctlLib.ListView lvDetalle 
         Height          =   3375
         Left            =   120
         TabIndex        =   16
         Top             =   720
         Width           =   13935
         _ExtentX        =   24580
         _ExtentY        =   5953
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   7
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "Code"
            Object.Width           =   1764
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "Description"
            Object.Width           =   5292
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "Quantity"
            Object.Width           =   1764
         EndProperty
         BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   3
            Text            =   "Unit Price"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   4
            Text            =   "Discount %"
            Object.Width           =   2117
         EndProperty
         BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   5
            Text            =   "IGV %"
            Object.Width           =   1764
         EndProperty
         BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   6
            Text            =   "Total"
            Object.Width           =   2540
         EndProperty
      End
      Begin VB.CommandButton cmdAgregarItem 
         Caption         =   "Add Item"
         Height          =   375
         Left            =   120
         TabIndex        =   19
         Top             =   4200
         Width           =   1455
      End
      Begin VB.CommandButton cmdEliminarItem 
         Caption         =   "Remove Item"
         Height          =   375
         Left            =   1680
         TabIndex        =   18
         Top             =   4200
         Width           =   1455
      End
      Begin VB.ComboBox cboProducto 
         Height          =   315
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   360
         Width           =   6495
      End
      Begin VB.Label lblProducto 
         Caption         =   "Producto:"
         Height          =   255
         Left            =   120
         TabIndex        =   20
         Top             =   420
         Width           =   855
      End
   End
   Begin VB.Frame fraTotales 
      Caption         =   "Totals"
      Height          =   1575
      Left            =   9720
      TabIndex        =   21
      Top             =   7200
      Width           =   4575
      Begin VB.TextBox txtSubtotal 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   315
         Left            =   2400
         Locked          =   -1  'True
         TabIndex        =   24
         Top             =   360
         Width           =   1935
      End
      Begin VB.TextBox txtIGV 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   315
         Left            =   2400
         Locked          =   -1  'True
         TabIndex        =   23
         Top             =   720
         Width           =   1935
      End
      Begin VB.TextBox txtTotal 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   2400
         Locked          =   -1  'True
         TabIndex        =   22
         Top             =   1080
         Width           =   1935
      End
      Begin VB.Label lblTotales 
         Caption         =   "Subtotal:"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   27
         Top             =   420
         Width           =   975
      End
      Begin VB.Label lblTotales 
         Caption         =   "IGV (18%):"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   26
         Top             =   780
         Width           =   975
      End
      Begin VB.Label lblTotales 
         Caption         =   "TOTAL:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   25
         Top             =   1140
         Width           =   975
      End
   End
   Begin VB.CommandButton cmdGuardar 
      Caption         =   "Save Invoice"
      Height          =   495
      Left            =   120
      TabIndex        =   28
      Top             =   8280
      Width           =   1695
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "Print"
      Height          =   495
      Left            =   1920
      TabIndex        =   29
      Top             =   8280
      Width           =   1695
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   495
      Left            =   3720
      TabIndex        =   30
      Top             =   8280
      Width           =   1695
   End
End
Attribute VB_Name = "frmInvoice"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private dblSubtotal As Double
Private dblIGV As Double
Private dblTotal As Double

Private Sub Form_Load()
    'Generate invoice number
    txtNumeroFactura.Text = GenerateInvoiceNumber()
    txtFecha.Text = Format(Date, "DD/MM/YYYY")
    
    'Load customers
    CargarClientes
    
    'Load products
    CargarProductos
    
    'Load payment terms
    cboCondicionPago.AddItem "Contado"
    cboCondicionPago.AddItem "Credit 15 days"
    cboCondicionPago.AddItem "Credit 30 days"
    cboCondicionPago.AddItem "Credit 60 days"
    cboCondicionPago.ListIndex = 0
    
    'Initialize totals
    CalcularTotales
End Sub

Private Sub CargarClientes()
    Dim db As clsDatabase
    Dim rs As ADODB.Recordset
    Dim strSQL As String
    
    On Error GoTo ErrorHandler
    
    Set db = New clsDatabase
    db.OpenConnection
    
    strSQL = "SELECT CustomerID, CustomerName FROM Customers WHERE IsActive = 1 ORDER BY CustomerName"
    Set rs = db.ExecuteQuery(strSQL)
    
    cboCliente.Clear
    While Not rs.EOF
        cboCliente.AddItem rs("CustomerName")
        cboCliente.ItemData(cboCliente.NewIndex) = rs("CustomerID")
        rs.MoveNext
    Wend
    
    rs.Close
    db.CloseConnection
    Set rs = Nothing
    Set db = Nothing
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error loading customers: " & Err.Description, vbCritical
End Sub

Private Sub CargarProductos()
    Dim db As clsDatabase
    Dim rs As ADODB.Recordset
    Dim strSQL As String
    
    On Error GoTo ErrorHandler
    
    Set db = New clsDatabase
    db.OpenConnection
    
    strSQL = "SELECT ProductID, ProductCode, ProductName, UnitPrice FROM Products WHERE IsActive = 1 ORDER BY ProductName"
    Set rs = db.ExecuteQuery(strSQL)
    
    cboProducto.Clear
    While Not rs.EOF
        cboProducto.AddItem rs("ProductCode") & " - " & rs("ProductName")
        cboProducto.ItemData(cboProducto.NewIndex) = rs("ProductID")
        rs.MoveNext
    Wend
    
    rs.Close
    db.CloseConnection
    Set rs = Nothing
    Set db = Nothing
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error loading products: " & Err.Description, vbCritical
End Sub

Private Sub cboCliente_Click()
    Dim db As clsDatabase
    Dim rs As ADODB.Recordset
    Dim strSQL As String
    Dim lngCustomerID As Long
    
    On Error GoTo ErrorHandler
    
    If cboCliente.ListIndex < 0 Then Exit Sub
    
    lngCustomerID = cboCliente.ItemData(cboCliente.ListIndex)
    
    Set db = New clsDatabase
    db.OpenConnection
    
    strSQL = "SELECT TaxID, Address, Phone FROM Customers WHERE CustomerID = " & lngCustomerID
    Set rs = db.ExecuteQuery(strSQL)
    
    If Not rs.EOF Then
        txtRUC.Text = IIf(IsNull(rs("TaxID")), "", rs("TaxID"))
        txtDireccion.Text = IIf(IsNull(rs("Address")), "", rs("Address"))
        txtTelefono.Text = IIf(IsNull(rs("Phone")), "", rs("Phone"))
    End If
    
    rs.Close
    db.CloseConnection
    Set rs = Nothing
    Set db = Nothing
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error loading customer data: " & Err.Description, vbCritical
End Sub

Private Sub cmdAgregarItem_Click()
    Dim frmItem As New frmInvoiceItem
    Dim itmX As ListItem
    
    If cboProducto.ListIndex < 0 Then
        MsgBox "Please select a product.", vbExclamation
        Exit Sub
    End If
    
    'Show item form
    frmItem.ProductID = cboProducto.ItemData(cboProducto.ListIndex)
    frmItem.Show vbModal
    
    'Si se agregó el item
    If frmItem.ItemAdded Then
        Set itmX = lvDetalle.ListItems.Add(, , frmItem.ProductCode)
        itmX.SubItems(1) = frmItem.ProductName
        itmX.SubItems(2) = frmItem.Quantity
        itmX.SubItems(3) = Format(frmItem.UnitPrice, "###,##0.00")
        itmX.SubItems(4) = Format(frmItem.Discount, "##0.00")
        itmX.SubItems(5) = Format(frmItem.TaxRate, "##0.00")
        itmX.SubItems(6) = Format(frmItem.LineTotal, "###,##0.00")
        
        CalcularTotales
    End If
    
    Unload frmItem
End Sub

Private Sub cmdEliminarItem_Click()
    If lvDetalle.SelectedItem Is Nothing Then
        MsgBox "Please select an item to remove.", vbExclamation
        Exit Sub
    End If
    
    If MsgBox("Are you sure you want to remove this item?", vbQuestion + vbYesNo) = vbYes Then
        lvDetalle.ListItems.Remove lvDetalle.SelectedItem.Index
        CalcularTotales
    End If
End Sub

Private Sub CalcularTotales()
    Dim i As Integer
    Dim dblLineTotal As Double
    
    dblSubtotal = 0
    
    For i = 1 To lvDetalle.ListItems.Count
        dblLineTotal = CDbl(lvDetalle.ListItems(i).SubItems(6))
        dblSubtotal = dblSubtotal + dblLineTotal
    Next i
    
    dblIGV = dblSubtotal * 0.18
    dblTotal = dblSubtotal + dblIGV
    
    txtSubtotal.Text = Format(dblSubtotal, "###,##0.00")
    txtIGV.Text = Format(dblIGV, "###,##0.00")
    txtTotal.Text = Format(dblTotal, "###,##0.00")
End Sub

Private Sub cmdGuardar_Click()
    Dim objInvoice As New clsInvoice
    Dim i As Integer
    Dim lngInvoiceID As Long
    
    On Error GoTo ErrorHandler
    
    'Validaciones
    If cboCliente.ListIndex < 0 Then
        MsgBox "Please select a customer.", vbExclamation
        cboCliente.SetFocus
        Exit Sub
    End If
    
    If lvDetalle.ListItems.Count = 0 Then
        MsgBox "Please add at least one item to the invoice.", vbExclamation
        Exit Sub
    End If
    
    'Save invoice
    objInvoice.InvoiceNumber = txtNumeroFactura.Text
    objInvoice.InvoiceDate = CDate(txtFecha.Text)
    objInvoice.CustomerID = cboCliente.ItemData(cboCliente.ListIndex)
    objInvoice.PaymentTerm = cboCondicionPago.Text
    objInvoice.Subtotal = dblSubtotal
    objInvoice.TaxAmount = dblIGV
    objInvoice.TotalAmount = dblTotal
    objInvoice.CreatedBy = gUserID
    
    'Add items
    For i = 1 To lvDetalle.ListItems.Count
        objInvoice.AddItem _
            lvDetalle.ListItems(i).Text, _
            CDbl(lvDetalle.ListItems(i).SubItems(2)), _
            CDbl(lvDetalle.ListItems(i).SubItems(3)), _
            CDbl(lvDetalle.ListItems(i).SubItems(4)), _
            CDbl(lvDetalle.ListItems(i).SubItems(5))
    Next i
    
    'Save to database
    lngInvoiceID = objInvoice.Save
    
    If lngInvoiceID > 0 Then
        MsgBox "Invoice saved successfully." & vbCrLf & "Number: " & txtNumeroFactura.Text, vbInformation
        
        LogAuditEvent "INVOICE_CREATE", "Invoice created: " & txtNumeroFactura.Text & " - Total: $" & dblTotal
        
        'Ask if wants to print
        If MsgBox("Do you want to print the invoice?", vbQuestion + vbYesNo) = vbYes Then
            ImprimirFactura lngInvoiceID
        End If
        
        Unload Me
    Else
        MsgBox "Error saving invoice.", vbCritical
    End If
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error saving invoice: " & Err.Description, vbCritical
End Sub

Private Sub cmdImprimir_Click()
    MsgBox "Print function under development", vbInformation
End Sub

Private Sub cmdCancelar_Click()
    If lvDetalle.ListItems.Count > 0 Then
        If MsgBox("Are you sure you want to cancel? Entered data will be lost.", vbQuestion + vbYesNo) = vbNo Then
            Exit Sub
        End If
    End If
    
    Unload Me
End Sub

Private Function GenerateInvoiceNumber() As String
    Dim db As clsDatabase
    Dim rs As ADODB.Recordset
    Dim strSQL As String
    Dim lngLastNumber As Long
    
    On Error GoTo ErrorHandler
    
    Set db = New clsDatabase
    db.OpenConnection
    
    strSQL = "SELECT MAX(InvoiceID) AS LastID FROM Invoices"
    Set rs = db.ExecuteQuery(strSQL)
    
    If Not rs.EOF Then
        lngLastNumber = IIf(IsNull(rs("LastID")), 0, rs("LastID"))
    Else
        lngLastNumber = 0
    End If
    
    rs.Close
    db.CloseConnection
    
    GenerateInvoiceNumber = "F001-" & Format(lngLastNumber + 1, "00000000")
    
    Exit Function
    
ErrorHandler:
    GenerateInvoiceNumber = "F001-00000001"
End Function

Private Sub ImprimirFactura(lngInvoiceID As Long)
    'Crystal Reports integration would go here
    MsgBox "Printing invoice #" & lngInvoiceID, vbInformation
End Sub
