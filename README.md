# Billing System - Visual Basic 6.0

## Legacy Project 2016

![Visual Basic 6.0](https://img.shields.io/badge/VB6-6.0-blue.svg)
![SQL Server](https://img.shields.io/badge/SQL%20Server-2008%20R2-red.svg)
![Status](https://img.shields.io/badge/Status-Production-green.svg)

## 📋 Project Description

Complete billing system developed in Visual Basic 6.0 with SQL Server 2008 R2. Manages sales, customers, products, and inventory for retail and distribution businesses with three-tier architecture and Crystal Reports integration.

## 🎯 Key Features

### User Management

- ✅ Login with authentication
- ✅ Role-based access control (Admin, Salesperson, Cashier)
- ✅ Session auditing
- ✅ Password encryption (XOR)

### Customer Management

- ✅ Customer registration (RUC/DNI validation)
- ✅ Contact and address information
- ✅ Credit limit control
- ✅ Purchase history tracking

### Product Management

- ✅ Product catalog with categories
- ✅ Stock control and alerts
- ✅ Pricing and cost management
- ✅ Barcode support
- ✅ Multiple units of measure

### Invoicing

- ✅ Invoice generation with line items
- ✅ Product search and selection
- ✅ Automatic tax calculation (18% IGV)
- ✅ Line-item discounts
- ✅ Multiple payment methods
- ✅ Print preview with Crystal Reports

### Reporting

- ✅ Sales reports by period
- ✅ Customer reports
- ✅ Product and inventory reports
- ✅ Low stock alerts
- ✅ Export to PDF/Excel

### Auditing

- ✅ Event logging
- ✅ Transaction recording
- ✅ Modification history
- ✅ User activity tracking

## 🛠️ Technologies Used

| Component           | Version | Description          |
| ------------------- | ------- | -------------------- |
| **Visual Basic**    | 6.0 SP6 | Development IDE      |
| **SQL Server**      | 2008 R2 | Database engine      |
| **ADO**             | 2.8     | ActiveX Data Objects |
| **Crystal Reports** | 8.5     | Report generation    |
| **MSCOMCTL**        | 6.0     | Common controls      |
| **COMDLG32**        | 6.0     | Common dialog        |
| **TABCTL32**        | 6.0     | Tabbed dialog        |

## 📁 Project Structure

```
VB6_BillingSystem_Implementation/
│
├── BillingSystem.vbp              # VB6 project file
│
├── Forms/                         # Application forms
│   ├── frmLogin.frm              # Login form (157 lines)
│   ├── frmMain.frm               # Main menu (254 lines)
│   ├── frmInvoice.frm            # Invoice creation (415 lines)
│   ├── frmCustomers.frm          # Customer management
│   ├── frmProducts.frm           # Product management
│   └── frmReports.frm            # Report viewer
│
├── Modules/                       # Standard modules
│   ├── modGlobal.bas             # Global variables & functions (197 lines)
│   ├── modDatabase.bas           # Database helper functions (135 lines)
│   └── modPrinter.bas            # Printing utilities
│
├── Classes/                       # Business classes
│   ├── clsDatabase.cls           # Database access layer (198 lines)
│   ├── clsInvoice.cls            # Invoice business logic (289 lines)
│   ├── clsCustomer.cls           # Customer management
│   └── clsProduct.cls            # Product management
│
├── Database/                      # Database scripts
│   ├── CreateDatabase.sql        # Schema creation (308 lines)
│   └── SampleData.sql            # Sample data
│
├── Reports/                       # Crystal Reports
│   ├── InvoiceReport.rpt         # Invoice template
│   ├── SalesReport.rpt           # Sales report
│   └── InventoryReport.rpt       # Inventory report
│
└── README.md                      # This file
```

## 🔧 Installation

### System Requirements

**Software:**

- Visual Basic 6.0 (SP6)
- SQL Server 2008 R2 or higher
- Windows XP/7/10/11 (with VB6 runtime)
- Crystal Reports 8.5
- ADO 2.8

**Hardware:**

- CPU: Pentium IV 2.0 GHz or higher
- RAM: 512 MB minimum (1 GB recommended)
- HDD: 100 MB free space
- Display: 1024x768 minimum

### Step 1: Setup Database

```sql
-- Execute in SQL Server Management Studio
-- 1. Open CreateDatabase.sql
-- 2. Execute the complete script
-- 3. Verify "BillingDB" database was created

USE master;
GO

CREATE DATABASE BillingDB;
GO

-- Execute remaining script...
```

### Step 2: Configure Connection

Edit in `modGlobal.bas`:

```vb
Public Const DB_SERVER As String = "(local)"      ' Change to your server
Public Const DB_NAME As String = "BillingDB"
Public Const DB_USER As String = "sa"             ' SQL Server user
Public Const DB_PASSWORD As String = "Admin123"   ' Password
```

### Step 3: Register ActiveX Components

```batch
REM Run as Administrator
regsvr32 C:\Windows\System32\MSCOMCTL.OCX
regsvr32 C:\Windows\System32\COMDLG32.OCX
regsvr32 C:\Windows\System32\TABCTL32.OCX
```

### Step 4: Compile Project

1. Open **BillingSystem.vbp** in Visual Basic 6.0
2. Menu: **File** → **Make BillingSystem.exe**
3. Select output folder
4. Click **OK**

### Step 5: First Run

```
Default credentials:
Username: admin
Password: admin123
```

⚠️ **IMPORTANT**: Change default password in production

## 📊 Database Structure

### Main Tables

#### USERS

```sql
- UserID (PK)
- Username (UNIQUE)
- Password (Encrypted XOR)
- FullName
- UserRole (Admin/Salesperson/Cashier)
- Active
- CreateDate
- LastLogin
```

#### CUSTOMERS

```sql
- CustomerID (PK)
- CustomerCode (UNIQUE)
- DocumentType (RUC/DNI)
- DocumentNumber
- CustomerName
- Address, City, Phone, Email
- CreditLimit
- CurrentBalance
- Active
```

#### PRODUCTS

```sql
- ProductID (PK)
- ProductCode (UNIQUE)
- Barcode
- ProductName
- Category
- UnitPrice
- Cost
- StockQuantity
- MinStock
- Active
```

#### INVOICES

```sql
- InvoiceID (PK)
- InvoiceNumber (UNIQUE)
- CustomerID (FK)
- InvoiceDate
- SubTotal
- IGV (18%)
- TotalAmount
- PaymentType
- Status
- UserID (FK)
```

#### INVOICE_DETAILS

```sql
- DetailID (PK)
- InvoiceID (FK)
- ProductID (FK)
- Quantity
- UnitPrice
- Discount
- LineTotal
```

#### STOCK_MOVEMENTS

```sql
- MovementID (PK)
- ProductID (FK)
- MovementType (IN/OUT/ADJUST)
- Quantity
- MovementDate
- Reference
- UserID (FK)
```

#### PAYMENTS

```sql
- PaymentID (PK)
- InvoiceID (FK)
- PaymentDate
- Amount
- PaymentMethod
- Reference
```

#### AUDIT_LOG

```sql
- LogID (PK)
- UserID (FK)
- Action
- TableName
- RecordID
- OldValue
- NewValue
- LogDate
```

#### CONFIGURATION

```sql
- ConfigKey (PK)
- ConfigValue
- Description
```

## 🔐 Security

### Password Encryption

```vb
Public Function EncryptPassword(strPassword As String) As String
    Dim i As Integer
    Dim strEncrypted As String

    For i = 1 To Len(strPassword)
        strEncrypted = strEncrypted & Chr(Asc(Mid(strPassword, i, 1)) Xor 123)
    Next i

    EncryptPassword = strEncrypted
End Function
```

### Role-Based Access Control

```vb
' In frmMain.Form_Load
Select Case gUserRole
    Case "Admin"
        ' Full access

    Case "Salesperson"
        mnuUsers.Enabled = False
        mnuConfiguration.Enabled = False

    Case "Cashier"
        mnuProducts.Enabled = False
        mnuReports.Enabled = False
End Select
```

## 📈 Usage

### Creating an Invoice

1. **Login** → Enter credentials
2. **Sales → New Invoice**
3. Select customer (or create new)
4. Add products:
   - Search by name/code
   - Enter quantity
   - Apply discounts if needed
5. Review totals (Subtotal, IGV, Total)
6. Select payment method
7. Click **Save** to generate invoice
8. **Print** invoice with Crystal Reports

### Managing Products

1. **Inventory → Products**
2. Click **New** to add product
3. Enter details:
   - Product code
   - Name and description
   - Category
   - Unit price and cost
   - Initial stock
4. Click **Save**

### Generating Reports

1. **Reports → Sales Report**
2. Select date range
3. Choose filters (customer, product, payment method)
4. Click **Generate**
5. Export to PDF/Excel if needed

## 🐛 Troubleshooting

### Error: "Connection to SQL Server failed"

**Cause**: SQL Server not running or incorrect credentials

**Solution**:

```batch
REM Check SQL Server service
net start MSSQLSERVER

REM Test connection
sqlcmd -S (local) -U sa -P Admin123
```

### Error: "Component 'MSCOMCTL.OCX' not registered"

**Cause**: ActiveX controls not registered

**Solution**:

```batch
REM Run as Administrator
regsvr32 C:\Windows\System32\MSCOMCTL.OCX
regsvr32 C:\Windows\SysWOW64\MSCOMCTL.OCX
```

### Error: "Run-time error '3021': EOF or BOF is True"

**Cause**: Trying to access empty recordset

**Solution**: Check if recordset has records before accessing:

```vb
If Not rs.EOF Then
    txtName.Text = rs!CustomerName
End If
```

### Error: "Permission denied" saving invoice

**Cause**: Insufficient database permissions

**Solution**: Grant permissions to SQL user:

```sql
GRANT INSERT, UPDATE, SELECT ON Invoices TO [YourUser];
GRANT INSERT, UPDATE, SELECT ON InvoiceDetails TO [YourUser];
```

## 📝 Technical Notes

### ADO Connection String

```vb
Dim strConn As String
strConn = "Provider=SQLOLEDB;" & _
          "Data Source=" & DB_SERVER & ";" & _
          "Initial Catalog=" & DB_NAME & ";" & _
          "User ID=" & DB_USER & ";" & _
          "Password=" & DB_PASSWORD & ";"
```

### Transaction Handling

```vb
' Begin transaction
conn.BeginTrans

On Error GoTo RollbackHandler

' Execute operations
conn.Execute "INSERT INTO Invoices..."
conn.Execute "INSERT INTO InvoiceDetails..."
conn.Execute "UPDATE Products SET Stock = Stock - " & quantity

' Commit
conn.CommitTrans
Exit Sub

RollbackHandler:
    conn.RollbackTrans
    MsgBox "Error: " & Err.Description
```

### ListView Population

```vb
With ListView1
    .ListItems.Clear
    .View = lvwReport

    Do While Not rs.EOF
        Set itmX = .ListItems.Add(, , rs!ProductCode)
        itmX.SubItems(1) = rs!ProductName
        itmX.SubItems(2) = Format(rs!UnitPrice, "0.00")
        itmX.SubItems(3) = rs!StockQuantity
        rs.MoveNext
    Loop
End With
```

## 🎨 Customization

### Change Tax Rate (IGV)

Edit in `modGlobal.bas`:

```vb
Public Const IGV_RATE As Double = 0.18  ' Change to 0.21 for 21%
```

### Add New Payment Method

1. Edit `frmInvoice.Form_Load`:

```vb
cboPaymentType.AddItem "Cash"
cboPaymentType.AddItem "Credit Card"
cboPaymentType.AddItem "Debit Card"
cboPaymentType.AddItem "Bank Transfer"  ' New method
```

2. Update database:

```sql
ALTER TABLE Invoices
ALTER COLUMN PaymentType VARCHAR(20);
```

### Change Company Logo

1. Edit `frmMain.Form_Load`:

```vb
imgLogo.Picture = LoadPicture("C:\Images\CompanyLogo.bmp")
```

## License

This project is part of a technical portfolio for demonstration purposes.

---

**Developed with Visual Basic 6.0 - Microsoft Corporation (1998)**

_"Visual Basic: Making Windows Programming Easy"_ - Microsoft tagline
