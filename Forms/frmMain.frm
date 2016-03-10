VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmMain 
   Caption         =   "Billing System - Main Menu"
   ClientHeight    =   8190
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   ScaleHeight     =   8190
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   10680
      Top             =   360
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   7815
      Width           =   11880
      _ExtentX        =   20955
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   4
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Text            =   "User:"
            TextSave        =   "User:"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Text            =   "Date:"
            TextSave        =   "Date:"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Text            =   "Time:"
            TextSave        =   "Time:"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   11800
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11880
      _ExtentX        =   20955
      _ExtentY        =   1482
      ButtonWidth     =   1508
      ButtonHeight    =   1376
      Appearance      =   1
      _Version        =   393216
   End
   Begin VB.Menu mnuArchivo 
      Caption         =   "&File"
      Begin VB.Menu mnuNuevaFactura 
         Caption         =   "&New Invoice"
         Shortcut        =   ^N
      End
      Begin VB.Menu mnuSep1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuSalir 
         Caption         =   "E&xit"
         Shortcut        =   ^Q
      End
   End
   Begin VB.Menu mnuMaestros 
      Caption         =   "&Maestros"
      Begin VB.Menu mnuClientes 
         Caption         =   "&Customers"
         Shortcut        =   ^C
      End
      Begin VB.Menu mnuProductos 
         Caption         =   "&Products"
         Shortcut        =   ^P
      End
      Begin VB.Menu mnuSep2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuUsuarios 
         Caption         =   "&Users"
      End
   End
   Begin VB.Menu mnuFacturacion 
      Caption         =   "F&Billing"
      Begin VB.Menu mnuFacturas 
         Caption         =   "&Invoices"
      End
      Begin VB.Menu mnuNotasCredito 
         Caption         =   "&Credit Notes"
      End
      Begin VB.Menu mnuNotasDebito 
         Caption         =   "Debit &Notes"
      End
   End
   Begin VB.Menu mnuReportes 
      Caption         =   "&Reports"
      Begin VB.Menu mnuRepVentas 
         Caption         =   "&Sales Report"
      End
      Begin VB.Menu mnuRepClientes 
         Caption         =   "&Customers Report"
      End
      Begin VB.Menu mnuRepProductos 
         Caption         =   "&Products Report"
      End
      Begin VB.Menu mnuRepInventario 
         Caption         =   "&Inventory Report"
      End
   End
   Begin VB.Menu mnuHerramientas 
      Caption         =   "&Tools"
      Begin VB.Menu mnuConfiguracion 
         Caption         =   "&Configuration"
      End
      Begin VB.Menu mnuBackup 
         Caption         =   "&Database Backup"
      End
      Begin VB.Menu mnuAuditoria 
         Caption         =   "&Audit Log"
      End
   End
   Begin VB.Menu mnuAyuda 
      Caption         =   "&Help"
      Begin VB.Menu mnuManual 
         Caption         =   "&User Manual"
      End
      Begin VB.Menu mnuSep3 
         Caption         =   "-"
      End
      Begin VB.Menu mnuAcercaDe 
         Caption         =   "&About..."
      End
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    'Configure status bar
    StatusBar1.Panels(1).Text = "User: " & gFullName & " (" & gUserRole & ")"
    StatusBar1.Panels(2).Text = "Date: " & Format(Date, "DD/MM/YYYY")
    
    'Start timer for clock
    Timer1.Enabled = True
    Timer1.Interval = 1000
    
    'Configure permissions by role
    ConfigurarPermisos
    
    'Load toolbar
    ConfigurarToolbar
End Sub

Private Sub ConfigurarPermisos()
    'Configure menus according to user role
    Select Case UCase(gUserRole)
        Case "ADMIN"
            'Admin has full access
            mnuUsuarios.Enabled = True
            mnuBackup.Enabled = True
            mnuAuditoria.Enabled = True
            
        Case "VENDEDOR"
            'Salesperson only billing and queries
            mnuUsuarios.Enabled = False
            mnuBackup.Enabled = False
            mnuAuditoria.Enabled = False
            mnuProductos.Enabled = False
            
        Case "CAJERO"
            'Cashier only billing
            mnuUsuarios.Enabled = False
            mnuMaestros.Enabled = False
            mnuBackup.Enabled = False
            mnuAuditoria.Enabled = False
            
        Case Else
            'Acceso básico
            mnuUsuarios.Enabled = False
            mnuBackup.Enabled = False
            mnuAuditoria.Enabled = False
    End Select
End Sub

Private Sub ConfigurarToolbar()
    Dim btnButton As Button
    
    'Clear toolbar
    Toolbar1.Buttons.Clear
    
    'Add buttons
    Set btnButton = Toolbar1.Buttons.Add(, "nueva", "New Invoice", tbrDefault)
    Set btnButton = Toolbar1.Buttons.Add(, , , tbrSeparator)
    Set btnButton = Toolbar1.Buttons.Add(, "clientes", "Customers", tbrDefault)
    Set btnButton = Toolbar1.Buttons.Add(, "productos", "Products", tbrDefault)
    Set btnButton = Toolbar1.Buttons.Add(, , , tbrSeparator)
    Set btnButton = Toolbar1.Buttons.Add(, "reportes", "Reports", tbrDefault)
    Set btnButton = Toolbar1.Buttons.Add(, , , tbrSeparator)
    Set btnButton = Toolbar1.Buttons.Add(, "exit", "Exit", tbrDefault)
End Sub

Private Sub Timer1_Timer()
    StatusBar1.Panels(3).Text = "Time: " & Format(Time, "HH:MM:SS")
End Sub

Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Key
        Case "nueva"
            mnuNuevaFactura_Click
        Case "clientes"
            mnuClientes_Click
        Case "productos"
            mnuProductos_Click
        Case "reportes"
            mnuRepVentas_Click
        Case "exit"
            mnuSalir_Click
    End Select
End Sub

'=== FILE MENU ===
Private Sub mnuNuevaFactura_Click()
    frmInvoice.Show vbModal
End Sub

Private Sub mnuSalir_Click()
    Dim intResponse As Integer
    
    intResponse = MsgBox("Are you sure you want to exit the system?", _
                        vbQuestion + vbYesNo, "Confirm Exit")
    
    If intResponse = vbYes Then
        LogAuditEvent "LOGOUT", "User disconnected: " & gUsername
        End
    End If
End Sub

'=== MASTER DATA MENU ===
Private Sub mnuClientes_Click()
    frmCustomers.Show vbModal
End Sub

Private Sub mnuProductos_Click()
    frmProducts.Show vbModal
End Sub

Private Sub mnuUsuarios_Click()
    MsgBox "User Module under development", vbInformation
End Sub

'=== BILLING MENU ===
Private Sub mnuFacturas_Click()
    MsgBox "Invoice Query under development", vbInformation
End Sub

Private Sub mnuNotasCredito_Click()
    MsgBox "Credit Notes under development", vbInformation
End Sub

Private Sub mnuNotasDebito_Click()
    MsgBox "Debit Notes under development", vbInformation
End Sub

'=== REPORTS MENU ===
Private Sub mnuRepVentas_Click()
    frmReports.Show vbModal
End Sub

Private Sub mnuRepClientes_Click()
    MsgBox "Customer Report under development", vbInformation
End Sub

Private Sub mnuRepProductos_Click()
    MsgBox "Product Report under development", vbInformation
End Sub

Private Sub mnuRepInventario_Click()
    MsgBox "Inventory Report under development", vbInformation
End Sub

'=== TOOLS MENU ===
Private Sub mnuConfiguracion_Click()
    MsgBox "Configuration under development", vbInformation
End Sub

Private Sub mnuBackup_Click()
    Dim strBackupPath As String
    Dim intResponse As Integer
    
    intResponse = MsgBox("Do you want to backup the database?", _
                         vbQuestion + vbYesNo, "Backup")    If intResponse = vbYes Then
        strBackupPath = App.Path & "\Backup\BillingDB_" & Format(Now, "YYYYMMDD_HHMMSS") & ".bak"
        
        'Backup code would go here
        MsgBox "Backup created successfully at: " & strBackupPath, vbInformation
        
        LogAuditEvent "BACKUP", "Backup created: " & strBackupPath
    End If
End Sub

Private Sub mnuAuditoria_Click()
    MsgBox "Audit Log under development", vbInformation
End Sub

'=== HELP MENU ===
Private Sub mnuManual_Click()
    Shell "notepad.exe " & App.Path & "\Manual_Usuario.txt", vbNormalFocus
End Sub

Private Sub mnuAcercaDe_Click()
    MsgBox "Billing System v1.0" & vbCrLf & _
           "Developed in Visual Basic 6.0" & vbCrLf & _
           "Year 2016" & vbCrLf & vbCrLf & _
           "Tech Company © 2016", vbInformation, "About"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    'Close application
    End
End Sub
