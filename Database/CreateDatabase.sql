/*============================================
  DATABASE CREATION SCRIPT
  VB6 Billing System
  Year: 2016
  SQL Server 2008 R2
============================================*/

-- Create database
IF NOT EXISTS (SELECT name FROM sys.databases WHERE name = 'BillingDB')
BEGIN
    CREATE DATABASE BillingDB
END
GO

USE BillingDB
GO

-- ========================================
-- TABLE: Users (System Users)
-- ========================================
IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[Users]') AND type in (N'U'))
BEGIN
    CREATE TABLE [dbo].[Users](
        [UserID] [int] IDENTITY(1,1) NOT NULL,
        [Username] [varchar](50) NOT NULL,
        [Password] [varchar](255) NOT NULL,
        [FullName] [varchar](200) NOT NULL,
        [Email] [varchar](100) NULL,
        [UserRole] [varchar](50) NOT NULL DEFAULT 'USER',
        [IsActive] [bit] NOT NULL DEFAULT 1,
        [CreatedDate] [datetime] NOT NULL DEFAULT GETDATE(),
        [LastLoginDate] [datetime] NULL,
        CONSTRAINT [PK_Users] PRIMARY KEY CLUSTERED ([UserID] ASC),
        CONSTRAINT [UK_Users_Username] UNIQUE NONCLUSTERED ([Username] ASC)
    )
END
GO

-- ========================================
-- TABLE: Customers (Customers)
-- ========================================
IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[Customers]') AND type in (N'U'))
BEGIN
    CREATE TABLE [dbo].[Customers](
        [CustomerID] [int] IDENTITY(1,1) NOT NULL,
        [CustomerCode] [varchar](20) NOT NULL,
        [CustomerName] [varchar](200) NOT NULL,
        [TaxID] [varchar](20) NULL,
        [Address] [varchar](500) NULL,
        [City] [varchar](100) NULL,
        [State] [varchar](100) NULL,
        [ZipCode] [varchar](20) NULL,
        [Country] [varchar](100) NULL DEFAULT 'Peru',
        [Phone] [varchar](50) NULL,
        [Email] [varchar](100) NULL,
        [ContactPerson] [varchar](200) NULL,
        [CreditLimit] [decimal](18, 2) NULL DEFAULT 0,
        [CurrentBalance] [decimal](18, 2) NULL DEFAULT 0,
        [IsActive] [bit] NOT NULL DEFAULT 1,
        [CreatedDate] [datetime] NOT NULL DEFAULT GETDATE(),
        [CreatedBy] [int] NULL,
        CONSTRAINT [PK_Customers] PRIMARY KEY CLUSTERED ([CustomerID] ASC),
        CONSTRAINT [UK_Customers_Code] UNIQUE NONCLUSTERED ([CustomerCode] ASC),
        CONSTRAINT [FK_Customers_Users] FOREIGN KEY([CreatedBy]) REFERENCES [dbo].[Users] ([UserID])
    )
END
GO

CREATE NONCLUSTERED INDEX [IX_Customers_Name] ON [dbo].[Customers]([CustomerName] ASC)
GO

-- ========================================
-- TABLE: Products (Products)
-- ========================================
IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[Products]') AND type in (N'U'))
BEGIN
    CREATE TABLE [dbo].[Products](
        [ProductID] [int] IDENTITY(1,1) NOT NULL,
        [ProductCode] [varchar](50) NOT NULL,
        [ProductName] [varchar](200) NOT NULL,
        [Description] [text] NULL,
        [Category] [varchar](100) NULL,
        [UnitOfMeasure] [varchar](20) NULL DEFAULT 'UND',
        [UnitPrice] [decimal](18, 2) NOT NULL DEFAULT 0,
        [Cost] [decimal](18, 2) NULL DEFAULT 0,
        [StockQuantity] [decimal](18, 2) NOT NULL DEFAULT 0,
        [MinStockLevel] [decimal](18, 2) NULL DEFAULT 0,
        [Barcode] [varchar](50) NULL,
        [TaxRate] [decimal](5, 2) NOT NULL DEFAULT 18.00,
        [IsActive] [bit] NOT NULL DEFAULT 1,
        [CreatedDate] [datetime] NOT NULL DEFAULT GETDATE(),
        [CreatedBy] [int] NULL,
        CONSTRAINT [PK_Products] PRIMARY KEY CLUSTERED ([ProductID] ASC),
        CONSTRAINT [UK_Products_Code] UNIQUE NONCLUSTERED ([ProductCode] ASC),
        CONSTRAINT [FK_Products_Users] FOREIGN KEY([CreatedBy]) REFERENCES [dbo].[Users] ([UserID])
    )
END
GO

CREATE NONCLUSTERED INDEX [IX_Products_Name] ON [dbo].[Products]([ProductName] ASC)
CREATE NONCLUSTERED INDEX [IX_Products_Barcode] ON [dbo].[Products]([Barcode] ASC)
GO

-- ========================================
-- TABLE: Invoices (Invoices)
-- ========================================
IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[Invoices]') AND type in (N'U'))
BEGIN
    CREATE TABLE [dbo].[Invoices](
        [InvoiceID] [int] IDENTITY(1,1) NOT NULL,
        [InvoiceNumber] [varchar](50) NOT NULL,
        [InvoiceDate] [datetime] NOT NULL DEFAULT GETDATE(),
        [CustomerID] [int] NOT NULL,
        [PaymentTerm] [varchar](50) NULL,
        [DueDate] [datetime] NULL,
        [Subtotal] [decimal](18, 2) NOT NULL DEFAULT 0,
        [TaxAmount] [decimal](18, 2) NOT NULL DEFAULT 0,
        [DiscountAmount] [decimal](18, 2) NULL DEFAULT 0,
        [TotalAmount] [decimal](18, 2) NOT NULL DEFAULT 0,
        [Status] [varchar](20) NOT NULL DEFAULT 'ACTIVE',
        [Notes] [text] NULL,
        [CreatedBy] [int] NOT NULL,
        [CreatedDate] [datetime] NOT NULL DEFAULT GETDATE(),
        [ModifiedBy] [int] NULL,
        [ModifiedDate] [datetime] NULL,
        CONSTRAINT [PK_Invoices] PRIMARY KEY CLUSTERED ([InvoiceID] ASC),
        CONSTRAINT [UK_Invoices_Number] UNIQUE NONCLUSTERED ([InvoiceNumber] ASC),
        CONSTRAINT [FK_Invoices_Customers] FOREIGN KEY([CustomerID]) REFERENCES [dbo].[Customers] ([CustomerID]),
        CONSTRAINT [FK_Invoices_Users] FOREIGN KEY([CreatedBy]) REFERENCES [dbo].[Users] ([UserID])
    )
END
GO

CREATE NONCLUSTERED INDEX [IX_Invoices_Date] ON [dbo].[Invoices]([InvoiceDate] DESC)
CREATE NONCLUSTERED INDEX [IX_Invoices_Customer] ON [dbo].[Invoices]([CustomerID] ASC)
CREATE NONCLUSTERED INDEX [IX_Invoices_Status] ON [dbo].[Invoices]([Status] ASC)
GO

-- ========================================
-- TABLE: InvoiceDetails (Invoice Details)
-- ========================================
IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[InvoiceDetails]') AND type in (N'U'))
BEGIN
    CREATE TABLE [dbo].[InvoiceDetails](
        [InvoiceDetailID] [int] IDENTITY(1,1) NOT NULL,
        [InvoiceID] [int] NOT NULL,
        [ProductCode] [varchar](50) NOT NULL,
        [ProductName] [varchar](200) NULL,
        [Quantity] [decimal](18, 2) NOT NULL DEFAULT 0,
        [UnitPrice] [decimal](18, 2) NOT NULL DEFAULT 0,
        [Discount] [decimal](5, 2) NULL DEFAULT 0,
        [TaxRate] [decimal](5, 2) NOT NULL DEFAULT 18.00,
        [LineTotal] [decimal](18, 2) NOT NULL DEFAULT 0,
        CONSTRAINT [PK_InvoiceDetails] PRIMARY KEY CLUSTERED ([InvoiceDetailID] ASC),
        CONSTRAINT [FK_InvoiceDetails_Invoices] FOREIGN KEY([InvoiceID]) REFERENCES [dbo].[Invoices] ([InvoiceID]) ON DELETE CASCADE
    )
END
GO

CREATE NONCLUSTERED INDEX [IX_InvoiceDetails_Invoice] ON [dbo].[InvoiceDetails]([InvoiceID] ASC)
GO

-- ========================================
-- TABLE: StockMovements (Inventory Movements)
-- ========================================
IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[StockMovements]') AND type in (N'U'))
BEGIN
    CREATE TABLE [dbo].[StockMovements](
        [MovementID] [int] IDENTITY(1,1) NOT NULL,
        [ProductID] [int] NOT NULL,
        [MovementType] [varchar](20) NOT NULL,
        [Quantity] [decimal](18, 2) NOT NULL,
        [ReferenceDocument] [varchar](50) NULL,
        [MovementDate] [datetime] NOT NULL DEFAULT GETDATE(),
        [UserID] [int] NOT NULL,
        [Notes] [varchar](500) NULL,
        CONSTRAINT [PK_StockMovements] PRIMARY KEY CLUSTERED ([MovementID] ASC),
        CONSTRAINT [FK_StockMovements_Products] FOREIGN KEY([ProductID]) REFERENCES [dbo].[Products] ([ProductID]),
        CONSTRAINT [FK_StockMovements_Users] FOREIGN KEY([UserID]) REFERENCES [dbo].[Users] ([UserID])
    )
END
GO

CREATE NONCLUSTERED INDEX [IX_StockMovements_Product] ON [dbo].[StockMovements]([ProductID] ASC)
CREATE NONCLUSTERED INDEX [IX_StockMovements_Date] ON [dbo].[StockMovements]([MovementDate] DESC)
GO

-- ========================================
-- TABLE: Payments (Payments)
-- ========================================
IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[Payments]') AND type in (N'U'))
BEGIN
    CREATE TABLE [dbo].[Payments](
        [PaymentID] [int] IDENTITY(1,1) NOT NULL,
        [InvoiceID] [int] NOT NULL,
        [PaymentDate] [datetime] NOT NULL DEFAULT GETDATE(),
        [PaymentMethod] [varchar](50) NOT NULL,
        [Amount] [decimal](18, 2) NOT NULL,
        [Reference] [varchar](100) NULL,
        [Notes] [text] NULL,
        [CreatedBy] [int] NOT NULL,
        [CreatedDate] [datetime] NOT NULL DEFAULT GETDATE(),
        CONSTRAINT [PK_Payments] PRIMARY KEY CLUSTERED ([PaymentID] ASC),
        CONSTRAINT [FK_Payments_Invoices] FOREIGN KEY([InvoiceID]) REFERENCES [dbo].[Invoices] ([InvoiceID]),
        CONSTRAINT [FK_Payments_Users] FOREIGN KEY([CreatedBy]) REFERENCES [dbo].[Users] ([UserID])
    )
END
GO

-- ========================================
-- TABLE: AuditLog (Audit Trail)
-- ========================================
IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[AuditLog]') AND type in (N'U'))
BEGIN
    CREATE TABLE [dbo].[AuditLog](
        [AuditID] [int] IDENTITY(1,1) NOT NULL,
        [EventType] [varchar](50) NOT NULL,
        [EventDescription] [varchar](500) NULL,
        [UserID] [int] NULL,
        [EventDate] [datetime] NOT NULL DEFAULT GETDATE(),
        [IPAddress] [varchar](50) NULL,
        CONSTRAINT [PK_AuditLog] PRIMARY KEY CLUSTERED ([AuditID] ASC)
    )
END
GO

CREATE NONCLUSTERED INDEX [IX_AuditLog_Date] ON [dbo].[AuditLog]([EventDate] DESC)
CREATE NONCLUSTERED INDEX [IX_AuditLog_User] ON [dbo].[AuditLog]([UserID] ASC)
GO

-- ========================================
-- TABLE: Configuration (Configuration)
-- ========================================
IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[Configuration]') AND type in (N'U'))
BEGIN
    CREATE TABLE [dbo].[Configuration](
        [ConfigID] [int] IDENTITY(1,1) NOT NULL,
        [ConfigKey] [varchar](100) NOT NULL,
        [ConfigValue] [varchar](500) NULL,
        [Description] [varchar](255) NULL,
        [ModifiedDate] [datetime] NOT NULL DEFAULT GETDATE(),
        CONSTRAINT [PK_Configuration] PRIMARY KEY CLUSTERED ([ConfigID] ASC),
        CONSTRAINT [UK_Configuration_Key] UNIQUE NONCLUSTERED ([ConfigKey] ASC)
    )
END
GO

-- ========================================
-- INITIAL DATA
-- ========================================

-- Default administrator user
IF NOT EXISTS (SELECT * FROM Users WHERE Username = 'admin')
BEGIN
    INSERT INTO Users (Username, Password, FullName, Email, UserRole, IsActive)
    VALUES ('admin', 'admin123', 'System Administrator', 'admin@company.com', 'ADMIN', 1)
END
GO

-- Initial configuration settings
IF NOT EXISTS (SELECT * FROM Configuration WHERE ConfigKey = 'CompanyName')
BEGIN
    INSERT INTO Configuration (ConfigKey, ConfigValue, Description)
    VALUES ('CompanyName', 'My Company S.A.C.', 'Company name')
END
GO

IF NOT EXISTS (SELECT * FROM Configuration WHERE ConfigKey = 'CompanyRUC')
BEGIN
    INSERT INTO Configuration (ConfigKey, ConfigValue, Description)
    VALUES ('CompanyRUC', '20123456789', 'Company tax ID')
END
GO

IF NOT EXISTS (SELECT * FROM Configuration WHERE ConfigKey = 'CompanyAddress')
BEGIN
    INSERT INTO Configuration (ConfigKey, ConfigValue, Description)
    VALUES ('CompanyAddress', 'Main Avenue 123, Lima', 'Company address')
END
GO

IF NOT EXISTS (SELECT * FROM Configuration WHERE ConfigKey = 'TaxRate')
BEGIN
    INSERT INTO Configuration (ConfigKey, ConfigValue, Description)
    VALUES ('TaxRate', '18.00', 'Sales tax rate (percentage)')
END
GO

PRINT 'BillingDB database created successfully'
GO
