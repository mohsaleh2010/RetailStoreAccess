Attribute VB_Name = "modBuildSchema"
'==============================================================================
' modBuildSchema  -  Retail Store Management System (Phase 2: Tables)
'
' GENERATED FILE - do not edit by hand.
' Source of truth: tools/schema.py  ->  python3 tools/generate.py
'
' Public procedures (run from the Immediate window, Ctrl+G):
'   BuildSchema            creates RetailStore_BE.accdb next to this file,
'                          creates every missing table, seeds lookup data,
'                          then links the tables into this front-end.
'   BuildSchema "D:\Shop\RetailStore_BE.accdb"   same, custom back-end path.
'   VerifySchema           checks tables, field counts, seed data, Arabic text.
'   LinkBackEnd            (re)links all back-end tables into this front-end.
'   DropSchema             DEVELOPMENT ONLY: deletes all system tables.
'
' Requires: Access 2010 or later (DAO 12+ is referenced by default).
' Arabic text: Windows "Language for non-Unicode programs" must be Arabic.
'==============================================================================
Option Compare Database
Option Explicit

Private Const SCHEMA_VERSION As String = "2.0"
Private Const BE_FILE_NAME As String = "RetailStore_BE.accdb"
Private Const DB_VERSION_120 As Long = 128      ' dbVersion120 (.accdb format)
Private Const DISPLAY_CHECKBOX As Integer = 106 ' acCheckBox
Private Const MSG_RTL As Long = &H180000        ' vbMsgBoxRight + vbMsgBoxRtlReading

Private Const SCHEMA_TABLES As String = "Settings,Sequences,Roles,Permissions,RolePermissions,Employees,Screens,UserScreens,Activations,Categories,Units,PaymentMethods,Currencies,CurrencyRates,CashBoxes,CashBoxUsers,Warehouses,Suppliers,PriceLists,Customers,Products,ProductUnits,PriceListItems,Promotions,Coupons,SalesInvoices,SalesInvoiceDetails,SalesReturns,SalesReturnDetails,PurchaseInvoices,PurchaseInvoiceDetails,PurchaseReturns," & _
    "PurchaseReturnDetails,CustomerPayments,SupplierPayments,Banks,BankTransactions,Cheques,FixedAssets,DepreciationRuns,AssetDepreciations,AssetRevaluations,AssetTransfers,CostCenters,SalesReps,SalesRepTargets,CommissionRuns,CommissionLines,Budgets,BudgetLines,PayrollRuns,PayrollLines,SalaryTaxBrackets,BankReconciliations,BankClearings,CustomerAllocations,InstallmentPlans,InstallmentLines,LoyaltyMoves," & _
    "ProductSerials,ProductBatches,BatchMoves,LandedCosts,LandedCostCharges,LandedCostLines,ProductComponents,AssemblyOrders,AssemblyLines,EmployeeDocuments,EmployeeContracts,Attendance,ApprovalRules,ApprovalRequests,ApprovalSteps,Attachments,MessageTemplates,Messages,SerialRepairs,GiftCards,SupplierAllocations,ExpenseTypes,Expenses,RecurringExpenses,CashVouchers,CashClosings,Accounts,JournalSourceTypes," & _
    "JournalEntries,JournalLines,PeriodClosings,FiscalPeriods,FiscalYearClosings,FiscalYearClosingLines,VatReturns,ManualEntries,ManualEntryLines,OpeningBalances,OpeningStock,TransactionTypes,InventoryTransactions,StockTransfers,StockTransferLines,StockParties,StockDocuments,StockDocumentLines,StockNotes,StockNoteLines,SalesOrders,Quotations,QuotationLines,PurchaseOrders,PurchaseOrderLines,RepDays," & _
    "RouteStops,RepVisits,RepPrices,SalesOrderLines,StockCounts,StockCountDetails,AuditLog,AuditChanges,LabelSettings,EInvoiceLog,OfficeSyncLog"
Private Const EXPECTED_FIELD_COUNTS As String = "Settings=97;Sequences=5;Roles=5;Permissions=6;RolePermissions=2;Employees=33;Screens=10;UserScreens=6;Activations=6;Categories=9;Units=6;PaymentMethods=6;Currencies=7;CurrencyRates=6;CashBoxes=11;CashBoxUsers=4;Warehouses=12;Suppliers=18;PriceLists=7;Customers=26;Products=34;ProductUnits=9;PriceListItems=8;Promotions=16;Coupons=12;SalesInvoices=49;SalesInvoiceDetails=17;SalesReturns=41;" & _
    "SalesReturnDetails=16;PurchaseInvoices=24;PurchaseInvoiceDetails=13;PurchaseReturns=23;PurchaseReturnDetails=13;CustomerPayments=17;SupplierPayments=15;Banks=10;BankTransactions=15;Cheques=16;FixedAssets=29;DepreciationRuns=6;AssetDepreciations=6;AssetRevaluations=14;AssetTransfers=11;CostCenters=8;SalesReps=15;SalesRepTargets=5;CommissionRuns=9;CommissionLines=13;Budgets=6;BudgetLines=17;" & _
    "PayrollRuns=12;PayrollLines=22;SalaryTaxBrackets=5;BankReconciliations=12;BankClearings=7;CustomerAllocations=6;InstallmentPlans=12;InstallmentLines=5;LoyaltyMoves=12;ProductSerials=13;ProductBatches=11;BatchMoves=11;LandedCosts=18;LandedCostCharges=6;LandedCostLines=13;ProductComponents=5;AssemblyOrders=13;AssemblyLines=8;EmployeeDocuments=9;EmployeeContracts=19;Attendance=14;ApprovalRules=8;" & _
    "ApprovalRequests=18;ApprovalSteps=8;Attachments=11;MessageTemplates=2;Messages=15;SerialRepairs=13;GiftCards=9;SupplierAllocations=6;ExpenseTypes=4;Expenses=20;RecurringExpenses=18;CashVouchers=20;CashClosings=19;Accounts=15;JournalSourceTypes=4;JournalEntries=16;JournalLines=8;PeriodClosings=8;FiscalPeriods=6;FiscalYearClosings=8;FiscalYearClosingLines=7;VatReturns=28;ManualEntries=13;" & _
    "ManualEntryLines=10;OpeningBalances=6;OpeningStock=7;TransactionTypes=6;InventoryTransactions=14;StockTransfers=12;StockTransferLines=6;StockParties=10;StockDocuments=10;StockDocumentLines=6;StockNotes=15;StockNoteLines=9;SalesOrders=14;Quotations=16;QuotationLines=9;PurchaseOrders=11;PurchaseOrderLines=6;RepDays=17;RouteStops=8;RepVisits=11;RepPrices=5;SalesOrderLines=6;StockCounts=10;" & _
    "StockCountDetails=9;AuditLog=9;AuditChanges=7;LabelSettings=22;EInvoiceLog=15;OfficeSyncLog=12"
Private Const EXPECTED_SEED_COUNTS As String = "Settings=1;Sequences=43;Roles=3;Permissions=59;RolePermissions=114;Employees=1;Screens=98;Categories=1;Units=8;PaymentMethods=4;Currencies=11;CurrencyRates=5;CashBoxes=2;Warehouses=1;Customers=1;SalaryTaxBrackets=7;MessageTemplates=3;ExpenseTypes=9;Accounts=90;JournalSourceTypes=39;TransactionTypes=17;StockParties=1;LabelSettings=1"

Private m_db As DAO.Database
Private m_pending As Collection
Private m_log As String
Private m_created As Long
Private m_skipped As Long
Private m_upgrade As Boolean        ' the table exists: only its missing fields are added
Private m_addedFields As Long
Private m_seeded As Long
Private m_seedTable As String
Private m_seedAdded As Long
Private m_seedOnlyMissing As Boolean
Private m_currentStep As String
Private m_inTrans As Boolean

'------------------------------------------------------------------------------
' Public entry points
'------------------------------------------------------------------------------
Private Function TablesOnServer() As Boolean
    ' The tables of this front-end are linked to SQL Server (docs/70).
    Dim db As DAO.Database
    On Error Resume Next
    Set db = CurrentDb
    TablesOnServer = (Left$(db.TableDefs("Settings").Connect, 5) = "ODBC;")
End Function

Public Function BuildSchema(Optional ByVal BackEndPath As String = "") As Boolean
    On Error GoTo EH
    If Len(BackEndPath) = 0 Then BackEndPath = DefaultBackEndPath()
    If StrComp(BackEndPath, CurrentProject.FullName, vbTextCompare) = 0 Then
        MsgBox "مسار ملف البيانات يجب أن يختلف عن ملف الواجهة الحالي.", vbExclamation + MSG_RTL
        Exit Function
    End If
    If TablesOnServer() Then                 ' plan 5C: never relink a server front-end to the old Access file
        MsgBox "البرنامج يعمل على SQL Server: قاعدة الخادم تُحدَّث من شاشة «SQL Server» بزر «تجهيز القاعدة»." & vbCrLf & _
               "BuildSchema لم يغيّر شيئًا.", vbInformation + MSG_RTL, "BuildSchema"
        BuildSchema = True
        Exit Function
    End If

    m_log = "": m_created = 0: m_skipped = 0: m_seeded = 0: m_addedFields = 0
    LogLine "=== BuildSchema " & SCHEMA_VERSION & "  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="

    m_currentStep = "open back-end"
    If Len(Dir$(BackEndPath)) = 0 Then
        Set m_db = DBEngine.CreateDatabase(BackEndPath, dbLangArabic, DB_VERSION_120)
        LogLine "تم إنشاء ملف البيانات: " & BackEndPath
    Else
        Set m_db = DBEngine.OpenDatabase(BackEndPath)
        LogLine "ملف البيانات موجود: " & BackEndPath
    End If

    CreateAllTables
    SeedAll
    m_currentStep = "developer user"
    EnsureDeveloperUser
    m_currentStep = "account tree"
    UpgradeAccountTree
    m_currentStep = "english names"
    SeedEnglishNames
    m_currentStep = "field rules"
    UpgradeFieldRules
    m_currentStep = "old indexes"
    UpgradeIndexes

    m_db.Close
    Set m_db = Nothing

    m_currentStep = "link tables"
    LinkBackEnd BackEndPath
    On Error Resume Next                     ' modAccounts may not be imported yet (manual installs)
    Application.Run "RebuildAccountTree"     ' levels and order of the account tree
    Err.Clear
    On Error GoTo EH

    LogLine "--- جداول جديدة: " & m_created & " | موجودة مسبقًا: " & m_skipped & _
            " | جداول تمت تعبئتها: " & m_seeded
    MsgBox "تم بناء الجداول بنجاح." & vbCrLf & vbCrLf & _
           "جداول جديدة: " & m_created & vbCrLf & _
           "جداول موجودة مسبقًا: " & m_skipped & vbCrLf & _
           "حقول جديدة أُضيفت لجداول موجودة: " & m_addedFields & vbCrLf & _
           "جداول تمت تعبئة بياناتها الأساسية: " & m_seeded & vbCrLf & vbCrLf & _
           "التفاصيل في نافذة Immediate (Ctrl+G)." & vbCrLf & _
           "الخطوة التالية: شغّل VerifySchema", vbInformation + MSG_RTL, "BuildSchema"
    BuildSchema = True
    Exit Function

EH:
    Dim errText As String
    errText = "خطأ " & Err.Number & " أثناء [" & m_currentStep & "]: " & Err.Description
    If m_inTrans Then
        DBEngine.Workspaces(0).Rollback
        m_inTrans = False
    End If
    LogLine errText
    On Error Resume Next
    If Not m_db Is Nothing Then m_db.Close
    Set m_db = Nothing
    MsgBox errText & vbCrLf & vbCrLf & "يمكن إعادة تشغيل BuildSchema بعد الإصلاح؛ " & _
           "الجداول التي أُنشئت لن تتكرر.", vbCritical + MSG_RTL, "BuildSchema"
End Function

Public Sub LinkBackEnd(Optional ByVal BackEndPath As String = "")
    Dim dbFE As DAO.Database, dbBE As DAO.Database
    Dim tdfBE As DAO.TableDef, tdfFE As DAO.TableDef
    Dim linked As Long, refreshed As Long

    If Len(BackEndPath) = 0 Then BackEndPath = DefaultBackEndPath()
    Set dbFE = CurrentDb
    Set dbBE = DBEngine.OpenDatabase(BackEndPath, False, True)

    For Each tdfBE In dbBE.TableDefs
        If IsUserTable(tdfBE) Then
            If TableExistsIn(dbFE, tdfBE.Name) Then
                Set tdfFE = dbFE.TableDefs(tdfBE.Name)
                If Len(tdfFE.Connect) > 0 Then
                    tdfFE.Connect = ";DATABASE=" & BackEndPath
                    tdfFE.RefreshLink
                    refreshed = refreshed + 1
                Else
                    LogLine "تنبيه: يوجد جدول محلي بنفس الاسم في الواجهة ولم يتم ربطه: " & tdfBE.Name
                End If
            Else
                Set tdfFE = dbFE.CreateTableDef(tdfBE.Name)
                tdfFE.Connect = ";DATABASE=" & BackEndPath
                tdfFE.SourceTableName = tdfBE.Name
                dbFE.TableDefs.Append tdfFE
                linked = linked + 1
            End If
        End If
    Next

    dbBE.Close
    dbFE.TableDefs.Refresh
    Application.RefreshDatabaseWindow
    LogLine "الربط: " & linked & " جدول جديد، " & refreshed & " جدول تم تحديث ربطه."
End Sub

Public Function VerifySchema(Optional ByVal BackEndPath As String = "") As Boolean
    Dim db As DAO.Database, rs As DAO.Recordset
    Dim items() As String, parts() As String, i As Long
    Dim problems As Long, report As String, s As String

    If Len(BackEndPath) = 0 Then BackEndPath = DefaultBackEndPath()
    If Len(Dir$(BackEndPath)) = 0 Then
        Call ResultBox("ملف البيانات غير موجود: " & BackEndPath, vbCritical + MSG_RTL)
        Exit Function
    End If
    Set db = DBEngine.OpenDatabase(BackEndPath, False, True)

    ' 1) every table exists with the expected number of fields
    items = Split(EXPECTED_FIELD_COUNTS, ";")
    For i = 0 To UBound(items)
        parts = Split(items(i), "=")
        If Not TableExistsIn(db, parts(0)) Then
            s = "[X] الجدول غير موجود: " & parts(0)
            problems = problems + 1
        ElseIf db.TableDefs(parts(0)).Fields.Count <> CLng(parts(1)) Then
            s = "[X] " & parts(0) & ": عدد الحقول " & db.TableDefs(parts(0)).Fields.Count & _
                " والمتوقع " & parts(1)
            problems = problems + 1
        Else
            s = "[OK] " & parts(0) & " (" & parts(1) & " حقل)"
        End If
        Debug.Print s
        If Left$(s, 3) = "[X]" Then report = report & s & vbCrLf
    Next

    ' 2) lookup data exists
    items = Split(EXPECTED_SEED_COUNTS, ";")
    For i = 0 To UBound(items)
        parts = Split(items(i), "=")
        If TableExistsIn(db, parts(0)) Then
            Set rs = db.OpenRecordset("SELECT COUNT(*) FROM [" & parts(0) & "]", dbOpenSnapshot)
            If rs(0) < CLng(parts(1)) Then
                s = "[X] " & parts(0) & ": " & rs(0) & " سجل والمتوقع " & parts(1) & " على الأقل"
                problems = problems + 1
                report = report & s & vbCrLf
            Else
                s = "[OK] بيانات " & parts(0) & ": " & rs(0) & " سجل"
            End If
            rs.Close
            Debug.Print s
        End If
    Next

    ' 3) Arabic text survived the VBA code page
    If TableExistsIn(db, "Roles") Then
        Set rs = db.OpenRecordset("SELECT RoleName FROM Roles WHERE RoleID=1", dbOpenSnapshot)
        If Not rs.EOF Then
            If AscW(Left$(rs!RoleName & " ", 1)) < &H600 Then
                s = "[X] النص العربي محفوظ بشكل خاطئ (" & rs!RoleName & ")." & vbCrLf & _
                    "    اضبط Windows > Region > Administrative > Language for non-Unicode programs = Arabic" & _
                    " ثم أعد الاستيراد والبناء."
                problems = problems + 1
                report = report & s & vbCrLf
            Else
                s = "[OK] النص العربي سليم: " & rs!RoleName
            End If
            Debug.Print s
        End If
        rs.Close
    End If

    db.Close
    If problems = 0 Then
        Call ResultBox("الفحص ناجح: جميع الجداول (" & (UBound(Split(SCHEMA_TABLES, ",")) + 1) & _
               ") والبيانات الأساسية سليمة.", vbInformation + MSG_RTL, "VerifySchema")
        VerifySchema = True
    Else
        Call ResultBox("عدد المشكلات: " & problems & vbCrLf & vbCrLf & report, vbExclamation + MSG_RTL, _
               "VerifySchema")
    End If
End Function

Private Sub ResultBox(ByVal Text As String, ByVal Style As Long, Optional ByVal Title As String = "")
    ' Through modCommon.TestMsg when it is installed (RunAllTests collects the results),
    ' otherwise a plain message box: this module is installed before modCommon.
    On Error GoTo Plain
    Application.Run "TestMsg", Text, Style, Title
    Exit Sub
Plain:
    MsgBox Text, Style, Title
End Sub

Public Sub DropSchema(Optional ByVal BackEndPath As String = "")
    ' DEVELOPMENT ONLY - deletes every table of this system and all of its data.
    Dim db As DAO.Database, dbFE As DAO.Database, i As Long, names() As String

    If InputBox("سيتم حذف جميع جداول النظام وبياناتها نهائيًا." & vbCrLf & _
                "للتأكيد اكتب DELETE", "DropSchema") <> "DELETE" Then Exit Sub
    If Len(BackEndPath) = 0 Then BackEndPath = DefaultBackEndPath()

    names = Split(SCHEMA_TABLES, ",")
    Set db = DBEngine.OpenDatabase(BackEndPath)
    For i = db.Relations.Count - 1 To 0 Step -1
        If InSchema(db.Relations(i).Table) Or InSchema(db.Relations(i).ForeignTable) Then
            db.Relations.Delete db.Relations(i).Name
        End If
    Next
    For i = UBound(names) To 0 Step -1
        If TableExistsIn(db, names(i)) Then db.TableDefs.Delete names(i)
    Next
    db.Close

    Set dbFE = CurrentDb
    For i = UBound(names) To 0 Step -1
        If TableExistsIn(dbFE, names(i)) Then
            If Len(dbFE.TableDefs(names(i)).Connect) > 0 Then dbFE.TableDefs.Delete names(i)
        End If
    Next
    Application.RefreshDatabaseWindow
    MsgBox "تم حذف جداول النظام.", vbInformation + MSG_RTL
End Sub

'------------------------------------------------------------------------------
' Table building helpers
'------------------------------------------------------------------------------
Private Function BeginTable(ByRef tdf As DAO.TableDef, ByVal TableName As String) As Boolean
    ' A table that exists already is upgraded: its missing fields are added, nothing is removed.
    m_currentStep = "create table " & TableName
    Set m_pending = New Collection
    BeginTable = True
    m_upgrade = TableExistsIn(m_db, TableName)
    If m_upgrade Then
        LogLine "  = موجود مسبقًا: " & TableName
        m_skipped = m_skipped + 1
        Set tdf = m_db.TableDefs(TableName)
    Else
        Set tdf = m_db.CreateTableDef(TableName)
    End If
End Function

Private Function FieldExistsIn(ByVal tdf As DAO.TableDef, ByVal FieldName As String) As Boolean
    Dim fld As DAO.Field
    For Each fld In tdf.Fields
        If StrComp(fld.Name, FieldName, vbTextCompare) = 0 Then
            FieldExistsIn = True
            Exit Function
        End If
    Next
End Function

Private Sub AddField(ByVal tdf As DAO.TableDef, ByVal FieldName As String, ByVal Kind As String, _
                     ByVal Size As Long, ByVal IsRequired As Boolean, ByVal DefaultValue As String, _
                     ByVal ValidationRule As String, ByVal ValidationText As String, _
                     ByVal Caption As String, ByVal Description As String)
    Dim fld As DAO.Field, requiredLater As Boolean
    m_currentStep = "field " & tdf.Name & "." & FieldName
    If m_upgrade Then
        If FieldExistsIn(tdf, FieldName) Then
            ' a rule the schema dropped (PayrollLines.NetPay may be negative in a draft): removing
            ' a rule never fails on the existing rows
            If Len(ValidationRule) = 0 And Len(tdf.Fields(FieldName).ValidationRule) > 0 Then
                tdf.Fields(FieldName).ValidationRule = ""
                tdf.Fields(FieldName).ValidationText = ""
                LogLine "  ~ أُزيل شرط الحقل: " & tdf.Name & "." & FieldName
            End If
            Exit Sub
        End If
        requiredLater = IsRequired                 ' existing rows get the default value first
        IsRequired = False
    End If

    Select Case Kind
        Case "AUTO"
            Set fld = tdf.CreateField(FieldName, dbLong)
            fld.Attributes = fld.Attributes Or dbAutoIncrField
        Case "LONG":                     Set fld = tdf.CreateField(FieldName, dbLong)
        Case "INT":                      Set fld = tdf.CreateField(FieldName, dbInteger)
        Case "BYTE":                     Set fld = tdf.CreateField(FieldName, dbByte)
        Case "MONEY", "QTY", "RATE":     Set fld = tdf.CreateField(FieldName, dbCurrency)
        Case "DATE", "DATETIME":         Set fld = tdf.CreateField(FieldName, dbDate)
        Case "BOOL":                     Set fld = tdf.CreateField(FieldName, dbBoolean)
        Case "MEMO":                     Set fld = tdf.CreateField(FieldName, dbMemo)
        Case "TEXT"
            Set fld = tdf.CreateField(FieldName, dbText, Size)
            fld.AllowZeroLength = False
        Case Else
            Err.Raise vbObjectError + 513, "AddField", "Unknown field kind: " & Kind
    End Select

    If Kind <> "AUTO" And Kind <> "BOOL" Then fld.Required = IsRequired
    If Len(DefaultValue) > 0 Then fld.DefaultValue = DefaultValue
    If Len(ValidationRule) > 0 Then
        fld.ValidationRule = ValidationRule
        fld.ValidationText = ValidationText
    End If
    tdf.Fields.Append fld
    If m_upgrade Then
        If Len(DefaultValue) > 0 Then
            m_db.Execute "UPDATE [" & tdf.Name & "] SET [" & FieldName & "] = " & DefaultValue, dbFailOnError
        End If
        If requiredLater Then tdf.Fields(FieldName).Required = True
        m_addedFields = m_addedFields + 1
        LogLine "  + حقل جديد: " & tdf.Name & "." & FieldName
    End If

    ' Properties that can only be set after the table is saved
    If Len(Caption) > 0 Then AddPending FieldName, "Caption", dbText, Caption
    If Len(Description) > 0 Then AddPending FieldName, "Description", dbText, Description
    Select Case Kind
        Case "MONEY":    AddPending FieldName, "Format", dbText, "#,##0.00"
        Case "QTY":      AddPending FieldName, "Format", dbText, "#,##0.###"
        Case "RATE":     AddPending FieldName, "Format", dbText, "0.00%"
        Case "DATE":     AddPending FieldName, "Format", dbText, "yyyy/mm/dd"
        Case "DATETIME": AddPending FieldName, "Format", dbText, "yyyy/mm/dd hh:nn"
        Case "BOOL":     AddPending FieldName, "DisplayControl", dbInteger, DISPLAY_CHECKBOX
    End Select
End Sub

Private Sub AddIndex(ByVal tdf As DAO.TableDef, ByVal IndexName As String, ByVal FieldList As String, _
                     ByVal IsPrimary As Boolean, ByVal IsUnique As Boolean, ByVal IgnoreNulls As Boolean)
    Dim idx As DAO.Index, fieldName As Variant
    m_currentStep = "index " & tdf.Name & "." & IndexName
    If m_upgrade Then
        For Each idx In tdf.Indexes
            If StrComp(idx.Name, IndexName, vbTextCompare) = 0 Then Exit Sub
        Next
    End If
    Set idx = tdf.CreateIndex(IndexName)
    For Each fieldName In Split(FieldList, ",")
        idx.Fields.Append idx.CreateField(CStr(fieldName))
    Next
    idx.Primary = IsPrimary
    idx.Unique = IsUnique Or IsPrimary
    idx.IgnoreNulls = IgnoreNulls
    tdf.Indexes.Append idx
End Sub

Private Sub EndTable(ByVal tdf As DAO.TableDef, ByVal Description As String, _
                     ByVal TableRule As String, ByVal TableRuleText As String)
    Dim item As Variant, saved As DAO.TableDef
    m_currentStep = "save table " & tdf.Name
    If m_upgrade Then                              ' existing table: properties of the new fields only
        For Each item In m_pending
            m_currentStep = "property " & tdf.Name & "." & item(0) & "." & item(1)
            SetProp tdf.Fields(item(0)), item(1), item(2), item(3)
        Next
        Set m_pending = Nothing
        m_upgrade = False
        Exit Sub
    End If
    If Len(TableRule) > 0 Then
        tdf.ValidationRule = TableRule
        tdf.ValidationText = TableRuleText
    End If
    m_db.TableDefs.Append tdf
    m_db.TableDefs.Refresh

    Set saved = m_db.TableDefs(tdf.Name)
    SetProp saved, "Description", dbText, Description
    For Each item In m_pending
        m_currentStep = "property " & tdf.Name & "." & item(0) & "." & item(1)
        SetProp saved.Fields(item(0)), item(1), item(2), item(3)
    Next
    Set m_pending = Nothing
    m_created = m_created + 1
    LogLine "  + تم إنشاء الجدول: " & tdf.Name
End Sub

Private Sub AddPending(ByVal FieldName As String, ByVal PropName As String, _
                       ByVal PropType As Integer, ByVal PropValue As Variant)
    m_pending.Add Array(FieldName, PropName, PropType, PropValue)
End Sub

Private Sub SetProp(ByVal obj As Object, ByVal PropName As String, _
                    ByVal PropType As Integer, ByVal PropValue As Variant)
    Dim prp As Object
    On Error Resume Next
    Set prp = obj.Properties(PropName)
    On Error GoTo 0
    If prp Is Nothing Then
        obj.Properties.Append obj.CreateProperty(PropName, PropType, PropValue)
    Else
        prp.Value = PropValue
    End If
End Sub

'------------------------------------------------------------------------------
' Seed helpers (lookup data is inserted only into empty tables)
'------------------------------------------------------------------------------
Private Function BeginSeed(ByVal TableName As String, Optional ByVal AddMissing As Boolean = False) As Boolean
    ' Empty table: all seed rows. Table with data: nothing, or (AddMissing) only the rows
    ' it does not have yet - new sequences / permissions of a later version.
    Dim rs As DAO.Recordset
    m_currentStep = "seed " & TableName
    m_seedTable = TableName
    m_seedAdded = 0
    Set rs = m_db.OpenRecordset("SELECT COUNT(*) FROM [" & TableName & "]", dbOpenSnapshot)
    m_seedOnlyMissing = (rs(0) > 0)
    rs.Close
    If m_seedOnlyMissing And Not AddMissing Then Exit Function
    DBEngine.Workspaces(0).BeginTrans
    m_inTrans = True
    BeginSeed = True
End Function

Private Sub ExecSeed(ByVal Sql As String)
    m_db.Execute Sql, dbFailOnError
    m_seedAdded = m_seedAdded + 1
End Sub

Private Function SeedRow(ByVal Where As String, ByVal Sql As String) As Boolean
    ' Inserts the row unless the table already has it. True = inserted.
    Dim rs As DAO.Recordset
    If m_seedOnlyMissing Then
        Set rs = m_db.OpenRecordset("SELECT COUNT(*) FROM [" & m_seedTable & "] WHERE " & Where, dbOpenSnapshot)
        If rs(0) > 0 Then
            rs.Close
            Exit Function
        End If
        rs.Close
    End If
    ExecSeed Sql
    SeedRow = True
End Function

Private Sub GrantNewPermission(ByVal PermissionKey As String, ByVal RoleIDs As String)
    ' Only for a permission added to an existing back-end (a new one is granted by Seed_RolePermissions).
    Dim ids() As String, i As Long
    If Not m_seedOnlyMissing Or Len(RoleIDs) = 0 Then Exit Sub
    ids = Split(RoleIDs, ",")
    For i = 0 To UBound(ids)
        If DCountIn("RolePermissions", "[RoleID] = " & ids(i) & " AND [PermissionKey] = '" & PermissionKey & "'") = 0 And _
           DCountIn("Roles", "[RoleID] = " & ids(i)) > 0 Then
            m_db.Execute "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (" & ids(i) & _
                         ", '" & PermissionKey & "')", dbFailOnError
        End If
    Next
End Sub

Private Sub EnsureDeveloperUser()
    ' The programmer: above the administrator, every permission, hidden from the users screen.
    ' Created only with the password typed now: there is never a programmer account without one.
    ' (PasswordHash / NewSalt of modSecurity through Application.Run: no compile-time dependency.)
    Dim pwd As String, salt As String
    If DCountIn("Employees", "[IsDeveloper] <> 0") > 0 Then Exit Sub
    If DCountIn("Employees", "[Username] = 'developer'") > 0 Then
        LogLine "تنبيه: يوجد مستخدم باسم developer وليس هو المبرمج؛ لم يُنشأ حساب المبرمج."
        Exit Sub
    End If
    Do
        pwd = InputBox("إنشاء حساب المبرمج (اسم المستخدم: developer)." & vbCrLf & vbCrLf & _
                       "اكتب كلمة مرور له (6 أحرف على الأقل) واحتفظ بها. لا تعطها لأحد." & vbCrLf & vbCrLf & _
                       "إلغاء = لا يُنشأ الآن، ويُطلب في التشغيل التالي لـ BuildSchema.", "حساب المبرمج")
        If Len(pwd) = 0 Then
            LogLine "لم يُنشأ حساب المبرمج: لم تُكتب كلمة مرور."
            Exit Sub
        End If
        If Len(pwd) >= 6 And pwd = Trim$(pwd) And pwd <> "developer" Then Exit Do
        MsgBox "كلمة المرور 6 أحرف على الأقل، بدون مسافة في أولها أو آخرها، ولا تساوي اسم المستخدم.", _
               vbExclamation + MSG_RTL, "حساب المبرمج"
    Loop
    salt = Application.Run("NewSalt")
    m_db.Execute "INSERT INTO [Employees] ([EmployeeName], [JobTitle], [Username], [RoleID], [MaxDiscountPercent], " & _
                 "[MustChangePassword], [IsActive], [IsDeveloper], [PasswordSalt], [PasswordHash]) VALUES " & _
                 "('المبرمج', 'المبرمج', 'developer', 1, 1, False, True, True, '" & salt & "', '" & _
                 Application.Run("PasswordHash", pwd, salt) & "')", dbFailOnError
    LogLine "تم إنشاء حساب المبرمج: developer"
End Sub

Private Function DCountIn(ByVal TableName As String, ByVal Where As String) As Long
    Dim rs As DAO.Recordset
    Set rs = m_db.OpenRecordset("SELECT COUNT(*) FROM [" & TableName & "] WHERE " & Where, dbOpenSnapshot)
    DCountIn = rs(0)
    rs.Close
End Function

Private Sub EndSeed(ByVal TableName As String, ByVal RowCount As Long)
    DBEngine.Workspaces(0).CommitTrans
    m_inTrans = False
    If m_seedOnlyMissing Then
        If m_seedAdded > 0 Then LogLine "  * سجلات جديدة: " & TableName & " (" & m_seedAdded & " سجل)"
        Exit Sub
    End If
    m_seeded = m_seeded + 1
    LogLine "  * بيانات أساسية: " & TableName & " (" & RowCount & " سجل)"
End Sub

'------------------------------------------------------------------------------
' General helpers
'------------------------------------------------------------------------------
Private Function DefaultBackEndPath() As String
    DefaultBackEndPath = CurrentProject.Path & "\" & BE_FILE_NAME
End Function

Private Function TableExistsIn(ByVal db As DAO.Database, ByVal TableName As String) As Boolean
    Dim tdf As DAO.TableDef
    For Each tdf In db.TableDefs
        If StrComp(tdf.Name, TableName, vbTextCompare) = 0 Then
            TableExistsIn = True
            Exit Function
        End If
    Next
End Function

Private Function IsUserTable(ByVal tdf As DAO.TableDef) As Boolean
    If (tdf.Attributes And dbSystemObject) <> 0 Then Exit Function
    If Left$(tdf.Name, 4) = "MSys" Or Left$(tdf.Name, 1) = "~" Then Exit Function
    IsUserTable = True
End Function

Private Function InSchema(ByVal TableName As String) As Boolean
    InSchema = InStr(1, "," & SCHEMA_TABLES & ",", "," & TableName & ",", vbTextCompare) > 0
End Function

Public Function SchemaTableList() As String
    ' The tables of the back-end, comma separated (modSqlServer moves and links them, docs/68).
    SchemaTableList = SCHEMA_TABLES
End Function

Private Sub SetFieldRule(ByVal TableName As String, ByVal FieldName As String, ByVal Rule As String, _
                         ByVal RuleText As String)
    ' A rule the schema changed on a field that already exists (schema.RULE_UPGRADES, looser rules only).
    Dim fld As DAO.Field
    On Error GoTo Failed
    Set fld = m_db.TableDefs(TableName).Fields(FieldName)
    If fld.ValidationRule <> Rule Then
        fld.ValidationRule = Rule
        fld.ValidationText = RuleText
        LogLine "  ~ تغيّر شرط الحقل: " & TableName & "." & FieldName
    End If
    Exit Sub
Failed:
    LogLine "  ! تعذّر تغيير شرط الحقل " & TableName & "." & FieldName & ": " & Err.Description
End Sub

Private Sub DropOldIndex(ByVal TableName As String, ByVal IndexName As String)
    ' An index the schema replaced (schema.DROPPED_INDEXES): its new index was added by CreateAllTables.
    Dim idx As DAO.Index
    On Error GoTo Failed
    For Each idx In m_db.TableDefs(TableName).Indexes
        If StrComp(idx.Name, IndexName, vbTextCompare) = 0 Then
            m_db.TableDefs(TableName).Indexes.Delete IndexName
            LogLine "  - أُزيل الفهرس القديم: " & TableName & "." & IndexName
            Exit Sub
        End If
    Next
    Exit Sub
Failed:
    LogLine "  ! تعذّر حذف الفهرس " & TableName & "." & IndexName & ": " & Err.Description
End Sub

Private Sub LogLine(ByVal Msg As String)
    m_log = m_log & Msg & vbCrLf
    Debug.Print Msg
End Sub

'------------------------------------------------------------------------------
' Generated: table definitions
'------------------------------------------------------------------------------

Private Sub CreateAllTables()
    CreateTable_Settings
    CreateTable_Sequences
    CreateTable_Roles
    CreateTable_Permissions
    CreateTable_RolePermissions
    CreateTable_Employees
    CreateTable_Screens
    CreateTable_UserScreens
    CreateTable_Activations
    CreateTable_Categories
    CreateTable_Units
    CreateTable_PaymentMethods
    CreateTable_Currencies
    CreateTable_CurrencyRates
    CreateTable_CashBoxes
    CreateTable_CashBoxUsers
    CreateTable_Warehouses
    CreateTable_Suppliers
    CreateTable_PriceLists
    CreateTable_Customers
    CreateTable_Products
    CreateTable_ProductUnits
    CreateTable_PriceListItems
    CreateTable_Promotions
    CreateTable_Coupons
    CreateTable_SalesInvoices
    CreateTable_SalesInvoiceDetails
    CreateTable_SalesReturns
    CreateTable_SalesReturnDetails
    CreateTable_PurchaseInvoices
    CreateTable_PurchaseInvoiceDetails
    CreateTable_PurchaseReturns
    CreateTable_PurchaseReturnDetails
    CreateTable_CustomerPayments
    CreateTable_SupplierPayments
    CreateTable_Banks
    CreateTable_BankTransactions
    CreateTable_Cheques
    CreateTable_FixedAssets
    CreateTable_DepreciationRuns
    CreateTable_AssetDepreciations
    CreateTable_AssetRevaluations
    CreateTable_AssetTransfers
    CreateTable_CostCenters
    CreateTable_SalesReps
    CreateTable_SalesRepTargets
    CreateTable_CommissionRuns
    CreateTable_CommissionLines
    CreateTable_Budgets
    CreateTable_BudgetLines
    CreateTable_PayrollRuns
    CreateTable_PayrollLines
    CreateTable_SalaryTaxBrackets
    CreateTable_BankReconciliations
    CreateTable_BankClearings
    CreateTable_CustomerAllocations
    CreateTable_InstallmentPlans
    CreateTable_InstallmentLines
    CreateTable_LoyaltyMoves
    CreateTable_ProductSerials
    CreateTable_ProductBatches
    CreateTable_BatchMoves
    CreateTable_LandedCosts
    CreateTable_LandedCostCharges
    CreateTable_LandedCostLines
    CreateTable_ProductComponents
    CreateTable_AssemblyOrders
    CreateTable_AssemblyLines
    CreateTable_EmployeeDocuments
    CreateTable_EmployeeContracts
    CreateTable_Attendance
    CreateTable_ApprovalRules
    CreateTable_ApprovalRequests
    CreateTable_ApprovalSteps
    CreateTable_Attachments
    CreateTable_MessageTemplates
    CreateTable_Messages
    CreateTable_SerialRepairs
    CreateTable_GiftCards
    CreateTable_SupplierAllocations
    CreateTable_ExpenseTypes
    CreateTable_Expenses
    CreateTable_RecurringExpenses
    CreateTable_CashVouchers
    CreateTable_CashClosings
    CreateTable_Accounts
    CreateTable_JournalSourceTypes
    CreateTable_JournalEntries
    CreateTable_JournalLines
    CreateTable_PeriodClosings
    CreateTable_FiscalPeriods
    CreateTable_FiscalYearClosings
    CreateTable_FiscalYearClosingLines
    CreateTable_VatReturns
    CreateTable_ManualEntries
    CreateTable_ManualEntryLines
    CreateTable_OpeningBalances
    CreateTable_OpeningStock
    CreateTable_TransactionTypes
    CreateTable_InventoryTransactions
    CreateTable_StockTransfers
    CreateTable_StockTransferLines
    CreateTable_StockParties
    CreateTable_StockDocuments
    CreateTable_StockDocumentLines
    CreateTable_StockNotes
    CreateTable_StockNoteLines
    CreateTable_SalesOrders
    CreateTable_Quotations
    CreateTable_QuotationLines
    CreateTable_PurchaseOrders
    CreateTable_PurchaseOrderLines
    CreateTable_RepDays
    CreateTable_RouteStops
    CreateTable_RepVisits
    CreateTable_RepPrices
    CreateTable_SalesOrderLines
    CreateTable_StockCounts
    CreateTable_StockCountDetails
    CreateTable_AuditLog
    CreateTable_AuditChanges
    CreateTable_LabelSettings
    CreateTable_EInvoiceLog
    CreateTable_OfficeSyncLog
End Sub

Private Sub CreateTable_Settings()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Settings") Then Exit Sub
    AddField tdf, "SettingID", "LONG", 0, True, "1", _
             "=1", "يسمح بسجل إعدادات واحد فقط", "رقم الإعداد", ""
    AddField tdf, "StoreName", "TEXT", 150, True, "", _
             "", "", "اسم المحل", ""
    AddField tdf, "StoreNameEn", "TEXT", 150, False, "", _
             "", "", "اسم المحل بالإنجليزية", ""
    AddField tdf, "VATNumber", "TEXT", 15, False, "", _
             "Is Null Or Like ""3#############3"" Or Like ""#########""", "الرقم الضريبي: 15 رقمًا يبدأ وينتهي بالرقم 3 (السعودية)، أو 9 أرقام (مصر)", "الرقم الضريبي", ""
    AddField tdf, "CRNumber", "TEXT", 20, False, "", _
             "", "", "السجل التجاري", ""
    AddField tdf, "BuildingNo", "TEXT", 10, False, "", _
             "", "", "رقم المبنى", ""
    AddField tdf, "StreetName", "TEXT", 100, False, "", _
             "", "", "الشارع", ""
    AddField tdf, "District", "TEXT", 100, False, "", _
             "", "", "الحي", ""
    AddField tdf, "City", "TEXT", 50, False, "", _
             "", "", "المدينة", ""
    AddField tdf, "PostalCode", "TEXT", 10, False, "", _
             "", "", "الرمز البريدي", ""
    AddField tdf, "AdditionalNo", "TEXT", 10, False, "", _
             "", "", "الرقم الإضافي", ""
    AddField tdf, "CountryCode", "TEXT", 2, True, """SA""", _
             "In (""SA"",""EG"")", "SA = السعودية، EG = مصر", "دولة التشغيل", "تحدد عملة البرنامج والضريبة والرقم الضريبي والفاتورة الإلكترونية (docs/44)"
    AddField tdf, "Phone", "TEXT", 20, False, "", _
             "", "", "الهاتف", ""
    AddField tdf, "Email", "TEXT", 100, False, "", _
             "", "", "البريد الإلكتروني", ""
    AddField tdf, "VATRate", "RATE", 0, True, "0.15", _
             ">=0 And <1", "النسبة يجب أن تكون بين 0% و 100%", "نسبة الضريبة", ""
    AddField tdf, "PricesIncludeVAT", "BOOL", 0, False, "True", _
             "", "", "الأسعار شاملة الضريبة", ""
    AddField tdf, "AllowNegativeStock", "BOOL", 0, False, "False", _
             "", "", "السماح بالبيع بالسالب", ""
    AddField tdf, "CurrencyCode", "TEXT", 3, True, """SAR""", _
             "", "", "العملة", ""
    AddField tdf, "DefaultCustomerID", "LONG", 0, True, "1", _
             "", "", "العميل الافتراضي", ""
    AddField tdf, "ZatcaPhase", "BYTE", 0, True, "1", _
             "In (1,2)", "المرحلة 1 أو 2", "مرحلة فاتورة", ""
    AddField tdf, "ZatcaEnvironment", "TEXT", 20, False, "", _
             "", "", "بيئة الربط مع الهيئة", "غير مستخدم: EInvoiceEnvironment"
    AddField tdf, "LastInvoiceHash", "TEXT", 255, False, "", _
             "", "", "بصمة آخر مستند", "تبدأ بالقيمة الافتراضية التي تحددها الهيئة لأول فاتورة"
    AddField tdf, "BackupFolder", "TEXT", 255, False, "", _
             "", "", "مجلد النسخ الاحتياطي", ""
    AddField tdf, "BackupKeepCount", "INT", 0, True, "30", _
             ">=1", "احتفظ بنسخة واحدة على الأقل", "عدد النسخ المحتفظ بها", ""
    AddField tdf, "SlowMovingDays", "INT", 0, True, "90", _
             ">=1", "عدد الأيام يجب أن يكون 1 أو أكثر", "أيام عدم الحركة", ""
    AddField tdf, "ReceiptFooter", "TEXT", 255, False, "", _
             "", "", "تذييل الفاتورة", ""
    AddField tdf, "LogoPath", "TEXT", 255, False, "", _
             "", "", "مسار الشعار", ""
    AddField tdf, "UpdatedAt", "DATETIME", 0, False, "", _
             "", "", "آخر تعديل", ""
    AddField tdf, "POSMode", "TEXT", 10, True, """RETAIL""", _
             "In (""RETAIL"",""RESTAURANT"",""CAFE"")", "اختر شاشة البيع من القائمة", "شاشة البيع", "RETAIL = المحلات (باركود)، RESTAURANT = المطاعم (لمس)، CAFE = الكافيهات (لمس)"
    AddField tdf, "ImagesFolder", "TEXT", 255, False, "", _
             "", "", "مجلد صور المنتجات", "المسارات النسبية للصور تُقرأ منه؛ فارغ = مجلد Images بجانب ملف البيانات"
    AddField tdf, "InvoicePrintMode", "TEXT", 10, True, """PREVIEW""", _
             "In (""DIRECT"",""PREVIEW"",""NONE"")", "اختر طريقة الطباعة من القائمة", "الطباعة عند حفظ الفاتورة", "DIRECT = طباعة مباشرة بدون معاينة، PREVIEW = عرض المعاينة، NONE = بدون طباعة"
    AddField tdf, "AllowAdminCompanyName", "BOOL", 0, False, "False", _
             "", "", "السماح لمدير النظام بتغيير اسم المحل", ""
    AddField tdf, "ClosedThrough", "DATETIME", 0, False, "", _
             "", "", "الفترة مقفلة حتى (لا يُضاف ولا يُعدَّل مستند بتاريخ حتى هذا اليوم)", ""
    AddField tdf, "OpeningDate", "DATE", 0, False, "", _
             "", "", "تاريخ بدء التشغيل (تاريخ كل الأرصدة الافتتاحية، docs/52)", ""
    AddField tdf, "DefaultBankID", "LONG", 0, False, "", _
             "", "", "البنك الافتراضي للتحويلات البنكية", "المبالغ المدفوعة أو المستلمة بطريقة «تحويل بنكي» تُقيَّد في حساب هذا البنك"
    AddField tdf, "GosiEmployeeRate", "RATE", 0, True, "0.0975", _
             ">=0 And <1", "النسبة يجب أن تكون بين 0% و 100%", "التأمينات: حصة الموظف المواطن", ""
    AddField tdf, "GosiEmployerRate", "RATE", 0, True, "0.1175", _
             ">=0 And <1", "النسبة يجب أن تكون بين 0% و 100%", "التأمينات: حصة المنشأة عن المواطن", ""
    AddField tdf, "GosiNonSaudiRate", "RATE", 0, True, "0.02", _
             ">=0 And <1", "النسبة يجب أن تكون بين 0% و 100%", "التأمينات: حصة المنشأة عن غير المواطن (الأخطار المهنية)", ""
    AddField tdf, "GosiMaxWage", "MONEY", 0, True, "45000", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "التأمينات: الحد الأعلى للأجر الخاضع", ""
    AddField tdf, "GosiMinWage", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "التأمينات: الحد الأدنى لأجر الاشتراك", "0 = بلا حد أدنى؛ مصر: الحد الأدنى لأجر الاشتراك في السنة (docs/116)"
    AddField tdf, "SalaryTaxExemption", "MONEY", 0, True, "20000", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "ضريبة كسب العمل: الإعفاء الشخصي السنوي", "مصر فقط (docs/117): يُطرح من الدخل السنوي قبل الشرائح"
    AddField tdf, "LoyaltyEnabled", "BOOL", 0, False, "False", _
             "", "", "تفعيل نقاط الولاء", ""
    AddField tdf, "LoyaltyEarnAmount", "MONEY", 0, True, "10", _
             ">0", "مبلغ النقطة يجب أن يكون أكبر من صفر", "نقاط الولاء: كل مبلغ مشتريات يكسب نقطة", ""
    AddField tdf, "LoyaltyPointValue", "MONEY", 0, True, "0.1", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "نقاط الولاء: قيمة النقطة عند الاستبدال", ""
    AddField tdf, "LoyaltyMinRedeem", "LONG", 0, False, "100", _
             ">=1", "أقل عدد للاستبدال نقطة واحدة", "نقاط الولاء: أقل عدد يُستبدل", ""
    AddField tdf, "LoyaltyCouponDays", "INT", 0, False, "30", _
             ">=1", "صلاحية الكوبون يوم واحد على الأقل", "نقاط الولاء: صلاحية كوبون الاستبدال (يوم)", ""
    AddField tdf, "LoyaltyStartDate", "DATE", 0, False, "", _
             "", "", "نقاط الولاء: تحتسب الفواتير من", ""
    AddField tdf, "CreditBlockDays", "INT", 0, False, "0", _
             ">=0", "عدد الأيام لا يكون سالبًا", "إيقاف البيع الآجل لعميل متأخر أكثر من (يوم)", ""
    AddField tdf, "EInvoiceEnabled", "BOOL", 0, False, "False", _
             "", "", "تفعيل الفاتورة الإلكترونية", ""
    AddField tdf, "OpenSslPath", "TEXT", 255, False, "", _
             "", "", "مسار برنامج OpenSSL", "فارغ = openssl في مسار النظام (docs/46)"
    AddField tdf, "ZatcaKeyFile", "TEXT", 255, False, "", _
             "", "", "ملف المفتاح الخاص للجهاز", "secp256k1، على جهاز آمن؛ لا يُحفظ في البيانات"
    AddField tdf, "ZatcaCertificate", "MEMO", 0, False, "", _
             "", "", "شهادة الجهاز (CSID)", ""
    AddField tdf, "ZatcaDeviceSerial", "TEXT", 36, False, "", _
             "", "", "الرقم التسلسلي للجهاز لدى الهيئة", "UUID يُنشأ عند أول تسجيل (docs/47)"
    AddField tdf, "ZatcaBranchName", "TEXT", 100, False, "", _
             "", "", "اسم الفرع في شهادة الجهاز", ""
    AddField tdf, "ZatcaIndustry", "TEXT", 100, False, "", _
             "", "", "نشاط المنشأة في شهادة الجهاز", ""
    AddField tdf, "ZatcaCsr", "MEMO", 0, False, "", _
             "", "", "طلب شهادة الجهاز (CSR)", ""
    AddField tdf, "ZatcaComplianceToken", "MEMO", 0, False, "", _
             "", "", "شهادة الامتثال (binarySecurityToken)", ""
    AddField tdf, "ZatcaComplianceSecret", "TEXT", 255, False, "", _
             "", "", "الكلمة السرية لشهادة الامتثال", "لا تُكتب في سجل الإرسال"
    AddField tdf, "ZatcaRequestId", "TEXT", 30, False, "", _
             "", "", "رقم طلب شهادة الامتثال", ""
    AddField tdf, "ZatcaProductionToken", "MEMO", 0, False, "", _
             "", "", "الشهادة الفعلية (binarySecurityToken)", ""
    AddField tdf, "ZatcaProductionSecret", "TEXT", 255, False, "", _
             "", "", "الكلمة السرية للشهادة الفعلية", "لا تُكتب في سجل الإرسال"
    AddField tdf, "ZatcaOnboardEnv", "TEXT", 12, False, "", _
             "", "", "البيئة التي سُجّل فيها الجهاز", ""
    AddField tdf, "ZatcaOnboardStage", "TEXT", 20, False, "", _
             "", "", "مرحلة تسجيل الجهاز", "COMPLIANCE ثم CHECKED ثم PRODUCTION (docs/47)"
    AddField tdf, "EtaClientId", "TEXT", 100, False, "", _
             "", "", "مصر: Client ID لجهاز نقطة البيع", "من بوابة المصلحة عند تسجيل الجهاز (docs/48)"
    AddField tdf, "EtaClientSecret", "TEXT", 255, False, "", _
             "", "", "مصر: Client Secret لجهاز نقطة البيع", "لا يُكتب في سجل الإرسال"
    AddField tdf, "EtaPosSerial", "TEXT", 100, False, "", _
             "", "", "مصر: الرقم التسلسلي لجهاز نقطة البيع", ""
    AddField tdf, "EtaPosOsVersion", "TEXT", 50, False, "", _
             "", "", "مصر: نظام تشغيل الجهاز", "فارغ = Windows"
    AddField tdf, "EtaPreSharedKey", "TEXT", 255, False, "", _
             "", "", "مصر: المفتاح المشترك للجهاز (إن وُجد)", ""
    AddField tdf, "EtaBranchCode", "TEXT", 10, False, "", _
             "", "", "مصر: كود الفرع", "فارغ = 0 (الفرع الرئيسي)"
    AddField tdf, "EtaActivityCode", "TEXT", 8, False, "", _
             "", "", "مصر: كود النشاط", ""
    AddField tdf, "EtaGovernate", "TEXT", 50, False, "", _
             "", "", "مصر: المحافظة", ""
    AddField tdf, "EtaLastUUID", "TEXT", 64, False, "", _
             "", "", "مصر: معرّف آخر إيصال للجهاز", "سلسلة الإيصالات (previousUUID)"
    AddField tdf, "EtaErpClientId", "TEXT", 100, False, "", _
             "", "", "مصر: Client ID للبرنامج (الفاتورة الإلكترونية)", "docs/49"
    AddField tdf, "EtaErpClientSecret", "TEXT", 255, False, "", _
             "", "", "مصر: Client Secret للبرنامج", "لا يُكتب في سجل الإرسال"
    AddField tdf, "EtaSignerPath", "TEXT", 255, False, "", _
             "", "", "مصر: برنامج التوقيع (فلاشة التوقيع)", "فارغ = النسخة 0.9 بلا توقيع، في بيئة ما قبل الإنتاج فقط"
    AddField tdf, "EtaSignerArgs", "TEXT", 255, False, "", _
             "", "", "مصر: معاملات برنامج التوقيع", "فارغ = ""{IN}"" ""{OUT}"" ""{PIN}"""
    AddField tdf, "EtaTokenPin", "TEXT", 50, False, "", _
             "", "", "مصر: الرقم السري لفلاشة التوقيع", "فارغ إذا كان برنامج التوقيع يطلبه بنفسه"
    AddField tdf, "EInvoiceEnvironment", "TEXT", 12, True, """TEST""", _
             "In (""TEST"",""SIMULATION"",""PRODUCTION"")", "TEST = تجريبية، SIMULATION = محاكاة، PRODUCTION = فعلية", "بيئة الفاتورة الإلكترونية", "السعودية: بوابة المطورين / المحاكاة / الفعلية؛ مصر: ما قبل الإنتاج / الفعلية (docs/45)"
    AddField tdf, "ServerLiveSince", "DATETIME", 0, False, "", _
             "", "", "البيانات الفعلية على SQL Server منذ", "يُكتب على الخادم عند ربط البرنامج به (docs/70): لا يُنقل فوقه من ملف Access، والأجهزة الأخرى تُربط بلا مطابقة"
    AddField tdf, "OfficeSyncComputer", "TEXT", 64, False, "", _
             "", "", "جهاز مهام المكتب", "اسم جهاز Access الذي يحدّث القيود ويرسل الفواتير الإلكترونية تلقائيًا (docs/84)؛ فارغ = لا تشغيل تلقائي"
    AddField tdf, "OfficeSyncMinutes", "INT", 0, False, "15", _
             ">=0 And <=1440", "من 0 إلى 1440 دقيقة؛ 0 = يدويًا فقط", "تشغيل مهام المكتب كل (دقيقة)", ""
    AddField tdf, "OfficeSyncLastAt", "DATETIME", 0, False, "", _
             "", "", "آخر تشغيل لمهام المكتب", ""
    AddField tdf, "OfficeSyncLastResult", "TEXT", 255, False, "", _
             "", "", "نتيجة آخر تشغيل لمهام المكتب", "فارغ = بلا مشكلة"
    AddField tdf, "HrWorkStart", "TEXT", 5, True, """08:00""", _
             "", "", "بداية الدوام", "ساعة:دقيقة، مثل 08:30؛ التأخير يُحسب منه، وتفحص صيغته الشاشة (docs/124)"
    AddField tdf, "HrWorkEnd", "TEXT", 5, True, """17:00""", _
             "", "", "نهاية الدوام", "الانصراف المبكر والعمل الإضافي يُحسبان منه"
    AddField tdf, "HrGraceMinutes", "INT", 0, True, "15", _
             ">=0 And <=240", "من 0 إلى 240 دقيقة", "سماح التأخير (دقيقة)", ""
    AddField tdf, "HrAlertDays", "INT", 0, True, "30", _
             ">=0 And <=365", "من 0 إلى 365 يومًا", "التنبيه قبل انتهاء الوثائق والعقود (أيام)", ""
    AddField tdf, "HrSelfAttendance", "BOOL", 0, False, "True", _
             "", "", "يسجّل الموظف حضوره وانصرافه بنفسه", ""
    AddField tdf, "AttachMaxKB", "LONG", 0, True, "2048", _
             ">=10 And <=10240", "من 10 إلى 10240 كيلوبايت", "الحد الأقصى لحجم المرفق (كيلوبايت)", "يغيّره من يملك صلاحية الإعدادات من شاشة المرفقات (docs/126)"
    AddField tdf, "MsgSmsUrl", "TEXT", 255, False, "", _
             "", "", "عنوان بوابة الرسائل النصية", "https://... بالرموز {PHONE} و{TEXT} و{SENDER}؛ فارغ = لم تُضبط (docs/127)"
    AddField tdf, "MsgSmsBody", "TEXT", 255, False, "", _
             "", "", "محتوى طلب الرسائل النصية", "فارغ = طلب GET؛ يبدأ بـ { = JSON، وإلا نموذج؛ بالرموز نفسها"
    AddField tdf, "MsgSmsToken", "TEXT", 255, False, "", _
             "", "", "مفتاح بوابة الرسائل النصية", "سرّي: لا يظهر في سجل التدقيق ولا يخرج من الخادم"
    AddField tdf, "MsgSmsSender", "TEXT", 30, False, "", _
             "", "", "اسم المرسل في الرسائل النصية", ""
    AddField tdf, "MsgWaMode", "TEXT", 10, True, """LINK""", _
             "In (""LINK"",""API"")", "طريقة واتساب: LINK رابط المحادثة أو API بوابة", "طريقة واتساب", ""
    AddField tdf, "MsgWaUrl", "TEXT", 255, False, "", _
             "", "", "عنوان بوابة واتساب", "للطريقة API فقط، بالرموز نفسها"
    AddField tdf, "MsgWaBody", "TEXT", 255, False, "", _
             "", "", "محتوى طلب واتساب", ""
    AddField tdf, "MsgWaToken", "TEXT", 255, False, "", _
             "", "", "مفتاح بوابة واتساب", "سرّي مثل مفتاح الرسائل النصية"
    AddIndex tdf, "PrimaryKey", "SettingID", True, True, False
    EndTable tdf, "إعدادات المحل: سجل واحد فقط يحتوي بيانات المحل الضريبية وإعدادات التشغيل.", "", ""
End Sub

Private Sub CreateTable_Sequences()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Sequences") Then Exit Sub
    AddField tdf, "SequenceName", "TEXT", 30, True, "", _
             "", "", "اسم العدّاد", ""
    AddField tdf, "Prefix", "TEXT", 10, False, "", _
             "", "", "البادئة", ""
    AddField tdf, "NextValue", "LONG", 0, True, "1", _
             ">=1", "الرقم التالي يجب أن يكون 1 أو أكثر", "الرقم التالي", ""
    AddField tdf, "PadLength", "BYTE", 0, True, "6", _
             "Between 0 And 12", "من 0 إلى 12 خانة", "عدد الخانات", ""
    AddField tdf, "Description", "TEXT", 100, False, "", _
             "", "", "الوصف", ""
    AddIndex tdf, "PrimaryKey", "SequenceName", True, True, False
    EndTable tdf, "عدّادات الترقيم: يولّد أرقامًا تسلسلية بدون فجوات للفواتير والسندات (يُزاد داخل نفس معاملة الحفظ).", "", ""
End Sub

Private Sub CreateTable_Roles()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Roles") Then Exit Sub
    AddField tdf, "RoleID", "LONG", 0, True, "", _
             "", "", "رقم الدور", ""
    AddField tdf, "RoleCode", "TEXT", 20, True, "", _
             "", "", "رمز الدور", ""
    AddField tdf, "RoleName", "TEXT", 50, True, "", _
             "", "", "اسم الدور", ""
    AddField tdf, "RoleNameEn", "TEXT", 50, False, "", _
             "", "", "الاسم بالإنجليزية", "يظهر في الواجهة الإنجليزية"
    AddField tdf, "Description", "TEXT", 255, False, "", _
             "", "", "الوصف", ""
    AddIndex tdf, "PrimaryKey", "RoleID", True, True, False
    AddIndex tdf, "UX_RoleCode", "RoleCode", False, True, False
    EndTable tdf, "الأدوار: مستويات الصلاحيات: مدير النظام، مدير، كاشير.", "", ""
End Sub

Private Sub CreateTable_Permissions()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Permissions") Then Exit Sub
    AddField tdf, "PermissionKey", "TEXT", 50, True, "", _
             "", "", "رمز الصلاحية", ""
    AddField tdf, "PermissionName", "TEXT", 100, True, "", _
             "", "", "اسم الصلاحية", ""
    AddField tdf, "PermissionNameEn", "TEXT", 100, False, "", _
             "", "", "الاسم بالإنجليزية", "يظهر في الواجهة الإنجليزية"
    AddField tdf, "ModuleName", "TEXT", 50, False, "", _
             "", "", "القسم", ""
    AddField tdf, "ModuleNameEn", "TEXT", 50, False, "", _
             "", "", "القسم بالإنجليزية", "يظهر في الواجهة الإنجليزية"
    AddField tdf, "SortOrder", "INT", 0, True, "0", _
             "", "", "الترتيب", ""
    AddIndex tdf, "PrimaryKey", "PermissionKey", True, True, False
    EndTable tdf, "الصلاحيات: قائمة الصلاحيات التي يمكن منحها للأدوار.", "", ""
End Sub

Private Sub CreateTable_RolePermissions()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "RolePermissions") Then Exit Sub
    AddField tdf, "RoleID", "LONG", 0, True, "", _
             "", "", "الدور", ""
    AddField tdf, "PermissionKey", "TEXT", 50, True, "", _
             "", "", "الصلاحية", ""
    AddIndex tdf, "PrimaryKey", "RoleID,PermissionKey", True, True, False
    EndTable tdf, "صلاحيات الأدوار: ربط كل دور بالصلاحيات الممنوحة له (علاقة متعدد لمتعدد).", "", ""
End Sub

Private Sub CreateTable_Employees()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Employees") Then Exit Sub
    AddField tdf, "EmployeeID", "AUTO", 0, False, "", _
             "", "", "رقم الموظف", ""
    AddField tdf, "EmployeeName", "TEXT", 100, True, "", _
             "", "", "اسم الموظف", ""
    AddField tdf, "JobTitle", "TEXT", 50, False, "", _
             "", "", "المسمى الوظيفي", ""
    AddField tdf, "Mobile", "TEXT", 20, False, "", _
             "", "", "الجوال", ""
    AddField tdf, "Username", "TEXT", 30, True, "", _
             "", "", "اسم المستخدم", ""
    AddField tdf, "PasswordHash", "TEXT", 64, False, "", _
             "", "", "بصمة كلمة المرور", "SHA-256 بصيغة hex؛ كلمة المرور نفسها لا تُحفظ أبدًا"
    AddField tdf, "PasswordSalt", "TEXT", 32, False, "", _
             "", "", "ملح التشفير", ""
    AddField tdf, "RoleID", "LONG", 0, True, "", _
             "", "", "الدور", ""
    AddField tdf, "MaxDiscountPercent", "RATE", 0, True, "0", _
             ">=0 And <=1", "النسبة بين 0% و 100%", "أقصى نسبة خصم", ""
    AddField tdf, "MustChangePassword", "BOOL", 0, False, "True", _
             "", "", "يجب تغيير كلمة المرور", ""
    AddField tdf, "FailedLoginCount", "INT", 0, True, "0", _
             "", "", "محاولات الدخول الفاشلة", ""
    AddField tdf, "LockedUntil", "DATETIME", 0, False, "", _
             "", "", "مقفل حتى", ""
    AddField tdf, "LastLoginAt", "DATETIME", 0, False, "", _
             "", "", "آخر دخول", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddField tdf, "Notes", "MEMO", 0, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "صندوق النقدية", "تدخل فيه نقدية مبيعاته وسنداته؛ فارغ = أول صندوق كاشير نشط"
    AddField tdf, "IsDeveloper", "BOOL", 0, False, "False", _
             "", "", "المبرمج", ""
    AddField tdf, "CustomScreens", "BOOL", 0, False, "False", _
             "", "", "صلاحيات شاشات خاصة", ""
    AddField tdf, "OnPayroll", "BOOL", 0, False, "False", _
             "", "", "في مسير الرواتب", ""
    AddField tdf, "BasicSalary", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الراتب الأساسي", ""
    AddField tdf, "HousingAllowance", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "بدل السكن", ""
    AddField tdf, "TransportAllowance", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "بدل النقل", ""
    AddField tdf, "OtherAllowance", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "بدلات أخرى", ""
    AddField tdf, "IsSaudi", "BOOL", 0, False, "False", _
             "", "", "مواطن (التأمينات بحصتي الموظف والمنشأة)", ""
    AddField tdf, "AdvanceInstallment", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "قسط السلفة الشهري", "0 = يُخصم كل الرصيد في أول مسير"
    AddField tdf, "InsuredWage", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "أجر الاشتراك في التأمينات", "0 = يُحسب من الراتب (السعودية: الأساسي + السكن، مصر: الأساسي + كل البدلات الثابتة)؛ docs/116"
    AddField tdf, "SalaryTaxExempt", "BOOL", 0, False, "False", _
             "", "", "معفى من ضريبة كسب العمل", ""
    AddField tdf, "NationalID", "TEXT", 15, False, "", _
             "", "", "رقم الهوية / الإقامة", ""
    AddField tdf, "IBAN", "TEXT", 34, False, "", _
             "", "", "آيبان الموظف", ""
    AddField tdf, "HireDate", "DATE", 0, False, "", _
             "", "", "تاريخ التعيين", ""
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "مركز التكلفة", "مبيعاته ومسير راتبه على هذا المركز"
    AddField tdf, "WarehouseID", "LONG", 0, False, "", _
             "", "", "مخزن المستخدم", "فارغ = المخزن الرئيسي"
    AddIndex tdf, "PrimaryKey", "EmployeeID", True, True, False
    AddIndex tdf, "UX_Username", "Username", False, True, False
    EndTable tdf, "الموظفون والمستخدمون: كل موظف هو مستخدم للنظام؛ لا يُحذف بل يُعطَّل للحفاظ على سجل عملياته.", "", ""
End Sub

Private Sub CreateTable_Screens()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Screens") Then Exit Sub
    AddField tdf, "ScreenName", "TEXT", 64, True, "", _
             "", "", "اسم الشاشة في Access", ""
    AddField tdf, "ScreenTitle", "TEXT", 100, True, "", _
             "", "", "الشاشة", ""
    AddField tdf, "ScreenTitleEn", "TEXT", 100, False, "", _
             "", "", "الاسم بالإنجليزية", "يظهر في الواجهة الإنجليزية"
    AddField tdf, "ModuleName", "TEXT", 50, False, "", _
             "", "", "القسم", ""
    AddField tdf, "ModuleNameEn", "TEXT", 50, False, "", _
             "", "", "القسم بالإنجليزية", "يظهر في الواجهة الإنجليزية"
    AddField tdf, "SortOrder", "INT", 0, True, "0", _
             "", "", "الترتيب", ""
    AddField tdf, "PermissionKey", "TEXT", 50, False, "", _
             "", "", "صلاحية الدور", "فارغ = متاحة لكل المستخدمين؛ تُستخدم للمستخدم الذي ليست له صلاحيات شاشات خاصة"
    AddField tdf, "HasAdd", "BOOL", 0, False, "False", _
             "", "", "فيها إضافة / حفظ مستند", ""
    AddField tdf, "HasEdit", "BOOL", 0, False, "False", _
             "", "", "فيها تعديل", ""
    AddField tdf, "HasDelete", "BOOL", 0, False, "False", _
             "", "", "فيها حذف", ""
    AddIndex tdf, "PrimaryKey", "ScreenName", True, True, False
    EndTable tdf, "الشاشات: كل شاشة في البرنامج، وما ينطبق عليها من إضافة وتعديل وحذف، وصلاحية الدور التي تفتحها.", "", ""
End Sub

Private Sub CreateTable_UserScreens()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "UserScreens") Then Exit Sub
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "المستخدم", ""
    AddField tdf, "ScreenName", "TEXT", 64, True, "", _
             "", "", "الشاشة", ""
    AddField tdf, "CanOpen", "BOOL", 0, False, "False", _
             "", "", "فتح", ""
    AddField tdf, "CanAdd", "BOOL", 0, False, "False", _
             "", "", "إضافة", ""
    AddField tdf, "CanEdit", "BOOL", 0, False, "False", _
             "", "", "تعديل", ""
    AddField tdf, "CanDelete", "BOOL", 0, False, "False", _
             "", "", "حذف", ""
    AddIndex tdf, "PrimaryKey", "EmployeeID,ScreenName", True, True, False
    EndTable tdf, "صلاحيات الشاشات للمستخدم: للمستخدم الذي فُعّلت له «صلاحيات شاشات خاصة»: الشاشات التي يفتحها، والإضافة والتعديل والحذف في كل شاشة.", "", ""
End Sub

Private Sub CreateTable_Activations()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Activations") Then Exit Sub
    AddField tdf, "ActivationID", "AUTO", 0, False, "", _
             "", "", "رقم التفعيل", ""
    AddField tdf, "MachineID", "TEXT", 24, True, "", _
             "", "", "رقم الجهاز", "بصمة لوحة الأم والمعالج وقرص النظام (modActivation.MachineID)"
    AddField tdf, "ActivationCode", "TEXT", 30, True, "", _
             "", "", "كود التفعيل", ""
    AddField tdf, "ComputerName", "TEXT", 64, False, "", _
             "", "", "اسم الجهاز", ""
    AddField tdf, "ActivatedAt", "DATETIME", 0, False, "Now()", _
             "", "", "تاريخ التفعيل", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "فعّله", ""
    AddIndex tdf, "PrimaryKey", "ActivationID", True, True, False
    AddIndex tdf, "UX_MachineID", "MachineID", False, True, False
    EndTable tdf, "تفعيل البرنامج: الأجهزة المفعّل عليها البرنامج: رقم الجهاز وكود التفعيل الصادر من المبرمج.", "", ""
End Sub

Private Sub CreateTable_Categories()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Categories") Then Exit Sub
    AddField tdf, "CategoryID", "AUTO", 0, False, "", _
             "", "", "رقم التصنيف", ""
    AddField tdf, "CategoryName", "TEXT", 100, True, "", _
             "", "", "اسم التصنيف", ""
    AddField tdf, "CategoryNameEn", "TEXT", 100, False, "", _
             "", "", "الاسم بالإنجليزية", "يظهر في الواجهة الإنجليزية"
    AddField tdf, "Description", "TEXT", 255, False, "", _
             "", "", "الوصف", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddField tdf, "ImagePath", "TEXT", 255, False, "", _
             "", "", "صورة التصنيف", ""
    AddField tdf, "TileColor", "TEXT", 10, True, """BLUE""", _
             "In (""BLUE"",""GREEN"",""ORANGE"",""PURPLE"",""RED"",""INDIGO"",""TEAL"",""PINK"",""BROWN"",""GREY"")", "اختر اللون من القائمة", "لون الزر", ""
    AddField tdf, "SortOrder", "INT", 0, True, "0", _
             "", "", "ترتيب العرض", ""
    AddField tdf, "IsAddOn", "BOOL", 0, False, "False", _
             "", "", "فئة إضافات", ""
    AddIndex tdf, "PrimaryKey", "CategoryID", True, True, False
    AddIndex tdf, "UX_CategoryName", "CategoryName", False, True, False
    EndTable tdf, "التصنيفات: تصنيفات المنتجات (إلكترونيات، مواد غذائية، ...).", "", ""
End Sub

Private Sub CreateTable_Units()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Units") Then Exit Sub
    AddField tdf, "UnitID", "AUTO", 0, False, "", _
             "", "", "رقم الوحدة", ""
    AddField tdf, "UnitName", "TEXT", 30, True, "", _
             "", "", "اسم الوحدة", ""
    AddField tdf, "UnitNameEn", "TEXT", 30, False, "", _
             "", "", "الاسم بالإنجليزية", "يظهر في الواجهة الإنجليزية"
    AddField tdf, "ZatcaUnitCode", "TEXT", 10, False, "", _
             "", "", "رمز الوحدة (UN/ECE)", ""
    AddField tdf, "EtaUnitCode", "TEXT", 10, False, "", _
             "", "", "رمز الوحدة لدى مصلحة الضرائب المصرية", "فارغ = EA (docs/48)"
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddIndex tdf, "PrimaryKey", "UnitID", True, True, False
    AddIndex tdf, "UX_UnitName", "UnitName", False, True, False
    EndTable tdf, "وحدات القياس: وحدات البيع (حبة، كرتون، كيلو، ...) مع رمزها في فاتورة الهيئة.", "", ""
End Sub

Private Sub CreateTable_PaymentMethods()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PaymentMethods") Then Exit Sub
    AddField tdf, "PaymentMethodID", "LONG", 0, True, "", _
             "", "", "رقم الطريقة", ""
    AddField tdf, "MethodName", "TEXT", 50, True, "", _
             "", "", "طريقة الدفع", ""
    AddField tdf, "MethodNameEn", "TEXT", 50, False, "", _
             "", "", "الاسم بالإنجليزية", "يظهر في الواجهة الإنجليزية"
    AddField tdf, "ZatcaCode", "TEXT", 5, False, "", _
             "", "", "رمز الهيئة", ""
    AddField tdf, "SortOrder", "INT", 0, True, "0", _
             "", "", "الترتيب", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddIndex tdf, "PrimaryKey", "PaymentMethodID", True, True, False
    AddIndex tdf, "UX_MethodName", "MethodName", False, True, False
    EndTable tdf, "طرق الدفع: طرق دفع المبالغ المسددة مع رمزها في فاتورة الهيئة (UNTDID 4461).", "", ""
End Sub

Private Sub CreateTable_Currencies()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Currencies") Then Exit Sub
    AddField tdf, "CurrencyCode", "TEXT", 3, True, "", _
             "Len([CurrencyCode])=3", "رمز العملة 3 أحرف (ISO 4217) مثل USD", "رمز العملة", ""
    AddField tdf, "CurrencyName", "TEXT", 50, True, "", _
             "", "", "اسم العملة", ""
    AddField tdf, "CurrencyNameEn", "TEXT", 50, False, "", _
             "", "", "اسم العملة بالإنجليزية", ""
    AddField tdf, "Symbol", "TEXT", 10, False, "", _
             "", "", "الرمز المختصر", ""
    AddField tdf, "DecimalPlaces", "BYTE", 0, True, "2", _
             "Between 0 And 3", "من 0 إلى 3 خانات", "عدد الخانات العشرية", ""
    AddField tdf, "SortOrder", "INT", 0, True, "0", _
             "", "", "الترتيب", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddIndex tdf, "PrimaryKey", "CurrencyCode", True, True, False
    AddIndex tdf, "UX_CurrencyName", "CurrencyName", False, True, False
    EndTable tdf, "العملات: عملات التعامل. عملة البرنامج هي Settings.CurrencyCode (الريال)، وكل المبالغ تُحفظ بها؛ المستند بعملة أخرى يحفظ عملته ومعامله ومبلغه بها.", "", ""
End Sub

Private Sub CreateTable_CurrencyRates()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "CurrencyRates") Then Exit Sub
    AddField tdf, "CurrencyRateID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "CurrencyCode", "TEXT", 3, True, "", _
             "", "", "العملة", ""
    AddField tdf, "RateDate", "DATE", 0, True, "Date()", _
             "", "", "التاريخ", ""
    AddField tdf, "Rate", "RATE", 0, True, "1", _
             ">0", "المعامل يجب أن يكون أكبر من صفر", "المعامل", ""
    AddField tdf, "Notes", "TEXT", 100, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "CurrencyRateID", True, True, False
    AddIndex tdf, "UX_CurrencyCode_RateDate", "CurrencyCode,RateDate", False, True, False
    EndTable tdf, "أسعار العملات: معامل كل عملة في تاريخ: قيمة وحدة واحدة منها بعملة البرنامج. المستند يأخذ آخر سعر في تاريخه أو قبله.", "", ""
End Sub

Private Sub CreateTable_CashBoxes()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "CashBoxes") Then Exit Sub
    AddField tdf, "CashBoxID", "AUTO", 0, False, "", _
             "", "", "رقم الصندوق", ""
    AddField tdf, "BoxName", "TEXT", 50, True, "", _
             "", "", "اسم الصندوق", ""
    AddField tdf, "BoxNameEn", "TEXT", 50, False, "", _
             "", "", "الاسم بالإنجليزية", "يظهر في الواجهة الإنجليزية"
    AddField tdf, "BoxType", "TEXT", 10, True, """CASHIER""", _
             "In (""MAIN"",""CASHIER"",""CUSTODY"")", "MAIN = خزينة رئيسية، CASHIER = صندوق كاشير، CUSTODY = عهدة مندوب", "النوع", ""
    AddField tdf, "OpeningBalance", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الرصيد الافتتاحي", ""
    AddField tdf, "OpeningDate", "DATE", 0, True, "Date()", _
             "", "", "تاريخ الرصيد الافتتاحي", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddField tdf, "SalesRepID", "LONG", 0, False, "", _
             "", "", "المندوب صاحب العهدة", "لصندوق عهدة المندوب"
    AddField tdf, "ConfirmReceipt", "BOOL", 0, False, "False", _
             "", "", "التحويل إليه يحتاج تأكيد الاستلام", ""
    AddIndex tdf, "PrimaryKey", "CashBoxID", True, True, False
    AddIndex tdf, "UX_BoxName", "BoxName", False, True, False
    EndTable tdf, "الخزينة والصناديق: الخزينة الرئيسية وصناديق الكاشير. الرصيد لا يُخزَّن: يُحسب من الحركات (qryCashMovements).", "", ""
End Sub

Private Sub CreateTable_CashBoxUsers()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "CashBoxUsers") Then Exit Sub
    AddField tdf, "CashBoxUserID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "CashBoxID", "LONG", 0, True, "", _
             "", "", "الصندوق", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "المستخدم", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "CashBoxUserID", True, True, False
    AddIndex tdf, "UX_CashBoxID_EmployeeID", "CashBoxID,EmployeeID", False, True, False
    EndTable tdf, "أمناء الصناديق: المستخدمون المسؤولون عن كل صندوق: يصرفون منه ويحوّلون ويصفّونه ويستلمون التحويلات إليه. صندوق بلا أمناء يصرف منه كل من له صلاحية الخزينة.", "", ""
End Sub

Private Sub CreateTable_Warehouses()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Warehouses") Then Exit Sub
    AddField tdf, "WarehouseID", "AUTO", 0, False, "", _
             "", "", "رقم المخزن", ""
    AddField tdf, "WarehouseCode", "TEXT", 20, False, "", _
             "", "", "كود المخزن", ""
    AddField tdf, "WarehouseName", "TEXT", 50, True, "", _
             "", "", "اسم المخزن", ""
    AddField tdf, "WarehouseNameEn", "TEXT", 50, False, "", _
             "", "", "الاسم بالإنجليزية", "يظهر في الواجهة الإنجليزية"
    AddField tdf, "WarehouseType", "TEXT", 10, True, """MAIN""", _
             "In (""MAIN"",""BRANCH"",""VAN"",""WIP"")", "MAIN = رئيسي، BRANCH = فرع، VAN = سيارة مندوب، WIP = تحت التشغيل", "النوع", ""
    AddField tdf, "KeeperID", "LONG", 0, False, "", _
             "", "", "أمين المخزن", ""
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "مركز التكلفة", ""
    AddField tdf, "SalesRepID", "LONG", 0, False, "", _
             "", "", "المندوب (سيارة)", ""
    AddField tdf, "ConfirmReceipt", "BOOL", 0, False, "False", _
             "", "", "التحويل إليه يحتاج تأكيد الاستلام", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "WarehouseID", True, True, False
    AddIndex tdf, "UX_WarehouseName", "WarehouseName", False, True, False
    EndTable tdf, "المخازن: المخزن الرئيسي والفروع وسيارات المندوبين وتحت التشغيل. رصيد الصنف في المخزن = مجموع حركاته فيه (InventoryTransactions.WarehouseID)؛ والتكلفة متوسط واحد للصنف في كل المخازن (docs/57). حساب مخزون المخزن الرئيسي 1400، وغيره 140000 + رقمه (docs/58).", "", ""
End Sub

Private Sub CreateTable_Suppliers()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Suppliers") Then Exit Sub
    AddField tdf, "SupplierID", "AUTO", 0, False, "", _
             "", "", "رقم المورد", ""
    AddField tdf, "SupplierName", "TEXT", 150, True, "", _
             "", "", "اسم المورد", ""
    AddField tdf, "SupplierNameEn", "TEXT", 150, False, "", _
             "", "", "الاسم بالإنجليزية", "يظهر في الواجهة الإنجليزية"
    AddField tdf, "ContactPerson", "TEXT", 100, False, "", _
             "", "", "الشخص المسؤول", ""
    AddField tdf, "Mobile", "TEXT", 20, False, "", _
             "", "", "الجوال", ""
    AddField tdf, "Phone", "TEXT", 20, False, "", _
             "", "", "الهاتف", ""
    AddField tdf, "Email", "TEXT", 100, False, "", _
             "", "", "البريد الإلكتروني", ""
    AddField tdf, "VATNumber", "TEXT", 15, False, "", _
             "Is Null Or Like ""3#############3"" Or Like ""#########""", "الرقم الضريبي: 15 رقمًا يبدأ وينتهي بالرقم 3 (السعودية)، أو 9 أرقام (مصر)", "الرقم الضريبي", ""
    AddField tdf, "CRNumber", "TEXT", 20, False, "", _
             "", "", "السجل التجاري", ""
    AddField tdf, "Address", "TEXT", 255, False, "", _
             "", "", "العنوان", ""
    AddField tdf, "City", "TEXT", 50, False, "", _
             "", "", "المدينة", ""
    AddField tdf, "OpeningBalance", "MONEY", 0, True, "0", _
             "", "", "الرصيد الافتتاحي", "موجب = المحل مدين للمورد"
    AddField tdf, "CurrentBalance", "MONEY", 0, True, "0", _
             "", "", "الرصيد الحالي", "قيمة مساعدة؛ المرجع هو SupplierBalanceQuery"
    AddField tdf, "PaymentTermsDays", "INT", 0, False, "30", _
             ">=0", "عدد الأيام لا يكون سالبًا", "مدة السداد (يوم)", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddField tdf, "Notes", "MEMO", 0, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddField tdf, "CurrencyCode", "TEXT", 3, False, """SAR""", _
             "", "", "عملة التعامل", "تُقترح في فواتيره وسنداته"
    AddIndex tdf, "PrimaryKey", "SupplierID", True, True, False
    AddIndex tdf, "IX_SupplierName", "SupplierName", False, False, False
    AddIndex tdf, "IX_Mobile", "Mobile", False, False, False
    EndTable tdf, "الموردون: بيانات الموردين. الرصيد الحالي قيمة مساعدة تُحدَّث بالكود ويمكن إعادة احتسابها من الحركات.", "", ""
End Sub

Private Sub CreateTable_PriceLists()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PriceLists") Then Exit Sub
    AddField tdf, "PriceListID", "AUTO", 0, False, "", _
             "", "", "رقم القائمة", ""
    AddField tdf, "ListName", "TEXT", 100, True, "", _
             "", "", "اسم القائمة", ""
    AddField tdf, "ListNameEn", "TEXT", 100, False, "", _
             "", "", "الاسم بالإنجليزية", "يظهر في الواجهة الإنجليزية"
    AddField tdf, "DiscountPercent", "RATE", 0, True, "0", _
             ">=0 And <1", "النسبة يجب أن تكون بين 0% و 100%", "خصم الأصناف غير المسعّرة فيها", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "PriceListID", True, True, False
    AddIndex tdf, "UX_ListName", "ListName", False, True, False
    EndTable tdf, "قوائم الأسعار: قوائم أسعار البيع (docs/73): تجزئة / جملة / موزع. تُسند للعميل (Customers.PriceListID)؛ أسعار أصنافها في PriceListItems، والصنف الذي ليس فيها يُباع بسعره المعتاد ناقص نسبة خصم القائمة.", "", ""
End Sub

Private Sub CreateTable_Customers()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Customers") Then Exit Sub
    AddField tdf, "CustomerID", "AUTO", 0, False, "", _
             "", "", "رقم العميل", ""
    AddField tdf, "CustomerName", "TEXT", 150, True, "", _
             "", "", "اسم العميل", ""
    AddField tdf, "CustomerNameEn", "TEXT", 150, False, "", _
             "", "", "الاسم بالإنجليزية", "يظهر في الواجهة الإنجليزية"
    AddField tdf, "Mobile", "TEXT", 20, False, "", _
             "", "", "الجوال", ""
    AddField tdf, "Phone", "TEXT", 20, False, "", _
             "", "", "الهاتف", ""
    AddField tdf, "Email", "TEXT", 100, False, "", _
             "", "", "البريد الإلكتروني", ""
    AddField tdf, "VATNumber", "TEXT", 15, False, "", _
             "Is Null Or Like ""3#############3"" Or Like ""#########""", "الرقم الضريبي: 15 رقمًا يبدأ وينتهي بالرقم 3 (السعودية)، أو 9 أرقام (مصر)", "الرقم الضريبي", "إذا وُجد تصدر للعميل فاتورة ضريبية B2B"
    AddField tdf, "CRNumber", "TEXT", 20, False, "", _
             "", "", "السجل التجاري", ""
    AddField tdf, "BuildingNo", "TEXT", 10, False, "", _
             "", "", "رقم المبنى", ""
    AddField tdf, "StreetName", "TEXT", 100, False, "", _
             "", "", "الشارع", ""
    AddField tdf, "District", "TEXT", 100, False, "", _
             "", "", "الحي", ""
    AddField tdf, "City", "TEXT", 50, False, "", _
             "", "", "المدينة", ""
    AddField tdf, "PostalCode", "TEXT", 10, False, "", _
             "", "", "الرمز البريدي", ""
    AddField tdf, "Address", "TEXT", 255, False, "", _
             "", "", "العنوان", ""
    AddField tdf, "NationalID", "TEXT", 20, False, "", _
             "", "", "رقم الهوية / الرقم القومي", "مصر: للإيصال 150 ألف جنيه أو أكثر (docs/48)"
    AddField tdf, "OpeningBalance", "MONEY", 0, True, "0", _
             "", "", "الرصيد الافتتاحي", "موجب = العميل مدين للمحل"
    AddField tdf, "CurrentBalance", "MONEY", 0, True, "0", _
             "", "", "الرصيد الحالي", "قيمة مساعدة؛ المرجع هو CustomerBalanceQuery"
    AddField tdf, "AllowCredit", "BOOL", 0, False, "True", _
             "", "", "يسمح بالبيع الآجل", ""
    AddField tdf, "CreditLimit", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "حد الائتمان", "0 = بدون حد"
    AddField tdf, "PaymentTermsDays", "INT", 0, False, "30", _
             ">=0", "عدد الأيام لا يكون سالبًا", "مدة السداد (يوم)", ""
    AddField tdf, "IsSystem", "BOOL", 0, False, "False", _
             "", "", "سجل نظام", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddField tdf, "Notes", "MEMO", 0, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddField tdf, "SalesRepID", "LONG", 0, False, "", _
             "", "", "المندوب", "المندوب المسؤول عن العميل: تُنسب له فواتيره وتحصيلاته"
    AddField tdf, "PriceListID", "LONG", 0, False, "", _
             "", "", "قائمة الأسعار", "فارغ = سعر البيع المعتاد (docs/73)؛ القائمة هي فئة العميل: تجزئة / جملة / موزع"
    AddIndex tdf, "PrimaryKey", "CustomerID", True, True, False
    AddIndex tdf, "IX_CustomerName", "CustomerName", False, False, False
    AddIndex tdf, "IX_Mobile", "Mobile", False, False, False
    EndTable tdf, "العملاء: بيانات العملاء. السجل رقم 1 هو ""عميل نقدي"" الافتراضي ولا يُحذف.", "", ""
End Sub

Private Sub CreateTable_Products()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Products") Then Exit Sub
    AddField tdf, "ProductID", "AUTO", 0, False, "", _
             "", "", "رقم المنتج", ""
    AddField tdf, "ProductCode", "TEXT", 30, True, "", _
             "", "", "كود المنتج", ""
    AddField tdf, "Barcode", "TEXT", 50, False, "", _
             "", "", "الباركود", ""
    AddField tdf, "ProductName", "TEXT", 150, True, "", _
             "", "", "اسم المنتج", ""
    AddField tdf, "ProductNameEn", "TEXT", 150, False, "", _
             "", "", "الاسم بالإنجليزية", ""
    AddField tdf, "CategoryID", "LONG", 0, True, "1", _
             "", "", "التصنيف", ""
    AddField tdf, "UnitID", "LONG", 0, True, "1", _
             "", "", "الوحدة", ""
    AddField tdf, "PurchasePrice", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "آخر سعر شراء", "بدون ضريبة"
    AddField tdf, "AverageCost", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "متوسط التكلفة", "المتوسط المرجّح، يُحدَّث مع كل شراء"
    AddField tdf, "SellingPrice", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "سعر البيع", "شامل الضريبة إذا كان الإعداد PricesIncludeVAT مفعّلًا"
    AddField tdf, "VATCategory", "TEXT", 1, True, """S""", _
             "In (""S"",""Z"",""E"")", "S = خاضع 15%، Z = نسبة صفرية، E = معفى", "الفئة الضريبية", ""
    AddField tdf, "CurrentQuantity", "QTY", 0, True, "0", _
             "", "", "الكمية الحالية", ""
    AddField tdf, "MinimumQuantity", "QTY", 0, True, "0", _
             ">=0", "الحد الأدنى لا يمكن أن يكون سالبًا", "حد إعادة الطلب", ""
    AddField tdf, "SupplierID", "LONG", 0, False, "", _
             "", "", "المورد الافتراضي", ""
    AddField tdf, "ProductLocation", "TEXT", 50, False, "", _
             "", "", "مكان المنتج", ""
    AddField tdf, "Notes", "MEMO", 0, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddField tdf, "UpdatedAt", "DATETIME", 0, False, "", _
             "", "", "آخر تعديل", ""
    AddField tdf, "ImagePath", "TEXT", 255, False, "", _
             "", "", "صورة المنتج", "لشاشات اللمس؛ مسار كامل أو اسم ملف في مجلد الصور"
    AddField tdf, "TrackStock", "BOOL", 0, False, "True", _
             "", "", "يتابع المخزون", ""
    AddField tdf, "HasSerial", "BOOL", 0, False, "False", _
             "", "", "يُتتبع بالرقم التسلسلي", ""
    AddField tdf, "WarrantyMonths", "INT", 0, False, "0", _
             ">=0", "مدة الضمان لا تكون سالبة", "مدة الضمان (شهور)", ""
    AddField tdf, "SizePriceM", "MONEY", 0, False, "", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "سعر الحجم الوسط", ""
    AddField tdf, "SizePriceL", "MONEY", 0, False, "", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "سعر الحجم الكبير", ""
    AddField tdf, "EtaItemType", "TEXT", 3, False, "", _
             "", "", "مصر: نوع كود الصنف", "EGS (كود داخلي مسجّل) أو GS1؛ فارغ = EGS (docs/48)"
    AddField tdf, "EtaItemCode", "TEXT", 100, False, "", _
             "", "", "مصر: كود الصنف لدى المصلحة", "مثل EG-123456789-1001، مسجّل في بوابة المصلحة"
    AddField tdf, "ReorderQuantity", "QTY", 0, True, "0", _
             ">=0", "الكمية لا تكون سالبة", "كمية إعادة الطلب", "docs/74: ما يُقترح شراؤه حين يصل الرصيد لحد إعادة الطلب؛ 0 = ما يرفع الرصيد لضعف الحد"
    AddField tdf, "HasVariants", "BOOL", 0, False, "False", _
             "", "", "له مقاسات وألوان", ""
    AddField tdf, "ParentProductID", "LONG", 0, False, "", _
             "", "", "الموديل", "بدون علاقة: الصنف الأب لمقاس أو لون (docs/120)"
    AddField tdf, "VariantSize", "TEXT", 20, False, "", _
             "", "", "المقاس", ""
    AddField tdf, "VariantColor", "TEXT", 30, False, "", _
             "", "", "اللون", ""
    AddField tdf, "HasExpiry", "BOOL", 0, False, "False", _
             "", "", "يُتتبع بالتشغيلة وتاريخ الانتهاء", ""
    AddField tdf, "ExpiryAlertDays", "INT", 0, False, "30", _
             ">=0", "أيام التنبيه لا تكون سالبة", "التنبيه قبل الانتهاء (أيام)", ""
    AddIndex tdf, "PrimaryKey", "ProductID", True, True, False
    AddIndex tdf, "UX_ProductCode", "ProductCode", False, True, False
    AddIndex tdf, "UX_Barcode", "Barcode", False, True, True
    AddIndex tdf, "IX_ProductName", "ProductName", False, False, False
    AddIndex tdf, "IX_ParentProductID", "ParentProductID", False, False, False
    EndTable tdf, "المنتجات: الأصناف وأسعارها. CurrentQuantity قيمة مساعدة؛ المرجع هو مجموع InventoryTransactions.", "", ""
End Sub

Private Sub CreateTable_ProductUnits()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "ProductUnits") Then Exit Sub
    AddField tdf, "ProductUnitID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "الصنف", ""
    AddField tdf, "UnitID", "LONG", 0, True, "", _
             "", "", "الوحدة", ""
    AddField tdf, "UnitFactor", "QTY", 0, True, "", _
             ">0 And <>1", "عدد الوحدات الصغرى يجب أن يكون أكبر من صفر وغير 1", "عدد الوحدات الصغرى فيها", ""
    AddField tdf, "Barcode", "TEXT", 50, False, "", _
             "", "", "باركود الوحدة", ""
    AddField tdf, "SellingPrice", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "سعر بيع الوحدة", "0 = سعر بيع الصنف × العدد"
    AddField tdf, "PurchasePrice", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "سعر شراء الوحدة", "بدون ضريبة؛ 0 = آخر سعر شراء للصنف × العدد"
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "ProductUnitID", True, True, False
    AddIndex tdf, "UX_ProductID_UnitID", "ProductID,UnitID", False, True, False
    AddIndex tdf, "UX_Barcode", "Barcode", False, True, True
    EndTable tdf, "وحدات الأصناف: الوحدات الأكبر للصنف (docs/72): كرتونة أو علبة = عدد من وحدته الصغرى (Products.UnitID)، ولها باركودها وسعرها. المخزون والتكلفة بالوحدة الصغرى دائمًا؛ سطر البيع أو الشراء بأي وحدة يحفظ كميتها وسعرها ومعاملها.", "", ""
End Sub

Private Sub CreateTable_PriceListItems()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PriceListItems") Then Exit Sub
    AddField tdf, "PriceListItemID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "PriceListID", "LONG", 0, True, "", _
             "", "", "قائمة الأسعار", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "الصنف", ""
    AddField tdf, "UnitID", "LONG", 0, False, "", _
             "", "", "الوحدة", "فارغ = الوحدة الصغرى للصنف"
    AddField tdf, "UnitPrice", "MONEY", 0, True, "0", _
             ">0", "السعر يجب أن يكون أكبر من صفر", "السعر في القائمة", ""
    AddField tdf, "ValidFrom", "DATE", 0, False, "", _
             "", "", "ساري من", ""
    AddField tdf, "ValidTo", "DATE", 0, False, "", _
             "", "", "ساري حتى", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "PriceListItemID", True, True, False
    AddIndex tdf, "IX_PriceListID_ProductID", "PriceListID,ProductID", False, False, False
    AddIndex tdf, "IX_ProductID", "ProductID", False, False, False
    EndTable tdf, "أسعار قوائم الأسعار: سعر الصنف في قائمة أسعار (docs/73) لوحدة منه (فارغ = الوحدة الصغرى)، شامل الضريبة كسعر الصنف، ساريًا من تاريخ إلى تاريخ (فارغ = بلا حد). بين الأسعار السارية في يوم يُؤخذ الذي بدأ آخرًا.", "", ""
End Sub

Private Sub CreateTable_Promotions()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Promotions") Then Exit Sub
    AddField tdf, "PromotionID", "AUTO", 0, False, "", _
             "", "", "رقم العرض", ""
    AddField tdf, "PromoName", "TEXT", 100, True, "", _
             "", "", "اسم العرض", ""
    AddField tdf, "PromoType", "TEXT", 10, True, """PERCENT""", _
             "In (""PERCENT"",""BUY_GET"")", "نوع العرض: نسبة خصم، أو اشترِ واحصل", "نوع العرض", ""
    AddField tdf, "ProductID", "LONG", 0, False, "", _
             "", "", "الصنف", "نسبة الخصم: فارغ مع فراغ التصنيف = كل الأصناف؛ اشترِ واحصل: الصنف الذي يُشترى"
    AddField tdf, "CategoryID", "LONG", 0, False, "", _
             "", "", "التصنيف", "نسبة الخصم فقط"
    AddField tdf, "DiscountPercent", "RATE", 0, True, "0", _
             ">=0 And <1", "النسبة يجب أن تكون بين 0% و 100%", "نسبة الخصم", ""
    AddField tdf, "MinQty", "QTY", 0, True, "0", _
             ">=0", "الكمية لا تكون سالبة", "أقل كمية في السطر", "نسبة الخصم: بالوحدة الصغرى؛ 0 = أي كمية"
    AddField tdf, "BuyQty", "QTY", 0, True, "0", _
             ">=0", "الكمية لا تكون سالبة", "كمية الشراء", "بالوحدة الصغرى"
    AddField tdf, "GetProductID", "LONG", 0, False, "", _
             "", "", "صنف الهدية", "فارغ = الصنف نفسه"
    AddField tdf, "GetQty", "QTY", 0, True, "0", _
             ">=0", "الكمية لا تكون سالبة", "كمية الهدية", "بالوحدة الصغرى"
    AddField tdf, "GetPercent", "RATE", 0, True, "1", _
             ">0 And <=1", "خصم الهدية بين 0% و100% (100% = مجانًا)", "خصم الهدية", ""
    AddField tdf, "ValidFrom", "DATE", 0, False, "", _
             "", "", "ساري من", ""
    AddField tdf, "ValidTo", "DATE", 0, False, "", _
             "", "", "ساري حتى", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "PromotionID", True, True, False
    AddIndex tdf, "UX_PromoName", "PromoName", False, True, False
    EndTable tdf, "العروض والخصومات: عروض البيع (docs/114): PERCENT = نسبة خصم على صنف أو تصنيف أو كل الأصناف، BUY_GET = اشترِ كمية من صنف واحصل على كمية من صنف (أو منه) بخصم (100% = مجانًا). يُطبّق في نقطة البيع العرض الساري يوم البيع، ولكل سطر عرض واحد: الأكبر خصمًا. خصم العرض لا يُحسب من حد خصم المستخدم.", "", ""
End Sub

Private Sub CreateTable_Coupons()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Coupons") Then Exit Sub
    AddField tdf, "CouponID", "AUTO", 0, False, "", _
             "", "", "رقم الكوبون", ""
    AddField tdf, "CouponCode", "TEXT", 30, True, "", _
             "", "", "كود الكوبون", ""
    AddField tdf, "CouponName", "TEXT", 100, False, "", _
             "", "", "وصف الكوبون", ""
    AddField tdf, "DiscountPercent", "RATE", 0, True, "0", _
             ">=0 And <1", "النسبة يجب أن تكون بين 0% و 100%", "نسبة الخصم", ""
    AddField tdf, "DiscountAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "مبلغ الخصم", ""
    AddField tdf, "MinInvoice", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "أقل قيمة للفاتورة", ""
    AddField tdf, "MaxUses", "LONG", 0, False, "0", _
             ">=0", "عدد المرات لا يكون سالبًا", "عدد مرات الاستعمال", ""
    AddField tdf, "ValidFrom", "DATE", 0, False, "", _
             "", "", "ساري من", ""
    AddField tdf, "ValidTo", "DATE", 0, False, "", _
             "", "", "ساري حتى", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "CouponID", True, True, False
    AddIndex tdf, "UX_CouponCode", "CouponCode", False, True, False
    EndTable tdf, "الكوبونات: كوبونات الخصم (docs/114): كود يكتبه الكاشير فيُخصم من الفاتورة نسبة منها أو مبلغ، بعد خصومات الأسطر والعروض، بحد أدنى للفاتورة وعدد مرات استعمال (0 = بلا حد) وفترة سريان. خصم الكوبون لا يُحسب من حد خصم المستخدم.", "", ""
End Sub

Private Sub CreateTable_SalesInvoices()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SalesInvoices") Then Exit Sub
    AddField tdf, "SalesInvoiceID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "InvoiceNumber", "TEXT", 20, True, "", _
             "", "", "رقم الفاتورة", ""
    AddField tdf, "InvoiceDate", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ ووقت الفاتورة", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "1", _
             "", "", "العميل", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الكاشير", ""
    AddField tdf, "PaymentType", "TEXT", 10, True, """CASH""", _
             "In (""CASH"",""CREDIT"")", "CASH = نقدي، CREDIT = آجل", "نوع البيع", ""
    AddField tdf, "PaymentMethodID", "LONG", 0, False, "", _
             "", "", "طريقة الدفع", ""
    AddField tdf, "SubTotal", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المجموع قبل الخصم", "مجموع (الكمية × سعر الوحدة) بدون ضريبة"
    AddField tdf, "Discount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الخصم", "مجموع خصومات الأسطر (خصم الفاتورة يوزَّع على الأسطر)"
    AddField tdf, "TaxableAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الخاضع للضريبة", "SubTotal - Discount"
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "ضريبة القيمة المضافة", "مجموع ضريبة الأسطر"
    AddField tdf, "TotalAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الإجمالي شامل الضريبة", "TaxableAmount + Tax"
    AddField tdf, "PaidAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المدفوع", "المبلغ المحتسب من الفاتورة (لا يتجاوز الإجمالي)"
    AddField tdf, "RemainingAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المتبقي", "يُضاف إلى رصيد العميل في البيع الآجل"
    AddField tdf, "AmountTendered", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المبلغ المستلم", "ما سلّمه العميل نقدًا"
    AddField tdf, "ChangeDue", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الباقي للعميل", ""
    AddField tdf, "DueDate", "DATE", 0, False, "", _
             "", "", "تاريخ الاستحقاق", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "InvoiceSubType", "TEXT", 10, True, """SIMPLIFIED""", _
             "In (""SIMPLIFIED"",""STANDARD"")", "SIMPLIFIED = فاتورة مبسطة، STANDARD = فاتورة ضريبية", "نوع الفاتورة الضريبية", "مبسطة للأفراد B2C، ضريبية للمنشآت B2B (للعميل رقم ضريبي)"
    AddField tdf, "InvoiceTypeCode", "TEXT", 3, True, """388""", _
             "In (""388"",""381"",""383"")", "388 فاتورة، 381 إشعار دائن، 383 إشعار مدين", "رمز نوع المستند", ""
    AddField tdf, "InvoiceUUID", "TEXT", 36, False, "", _
             "", "", "المعرّف الفريد UUID", ""
    AddField tdf, "ICV", "LONG", 0, False, "", _
             "", "", "عدّاد الفواتير ICV", "تسلسل مشترك لكل المستندات المرسلة للهيئة"
    AddField tdf, "InvoiceHash", "TEXT", 255, False, "", _
             "", "", "بصمة المستند", ""
    AddField tdf, "PreviousInvoiceHash", "TEXT", 255, False, "", _
             "", "", "بصمة المستند السابق", ""
    AddField tdf, "QRCodeData", "MEMO", 0, False, "", _
             "", "", "بيانات رمز QR", ""
    AddField tdf, "ZatcaStatus", "TEXT", 20, True, """NOT_SENT""", _
             "In (""NOT_SENT"",""PENDING"",""REPORTED"",""CLEARED"",""WARNING"",""REJECTED"",""SUBMITTED"",""VALID"",""INVALID"",""CANCELLED"")", "حالة غير معروفة", "حالة الفاتورة الإلكترونية", "السعودية: REPORTED / CLEARED، مصر: SUBMITTED / VALID / INVALID (docs/45)"
    AddField tdf, "ZatcaSubmittedAt", "DATETIME", 0, False, "", _
             "", "", "تاريخ الإرسال للهيئة", ""
    AddField tdf, "ZatcaResponse", "MEMO", 0, False, "", _
             "", "", "رد الهيئة", ""
    AddField tdf, "SignedXmlPath", "TEXT", 255, False, "", _
             "", "", "مسار ملف XML الموقّع", ""
    AddField tdf, "EInvoiceAttempts", "INT", 0, False, "0", _
             "", "", "محاولات الإرسال", ""
    AddField tdf, "EInvoiceXml", "MEMO", 0, False, "", _
             "", "", "ملف الفاتورة الإلكترونية الموقّع", ""
    AddField tdf, "EInvoiceError", "TEXT", 255, False, "", _
             "", "", "آخر خطأ في الإرسال", ""
    AddField tdf, "EtaUUID", "TEXT", 64, False, "", _
             "", "", "معرّف الإيصال الإلكتروني المصري", "SHA-256 للإيصال (docs/48)"
    AddField tdf, "EtaPreviousUUID", "TEXT", 64, False, "", _
             "", "", "معرّف الإيصال السابق للجهاز", ""
    AddField tdf, "EtaSubmissionId", "TEXT", 50, False, "", _
             "", "", "رقم الإرسال لدى المصلحة", ""
    AddField tdf, "EtaLongId", "TEXT", 100, False, "", _
             "", "", "الرقم الطويل للفاتورة الإلكترونية المصرية", "لرابط المستند ورمز QR (docs/49)"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddField tdf, "OrderType", "TEXT", 10, False, "", _
             "Is Null Or In (""DINE_IN"",""TAKEAWAY"",""DELIVERY"")", "نوع الطلب: داخلي أو سفري أو توصيل", "نوع الطلب", ""
    AddField tdf, "TableNo", "TEXT", 10, False, "", _
             "", "", "رقم الطاولة", ""
    AddField tdf, "DeliveryPhone", "TEXT", 20, False, "", _
             "", "", "جوال التوصيل", ""
    AddField tdf, "DeliveryAddress", "TEXT", 255, False, "", _
             "", "", "عنوان التوصيل", ""
    AddField tdf, "OrderName", "TEXT", 50, False, "", _
             "", "", "اسم العميل على الطلب", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "صندوق النقدية", "يُملأ عند الدفع النقدي: المبلغ المدفوع يدخل هذا الصندوق"
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "البنك", "المبلغ المحوَّل بنكيًا يُقيَّد في حساب هذا البنك"
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "مركز التكلفة", "من مركز الكاشير، وإلا المركز الافتراضي"
    AddField tdf, "SalesRepID", "LONG", 0, False, "", _
             "", "", "المندوب", "من مندوب العميل، وإلا مندوب المستخدم"
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "المخزن", ""
    AddField tdf, "ClientRef", "TEXT", 40, False, "", _
             "", "", "رقم الفاتورة في جهاز نقطة البيع", "من نقطة البيع على Windows (docs/83): يمنع تكرار الفاتورة إذا أُعيد إرسالها بعد انقطاع الاتصال"
    AddField tdf, "CouponID", "LONG", 0, False, "", _
             "", "", "الكوبون", "docs/114: الكوبون الذي خُصم من الفاتورة"
    AddIndex tdf, "PrimaryKey", "SalesInvoiceID", True, True, False
    AddIndex tdf, "UX_InvoiceNumber", "InvoiceNumber", False, True, False
    AddIndex tdf, "IX_InvoiceDate", "InvoiceDate", False, False, False
    AddIndex tdf, "UX_InvoiceUUID", "InvoiceUUID", False, True, True
    AddIndex tdf, "IX_ZatcaStatus", "ZatcaStatus", False, False, False
    AddIndex tdf, "UX_ClientRef", "ClientRef", False, True, True
    EndTable tdf, "فواتير المبيعات: رأس فاتورة البيع. لا تُحذف ولا تُعدَّل بعد الحفظ؛ التصحيح بمرتجع.", "[PaidAmount]<=[TotalAmount] And [RemainingAmount]=[TotalAmount]-[PaidAmount]", "المدفوع لا يتجاوز الإجمالي، والمتبقي = الإجمالي - المدفوع"
End Sub

Private Sub CreateTable_SalesInvoiceDetails()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SalesInvoiceDetails") Then Exit Sub
    AddField tdf, "SalesDetailID", "AUTO", 0, False, "", _
             "", "", "رقم السطر الداخلي", ""
    AddField tdf, "SalesInvoiceID", "LONG", 0, True, "", _
             "", "", "الفاتورة", ""
    AddField tdf, "LineNumber", "INT", 0, True, "", _
             "", "", "رقم السطر", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "المنتج", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             ">0", "الكمية يجب أن تكون أكبر من صفر", "الكمية", ""
    AddField tdf, "UnitPrice", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "سعر الوحدة", "بدون ضريبة"
    AddField tdf, "Discount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الخصم", "قيمة الخصم على السطر بدون ضريبة"
    AddField tdf, "NetAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الصافي قبل الضريبة", "Quantity × UnitPrice - Discount"
    AddField tdf, "VATCategory", "TEXT", 1, True, """S""", _
             "In (""S"",""Z"",""E"")", "S = خاضع 15%، Z = نسبة صفرية، E = معفى", "الفئة الضريبية", ""
    AddField tdf, "VATRate", "RATE", 0, True, "0.15", _
             ">=0 And <1", "النسبة يجب أن تكون بين 0% و 100%", "نسبة الضريبة", ""
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الضريبة", ""
    AddField tdf, "LineTotal", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الإجمالي شامل الضريبة", "NetAmount + Tax"
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "تكلفة الوحدة", "AverageCost لحظة البيع"
    AddField tdf, "LineNote", "TEXT", 100, False, "", _
             "", "", "ملاحظة السطر", "الحجم والخيارات (الكافيه)"
    AddField tdf, "UnitID", "LONG", 0, False, "", _
             "", "", "وحدة السطر", "فارغ = الوحدة الصغرى للصنف (Products.UnitID)"
    AddField tdf, "UnitFactor", "QTY", 0, True, "1", _
             ">0", "عدد الوحدات الصغرى يجب أن يكون أكبر من صفر", "عدد الوحدات الصغرى في وحدة السطر", ""
    AddField tdf, "PromotionID", "LONG", 0, False, "", _
             "", "", "العرض", "docs/114: العرض الذي خصم من السطر (خصم السطر يشمله)"
    AddIndex tdf, "PrimaryKey", "SalesDetailID", True, True, False
    AddIndex tdf, "UX_SalesInvoiceID_LineNumber", "SalesInvoiceID,LineNumber", False, True, False
    EndTable tdf, "تفاصيل فواتير المبيعات: أسطر فاتورة البيع، مع حفظ تكلفة الصنف لحظة البيع لحساب الربح بدقة.", "", ""
End Sub

Private Sub CreateTable_SalesReturns()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SalesReturns") Then Exit Sub
    AddField tdf, "SalesReturnID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "ReturnNumber", "TEXT", 20, True, "", _
             "", "", "رقم المرتجع", ""
    AddField tdf, "ReturnDate", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ المرتجع", ""
    AddField tdf, "SalesInvoiceID", "LONG", 0, True, "", _
             "", "", "الفاتورة الأصلية", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "", _
             "", "", "العميل", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", ""
    AddField tdf, "Reason", "TEXT", 255, True, "", _
             "", "", "سبب الإرجاع", "إلزامي في الإشعار الدائن حسب متطلبات الهيئة"
    AddField tdf, "RefundType", "TEXT", 10, True, """CASH""", _
             "In (""CASH"",""CREDIT"")", "CASH = رد نقدي، CREDIT = خصم من رصيد العميل", "طريقة رد المبلغ", ""
    AddField tdf, "PaymentMethodID", "LONG", 0, False, "", _
             "", "", "طريقة الرد", ""
    AddField tdf, "SubTotal", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المجموع قبل الخصم", "مجموع (الكمية × سعر الوحدة) بدون ضريبة"
    AddField tdf, "Discount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الخصم", "مجموع خصومات الأسطر (خصم الفاتورة يوزَّع على الأسطر)"
    AddField tdf, "TaxableAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الخاضع للضريبة", "SubTotal - Discount"
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "ضريبة القيمة المضافة", "مجموع ضريبة الأسطر"
    AddField tdf, "TotalAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الإجمالي شامل الضريبة", "TaxableAmount + Tax"
    AddField tdf, "RefundedAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المبلغ المردود نقدًا", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "InvoiceSubType", "TEXT", 10, True, """SIMPLIFIED""", _
             "In (""SIMPLIFIED"",""STANDARD"")", "SIMPLIFIED = فاتورة مبسطة، STANDARD = فاتورة ضريبية", "نوع الفاتورة الضريبية", "مبسطة للأفراد B2C، ضريبية للمنشآت B2B (للعميل رقم ضريبي)"
    AddField tdf, "InvoiceTypeCode", "TEXT", 3, True, """381""", _
             "In (""388"",""381"",""383"")", "388 فاتورة، 381 إشعار دائن، 383 إشعار مدين", "رمز نوع المستند", ""
    AddField tdf, "InvoiceUUID", "TEXT", 36, False, "", _
             "", "", "المعرّف الفريد UUID", ""
    AddField tdf, "ICV", "LONG", 0, False, "", _
             "", "", "عدّاد الفواتير ICV", "تسلسل مشترك لكل المستندات المرسلة للهيئة"
    AddField tdf, "InvoiceHash", "TEXT", 255, False, "", _
             "", "", "بصمة المستند", ""
    AddField tdf, "PreviousInvoiceHash", "TEXT", 255, False, "", _
             "", "", "بصمة المستند السابق", ""
    AddField tdf, "QRCodeData", "MEMO", 0, False, "", _
             "", "", "بيانات رمز QR", ""
    AddField tdf, "ZatcaStatus", "TEXT", 20, True, """NOT_SENT""", _
             "In (""NOT_SENT"",""PENDING"",""REPORTED"",""CLEARED"",""WARNING"",""REJECTED"",""SUBMITTED"",""VALID"",""INVALID"",""CANCELLED"")", "حالة غير معروفة", "حالة الفاتورة الإلكترونية", "السعودية: REPORTED / CLEARED، مصر: SUBMITTED / VALID / INVALID (docs/45)"
    AddField tdf, "ZatcaSubmittedAt", "DATETIME", 0, False, "", _
             "", "", "تاريخ الإرسال للهيئة", ""
    AddField tdf, "ZatcaResponse", "MEMO", 0, False, "", _
             "", "", "رد الهيئة", ""
    AddField tdf, "SignedXmlPath", "TEXT", 255, False, "", _
             "", "", "مسار ملف XML الموقّع", ""
    AddField tdf, "EInvoiceAttempts", "INT", 0, False, "0", _
             "", "", "محاولات الإرسال", ""
    AddField tdf, "EInvoiceXml", "MEMO", 0, False, "", _
             "", "", "ملف الفاتورة الإلكترونية الموقّع", ""
    AddField tdf, "EInvoiceError", "TEXT", 255, False, "", _
             "", "", "آخر خطأ في الإرسال", ""
    AddField tdf, "EtaUUID", "TEXT", 64, False, "", _
             "", "", "معرّف الإيصال الإلكتروني المصري", "SHA-256 للإيصال (docs/48)"
    AddField tdf, "EtaPreviousUUID", "TEXT", 64, False, "", _
             "", "", "معرّف الإيصال السابق للجهاز", ""
    AddField tdf, "EtaSubmissionId", "TEXT", 50, False, "", _
             "", "", "رقم الإرسال لدى المصلحة", ""
    AddField tdf, "EtaLongId", "TEXT", 100, False, "", _
             "", "", "الرقم الطويل للفاتورة الإلكترونية المصرية", "لرابط المستند ورمز QR (docs/49)"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "صندوق النقدية", "الرد النقدي يخرج من هذا الصندوق"
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "البنك", "المبلغ المحوَّل بنكيًا يُقيَّد في حساب هذا البنك"
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "مركز التكلفة", "مركز الفاتورة الأصلية"
    AddField tdf, "SalesRepID", "LONG", 0, False, "", _
             "", "", "المندوب", "مندوب الفاتورة الأصلية"
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "المخزن", ""
    AddField tdf, "ClientRef", "TEXT", 40, False, "", _
             "", "", "رقم المرتجع في جهاز نقطة البيع", "من نقطة البيع على Windows (docs/86): يمنع تكرار المرتجع إذا أُعيد إرساله بعد انقطاع الاتصال"
    AddIndex tdf, "PrimaryKey", "SalesReturnID", True, True, False
    AddIndex tdf, "UX_ReturnNumber", "ReturnNumber", False, True, False
    AddIndex tdf, "IX_ReturnDate", "ReturnDate", False, False, False
    AddIndex tdf, "UX_InvoiceUUID", "InvoiceUUID", False, True, True
    AddIndex tdf, "UX_ClientRef", "ClientRef", False, True, True
    EndTable tdf, "مرتجعات المبيعات: إشعار دائن مرتبط بالفاتورة الأصلية؛ يعيد الكمية للمخزون ويعكس المبلغ.", "[RefundedAmount]<=[TotalAmount]", "المبلغ المردود لا يتجاوز قيمة المرتجع"
End Sub

Private Sub CreateTable_SalesReturnDetails()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SalesReturnDetails") Then Exit Sub
    AddField tdf, "ReturnDetailID", "AUTO", 0, False, "", _
             "", "", "رقم السطر الداخلي", ""
    AddField tdf, "SalesReturnID", "LONG", 0, True, "", _
             "", "", "المرتجع", ""
    AddField tdf, "SalesDetailID", "LONG", 0, True, "", _
             "", "", "سطر الفاتورة الأصلي", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "المنتج", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             ">0", "الكمية يجب أن تكون أكبر من صفر", "الكمية المرتجعة", ""
    AddField tdf, "UnitPrice", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "سعر الوحدة", ""
    AddField tdf, "Discount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الخصم", ""
    AddField tdf, "NetAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الصافي قبل الضريبة", ""
    AddField tdf, "VATCategory", "TEXT", 1, True, """S""", _
             "In (""S"",""Z"",""E"")", "S = خاضع 15%، Z = نسبة صفرية، E = معفى", "الفئة الضريبية", ""
    AddField tdf, "VATRate", "RATE", 0, True, "0.15", _
             ">=0 And <1", "النسبة يجب أن تكون بين 0% و 100%", "نسبة الضريبة", ""
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الضريبة", ""
    AddField tdf, "LineTotal", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الإجمالي شامل الضريبة", ""
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "تكلفة الوحدة", "نفس تكلفة سطر البيع الأصلي"
    AddField tdf, "ReturnToStock", "BOOL", 0, False, "True", _
             "", "", "يعاد للمخزون", ""
    AddField tdf, "UnitID", "LONG", 0, False, "", _
             "", "", "وحدة السطر", "فارغ = الوحدة الصغرى للصنف (Products.UnitID)"
    AddField tdf, "UnitFactor", "QTY", 0, True, "1", _
             ">0", "عدد الوحدات الصغرى يجب أن يكون أكبر من صفر", "عدد الوحدات الصغرى في وحدة السطر", ""
    AddIndex tdf, "PrimaryKey", "ReturnDetailID", True, True, False
    EndTable tdf, "تفاصيل مرتجعات المبيعات: الأسطر المرتجعة، كل سطر يشير إلى سطر الفاتورة الأصلي لمنع إرجاع أكثر مما بيع.", "", ""
End Sub

Private Sub CreateTable_PurchaseInvoices()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PurchaseInvoices") Then Exit Sub
    AddField tdf, "PurchaseInvoiceID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "InvoiceNumber", "TEXT", 20, True, "", _
             "", "", "رقم الفاتورة الداخلي", ""
    AddField tdf, "SupplierInvoiceNo", "TEXT", 30, False, "", _
             "", "", "رقم فاتورة المورد", ""
    AddField tdf, "InvoiceDate", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الفاتورة", ""
    AddField tdf, "SupplierID", "LONG", 0, True, "", _
             "", "", "المورد", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", ""
    AddField tdf, "PaymentType", "TEXT", 10, True, """CASH""", _
             "In (""CASH"",""CREDIT"")", "CASH = نقدي، CREDIT = آجل", "نوع الشراء", ""
    AddField tdf, "PaymentMethodID", "LONG", 0, False, "", _
             "", "", "طريقة الدفع", ""
    AddField tdf, "SubTotal", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المجموع قبل الخصم", "مجموع (الكمية × سعر الوحدة) بدون ضريبة"
    AddField tdf, "Discount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الخصم", "مجموع خصومات الأسطر (خصم الفاتورة يوزَّع على الأسطر)"
    AddField tdf, "TaxableAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الخاضع للضريبة", "SubTotal - Discount"
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "ضريبة القيمة المضافة", "مجموع ضريبة الأسطر"
    AddField tdf, "TotalAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الإجمالي شامل الضريبة", "TaxableAmount + Tax"
    AddField tdf, "PaidAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المدفوع", ""
    AddField tdf, "RemainingAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المتبقي", "يُضاف إلى رصيد المورد"
    AddField tdf, "DueDate", "DATE", 0, False, "", _
             "", "", "تاريخ الاستحقاق", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "صندوق النقدية", "المدفوع نقدًا يخرج من هذا الصندوق"
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "البنك", "المبلغ المحوَّل بنكيًا يُقيَّد في حساب هذا البنك"
    AddField tdf, "CurrencyCode", "TEXT", 3, False, """SAR""", _
             "", "", "العملة", "فارغ = عملة البرنامج (Settings.CurrencyCode)"
    AddField tdf, "ExchangeRate", "RATE", 0, True, "1", _
             ">0", "المعامل يجب أن يكون أكبر من صفر", "معامل التحويل", "قيمة وحدة واحدة من العملة بعملة البرنامج"
    AddField tdf, "ForeignAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المبلغ بالعملة", "الإجمالي بعملة المستند (0 للمستندات القديمة)"
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "المخزن", ""
    AddIndex tdf, "PrimaryKey", "PurchaseInvoiceID", True, True, False
    AddIndex tdf, "UX_InvoiceNumber", "InvoiceNumber", False, True, False
    AddIndex tdf, "IX_InvoiceDate", "InvoiceDate", False, False, False
    AddIndex tdf, "IX_SupplierInvoiceNo", "SupplierInvoiceNo", False, False, False
    EndTable tdf, "فواتير المشتريات: رأس فاتورة الشراء من المورد.", "[PaidAmount]<=[TotalAmount] And [RemainingAmount]=[TotalAmount]-[PaidAmount]", "المدفوع لا يتجاوز الإجمالي، والمتبقي = الإجمالي - المدفوع"
End Sub

Private Sub CreateTable_PurchaseInvoiceDetails()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PurchaseInvoiceDetails") Then Exit Sub
    AddField tdf, "PurchaseDetailID", "AUTO", 0, False, "", _
             "", "", "رقم السطر الداخلي", ""
    AddField tdf, "PurchaseInvoiceID", "LONG", 0, True, "", _
             "", "", "الفاتورة", ""
    AddField tdf, "LineNumber", "INT", 0, True, "", _
             "", "", "رقم السطر", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "المنتج", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             ">0", "الكمية يجب أن تكون أكبر من صفر", "الكمية", ""
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "تكلفة الوحدة", "بدون ضريبة"
    AddField tdf, "Discount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الخصم", ""
    AddField tdf, "NetAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الصافي قبل الضريبة", ""
    AddField tdf, "VATRate", "RATE", 0, True, "0.15", _
             ">=0 And <1", "النسبة يجب أن تكون بين 0% و 100%", "نسبة الضريبة", ""
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "ضريبة المدخلات", ""
    AddField tdf, "LineTotal", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الإجمالي شامل الضريبة", ""
    AddField tdf, "UnitID", "LONG", 0, False, "", _
             "", "", "وحدة السطر", "فارغ = الوحدة الصغرى للصنف (Products.UnitID)"
    AddField tdf, "UnitFactor", "QTY", 0, True, "1", _
             ">0", "عدد الوحدات الصغرى يجب أن يكون أكبر من صفر", "عدد الوحدات الصغرى في وحدة السطر", ""
    AddIndex tdf, "PrimaryKey", "PurchaseDetailID", True, True, False
    AddIndex tdf, "UX_PurchaseInvoiceID_LineNumber", "PurchaseInvoiceID,LineNumber", False, True, False
    EndTable tdf, "تفاصيل فواتير المشتريات: أسطر فاتورة الشراء.", "", ""
End Sub

Private Sub CreateTable_PurchaseReturns()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PurchaseReturns") Then Exit Sub
    AddField tdf, "PurchaseReturnID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "ReturnNumber", "TEXT", 20, True, "", _
             "", "", "رقم المرتجع", ""
    AddField tdf, "ReturnDate", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ المرتجع", ""
    AddField tdf, "PurchaseInvoiceID", "LONG", 0, True, "", _
             "", "", "فاتورة الشراء الأصلية", ""
    AddField tdf, "SupplierID", "LONG", 0, True, "", _
             "", "", "المورد", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", ""
    AddField tdf, "Reason", "TEXT", 255, True, "", _
             "", "", "سبب الإرجاع", ""
    AddField tdf, "RefundType", "TEXT", 10, True, """CREDIT""", _
             "In (""CASH"",""CREDIT"")", "CASH = استرداد نقدي، CREDIT = خصم من رصيد المورد", "طريقة الاسترداد", ""
    AddField tdf, "PaymentMethodID", "LONG", 0, False, "", _
             "", "", "طريقة الاسترداد", ""
    AddField tdf, "SubTotal", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المجموع قبل الخصم", "مجموع (الكمية × سعر الوحدة) بدون ضريبة"
    AddField tdf, "Discount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الخصم", "مجموع خصومات الأسطر (خصم الفاتورة يوزَّع على الأسطر)"
    AddField tdf, "TaxableAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الخاضع للضريبة", "SubTotal - Discount"
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "ضريبة القيمة المضافة", "مجموع ضريبة الأسطر"
    AddField tdf, "TotalAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الإجمالي شامل الضريبة", "TaxableAmount + Tax"
    AddField tdf, "RefundedAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المبلغ المسترد نقدًا", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "صندوق النقدية", "الاسترداد النقدي يدخل هذا الصندوق"
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "البنك", "المبلغ المحوَّل بنكيًا يُقيَّد في حساب هذا البنك"
    AddField tdf, "CurrencyCode", "TEXT", 3, False, """SAR""", _
             "", "", "العملة", "فارغ = عملة البرنامج (Settings.CurrencyCode)"
    AddField tdf, "ExchangeRate", "RATE", 0, True, "1", _
             ">0", "المعامل يجب أن يكون أكبر من صفر", "معامل التحويل", "قيمة وحدة واحدة من العملة بعملة البرنامج"
    AddField tdf, "ForeignAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المبلغ بالعملة", "الإجمالي بعملة المستند (0 للمستندات القديمة)"
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "المخزن", ""
    AddIndex tdf, "PrimaryKey", "PurchaseReturnID", True, True, False
    AddIndex tdf, "UX_ReturnNumber", "ReturnNumber", False, True, False
    AddIndex tdf, "IX_ReturnDate", "ReturnDate", False, False, False
    EndTable tdf, "مرتجعات المشتريات: إرجاع بضاعة للمورد مرتبط بفاتورة الشراء الأصلية.", "[RefundedAmount]<=[TotalAmount]", "المبلغ المسترد لا يتجاوز قيمة المرتجع"
End Sub

Private Sub CreateTable_PurchaseReturnDetails()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PurchaseReturnDetails") Then Exit Sub
    AddField tdf, "PurchaseReturnDetailID", "AUTO", 0, False, "", _
             "", "", "رقم السطر الداخلي", ""
    AddField tdf, "PurchaseReturnID", "LONG", 0, True, "", _
             "", "", "المرتجع", ""
    AddField tdf, "PurchaseDetailID", "LONG", 0, True, "", _
             "", "", "سطر الفاتورة الأصلي", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "المنتج", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             ">0", "الكمية يجب أن تكون أكبر من صفر", "الكمية المرتجعة", ""
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "تكلفة الوحدة", ""
    AddField tdf, "Discount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الخصم", ""
    AddField tdf, "NetAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الصافي قبل الضريبة", ""
    AddField tdf, "VATRate", "RATE", 0, True, "0.15", _
             ">=0 And <1", "النسبة يجب أن تكون بين 0% و 100%", "نسبة الضريبة", ""
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الضريبة", ""
    AddField tdf, "LineTotal", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الإجمالي شامل الضريبة", ""
    AddField tdf, "UnitID", "LONG", 0, False, "", _
             "", "", "وحدة السطر", "فارغ = الوحدة الصغرى للصنف (Products.UnitID)"
    AddField tdf, "UnitFactor", "QTY", 0, True, "1", _
             ">0", "عدد الوحدات الصغرى يجب أن يكون أكبر من صفر", "عدد الوحدات الصغرى في وحدة السطر", ""
    AddIndex tdf, "PrimaryKey", "PurchaseReturnDetailID", True, True, False
    EndTable tdf, "تفاصيل مرتجعات المشتريات: الأسطر المرتجعة للمورد.", "", ""
End Sub

Private Sub CreateTable_CustomerPayments()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "CustomerPayments") Then Exit Sub
    AddField tdf, "PaymentID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "PaymentNumber", "TEXT", 20, True, "", _
             "", "", "رقم السند", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "", _
             "", "", "العميل", ""
    AddField tdf, "PaymentDate", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الدفعة", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "المبلغ يجب أن يكون أكبر من صفر", "المبلغ", ""
    AddField tdf, "PaymentMethodID", "LONG", 0, True, "1", _
             "", "", "طريقة الدفع", ""
    AddField tdf, "SalesInvoiceID", "LONG", 0, False, "", _
             "", "", "عن فاتورة (اختياري)", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "صندوق النقدية", "المبلغ النقدي يدخل هذا الصندوق"
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "البنك", "المبلغ المحوَّل بنكيًا يُقيَّد في حساب هذا البنك"
    AddField tdf, "CurrencyCode", "TEXT", 3, False, """SAR""", _
             "", "", "العملة", "فارغ = عملة البرنامج (Settings.CurrencyCode)"
    AddField tdf, "ExchangeRate", "RATE", 0, True, "1", _
             ">0", "المعامل يجب أن يكون أكبر من صفر", "معامل التحويل", "قيمة وحدة واحدة من العملة بعملة البرنامج"
    AddField tdf, "ForeignAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المبلغ بالعملة", "الإجمالي بعملة المستند (0 للمستندات القديمة)"
    AddField tdf, "SalesRepID", "LONG", 0, False, "", _
             "", "", "المندوب", "المحصِّل: مندوب العميل، وإلا مندوب المستخدم"
    AddField tdf, "ClientRef", "TEXT", 40, False, "", _
             "", "", "رقم السند في جهاز نقطة البيع", "من نقطة البيع على Windows (docs/86): يمنع تكرار السند إذا أُعيد إرساله بعد انقطاع الاتصال"
    AddIndex tdf, "PrimaryKey", "PaymentID", True, True, False
    AddIndex tdf, "UX_PaymentNumber", "PaymentNumber", False, True, False
    AddIndex tdf, "IX_PaymentDate", "PaymentDate", False, False, False
    AddIndex tdf, "UX_ClientRef", "ClientRef", False, True, True
    EndTable tdf, "دفعات العملاء (سندات القبض): المبالغ المستلمة من العملاء لسداد أرصدتهم الآجلة.", "", ""
End Sub

Private Sub CreateTable_SupplierPayments()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SupplierPayments") Then Exit Sub
    AddField tdf, "PaymentID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "PaymentNumber", "TEXT", 20, True, "", _
             "", "", "رقم السند", ""
    AddField tdf, "SupplierID", "LONG", 0, True, "", _
             "", "", "المورد", ""
    AddField tdf, "PaymentDate", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الدفعة", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "المبلغ يجب أن يكون أكبر من صفر", "المبلغ", ""
    AddField tdf, "PaymentMethodID", "LONG", 0, True, "1", _
             "", "", "طريقة الدفع", ""
    AddField tdf, "PurchaseInvoiceID", "LONG", 0, False, "", _
             "", "", "عن فاتورة (اختياري)", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "صندوق النقدية", "المبلغ النقدي يخرج من هذا الصندوق"
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "البنك", "المبلغ المحوَّل بنكيًا يُقيَّد في حساب هذا البنك"
    AddField tdf, "CurrencyCode", "TEXT", 3, False, """SAR""", _
             "", "", "العملة", "فارغ = عملة البرنامج (Settings.CurrencyCode)"
    AddField tdf, "ExchangeRate", "RATE", 0, True, "1", _
             ">0", "المعامل يجب أن يكون أكبر من صفر", "معامل التحويل", "قيمة وحدة واحدة من العملة بعملة البرنامج"
    AddField tdf, "ForeignAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المبلغ بالعملة", "الإجمالي بعملة المستند (0 للمستندات القديمة)"
    AddIndex tdf, "PrimaryKey", "PaymentID", True, True, False
    AddIndex tdf, "UX_PaymentNumber", "PaymentNumber", False, True, False
    AddIndex tdf, "IX_PaymentDate", "PaymentDate", False, False, False
    EndTable tdf, "دفعات الموردين (سندات الصرف): المبالغ المدفوعة للموردين لسداد أرصدتهم.", "", ""
End Sub

Private Sub CreateTable_Banks()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Banks") Then Exit Sub
    AddField tdf, "BankID", "AUTO", 0, False, "", _
             "", "", "رقم البنك", ""
    AddField tdf, "BankName", "TEXT", 100, True, "", _
             "", "", "اسم البنك / الحساب", ""
    AddField tdf, "BankNameEn", "TEXT", 100, False, "", _
             "", "", "الاسم بالإنجليزية", "يظهر في الواجهة الإنجليزية"
    AddField tdf, "AccountNo", "TEXT", 30, False, "", _
             "", "", "رقم الحساب", ""
    AddField tdf, "IBAN", "TEXT", 34, False, "", _
             "", "", "الآيبان", ""
    AddField tdf, "OpeningBalance", "MONEY", 0, True, "0", _
             "", "", "الرصيد الافتتاحي", "رصيد الحساب في البنك عند بدء استخدام البرنامج"
    AddField tdf, "OpeningDate", "DATE", 0, True, "Date()", _
             "", "", "تاريخ الرصيد الافتتاحي", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "BankID", True, True, False
    AddIndex tdf, "UX_BankName", "BankName", False, True, False
    EndTable tdf, "البنوك: كل حساب بنكي للمحل. حسابه في الدليل 120000 + رقمه تحت «الحسابات البنكية» (1210).", "", ""
End Sub

Private Sub CreateTable_BankTransactions()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "BankTransactions") Then Exit Sub
    AddField tdf, "BankTxID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "TxNumber", "TEXT", 20, True, "", _
             "", "", "رقم الحركة", ""
    AddField tdf, "TxDate", "DATE", 0, True, "Date()", _
             "", "", "التاريخ", ""
    AddField tdf, "TxType", "TEXT", 12, True, "", _
             "In (""DEPOSIT"",""WITHDRAW"",""SETTLEMENT"",""TRANSFER"",""OTHER_IN"",""OTHER_OUT"")", "إيداع، سحب، تسوية مدى، تحويل، وارد آخر، صادر آخر", "النوع", ""
    AddField tdf, "BankID", "LONG", 0, True, "", _
             "", "", "البنك", ""
    AddField tdf, "ToBankID", "LONG", 0, False, "", _
             "", "", "إلى بنك", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "الصندوق", ""
    AddField tdf, "CounterAccount", "LONG", 0, False, "", _
             "", "", "الحساب المقابل", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "المبلغ يجب أن يكون أكبر من صفر", "المبلغ", "في تسوية مدى: إجمالي التحصيلات قبل العمولة"
    AddField tdf, "FeeAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "العمولة", "تسوية مدى: عمولة البنك بدون ضريبة"
    AddField tdf, "FeeVAT", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "ضريبة العمولة", "ضريبة مدخلات على العمولة"
    AddField tdf, "Reference", "TEXT", 40, False, "", _
             "", "", "مرجع البنك", ""
    AddField tdf, "Description", "TEXT", 255, False, "", _
             "", "", "البيان", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "BankTxID", True, True, False
    AddIndex tdf, "UX_TxNumber", "TxNumber", False, True, False
    AddIndex tdf, "IX_TxDate", "TxDate", False, False, False
    EndTable tdf, "الحركات البنكية: إيداع نقدية من صندوق، سحب إلى صندوق، تسوية تحصيلات مدى (بعمولتها)، تحويل بين بنكين، وحركات أخرى (عمولات، فوائد، قروض...) بحساب مقابل.", "[FeeAmount]+[FeeVAT]<[Amount] Or [TxType]<>""SETTLEMENT""", "العمولة وضريبتها أقل من مبلغ التسوية"
End Sub

Private Sub CreateTable_Cheques()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Cheques") Then Exit Sub
    AddField tdf, "ChequeID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "ChequeRef", "TEXT", 20, True, "", _
             "", "", "رقم القيد الداخلي", ""
    AddField tdf, "Direction", "TEXT", 3, True, "", _
             "In (""IN"",""OUT"")", "IN = وارد، OUT = صادر", "الاتجاه", ""
    AddField tdf, "CustomerID", "LONG", 0, False, "", _
             "", "", "العميل (الوارد)", ""
    AddField tdf, "SupplierID", "LONG", 0, False, "", _
             "", "", "المورد (الصادر)", ""
    AddField tdf, "ChequeNo", "TEXT", 30, True, "", _
             "", "", "رقم الشيك", ""
    AddField tdf, "DrawerBank", "TEXT", 100, False, "", _
             "", "", "بنك الساحب (الوارد)", ""
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "بنكنا", "الوارد: البنك الذي حُصِّل فيه؛ الصادر: البنك المسحوب عليه"
    AddField tdf, "IssueDate", "DATE", 0, True, "Date()", _
             "", "", "تاريخ الاستلام / الإصدار", ""
    AddField tdf, "DueDate", "DATE", 0, True, "Date()", _
             "", "", "تاريخ الاستحقاق", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "المبلغ يجب أن يكون أكبر من صفر", "المبلغ", ""
    AddField tdf, "Status", "TEXT", 10, True, """PENDING""", _
             "In (""PENDING"",""COLLECTED"",""BOUNCED"")", "PENDING = تحت التحصيل، COLLECTED = محصَّل / مصروف، BOUNCED = مرتد", "الحالة", ""
    AddField tdf, "StatusDate", "DATE", 0, False, "", _
             "", "", "تاريخ التحصيل / الارتداد", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "ChequeID", True, True, False
    AddIndex tdf, "UX_ChequeRef", "ChequeRef", False, True, False
    AddIndex tdf, "IX_DueDate", "DueDate", False, False, False
    AddIndex tdf, "IX_ChequeNo", "ChequeNo", False, False, False
    EndTable tdf, "الشيكات الواردة والصادرة: شيك وارد من عميل (يسدد رصيده ويبقى في «شيكات تحت التحصيل» حتى يُحصَّل في البنك أو يرتد) أو صادر لمورد (يسدد رصيده ويبقى في «أوراق الدفع» حتى يصرفه البنك أو يرتد).", "([Direction]=""IN"" And [CustomerID] Is Not Null And [SupplierID] Is Null) Or ([Direction]=""OUT"" And [SupplierID] Is Not Null And [CustomerID] Is Null)", "الشيك الوارد لعميل، والصادر لمورد"
End Sub

Private Sub CreateTable_FixedAssets()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "FixedAssets") Then Exit Sub
    AddField tdf, "AssetID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "AssetCode", "TEXT", 20, True, "", _
             "", "", "رقم الأصل", ""
    AddField tdf, "AssetName", "TEXT", 150, True, "", _
             "", "", "اسم الأصل", ""
    AddField tdf, "AssetAccount", "LONG", 0, True, "", _
             "", "", "حساب الأصل", "حساب فرعي من الأصول غير المتداولة (12)، مثل الأثاث أو الأجهزة"
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "مركز التكلفة", "يذهب إليه إهلاك الأصل وربح أو خسارة بيعه"
    AddField tdf, "PurchaseDate", "DATE", 0, True, "Date()", _
             "", "", "تاريخ الشراء", ""
    AddField tdf, "Cost", "MONEY", 0, True, "0", _
             ">0", "التكلفة أكبر من صفر", "التكلفة بدون الضريبة", ""
    AddField tdf, "InputVAT", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "ضريبة المدخلات", ""
    AddField tdf, "SalvageValue", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "القيمة المتبقية في آخر العمر", ""
    AddField tdf, "UsefulLifeMonths", "INT", 0, True, "", _
             ">0", "العمر الإنتاجي شهر على الأقل", "العمر الإنتاجي (شهر)", ""
    AddField tdf, "DepStartDate", "DATE", 0, True, "Date()", _
             "", "", "بداية الإهلاك (يُهلك من شهر هذا التاريخ)", ""
    AddField tdf, "DepMethod", "TEXT", 2, True, """SL""", _
             "In (""SL"",""DB"")", "SL = القسط الثابت، DB = القسط المتناقص", "طريقة الإهلاك", ""
    AddField tdf, "DepRate", "RATE", 0, True, "0", _
             ">=0 And <=1", "النسبة يجب أن تكون بين 0% و 100%", "نسبة القسط المتناقص السنوية (0 = ضعف نسبة القسط الثابت)", ""
    AddField tdf, "SourceType", "TEXT", 10, True, """BANK""", _
             "In (""OPENING"",""BANK"",""CASHBOX"",""ACCOUNT"")", "رصيد افتتاحي، بنك، صندوق، أو حساب آخر", "مصدر الشراء", ""
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "البنك", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "الصندوق", ""
    AddField tdf, "CounterAccount", "LONG", 0, False, "", _
             "", "", "الحساب الدائن (حساب آخر)", ""
    AddField tdf, "OpeningAccumDep", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "إهلاك سابق (للأصول الموجودة قبل البرنامج)", ""
    AddField tdf, "Status", "TEXT", 10, True, """ACTIVE""", _
             "In (""ACTIVE"",""DISPOSED"")", "ACTIVE = قائم، DISPOSED = مستبعد", "الحالة", ""
    AddField tdf, "DisposalDate", "DATE", 0, False, "", _
             "", "", "تاريخ البيع / الاستبعاد", ""
    AddField tdf, "DisposalProceeds", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "ثمن البيع", ""
    AddField tdf, "DisposalTo", "TEXT", 10, False, "", _
             "Is Null Or In (""NONE"",""BANK"",""CASHBOX"")", "بدون ثمن، بنك، صندوق", "استلام الثمن", ""
    AddField tdf, "DisposalBankID", "LONG", 0, False, "", _
             "", "", "بنك استلام الثمن", ""
    AddField tdf, "DisposalCashBoxID", "LONG", 0, False, "", _
             "", "", "صندوق استلام الثمن", ""
    AddField tdf, "DisposalAccumDep", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "مجمع الإهلاك يوم الاستبعاد", ""
    AddField tdf, "DisposalVAT", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "ضريبة المخرجات على ثمن البيع", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "AssetID", True, True, False
    AddIndex tdf, "UX_AssetCode", "AssetCode", False, True, False
    AddIndex tdf, "IX_AssetAccount", "AssetAccount", False, False, False
    EndTable tdf, "الأصول الثابتة: سجل الأصول: التكلفة وحساب الأصل، والعمر الإنتاجي بالأشهر، والقيمة المتبقية، ومصدر الشراء. يُهلك شهريًا بالقسط الثابت أو المتناقص، ويُعاد تقييمه، ويُنقل بين مراكز التكلفة، ويُستبعد عند بيعه أو تلفه.", "[SalvageValue]+[OpeningAccumDep]<=[Cost]", "القيمة المتبقية والإهلاك السابق لا يتجاوزان التكلفة"
End Sub

Private Sub CreateTable_DepreciationRuns()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "DepreciationRuns") Then Exit Sub
    AddField tdf, "RunID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "RunNumber", "TEXT", 20, True, "", _
             "", "", "رقم القيد", ""
    AddField tdf, "RunMonth", "DATE", 0, True, "Date()", _
             "", "", "الشهر (آخر يوم فيه)", ""
    AddField tdf, "TotalAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "إجمالي الإهلاك", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "RunID", True, True, False
    AddIndex tdf, "UX_RunNumber", "RunNumber", False, True, False
    AddIndex tdf, "UX_RunMonth", "RunMonth", False, True, False
    EndTable tdf, "قيود الإهلاك الشهرية: قيد إهلاك كل شهر: مصروف الإهلاك (5600) مدين ومجمع الإهلاك (1790) دائن، بسطر لكل أصل.", "", ""
End Sub

Private Sub CreateTable_AssetDepreciations()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "AssetDepreciations") Then Exit Sub
    AddField tdf, "DepreciationID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "RunID", "LONG", 0, True, "", _
             "", "", "قيد الإهلاك", ""
    AddField tdf, "LineNo", "INT", 0, True, "", _
             "", "", "رقم السطر في القيد", ""
    AddField tdf, "AssetID", "LONG", 0, True, "", _
             "", "", "الأصل", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "الإهلاك أكبر من صفر", "الإهلاك", ""
    AddField tdf, "DepCenter", "LONG", 0, False, "", _
             "", "", "مركز التكلفة وقت الإهلاك", "0 = بلا مركز؛ فارغ (قيود قديمة) = مركز الأصل الحالي. يبقى الإهلاك على مركزه بعد نقل الأصل"
    AddIndex tdf, "PrimaryKey", "DepreciationID", True, True, False
    AddIndex tdf, "UX_RunID_AssetID", "RunID,AssetID", False, True, False
    AddIndex tdf, "IX_AssetID", "AssetID", False, False, False
    EndTable tdf, "إهلاك كل أصل في كل شهر: أسطر قيد الإهلاك الشهري.", "", ""
End Sub

Private Sub CreateTable_AssetRevaluations()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "AssetRevaluations") Then Exit Sub
    AddField tdf, "RevaluationID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "RevalNumber", "TEXT", 20, True, "", _
             "", "", "رقم إعادة التقييم", ""
    AddField tdf, "AssetID", "LONG", 0, True, "", _
             "", "", "الأصل", ""
    AddField tdf, "RevalDate", "DATE", 0, True, "Date()", _
             "", "", "تاريخ إعادة التقييم", ""
    AddField tdf, "BookValueBefore", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "القيمة الدفترية قبلها", ""
    AddField tdf, "NewValue", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "القيمة الجديدة", ""
    AddField tdf, "ValueChange", "MONEY", 0, True, "0", _
             "", "", "الفرق (+ زيادة / - نقص)", ""
    AddField tdf, "SurplusPart", "MONEY", 0, True, "0", _
             "", "", "التغير في فائض إعادة التقييم 3500", ""
    AddField tdf, "LossPart", "MONEY", 0, True, "0", _
             "", "", "خسارة الانخفاض 5660 (سالب = إلغاء خسارة سابقة)", ""
    AddField tdf, "MonthsLeft", "INT", 0, True, "", _
             ">0", "العمر الباقي شهر على الأقل", "العمر الباقي (شهر، من شهر إعادة التقييم)", ""
    AddField tdf, "RevalCenter", "LONG", 0, False, "", _
             "", "", "مركز التكلفة وقتها", "0 = بلا مركز"
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "RevaluationID", True, True, False
    AddIndex tdf, "UX_RevalNumber", "RevalNumber", False, True, False
    AddIndex tdf, "IX_AssetID", "AssetID", False, False, False
    EndTable tdf, "إعادة تقييم الأصول الثابتة: القيمة الجديدة للأصل في تاريخ، وعمره الباقي. الزيادة تلغي خسائر انخفاض سابقة للأصل (5660) ثم تذهب لفائض إعادة التقييم (3500)، والنقص يخصم من فائض الأصل ثم يكون خسارة (5660). الإهلاك بعدها من القيمة الجديدة.", "", ""
End Sub

Private Sub CreateTable_AssetTransfers()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "AssetTransfers") Then Exit Sub
    AddField tdf, "TransferID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "TransferNumber", "TEXT", 20, True, "", _
             "", "", "رقم النقل", ""
    AddField tdf, "AssetID", "LONG", 0, True, "", _
             "", "", "الأصل", ""
    AddField tdf, "TransferDate", "DATE", 0, True, "Date()", _
             "", "", "تاريخ النقل", ""
    AddField tdf, "FromCenterID", "LONG", 0, False, "", _
             "", "", "من مركز التكلفة", ""
    AddField tdf, "ToCenterID", "LONG", 0, False, "", _
             "", "", "إلى مركز التكلفة", ""
    AddField tdf, "AssetValue", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "قيمة الأصل (التكلفة وإعادة التقييم)", ""
    AddField tdf, "AccumDep", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "مجمع الإهلاك يوم النقل", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "TransferID", True, True, False
    AddIndex tdf, "UX_TransferNumber", "TransferNumber", False, True, False
    AddIndex tdf, "IX_AssetID", "AssetID", False, False, False
    EndTable tdf, "نقل الأصول الثابتة بين مراكز التكلفة: نقل الأصل من فرع أو مركز تكلفة إلى آخر: قيمته ومجمع إهلاكه ينتقلان بقيد، وإهلاكه بعد النقل على المركز الجديد.", "", ""
End Sub

Private Sub CreateTable_CostCenters()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "CostCenters") Then Exit Sub
    AddField tdf, "CostCenterID", "AUTO", 0, False, "", _
             "", "", "رقم المركز", ""
    AddField tdf, "CenterCode", "TEXT", 10, True, "", _
             "", "", "رمز المركز", ""
    AddField tdf, "CenterName", "TEXT", 100, True, "", _
             "", "", "اسم المركز", ""
    AddField tdf, "CenterNameEn", "TEXT", 100, False, "", _
             "", "", "الاسم بالإنجليزية", "يظهر في الواجهة الإنجليزية"
    AddField tdf, "IsDefault", "BOOL", 0, False, "False", _
             "", "", "المركز الافتراضي", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "CostCenterID", True, True, False
    AddIndex tdf, "UX_CenterCode", "CenterCode", False, True, False
    AddIndex tdf, "UX_CenterName", "CenterName", False, True, False
    EndTable tdf, "مراكز التكلفة والفروع: الفروع أو الأقسام (التجزئة، المطعم، المقهى...). تُوزَّع عليها الإيرادات والمصروفات في القيود، ومنها قائمة دخل لكل مركز.", "", ""
End Sub

Private Sub CreateTable_SalesReps()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SalesReps") Then Exit Sub
    AddField tdf, "SalesRepID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "RepCode", "TEXT", 20, True, "", _
             "", "", "كود المندوب", ""
    AddField tdf, "RepName", "TEXT", 100, True, "", _
             "", "", "اسم المندوب", ""
    AddField tdf, "RepNameEn", "TEXT", 100, False, "", _
             "", "", "الاسم بالإنجليزية", "يظهر في الواجهة الإنجليزية"
    AddField tdf, "Mobile", "TEXT", 20, False, "", _
             "", "", "الجوال", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "مستخدم البرنامج", "مبيعات هذا المستخدم لعميل بلا مندوب تُنسب لهذا المندوب"
    AddField tdf, "Region", "TEXT", 50, False, "", _
             "", "", "المنطقة / خط السير", ""
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "مركز التكلفة", "مركز قيد عمولته"
    AddField tdf, "CommissionRate", "RATE", 0, True, "0", _
             ">=0 And <1", "النسبة يجب أن تكون بين 0% و 100%", "نسبة العمولة", ""
    AddField tdf, "CommissionBase", "TEXT", 10, True, """SALES""", _
             "In (""SALES"",""COLLECTION"")", "SALES = صافي المبيعات، COLLECTION = التحصيل", "أساس العمولة", ""
    AddField tdf, "CreditLimit", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "حد ائتمان عملاء المندوب", "مجموع أرصدة عملائه؛ 0 = بلا حد (docs/64)"
    AddField tdf, "MaxDiscountPercent", "RATE", 0, True, "0", _
             ">=0 And <=1", "النسبة بين 0% و 100%", "أقصى خصم للمندوب", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "SalesRepID", True, True, False
    AddIndex tdf, "UX_RepCode", "RepCode", False, True, False
    AddIndex tdf, "UX_RepName", "RepName", False, True, False
    EndTable tdf, "المندوبين: مندوبو المبيعات: العملاء المسندون لكل مندوب، ومبيعاته وتحصيلاته وهدفه الشهري وعمولته.", "", ""
End Sub

Private Sub CreateTable_SalesRepTargets()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SalesRepTargets") Then Exit Sub
    AddField tdf, "TargetID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "SalesRepID", "LONG", 0, True, "", _
             "", "", "المندوب", ""
    AddField tdf, "TargetYear", "INT", 0, True, "", _
             "Between 2000 And 2100", "سنة غير صحيحة", "السنة", ""
    AddField tdf, "TargetMonth", "BYTE", 0, True, "1", _
             "Between 1 And 12", "الشهر من 1 إلى 12", "الشهر", ""
    AddField tdf, "TargetAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الهدف", ""
    AddIndex tdf, "PrimaryKey", "TargetID", True, True, False
    AddIndex tdf, "UX_SalesRepID_TargetYear_TargetMonth", "SalesRepID,TargetYear,TargetMonth", False, True, False
    EndTable tdf, "أهداف المندوبين: الهدف الشهري لمبيعات كل مندوب (صافي المبيعات بدون الضريبة).", "", ""
End Sub

Private Sub CreateTable_CommissionRuns()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "CommissionRuns") Then Exit Sub
    AddField tdf, "CommissionRunID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "RunNumber", "TEXT", 20, True, "", _
             "", "", "رقم المسير", ""
    AddField tdf, "RunMonth", "DATE", 0, True, "Date()", _
             "", "", "الشهر (آخر يوم)", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""POSTED"")", "DRAFT = مسودة، POSTED = مرحَّل", "الحالة", ""
    AddField tdf, "TotalAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "إجمالي العمولات", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", ""
    AddField tdf, "PostedAt", "DATETIME", 0, False, "", _
             "", "", "تاريخ الترحيل", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "CommissionRunID", True, True, False
    AddIndex tdf, "UX_RunNumber", "RunNumber", False, True, False
    AddIndex tdf, "UX_RunMonth", "RunMonth", False, True, False
    EndTable tdf, "مسيرات العمولات: عمولات المندوبين لشهر: مسودة تُعدَّل، ثم يُرحَّل قيدها (مصروف العمولات 5530 على عمولات مستحقة 2330)، وتُصرف بسند صرف نقدية من بند «صرف عمولة مندوب».", "", ""
End Sub

Private Sub CreateTable_CommissionLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "CommissionLines") Then Exit Sub
    AddField tdf, "CommissionLineID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "CommissionRunID", "LONG", 0, True, "", _
             "", "", "المسير", ""
    AddField tdf, "SalesRepID", "LONG", 0, True, "", _
             "", "", "المندوب", ""
    AddField tdf, "RepName", "TEXT", 100, False, "", _
             "", "", "اسم المندوب", ""
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "مركز التكلفة", ""
    AddField tdf, "NetSales", "MONEY", 0, True, "0", _
             "", "", "صافي المبيعات", ""
    AddField tdf, "Collections", "MONEY", 0, True, "0", _
             "", "", "التحصيل", ""
    AddField tdf, "CommissionBase", "TEXT", 10, True, """SALES""", _
             "", "", "الأساس", ""
    AddField tdf, "BaseAmount", "MONEY", 0, True, "0", _
             "", "", "مبلغ الأساس", ""
    AddField tdf, "CommissionRate", "RATE", 0, True, "0", _
             ">=0 And <1", "النسبة يجب أن تكون بين 0% و 100%", "النسبة", ""
    AddField tdf, "Adjustment", "MONEY", 0, True, "0", _
             "", "", "تعديل (+/-)", ""
    AddField tdf, "Commission", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "العمولة", "الأساس × النسبة + التعديل، ولا تقل عن صفر"
    AddField tdf, "Notes", "TEXT", 150, False, "", _
             "", "", "ملاحظات", ""
    AddIndex tdf, "PrimaryKey", "CommissionLineID", True, True, False
    AddIndex tdf, "UX_CommissionRunID_SalesRepID", "CommissionRunID,SalesRepID", False, True, False
    EndTable tdf, "أسطر مسير العمولات: عمولة كل مندوب في الشهر: صافي مبيعاته وتحصيلاته، والأساس والنسبة، والتعديل اليدوي.", "", ""
End Sub

Private Sub CreateTable_Budgets()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Budgets") Then Exit Sub
    AddField tdf, "BudgetID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "BudgetYear", "INT", 0, True, "", _
             "", "", "السنة", ""
    AddField tdf, "BudgetName", "TEXT", 100, True, "", _
             "", "", "اسم الموازنة", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "أعدّها", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "BudgetID", True, True, False
    AddIndex tdf, "UX_BudgetYear", "BudgetYear", False, True, False
    EndTable tdf, "الموازنات التقديرية: موازنة كل سنة: مبلغ شهري لكل حساب إيرادات أو مصروفات، ويمكن لكل مركز تكلفة.", "", ""
End Sub

Private Sub CreateTable_BudgetLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "BudgetLines") Then Exit Sub
    AddField tdf, "BudgetLineID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "BudgetID", "LONG", 0, True, "", _
             "", "", "الموازنة", ""
    AddField tdf, "AccountCode", "LONG", 0, True, "", _
             "", "", "الحساب", ""
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "مركز التكلفة", "فارغ = كل المراكز"
    AddField tdf, "M1", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الشهر 1", ""
    AddField tdf, "M2", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الشهر 2", ""
    AddField tdf, "M3", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الشهر 3", ""
    AddField tdf, "M4", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الشهر 4", ""
    AddField tdf, "M5", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الشهر 5", ""
    AddField tdf, "M6", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الشهر 6", ""
    AddField tdf, "M7", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الشهر 7", ""
    AddField tdf, "M8", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الشهر 8", ""
    AddField tdf, "M9", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الشهر 9", ""
    AddField tdf, "M10", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الشهر 10", ""
    AddField tdf, "M11", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الشهر 11", ""
    AddField tdf, "M12", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الشهر 12", ""
    AddField tdf, "Notes", "TEXT", 150, False, "", _
             "", "", "ملاحظات", ""
    AddIndex tdf, "PrimaryKey", "BudgetLineID", True, True, False
    AddIndex tdf, "IX_BudgetID", "BudgetID", False, False, False
    AddIndex tdf, "IX_AccountCode", "AccountCode", False, False, False
    EndTable tdf, "أسطر الموازنة: حساب (ومركز تكلفة اختياري) ومبلغه في كل شهر. بلا مركز = الحساب في كل المراكز.", "", ""
End Sub

Private Sub CreateTable_PayrollRuns()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PayrollRuns") Then Exit Sub
    AddField tdf, "PayrollRunID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "RunNumber", "TEXT", 20, True, "", _
             "", "", "رقم المسير", ""
    AddField tdf, "PayMonth", "DATE", 0, True, "Date()", _
             "", "", "الشهر (آخر يوم فيه)", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""POSTED"")", "DRAFT = مسودة، POSTED = مرحَّل", "الحالة", ""
    AddField tdf, "PaidDate", "DATE", 0, False, "", _
             "", "", "تاريخ الصرف", ""
    AddField tdf, "PaidFrom", "TEXT", 10, False, "", _
             "Is Null Or In (""BANK"",""CASHBOX"")", "بنك أو صندوق", "الصرف من", ""
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "البنك", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "الصندوق", ""
    AddField tdf, "PaidAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المبلغ المصروف", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "أعدّه", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "PayrollRunID", True, True, False
    AddIndex tdf, "UX_RunNumber", "RunNumber", False, True, False
    AddIndex tdf, "UX_PayMonth", "PayMonth", False, True, False
    EndTable tdf, "مسيرات الرواتب: مسير كل شهر: مسودة تُعدَّل، ثم يُرحَّل قيده في آخر يوم من الشهر، ثم يُسجَّل صرفه من بنك أو صندوق.", "", ""
End Sub

Private Sub CreateTable_PayrollLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PayrollLines") Then Exit Sub
    AddField tdf, "PayrollLineID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "PayrollRunID", "LONG", 0, True, "", _
             "", "", "المسير", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", ""
    AddField tdf, "EmployeeName", "TEXT", 100, False, "", _
             "", "", "اسم الموظف", ""
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "مركز التكلفة", "مركز الموظف يوم إنشاء المسير"
    AddField tdf, "IsSaudi", "BOOL", 0, False, "False", _
             "", "", "مواطن", ""
    AddField tdf, "Basic", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الأساسي", ""
    AddField tdf, "Housing", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "بدل السكن", ""
    AddField tdf, "OtherAllow", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "بدلات أخرى (النقل وغيره)", ""
    AddField tdf, "Overtime", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "العمل الإضافي", ""
    AddField tdf, "Additions", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "مكافآت وإضافات", ""
    AddField tdf, "AbsenceDeduction", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "خصم الغياب", ""
    AddField tdf, "AdvanceDeduction", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "خصم السلفة", ""
    AddField tdf, "OtherDeduction", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "خصومات أخرى (جزاءات)", ""
    AddField tdf, "InsuredWage", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "أجر الاشتراك المسجَّل للموظف", "0 = من الراتب؛ docs/116"
    AddField tdf, "GosiWage", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الأجر الخاضع للتأمينات", ""
    AddField tdf, "GosiEmployee", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "التأمينات - حصة الموظف", ""
    AddField tdf, "GosiEmployer", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "التأمينات - حصة المنشأة", ""
    AddField tdf, "SalaryTaxExempt", "BOOL", 0, False, "False", _
             "", "", "معفى من ضريبة كسب العمل", ""
    AddField tdf, "SalaryTax", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "ضريبة كسب العمل", "مصر فقط (docs/117)"
    AddField tdf, "NetPay", "MONEY", 0, True, "0", _
             "", "", "صافي الراتب", "قد يكون سالبًا في المسودة؛ الترحيل يرفضه (الخصومات أكبر من الراتب)"
    AddField tdf, "Notes", "TEXT", 150, False, "", _
             "", "", "ملاحظات", ""
    AddIndex tdf, "PrimaryKey", "PayrollLineID", True, True, False
    AddIndex tdf, "UX_PayrollRunID_EmployeeID", "PayrollRunID,EmployeeID", False, True, False
    EndTable tdf, "أسطر مسير الرواتب: سطر كل موظف: الراتب والبدلات والإضافي والخصومات والتأمينات وصافي الراتب.", "", ""
End Sub

Private Sub CreateTable_SalaryTaxBrackets()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SalaryTaxBrackets") Then Exit Sub
    AddField tdf, "BracketID", "AUTO", 0, False, "", _
             "", "", "رقم الشريحة", ""
    AddField tdf, "UpTo", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "حتى دخل سنوي", "0 = بلا حد أعلى (الشريحة الأخيرة)"
    AddField tdf, "TaxRate", "RATE", 0, True, "0", _
             ">=0 And <1", "النسبة يجب أن تكون بين 0% و 100%", "نسبة الضريبة", ""
    AddField tdf, "FlatAbove", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "يُلغى ما قبلها إذا زاد الدخل على", "0 = لا يُلغى"
    AddField tdf, "Notes", "TEXT", 100, False, "", _
             "", "", "ملاحظات", ""
    AddIndex tdf, "PrimaryKey", "BracketID", True, True, False
    AddIndex tdf, "UX_UpTo", "UpTo", False, True, False
    EndTable tdf, "شرائح ضريبة كسب العمل: شرائح الضريبة على المرتبات في مصر (docs/117، القانون 7 لسنة 2024): الدخل السنوي بعد التأمينات والإعفاء الشخصي يُقسَّم على الشرائح بالترتيب. «يُلغى ما قبلها فوق» = إذا زاد الدخل على هذا المبلغ حُسبت الضريبة من أول جنيه بنسبة هذه الشريحة حتى حدها الأعلى، ثم ما فوقه بالشرائح التالية.", "", ""
End Sub

Private Sub CreateTable_BankReconciliations()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "BankReconciliations") Then Exit Sub
    AddField tdf, "ReconciliationID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "ReconNumber", "TEXT", 20, True, "", _
             "", "", "رقم التسوية", ""
    AddField tdf, "BankID", "LONG", 0, True, "", _
             "", "", "البنك", ""
    AddField tdf, "StatementDate", "DATE", 0, True, "Date()", _
             "", "", "تاريخ كشف البنك", ""
    AddField tdf, "StatementBalance", "MONEY", 0, True, "0", _
             "", "", "رصيد كشف البنك", ""
    AddField tdf, "BookBalance", "MONEY", 0, True, "0", _
             "", "", "الرصيد في الدفاتر في التاريخ", ""
    AddField tdf, "Outstanding", "MONEY", 0, True, "0", _
             "", "", "حركات لم تظهر في الكشف (صافي)", ""
    AddField tdf, "Difference", "MONEY", 0, True, "0", _
             "", "", "الفرق", ""
    AddField tdf, "Status", "TEXT", 10, True, """OPEN""", _
             "In (""OPEN"",""DONE"")", "OPEN = جارية، DONE = معتمدة", "الحالة", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "ReconciliationID", True, True, False
    AddIndex tdf, "UX_ReconNumber", "ReconNumber", False, True, False
    AddIndex tdf, "IX_BankID", "BankID", False, False, False
    EndTable tdf, "التسويات البنكية: مطابقة كشف البنك في تاريخ مع الدفاتر: رصيد الكشف، والرصيد في الدفاتر، والحركات غير الظاهرة في الكشف.", "", ""
End Sub

Private Sub CreateTable_BankClearings()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "BankClearings") Then Exit Sub
    AddField tdf, "ClearingID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "ReconciliationID", "LONG", 0, True, "", _
             "", "", "التسوية", ""
    AddField tdf, "BankID", "LONG", 0, True, "", _
             "", "", "البنك", ""
    AddField tdf, "SourceType", "TEXT", 20, True, "", _
             "", "", "نوع العملية", ""
    AddField tdf, "SourceID", "LONG", 0, True, "", _
             "", "", "رقم العملية", ""
    AddField tdf, "ClearedAmount", "MONEY", 0, True, "0", _
             "", "", "المبلغ يوم المطابقة (مدين موجب)", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "ClearingID", True, True, False
    AddIndex tdf, "UX_BankID_SourceType_SourceID", "BankID,SourceType,SourceID", False, True, False
    EndTable tdf, "حركات الدفاتر المطابقة لكشف البنك: كل عملية قيدها على حساب البنك ظهرت في كشف البنك: نوع العملية ورقمها ومبلغها يوم المطابقة.", "", ""
End Sub

Private Sub CreateTable_CustomerAllocations()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "CustomerAllocations") Then Exit Sub
    AddField tdf, "AllocationID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "PaymentID", "LONG", 0, True, "", _
             "", "", "سند القبض", ""
    AddField tdf, "SalesInvoiceID", "LONG", 0, True, "", _
             "", "", "الفاتورة", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "المبلغ يجب أن يكون أكبر من صفر", "المبلغ", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "AllocationID", True, True, False
    AddIndex tdf, "UX_PaymentID_SalesInvoiceID", "PaymentID,SalesInvoiceID", False, True, False
    AddIndex tdf, "IX_SalesInvoiceID", "SalesInvoiceID", False, False, False
    EndTable tdf, "ربط سندات القبض بالفواتير: كم من سند القبض سدّد كل فاتورة آجلة. ما لا يُربط بفاتورة يسدد أقدم الفواتير استحقاقًا.", "", ""
End Sub

Private Sub CreateTable_InstallmentPlans()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "InstallmentPlans") Then Exit Sub
    AddField tdf, "PlanID", "AUTO", 0, False, "", _
             "", "", "رقم الجدول", ""
    AddField tdf, "SalesInvoiceID", "LONG", 0, True, "", _
             "", "", "الفاتورة", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "", _
             "", "", "العميل", ""
    AddField tdf, "PlanDate", "DATE", 0, True, "Date()", _
             "", "", "تاريخ الجدول", ""
    AddField tdf, "FinancedAmount", "MONEY", 0, True, "0", _
             ">0", "مبلغ التقسيط يجب أن يكون أكبر من صفر", "مبلغ التقسيط", "المتبقي الآجل من الفاتورة عند إنشاء الجدول"
    AddField tdf, "InstallmentCount", "INT", 0, True, "1", _
             "Between 1 And 120", "عدد الأقساط من 1 إلى 120", "عدد الأقساط", ""
    AddField tdf, "FirstDueDate", "DATE", 0, True, "", _
             "", "", "تاريخ أول قسط", ""
    AddField tdf, "IntervalMonths", "BYTE", 0, True, "1", _
             "Between 1 And 12", "الفترة بين الأقساط من 1 إلى 12 شهرًا", "الفترة بين الأقساط (شهور)", ""
    AddField tdf, "OldDueDate", "DATE", 0, False, "", _
             "", "", "تاريخ الاستحقاق قبل الجدول", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "PlanID", True, True, False
    AddIndex tdf, "UX_SalesInvoiceID", "SalesInvoiceID", False, True, False
    AddIndex tdf, "IX_CustomerID", "CustomerID", False, False, False
    EndTable tdf, "جداول أقساط فواتير البيع: البيع بالتقسيط (docs/115): جدول أقساط لفاتورة بيع آجلة يقسم المتبقي منها (RemainingAmount) على أقساط شهرية. يُحصَّل القسط بسند قبض مربوط بالفاتورة (CustomerAllocations)، فالمسدَّد من الجدول = ما رُبط بالفاتورة ومرتجعاتها، يسدد الأقساط بترتيبها. لا قيد جديد: القيد قيد الفاتورة وسند القبض.", "", ""
End Sub

Private Sub CreateTable_InstallmentLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "InstallmentLines") Then Exit Sub
    AddField tdf, "InstallmentLineID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "PlanID", "LONG", 0, True, "", _
             "", "", "الجدول", ""
    AddField tdf, "InstallmentNo", "INT", 0, True, "", _
             ">=1", "رقم القسط يبدأ من 1", "رقم القسط", ""
    AddField tdf, "DueDate", "DATE", 0, True, "", _
             "", "", "تاريخ الاستحقاق", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "مبلغ القسط يجب أن يكون أكبر من صفر", "مبلغ القسط", ""
    AddIndex tdf, "PrimaryKey", "InstallmentLineID", True, True, False
    AddIndex tdf, "UX_PlanID_InstallmentNo", "PlanID,InstallmentNo", False, True, False
    AddIndex tdf, "IX_DueDate", "DueDate", False, False, False
    EndTable tdf, "أقساط الجداول: قسط من جدول أقساط: رقمه وتاريخ استحقاقه ومبلغه. المسدَّد منه والمتأخر يُحسبان (qryInstallmentStatus).", "", ""
End Sub

Private Sub CreateTable_LoyaltyMoves()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "LoyaltyMoves") Then Exit Sub
    AddField tdf, "MoveID", "AUTO", 0, False, "", _
             "", "", "رقم الحركة", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "", _
             "", "", "العميل", ""
    AddField tdf, "MoveDate", "DATETIME", 0, True, "Now()", _
             "", "", "التاريخ", ""
    AddField tdf, "MoveType", "TEXT", 10, True, """EARN""", _
             "In (""EARN"",""REDEEM"",""ADJUST"")", "نوع الحركة: كسب أو استبدال أو تعديل", "نوع الحركة", ""
    AddField tdf, "SalesInvoiceID", "LONG", 0, False, "", _
             "", "", "الفاتورة", "الكسب فقط"
    AddField tdf, "Points", "LONG", 0, True, "0", _
             "", "", "النقاط", "موجبة للكسب، سالبة للاستبدال"
    AddField tdf, "EarnAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "مبلغ النقطة", "الكسب: مبلغ النقطة يوم حُسبت الفاتورة"
    AddField tdf, "PointValue", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "قيمة النقطة", "عند الاستبدال"
    AddField tdf, "CouponID", "LONG", 0, False, "", _
             "", "", "الكوبون", "كوبون الاستبدال"
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "الموظف", "بدون علاقة"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "MoveID", True, True, False
    AddIndex tdf, "UX_SalesInvoiceID", "SalesInvoiceID", False, True, True
    AddIndex tdf, "IX_CustomerID", "CustomerID", False, False, False
    AddIndex tdf, "UX_CouponID", "CouponID", False, True, True
    EndTable tdf, "حركات نقاط الولاء: نقاط الولاء (docs/118): EARN = نقاط فاتورة بيع لعميل مسجَّل (سطر لكل فاتورة، يُحدَّث بمرتجعاتها: Int(صافي الفاتورة / مبلغ النقطة))، REDEEM = استبدال نقاط بكوبون خصم لمرة واحدة، ADJUST = تعديل يدوي. رصيد العميل = مجموع النقاط.", "", ""
End Sub

Private Sub CreateTable_ProductSerials()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "ProductSerials") Then Exit Sub
    AddField tdf, "SerialID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "الصنف", ""
    AddField tdf, "SerialNo", "TEXT", 50, True, "", _
             "", "", "الرقم التسلسلي", ""
    AddField tdf, "Status", "TEXT", 10, True, """IN_STOCK""", _
             "In (""IN_STOCK"",""SOLD"")", "الحالة: في المخزون أو مباع", "الحالة", ""
    AddField tdf, "PurchaseInvoiceID", "LONG", 0, False, "", _
             "", "", "فاتورة الشراء", ""
    AddField tdf, "ReceivedDate", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الاستلام", ""
    AddField tdf, "SalesInvoiceID", "LONG", 0, False, "", _
             "", "", "فاتورة البيع", ""
    AddField tdf, "SoldDate", "DATE", 0, False, "", _
             "", "", "تاريخ البيع", ""
    AddField tdf, "CustomerID", "LONG", 0, False, "", _
             "", "", "العميل", ""
    AddField tdf, "WarrantyUntil", "DATE", 0, False, "", _
             "", "", "الضمان حتى", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "الموظف", "بدون علاقة"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "SerialID", True, True, False
    AddIndex tdf, "UX_ProductID_SerialNo", "ProductID,SerialNo", False, True, False
    AddIndex tdf, "IX_SerialNo", "SerialNo", False, False, False
    AddIndex tdf, "IX_SalesInvoiceID", "SalesInvoiceID", False, False, False
    EndTable tdf, "الأرقام التسلسلية: رقم تسلسلي لكل قطعة من صنف يُتتبع بالرقم التسلسلي (docs/119): يُسجَّل عند الاستلام (مع فاتورة الشراء)، ويُربط بفاتورة البيع فيصير مباعًا للعميل ويبدأ ضمانه من تاريخ الفاتورة بمدة ضمان الصنف؛ المرتجع يعيده للمخزون.", "", ""
End Sub

Private Sub CreateTable_ProductBatches()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "ProductBatches") Then Exit Sub
    AddField tdf, "BatchID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "الصنف", ""
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "المخزن", ""
    AddField tdf, "BatchNo", "TEXT", 30, True, "", _
             "", "", "رقم التشغيلة", ""
    AddField tdf, "ExpiryDate", "DATE", 0, True, "", _
             "", "", "تاريخ الانتهاء", ""
    AddField tdf, "ProductionDate", "DATE", 0, False, "", _
             "", "", "تاريخ الإنتاج", ""
    AddField tdf, "ReceivedDate", "DATE", 0, True, "Date()", _
             "", "", "تاريخ الاستلام", ""
    AddField tdf, "PurchaseInvoiceID", "LONG", 0, False, "", _
             "", "", "فاتورة الشراء", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "الموظف", "بدون علاقة"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "BatchID", True, True, False
    AddIndex tdf, "UX_ProductID_WarehouseID_BatchNo", "ProductID,WarehouseID,BatchNo", False, True, False
    AddIndex tdf, "IX_ExpiryDate", "ExpiryDate", False, False, False
    EndTable tdf, "التشغيلات: تشغيلة صنف يُتتبع بالتشغيلة وتاريخ الانتهاء في مخزن (docs/121): رقمها وتاريخ انتهائها وتاريخ استلامها (تاريخ فاتورة الشراء إن اختيرت). رصيدها مجموع حركاتها في BatchMoves؛ البيع يأخذ من الأقرب انتهاءً (FEFO).", "", ""
End Sub

Private Sub CreateTable_BatchMoves()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "BatchMoves") Then Exit Sub
    AddField tdf, "MoveID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "BatchID", "LONG", 0, True, "", _
             "", "", "التشغيلة", ""
    AddField tdf, "MoveType", "TEXT", 10, True, "", _
             "In (""RECEIVE"",""SALE"",""RETURN"",""WRITE_OFF"",""ADJUST"",""TRANSFER"")", "النوع: استلام أو بيع أو مرتجع أو إتلاف أو تسوية أو نقل", "نوع الحركة", ""
    AddField tdf, "MoveDate", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الحركة", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             "<>0", "كمية الحركة لا تكون صفرًا", "الكمية (+ داخل، - خارج)", ""
    AddField tdf, "SalesDetailID", "LONG", 0, False, "", _
             "", "", "سطر فاتورة البيع", "بدون علاقة"
    AddField tdf, "ReturnDetailID", "LONG", 0, False, "", _
             "", "", "سطر مرتجع البيع", "بدون علاقة"
    AddField tdf, "StockDocumentID", "LONG", 0, False, "", _
             "", "", "سند الإتلاف", "بدون علاقة"
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "الموظف", "بدون علاقة"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "MoveID", True, True, False
    AddIndex tdf, "IX_SalesDetailID", "SalesDetailID", False, False, False
    AddIndex tdf, "IX_ReturnDetailID", "ReturnDetailID", False, False, False
    EndTable tdf, "حركات التشغيلات: حركة كمية على تشغيلة (docs/121): RECEIVE استلام (+)، SALE بيع بالأقرب انتهاءً (-، سطر فاتورة البيع)، RETURN مرتجع بيع (+، يعود لتشغيلة البيع)، WRITE_OFF إتلاف (-، سند الصرف لجهة الهالك)، ADJUST تسوية بسبب (±)، TRANSFER نقل لمخزن آخر (- ثم +). حركات البيع والمرتجع تكتبها SyncBatches بعد المستند، لا ترحيل البيع.", "", ""
End Sub

Private Sub CreateTable_LandedCosts()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "LandedCosts") Then Exit Sub
    AddField tdf, "LandedCostID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "CostNumber", "TEXT", 20, True, "", _
             "", "", "رقم المستند", ""
    AddField tdf, "CostDate", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ المستند (الترحيل)", ""
    AddField tdf, "PurchaseInvoiceID", "LONG", 0, True, "", _
             "", "", "فاتورة الشراء", ""
    AddField tdf, "SupplierID", "LONG", 0, True, "", _
             "", "", "مورد الخدمة", "الشاحن أو المخلّص أو الجمارك: يُضاف الإجمالي لرصيده"
    AddField tdf, "SupplierInvoiceNo", "TEXT", 30, False, "", _
             "", "", "رقم فاتورة مورد الخدمة", ""
    AddField tdf, "Method", "TEXT", 10, True, """VALUE""", _
             "In (""VALUE"",""QTY"")", "طريقة التوزيع: بالقيمة أو بالكمية", "طريقة التوزيع", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""POSTED"")", "الحالة: مسودة أو مُرحَّل", "الحالة", ""
    AddField tdf, "ChargesAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "التكاليف الموزَّعة", "مجموع التكاليف بعملة البرنامج"
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "ضريبة المدخلات", "ضريبة القيمة المضافة على الخدمة أو الاستيراد؛ لا تدخل في التكلفة"
    AddField tdf, "TotalAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الإجمالي المستحق للمورد", "التكاليف + الضريبة"
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "الموظف", "بدون علاقة"
    AddField tdf, "PostedAt", "DATETIME", 0, False, "", _
             "", "", "تاريخ الترحيل", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddField tdf, "CurrencyCode", "TEXT", 3, False, """SAR""", _
             "", "", "العملة", "فارغ = عملة البرنامج (Settings.CurrencyCode)"
    AddField tdf, "ExchangeRate", "RATE", 0, True, "1", _
             ">0", "المعامل يجب أن يكون أكبر من صفر", "معامل التحويل", "قيمة وحدة واحدة من العملة بعملة البرنامج"
    AddField tdf, "ForeignAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المبلغ بالعملة", "الإجمالي بعملة المستند (0 للمستندات القديمة)"
    AddIndex tdf, "PrimaryKey", "LandedCostID", True, True, False
    AddIndex tdf, "UX_CostNumber", "CostNumber", False, True, False
    AddIndex tdf, "IX_PurchaseInvoiceID", "PurchaseInvoiceID", False, False, False
    AddIndex tdf, "IX_CostDate", "CostDate", False, False, False
    EndTable tdf, "تكاليف الاستيراد: فاتورة مورد خدمة (الشحن أو الجمارك أو التخليص) على فاتورة شراء (docs/122): مسودة تُضاف إليها التكاليف، ثم «ترحيل» يوزّعها على أصناف الفاتورة بالقيمة أو بالكمية، فيرفع متوسط تكلفة ما بقي منها في المخزون ويحمّل نصيب ما بيع على تكلفة المبيعات، ويضيف الإجمالي لرصيد مورد الخدمة. القيد LANDED_COST.", "[TotalAmount]=[ChargesAmount]+[Tax]", "الإجمالي = التكاليف + الضريبة"
End Sub

Private Sub CreateTable_LandedCostCharges()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "LandedCostCharges") Then Exit Sub
    AddField tdf, "ChargeID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "LandedCostID", "LONG", 0, True, "", _
             "", "", "المستند", ""
    AddField tdf, "ChargeType", "TEXT", 10, True, "", _
             "In (""FREIGHT"",""CUSTOMS"",""CLEARANCE"",""INSURANCE"",""OTHER"")", "النوع: شحن أو جمارك أو تخليص أو تأمين أو أخرى", "نوع التكلفة", ""
    AddField tdf, "Description", "TEXT", 100, False, "", _
             "", "", "البيان", ""
    AddField tdf, "ForeignAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المبلغ بعملة المستند", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "مبلغ التكلفة أكبر من صفر", "المبلغ", ""
    AddIndex tdf, "PrimaryKey", "ChargeID", True, True, False
    AddIndex tdf, "IX_LandedCostID", "LandedCostID", False, False, False
    EndTable tdf, "بنود تكاليف الاستيراد: بند تكلفة في مستند تكاليف الاستيراد (docs/122): شحن أو جمارك أو تخليص أو تأمين أو غيرها، بعملة المستند وبعملة البرنامج.", "", ""
End Sub

Private Sub CreateTable_LandedCostLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "LandedCostLines") Then Exit Sub
    AddField tdf, "LineID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "LandedCostID", "LONG", 0, True, "", _
             "", "", "المستند", ""
    AddField tdf, "LineNumber", "INT", 0, True, "", _
             "", "", "رقم السطر", ""
    AddField tdf, "PurchaseDetailID", "LONG", 0, False, "", _
             "", "", "سطر فاتورة الشراء", "بدون علاقة"
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "الصنف", "بدون علاقة: حد الفهارس في جدول الأصناف"
    AddField tdf, "Pieces", "QTY", 0, True, "0", _
             "", "", "القطع المشتراة", ""
    AddField tdf, "LineValue", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "قيمة السطر", ""
    AddField tdf, "Allocated", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "نصيب السطر", ""
    AddField tdf, "OnHandQty", "QTY", 0, True, "0", _
             "", "", "الرصيد يوم الترحيل", ""
    AddField tdf, "StockPart", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "نصيب المخزون", ""
    AddField tdf, "CostPart", "MONEY", 0, True, "0", _
             "", "", "نصيب تكلفة المبيعات", ""
    AddField tdf, "AvgBefore", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "متوسط التكلفة قبل", ""
    AddField tdf, "AvgAfter", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "متوسط التكلفة بعد", ""
    AddIndex tdf, "PrimaryKey", "LineID", True, True, False
    AddIndex tdf, "IX_LandedCostID", "LandedCostID", False, False, False
    EndTable tdf, "توزيع تكاليف الاستيراد: نصيب كل سطر من أسطر فاتورة الشراء (أصناف تتابع المخزون) من التكاليف (docs/122): يُحسب في المسودة للعرض ويُثبت عند الترحيل مع الرصيد يومها ومتوسط التكلفة قبله وبعده؛ نصيب الرصيد يدخل المخزون ونصيب ما بيع يدخل تكلفة المبيعات.", "", ""
End Sub

Private Sub CreateTable_ProductComponents()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "ProductComponents") Then Exit Sub
    AddField tdf, "ComponentLineID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "الصنف المجمَّع", "بدون علاقة: حد الفهارس في جدول الأصناف"
    AddField tdf, "ComponentID", "LONG", 0, True, "", _
             "", "", "المكوّن", "صنف يتابع المخزون؛ بدون علاقة: حد الفهارس في جدول الأصناف"
    AddField tdf, "Quantity", "QTY", 0, True, "0", _
             ">0", "كمية المكوّن أكبر من صفر", "الكمية لقطعة واحدة", "بالوحدة الصغرى للمكوّن، وتقبل الكسور (كيلو، متر)"
    AddField tdf, "Notes", "TEXT", 100, False, "", _
             "", "", "ملاحظات", ""
    AddIndex tdf, "PrimaryKey", "ComponentLineID", True, True, False
    AddIndex tdf, "UX_ProductID_ComponentID", "ProductID,ComponentID", False, True, False
    EndTable tdf, "مكونات الأصناف: قائمة مكونات الصنف المجمَّع أو المصنَّع (docs/123): كل مكوّن وكميته لقطعة واحدة من الصنف بالوحدة الصغرى. أمر التجميع يصرف المكونات بهذه الكميات ويستلم الصنف بمجموع تكلفتها.", "", ""
End Sub

Private Sub CreateTable_AssemblyOrders()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "AssemblyOrders") Then Exit Sub
    AddField tdf, "AssemblyID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "AssemblyNumber", "TEXT", 20, True, "", _
             "", "", "رقم الأمر", ""
    AddField tdf, "AssemblyDate", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الأمر (الترحيل)", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "الصنف المجمَّع", "بدون علاقة: حد الفهارس في جدول الأصناف (حركاته تحميه من الحذف)"
    AddField tdf, "Quantity", "QTY", 0, True, "0", _
             ">0", "الكمية المطلوب تجميعها أكبر من صفر", "الكمية المجمَّعة", ""
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "المخزن", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""POSTED"")", "الحالة: مسودة أو مُرحَّل", "الحالة", ""
    AddField tdf, "ComponentsCost", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "تكلفة المكونات", "مجموع تكلفة المكونات المصروفة يوم الترحيل"
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "تكلفة القطعة", "تكلفة المكونات / الكمية (4 منازل): تكلفة استلام الصنف"
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "الموظف", "بدون علاقة"
    AddField tdf, "PostedAt", "DATETIME", 0, False, "", _
             "", "", "تاريخ الترحيل", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "AssemblyID", True, True, False
    AddIndex tdf, "UX_AssemblyNumber", "AssemblyNumber", False, True, False
    AddIndex tdf, "IX_ProductID", "ProductID", False, False, False
    AddIndex tdf, "IX_AssemblyDate", "AssemblyDate", False, False, False
    EndTable tdf, "أوامر التجميع: أمر تجميع أو تصنيع بسيط (docs/123): مسودة لصنف وكمية ومخزن، أسطرها من قائمة مكوناته؛ «الترحيل» يصرف المكونات من المخزن بمتوسط تكلفتها ويستلم الصنف فيه بمجموعها، فتبقى قيمة المخزن كما هي ولا قيد له.", "", ""
End Sub

Private Sub CreateTable_AssemblyLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "AssemblyLines") Then Exit Sub
    AddField tdf, "LineID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "AssemblyID", "LONG", 0, True, "", _
             "", "", "الأمر", ""
    AddField tdf, "LineNumber", "INT", 0, True, "", _
             "", "", "رقم السطر", ""
    AddField tdf, "ComponentID", "LONG", 0, True, "", _
             "", "", "المكوّن", "بدون علاقة: حد الفهارس في جدول الأصناف"
    AddField tdf, "QtyPer", "QTY", 0, True, "0", _
             "", "", "الكمية لقطعة واحدة", ""
    AddField tdf, "Quantity", "QTY", 0, True, "0", _
             "", "", "الكمية المصروفة", ""
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "متوسط التكلفة يوم الترحيل", ""
    AddField tdf, "LineCost", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "تكلفة السطر", ""
    AddIndex tdf, "PrimaryKey", "LineID", True, True, False
    AddIndex tdf, "IX_AssemblyID", "AssemblyID", False, False, False
    EndTable tdf, "مكونات أمر التجميع: المكونات التي يصرفها أمر التجميع (docs/123): تُبنى من قائمة مكونات الصنف ما دام الأمر مسودة، وتُثبت عند الترحيل بمتوسط تكلفة كل مكوّن يومها.", "", ""
End Sub

Private Sub CreateTable_EmployeeDocuments()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "EmployeeDocuments") Then Exit Sub
    AddField tdf, "DocumentID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", "بدون علاقة: يُبقي فهارس جدول الموظفين (28 من 32) للوحدات التالية"
    AddField tdf, "DocType", "TEXT", 15, True, "", _
             "In (""IQAMA"",""NATIONAL_ID"",""PASSPORT"",""WORK_PERMIT"",""HEALTH_CARD"",""DRIVING"",""OTHER"")", "النوع: إقامة، هوية وطنية، جواز سفر، رخصة عمل، شهادة صحية، رخصة قيادة، أخرى", "نوع الوثيقة", ""
    AddField tdf, "DocNumber", "TEXT", 30, True, "", _
             "", "", "رقم الوثيقة", ""
    AddField tdf, "IssueDate", "DATE", 0, False, "", _
             "", "", "تاريخ الإصدار", ""
    AddField tdf, "ExpiryDate", "DATE", 0, False, "", _
             "", "", "تاريخ الانتهاء", "فارغ = لا تنتهي"
    AddField tdf, "IssuePlace", "TEXT", 50, False, "", _
             "", "", "جهة الإصدار", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "DocumentID", True, True, False
    AddIndex tdf, "UX_EmployeeID_DocType_DocNumber", "EmployeeID,DocType,DocNumber", False, True, False
    AddIndex tdf, "IX_ExpiryDate", "ExpiryDate", False, False, False
    EndTable tdf, "وثائق الموظفين: هوية الموظف أو إقامته أو جوازه أو رخصه (docs/124): الرقم وتاريخ الإصدار والانتهاء، وينبّه البرنامج قبل انتهائها بأيام التنبيه في الإعدادات.", "", ""
End Sub

Private Sub CreateTable_EmployeeContracts()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "EmployeeContracts") Then Exit Sub
    AddField tdf, "ContractID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "ContractNumber", "TEXT", 20, True, "", _
             "", "", "رقم العقد", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", "بدون علاقة: يُبقي فهارس جدول الموظفين (28 من 32) للوحدات التالية"
    AddField tdf, "ContractType", "TEXT", 10, True, """FIXED""", _
             "In (""FIXED"",""OPEN"")", "FIXED = محدد المدة، OPEN = غير محدد المدة", "نوع العقد", ""
    AddField tdf, "StartDate", "DATE", 0, True, "Date()", _
             "", "", "بداية العقد", ""
    AddField tdf, "EndDate", "DATE", 0, False, "", _
             "", "", "نهاية العقد", "لازمة للعقد محدد المدة"
    AddField tdf, "ProbationDays", "INT", 0, True, "90", _
             ">=0 And <=365", "من 0 إلى 365 يومًا", "فترة التجربة (أيام)", ""
    AddField tdf, "JobTitle", "TEXT", 50, False, "", _
             "", "", "المسمى الوظيفي", ""
    AddField tdf, "BasicSalary", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الراتب الأساسي", ""
    AddField tdf, "HousingAllowance", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "بدل السكن", ""
    AddField tdf, "TransportAllowance", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "بدل النقل", ""
    AddField tdf, "OtherAllowance", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "بدلات أخرى", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""ACTIVE"",""ENDED"")", "الحالة: مسودة أو ساري أو منتهٍ", "الحالة", ""
    AddField tdf, "ActivatedAt", "DATETIME", 0, False, "", _
             "", "", "تاريخ التفعيل", ""
    AddField tdf, "EndedOn", "DATE", 0, False, "", _
             "", "", "تاريخ إنهاء العقد", ""
    AddField tdf, "EndReason", "TEXT", 100, False, "", _
             "", "", "سبب الإنهاء", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "RecordedBy", "LONG", 0, False, "", _
             "", "", "سجّله", "بدون علاقة"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "ContractID", True, True, False
    AddIndex tdf, "UX_ContractNumber", "ContractNumber", False, True, False
    AddIndex tdf, "IX_EmployeeID", "EmployeeID", False, False, False
    EndTable tdf, "عقود الموظفين: عقد عمل الموظف (docs/124): محدد المدة أو غير محدد، بدايته ونهايته وفترة التجربة والمسمى والراتب والبدلات. المسودة تُفعَّل فيصبح العقد ساريًا، ويُنقل راتبه وبدلاته إلى بيانات الموظف (مسير الرواتب)، وينتهي العقد الساري قبله (تجديد)؛ ثم يُنهى العقد بتاريخ وسبب.", "", ""
End Sub

Private Sub CreateTable_Attendance()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Attendance") Then Exit Sub
    AddField tdf, "AttendanceID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", "بدون علاقة: يُبقي فهارس جدول الموظفين (28 من 32) للوحدات التالية"
    AddField tdf, "WorkDate", "DATE", 0, True, "Date()", _
             "", "", "اليوم", ""
    AddField tdf, "Status", "TEXT", 10, True, """PRESENT""", _
             "In (""PRESENT"",""ABSENT"",""LEAVE"")", "الحالة: حاضر أو غائب أو إجازة", "حالة اليوم", ""
    AddField tdf, "CheckIn", "DATETIME", 0, False, "", _
             "", "", "وقت الحضور", ""
    AddField tdf, "CheckOut", "DATETIME", 0, False, "", _
             "", "", "وقت الانصراف", ""
    AddField tdf, "WorkedMinutes", "INT", 0, True, "0", _
             "", "", "دقائق العمل", ""
    AddField tdf, "LateMinutes", "INT", 0, True, "0", _
             "", "", "دقائق التأخير", ""
    AddField tdf, "EarlyMinutes", "INT", 0, True, "0", _
             "", "", "دقائق الانصراف المبكر", ""
    AddField tdf, "OvertimeMinutes", "INT", 0, True, "0", _
             "", "", "دقائق العمل الإضافي", ""
    AddField tdf, "Source", "TEXT", 10, True, """MANUAL""", _
             "In (""SELF"",""MANUAL"")", "SELF = الموظف بنفسه، MANUAL = مسؤول الموارد البشرية", "طريقة التسجيل", ""
    AddField tdf, "Notes", "TEXT", 100, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "RecordedBy", "LONG", 0, False, "", _
             "", "", "سجّله", "بدون علاقة"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "AttendanceID", True, True, False
    AddIndex tdf, "UX_EmployeeID_WorkDate", "EmployeeID,WorkDate", False, True, False
    AddIndex tdf, "IX_WorkDate", "WorkDate", False, False, False
    EndTable tdf, "الحضور والانصراف: يوم عمل الموظف (docs/124): حاضر بوقتي الحضور والانصراف، أو غائب، أو إجازة. دقائق العمل والتأخير والانصراف المبكر والعمل الإضافي تُحسب عند الحفظ من الدوام وسماح التأخير في الإعدادات. سجل واحد للموظف في اليوم.", "", ""
End Sub

Private Sub CreateTable_ApprovalRules()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "ApprovalRules") Then Exit Sub
    AddField tdf, "RuleID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "DocType", "TEXT", 15, True, "", _
             "In (""PURCHASE_ORDER"",""DISCOUNT"",""EXPENSE"")", "النوع: أمر شراء، أو خصم، أو مصروف", "نوع الطلب", ""
    AddField tdf, "LevelNo", "INT", 0, True, "1", _
             ">=1 And <=9", "المستوى من 1 إلى 9", "المستوى", ""
    AddField tdf, "MinAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "يلزم من مبلغ", "المستوى يلزم الطلب الذي مبلغه لا يقل عن هذا الحد (للخصم: قيمة الخصم)"
    AddField tdf, "RoleID", "LONG", 0, True, "", _
             "", "", "دور المعتمِد", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddField tdf, "Notes", "TEXT", 100, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "RuleID", True, True, False
    AddIndex tdf, "UX_DocType_LevelNo", "DocType,LevelNo", False, True, False
    EndTable tdf, "مستويات الاعتماد: مستويات اعتماد كل نوع (docs/125): أمر الشراء، والخصم فوق حد المستخدم، والمصروف. يلزم المستوى طلبًا مبلغه لا يقل عن حده، ويعتمده مستخدم من دوره؛ وتُعتمد المستويات اللازمة بترتيب رقمها.", "", ""
End Sub

Private Sub CreateTable_ApprovalRequests()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "ApprovalRequests") Then Exit Sub
    AddField tdf, "RequestID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "RequestNumber", "TEXT", 20, True, "", _
             "", "", "رقم الطلب", ""
    AddField tdf, "DocType", "TEXT", 15, True, "", _
             "In (""PURCHASE_ORDER"",""DISCOUNT"",""EXPENSE"")", "النوع: أمر شراء، أو خصم، أو مصروف", "نوع الطلب", ""
    AddField tdf, "DocID", "LONG", 0, False, "", _
             "", "", "المستند", "أمر الشراء (PurchaseOrderID)؛ فارغ للخصم والمصروف، فالمستند لم يُحفظ بعد"
    AddField tdf, "DocNumber", "TEXT", 20, False, "", _
             "", "", "رقم المستند", "رقم أمر الشراء"
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المبلغ", "مبلغ أمر الشراء أو المصروف، أو قيمة الخصم"
    AddField tdf, "DiscountPercent", "RATE", 0, True, "0", _
             ">=0 And <=1", "من 0 إلى 100%", "نسبة الخصم", ""
    AddField tdf, "CustomerID", "LONG", 0, False, "", _
             "", "", "العميل", "بدون علاقة؛ للخصم، فارغ = أي عميل"
    AddField tdf, "ExpenseTypeID", "LONG", 0, False, "", _
             "", "", "نوع المصروف", "بدون علاقة؛ للمصروف"
    AddField tdf, "Description", "TEXT", 255, False, "", _
             "", "", "البيان", ""
    AddField tdf, "Status", "TEXT", 10, True, """PENDING""", _
             "In (""PENDING"",""APPROVED"",""REJECTED"",""CANCELLED"",""USED"")", "الحالة: معلّق، معتمد، مرفوض، ملغى، مستعمل", "الحالة", ""
    AddField tdf, "CurrentLevel", "INT", 0, True, "1", _
             "", "", "المستوى الحالي (0 = بلا انتظار)", ""
    AddField tdf, "LevelCount", "INT", 0, True, "1", _
             "", "", "عدد المستويات", ""
    AddField tdf, "RequestedBy", "LONG", 0, True, "", _
             "", "", "صاحب الطلب", "بدون علاقة: حد فهارس جدول الموظفين"
    AddField tdf, "RequestedAt", "DATETIME", 0, True, "Now()", _
             "", "", "وقت الطلب", ""
    AddField tdf, "DecidedAt", "DATETIME", 0, False, "", _
             "", "", "وقت القرار الأخير", ""
    AddField tdf, "UsedDocNumber", "TEXT", 20, False, "", _
             "", "", "استُعمل في", "رقم الفاتورة أو السند أو أمر الشراء الذي استعمل الاعتماد"
    AddField tdf, "UsedAt", "DATETIME", 0, False, "", _
             "", "", "وقت الاستعمال", ""
    AddIndex tdf, "PrimaryKey", "RequestID", True, True, False
    AddIndex tdf, "UX_RequestNumber", "RequestNumber", False, True, False
    AddIndex tdf, "IX_Status", "Status", False, False, False
    AddIndex tdf, "IX_RequestedBy", "RequestedBy", False, False, False
    EndTable tdf, "طلبات الاعتماد: طلب اعتماد (docs/125) ينشئه البرنامج حين يحتاج أمر الشراء أو الخصم أو المصروف اعتمادًا: معلّق حتى تعتمده المستويات اللازمة بالترتيب فيصبح معتمدًا، أو يرفضه أحدها، أو يلغيه صاحبه؛ والمعتمد يُستعمل مرة واحدة في المستند الذي طُلب له.", "", ""
End Sub

Private Sub CreateTable_ApprovalSteps()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "ApprovalSteps") Then Exit Sub
    AddField tdf, "StepID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "RequestID", "LONG", 0, True, "", _
             "", "", "الطلب", ""
    AddField tdf, "LevelNo", "INT", 0, True, "1", _
             "", "", "المستوى", ""
    AddField tdf, "RoleID", "LONG", 0, True, "", _
             "", "", "دور المعتمِد", ""
    AddField tdf, "Decision", "TEXT", 10, True, """PENDING""", _
             "In (""PENDING"",""APPROVED"",""REJECTED"")", "القرار: معلّق، معتمد، مرفوض", "القرار", ""
    AddField tdf, "DecidedBy", "LONG", 0, False, "", _
             "", "", "قرره", "بدون علاقة"
    AddField tdf, "DecidedAt", "DATETIME", 0, False, "", _
             "", "", "وقت القرار", ""
    AddField tdf, "Comment", "TEXT", 255, False, "", _
             "", "", "التعليق", ""
    AddIndex tdf, "PrimaryKey", "StepID", True, True, False
    AddIndex tdf, "UX_RequestID_LevelNo", "RequestID,LevelNo", False, True, False
    EndTable tdf, "مستويات طلب الاعتماد: مستويات طلب الاعتماد اللازمة يوم الطلب (docs/125)، بدور كل مستوى وقراره: معلّق أو معتمد أو مرفوض، ومن قرره ومتى وتعليقه.", "", ""
End Sub

Private Sub CreateTable_Attachments()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Attachments") Then Exit Sub
    AddField tdf, "AttachmentID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "DocType", "TEXT", 15, True, "", _
             "In (""PURCHASE"",""SALE"",""PURCHASE_ORDER"",""EXPENSE"",""CASH_VOUCHER"",""CHEQUE"",""MANUAL_ENTRY"",""ASSET"",""CONTRACT"",""EMPLOYEE"",""CUSTOMER"",""SUPPLIER"")", "نوع المستند غير معروف", "نوع المستند", ""
    AddField tdf, "DocID", "LONG", 0, True, "", _
             "", "", "المستند", "الرقم الداخلي للمستند أو السجل في جدوله؛ بدون علاقة (أكثر من جدول)"
    AddField tdf, "DocNumber", "TEXT", 30, False, "", _
             "", "", "رقم المستند", "رقم المستند يوم الإرفاق؛ فارغ للعميل والمورد والموظف (يظهر اسمه)"
    AddField tdf, "FileName", "TEXT", 255, True, "", _
             "", "", "اسم الملف", ""
    AddField tdf, "FileExt", "TEXT", 10, True, "", _
             "", "", "امتداد الملف", ""
    AddField tdf, "FileSize", "LONG", 0, True, "0", _
             ">0", "الملف فارغ", "حجم الملف (بايت)", ""
    AddField tdf, "FileData", "MEMO", 0, False, "", _
             "", "", "محتوى الملف", ""
    AddField tdf, "Description", "TEXT", 255, False, "", _
             "", "", "الوصف", ""
    AddField tdf, "CreatedBy", "LONG", 0, True, "", _
             "", "", "أضافه", "بدون علاقة: حد فهارس جدول الموظفين"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "وقت الإرفاق", ""
    AddIndex tdf, "PrimaryKey", "AttachmentID", True, True, False
    AddIndex tdf, "IX_DocType_DocID", "DocType,DocID", False, False, False
    AddIndex tdf, "IX_CreatedAt", "CreatedAt", False, False, False
    EndTable tdf, "المرفقات: ملف مرفق بمستند أو سجل (docs/126): صورة فاتورة المورد، والعقد، والشيك... يُحفظ داخل قاعدة البيانات نصًّا بترميز Base64 فيراه Access والويب وSQL Server معًا؛ بنوع المستند ورقمه الداخلي، وتبقى بعد حذف المستند برقمه المحفوظ.", "", ""
End Sub

Private Sub CreateTable_MessageTemplates()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "MessageTemplates") Then Exit Sub
    AddField tdf, "MessageKind", "TEXT", 20, True, "", _
             "In (""INVOICE"",""REMINDER"",""ORDER_READY"")", "نوع الرسالة غير معروف", "نوع الرسالة", ""
    AddField tdf, "TemplateText", "TEXT", 255, True, "", _
             "", "", "نص القالب", ""
    AddIndex tdf, "PrimaryKey", "MessageKind", True, True, False
    EndTable tdf, "قوالب الرسائل: نص كل نوع من رسائل العملاء (docs/127) بالرموز {CUSTOMER} و{STORE} و{NUMBER} و{DATE} و{AMOUNT} و{BALANCE} و{CURRENCY}؛ يغيّره من يملك صلاحية الإعدادات.", "", ""
End Sub

Private Sub CreateTable_Messages()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Messages") Then Exit Sub
    AddField tdf, "MessageID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "MessageKind", "TEXT", 20, True, "", _
             "In (""INVOICE"",""REMINDER"",""ORDER_READY"",""CUSTOM"")", "نوع الرسالة غير معروف", "نوع الرسالة", ""
    AddField tdf, "Channel", "TEXT", 10, True, "", _
             "In (""SMS"",""WHATSAPP"")", "القناة: SMS أو WHATSAPP", "القناة", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "", _
             "", "", "العميل", ""
    AddField tdf, "DocID", "LONG", 0, False, "", _
             "", "", "المستند", "الفاتورة أو الطلبية؛ بدون علاقة (جدولان)؛ فارغ للتذكير والرسالة الحرة"
    AddField tdf, "DocNumber", "TEXT", 30, False, "", _
             "", "", "رقم المستند", ""
    AddField tdf, "Phone", "TEXT", 20, True, "", _
             "", "", "رقم الجوال", "أرقام فقط بمفتاح الدولة، مثل 9665xxxxxxxx"
    AddField tdf, "MessageText", "MEMO", 0, False, "", _
             "", "", "نص الرسالة", ""
    AddField tdf, "Status", "TEXT", 10, True, """PENDING""", _
             "In (""PENDING"",""SENT"",""FAILED"",""CANCELLED"")", "الحالة غير معروفة", "الحالة", ""
    AddField tdf, "Attempts", "INT", 0, True, "0", _
             "", "", "محاولات الإرسال", ""
    AddField tdf, "LastError", "TEXT", 255, False, "", _
             "", "", "آخر خطأ", ""
    AddField tdf, "CreatedBy", "LONG", 0, True, "", _
             "", "", "أضافها", "بدون علاقة: حد فهارس جدول الموظفين"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "وقت الإضافة", ""
    AddField tdf, "SentBy", "LONG", 0, False, "", _
             "", "", "أرسلها", ""
    AddField tdf, "SentAt", "DATETIME", 0, False, "", _
             "", "", "وقت الإرسال", ""
    AddIndex tdf, "PrimaryKey", "MessageID", True, True, False
    AddIndex tdf, "IX_Status", "Status", False, False, False
    AddIndex tdf, "IX_MessageKind_DocID", "MessageKind,DocID", False, False, False
    AddIndex tdf, "IX_CreatedAt", "CreatedAt", False, False, False
    EndTable tdf, "الرسائل: رسالة نصية أو واتساب لعميل (docs/127): فاتورة بيع، أو تذكير بالسداد، أو جاهزية طلبية، أو رسالة حرة؛ تُضاف بانتظار الإرسال بنصها النهائي ورقم الجوال الدولي، ثم تُرسل عبر البوابة أو برابط محادثة واتساب، أو تفشل فتُعاد، أو تُلغى.", "", ""
End Sub

Private Sub CreateTable_SerialRepairs()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SerialRepairs") Then Exit Sub
    AddField tdf, "RepairID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "RepairNumber", "TEXT", 20, True, "", _
             "", "", "رقم الطلب", ""
    AddField tdf, "SerialID", "LONG", 0, True, "", _
             "", "", "الرقم التسلسلي", ""
    AddField tdf, "ReceivedDate", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الاستلام", ""
    AddField tdf, "Problem", "TEXT", 255, True, "", _
             "", "", "العطل", ""
    AddField tdf, "InWarranty", "BOOL", 0, False, "False", _
             "", "", "داخل الضمان", ""
    AddField tdf, "Status", "TEXT", 10, True, """OPEN""", _
             "In (""OPEN"",""DONE"",""DELIVERED"")", "الحالة: مفتوح أو تم أو سُلِّم", "الحالة", ""
    AddField tdf, "Result", "TEXT", 255, False, "", _
             "", "", "النتيجة", ""
    AddField tdf, "Cost", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "التكلفة", ""
    AddField tdf, "DoneDate", "DATETIME", 0, False, "", _
             "", "", "تاريخ الإنهاء", ""
    AddField tdf, "DeliveredDate", "DATETIME", 0, False, "", _
             "", "", "تاريخ التسليم", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "الموظف", "بدون علاقة"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "RepairID", True, True, False
    AddIndex tdf, "UX_RepairNumber", "RepairNumber", False, True, False
    AddIndex tdf, "IX_SerialID", "SerialID", False, False, False
    EndTable tdf, "طلبات الصيانة: قطعة برقمها التسلسلي جاءت للصيانة (docs/119): داخل الضمان أو خارجه يوم الاستلام، والعطل، ثم النتيجة والتكلفة عند الإنهاء، ثم التسليم للعميل. التكلفة خارج الضمان تُحصَّل بفاتورة بيع لصنف خدمة.", "", ""
End Sub

Private Sub CreateTable_GiftCards()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "GiftCards") Then Exit Sub
    AddField tdf, "GiftCardID", "AUTO", 0, False, "", _
             "", "", "رقم البطاقة", ""
    AddField tdf, "CardCode", "TEXT", 20, True, "", _
             "", "", "كود البطاقة", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "", _
             "", "", "عميل البطاقة", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "قيمة البطاقة يجب أن تكون أكبر من صفر", "قيمة البطاقة", ""
    AddField tdf, "HolderName", "TEXT", 100, False, "", _
             "", "", "اسم صاحب البطاقة", ""
    AddField tdf, "PaymentID", "LONG", 0, False, "", _
             "", "", "سند القبض", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "الموظف", "بدون علاقة"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "GiftCardID", True, True, False
    AddIndex tdf, "UX_CardCode", "CardCode", False, True, False
    AddIndex tdf, "UX_CustomerID", "CustomerID", False, True, False
    EndTable tdf, "بطاقات الهدايا: بطاقة هدية مسبقة الدفع (docs/118): تُباع بسند قبض نقدي على عميل خاص بالبطاقة (اسمه كود البطاقة)، فرصيدها = الرصيد الدائن لذلك العميل؛ تُستعمل في نقطة البيع ببيع آجل على عميل البطاقة، حتى ينفد رصيدها.", "", ""
End Sub

Private Sub CreateTable_SupplierAllocations()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SupplierAllocations") Then Exit Sub
    AddField tdf, "AllocationID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "PaymentID", "LONG", 0, True, "", _
             "", "", "سند الصرف", ""
    AddField tdf, "PurchaseInvoiceID", "LONG", 0, True, "", _
             "", "", "الفاتورة", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "المبلغ يجب أن يكون أكبر من صفر", "المبلغ", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "AllocationID", True, True, False
    AddIndex tdf, "UX_PaymentID_PurchaseInvoiceID", "PaymentID,PurchaseInvoiceID", False, True, False
    AddIndex tdf, "IX_PurchaseInvoiceID", "PurchaseInvoiceID", False, False, False
    EndTable tdf, "ربط سندات الصرف بفواتير الشراء: كم من سند الصرف سدّد كل فاتورة شراء آجلة. ما لا يُربط بفاتورة يسدد أقدم الفواتير استحقاقًا.", "", ""
End Sub

Private Sub CreateTable_ExpenseTypes()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "ExpenseTypes") Then Exit Sub
    AddField tdf, "ExpenseTypeID", "AUTO", 0, False, "", _
             "", "", "رقم النوع", ""
    AddField tdf, "ExpenseTypeName", "TEXT", 50, True, "", _
             "", "", "نوع المصروف", ""
    AddField tdf, "ExpenseTypeNameEn", "TEXT", 50, False, "", _
             "", "", "الاسم بالإنجليزية", "يظهر في الواجهة الإنجليزية"
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddIndex tdf, "PrimaryKey", "ExpenseTypeID", True, True, False
    AddIndex tdf, "UX_ExpenseTypeName", "ExpenseTypeName", False, True, False
    EndTable tdf, "أنواع المصروفات: قائمة ثابتة لأنواع المصروفات لضمان دقة التقارير المجمّعة.", "", ""
End Sub

Private Sub CreateTable_Expenses()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Expenses") Then Exit Sub
    AddField tdf, "ExpenseID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "ExpenseNumber", "TEXT", 20, True, "", _
             "", "", "رقم المصروف", ""
    AddField tdf, "ExpenseDate", "DATE", 0, True, "Date()", _
             "", "", "تاريخ المصروف", ""
    AddField tdf, "ExpenseTypeID", "LONG", 0, True, "", _
             "", "", "نوع المصروف", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "المبلغ يجب أن يكون أكبر من صفر", "المبلغ قبل الضريبة", ""
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "ضريبة المدخلات", "فقط إذا كانت لدى المحل فاتورة ضريبية بالمصروف"
    AddField tdf, "TotalAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الإجمالي", ""
    AddField tdf, "PaymentMethodID", "LONG", 0, False, "", _
             "", "", "طريقة الدفع", ""
    AddField tdf, "SupplierInvoiceRef", "TEXT", 30, False, "", _
             "", "", "رقم فاتورة المصروف", ""
    AddField tdf, "Description", "TEXT", 255, False, "", _
             "", "", "الوصف", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "صُرف من صندوق", "المصروف النقدي يخرج من هذا الصندوق؛ فارغ = لم يُدفع من صندوق"
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "البنك", "المبلغ المحوَّل بنكيًا يُقيَّد في حساب هذا البنك"
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "مركز التكلفة", ""
    AddField tdf, "RecurringID", "LONG", 0, False, "", _
             "", "", "من مصروف متكرر", "أنشأه البرنامج من المصروف المتكرر بتاريخ استحقاقه"
    AddField tdf, "CurrencyCode", "TEXT", 3, False, """SAR""", _
             "", "", "العملة", "فارغ = عملة البرنامج (Settings.CurrencyCode)"
    AddField tdf, "ExchangeRate", "RATE", 0, True, "1", _
             ">0", "المعامل يجب أن يكون أكبر من صفر", "معامل التحويل", "قيمة وحدة واحدة من العملة بعملة البرنامج"
    AddField tdf, "ForeignAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المبلغ بالعملة (بدون الضريبة)", "الإجمالي بعملة المستند (0 للمستندات القديمة)"
    AddField tdf, "ForeignTax", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الضريبة بالعملة", ""
    AddIndex tdf, "PrimaryKey", "ExpenseID", True, True, False
    AddIndex tdf, "UX_ExpenseNumber", "ExpenseNumber", False, True, False
    AddIndex tdf, "IX_ExpenseDate", "ExpenseDate", False, False, False
    EndTable tdf, "المصروفات: مصروفات المحل التشغيلية؛ المبلغ بدون ضريبة والضريبة منفصلة (ضريبة مدخلات).", "[TotalAmount]=[Amount]+[Tax]", "الإجمالي = المبلغ + الضريبة"
End Sub

Private Sub CreateTable_RecurringExpenses()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "RecurringExpenses") Then Exit Sub
    AddField tdf, "RecurringID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "RecurringName", "TEXT", 100, True, "", _
             "", "", "اسم المصروف", ""
    AddField tdf, "ExpenseTypeID", "LONG", 0, True, "", _
             "", "", "نوع المصروف", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "المبلغ يجب أن يكون أكبر من صفر", "المبلغ قبل الضريبة", ""
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "ضريبة المدخلات", ""
    AddField tdf, "PaymentMethodID", "LONG", 0, True, "", _
             "", "", "طريقة الدفع", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "من صندوق", "للدفع النقدي؛ فارغ = صندوق من يُنشئ المصروف"
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "من بنك", "للتحويل البنكي؛ فارغ = البنك الافتراضي"
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "مركز التكلفة", ""
    AddField tdf, "Frequency", "TEXT", 10, True, """MONTHLY""", _
             "In (""MONTHLY"",""QUARTERLY"",""YEARLY"")", "MONTHLY = شهري، QUARTERLY = كل 3 أشهر، YEARLY = سنوي", "التكرار", ""
    AddField tdf, "DueDay", "INT", 0, True, "1", _
             "Between 1 And 28", "يوم الاستحقاق من 1 إلى 28", "يوم الاستحقاق", ""
    AddField tdf, "StartDate", "DATE", 0, True, "Date()", _
             "", "", "يبدأ من", ""
    AddField tdf, "EndDate", "DATE", 0, False, "", _
             "", "", "ينتهي في", ""
    AddField tdf, "NextDueDate", "DATE", 0, False, "", _
             "", "", "الاستحقاق التالي", ""
    AddField tdf, "LastCreatedDate", "DATE", 0, False, "", _
             "", "", "آخر مصروف أُنشئ", ""
    AddField tdf, "Description", "TEXT", 255, False, "", _
             "", "", "الوصف", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "RecurringID", True, True, False
    AddIndex tdf, "UX_RecurringName", "RecurringName", False, True, False
    AddIndex tdf, "IX_NextDueDate", "NextDueDate", False, False, False
    EndTable tdf, "المصروفات المتكررة: مصروف ثابت يتكرر (الإيجار، الكهرباء، الاشتراكات): يُنشئ البرنامج المصروف في تاريخ استحقاقه، مرة واحدة لكل تاريخ.", "", ""
End Sub

Private Sub CreateTable_CashVouchers()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "CashVouchers") Then Exit Sub
    AddField tdf, "CashVoucherID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "VoucherNumber", "TEXT", 20, True, "", _
             "", "", "رقم السند", ""
    AddField tdf, "VoucherDate", "DATETIME", 0, True, "Now()", _
             "", "", "التاريخ", ""
    AddField tdf, "VoucherType", "TEXT", 10, True, "", _
             "In (""IN"",""OUT"",""TRANSFER"")", "IN = قبض، OUT = صرف، TRANSFER = تحويل بين صندوقين", "نوع السند", ""
    AddField tdf, "CashBoxID", "LONG", 0, True, "", _
             "", "", "الصندوق", "القبض يدخله، والصرف والتحويل يخرجان منه"
    AddField tdf, "ToCashBoxID", "LONG", 0, False, "", _
             "", "", "إلى صندوق", "للتحويل فقط"
    AddField tdf, "Category", "TEXT", 10, True, """OTHER""", _
             "In (""OTHER"",""OWNER"",""EXPENSE"",""ADVANCE"",""SHORTAGE"",""OVERAGE"",""TRANSFER"",""COMMISSION"")", "اختر البند من القائمة", "البند", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "المبلغ يجب أن يكون أكبر من صفر", "المبلغ", ""
    AddField tdf, "PartyName", "TEXT", 100, False, "", _
             "", "", "المستلم / المسلِّم", ""
    AddField tdf, "Description", "TEXT", 255, False, "", _
             "", "", "البيان", ""
    AddField tdf, "ExpenseID", "LONG", 0, False, "", _
             "", "", "المصروف المسجَّل", "صرف بند مصروف يسجل مصروفًا بنفس المبلغ في المصروفات"
    AddField tdf, "ClosingID", "LONG", 0, False, "", _
             "", "", "تصفية الكاشير", ""
    AddField tdf, "AdvanceEmployeeID", "LONG", 0, False, "", _
             "", "", "الموظف صاحب السلفة", "سلفة موظف (صرف) أو سدادها نقدًا (قبض)"
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "مركز التكلفة", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "الموظف", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddField tdf, "SalesRepID", "LONG", 0, False, "", _
             "", "", "المندوب", "صرف عمولة المندوب"
    AddField tdf, "InTransit", "BOOL", 0, False, "False", _
             "", "", "بانتظار الاستلام (يدخل الصندوق المستلم عند تأكيد استلامه)", ""
    AddField tdf, "ReceivedAt", "DATETIME", 0, False, "", _
             "", "", "تاريخ الاستلام", ""
    AddField tdf, "ReceivedByID", "LONG", 0, False, "", _
             "", "", "استلمه", ""
    AddIndex tdf, "PrimaryKey", "CashVoucherID", True, True, False
    AddIndex tdf, "UX_VoucherNumber", "VoucherNumber", False, True, False
    AddIndex tdf, "IX_VoucherDate", "VoucherDate", False, False, False
    AddIndex tdf, "IX_CashBoxID", "CashBoxID", False, False, False
    EndTable tdf, "سندات النقدية: قبض نقدية لصندوق، أو صرف منه، أو تحويل بين صندوقين (ومنها ترحيل يومية الكاشير).", "[VoucherType]<>""TRANSFER"" Or ([ToCashBoxID] Is Not Null And [ToCashBoxID]<>[CashBoxID])", "التحويل يحتاج صندوقًا آخر غير صندوق الصرف"
End Sub

Private Sub CreateTable_CashClosings()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "CashClosings") Then Exit Sub
    AddField tdf, "ClosingID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "ClosingNumber", "TEXT", 20, True, "", _
             "", "", "رقم التصفية", ""
    AddField tdf, "ClosingDate", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ التصفية", ""
    AddField tdf, "CashBoxID", "LONG", 0, True, "", _
             "", "", "الصندوق", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "أجراها", ""
    AddField tdf, "PeriodStart", "DATETIME", 0, False, "", _
             "", "", "من (آخر تصفية)", ""
    AddField tdf, "OpeningBalance", "MONEY", 0, True, "0", _
             "", "", "رصيد البداية", ""
    AddField tdf, "CashIn", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المقبوضات", ""
    AddField tdf, "CashOut", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المدفوعات", ""
    AddField tdf, "ExpectedBalance", "MONEY", 0, True, "0", _
             "", "", "الرصيد الدفتري", ""
    AddField tdf, "CountedAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "النقدية الفعلية", ""
    AddField tdf, "Difference", "MONEY", 0, True, "0", _
             "", "", "الفرق", "سالب = عجز، موجب = زيادة"
    AddField tdf, "Destination", "TEXT", 10, True, """MAIN""", _
             "In (""MAIN"",""OWNER"",""KEEP"")", "MAIN = الخزينة الرئيسية، OWNER = تسوية مع المالك، KEEP = يبقى في الصندوق", "الترحيل إلى", ""
    AddField tdf, "ToCashBoxID", "LONG", 0, False, "", _
             "", "", "الخزينة المستلمة", ""
    AddField tdf, "TransferAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المبلغ المرحَّل", ""
    AddField tdf, "KeptAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المتبقي في الصندوق (عهدة)", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddField tdf, "ClientRef", "TEXT", 40, False, "", _
             "", "", "رقم التصفية في جهاز نقطة البيع", "من نقطة البيع على Windows (docs/86): يمنع تكرار التصفية إذا أُعيد إرسالها بعد انقطاع الاتصال"
    AddIndex tdf, "PrimaryKey", "ClosingID", True, True, False
    AddIndex tdf, "UX_ClosingNumber", "ClosingNumber", False, True, False
    AddIndex tdf, "IX_CashBoxID_ClosingDate", "CashBoxID,ClosingDate", False, False, False
    AddIndex tdf, "UX_ClientRef", "ClientRef", False, True, True
    EndTable tdf, "تصفية يومية الكاشير: جرد نقدية صندوق الكاشير في نهاية الوردية وترحيلها للخزينة الرئيسية أو تسويتها مع المالك.", "[TransferAmount]+[KeptAmount]=[CountedAmount]", "المرحَّل + المتبقي = النقدية الفعلية"
End Sub

Private Sub CreateTable_Accounts()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Accounts") Then Exit Sub
    AddField tdf, "AccountCode", "LONG", 0, True, "", _
             ">0", "رقم الحساب أكبر من صفر", "رقم الحساب", ""
    AddField tdf, "AccountName", "TEXT", 100, True, "", _
             "", "", "اسم الحساب", ""
    AddField tdf, "AccountNameEn", "TEXT", 100, False, "", _
             "", "", "الاسم بالإنجليزية", "يظهر في الواجهة الإنجليزية والقوائم المالية بها"
    AddField tdf, "AccountType", "TEXT", 10, True, "", _
             "In (""ASSET"",""LIABILITY"",""EQUITY"",""REVENUE"",""EXPENSE"")", "أصول، خصوم، حقوق ملكية، إيرادات، مصروفات", "نوع الحساب", ""
    AddField tdf, "ParentCode", "LONG", 0, False, "", _
             "", "", "الحساب الرئيسي", "فارغ للحسابات الخمسة في المستوى الأول فقط"
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddField tdf, "IsPosting", "BOOL", 0, False, "True", _
             "", "", "حساب فرعي (يقبل القيود)", ""
    AddField tdf, "IsSystem", "BOOL", 0, False, "False", _
             "", "", "حساب أساسي في النظام", ""
    AddField tdf, "AccountLevel", "BYTE", 0, True, "1", _
             "", "", "المستوى", ""
    AddField tdf, "TreeKey", "TEXT", 60, False, "", _
             "", "", "مفتاح الترتيب في الشجرة", "يحسبه البرنامج (modAccounts.RebuildAccountTree): رقم كل مستوى بعشر خانات"
    AddField tdf, "Level1Code", "LONG", 0, False, "", _
             "", "", "حساب المستوى 1", ""
    AddField tdf, "Level2Code", "LONG", 0, False, "", _
             "", "", "حساب المستوى 2", ""
    AddField tdf, "Level3Code", "LONG", 0, False, "", _
             "", "", "حساب المستوى 3", ""
    AddField tdf, "Level4Code", "LONG", 0, False, "", _
             "", "", "حساب المستوى 4", ""
    AddField tdf, "Level5Code", "LONG", 0, False, "", _
             "", "", "حساب المستوى 5", ""
    AddIndex tdf, "PrimaryKey", "AccountCode", True, True, False
    AddIndex tdf, "IX_ParentCode", "ParentCode", False, False, False
    AddIndex tdf, "IX_TreeKey", "TreeKey", False, False, False
    EndTable tdf, "دليل الحسابات (شجرة الحسابات): شجرة من خمسة مستويات على الأكثر: الحسابات الرئيسية (تجميعية) والحسابات الفرعية التي تُرحَّل إليها القيود. حسابات الصناديق (110000 + رقم الصندوق) وأنواع المصروفات (530000 + رقم النوع) تُنشأ تلقائيًا.", "", ""
End Sub

Private Sub CreateTable_JournalSourceTypes()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "JournalSourceTypes") Then Exit Sub
    AddField tdf, "SourceType", "TEXT", 20, True, "", _
             "", "", "نوع العملية", ""
    AddField tdf, "TypeName", "TEXT", 50, True, "", _
             "", "", "الاسم", ""
    AddField tdf, "TypeNameEn", "TEXT", 50, False, "", _
             "", "", "الاسم بالإنجليزية", ""
    AddField tdf, "SortOrder", "INT", 0, True, "0", _
             "", "", "الترتيب", ""
    AddIndex tdf, "PrimaryKey", "SourceType", True, True, False
    EndTable tdf, "أنواع مصادر القيود: أنواع العمليات التي يُنشأ عنها قيد آلي، ومنها يُعرف أصل القيد.", "", ""
End Sub

Private Sub CreateTable_JournalEntries()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "JournalEntries") Then Exit Sub
    AddField tdf, "EntryID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "EntryNumber", "TEXT", 20, True, "", _
             "", "", "رقم القيد", ""
    AddField tdf, "EntryDate", "DATETIME", 0, True, "", _
             "", "", "تاريخ القيد", ""
    AddField tdf, "SourceType", "TEXT", 20, True, "", _
             "", "", "نوع العملية", ""
    AddField tdf, "SourceID", "LONG", 0, True, "", _
             "", "", "رقم العملية الداخلي", ""
    AddField tdf, "SourceNumber", "TEXT", 20, False, "", _
             "", "", "رقم مستند العملية", ""
    AddField tdf, "Description", "TEXT", 255, False, "", _
             "", "", "البيان", ""
    AddField tdf, "TotalDebit", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "إجمالي المدين", ""
    AddField tdf, "TotalCredit", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "إجمالي الدائن", ""
    AddField tdf, "LineCount", "INT", 0, True, "0", _
             "", "", "عدد الأسطر", ""
    AddField tdf, "Signature", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "بصمة القيد", "تكشف تغيّر العملية بعد إنشاء القيد"
    AddField tdf, "UpdatedAt", "DATETIME", 0, False, "", _
             "", "", "آخر تحديث", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddField tdf, "CurrencyCode", "TEXT", 3, False, """SAR""", _
             "", "", "العملة", "فارغ = عملة البرنامج (Settings.CurrencyCode)"
    AddField tdf, "ExchangeRate", "RATE", 0, True, "1", _
             ">0", "المعامل يجب أن يكون أكبر من صفر", "معامل التحويل", "قيمة وحدة واحدة من العملة بعملة البرنامج"
    AddField tdf, "ForeignAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "مبلغ المستند بعملته", "الإجمالي بعملة المستند (0 للمستندات القديمة)"
    AddIndex tdf, "PrimaryKey", "EntryID", True, True, False
    AddIndex tdf, "UX_EntryNumber", "EntryNumber", False, True, False
    AddIndex tdf, "UX_SourceType_SourceID", "SourceType,SourceID", False, True, False
    AddIndex tdf, "IX_EntryDate", "EntryDate", False, False, False
    EndTable tdf, "قيود اليومية: قيد آلي لكل عملية، مربوط بأصلها (SourceType + SourceID). يُحدَّث إذا تغيرت العملية.", "[TotalDebit]=[TotalCredit]", "القيد غير متوازن: المدين يجب أن يساوي الدائن"
End Sub

Private Sub CreateTable_JournalLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "JournalLines") Then Exit Sub
    AddField tdf, "JournalLineID", "AUTO", 0, False, "", _
             "", "", "رقم السطر الداخلي", ""
    AddField tdf, "EntryID", "LONG", 0, True, "", _
             "", "", "القيد", ""
    AddField tdf, "LineNumber", "INT", 0, True, "", _
             "", "", "رقم السطر", ""
    AddField tdf, "AccountCode", "LONG", 0, True, "", _
             "", "", "الحساب", ""
    AddField tdf, "Debit", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "مدين", ""
    AddField tdf, "Credit", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "دائن", ""
    AddField tdf, "LineText", "TEXT", 255, False, "", _
             "", "", "البيان", ""
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "مركز التكلفة", "من مستند العملية؛ فارغ = غير موزع"
    AddIndex tdf, "PrimaryKey", "JournalLineID", True, True, False
    AddIndex tdf, "UX_EntryID_LineNumber", "EntryID,LineNumber", False, True, False
    AddIndex tdf, "IX_AccountCode", "AccountCode", False, False, False
    EndTable tdf, "أسطر القيود: الطرف المدين والطرف الدائن لكل قيد.", "", ""
End Sub

Private Sub CreateTable_PeriodClosings()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PeriodClosings") Then Exit Sub
    AddField tdf, "PeriodClosingID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "ActionType", "TEXT", 12, True, "", _
             "In (""CLOSE"",""REOPEN"",""YEAR_CLOSE"",""YEAR_OPEN"")", "إقفال، إعادة فتح، إقفال سنة، إعادة فتح سنة", "العملية", ""
    AddField tdf, "ClosedThrough", "DATETIME", 0, False, "", _
             "", "", "مقفلة حتى (بعد العملية)", ""
    AddField tdf, "PreviousThrough", "DATETIME", 0, False, "", _
             "", "", "مقفلة حتى (قبل العملية)", ""
    AddField tdf, "FiscalYear", "INT", 0, False, "", _
             "", "", "السنة المالية", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "السبب / ملاحظات", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "قام به", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "PeriodClosingID", True, True, False
    EndTable tdf, "سجل إقفال الفترات: كل إقفال أو إعادة فتح لفترة أو سنة مالية: التاريخ الجديد للإقفال والسابق، ومن قام به والسبب.", "", ""
End Sub

Private Sub CreateTable_FiscalPeriods()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "FiscalPeriods") Then Exit Sub
    AddField tdf, "FiscalPeriodID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "PeriodName", "TEXT", 50, True, "", _
             "", "", "اسم الفترة", ""
    AddField tdf, "StartDate", "DATE", 0, True, "", _
             "", "", "بداية الفترة", ""
    AddField tdf, "EndDate", "DATE", 0, True, "", _
             "", "", "نهاية الفترة", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "FiscalPeriodID", True, True, False
    AddIndex tdf, "UX_PeriodName", "PeriodName", False, True, False
    AddIndex tdf, "UX_StartDate", "StartDate", False, True, False
    AddIndex tdf, "UX_EndDate", "EndDate", False, True, False
    EndTable tdf, "الفترات المالية: السنوات أو الفترات المالية كما يضيفها المحاسب، بالترتيب: كل فترة تبدأ في اليوم التالي لنهاية التي قبلها، فلا تداخل ولا فجوة. إقفال الفترة يكون بتاريخ نهايتها، ومفتاحه في FiscalYearClosings سنة نهايتها (فلا تنتهي فترتان في سنة ميلادية واحدة). قبل أول فترة تبقى السنوات الميلادية (docs/54).", "[EndDate]>=[StartDate]", "نهاية الفترة لا تكون قبل بدايتها"
End Sub

Private Sub CreateTable_FiscalYearClosings()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "FiscalYearClosings") Then Exit Sub
    AddField tdf, "YearClosingID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "FiscalYear", "INT", 0, True, "", _
             "", "", "السنة المالية", ""
    AddField tdf, "ClosingNumber", "TEXT", 20, True, "", _
             "", "", "رقم الإقفال", ""
    AddField tdf, "ClosingDate", "DATE", 0, True, "Date()", _
             "", "", "تاريخ الإقفال", ""
    AddField tdf, "NetProfit", "MONEY", 0, True, "0", _
             "", "", "صافي ربح (خسارة) السنة", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "أقفلها", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "YearClosingID", True, True, False
    AddIndex tdf, "UX_FiscalYear", "FiscalYear", False, True, False
    AddIndex tdf, "UX_ClosingNumber", "ClosingNumber", False, True, False
    EndTable tdf, "إقفال السنوات المالية: قيد إقفال كل سنة: أرصدة الإيرادات والمصروفات في 31 ديسمبر تُقفل في الأرباح المحتجزة (3300). أسطره محفوظة كما كانت يوم الإقفال، ويُرحَّل لليومية كعملية «قيد إقفال السنة».", "", ""
End Sub

Private Sub CreateTable_FiscalYearClosingLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "FiscalYearClosingLines") Then Exit Sub
    AddField tdf, "YearClosingLineID", "AUTO", 0, False, "", _
             "", "", "رقم السطر الداخلي", ""
    AddField tdf, "YearClosingID", "LONG", 0, True, "", _
             "", "", "إقفال السنة", ""
    AddField tdf, "LineNumber", "INT", 0, True, "", _
             "", "", "رقم السطر", ""
    AddField tdf, "AccountCode", "LONG", 0, True, "", _
             "", "", "الحساب", ""
    AddField tdf, "Debit", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "مدين", ""
    AddField tdf, "Credit", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "دائن", ""
    AddField tdf, "LineText", "TEXT", 150, False, "", _
             "", "", "البيان", ""
    AddIndex tdf, "PrimaryKey", "YearClosingLineID", True, True, False
    AddIndex tdf, "UX_YearClosingID_LineNumber", "YearClosingID,LineNumber", False, True, False
    EndTable tdf, "أسطر قيود إقفال السنوات: لكل حساب إيرادات أو مصروفات رصيده معكوسًا، ثم صافي الربح في الأرباح المحتجزة.", "", ""
End Sub

Private Sub CreateTable_VatReturns()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "VatReturns") Then Exit Sub
    AddField tdf, "VatReturnID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "ReturnNumber", "TEXT", 20, True, "", _
             "", "", "رقم الإقرار", "VAT-yyyymmdd (آخر يوم في الفترة)"
    AddField tdf, "PeriodFrom", "DATE", 0, True, "", _
             "", "", "بداية الفترة", ""
    AddField tdf, "PeriodTo", "DATE", 0, True, "", _
             "", "", "نهاية الفترة", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""FILED"")", "DRAFT = مسودة، FILED = معتمد", "الحالة", ""
    AddField tdf, "SalesStdAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "1- المبيعات الخاضعة للنسبة الأساسية", ""
    AddField tdf, "SalesStdAdjust", "MONEY", 0, True, "0", _
             "", "", "1- تعديلات (مرتجعات) المبيعات الخاضعة", ""
    AddField tdf, "SalesStdVAT", "MONEY", 0, True, "0", _
             "", "", "1- ضريبة المبيعات الخاضعة", ""
    AddField tdf, "SalesZeroAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "3- المبيعات بنسبة صفرية", ""
    AddField tdf, "SalesZeroAdjust", "MONEY", 0, True, "0", _
             "", "", "3- تعديلات المبيعات بنسبة صفرية", ""
    AddField tdf, "SalesExemptAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "5- المبيعات المعفاة", ""
    AddField tdf, "SalesExemptAdjust", "MONEY", 0, True, "0", _
             "", "", "5- تعديلات المبيعات المعفاة", ""
    AddField tdf, "PurchStdAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "7- المشتريات والمصروفات الخاضعة للنسبة الأساسية", ""
    AddField tdf, "PurchStdAdjust", "MONEY", 0, True, "0", _
             "", "", "7- تعديلات (مرتجعات) المشتريات الخاضعة", ""
    AddField tdf, "PurchStdVAT", "MONEY", 0, True, "0", _
             "", "", "7- ضريبة المشتريات الخاضعة", ""
    AddField tdf, "PurchZeroAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "10- المشتريات بنسبة صفرية", ""
    AddField tdf, "PurchZeroAdjust", "MONEY", 0, True, "0", _
             "", "", "10- تعديلات المشتريات بنسبة صفرية", ""
    AddField tdf, "Corrections", "MONEY", 0, True, "0", _
             "", "", "14- تصحيحات من الفترات السابقة", "موجبة تزيد الضريبة المستحقة، سالبة تنقصها"
    AddField tdf, "CarriedCredit", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "15- الرصيد الدائن المرحَّل من الفترات السابقة", ""
    AddField tdf, "NetDue", "MONEY", 0, True, "0", _
             "", "", "16- صافي الضريبة المستحقة (سالب = مستردة)", "SalesStdVAT - PurchStdVAT + Corrections - CarriedCredit"
    AddField tdf, "FiledDate", "DATE", 0, False, "", _
             "", "", "تاريخ الاعتماد (تاريخ قيد التسوية)", ""
    AddField tdf, "FilingRef", "TEXT", 30, False, "", _
             "", "", "رقم الإقرار لدى الهيئة", ""
    AddField tdf, "PaidDate", "DATE", 0, False, "", _
             "", "", "تاريخ السداد", ""
    AddField tdf, "PaidAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "المبلغ المسدد", ""
    AddField tdf, "PaidAccount", "LONG", 0, False, "", _
             "", "", "حساب السداد (البنك)", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "أعدّه / اعتمده", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "VatReturnID", True, True, False
    AddIndex tdf, "UX_ReturnNumber", "ReturnNumber", False, True, False
    AddIndex tdf, "IX_PeriodFrom", "PeriodFrom", False, False, False
    EndTable tdf, "إقرارات ضريبة القيمة المضافة: إقرار كل فترة ضريبية (شهر أو ربع سنة) بخانات نموذج هيئة الزكاة والضريبة والجمارك. المسودة تُحسب من المستندات، وعند الاعتماد تُحفظ قيمها كما هي ويُنشأ قيد التسوية (ضريبة المخرجات والمدخلات إلى حساب التسوية 2250)، ثم قيد السداد عند تسجيله.", "[PeriodTo]>=[PeriodFrom] And ([PaidAmount]=0 Or [PaidAmount]<=[NetDue])", "نهاية الفترة قبل بدايتها، أو المسدد أكبر من الضريبة المستحقة"
End Sub

Private Sub CreateTable_ManualEntries()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "ManualEntries") Then Exit Sub
    AddField tdf, "ManualEntryID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "EntryNumber", "TEXT", 20, True, "", _
             "", "", "رقم القيد اليدوي", ""
    AddField tdf, "EntryDate", "DATE", 0, True, "Date()", _
             "", "", "تاريخ القيد", ""
    AddField tdf, "Description", "TEXT", 255, True, "", _
             "", "", "البيان", ""
    AddField tdf, "Reference", "TEXT", 50, False, "", _
             "", "", "المرجع", "رقم مستند خارجي: فاتورة، عقد، كشف بنك..."
    AddField tdf, "ReversalOfID", "LONG", 0, False, "", _
             "", "", "عكس القيد", "القيد اليدوي الذي يعكسه هذا القيد"
    AddField tdf, "TotalAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "إجمالي القيد", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "أدخله", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddField tdf, "UpdatedAt", "DATETIME", 0, False, "", _
             "", "", "آخر تعديل", ""
    AddField tdf, "CurrencyCode", "TEXT", 3, False, """SAR""", _
             "", "", "العملة", "فارغ = عملة البرنامج (Settings.CurrencyCode)"
    AddField tdf, "ExchangeRate", "RATE", 0, True, "1", _
             ">0", "المعامل يجب أن يكون أكبر من صفر", "معامل التحويل", "قيمة وحدة واحدة من العملة بعملة البرنامج"
    AddField tdf, "ForeignAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "إجمالي القيد بالعملة", "الإجمالي بعملة المستند (0 للمستندات القديمة)"
    AddIndex tdf, "PrimaryKey", "ManualEntryID", True, True, False
    AddIndex tdf, "UX_EntryNumber", "EntryNumber", False, True, False
    AddIndex tdf, "IX_EntryDate", "EntryDate", False, False, False
    EndTable tdf, "القيود اليدوية: قيد يكتبه المحاسب بنفسه (مستحقات، تسويات، رأس المال، أرصدة افتتاحية...). يُرحَّل لليومية كأي عملية أخرى (SourceType = MANUAL)، ويُعدَّل أو يُحذف فيتبعه قيده.", "", ""
End Sub

Private Sub CreateTable_ManualEntryLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "ManualEntryLines") Then Exit Sub
    AddField tdf, "ManualLineID", "AUTO", 0, False, "", _
             "", "", "رقم السطر الداخلي", ""
    AddField tdf, "ManualEntryID", "LONG", 0, True, "", _
             "", "", "القيد اليدوي", ""
    AddField tdf, "LineNumber", "INT", 0, True, "", _
             "", "", "رقم السطر", ""
    AddField tdf, "AccountCode", "LONG", 0, True, "", _
             "", "", "الحساب", ""
    AddField tdf, "Debit", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "مدين", ""
    AddField tdf, "Credit", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "دائن", ""
    AddField tdf, "LineText", "TEXT", 150, False, "", _
             "", "", "بيان السطر", ""
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "مركز التكلفة", ""
    AddField tdf, "ForeignDebit", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "مدين بالعملة", ""
    AddField tdf, "ForeignCredit", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "دائن بالعملة", ""
    AddIndex tdf, "PrimaryKey", "ManualLineID", True, True, False
    AddIndex tdf, "UX_ManualEntryID_LineNumber", "ManualEntryID,LineNumber", False, True, False
    AddIndex tdf, "IX_AccountCode", "AccountCode", False, False, False
    EndTable tdf, "أسطر القيود اليدوية: الطرف المدين والطرف الدائن للقيد اليدوي؛ كل سطر مدين أو دائن فقط.", "([Debit]=0 Or [Credit]=0) And [Debit]+[Credit]>0", "كل سطر مدين أو دائن فقط، وبمبلغ أكبر من صفر"
End Sub

Private Sub CreateTable_OpeningBalances()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "OpeningBalances") Then Exit Sub
    AddField tdf, "OpeningLineID", "AUTO", 0, False, "", _
             "", "", "رقم السطر الداخلي", ""
    AddField tdf, "AccountCode", "LONG", 0, True, "", _
             "", "", "الحساب", ""
    AddField tdf, "Debit", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "مدين", ""
    AddField tdf, "Credit", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "دائن", ""
    AddField tdf, "LineText", "TEXT", 150, False, "", _
             "", "", "البيان", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "OpeningLineID", True, True, False
    AddIndex tdf, "IX_AccountCode", "AccountCode", False, False, False
    EndTable tdf, "الأرصدة الافتتاحية للحسابات: رصيد كل حساب عام عند بدء التشغيل (رأس المال، والقروض، والمستحقات...). كل سطر قيد بتاريخ Settings.OpeningDate يقابله حساب إجمالي الأرصدة الافتتاحية 3900. العملاء والموردون والصناديق والبنوك والمخزون لها أرصدتها في جداولها (docs/52).", "([Debit]=0 Or [Credit]=0) And [Debit]+[Credit]>0", "كل سطر مدين أو دائن فقط، وبمبلغ أكبر من صفر"
End Sub

Private Sub CreateTable_OpeningStock()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "OpeningStock") Then Exit Sub
    AddField tdf, "OpeningStockID", "AUTO", 0, False, "", _
             "", "", "رقم السطر الداخلي", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "الصنف", ""
    AddField tdf, "Quantity", "QTY", 0, True, "0", _
             ">=0", "الكمية لا تكون سالبة", "الكمية", ""
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "تكلفة الوحدة", ""
    AddField tdf, "TransactionID", "LONG", 0, False, "", _
             "", "", "حركة المخزون المرحّلة", "فارغ = لم يُرحَّل بعد"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "المخزن", ""
    AddIndex tdf, "PrimaryKey", "OpeningStockID", True, True, False
    AddIndex tdf, "UX_ProductID_WarehouseID", "ProductID,WarehouseID", False, True, False
    EndTable tdf, "الرصيد الافتتاحي للمخزون: كمية وتكلفة كل صنف يوم بدء التشغيل، تُدخل في جدول واحد أو تُستورد من Excel. «ترحيل الرصيد» يسجل لكل سطر حركة مخزون «رصيد افتتاحي» بتاريخ Settings.OpeningDate، وقيدها المخزون 1400 مقابل حساب إجمالي الأرصدة الافتتاحية 3900 (docs/53).", "", ""
End Sub

Private Sub CreateTable_TransactionTypes()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "TransactionTypes") Then Exit Sub
    AddField tdf, "TransactionTypeID", "LONG", 0, True, "", _
             "", "", "رقم النوع", ""
    AddField tdf, "TypeCode", "TEXT", 20, True, "", _
             "", "", "رمز النوع", ""
    AddField tdf, "TypeName", "TEXT", 50, True, "", _
             "", "", "نوع الحركة", ""
    AddField tdf, "TypeNameEn", "TEXT", 50, False, "", _
             "", "", "الاسم بالإنجليزية", ""
    AddField tdf, "Direction", "INT", 0, True, "", _
             "In (-1,0,1)", "الاتجاه 1 أو -1 أو 0", "الاتجاه", ""
    AddField tdf, "IsManual", "BOOL", 0, False, "False", _
             "", "", "متاح للإدخال اليدوي", ""
    AddIndex tdf, "PrimaryKey", "TransactionTypeID", True, True, False
    AddIndex tdf, "UX_TypeCode", "TypeCode", False, True, False
    EndTable tdf, "أنواع حركات المخزون: أنواع الحركة وإشارتها: +1 تزيد المخزون، -1 تنقصه، 0 تسوية بالإشارة.", "", ""
End Sub

Private Sub CreateTable_InventoryTransactions()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "InventoryTransactions") Then Exit Sub
    AddField tdf, "TransactionID", "AUTO", 0, False, "", _
             "", "", "رقم الحركة", ""
    AddField tdf, "TransactionDate", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الحركة", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "المنتج", ""
    AddField tdf, "TransactionTypeID", "LONG", 0, True, "", _
             "", "", "نوع الحركة", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             "<>0", "الكمية لا يمكن أن تكون صفرًا", "الكمية (+/-)", ""
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "تكلفة الوحدة", ""
    AddField tdf, "QuantityAfter", "QTY", 0, True, "0", _
             "", "", "الرصيد بعد الحركة", ""
    AddField tdf, "ReferenceType", "TEXT", 20, False, "", _
             "", "", "نوع المستند", "SALE, SALES_RETURN, PURCHASE, PURCHASE_RETURN, STOCK_COUNT, MANUAL"
    AddField tdf, "ReferenceID", "LONG", 0, False, "", _
             "", "", "رقم المستند الداخلي", ""
    AddField tdf, "ReferenceNumber", "TEXT", 20, False, "", _
             "", "", "رقم المستند", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "الموظف", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "المخزن", ""
    AddIndex tdf, "PrimaryKey", "TransactionID", True, True, False
    AddIndex tdf, "IX_TransactionDate", "TransactionDate", False, False, False
    AddIndex tdf, "IX_ReferenceType_ReferenceID", "ReferenceType,ReferenceID", False, False, False
    EndTable tdf, "حركة المخزون: دفتر أستاذ المخزون: الكمية مخزنة بإشارتها، ورصيد أي صنف = مجموع Quantity.", "", ""
End Sub

Private Sub CreateTable_StockTransfers()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "StockTransfers") Then Exit Sub
    AddField tdf, "StockTransferID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "TransferNumber", "TEXT", 20, True, "", _
             "", "", "رقم التحويل", ""
    AddField tdf, "TransferDate", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ التحويل (الترحيل)", ""
    AddField tdf, "FromWarehouseID", "LONG", 0, True, "", _
             "", "", "من مخزن", ""
    AddField tdf, "ToWarehouseID", "LONG", 0, True, "", _
             "", "", "إلى مخزن", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""SENT"",""RECEIVED"")", "DRAFT مسودة، SENT بالطريق، RECEIVED مُستلَم", "الحالة", ""
    AddField tdf, "InTransit", "BOOL", 0, False, "False", _
             "", "", "مرّ بالطريق (يحتاج تأكيد الاستلام)", ""
    AddField tdf, "ReceivedAt", "DATETIME", 0, False, "", _
             "", "", "تاريخ الاستلام", ""
    AddField tdf, "ReceivedByID", "LONG", 0, False, "", _
             "", "", "استلمه", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "أنشأه", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "StockTransferID", True, True, False
    AddIndex tdf, "UX_TransferNumber", "TransferNumber", False, True, False
    AddIndex tdf, "IX_TransferDate", "TransferDate", False, False, False
    EndTable tdf, "التحويل بين المخازن: سند تحويل أصناف من مخزن لآخر: مسودة، ثم «ترحيل» يخصمها من المرسِل بمتوسط التكلفة ويضيفها للمستلم، أو تبقى بالطريق (الحساب 1410) حتى يؤكد المستلم استلامها إذا كان مخزنه يحتاج تأكيد الاستلام (docs/58).", "[ToWarehouseID]<>[FromWarehouseID]", "المخزن المستلم غير المرسِل"
End Sub

Private Sub CreateTable_StockTransferLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "StockTransferLines") Then Exit Sub
    AddField tdf, "StockTransferLineID", "AUTO", 0, False, "", _
             "", "", "رقم السطر", ""
    AddField tdf, "StockTransferID", "LONG", 0, True, "", _
             "", "", "التحويل", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "الصنف", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             ">0", "الكمية أكبر من صفر", "الكمية", ""
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "تكلفة الوحدة", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "StockTransferLineID", True, True, False
    AddIndex tdf, "IX_StockTransferID", "StockTransferID", False, False, False
    EndTable tdf, "أسطر التحويل بين المخازن: الأصناف وكمياتها؛ تكلفة الوحدة متوسط تكلفة الصنف عند الترحيل.", "", ""
End Sub

Private Sub CreateTable_StockParties()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "StockParties") Then Exit Sub
    AddField tdf, "StockPartyID", "AUTO", 0, False, "", _
             "", "", "رقم الجهة", ""
    AddField tdf, "PartyCode", "TEXT", 20, False, "", _
             "", "", "كود الجهة", ""
    AddField tdf, "PartyName", "TEXT", 50, True, "", _
             "", "", "اسم الجهة", ""
    AddField tdf, "PartyNameEn", "TEXT", 50, False, "", _
             "", "", "الاسم بالإنجليزية", "يظهر في الواجهة الإنجليزية"
    AddField tdf, "PartyType", "TEXT", 12, True, """DEPARTMENT""", _
             "In (""DEPARTMENT"",""PRODUCTION"",""WASTE"",""OTHER"")", "DEPARTMENT = قسم، PRODUCTION = صالة إنتاج، WASTE = هالك، OTHER = أخرى", "النوع", ""
    AddField tdf, "AccountCode", "LONG", 0, False, "", _
             "", "", "الحساب (فارغ = حساب النوع)", ""
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "مركز التكلفة", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "StockPartyID", True, True, False
    AddIndex tdf, "UX_PartyName", "PartyName", False, True, False
    EndTable tdf, "جهات الصرف والاستلام المخزني: الجهات التي يُصرف لها من المخزون أو يُستلم منها غير العملاء والموردين: قسم، أو صالة إنتاج، أو الهالك، أو أخرى (docs/59). الحساب فارغ = حساب النوع: القسم 5640، وصالة الإنتاج 1420 تحت التشغيل، والهالك 5250، وأخرى 5900.", "", ""
End Sub

Private Sub CreateTable_StockDocuments()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "StockDocuments") Then Exit Sub
    AddField tdf, "StockDocumentID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "DocNumber", "TEXT", 20, True, "", _
             "", "", "رقم السند", ""
    AddField tdf, "DocType", "TEXT", 10, True, "", _
             "In (""ISSUE"",""RECEIPT"")", "ISSUE = صرف، RECEIPT = استلام", "نوع السند", ""
    AddField tdf, "DocDate", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ السند (الترحيل)", ""
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "المخزن", ""
    AddField tdf, "StockPartyID", "LONG", 0, True, "", _
             "", "", "الجهة", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""POSTED"")", "DRAFT مسودة، POSTED مُرحَّل", "الحالة", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "أنشأه", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "StockDocumentID", True, True, False
    AddIndex tdf, "UX_DocNumber", "DocNumber", False, True, False
    AddIndex tdf, "IX_DocDate", "DocDate", False, False, False
    EndTable tdf, "سندات الصرف والاستلام المخزني: صرف أصناف من مخزن لجهة، أو استلامها من جهة: مسودة، ثم «ترحيل» يحرك المخزون وينشئ القيد (الصرف بمتوسط التكلفة؛ الاستلام بالتكلفة المدخلة ويعيد حساب المتوسط)، ثم «إلغاء الترحيل» (docs/59).", "", ""
End Sub

Private Sub CreateTable_StockDocumentLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "StockDocumentLines") Then Exit Sub
    AddField tdf, "StockDocumentLineID", "AUTO", 0, False, "", _
             "", "", "رقم السطر", ""
    AddField tdf, "StockDocumentID", "LONG", 0, True, "", _
             "", "", "السند", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "الصنف", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             ">0", "الكمية أكبر من صفر", "الكمية", ""
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "تكلفة الوحدة", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "StockDocumentLineID", True, True, False
    AddIndex tdf, "IX_StockDocumentID", "StockDocumentID", False, False, False
    EndTable tdf, "أسطر سندات الصرف والاستلام المخزني: الأصناف وكمياتها؛ تكلفة الصرف متوسط تكلفة الصنف عند الترحيل، وتكلفة الاستلام مدخلة.", "", ""
End Sub

Private Sub CreateTable_StockNotes()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "StockNotes") Then Exit Sub
    AddField tdf, "StockNoteID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "NoteNumber", "TEXT", 20, True, "", _
             "", "", "رقم الإذن", ""
    AddField tdf, "NoteType", "TEXT", 10, True, "", _
             "In (""DELIVERY"",""RECEIPT"")", "DELIVERY = تسليم لعميل، RECEIPT = استلام من مورد", "نوع الإذن", ""
    AddField tdf, "NoteDate", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإذن (الترحيل)", ""
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "المخزن", ""
    AddField tdf, "CustomerID", "LONG", 0, False, "", _
             "", "", "العميل (إذن التسليم)", ""
    AddField tdf, "SupplierID", "LONG", 0, False, "", _
             "", "", "المورد (إذن الاستلام)", ""
    AddField tdf, "SalesOrderID", "LONG", 0, False, "", _
             "", "", "طلبية العميل (إذن تسليم منها)", "docs/62: إذن التسليم المنشأ من طلبية"
    AddField tdf, "PurchaseOrderID", "LONG", 0, False, "", _
             "", "", "أمر الشراء (إذن استلام منه)", "docs/74: إذن الاستلام المنشأ من أمر شراء"
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""POSTED"",""INVOICED"")", "DRAFT مسودة، POSTED مُرحَّل، INVOICED صدرت فاتورته", "الحالة", ""
    AddField tdf, "SalesInvoiceID", "LONG", 0, False, "", _
             "", "", "فاتورة البيع الصادرة منه", ""
    AddField tdf, "PurchaseInvoiceID", "LONG", 0, False, "", _
             "", "", "فاتورة الشراء الصادرة منه", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "أنشأه", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "StockNoteID", True, True, False
    AddIndex tdf, "UX_NoteNumber", "NoteNumber", False, True, False
    AddIndex tdf, "IX_NoteDate", "NoteDate", False, False, False
    EndTable tdf, "أذونات التسليم والاستلام: إذن تسليم أصناف لعميل، أو إذن استلامها من مورد (docs/61): مسودة، ثم «ترحيل» يحرك المخزون (التسليم بمتوسط التكلفة على 1430، والاستلام بتكلفته على 2150 ويعيد حساب المتوسط)، ثم «إنشاء الفاتورة» منه فلا يتحرك المخزون مرة ثانية.", "", ""
End Sub

Private Sub CreateTable_StockNoteLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "StockNoteLines") Then Exit Sub
    AddField tdf, "StockNoteLineID", "AUTO", 0, False, "", _
             "", "", "رقم السطر", ""
    AddField tdf, "StockNoteID", "LONG", 0, True, "", _
             "", "", "الإذن", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "الصنف", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             ">0", "الكمية أكبر من صفر", "الكمية", ""
    AddField tdf, "UnitPrice", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "السعر في الفاتورة (البيع، أو الشراء بدون الضريبة)", ""
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "تكلفة الوحدة", ""
    AddField tdf, "SalesOrderLineID", "LONG", 0, False, "", _
             "", "", "سطر الطلبية الذي يسلّمه", ""
    AddField tdf, "PurchaseOrderLineID", "LONG", 0, False, "", _
             "", "", "سطر أمر الشراء الذي يستلمه", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "StockNoteLineID", True, True, False
    AddIndex tdf, "IX_StockNoteID", "StockNoteID", False, False, False
    EndTable tdf, "أسطر أذونات التسليم والاستلام: الأصناف وكمياتها وسعرها في الفاتورة؛ تكلفة التسليم متوسط تكلفة الصنف عند الترحيل، وتكلفة الاستلام = سعر الشراء.", "", ""
End Sub

Private Sub CreateTable_SalesOrders()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SalesOrders") Then Exit Sub
    AddField tdf, "SalesOrderID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "OrderNumber", "TEXT", 20, True, "", _
             "", "", "رقم الطلبية", ""
    AddField tdf, "OrderDate", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الطلبية", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "", _
             "", "", "العميل", ""
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "المخزن الذي يسلّم", ""
    AddField tdf, "SalesRepID", "LONG", 0, False, "", _
             "", "", "المندوب", "مندوب العميل، وإلا مندوب المستخدم"
    AddField tdf, "RequiredDate", "DATE", 0, False, "", _
             "", "", "تاريخ التسليم المطلوب", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""APPROVED"",""PREPARING"",""PARTIAL"",""DELIVERED"",""INVOICED"",""CANCELLED"",""CLOSED"")", "مسودة، معتمدة، قيد التجهيز، مُسلَّمة جزئيًا، مُسلَّمة، مفوترة، ملغاة، مغلقة", "الحالة", ""
    AddField tdf, "ApprovedAt", "DATETIME", 0, False, "", _
             "", "", "وقت الاعتماد", ""
    AddField tdf, "PreparedAt", "DATETIME", 0, False, "", _
             "", "", "وقت بدء التجهيز", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "سجّلها", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "ClientRef", "TEXT", 40, False, "", _
             "", "", "رقم الطلبية في جهاز المندوب", "من تطبيق المندوب (docs/78): يمنع تكرار الطلبية إذا أُعيد إرسالها بعد انقطاع الاتصال"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "SalesOrderID", True, True, False
    AddIndex tdf, "UX_OrderNumber", "OrderNumber", False, True, False
    AddIndex tdf, "IX_OrderDate", "OrderDate", False, False, False
    AddIndex tdf, "IX_Status", "Status", False, False, False
    AddIndex tdf, "UX_ClientRef", "ClientRef", False, True, True
    EndTable tdf, "طلبيات العملاء: طلبية عميل (docs/62): مسودة، ثم «اعتماد» يحجز الكمية في المخزن فلا تُباع لغيرها، ثم «قيد التجهيز»، ثم التسليم بأذونات التسليم (كليًا أو جزئيًا) ثم فوترتها، أو الإلغاء.", "", ""
End Sub

Private Sub CreateTable_Quotations()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Quotations") Then Exit Sub
    AddField tdf, "QuotationID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "QuotationNumber", "TEXT", 20, True, "", _
             "", "", "رقم العرض", ""
    AddField tdf, "QuoteDate", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ العرض", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "", _
             "", "", "العميل", ""
    AddField tdf, "ValidUntil", "DATE", 0, True, "Date()", _
             "", "", "ساري حتى", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""ISSUED"",""ORDERED"",""INVOICED"",""REJECTED"")", "مسودة، صادر، تحوّل إلى طلبية، تحوّل إلى فاتورة، رفضه العميل", "الحالة", ""
    AddField tdf, "IssuedAt", "DATETIME", 0, False, "", _
             "", "", "وقت الإصدار", ""
    AddField tdf, "SubTotal", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "القيمة بدون الضريبة", "تُحسب عند الإصدار"
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "ضريبة القيمة المضافة", "تُحسب عند الإصدار"
    AddField tdf, "TotalAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الإجمالي شامل الضريبة", "تُحسب عند الإصدار"
    AddField tdf, "SalesOrderID", "LONG", 0, False, "", _
             "", "", "الطلبية التي تحوّل إليها", ""
    AddField tdf, "SalesInvoiceID", "LONG", 0, False, "", _
             "", "", "فاتورة البيع التي تحوّل إليها", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "سجّله", ""
    AddField tdf, "Terms", "TEXT", 255, False, "", _
             "", "", "الشروط (الدفع والتسليم)", "تُطبع في العرض"
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "QuotationID", True, True, False
    AddIndex tdf, "UX_QuotationNumber", "QuotationNumber", False, True, False
    AddIndex tdf, "IX_QuoteDate", "QuoteDate", False, False, False
    AddIndex tdf, "IX_Status", "Status", False, False, False
    EndTable tdf, "عروض الأسعار للعملاء: عرض سعر لعميل (docs/75): مسودة، ثم «إصدار» بصلاحية حتى تاريخ (تُحسب قيمته وضريبته ويُطبع)، ثم يتحول بضغطة إلى طلبية أو فاتورة بيع، أو يرفضه العميل. العرض الصادر بعد تاريخ صلاحيته «منتهي» ولا يتحول.", "", ""
End Sub

Private Sub CreateTable_QuotationLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "QuotationLines") Then Exit Sub
    AddField tdf, "QuotationLineID", "AUTO", 0, False, "", _
             "", "", "رقم السطر", ""
    AddField tdf, "QuotationID", "LONG", 0, True, "", _
             "", "", "عرض السعر", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "الصنف", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             ">0", "الكمية أكبر من صفر", "الكمية", ""
    AddField tdf, "UnitPrice", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "سعر البيع", ""
    AddField tdf, "NetAmount", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الصافي بدون الضريبة", ""
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الضريبة", ""
    AddField tdf, "LineTotal", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "الإجمالي شامل الضريبة", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "QuotationLineID", True, True, False
    AddIndex tdf, "IX_QuotationID", "QuotationID", False, False, False
    EndTable tdf, "أسطر عروض الأسعار: الأصناف وكمياتها وسعر البيع (بالوحدة الصغرى، والسعر كسعر الصنف: شامل الضريبة أو بدونها حسب الإعدادات). الصافي والضريبة والإجمالي تُحسب عند الإصدار بحساب الفاتورة نفسه.", "", ""
End Sub

Private Sub CreateTable_PurchaseOrders()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PurchaseOrders") Then Exit Sub
    AddField tdf, "PurchaseOrderID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "OrderNumber", "TEXT", 20, True, "", _
             "", "", "رقم أمر الشراء", ""
    AddField tdf, "OrderDate", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الأمر", ""
    AddField tdf, "SupplierID", "LONG", 0, True, "", _
             "", "", "المورد", ""
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "المخزن الذي يستلم", ""
    AddField tdf, "ExpectedDate", "DATE", 0, False, "", _
             "", "", "موعد الاستلام المتوقع", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""APPROVED"",""PARTIAL"",""RECEIVED"",""INVOICED"",""CANCELLED"",""CLOSED"")", "مسودة، معتمد، مستلم جزئيًا، مستلم، مفوتر، ملغى، مغلق", "الحالة", ""
    AddField tdf, "ApprovedAt", "DATETIME", 0, False, "", _
             "", "", "وقت الاعتماد", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "سجّله", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "PurchaseOrderID", True, True, False
    AddIndex tdf, "UX_OrderNumber", "OrderNumber", False, True, False
    AddIndex tdf, "IX_OrderDate", "OrderDate", False, False, False
    AddIndex tdf, "IX_Status", "Status", False, False, False
    EndTable tdf, "أوامر الشراء: أمر شراء لمورد (docs/74): مسودة (يدويًا أو من اقتراح الشراء)، ثم «اعتماد» فتُحسب كمياته «تحت الطلب»، ثم الاستلام بأذونات الاستلام منه (كليًا أو جزئيًا) ثم فوترتها، أو الإلغاء.", "", ""
End Sub

Private Sub CreateTable_PurchaseOrderLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PurchaseOrderLines") Then Exit Sub
    AddField tdf, "PurchaseOrderLineID", "AUTO", 0, False, "", _
             "", "", "رقم السطر", ""
    AddField tdf, "PurchaseOrderID", "LONG", 0, True, "", _
             "", "", "أمر الشراء", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "الصنف", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             ">0", "الكمية أكبر من صفر", "الكمية", ""
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "سعر الشراء بدون الضريبة", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "PurchaseOrderLineID", True, True, False
    AddIndex tdf, "IX_PurchaseOrderID", "PurchaseOrderID", False, False, False
    EndTable tdf, "أسطر أوامر الشراء: الأصناف وكمياتها وسعر الشراء (بدون الضريبة كفاتورة المشتريات). المستلم = أسطر أذونات الاستلام المرحّلة المرتبطة بالسطر، وتحت الطلب = الكمية ناقص المستلم ما دام الأمر مفتوحًا.", "", ""
End Sub

Private Sub CreateTable_RepDays()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "RepDays") Then Exit Sub
    AddField tdf, "RepDayID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "DayNumber", "TEXT", 20, True, "", _
             "", "", "رقم اليوم", ""
    AddField tdf, "DayDate", "DATE", 0, True, "Date()", _
             "", "", "التاريخ", ""
    AddField tdf, "SalesRepID", "LONG", 0, True, "", _
             "", "", "المندوب", ""
    AddField tdf, "WarehouseID", "LONG", 0, True, "", _
             "", "", "مخزن السيارة", ""
    AddField tdf, "CashBoxID", "LONG", 0, True, "", _
             "", "", "صندوق العهدة", ""
    AddField tdf, "StoreID", "LONG", 0, True, "1", _
             "", "", "المخزن الذي يحمّل منه ويفرّغ فيه", ""
    AddField tdf, "Status", "TEXT", 10, True, """OPEN""", _
             "In (""OPEN"",""SETTLED"")", "OPEN مفتوح، SETTLED تمت تسويته", "الحالة", ""
    AddField tdf, "OpenedAt", "DATETIME", 0, True, "Now()", _
             "", "", "وقت الفتح", ""
    AddField tdf, "SettledAt", "DATETIME", 0, False, "", _
             "", "", "وقت التسوية", ""
    AddField tdf, "StockCountID", "LONG", 0, False, "", _
             "", "", "جرد السيارة في التسوية", ""
    AddField tdf, "ClosingID", "LONG", 0, False, "", _
             "", "", "تصفية صندوق العهدة في التسوية", ""
    AddField tdf, "GoodsShortage", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "عجز بضاعة السيارة المحمَّل على المندوب سلفة", "صافي فرق جرد السيارة في اليوم إن كان عجزًا وللمندوب مستخدم (docs/66)"
    AddField tdf, "AdvanceEmployeeID", "LONG", 0, False, "", _
             "", "", "الموظف المحمَّل عليه العجز", "مستخدم المندوب (SalesReps.EmployeeID)"
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "فتحه", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "RepDayID", True, True, False
    AddIndex tdf, "UX_DayNumber", "DayNumber", False, True, False
    AddIndex tdf, "IX_DayDate", "DayDate", False, False, False
    AddIndex tdf, "IX_Status", "Status", False, False, False
    EndTable tdf, "أيام المندوبين: يوم بيع المندوب من السيارة (docs/63): يُفتح لمندوب له مخزن سيارة وصندوق عهدة؛ التحميل والتفريغ تحويلات مخزنية، والبيع والمرتجع والتحصيل من مخزن السيارة وصندوق العهدة، ثم التسوية: جرد السيارة وتصفية الصندوق.", "", ""
End Sub

Private Sub CreateTable_RouteStops()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "RouteStops") Then Exit Sub
    AddField tdf, "RouteStopID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "SalesRepID", "LONG", 0, True, "", _
             "", "", "المندوب", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "", _
             "", "", "العميل", ""
    AddField tdf, "VisitWeekday", "BYTE", 0, True, "1", _
             "Between 1 And 7", "1 الأحد ... 7 السبت", "يوم الزيارة", ""
    AddField tdf, "StopOrder", "INT", 0, True, "0", _
             "", "", "الترتيب في خط السير", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "نشط", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "RouteStopID", True, True, False
    AddIndex tdf, "UX_SalesRepID_CustomerID_VisitWeekday", "SalesRepID,CustomerID,VisitWeekday", False, True, False
    EndTable tdf, "خط سير المندوبين: أيام زيارة كل عميل لكل مندوب (docs/64): منها تُنشأ خطة زيارات اليوم.", "", ""
End Sub

Private Sub CreateTable_RepVisits()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "RepVisits") Then Exit Sub
    AddField tdf, "RepVisitID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "VisitDate", "DATE", 0, True, "Date()", _
             "", "", "تاريخ الزيارة", ""
    AddField tdf, "SalesRepID", "LONG", 0, True, "", _
             "", "", "المندوب", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "", _
             "", "", "العميل", ""
    AddField tdf, "IsPlanned", "BOOL", 0, False, "False", _
             "", "", "من خط السير", ""
    AddField tdf, "StopOrder", "INT", 0, True, "0", _
             "", "", "الترتيب", ""
    AddField tdf, "Result", "TEXT", 10, True, """PENDING""", _
             "In (""PENDING"",""ORDER"",""SALE"",""PAYMENT"",""NO_SALE"",""CLOSED"")", "لم تتم، طلبية، بيع، تحصيل، بلا نتيجة، المحل مغلق", "النتيجة", ""
    AddField tdf, "VisitedAt", "DATETIME", 0, False, "", _
             "", "", "وقت تسجيل الزيارة", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "سجّلها", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "RepVisitID", True, True, False
    AddIndex tdf, "UX_VisitDate_SalesRepID_CustomerID", "VisitDate,SalesRepID,CustomerID", False, True, False
    AddIndex tdf, "IX_SalesRepID", "SalesRepID", False, False, False
    EndTable tdf, "زيارات المندوبين: زيارة مندوب لعميل في يوم (docs/64): من خطة اليوم (خط السير) أو خارجها، ونتيجتها: طلبية، أو بيع، أو تحصيل، أو لا شيء، أو المحل مغلق.", "", ""
End Sub

Private Sub CreateTable_RepPrices()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "RepPrices") Then Exit Sub
    AddField tdf, "RepPriceID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "SalesRepID", "LONG", 0, True, "", _
             "", "", "المندوب", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "الصنف", ""
    AddField tdf, "UnitPrice", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "سعر البيع للمندوب", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "RepPriceID", True, True, False
    AddIndex tdf, "UX_SalesRepID_ProductID", "SalesRepID,ProductID", False, True, False
    EndTable tdf, "أسعار المندوبين: قائمة أسعار المندوب (docs/64): سعر بيع خاص لصنف عندما يبيع المندوب (أو يبيع المكتب باسمه).", "", ""
End Sub

Private Sub CreateTable_SalesOrderLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SalesOrderLines") Then Exit Sub
    AddField tdf, "SalesOrderLineID", "AUTO", 0, False, "", _
             "", "", "رقم السطر", ""
    AddField tdf, "SalesOrderID", "LONG", 0, True, "", _
             "", "", "الطلبية", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "الصنف", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             ">0", "الكمية أكبر من صفر", "الكمية المطلوبة", ""
    AddField tdf, "UnitPrice", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "سعر البيع", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الإنشاء", ""
    AddIndex tdf, "PrimaryKey", "SalesOrderLineID", True, True, False
    AddIndex tdf, "IX_SalesOrderID", "SalesOrderID", False, False, False
    EndTable tdf, "أسطر طلبيات العملاء: الأصناف وكمياتها وسعر البيع (شامل الضريبة كما في نقطة البيع). المُسلَّم = أسطر أذونات التسليم المرحّلة المرتبطة بالسطر، والمحجوز = الكمية ناقص المُسلَّم ما دامت الطلبية مفتوحة.", "", ""
End Sub

Private Sub CreateTable_StockCounts()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "StockCounts") Then Exit Sub
    AddField tdf, "StockCountID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "CountNumber", "TEXT", 20, True, "", _
             "", "", "رقم الجرد", ""
    AddField tdf, "CountDate", "DATETIME", 0, True, "Now()", _
             "", "", "تاريخ الجرد", ""
    AddField tdf, "CategoryID", "LONG", 0, False, "", _
             "", "", "تصنيف محدد (اختياري)", ""
    AddField tdf, "Status", "TEXT", 10, True, """OPEN""", _
             "In (""OPEN"",""POSTED"",""CANCELLED"")", "OPEN مفتوح، POSTED مُرحّل، CANCELLED ملغى", "الحالة", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "أجراه", ""
    AddField tdf, "PostedAt", "DATETIME", 0, False, "", _
             "", "", "تاريخ الترحيل", ""
    AddField tdf, "PostedByID", "LONG", 0, False, "", _
             "", "", "رحّله", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "المخزن", ""
    AddIndex tdf, "PrimaryKey", "StockCountID", True, True, False
    AddIndex tdf, "UX_CountNumber", "CountNumber", False, True, False
    EndTable tdf, "جلسات الجرد: رأس عملية الجرد؛ تبقى مفتوحة حتى الترحيل الذي ينشئ حركات التسوية.", "", ""
End Sub

Private Sub CreateTable_StockCountDetails()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "StockCountDetails") Then Exit Sub
    AddField tdf, "StockCountDetailID", "AUTO", 0, False, "", _
             "", "", "رقم السطر الداخلي", ""
    AddField tdf, "StockCountID", "LONG", 0, True, "", _
             "", "", "الجرد", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "المنتج", ""
    AddField tdf, "SystemQuantity", "QTY", 0, True, "0", _
             "", "", "الكمية المسجلة", ""
    AddField tdf, "ActualQuantity", "QTY", 0, False, "", _
             "Is Null Or >=0", "الكمية الفعلية لا يمكن أن تكون سالبة", "الكمية الفعلية", ""
    AddField tdf, "Difference", "QTY", 0, True, "0", _
             "", "", "الفرق", "ActualQuantity - SystemQuantity"
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "المبلغ لا يمكن أن يكون سالبًا", "تكلفة الوحدة", ""
    AddField tdf, "DifferenceValue", "MONEY", 0, True, "0", _
             "", "", "قيمة الفرق", "سالب = عجز، موجب = زيادة"
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "ملاحظات", ""
    AddIndex tdf, "PrimaryKey", "StockCountDetailID", True, True, False
    AddIndex tdf, "UX_StockCountID_ProductID", "StockCountID,ProductID", False, True, False
    EndTable tdf, "تفاصيل الجرد: الكمية المسجلة والفعلية والفرق لكل صنف في جلسة الجرد.", "", ""
End Sub

Private Sub CreateTable_AuditLog()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "AuditLog") Then Exit Sub
    AddField tdf, "LogID", "AUTO", 0, False, "", _
             "", "", "رقم السجل", ""
    AddField tdf, "LogDate", "DATETIME", 0, True, "Now()", _
             "", "", "التاريخ", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "الموظف", ""
    AddField tdf, "ActionType", "TEXT", 30, True, "", _
             "", "", "نوع العملية", ""
    AddField tdf, "ObjectName", "TEXT", 50, False, "", _
             "", "", "الكائن", ""
    AddField tdf, "RecordID", "TEXT", 30, False, "", _
             "", "", "رقم السجل المتأثر", ""
    AddField tdf, "Details", "MEMO", 0, False, "", _
             "", "", "التفاصيل", ""
    AddField tdf, "ComputerName", "TEXT", 50, False, "", _
             "", "", "اسم الجهاز", ""
    AddField tdf, "RecordLabel", "TEXT", 100, False, "", _
             "", "", "السجل", "اسم السجل أو رقمه المقروء (المنتج، رقم المصروف...)"
    AddIndex tdf, "PrimaryKey", "LogID", True, True, False
    AddIndex tdf, "IX_LogDate", "LogDate", False, False, False
    AddIndex tdf, "IX_ActionType", "ActionType", False, False, False
    EndTable tdf, "سجل العمليات: سجل التدقيق: الدخول والخروج، وإضافة أي سجل أو تعديله أو حذفه (والحقول في AuditChanges)، وعمليات المستندات والعمليات الحساسة (تجاوز المخزون، تعديل الأسعار، النسخ الاحتياطي).", "", ""
End Sub

Private Sub CreateTable_AuditChanges()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "AuditChanges") Then Exit Sub
    AddField tdf, "ChangeID", "AUTO", 0, False, "", _
             "", "", "رقم داخلي", ""
    AddField tdf, "LogID", "LONG", 0, True, "", _
             "", "", "العملية", ""
    AddField tdf, "LineNo", "INT", 0, True, "0", _
             "", "", "الترتيب", ""
    AddField tdf, "FieldName", "TEXT", 64, True, "", _
             "", "", "الحقل", ""
    AddField tdf, "FieldCaption", "TEXT", 100, False, "", _
             "", "", "اسم الحقل", ""
    AddField tdf, "OldValue", "TEXT", 255, False, "", _
             "", "", "القيمة قبل", ""
    AddField tdf, "NewValue", "TEXT", 255, False, "", _
             "", "", "القيمة بعد", ""
    AddIndex tdf, "PrimaryKey", "ChangeID", True, True, False
    AddIndex tdf, "IX_LogID", "LogID", False, False, False
    EndTable tdf, "تفاصيل سجل التدقيق: حقول كل عملية في سجل التدقيق: القيمة قبل وبعد (الإضافة: بعد فقط، الحذف: قبل فقط).", "", ""
End Sub

Private Sub CreateTable_LabelSettings()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "LabelSettings") Then Exit Sub
    AddField tdf, "LabelSettingID", "LONG", 0, True, "1", _
             "=1", "يسمح بسجل إعدادات واحد فقط", "رقم الإعداد", ""
    AddField tdf, "PrinterName", "TEXT", 255, False, "", _
             "", "", "طابعة الملصقات", "فارغ = الطابعة الافتراضية"
    AddField tdf, "LabelWidth", "QTY", 0, True, "38", _
             "Between 15 And 210", "عرض الملصق من 15 إلى 210 مم", "عرض الملصق (مم)", ""
    AddField tdf, "LabelHeight", "QTY", 0, True, "25", _
             "Between 10 And 297", "ارتفاع الملصق من 10 إلى 297 مم", "ارتفاع الملصق (مم)", ""
    AddField tdf, "LabelsAcross", "BYTE", 0, True, "1", _
             "Between 1 And 10", "من 1 إلى 10 ملصقات في الصف", "عدد الملصقات في الصف", ""
    AddField tdf, "ColumnGap", "QTY", 0, True, "2", _
             "Between 0 And 50", "من 0 إلى 50 مم", "المسافة بين الأعمدة (مم)", ""
    AddField tdf, "RowGap", "QTY", 0, True, "0", _
             "Between 0 And 50", "من 0 إلى 50 مم", "المسافة بين الصفوف (مم)", ""
    AddField tdf, "MarginTop", "QTY", 0, True, "0", _
             "Between 0 And 50", "من 0 إلى 50 مم", "الهامش العلوي (مم)", ""
    AddField tdf, "MarginBottom", "QTY", 0, True, "0", _
             "Between 0 And 50", "من 0 إلى 50 مم", "الهامش السفلي (مم)", ""
    AddField tdf, "MarginLeft", "QTY", 0, True, "0", _
             "Between 0 And 50", "من 0 إلى 50 مم", "الهامش الأيسر (مم)", ""
    AddField tdf, "MarginRight", "QTY", 0, True, "0", _
             "Between 0 And 50", "من 0 إلى 50 مم", "الهامش الأيمن (مم)", ""
    AddField tdf, "BarHeight", "QTY", 0, True, "10", _
             "Between 3 And 100", "ارتفاع الباركود من 3 إلى 100 مم", "ارتفاع الباركود (مم)", ""
    AddField tdf, "BarWidth", "QTY", 0, True, "0.25", _
             "Between 0.1 And 1", "عرض أرفع خط من 0.1 إلى 1 مم (المعتاد 0.25 - 0.33)", "عرض أرفع خط (مم)", ""
    AddField tdf, "TopLine1", "TEXT", 10, True, """STORE""", _
             "In (""NONE"",""STORE"",""NAME"",""PRICE"",""CODE"",""BARCODE"")", "اختر من القائمة", "السطر الأول أعلى الباركود", ""
    AddField tdf, "TopLine2", "TEXT", 10, True, """NAME""", _
             "In (""NONE"",""STORE"",""NAME"",""PRICE"",""CODE"",""BARCODE"")", "اختر من القائمة", "السطر الثاني أعلى الباركود", ""
    AddField tdf, "BottomLine1", "TEXT", 10, True, """BARCODE""", _
             "In (""NONE"",""STORE"",""NAME"",""PRICE"",""CODE"",""BARCODE"")", "اختر من القائمة", "السطر الأول أسفل الباركود", ""
    AddField tdf, "BottomLine2", "TEXT", 10, True, """PRICE""", _
             "In (""NONE"",""STORE"",""NAME"",""PRICE"",""CODE"",""BARCODE"")", "اختر من القائمة", "السطر الثاني أسفل الباركود", ""
    AddField tdf, "ShortName", "TEXT", 30, False, "", _
             "", "", "الاسم المختصر للمحل", "يُطبع إذا اخترت «الاسم المختصر»"
    AddField tdf, "FontSize", "BYTE", 0, True, "7", _
             "Between 5 And 16", "حجم الخط من 5 إلى 16", "حجم الخط", ""
    AddField tdf, "ScalePrefixes", "TEXT", 20, False, "", _
             "", "", "بادئات باركود الميزان", "مثل 20,21 (docs/86): باركود من 13 رقمًا يبدأ بإحداها = رمز الصنف ثم الوزن أو السعر؛ فارغ = لا ميزان"
    AddField tdf, "ScaleItemDigits", "BYTE", 0, True, "5", _
             "Between 4 And 6", "من 4 إلى 6 أرقام", "عدد أرقام رمز الصنف في باركود الميزان", ""
    AddField tdf, "ScaleValueKind", "TEXT", 6, True, """WEIGHT""", _
             "In (""WEIGHT"",""PRICE"")", "WEIGHT = الوزن بالجرام، PRICE = السعر بالهللة أو القرش", "باركود الميزان يحمل", ""
    AddIndex tdf, "PrimaryKey", "LabelSettingID", True, True, False
    EndTable tdf, "إعدادات ملصقات الباركود: سجل واحد: مقاس الملصق والورق والهوامش، وحجم الباركود، والنصوص أعلاه وأسفله.", "", ""
End Sub

Private Sub CreateTable_EInvoiceLog()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "EInvoiceLog") Then Exit Sub
    AddField tdf, "LogID", "AUTO", 0, False, "", _
             "", "", "رقم السجل", ""
    AddField tdf, "LoggedAt", "DATETIME", 0, True, "Now()", _
             "", "", "الوقت", ""
    AddField tdf, "Country", "TEXT", 2, True, "", _
             "", "", "الدولة", ""
    AddField tdf, "DocKind", "TEXT", 10, False, "", _
             "", "", "نوع المستند", "SALE أو RETURN، فارغ لطلبات الجهاز"
    AddField tdf, "DocID", "LONG", 0, False, "", _
             "", "", "رقم المستند الداخلي", ""
    AddField tdf, "DocNumber", "TEXT", 30, False, "", _
             "", "", "رقم المستند", ""
    AddField tdf, "Action", "TEXT", 20, True, "", _
             "", "", "العملية", "SEND، STATUS، TOKEN، ONBOARD..."
    AddField tdf, "Endpoint", "TEXT", 255, False, "", _
             "", "", "العنوان", ""
    AddField tdf, "HttpStatus", "INT", 0, False, "0", _
             "", "", "رمز الرد", ""
    AddField tdf, "Result", "TEXT", 12, True, "", _
             "In (""OK"",""WARNING"",""REJECTED"",""ERROR"",""NETWORK"")", "نتيجة غير معروفة", "النتيجة", ""
    AddField tdf, "Message", "TEXT", 255, False, "", _
             "", "", "الرسالة", ""
    AddField tdf, "RequestBody", "MEMO", 0, False, "", _
             "", "", "الطلب", ""
    AddField tdf, "ResponseBody", "MEMO", 0, False, "", _
             "", "", "الرد", ""
    AddField tdf, "DurationMs", "LONG", 0, False, "0", _
             "", "", "المدة (مللي ثانية)", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "الموظف", "بدون علاقة: Employees قريب من حد الفهارس"
    AddIndex tdf, "PrimaryKey", "LogID", True, True, False
    AddIndex tdf, "IX_LoggedAt", "LoggedAt", False, False, False
    AddIndex tdf, "IX_DocKind_DocID", "DocKind,DocID", False, False, False
    EndTable tdf, "سجل الفاتورة الإلكترونية: كل طلب للمنظومة الإلكترونية (هيئة الزكاة والضريبة والجمارك أو مصلحة الضرائب المصرية) ورده: الإرسال والاستعلام وتسجيل الجهاز.", "", ""
End Sub

Private Sub CreateTable_OfficeSyncLog()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "OfficeSyncLog") Then Exit Sub
    AddField tdf, "OfficeSyncLogID", "AUTO", 0, False, "", _
             "", "", "رقم السجل", ""
    AddField tdf, "RunAt", "DATETIME", 0, True, "Now()", _
             "", "", "الوقت", ""
    AddField tdf, "ComputerName", "TEXT", 64, False, "", _
             "", "", "الجهاز", ""
    AddField tdf, "RunKind", "TEXT", 10, True, """MANUAL""", _
             "In (""AUTO"",""MANUAL"")", "AUTO = تلقائي، MANUAL = يدوي", "طريقة التشغيل", ""
    AddField tdf, "JournalAdded", "LONG", 0, False, "0", _
             "", "", "قيود جديدة", ""
    AddField tdf, "JournalUpdated", "LONG", 0, False, "0", _
             "", "", "قيود معدّلة", ""
    AddField tdf, "JournalRemoved", "LONG", 0, False, "0", _
             "", "", "قيود محذوفة", ""
    AddField tdf, "EInvoicesSent", "LONG", 0, False, "0", _
             "", "", "فواتير أُرسلت", ""
    AddField tdf, "EInvoicesFailed", "LONG", 0, False, "0", _
             "", "", "فواتير لم تُرسل", ""
    AddField tdf, "EInvoicesChecked", "LONG", 0, False, "0", _
             "", "", "فواتير تمت متابعتها", ""
    AddField tdf, "Problem", "TEXT", 255, False, "", _
             "", "", "المشكلة", "فارغ = تم بلا مشكلة"
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "الموظف", "بدون علاقة: Employees قريب من حد الفهارس"
    AddIndex tdf, "PrimaryKey", "OfficeSyncLogID", True, True, False
    AddIndex tdf, "IX_RunAt", "RunAt", False, False, False
    EndTable tdf, "سجل مهام المكتب: كل تشغيل لمهام المكتب في Access: تحديث القيود من مستندات الويب ونقاط البيع وتطبيق المندوب، وإرسال الفواتير الإلكترونية المعلّقة ومتابعتها.", "", ""
End Sub

'------------------------------------------------------------------------------
' Generated: lookup / initial data
'------------------------------------------------------------------------------
Private Sub SeedAll()
    Seed_Settings
    Seed_Sequences
    Seed_Roles
    Seed_Permissions
    Seed_RolePermissions
    Seed_Employees
    Seed_Screens
    Seed_Categories
    Seed_Units
    Seed_PaymentMethods
    Seed_Currencies
    Seed_CurrencyRates
    Seed_CashBoxes
    Seed_Warehouses
    Seed_Customers
    Seed_SalaryTaxBrackets
    Seed_MessageTemplates
    Seed_ExpenseTypes
    Seed_Accounts
    Seed_JournalSourceTypes
    Seed_TransactionTypes
    Seed_StockParties
    Seed_LabelSettings
End Sub

Private Sub Seed_Settings()
    If Not BeginSeed("Settings", False) Then Exit Sub
    ExecSeed "INSERT INTO [Settings] ([SettingID], [StoreName], [CountryCode], [VATRate], [PricesIncludeVAT], [AllowNegativeStock], [CurrencyCode], [DefaultCustomerID], [ZatcaPhase], [LastInvoiceHash], [BackupKeepCount], [SlowMovingDays], [ReceiptFooter]) VALUES (1, 'اسم المحل', 'SA', 0.15, True, False, 'SAR', 1, 1, 'NWZlY2ViNjZmZmM4NmYzOGQ5NTI3ODZjNmQ2OTZjNzljMmRiYzIzOWRkNGU5MWI0NjcyOWQ3M2EyN2ZiNTdlOQ==', 30, 90, 'شكرًا لزيارتكم')"
    EndSeed "Settings", 1
End Sub

Private Sub Seed_Sequences()
    If Not BeginSeed("Sequences", True) Then Exit Sub
    SeedRow "[SequenceName] = 'SALES_INVOICE'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('SALES_INVOICE', 'INV-', 1, 6, 'فواتير المبيعات')"
    SeedRow "[SequenceName] = 'SALES_RETURN'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('SALES_RETURN', 'CRN-', 1, 6, 'مرتجعات المبيعات (إشعار دائن)')"
    SeedRow "[SequenceName] = 'PURCHASE_INVOICE'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('PURCHASE_INVOICE', 'PUR-', 1, 6, 'فواتير المشتريات')"
    SeedRow "[SequenceName] = 'PURCHASE_RETURN'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('PURCHASE_RETURN', 'PRT-', 1, 6, 'مرتجعات المشتريات')"
    SeedRow "[SequenceName] = 'CUSTOMER_PAYMENT'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('CUSTOMER_PAYMENT', 'RCV-', 1, 6, 'سندات القبض من العملاء')"
    SeedRow "[SequenceName] = 'SUPPLIER_PAYMENT'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('SUPPLIER_PAYMENT', 'PAY-', 1, 6, 'سندات الصرف للموردين')"
    SeedRow "[SequenceName] = 'EXPENSE'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('EXPENSE', 'EXP-', 1, 6, 'المصروفات')"
    SeedRow "[SequenceName] = 'SALES_REP'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('SALES_REP', 'REP-', 1, 3, 'أكواد المندوبين')"
    SeedRow "[SequenceName] = 'COMMISSION_RUN'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('COMMISSION_RUN', 'COM-', 1, 5, 'مسيرات العمولات')"
    SeedRow "[SequenceName] = 'STOCK_COUNT'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('STOCK_COUNT', 'CNT-', 1, 5, 'جلسات الجرد')"
    SeedRow "[SequenceName] = 'STOCK_ADJUST'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('STOCK_ADJUST', 'ADJ-', 1, 6, 'حركات المخزون اليدوية')"
    SeedRow "[SequenceName] = 'STOCK_TRANSFER'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('STOCK_TRANSFER', 'STT-', 1, 6, 'التحويل بين المخازن')"
    SeedRow "[SequenceName] = 'STOCK_ISSUE'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('STOCK_ISSUE', 'SIS-', 1, 6, 'سندات الصرف المخزني')"
    SeedRow "[SequenceName] = 'STOCK_RECEIPT'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('STOCK_RECEIPT', 'SRC-', 1, 6, 'سندات الاستلام المخزني')"
    SeedRow "[SequenceName] = 'DELIVERY_NOTE'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('DELIVERY_NOTE', 'DLV-', 1, 6, 'أذونات التسليم للعملاء')"
    SeedRow "[SequenceName] = 'RECEIPT_NOTE'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('RECEIPT_NOTE', 'GRN-', 1, 6, 'أذونات الاستلام من الموردين')"
    SeedRow "[SequenceName] = 'SALES_ORDER'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('SALES_ORDER', 'SO-', 1, 6, 'طلبيات العملاء')"
    SeedRow "[SequenceName] = 'PURCHASE_ORDER'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('PURCHASE_ORDER', 'PO-', 1, 6, 'أوامر الشراء')"
    SeedRow "[SequenceName] = 'QUOTATION'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('QUOTATION', 'QT-', 1, 6, 'عروض الأسعار للعملاء')"
    SeedRow "[SequenceName] = 'SERIAL_REPAIR'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('SERIAL_REPAIR', 'RPR-', 1, 6, 'طلبات الصيانة والضمان')"
    SeedRow "[SequenceName] = 'LOYALTY_COUPON'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('LOYALTY_COUPON', 'LP-', 1, 6, 'كوبونات استبدال نقاط الولاء')"
    SeedRow "[SequenceName] = 'GIFT_CARD'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('GIFT_CARD', 'GC-', 1, 6, 'بطاقات الهدايا')"
    SeedRow "[SequenceName] = 'LANDED_COST'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('LANDED_COST', 'LC-', 1, 6, 'تكاليف الاستيراد على فواتير الشراء')"
    SeedRow "[SequenceName] = 'ASSEMBLY'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('ASSEMBLY', 'ASM-', 1, 6, 'أوامر التجميع والتصنيع')"
    SeedRow "[SequenceName] = 'HR_CONTRACT'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('HR_CONTRACT', 'HRC-', 1, 6, 'عقود الموظفين')"
    SeedRow "[SequenceName] = 'APPROVAL'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('APPROVAL', 'APR-', 1, 6, 'طلبات الاعتماد')"
    SeedRow "[SequenceName] = 'REP_DAY'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('REP_DAY', 'RD-', 1, 6, 'أيام المندوبين (البيع من السيارة)')"
    SeedRow "[SequenceName] = 'PRODUCT_CODE'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('PRODUCT_CODE', 'P', 1, 5, 'أكواد المنتجات')"
    SeedRow "[SequenceName] = 'ZATCA_ICV'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('ZATCA_ICV', Null, 1, 0, 'عدّاد ICV لمستندات فاتورة')"
    SeedRow "[SequenceName] = 'CASH_IN'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('CASH_IN', 'CIN-', 1, 6, 'سندات قبض النقدية (الخزينة)')"
    SeedRow "[SequenceName] = 'CASH_OUT'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('CASH_OUT', 'COT-', 1, 6, 'سندات صرف النقدية (الخزينة)')"
    SeedRow "[SequenceName] = 'CASH_TRANSFER'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('CASH_TRANSFER', 'TRF-', 1, 6, 'التحويل بين الصناديق')"
    SeedRow "[SequenceName] = 'CASH_CLOSING'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('CASH_CLOSING', 'CLS-', 1, 6, 'تصفية يومية الكاشير')"
    SeedRow "[SequenceName] = 'JOURNAL'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('JOURNAL', 'JV-', 1, 6, 'قيود اليومية')"
    SeedRow "[SequenceName] = 'MANUAL_ENTRY'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('MANUAL_ENTRY', 'MJ-', 1, 6, 'القيود اليدوية')"
    SeedRow "[SequenceName] = 'BANK_TX'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('BANK_TX', 'BNK-', 1, 6, 'الحركات البنكية')"
    SeedRow "[SequenceName] = 'BANK_RECON'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('BANK_RECON', 'REC-', 1, 6, 'التسويات البنكية')"
    SeedRow "[SequenceName] = 'CHEQUE'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('CHEQUE', 'CHQ-', 1, 6, 'الشيكات الواردة والصادرة')"
    SeedRow "[SequenceName] = 'FIXED_ASSET'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('FIXED_ASSET', 'FA-', 1, 5, 'الأصول الثابتة')"
    SeedRow "[SequenceName] = 'PAYROLL'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('PAYROLL', 'PAY-', 1, 5, 'مسيرات الرواتب')"
    SeedRow "[SequenceName] = 'DEPRECIATION'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('DEPRECIATION', 'DEP-', 1, 6, 'قيود الإهلاك الشهرية')"
    SeedRow "[SequenceName] = 'ASSET_REVAL'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('ASSET_REVAL', 'AR-', 1, 5, 'إعادة تقييم الأصول الثابتة')"
    SeedRow "[SequenceName] = 'ASSET_TRANSFER'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('ASSET_TRANSFER', 'AT-', 1, 5, 'نقل الأصول الثابتة بين مراكز التكلفة')"
    EndSeed "Sequences", 43
End Sub

Private Sub Seed_Roles()
    If Not BeginSeed("Roles", False) Then Exit Sub
    ExecSeed "INSERT INTO [Roles] ([RoleID], [RoleCode], [RoleName], [Description]) VALUES (1, 'ADMIN', 'مدير النظام', 'جميع الصلاحيات')"
    ExecSeed "INSERT INTO [Roles] ([RoleID], [RoleCode], [RoleName], [Description]) VALUES (2, 'MANAGER', 'مدير', 'المبيعات والمشتريات والمخزون والتقارير')"
    ExecSeed "INSERT INTO [Roles] ([RoleID], [RoleCode], [RoleName], [Description]) VALUES (3, 'CASHIER', 'كاشير', 'المبيعات والعملاء فقط')"
    EndSeed "Roles", 3
End Sub

Private Sub Seed_Permissions()
    If Not BeginSeed("Permissions", True) Then Exit Sub
    If SeedRow("[PermissionKey] = 'SALES_POS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('SALES_POS', 'نقطة البيع', 'المبيعات', 10)") Then GrantNewPermission "SALES_POS", "1,2,3"
    If SeedRow("[PermissionKey] = 'SALES_VIEW'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('SALES_VIEW', 'عرض وإعادة طباعة الفواتير', 'المبيعات', 11)") Then GrantNewPermission "SALES_VIEW", "1,2,3"
    If SeedRow("[PermissionKey] = 'SALES_RETURN'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('SALES_RETURN', 'مرتجعات المبيعات', 'المبيعات', 12)") Then GrantNewPermission "SALES_RETURN", "1,2"
    If SeedRow("[PermissionKey] = 'PRICE_OVERRIDE'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('PRICE_OVERRIDE', 'تعديل سعر البيع في الفاتورة', 'المبيعات', 13)") Then GrantNewPermission "PRICE_OVERRIDE", "1,2"
    If SeedRow("[PermissionKey] = 'DISCOUNT_OVERRIDE'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('DISCOUNT_OVERRIDE', 'خصم أعلى من الحد المسموح', 'المبيعات', 14)") Then GrantNewPermission "DISCOUNT_OVERRIDE", "1,2"
    If SeedRow("[PermissionKey] = 'ALLOW_NEGATIVE_STOCK'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('ALLOW_NEGATIVE_STOCK', 'البيع بكمية أكبر من المتوفر', 'المبيعات', 15)") Then GrantNewPermission "ALLOW_NEGATIVE_STOCK", "1"
    If SeedRow("[PermissionKey] = 'SALES_ORDERS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('SALES_ORDERS', 'طلبيات العملاء: التسجيل والاعتماد والتجهيز والإلغاء', 'المبيعات', 16)") Then GrantNewPermission "SALES_ORDERS", "1,2"
    If SeedRow("[PermissionKey] = 'REP_DAYS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('REP_DAYS', 'يوم المندوب: تحميل السيارة والبيع باسمه وتسويته', 'المبيعات', 17)") Then GrantNewPermission "REP_DAYS", "1,2"
    If SeedRow("[PermissionKey] = 'REP_ROUTES'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('REP_ROUTES', 'خط السير وزيارات المندوبين وأسعارهم', 'المبيعات', 18)") Then GrantNewPermission "REP_ROUTES", "1,2"
    If SeedRow("[PermissionKey] = 'QUOTATIONS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('QUOTATIONS', 'عروض الأسعار للعملاء: التسجيل والإصدار والتحويل', 'المبيعات', 19)") Then GrantNewPermission "QUOTATIONS", "1,2"
    If SeedRow("[PermissionKey] = 'CUSTOMERS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('CUSTOMERS', 'إدارة العملاء', 'العملاء', 20)") Then GrantNewPermission "CUSTOMERS", "1,2,3"
    If SeedRow("[PermissionKey] = 'CUSTOMER_PAYMENTS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('CUSTOMER_PAYMENTS', 'سندات القبض', 'العملاء', 21)") Then GrantNewPermission "CUSTOMER_PAYMENTS", "1,2,3"
    If SeedRow("[PermissionKey] = 'INSTALLMENTS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('INSTALLMENTS', 'البيع بالتقسيط: جداول الأقساط وتحصيلها', 'العملاء', 22)") Then GrantNewPermission "INSTALLMENTS", "1,2"
    If SeedRow("[PermissionKey] = 'LOYALTY'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('LOYALTY', 'نقاط الولاء وبطاقات الهدايا', 'العملاء', 23)") Then GrantNewPermission "LOYALTY", "1,2"
    If SeedRow("[PermissionKey] = 'PURCHASES'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('PURCHASES', 'فواتير المشتريات', 'المشتريات', 30)") Then GrantNewPermission "PURCHASES", "1,2"
    If SeedRow("[PermissionKey] = 'PURCHASE_RETURN'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('PURCHASE_RETURN', 'مرتجعات المشتريات', 'المشتريات', 31)") Then GrantNewPermission "PURCHASE_RETURN", "1,2"
    If SeedRow("[PermissionKey] = 'PURCHASE_ORDERS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('PURCHASE_ORDERS', 'أوامر الشراء واقتراح الشراء', 'المشتريات', 32)") Then GrantNewPermission "PURCHASE_ORDERS", "1,2"
    If SeedRow("[PermissionKey] = 'LANDED_COSTS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('LANDED_COSTS', 'تكاليف الاستيراد: توزيعها على أصناف فاتورة الشراء وترحيلها', 'المشتريات', 33)") Then GrantNewPermission "LANDED_COSTS", "1,2"
    If SeedRow("[PermissionKey] = 'SUPPLIERS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('SUPPLIERS', 'إدارة الموردين', 'الموردون', 40)") Then GrantNewPermission "SUPPLIERS", "1,2"
    If SeedRow("[PermissionKey] = 'SUPPLIER_PAYMENTS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('SUPPLIER_PAYMENTS', 'سندات الصرف', 'الموردون', 41)") Then GrantNewPermission "SUPPLIER_PAYMENTS", "1,2"
    If SeedRow("[PermissionKey] = 'PRODUCTS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('PRODUCTS', 'إدارة المنتجات والأسعار', 'المخزون', 50)") Then GrantNewPermission "PRODUCTS", "1,2"
    If SeedRow("[PermissionKey] = 'INVENTORY_ADJUST'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('INVENTORY_ADJUST', 'إضافة وخصم مخزون يدوي', 'المخزون', 51)") Then GrantNewPermission "INVENTORY_ADJUST", "1,2"
    If SeedRow("[PermissionKey] = 'SERIALS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('SERIALS', 'الأرقام التسلسلية والضمان والصيانة', 'المخزون', 53)") Then GrantNewPermission "SERIALS", "1,2"
    If SeedRow("[PermissionKey] = 'BATCHES'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('BATCHES', 'التشغيلات وتواريخ الانتهاء والإتلاف', 'المخزون', 53)") Then GrantNewPermission "BATCHES", "1,2"
    If SeedRow("[PermissionKey] = 'STOCK_COUNT'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('STOCK_COUNT', 'الجرد', 'المخزون', 52)") Then GrantNewPermission "STOCK_COUNT", "1,2"
    If SeedRow("[PermissionKey] = 'STOCK_TRANSFER'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('STOCK_TRANSFER', 'التحويل بين المخازن: الإرسال والاستلام', 'المخزون', 53)") Then GrantNewPermission "STOCK_TRANSFER", "1,2"
    If SeedRow("[PermissionKey] = 'STOCK_DOCS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('STOCK_DOCS', 'سندات الصرف والاستلام المخزني وجهاتها', 'المخزون', 54)") Then GrantNewPermission "STOCK_DOCS", "1,2"
    If SeedRow("[PermissionKey] = 'STOCK_NOTES'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('STOCK_NOTES', 'أذونات التسليم للعملاء والاستلام من الموردين', 'المخزون', 55)") Then GrantNewPermission "STOCK_NOTES", "1,2"
    If SeedRow("[PermissionKey] = 'ASSEMBLY'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('ASSEMBLY', 'التجميع والتصنيع: مكونات الأصناف وأوامر التجميع', 'المخزون', 56)") Then GrantNewPermission "ASSEMBLY", "1,2"
    If SeedRow("[PermissionKey] = 'EXPENSES'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('EXPENSES', 'المصروفات', 'المصروفات', 60)") Then GrantNewPermission "EXPENSES", "1,2"
    If SeedRow("[PermissionKey] = 'CASH_BOX'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('CASH_BOX', 'الخزينة: سندات القبض والصرف والتحويل والصناديق', 'الخزينة', 65)") Then GrantNewPermission "CASH_BOX", "1,2"
    If SeedRow("[PermissionKey] = 'CASH_CLOSING'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('CASH_CLOSING', 'تصفية يومية الكاشير', 'الخزينة', 66)") Then GrantNewPermission "CASH_CLOSING", "1,2,3"
    If SeedRow("[PermissionKey] = 'CASH_ALL_BOXES'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('CASH_ALL_BOXES', 'الصرف والتحويل من كل الصناديق (لا من صناديقه فقط)', 'الخزينة', 69)") Then GrantNewPermission "CASH_ALL_BOXES", "1,2"
    If SeedRow("[PermissionKey] = 'JOURNAL'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('JOURNAL', 'قيود اليومية ودليل الحسابات وميزان المراجعة', 'الحسابات', 75)") Then GrantNewPermission "JOURNAL", "1,2"
    If SeedRow("[PermissionKey] = 'MANUAL_ENTRY'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('MANUAL_ENTRY', 'القيود اليدوية: إضافة وتعديل وحذف', 'الحسابات', 76)") Then GrantNewPermission "MANUAL_ENTRY", "1,2"
    If SeedRow("[PermissionKey] = 'PERIOD_CLOSE'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('PERIOD_CLOSE', 'إقفال الفترات والسنة المالية وإعادة فتحها', 'الحسابات', 77)") Then GrantNewPermission "PERIOD_CLOSE", "1"
    If SeedRow("[PermissionKey] = 'VAT_RETURN'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('VAT_RETURN', 'إقرار ضريبة القيمة المضافة: الاعتماد والسداد', 'الحسابات', 78)") Then GrantNewPermission "VAT_RETURN", "1,2"
    If SeedRow("[PermissionKey] = 'BANKS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('BANKS', 'البنوك: الحسابات والحركات البنكية والتسوية البنكية', 'الخزينة', 67)") Then GrantNewPermission "BANKS", "1,2"
    If SeedRow("[PermissionKey] = 'CHEQUES'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('CHEQUES', 'الشيكات الواردة والصادرة: التسجيل والتحصيل والارتداد', 'الخزينة', 68)") Then GrantNewPermission "CHEQUES", "1,2"
    If SeedRow("[PermissionKey] = 'FIXED_ASSETS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('FIXED_ASSETS', 'الأصول الثابتة والإهلاك', 'الحسابات', 79)") Then GrantNewPermission "FIXED_ASSETS", "1,2"
    If SeedRow("[PermissionKey] = 'PAYROLL'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('PAYROLL', 'مسير الرواتب: الإعداد والترحيل والصرف', 'الحسابات', 80)") Then GrantNewPermission "PAYROLL", "1,2"
    If SeedRow("[PermissionKey] = 'BUDGET'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('BUDGET', 'الموازنة التقديرية: الإعداد والمقارنة بالفعلي', 'الحسابات', 81)") Then GrantNewPermission "BUDGET", "1,2"
    If SeedRow("[PermissionKey] = 'HR'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('HR', 'الموارد البشرية: وثائق الموظفين وعقودهم والحضور والانصراف', 'الحسابات', 82)") Then GrantNewPermission "HR", "1,2"
    If SeedRow("[PermissionKey] = 'CURRENCIES'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('CURRENCIES', 'العملات وأسعارها', 'الحسابات', 84)") Then GrantNewPermission "CURRENCIES", "1,2"
    If SeedRow("[PermissionKey] = 'OPENING_BALANCES'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('OPENING_BALANCES', 'أرصدة بداية التشغيل: تاريخها وأرصدة الحسابات والعملاء والموردين والصناديق والبنوك والمخزون', 'الحسابات', 85)") Then GrantNewPermission "OPENING_BALANCES", "1,2"
    If SeedRow("[PermissionKey] = 'SALES_REPS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('SALES_REPS', 'المندوبين: البيانات والأهداف والعمولات وتقاريرهم', 'المبيعات', 15)") Then GrantNewPermission "SALES_REPS", "1,2"
    If SeedRow("[PermissionKey] = 'REPORTS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('REPORTS', 'التقارير التشغيلية', 'التقارير', 70)") Then GrantNewPermission "REPORTS", "1,2"
    If SeedRow("[PermissionKey] = 'REPORTS_PROFIT'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('REPORTS_PROFIT', 'تقارير الأرباح والضريبة', 'التقارير', 71)") Then GrantNewPermission "REPORTS_PROFIT", "1,2"
    If SeedRow("[PermissionKey] = 'DASHBOARD_FINANCIAL'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('DASHBOARD_FINANCIAL', 'الأرقام المالية في لوحة التحكم', 'التقارير', 72)") Then GrantNewPermission "DASHBOARD_FINANCIAL", "1,2"
    If SeedRow("[PermissionKey] = 'SETTINGS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('SETTINGS', 'إعدادات المحل', 'النظام', 80)") Then GrantNewPermission "SETTINGS", "1"
    If SeedRow("[PermissionKey] = 'USERS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('USERS', 'المستخدمون والصلاحيات', 'النظام', 81)") Then GrantNewPermission "USERS", "1"
    If SeedRow("[PermissionKey] = 'BACKUP'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('BACKUP', 'النسخ الاحتياطي', 'النظام', 82)") Then GrantNewPermission "BACKUP", "1"
    If SeedRow("[PermissionKey] = 'APPROVALS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('APPROVALS', 'سير الاعتماد: مستويات الاعتماد ومتابعة كل الطلبات', 'النظام', 86)") Then GrantNewPermission "APPROVALS", "1"
    If SeedRow("[PermissionKey] = 'ATTACHMENTS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('ATTACHMENTS', 'المرفقات: إرفاق الملفات بالمستندات وفتحها وحذفها', 'النظام', 87)") Then GrantNewPermission "ATTACHMENTS", "1,2"
    If SeedRow("[PermissionKey] = 'MESSAGES'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('MESSAGES', 'الرسائل: إرسال الفواتير والتذكير بالسداد وجاهزية الطلبيات برسالة نصية أو واتساب', 'المبيعات', 88)") Then GrantNewPermission "MESSAGES", "1,2"
    If SeedRow("[PermissionKey] = 'SQL_SERVER'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('SQL_SERVER', 'قاعدة SQL Server: الاتصال ونقل البيانات وتشغيل البرنامج على الخادم', 'النظام', 84)") Then GrantNewPermission "SQL_SERVER", "1"
    If SeedRow("[PermissionKey] = 'OFFICE_SYNC'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('OFFICE_SYNC', 'مهام المكتب: تحديث القيود وإرسال الفواتير الإلكترونية لمستندات الويب ونقاط البيع', 'النظام', 85)") Then GrantNewPermission "OFFICE_SYNC", "1"
    If SeedRow("[PermissionKey] = 'AUDIT_LOG'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('AUDIT_LOG', 'سجل التدقيق: من أضاف أو عدّل أو حذف، والقيم قبل وبعد', 'النظام', 83)") Then GrantNewPermission "AUDIT_LOG", "1"
    If SeedRow("[PermissionKey] = 'EINVOICE'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('EINVOICE', 'الفاتورة الإلكترونية: المتابعة وإعادة الإرسال', 'المبيعات', 16)") Then GrantNewPermission "EINVOICE", "1,2"
    EndSeed "Permissions", 59
End Sub

Private Sub Seed_RolePermissions()
    If Not BeginSeed("RolePermissions", False) Then Exit Sub
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'SALES_POS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'SALES_VIEW')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'SALES_RETURN')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'PRICE_OVERRIDE')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'DISCOUNT_OVERRIDE')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'ALLOW_NEGATIVE_STOCK')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'SALES_ORDERS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'REP_DAYS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'REP_ROUTES')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'QUOTATIONS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'CUSTOMERS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'CUSTOMER_PAYMENTS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'INSTALLMENTS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'LOYALTY')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'PURCHASES')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'PURCHASE_RETURN')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'PURCHASE_ORDERS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'LANDED_COSTS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'SUPPLIERS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'SUPPLIER_PAYMENTS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'PRODUCTS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'INVENTORY_ADJUST')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'SERIALS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'BATCHES')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'STOCK_COUNT')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'STOCK_TRANSFER')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'STOCK_DOCS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'STOCK_NOTES')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'ASSEMBLY')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'EXPENSES')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'CASH_BOX')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'CASH_CLOSING')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'CASH_ALL_BOXES')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'JOURNAL')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'MANUAL_ENTRY')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'PERIOD_CLOSE')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'VAT_RETURN')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'BANKS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'CHEQUES')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'FIXED_ASSETS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'PAYROLL')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'BUDGET')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'HR')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'CURRENCIES')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'OPENING_BALANCES')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'SALES_REPS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'REPORTS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'REPORTS_PROFIT')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'DASHBOARD_FINANCIAL')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'SETTINGS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'USERS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'BACKUP')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'APPROVALS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'ATTACHMENTS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'MESSAGES')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'SQL_SERVER')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'OFFICE_SYNC')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'AUDIT_LOG')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (1, 'EINVOICE')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'SALES_POS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'SALES_VIEW')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'SALES_RETURN')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'PRICE_OVERRIDE')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'DISCOUNT_OVERRIDE')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'SALES_ORDERS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'REP_DAYS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'REP_ROUTES')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'QUOTATIONS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'CUSTOMERS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'CUSTOMER_PAYMENTS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'INSTALLMENTS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'LOYALTY')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'PURCHASES')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'PURCHASE_RETURN')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'PURCHASE_ORDERS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'LANDED_COSTS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'SUPPLIERS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'SUPPLIER_PAYMENTS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'PRODUCTS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'INVENTORY_ADJUST')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'SERIALS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'BATCHES')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'STOCK_COUNT')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'STOCK_TRANSFER')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'STOCK_DOCS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'STOCK_NOTES')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'ASSEMBLY')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'EXPENSES')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'CASH_BOX')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'CASH_CLOSING')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'CASH_ALL_BOXES')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'JOURNAL')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'MANUAL_ENTRY')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'VAT_RETURN')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'BANKS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'CHEQUES')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'FIXED_ASSETS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'PAYROLL')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'BUDGET')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'HR')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'CURRENCIES')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'OPENING_BALANCES')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'SALES_REPS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'REPORTS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'REPORTS_PROFIT')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'DASHBOARD_FINANCIAL')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'ATTACHMENTS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'MESSAGES')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (2, 'EINVOICE')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (3, 'SALES_POS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (3, 'SALES_VIEW')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (3, 'CUSTOMERS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (3, 'CUSTOMER_PAYMENTS')"
    ExecSeed "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (3, 'CASH_CLOSING')"
    EndSeed "RolePermissions", 114
End Sub

Private Sub Seed_Employees()
    If Not BeginSeed("Employees", False) Then Exit Sub
    ExecSeed "INSERT INTO [Employees] ([EmployeeID], [EmployeeName], [JobTitle], [Username], [RoleID], [MaxDiscountPercent], [MustChangePassword], [IsActive]) VALUES (1, 'مدير النظام', 'مدير النظام', 'admin', 1, 1, True, True)"
    EndSeed "Employees", 1
End Sub

Private Sub Seed_Screens()
    If Not BeginSeed("Screens", True) Then Exit Sub
    SeedRow "[ScreenName] = 'frmPOS'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmPOS', 'نقطة البيع (المحلات)', 'المبيعات', 10, 'SALES_POS', True, False, False)"
    SeedRow "[ScreenName] = 'frmTouchPOS'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmTouchPOS', 'نقطة البيع (المطاعم)', 'المبيعات', 20, 'SALES_POS', True, False, False)"
    SeedRow "[ScreenName] = 'frmCafePOS'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCafePOS', 'نقطة البيع (الكافيهات)', 'المبيعات', 30, 'SALES_POS', True, False, False)"
    SeedRow "[ScreenName] = 'frmSalesInvoice'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSalesInvoice', 'عرض الفواتير وإعادة طباعتها', 'المبيعات', 40, 'SALES_VIEW', False, False, False)"
    SeedRow "[ScreenName] = 'frmSalesReturn'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSalesReturn', 'مرتجعات المبيعات', 'المبيعات', 50, 'SALES_RETURN', True, False, False)"
    SeedRow "[ScreenName] = 'frmCustomers'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCustomers', 'العملاء', 'العملاء', 60, 'CUSTOMERS', True, True, True)"
    SeedRow "[ScreenName] = 'frmCustomerPayment'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCustomerPayment', 'سندات القبض من العملاء', 'العملاء', 70, 'CUSTOMER_PAYMENTS', True, False, False)"
    SeedRow "[ScreenName] = 'frmPurchaseInvoice'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmPurchaseInvoice', 'فواتير المشتريات', 'المشتريات', 80, 'PURCHASES', True, False, False)"
    SeedRow "[ScreenName] = 'frmPurchaseView'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmPurchaseView', 'عرض فواتير المشتريات', 'المشتريات', 90, 'PURCHASES', False, False, False)"
    SeedRow "[ScreenName] = 'frmPurchaseReturn'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmPurchaseReturn', 'مرتجعات المشتريات', 'المشتريات', 100, 'PURCHASE_RETURN', True, False, False)"
    SeedRow "[ScreenName] = 'frmSuppliers'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSuppliers', 'الموردون', 'الموردون', 110, 'SUPPLIERS', True, True, True)"
    SeedRow "[ScreenName] = 'frmSupplierPayment'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSupplierPayment', 'سندات الصرف للموردين', 'الموردون', 120, 'SUPPLIER_PAYMENTS', True, False, False)"
    SeedRow "[ScreenName] = 'frmProducts'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmProducts', 'المنتجات والأسعار', 'المخزون', 130, 'PRODUCTS', True, True, True)"
    SeedRow "[ScreenName] = 'frmCategories'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCategories', 'التصنيفات', 'المخزون', 140, 'PRODUCTS', True, True, True)"
    SeedRow "[ScreenName] = 'frmUnits'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmUnits', 'الوحدات', 'المخزون', 150, 'PRODUCTS', True, True, True)"
    SeedRow "[ScreenName] = 'frmProductUnits'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmProductUnits', 'وحدات الأصناف', 'المخزون', 160, 'PRODUCTS', True, True, True)"
    SeedRow "[ScreenName] = 'frmPriceLists'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmPriceLists', 'قوائم الأسعار', 'المبيعات', 170, 'PRODUCTS', True, True, True)"
    SeedRow "[ScreenName] = 'frmPriceListItems'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmPriceListItems', 'أسعار قوائم الأسعار', 'المبيعات', 180, 'PRODUCTS', True, True, True)"
    SeedRow "[ScreenName] = 'frmPromotions'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmPromotions', 'العروض والخصومات', 'المبيعات', 190, 'PRODUCTS', True, True, True)"
    SeedRow "[ScreenName] = 'frmCoupons'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCoupons', 'كوبونات الخصم', 'المبيعات', 200, 'PRODUCTS', True, True, True)"
    SeedRow "[ScreenName] = 'frmInventory'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmInventory', 'المخزون والحركات اليدوية', 'المخزون', 210, 'PRODUCTS', True, False, False)"
    SeedRow "[ScreenName] = 'frmStockCount'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmStockCount', 'الجرد', 'المخزون', 220, 'STOCK_COUNT', True, False, False)"
    SeedRow "[ScreenName] = 'frmBarcodeLabels'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmBarcodeLabels', 'ملصقات الباركود', 'المخزون', 230, 'PRODUCTS', False, False, False)"
    SeedRow "[ScreenName] = 'frmLabelSettings'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmLabelSettings', 'إعدادات الملصقات', 'المخزون', 240, 'PRODUCTS', False, True, False)"
    SeedRow "[ScreenName] = 'frmExpenses'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmExpenses', 'المصروفات', 'المصروفات', 250, 'EXPENSES', True, True, True)"
    SeedRow "[ScreenName] = 'frmExpenseTypes'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmExpenseTypes', 'أنواع المصروفات', 'المصروفات', 260, 'EXPENSES', True, True, True)"
    SeedRow "[ScreenName] = 'frmRecurring'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmRecurring', 'المصروفات المتكررة', 'المصروفات', 270, 'EXPENSES', True, True, True)"
    SeedRow "[ScreenName] = 'frmTreasury'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmTreasury', 'الخزينة', 'الخزينة', 280, 'CASH_CLOSING', False, False, False)"
    SeedRow "[ScreenName] = 'frmCashVoucher'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCashVoucher', 'سندات النقدية والتحويل', 'الخزينة', 290, 'CASH_BOX', True, False, False)"
    SeedRow "[ScreenName] = 'frmCashClosing'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCashClosing', 'تصفية يومية الكاشير', 'الخزينة', 300, 'CASH_CLOSING', True, False, False)"
    SeedRow "[ScreenName] = 'frmCashBoxes'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCashBoxes', 'الصناديق', 'الخزينة', 310, 'CASH_BOX', True, True, True)"
    SeedRow "[ScreenName] = 'frmWarehouses'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmWarehouses', 'المخازن', 'المخزون', 320, 'PRODUCTS', True, True, True)"
    SeedRow "[ScreenName] = 'frmStockTransfer'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmStockTransfer', 'التحويل بين المخازن', 'المخزون', 330, 'STOCK_TRANSFER', True, True, True)"
    SeedRow "[ScreenName] = 'frmStockParties'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmStockParties', 'جهات الصرف والاستلام المخزني', 'المخزون', 340, 'STOCK_DOCS', True, True, True)"
    SeedRow "[ScreenName] = 'frmStockDocument'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmStockDocument', 'سندات الصرف والاستلام المخزني', 'المخزون', 350, 'STOCK_DOCS', True, True, True)"
    SeedRow "[ScreenName] = 'frmStockNote'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmStockNote', 'أذونات التسليم والاستلام', 'المخزون', 360, 'STOCK_NOTES', True, True, True)"
    SeedRow "[ScreenName] = 'frmSalesOrder'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSalesOrder', 'طلبيات العملاء', 'المبيعات', 370, 'SALES_ORDERS', True, True, True)"
    SeedRow "[ScreenName] = 'frmPurchaseOrder'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmPurchaseOrder', 'أوامر الشراء', 'المشتريات', 380, 'PURCHASE_ORDERS', True, True, True)"
    SeedRow "[ScreenName] = 'frmQuotation'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmQuotation', 'عروض الأسعار للعملاء', 'المبيعات', 390, 'QUOTATIONS', True, True, True)"
    SeedRow "[ScreenName] = 'frmRepDay'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmRepDay', 'يوم المندوب والبيع من السيارة', 'المبيعات', 400, 'REP_DAYS', True, True, True)"
    SeedRow "[ScreenName] = 'frmRepVisits'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmRepVisits', 'زيارات المندوبين وخطة اليوم', 'المبيعات', 410, 'REP_ROUTES', True, True, True)"
    SeedRow "[ScreenName] = 'frmRouteStops'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmRouteStops', 'خط سير المندوبين', 'المبيعات', 420, 'REP_ROUTES', True, True, True)"
    SeedRow "[ScreenName] = 'frmRepPrices'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmRepPrices', 'أسعار المندوبين', 'المبيعات', 430, 'REP_ROUTES', True, True, True)"
    SeedRow "[ScreenName] = 'frmCashBoxUsers'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCashBoxUsers', 'أمناء الصناديق', 'الخزينة', 440, 'CASH_ALL_BOXES', True, True, True)"
    SeedRow "[ScreenName] = 'frmCashTransfers'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCashTransfers', 'استلام التحويلات بين الصناديق', 'الخزينة', 450, 'CASH_CLOSING', False, True, True)"
    SeedRow "[ScreenName] = 'frmAccounting'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmAccounting', 'المحاسبة والمالية', 'الحسابات', 460, Null, False, False, False)"
    SeedRow "[ScreenName] = 'frmJournal'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmJournal', 'قيود اليومية', 'الحسابات', 470, 'JOURNAL', False, False, False)"
    SeedRow "[ScreenName] = 'frmAccounts'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmAccounts', 'دليل الحسابات', 'الحسابات', 480, 'JOURNAL', True, True, True)"
    SeedRow "[ScreenName] = 'frmManualEntry'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmManualEntry', 'القيود اليدوية', 'الحسابات', 490, 'MANUAL_ENTRY', True, True, True)"
    SeedRow "[ScreenName] = 'frmLedger'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmLedger', 'كشف حساب ودفتر الأستاذ', 'الحسابات', 500, 'JOURNAL', False, False, False)"
    SeedRow "[ScreenName] = 'frmFinancials'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmFinancials', 'القوائم المالية', 'الحسابات', 510, 'REPORTS_PROFIT', False, False, False)"
    SeedRow "[ScreenName] = 'frmPeriodClosing'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmPeriodClosing', 'إقفال الفترات والسنة المالية', 'الحسابات', 520, 'PERIOD_CLOSE', False, False, False)"
    SeedRow "[ScreenName] = 'frmFiscalPeriods'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmFiscalPeriods', 'الفترات المالية', 'الحسابات', 530, 'PERIOD_CLOSE', True, False, True)"
    SeedRow "[ScreenName] = 'frmVatReturn'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmVatReturn', 'إقرار ضريبة القيمة المضافة', 'الحسابات', 540, 'VAT_RETURN', True, True, True)"
    SeedRow "[ScreenName] = 'frmOpeningBalances'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmOpeningBalances', 'أرصدة بداية التشغيل', 'الحسابات', 550, 'OPENING_BALANCES', True, True, True)"
    SeedRow "[ScreenName] = 'frmAging'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmAging', 'أعمار الديون (العملاء والموردون)', 'التقارير', 560, 'REPORTS', False, False, False)"
    SeedRow "[ScreenName] = 'frmBanks'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmBanks', 'البنوك', 'الخزينة', 570, 'BANKS', True, True, True)"
    SeedRow "[ScreenName] = 'frmBankTx'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmBankTx', 'الحركات البنكية', 'الخزينة', 580, 'BANKS', True, False, True)"
    SeedRow "[ScreenName] = 'frmBankRecon'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmBankRecon', 'التسوية البنكية', 'الخزينة', 590, 'BANKS', True, True, False)"
    SeedRow "[ScreenName] = 'frmCheques'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCheques', 'الشيكات الواردة والصادرة', 'الخزينة', 600, 'CHEQUES', True, True, True)"
    SeedRow "[ScreenName] = 'frmAssets'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmAssets', 'الأصول الثابتة', 'الحسابات', 610, 'FIXED_ASSETS', True, True, True)"
    SeedRow "[ScreenName] = 'frmDepreciation'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmDepreciation', 'الإهلاك الشهري', 'الحسابات', 620, 'FIXED_ASSETS', True, False, True)"
    SeedRow "[ScreenName] = 'frmAssetChanges'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmAssetChanges', 'إعادة تقييم الأصول ونقلها', 'الحسابات', 630, 'FIXED_ASSETS', True, False, True)"
    SeedRow "[ScreenName] = 'frmPayroll'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmPayroll', 'مسير الرواتب', 'الحسابات', 640, 'PAYROLL', True, True, True)"
    SeedRow "[ScreenName] = 'frmSalaryTaxBrackets'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSalaryTaxBrackets', 'شرائح ضريبة كسب العمل', 'الحسابات', 650, 'PAYROLL', True, True, True)"
    SeedRow "[ScreenName] = 'frmCostCenters'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCostCenters', 'مراكز التكلفة والفروع', 'الحسابات', 660, 'JOURNAL', True, True, True)"
    SeedRow "[ScreenName] = 'frmBudget'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmBudget', 'الموازنة التقديرية', 'الحسابات', 670, 'BUDGET', True, True, True)"
    SeedRow "[ScreenName] = 'frmCurrencies'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCurrencies', 'العملات', 'الحسابات', 680, 'CURRENCIES', True, True, True)"
    SeedRow "[ScreenName] = 'frmSalesReps'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSalesReps', 'المندوبين', 'المبيعات', 690, 'SALES_REPS', True, True, True)"
    SeedRow "[ScreenName] = 'frmRepTargets'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmRepTargets', 'أهداف المندوبين', 'المبيعات', 700, 'SALES_REPS', True, True, True)"
    SeedRow "[ScreenName] = 'frmCommissions'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCommissions', 'عمولات المندوبين', 'المبيعات', 710, 'SALES_REPS', True, True, True)"
    SeedRow "[ScreenName] = 'frmCurrencyRates'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCurrencyRates', 'أسعار العملات', 'الحسابات', 720, 'CURRENCIES', True, True, True)"
    SeedRow "[ScreenName] = 'frmAllocation'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmAllocation', 'ربط السداد بالفواتير', 'العملاء', 730, 'CUSTOMER_PAYMENTS', True, False, True)"
    SeedRow "[ScreenName] = 'frmReportCenter'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmReportCenter', 'التقارير', 'التقارير', 740, 'REPORTS', False, False, False)"
    SeedRow "[ScreenName] = 'frmSearch'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSearch', 'البحث', 'النظام', 750, Null, False, False, False)"
    SeedRow "[ScreenName] = 'frmSettings'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSettings', 'إعدادات المحل', 'النظام', 760, 'SETTINGS', False, True, False)"
    SeedRow "[ScreenName] = 'frmUsers'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmUsers', 'المستخدمون', 'النظام', 770, 'USERS', True, True, False)"
    SeedRow "[ScreenName] = 'frmRoles'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmRoles', 'الأدوار والصلاحيات', 'النظام', 780, 'USERS', False, True, False)"
    SeedRow "[ScreenName] = 'frmUserScreens'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmUserScreens', 'صلاحيات الشاشات للمستخدمين', 'النظام', 790, 'USERS', False, True, False)"
    SeedRow "[ScreenName] = 'frmAuditLog'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmAuditLog', 'سجل التدقيق', 'النظام', 800, 'AUDIT_LOG', False, False, False)"
    SeedRow "[ScreenName] = 'frmBackup'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmBackup', 'النسخ الاحتياطي', 'النظام', 810, 'BACKUP', False, False, False)"
    SeedRow "[ScreenName] = 'frmSqlServer'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSqlServer', 'قاعدة البيانات على SQL Server', 'النظام', 820, 'SQL_SERVER', False, False, False)"
    SeedRow "[ScreenName] = 'frmOfficeSync'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmOfficeSync', 'مهام المكتب', 'النظام', 830, 'OFFICE_SYNC', False, False, False)"
    SeedRow "[ScreenName] = 'frmEnglishNames'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmEnglishNames', 'الأسماء الإنجليزية', 'النظام', 840, 'SETTINGS', False, True, False)"
    SeedRow "[ScreenName] = 'frmEInvoices'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmEInvoices', 'الفاتورة الإلكترونية', 'المبيعات', 850, 'EINVOICE', False, True, False)"
    SeedRow "[ScreenName] = 'frmZatcaSetup'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmZatcaSetup', 'إعداد ربط منصة فاتورة', 'النظام', 860, 'SETTINGS', False, True, False)"
    SeedRow "[ScreenName] = 'frmEtaSetup'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmEtaSetup', 'إعداد ربط منظومة الإيصال الإلكتروني', 'النظام', 870, 'SETTINGS', False, True, False)"
    SeedRow "[ScreenName] = 'frmInstallments'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmInstallments', 'البيع بالتقسيط', 'العملاء', 880, 'INSTALLMENTS', True, False, True)"
    SeedRow "[ScreenName] = 'frmLoyalty'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmLoyalty', 'نقاط الولاء وبطاقات الهدايا', 'العملاء', 890, 'LOYALTY', True, True, True)"
    SeedRow "[ScreenName] = 'frmSerials'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSerials', 'الأرقام التسلسلية والضمان', 'المخزون', 900, 'SERIALS', True, True, True)"
    SeedRow "[ScreenName] = 'frmBatches'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmBatches', 'التشغيلات وتواريخ الانتهاء', 'المخزون', 910, 'BATCHES', True, True, True)"
    SeedRow "[ScreenName] = 'frmLandedCosts'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmLandedCosts', 'تكاليف الاستيراد', 'المشتريات', 920, 'LANDED_COSTS', True, True, True)"
    SeedRow "[ScreenName] = 'frmAssembly'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmAssembly', 'التجميع والتصنيع', 'المخزون', 930, 'ASSEMBLY', True, True, True)"
    SeedRow "[ScreenName] = 'frmHR'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmHR', 'الموارد البشرية: الوثائق والعقود', 'الحسابات', 940, 'HR', True, True, True)"
    SeedRow "[ScreenName] = 'frmAttendance'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmAttendance', 'الحضور والانصراف', 'الحسابات', 950, 'HR', True, True, True)"
    SeedRow "[ScreenName] = 'frmProductVariants'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmProductVariants', 'المقاسات والألوان', 'المخزون', 960, 'PRODUCTS', True, True, False)"
    SeedRow "[ScreenName] = 'frmAttachments'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmAttachments', 'المرفقات', 'النظام', 970, 'ATTACHMENTS', True, False, True)"
    SeedRow "[ScreenName] = 'frmMessages'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmMessages', 'الرسائل SMS وواتساب', 'المبيعات', 980, 'MESSAGES', True, False, False)"
    EndSeed "Screens", 98
End Sub

Private Sub Seed_Categories()
    If Not BeginSeed("Categories", False) Then Exit Sub
    ExecSeed "INSERT INTO [Categories] ([CategoryID], [CategoryName], [Description]) VALUES (1, 'عام', 'تصنيف افتراضي')"
    EndSeed "Categories", 1
End Sub

Private Sub Seed_Units()
    If Not BeginSeed("Units", False) Then Exit Sub
    ExecSeed "INSERT INTO [Units] ([UnitID], [UnitName], [ZatcaUnitCode]) VALUES (1, 'حبة', 'PCE')"
    ExecSeed "INSERT INTO [Units] ([UnitID], [UnitName], [ZatcaUnitCode]) VALUES (2, 'علبة', 'BX')"
    ExecSeed "INSERT INTO [Units] ([UnitID], [UnitName], [ZatcaUnitCode]) VALUES (3, 'كرتون', 'CT')"
    ExecSeed "INSERT INTO [Units] ([UnitID], [UnitName], [ZatcaUnitCode]) VALUES (4, 'باكيت', 'PK')"
    ExecSeed "INSERT INTO [Units] ([UnitID], [UnitName], [ZatcaUnitCode]) VALUES (5, 'كيلو', 'KGM')"
    ExecSeed "INSERT INTO [Units] ([UnitID], [UnitName], [ZatcaUnitCode]) VALUES (6, 'لتر', 'LTR')"
    ExecSeed "INSERT INTO [Units] ([UnitID], [UnitName], [ZatcaUnitCode]) VALUES (7, 'متر', 'MTR')"
    ExecSeed "INSERT INTO [Units] ([UnitID], [UnitName], [ZatcaUnitCode]) VALUES (8, 'طقم', 'SET')"
    EndSeed "Units", 8
End Sub

Private Sub Seed_PaymentMethods()
    If Not BeginSeed("PaymentMethods", False) Then Exit Sub
    ExecSeed "INSERT INTO [PaymentMethods] ([PaymentMethodID], [MethodName], [ZatcaCode], [SortOrder]) VALUES (1, 'نقدي', '10', 1)"
    ExecSeed "INSERT INTO [PaymentMethods] ([PaymentMethodID], [MethodName], [ZatcaCode], [SortOrder]) VALUES (2, 'مدى / بطاقة', '48', 2)"
    ExecSeed "INSERT INTO [PaymentMethods] ([PaymentMethodID], [MethodName], [ZatcaCode], [SortOrder]) VALUES (3, 'تحويل بنكي', '42', 3)"
    ExecSeed "INSERT INTO [PaymentMethods] ([PaymentMethodID], [MethodName], [ZatcaCode], [SortOrder]) VALUES (4, 'محفظة إلكترونية', '1', 4)"
    EndSeed "PaymentMethods", 4
End Sub

Private Sub Seed_Currencies()
    If Not BeginSeed("Currencies", True) Then Exit Sub
    SeedRow "[CurrencyCode] = 'SAR'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('SAR', 'ريال سعودي', 'Saudi Riyal', 'ر.س', 2, 1)"
    SeedRow "[CurrencyCode] = 'USD'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('USD', 'دولار أمريكي', 'US Dollar', '$', 2, 2)"
    SeedRow "[CurrencyCode] = 'EUR'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('EUR', 'يورو', 'Euro', '€', 2, 3)"
    SeedRow "[CurrencyCode] = 'AED'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('AED', 'درهم إماراتي', 'UAE Dirham', 'د.إ', 2, 4)"
    SeedRow "[CurrencyCode] = 'KWD'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('KWD', 'دينار كويتي', 'Kuwaiti Dinar', 'د.ك', 3, 5)"
    SeedRow "[CurrencyCode] = 'BHD'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('BHD', 'دينار بحريني', 'Bahraini Dinar', 'د.ب', 3, 6)"
    SeedRow "[CurrencyCode] = 'QAR'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('QAR', 'ريال قطري', 'Qatari Riyal', 'ر.ق', 2, 7)"
    SeedRow "[CurrencyCode] = 'OMR'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('OMR', 'ريال عماني', 'Omani Rial', 'ر.ع', 3, 8)"
    SeedRow "[CurrencyCode] = 'EGP'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('EGP', 'جنيه مصري', 'Egyptian Pound', 'ج.م', 2, 9)"
    SeedRow "[CurrencyCode] = 'GBP'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('GBP', 'جنيه إسترليني', 'Pound Sterling', '£', 2, 10)"
    SeedRow "[CurrencyCode] = 'CNY'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('CNY', 'يوان صيني', 'Chinese Yuan', '¥', 2, 11)"
    EndSeed "Currencies", 11
End Sub

Private Sub Seed_CurrencyRates()
    If Not BeginSeed("CurrencyRates", True) Then Exit Sub
    SeedRow "[CurrencyRateID] = 1", "INSERT INTO [CurrencyRates] ([CurrencyRateID], [CurrencyCode], [RateDate], [Rate], [Notes]) VALUES (1, 'USD', '2000-01-01', 3.75, 'سعر الربط الرسمي')"
    SeedRow "[CurrencyRateID] = 2", "INSERT INTO [CurrencyRates] ([CurrencyRateID], [CurrencyCode], [RateDate], [Rate], [Notes]) VALUES (2, 'AED', '2000-01-01', 1.0211, 'مرتبط بالدولار')"
    SeedRow "[CurrencyRateID] = 3", "INSERT INTO [CurrencyRates] ([CurrencyRateID], [CurrencyCode], [RateDate], [Rate], [Notes]) VALUES (3, 'BHD', '2000-01-01', 9.9734, 'مرتبط بالدولار')"
    SeedRow "[CurrencyRateID] = 4", "INSERT INTO [CurrencyRates] ([CurrencyRateID], [CurrencyCode], [RateDate], [Rate], [Notes]) VALUES (4, 'QAR', '2000-01-01', 1.0302, 'مرتبط بالدولار')"
    SeedRow "[CurrencyRateID] = 5", "INSERT INTO [CurrencyRates] ([CurrencyRateID], [CurrencyCode], [RateDate], [Rate], [Notes]) VALUES (5, 'OMR', '2000-01-01', 9.7529, 'مرتبط بالدولار')"
    EndSeed "CurrencyRates", 5
End Sub

Private Sub Seed_CashBoxes()
    If Not BeginSeed("CashBoxes", False) Then Exit Sub
    ExecSeed "INSERT INTO [CashBoxes] ([CashBoxID], [BoxName], [BoxType]) VALUES (1, 'الخزينة الرئيسية', 'MAIN')"
    ExecSeed "INSERT INTO [CashBoxes] ([CashBoxID], [BoxName], [BoxType]) VALUES (2, 'صندوق الكاشير', 'CASHIER')"
    EndSeed "CashBoxes", 2
End Sub

Private Sub Seed_Warehouses()
    If Not BeginSeed("Warehouses", False) Then Exit Sub
    ExecSeed "INSERT INTO [Warehouses] ([WarehouseID], [WarehouseCode], [WarehouseName], [WarehouseType]) VALUES (1, 'WH-1', 'المخزن الرئيسي', 'MAIN')"
    EndSeed "Warehouses", 1
End Sub

Private Sub Seed_Customers()
    If Not BeginSeed("Customers", False) Then Exit Sub
    ExecSeed "INSERT INTO [Customers] ([CustomerID], [CustomerName], [AllowCredit], [IsSystem]) VALUES (1, 'عميل نقدي', False, True)"
    EndSeed "Customers", 1
End Sub

Private Sub Seed_SalaryTaxBrackets()
    If Not BeginSeed("SalaryTaxBrackets", False) Then Exit Sub
    ExecSeed "INSERT INTO [SalaryTaxBrackets] ([BracketID], [UpTo], [TaxRate], [FlatAbove]) VALUES (1, 40000, 0, 0)"
    ExecSeed "INSERT INTO [SalaryTaxBrackets] ([BracketID], [UpTo], [TaxRate], [FlatAbove]) VALUES (2, 55000, 0.1, 600000)"
    ExecSeed "INSERT INTO [SalaryTaxBrackets] ([BracketID], [UpTo], [TaxRate], [FlatAbove]) VALUES (3, 70000, 0.15, 700000)"
    ExecSeed "INSERT INTO [SalaryTaxBrackets] ([BracketID], [UpTo], [TaxRate], [FlatAbove]) VALUES (4, 200000, 0.2, 800000)"
    ExecSeed "INSERT INTO [SalaryTaxBrackets] ([BracketID], [UpTo], [TaxRate], [FlatAbove]) VALUES (5, 400000, 0.225, 900000)"
    ExecSeed "INSERT INTO [SalaryTaxBrackets] ([BracketID], [UpTo], [TaxRate], [FlatAbove]) VALUES (6, 1200000, 0.25, 1200000)"
    ExecSeed "INSERT INTO [SalaryTaxBrackets] ([BracketID], [UpTo], [TaxRate], [FlatAbove]) VALUES (7, 0, 0.275, 0)"
    EndSeed "SalaryTaxBrackets", 7
End Sub

Private Sub Seed_MessageTemplates()
    If Not BeginSeed("MessageTemplates", False) Then Exit Sub
    ExecSeed "INSERT INTO [MessageTemplates] ([MessageKind], [TemplateText]) VALUES ('INVOICE', 'عزيزنا {CUSTOMER}، شكرًا لتعاملكم مع {STORE}. فاتورتكم رقم {NUMBER} بتاريخ {DATE} بمبلغ {AMOUNT} {CURRENCY}.')"
    ExecSeed "INSERT INTO [MessageTemplates] ([MessageKind], [TemplateText]) VALUES ('REMINDER', 'عزيزنا {CUSTOMER}، نذكّركم بأن الرصيد المستحق عليكم لدى {STORE} هو {BALANCE} {CURRENCY}. نرجو السداد، وشكرًا.')"
    ExecSeed "INSERT INTO [MessageTemplates] ([MessageKind], [TemplateText]) VALUES ('ORDER_READY', 'عزيزنا {CUSTOMER}، طلبيتكم رقم {NUMBER} لدى {STORE} جاهزة للاستلام.')"
    EndSeed "MessageTemplates", 3
End Sub

Private Sub Seed_ExpenseTypes()
    If Not BeginSeed("ExpenseTypes", False) Then Exit Sub
    ExecSeed "INSERT INTO [ExpenseTypes] ([ExpenseTypeID], [ExpenseTypeName]) VALUES (1, 'الإيجار')"
    ExecSeed "INSERT INTO [ExpenseTypes] ([ExpenseTypeID], [ExpenseTypeName]) VALUES (2, 'الكهرباء')"
    ExecSeed "INSERT INTO [ExpenseTypes] ([ExpenseTypeID], [ExpenseTypeName]) VALUES (3, 'المياه')"
    ExecSeed "INSERT INTO [ExpenseTypes] ([ExpenseTypeID], [ExpenseTypeName]) VALUES (4, 'الإنترنت والاتصالات')"
    ExecSeed "INSERT INTO [ExpenseTypes] ([ExpenseTypeID], [ExpenseTypeName]) VALUES (5, 'النقل')"
    ExecSeed "INSERT INTO [ExpenseTypes] ([ExpenseTypeID], [ExpenseTypeName]) VALUES (6, 'الصيانة')"
    ExecSeed "INSERT INTO [ExpenseTypes] ([ExpenseTypeID], [ExpenseTypeName]) VALUES (7, 'الرواتب')"
    ExecSeed "INSERT INTO [ExpenseTypes] ([ExpenseTypeID], [ExpenseTypeName]) VALUES (8, 'المستلزمات')"
    ExecSeed "INSERT INTO [ExpenseTypes] ([ExpenseTypeID], [ExpenseTypeName]) VALUES (9, 'مصروفات أخرى')"
    EndSeed "ExpenseTypes", 9
End Sub

Private Sub Seed_Accounts()
    If Not BeginSeed("Accounts", True) Then Exit Sub
    SeedRow "[AccountCode] = 1", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1, 'الأصول', 'ASSET', Null, False, True)"
    SeedRow "[AccountCode] = 11", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (11, 'الأصول المتداولة', 'ASSET', 1, False, True)"
    SeedRow "[AccountCode] = 1100", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1100, 'النقدية بالخزينة والصناديق', 'ASSET', 11, False, True)"
    SeedRow "[AccountCode] = 110001", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (110001, 'الخزينة الرئيسية', 'ASSET', 1100, True, True)"
    SeedRow "[AccountCode] = 110002", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (110002, 'صندوق الكاشير', 'ASSET', 1100, True, True)"
    SeedRow "[AccountCode] = 1190", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1190, 'نقدية غير موزعة على صندوق', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1195", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1195, 'نقدية بالطريق بين الصناديق', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1200", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1200, 'مدى والمحافظ تحت التسوية (البنك والشبكة)', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1210", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1210, 'الحسابات البنكية', 'ASSET', 11, False, True)"
    SeedRow "[AccountCode] = 1250", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1250, 'شيكات تحت التحصيل', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1300", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1300, 'ذمم العملاء', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1310", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1310, 'أوراق القبض', 'ASSET', 11, True, False)"
    SeedRow "[AccountCode] = 1350", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1350, 'مخصص الديون المشكوك في تحصيلها', 'ASSET', 11, True, False)"
    SeedRow "[AccountCode] = 1400", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1400, 'المخزون', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1410", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1410, 'بضاعة بالطريق بين المخازن', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1420", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1420, 'إنتاج تحت التشغيل', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1430", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1430, 'بضاعة مسلّمة للعملاء لم تُفوتر', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1500", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1500, 'ضريبة القيمة المضافة - مدخلات', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1600", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1600, 'سلف الموظفين', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1610", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1610, 'العهد النقدية', 'ASSET', 11, True, False)"
    SeedRow "[AccountCode] = 1650", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1650, 'مصروفات مدفوعة مقدمًا', 'ASSET', 11, True, False)"
    SeedRow "[AccountCode] = 1660", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1660, 'إيرادات مستحقة', 'ASSET', 11, True, False)"
    SeedRow "[AccountCode] = 1690", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1690, 'تأمينات لدى الغير', 'ASSET', 11, True, False)"
    SeedRow "[AccountCode] = 12", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (12, 'الأصول غير المتداولة', 'ASSET', 1, False, True)"
    SeedRow "[AccountCode] = 1710", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1710, 'الأثاث والتجهيزات', 'ASSET', 12, True, False)"
    SeedRow "[AccountCode] = 1720", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1720, 'الأجهزة والحاسبات وأنظمة نقاط البيع', 'ASSET', 12, True, False)"
    SeedRow "[AccountCode] = 1730", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1730, 'السيارات ووسائل النقل', 'ASSET', 12, True, False)"
    SeedRow "[AccountCode] = 1740", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1740, 'الديكورات وتحسينات المحل', 'ASSET', 12, True, False)"
    SeedRow "[AccountCode] = 1790", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1790, 'مجمع إهلاك الأصول الثابتة', 'ASSET', 12, True, True)"
    SeedRow "[AccountCode] = 1800", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1800, 'البرامج والتراخيص', 'ASSET', 12, True, False)"
    SeedRow "[AccountCode] = 2", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2, 'الخصوم', 'LIABILITY', Null, False, True)"
    SeedRow "[AccountCode] = 21", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (21, 'الخصوم المتداولة', 'LIABILITY', 2, False, True)"
    SeedRow "[AccountCode] = 2100", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2100, 'ذمم الموردين', 'LIABILITY', 21, True, True)"
    SeedRow "[AccountCode] = 2110", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2110, 'أوراق الدفع (شيكات صادرة)', 'LIABILITY', 21, True, True)"
    SeedRow "[AccountCode] = 2150", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2150, 'بضاعة مستلمة من الموردين لم تُفوتر', 'LIABILITY', 21, True, True)"
    SeedRow "[AccountCode] = 2200", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2200, 'ضريبة القيمة المضافة - مخرجات', 'LIABILITY', 21, True, True)"
    SeedRow "[AccountCode] = 2250", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2250, 'ضريبة القيمة المضافة - التسوية والسداد', 'LIABILITY', 21, True, True)"
    SeedRow "[AccountCode] = 2300", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2300, 'مصروفات مستحقة', 'LIABILITY', 21, True, False)"
    SeedRow "[AccountCode] = 2310", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2310, 'رواتب وأجور مستحقة', 'LIABILITY', 21, True, True)"
    SeedRow "[AccountCode] = 2320", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2320, 'التأمينات الاجتماعية المستحقة', 'LIABILITY', 21, True, True)"
    SeedRow "[AccountCode] = 2330", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2330, 'عمولات مستحقة للمندوبين', 'LIABILITY', 21, True, True)"
    SeedRow "[AccountCode] = 2340", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2340, 'ضريبة كسب العمل المستحقة', 'LIABILITY', 21, True, True)"
    SeedRow "[AccountCode] = 2400", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2400, 'دفعات مقدمة من العملاء', 'LIABILITY', 21, True, False)"
    SeedRow "[AccountCode] = 2500", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2500, 'قروض قصيرة الأجل', 'LIABILITY', 21, True, False)"
    SeedRow "[AccountCode] = 2600", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2600, 'الزكاة المستحقة', 'LIABILITY', 21, True, False)"
    SeedRow "[AccountCode] = 22", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (22, 'الخصوم غير المتداولة', 'LIABILITY', 2, False, True)"
    SeedRow "[AccountCode] = 2700", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2700, 'قروض طويلة الأجل', 'LIABILITY', 22, True, False)"
    SeedRow "[AccountCode] = 2800", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2800, 'مخصص مكافأة نهاية الخدمة', 'LIABILITY', 22, True, False)"
    SeedRow "[AccountCode] = 3", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (3, 'حقوق الملكية', 'EQUITY', Null, False, True)"
    SeedRow "[AccountCode] = 31", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (31, 'رأس المال وجاري المالك', 'EQUITY', 3, False, True)"
    SeedRow "[AccountCode] = 3200", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (3200, 'رأس المال', 'EQUITY', 31, True, False)"
    SeedRow "[AccountCode] = 3100", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (3100, 'جاري المالك', 'EQUITY', 31, True, True)"
    SeedRow "[AccountCode] = 3900", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (3900, 'إجمالي الأرصدة الافتتاحية', 'EQUITY', 31, True, True)"
    SeedRow "[AccountCode] = 32", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (32, 'الأرباح المحتجزة ونتائج الأعمال', 'EQUITY', 3, False, True)"
    SeedRow "[AccountCode] = 3300", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (3300, 'الأرباح المحتجزة', 'EQUITY', 32, True, True)"
    SeedRow "[AccountCode] = 3400", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (3400, 'صافي ربح (خسارة) العام', 'EQUITY', 32, True, False)"
    SeedRow "[AccountCode] = 3500", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (3500, 'فائض إعادة تقييم الأصول الثابتة', 'EQUITY', 32, True, True)"
    SeedRow "[AccountCode] = 4", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (4, 'الإيرادات', 'REVENUE', Null, False, True)"
    SeedRow "[AccountCode] = 41", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (41, 'إيرادات النشاط', 'REVENUE', 4, False, True)"
    SeedRow "[AccountCode] = 4100", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (4100, 'المبيعات', 'REVENUE', 41, True, True)"
    SeedRow "[AccountCode] = 4110", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (4110, 'مردودات المبيعات', 'REVENUE', 41, True, True)"
    SeedRow "[AccountCode] = 4120", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (4120, 'الخصم المسموح به', 'REVENUE', 41, True, False)"
    SeedRow "[AccountCode] = 42", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (42, 'إيرادات أخرى', 'REVENUE', 4, False, True)"
    SeedRow "[AccountCode] = 4200", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (4200, 'إيرادات متنوعة', 'REVENUE', 42, True, True)"
    SeedRow "[AccountCode] = 4300", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (4300, 'زيادة الصناديق', 'REVENUE', 42, True, True)"
    SeedRow "[AccountCode] = 4400", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (4400, 'الخصم المكتسب', 'REVENUE', 42, True, False)"
    SeedRow "[AccountCode] = 4500", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (4500, 'أرباح بيع الأصول الثابتة', 'REVENUE', 42, True, True)"
    SeedRow "[AccountCode] = 5", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5, 'المصروفات', 'EXPENSE', Null, False, True)"
    SeedRow "[AccountCode] = 51", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (51, 'تكلفة المبيعات', 'EXPENSE', 5, False, True)"
    SeedRow "[AccountCode] = 5100", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5100, 'تكلفة البضاعة المباعة', 'EXPENSE', 51, True, True)"
    SeedRow "[AccountCode] = 5200", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5200, 'فروقات وتسويات المخزون', 'EXPENSE', 51, True, True)"
    SeedRow "[AccountCode] = 5250", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5250, 'هالك المخزون', 'EXPENSE', 51, True, True)"
    SeedRow "[AccountCode] = 52", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (52, 'المصروفات التشغيلية والإدارية', 'EXPENSE', 5, False, True)"
    SeedRow "[AccountCode] = 5300", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5300, 'المصروفات حسب النوع', 'EXPENSE', 52, False, True)"
    SeedRow "[AccountCode] = 5500", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5500, 'الرواتب والأجور', 'EXPENSE', 52, True, True)"
    SeedRow "[AccountCode] = 5510", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5510, 'البدلات والحوافز', 'EXPENSE', 52, True, True)"
    SeedRow "[AccountCode] = 5520", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5520, 'التأمينات الاجتماعية', 'EXPENSE', 52, True, True)"
    SeedRow "[AccountCode] = 5530", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5530, 'عمولات المندوبين', 'EXPENSE', 52, True, True)"
    SeedRow "[AccountCode] = 5600", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5600, 'إهلاك الأصول الثابتة', 'EXPENSE', 52, True, True)"
    SeedRow "[AccountCode] = 5610", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5610, 'عمولات البنوك ونقاط البيع', 'EXPENSE', 52, True, True)"
    SeedRow "[AccountCode] = 5620", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5620, 'الرسوم الحكومية والتراخيص', 'EXPENSE', 52, True, False)"
    SeedRow "[AccountCode] = 5630", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5630, 'الدعاية والإعلان', 'EXPENSE', 52, True, False)"
    SeedRow "[AccountCode] = 5640", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5640, 'مستلزمات مصروفة من المخزون للأقسام', 'EXPENSE', 52, True, True)"
    SeedRow "[AccountCode] = 53", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (53, 'مصروفات أخرى', 'EXPENSE', 5, False, True)"
    SeedRow "[AccountCode] = 5400", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5400, 'عجز الصناديق', 'EXPENSE', 53, True, True)"
    SeedRow "[AccountCode] = 5650", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5650, 'خسائر بيع واستبعاد الأصول الثابتة', 'EXPENSE', 53, True, True)"
    SeedRow "[AccountCode] = 5660", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5660, 'خسائر انخفاض قيمة الأصول الثابتة', 'EXPENSE', 53, True, True)"
    SeedRow "[AccountCode] = 5700", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5700, 'الديون المعدومة', 'EXPENSE', 53, True, False)"
    SeedRow "[AccountCode] = 5800", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5800, 'الزكاة', 'EXPENSE', 53, True, False)"
    SeedRow "[AccountCode] = 5900", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5900, 'مصروفات متنوعة', 'EXPENSE', 53, True, True)"
    EndSeed "Accounts", 90
End Sub

Private Sub Seed_JournalSourceTypes()
    If Not BeginSeed("JournalSourceTypes", True) Then Exit Sub
    SeedRow "[SourceType] = 'SALE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('SALE', 'فاتورة بيع', 1)"
    SeedRow "[SourceType] = 'SALES_RETURN'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('SALES_RETURN', 'مرتجع بيع', 2)"
    SeedRow "[SourceType] = 'PURCHASE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('PURCHASE', 'فاتورة شراء', 3)"
    SeedRow "[SourceType] = 'PURCHASE_RETURN'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('PURCHASE_RETURN', 'مرتجع شراء', 4)"
    SeedRow "[SourceType] = 'CUSTOMER_PAYMENT'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('CUSTOMER_PAYMENT', 'سند قبض من عميل', 5)"
    SeedRow "[SourceType] = 'SUPPLIER_PAYMENT'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('SUPPLIER_PAYMENT', 'سند صرف لمورد', 6)"
    SeedRow "[SourceType] = 'EXPENSE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('EXPENSE', 'مصروف', 7)"
    SeedRow "[SourceType] = 'CASH_VOUCHER'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('CASH_VOUCHER', 'سند نقدية', 8)"
    SeedRow "[SourceType] = 'STOCK_MOVE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('STOCK_MOVE', 'حركة مخزون يدوية', 9)"
    SeedRow "[SourceType] = 'STOCK_COUNT'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('STOCK_COUNT', 'تسوية جرد', 10)"
    SeedRow "[SourceType] = 'BOX_OPENING'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('BOX_OPENING', 'رصيد افتتاحي لصندوق', 11)"
    SeedRow "[SourceType] = 'CUSTOMER_OPENING'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('CUSTOMER_OPENING', 'رصيد افتتاحي لعميل', 12)"
    SeedRow "[SourceType] = 'SUPPLIER_OPENING'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('SUPPLIER_OPENING', 'رصيد افتتاحي لمورد', 13)"
    SeedRow "[SourceType] = 'MANUAL'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('MANUAL', 'قيد يدوي', 14)"
    SeedRow "[SourceType] = 'YEAR_CLOSE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('YEAR_CLOSE', 'قيد إقفال السنة', 15)"
    SeedRow "[SourceType] = 'VAT_RETURN'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('VAT_RETURN', 'تسوية إقرار ضريبة القيمة المضافة', 16)"
    SeedRow "[SourceType] = 'VAT_PAYMENT'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('VAT_PAYMENT', 'سداد ضريبة القيمة المضافة', 17)"
    SeedRow "[SourceType] = 'BANK_OPENING'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('BANK_OPENING', 'رصيد افتتاحي لبنك', 18)"
    SeedRow "[SourceType] = 'BANK_TX'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('BANK_TX', 'حركة بنكية', 19)"
    SeedRow "[SourceType] = 'CHEQUE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('CHEQUE', 'شيك وارد أو صادر', 20)"
    SeedRow "[SourceType] = 'CHEQUE_STATUS'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('CHEQUE_STATUS', 'تحصيل أو ارتداد شيك', 21)"
    SeedRow "[SourceType] = 'ASSET'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('ASSET', 'اقتناء أصل ثابت', 22)"
    SeedRow "[SourceType] = 'ASSET_DISPOSAL'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('ASSET_DISPOSAL', 'بيع أو استبعاد أصل ثابت', 23)"
    SeedRow "[SourceType] = 'DEPRECIATION'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('DEPRECIATION', 'قيد الإهلاك الشهري', 24)"
    SeedRow "[SourceType] = 'PAYROLL'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('PAYROLL', 'قيد مسير الرواتب', 25)"
    SeedRow "[SourceType] = 'PAYROLL_PAYMENT'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('PAYROLL_PAYMENT', 'صرف الرواتب', 26)"
    SeedRow "[SourceType] = 'COMMISSION'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('COMMISSION', 'قيد عمولات المندوبين', 27)"
    SeedRow "[SourceType] = 'ACCOUNT_OPENING'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('ACCOUNT_OPENING', 'رصيد افتتاحي لحساب', 28)"
    SeedRow "[SourceType] = 'CASH_RECEIVE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('CASH_RECEIVE', 'استلام تحويل نقدية', 29)"
    SeedRow "[SourceType] = 'STOCK_TRANSFER'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('STOCK_TRANSFER', 'تحويل بين المخازن', 30)"
    SeedRow "[SourceType] = 'STOCK_RECEIVE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('STOCK_RECEIVE', 'استلام تحويل مخزني', 31)"
    SeedRow "[SourceType] = 'STOCK_ISSUE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('STOCK_ISSUE', 'صرف مخزني لجهة', 32)"
    SeedRow "[SourceType] = 'STOCK_RECEIPT'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('STOCK_RECEIPT', 'استلام مخزني من جهة', 33)"
    SeedRow "[SourceType] = 'DELIVERY_NOTE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('DELIVERY_NOTE', 'إذن تسليم لعميل', 34)"
    SeedRow "[SourceType] = 'RECEIPT_NOTE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('RECEIPT_NOTE', 'إذن استلام من مورد', 35)"
    SeedRow "[SourceType] = 'ASSET_REVAL'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('ASSET_REVAL', 'إعادة تقييم أصل ثابت', 36)"
    SeedRow "[SourceType] = 'ASSET_TRANSFER'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('ASSET_TRANSFER', 'نقل أصل ثابت بين مراكز التكلفة', 37)"
    SeedRow "[SourceType] = 'REP_SHORTAGE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('REP_SHORTAGE', 'عجز بضاعة المندوب سلفة عليه', 38)"
    SeedRow "[SourceType] = 'LANDED_COST'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('LANDED_COST', 'تكاليف استيراد على فاتورة شراء', 39)"
    EndSeed "JournalSourceTypes", 39
End Sub

Private Sub Seed_TransactionTypes()
    If Not BeginSeed("TransactionTypes", True) Then Exit Sub
    SeedRow "[TransactionTypeID] = 1", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (1, 'PURCHASE', 'شراء', 1, False)"
    SeedRow "[TransactionTypeID] = 2", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (2, 'SALE', 'بيع', -1, False)"
    SeedRow "[TransactionTypeID] = 3", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (3, 'PURCHASE_RETURN', 'مرتجع شراء', -1, False)"
    SeedRow "[TransactionTypeID] = 4", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (4, 'SALES_RETURN', 'مرتجع بيع', 1, False)"
    SeedRow "[TransactionTypeID] = 5", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (5, 'STOCK_IN', 'إضافة مخزون', 1, True)"
    SeedRow "[TransactionTypeID] = 6", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (6, 'STOCK_OUT', 'خصم مخزون', -1, True)"
    SeedRow "[TransactionTypeID] = 7", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (7, 'ADJUSTMENT', 'تسوية جرد', 0, False)"
    SeedRow "[TransactionTypeID] = 8", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (8, 'OPENING', 'رصيد افتتاحي', 1, True)"
    SeedRow "[TransactionTypeID] = 9", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (9, 'TRANSFER_OUT', 'تحويل صادر لمخزن آخر', -1, False)"
    SeedRow "[TransactionTypeID] = 10", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (10, 'TRANSFER_IN', 'تحويل وارد من مخزن آخر', 1, False)"
    SeedRow "[TransactionTypeID] = 11", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (11, 'PARTY_ISSUE', 'صرف لجهة (سند صرف)', -1, False)"
    SeedRow "[TransactionTypeID] = 12", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (12, 'PARTY_RECEIPT', 'استلام من جهة (سند استلام)', 1, False)"
    SeedRow "[TransactionTypeID] = 13", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (13, 'DELIVERY_NOTE', 'تسليم لعميل (إذن تسليم)', -1, False)"
    SeedRow "[TransactionTypeID] = 14", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (14, 'RECEIPT_NOTE', 'استلام من مورد (إذن استلام)', 1, False)"
    SeedRow "[TransactionTypeID] = 15", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (15, 'LANDED_COST', 'تحميل تكاليف استيراد على التكلفة', 0, False)"
    SeedRow "[TransactionTypeID] = 16", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (16, 'ASSEMBLY_ISSUE', 'صرف مكونات لأمر تجميع', -1, False)"
    SeedRow "[TransactionTypeID] = 17", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (17, 'ASSEMBLY_RECEIPT', 'استلام صنف مجمَّع (أمر تجميع)', 1, False)"
    EndSeed "TransactionTypes", 17
End Sub

Private Sub Seed_StockParties()
    If Not BeginSeed("StockParties", False) Then Exit Sub
    ExecSeed "INSERT INTO [StockParties] ([StockPartyID], [PartyCode], [PartyName], [PartyType]) VALUES (1, 'SP-1', 'الهالك والتالف', 'WASTE')"
    EndSeed "StockParties", 1
End Sub

Private Sub Seed_LabelSettings()
    If Not BeginSeed("LabelSettings", False) Then Exit Sub
    ExecSeed "INSERT INTO [LabelSettings] ([LabelSettingID]) VALUES (1)"
    EndSeed "LabelSettings", 1
End Sub

Private Sub UpgradeAccountTree()
    ' accounts of an older back-end without a parent go to their place in the tree
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 1 WHERE [AccountCode] = 11 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 11 WHERE [AccountCode] = 1100 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 1100 WHERE [AccountCode] = 110001 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 1100 WHERE [AccountCode] = 110002 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 11 WHERE [AccountCode] = 1190 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 11 WHERE [AccountCode] = 1195 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 11 WHERE [AccountCode] = 1200 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 11 WHERE [AccountCode] = 1210 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 11 WHERE [AccountCode] = 1250 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 11 WHERE [AccountCode] = 1300 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 11 WHERE [AccountCode] = 1310 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 11 WHERE [AccountCode] = 1350 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 11 WHERE [AccountCode] = 1400 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 11 WHERE [AccountCode] = 1410 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 11 WHERE [AccountCode] = 1420 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 11 WHERE [AccountCode] = 1430 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 11 WHERE [AccountCode] = 1500 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 11 WHERE [AccountCode] = 1600 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 11 WHERE [AccountCode] = 1610 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 11 WHERE [AccountCode] = 1650 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 11 WHERE [AccountCode] = 1660 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 11 WHERE [AccountCode] = 1690 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 1 WHERE [AccountCode] = 12 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 12 WHERE [AccountCode] = 1710 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 12 WHERE [AccountCode] = 1720 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 12 WHERE [AccountCode] = 1730 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 12 WHERE [AccountCode] = 1740 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 12 WHERE [AccountCode] = 1790 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 12 WHERE [AccountCode] = 1800 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 2 WHERE [AccountCode] = 21 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 21 WHERE [AccountCode] = 2100 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 21 WHERE [AccountCode] = 2110 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 21 WHERE [AccountCode] = 2150 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 21 WHERE [AccountCode] = 2200 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 21 WHERE [AccountCode] = 2250 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 21 WHERE [AccountCode] = 2300 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 21 WHERE [AccountCode] = 2310 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 21 WHERE [AccountCode] = 2320 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 21 WHERE [AccountCode] = 2330 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 21 WHERE [AccountCode] = 2340 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 21 WHERE [AccountCode] = 2400 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 21 WHERE [AccountCode] = 2500 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 21 WHERE [AccountCode] = 2600 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 2 WHERE [AccountCode] = 22 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 22 WHERE [AccountCode] = 2700 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 22 WHERE [AccountCode] = 2800 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 3 WHERE [AccountCode] = 31 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 31 WHERE [AccountCode] = 3200 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 31 WHERE [AccountCode] = 3100 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 31 WHERE [AccountCode] = 3900 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 3 WHERE [AccountCode] = 32 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 32 WHERE [AccountCode] = 3300 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 32 WHERE [AccountCode] = 3400 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 32 WHERE [AccountCode] = 3500 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 4 WHERE [AccountCode] = 41 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 41 WHERE [AccountCode] = 4100 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 41 WHERE [AccountCode] = 4110 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 41 WHERE [AccountCode] = 4120 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 4 WHERE [AccountCode] = 42 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 42 WHERE [AccountCode] = 4200 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 42 WHERE [AccountCode] = 4300 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 42 WHERE [AccountCode] = 4400 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 42 WHERE [AccountCode] = 4500 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 5 WHERE [AccountCode] = 51 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 51 WHERE [AccountCode] = 5100 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 51 WHERE [AccountCode] = 5200 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 51 WHERE [AccountCode] = 5250 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 5 WHERE [AccountCode] = 52 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 52 WHERE [AccountCode] = 5300 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 52 WHERE [AccountCode] = 5500 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 52 WHERE [AccountCode] = 5510 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 52 WHERE [AccountCode] = 5520 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 52 WHERE [AccountCode] = 5530 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 52 WHERE [AccountCode] = 5600 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 52 WHERE [AccountCode] = 5610 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 52 WHERE [AccountCode] = 5620 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 52 WHERE [AccountCode] = 5630 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 52 WHERE [AccountCode] = 5640 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 5 WHERE [AccountCode] = 53 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 53 WHERE [AccountCode] = 5400 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 53 WHERE [AccountCode] = 5650 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 53 WHERE [AccountCode] = 5660 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 53 WHERE [AccountCode] = 5700 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 53 WHERE [AccountCode] = 5800 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [ParentCode] = 53 WHERE [AccountCode] = 5900 AND [ParentCode] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [IsPosting] = False WHERE [AccountCode] IN (1, 11, 1100, 1210, 12, 2, 21, 22, 3, 31, 32, 4, 41, 42, 5, 51, 52, 5300, 53)", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [IsSystem] = True WHERE [AccountCode] IN (1, 11, 1100, 110001, 110002, 1190, 1195, 1200, 1210, 1250, 1300, 1400, 1410, 1420, 1430, 1500, 1600, 12, 1790, 2, 21, 2100, 2110, 2150, 2200, 2250, 2310, 2320, 2330, 2340, 22, 3, 31, 3100, 3900, 32, 3300, 3500, 4, 41, 4100, 4110, 42, 4200, 4300, 4500, 5, 51, 5100, 5200, 5250, 52, 5300, 5500, 5510, 5520, 5530, 5600, 5610, 5640, 53, 5400, 5650, 5660, 5900) OR [AccountCode] BETWEEN 110001 AND 119999 OR [AccountCode] BETWEEN 120001 AND 129999 OR [AccountCode] BETWEEN 140001 AND 149999 OR [AccountCode] BETWEEN 530001 AND 539999", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountName] = 'إجمالي الأرصدة الافتتاحية' WHERE [AccountCode] = 3900 AND [AccountName] = 'أرصدة افتتاحية'", dbFailOnError
End Sub

Private Sub SeedEnglishNames()
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Assets' WHERE [AccountCode] = 1 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Current assets' WHERE [AccountCode] = 11 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Cash in treasury and boxes' WHERE [AccountCode] = 1100 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Main treasury' WHERE [AccountCode] = 110001 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Cashier box' WHERE [AccountCode] = 110002 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Cash not allocated to a box' WHERE [AccountCode] = 1190 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Cash in transit between boxes' WHERE [AccountCode] = 1195 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Goods in transit between warehouses' WHERE [AccountCode] = 1410 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Production work in progress' WHERE [AccountCode] = 1420 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Goods delivered to customers not invoiced' WHERE [AccountCode] = 1430 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Mada and wallets under settlement (bank and network)' WHERE [AccountCode] = 1200 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Bank accounts' WHERE [AccountCode] = 1210 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Cheques under collection' WHERE [AccountCode] = 1250 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Accounts receivable' WHERE [AccountCode] = 1300 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Notes receivable' WHERE [AccountCode] = 1310 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Allowance for doubtful debts' WHERE [AccountCode] = 1350 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Inventory' WHERE [AccountCode] = 1400 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'VAT - input' WHERE [AccountCode] = 1500 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Employee advances' WHERE [AccountCode] = 1600 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Cash floats' WHERE [AccountCode] = 1610 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Prepaid expenses' WHERE [AccountCode] = 1650 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Accrued revenue' WHERE [AccountCode] = 1660 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Deposits with others' WHERE [AccountCode] = 1690 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Non-current assets' WHERE [AccountCode] = 12 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Furniture and fixtures' WHERE [AccountCode] = 1710 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Computers, devices and POS systems' WHERE [AccountCode] = 1720 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Vehicles' WHERE [AccountCode] = 1730 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Decorations and store improvements' WHERE [AccountCode] = 1740 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Accumulated depreciation of fixed assets' WHERE [AccountCode] = 1790 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Software and licenses' WHERE [AccountCode] = 1800 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Liabilities' WHERE [AccountCode] = 2 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Current liabilities' WHERE [AccountCode] = 21 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Accounts payable' WHERE [AccountCode] = 2100 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Notes payable (issued cheques)' WHERE [AccountCode] = 2110 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Goods received from suppliers not invoiced' WHERE [AccountCode] = 2150 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'VAT - output' WHERE [AccountCode] = 2200 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'VAT - settlement and payment' WHERE [AccountCode] = 2250 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Accrued expenses' WHERE [AccountCode] = 2300 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Salaries and wages payable' WHERE [AccountCode] = 2310 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Social insurance payable' WHERE [AccountCode] = 2320 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Sales rep commissions payable' WHERE [AccountCode] = 2330 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Salary tax payable' WHERE [AccountCode] = 2340 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Customer advances' WHERE [AccountCode] = 2400 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Short-term loans' WHERE [AccountCode] = 2500 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Zakat payable' WHERE [AccountCode] = 2600 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Non-current liabilities' WHERE [AccountCode] = 22 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Long-term loans' WHERE [AccountCode] = 2700 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'End-of-service benefits provision' WHERE [AccountCode] = 2800 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Equity' WHERE [AccountCode] = 3 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Capital and owner current account' WHERE [AccountCode] = 31 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Capital' WHERE [AccountCode] = 3200 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Owner current account' WHERE [AccountCode] = 3100 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Total opening balances' WHERE [AccountCode] = 3900 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Retained earnings and results' WHERE [AccountCode] = 32 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Retained earnings' WHERE [AccountCode] = 3300 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Net profit (loss) of the year' WHERE [AccountCode] = 3400 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Fixed asset revaluation surplus' WHERE [AccountCode] = 3500 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Revenue' WHERE [AccountCode] = 4 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Operating revenue' WHERE [AccountCode] = 41 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Sales' WHERE [AccountCode] = 4100 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Sales returns' WHERE [AccountCode] = 4110 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Discounts allowed' WHERE [AccountCode] = 4120 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Other revenue' WHERE [AccountCode] = 42 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Miscellaneous revenue' WHERE [AccountCode] = 4200 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Cash overages' WHERE [AccountCode] = 4300 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Discounts received' WHERE [AccountCode] = 4400 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Gain on sale of fixed assets' WHERE [AccountCode] = 4500 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Expenses' WHERE [AccountCode] = 5 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Cost of sales' WHERE [AccountCode] = 51 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Cost of goods sold' WHERE [AccountCode] = 5100 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Stock differences and adjustments' WHERE [AccountCode] = 5200 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Stock waste' WHERE [AccountCode] = 5250 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Operating and administrative expenses' WHERE [AccountCode] = 52 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Expenses by type' WHERE [AccountCode] = 5300 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Salaries and wages' WHERE [AccountCode] = 5500 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Allowances and incentives' WHERE [AccountCode] = 5510 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Social insurance' WHERE [AccountCode] = 5520 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Sales rep commissions' WHERE [AccountCode] = 5530 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Depreciation of fixed assets' WHERE [AccountCode] = 5600 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Bank and POS fees' WHERE [AccountCode] = 5610 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Government fees and licenses' WHERE [AccountCode] = 5620 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Advertising' WHERE [AccountCode] = 5630 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Supplies issued from stock to departments' WHERE [AccountCode] = 5640 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Other expenses' WHERE [AccountCode] = 53 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Cash shortages' WHERE [AccountCode] = 5400 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Loss on sale and disposal of fixed assets' WHERE [AccountCode] = 5650 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Impairment loss on fixed assets' WHERE [AccountCode] = 5660 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Bad debts' WHERE [AccountCode] = 5700 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Zakat' WHERE [AccountCode] = 5800 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Accounts] SET [AccountNameEn] = 'Miscellaneous expenses' WHERE [AccountCode] = 5900 AND [AccountNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [PaymentMethods] SET [MethodNameEn] = 'Cash' WHERE [PaymentMethodID] = 1 AND [MethodNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [PaymentMethods] SET [MethodNameEn] = 'Mada / card' WHERE [PaymentMethodID] = 2 AND [MethodNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [PaymentMethods] SET [MethodNameEn] = 'Bank transfer' WHERE [PaymentMethodID] = 3 AND [MethodNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [PaymentMethods] SET [MethodNameEn] = 'E-wallet' WHERE [PaymentMethodID] = 4 AND [MethodNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Sales invoice' WHERE [SourceType] = 'SALE' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Sales return' WHERE [SourceType] = 'SALES_RETURN' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Purchase invoice' WHERE [SourceType] = 'PURCHASE' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Purchase return' WHERE [SourceType] = 'PURCHASE_RETURN' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Customer receipt' WHERE [SourceType] = 'CUSTOMER_PAYMENT' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Supplier payment' WHERE [SourceType] = 'SUPPLIER_PAYMENT' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Expense' WHERE [SourceType] = 'EXPENSE' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Cash voucher' WHERE [SourceType] = 'CASH_VOUCHER' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Manual stock move' WHERE [SourceType] = 'STOCK_MOVE' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Stock count adjustment' WHERE [SourceType] = 'STOCK_COUNT' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Box opening balance' WHERE [SourceType] = 'BOX_OPENING' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Customer opening balance' WHERE [SourceType] = 'CUSTOMER_OPENING' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Supplier opening balance' WHERE [SourceType] = 'SUPPLIER_OPENING' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Manual entry' WHERE [SourceType] = 'MANUAL' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Year closing entry' WHERE [SourceType] = 'YEAR_CLOSE' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'VAT return settlement' WHERE [SourceType] = 'VAT_RETURN' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'VAT payment' WHERE [SourceType] = 'VAT_PAYMENT' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Bank opening balance' WHERE [SourceType] = 'BANK_OPENING' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Bank transaction' WHERE [SourceType] = 'BANK_TX' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Received or issued cheque' WHERE [SourceType] = 'CHEQUE' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Cheque collection or bounce' WHERE [SourceType] = 'CHEQUE_STATUS' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Fixed asset purchase' WHERE [SourceType] = 'ASSET' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Fixed asset sale or disposal' WHERE [SourceType] = 'ASSET_DISPOSAL' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Monthly depreciation entry' WHERE [SourceType] = 'DEPRECIATION' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Payroll entry' WHERE [SourceType] = 'PAYROLL' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Salary payment' WHERE [SourceType] = 'PAYROLL_PAYMENT' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Sales rep commissions entry' WHERE [SourceType] = 'COMMISSION' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Account opening balance' WHERE [SourceType] = 'ACCOUNT_OPENING' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Cash transfer received' WHERE [SourceType] = 'CASH_RECEIVE' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Transfer between warehouses' WHERE [SourceType] = 'STOCK_TRANSFER' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Stock transfer received' WHERE [SourceType] = 'STOCK_RECEIVE' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Stock issue to a party' WHERE [SourceType] = 'STOCK_ISSUE' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Stock receipt from a party' WHERE [SourceType] = 'STOCK_RECEIPT' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Delivery note to a customer' WHERE [SourceType] = 'DELIVERY_NOTE' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Goods receipt note from a supplier' WHERE [SourceType] = 'RECEIPT_NOTE' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Fixed asset revaluation' WHERE [SourceType] = 'ASSET_REVAL' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Fixed asset transfer between cost centres' WHERE [SourceType] = 'ASSET_TRANSFER' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Rep goods shortage charged as an advance' WHERE [SourceType] = 'REP_SHORTAGE' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [JournalSourceTypes] SET [TypeNameEn] = 'Landed costs on a purchase invoice' WHERE [SourceType] = 'LANDED_COST' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [TransactionTypes] SET [TypeNameEn] = 'Purchase' WHERE [TypeCode] = 'PURCHASE' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [TransactionTypes] SET [TypeNameEn] = 'Sale' WHERE [TypeCode] = 'SALE' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [TransactionTypes] SET [TypeNameEn] = 'Purchase return' WHERE [TypeCode] = 'PURCHASE_RETURN' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [TransactionTypes] SET [TypeNameEn] = 'Sales return' WHERE [TypeCode] = 'SALES_RETURN' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [TransactionTypes] SET [TypeNameEn] = 'Stock addition' WHERE [TypeCode] = 'STOCK_IN' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [TransactionTypes] SET [TypeNameEn] = 'Stock deduction' WHERE [TypeCode] = 'STOCK_OUT' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [TransactionTypes] SET [TypeNameEn] = 'Count adjustment' WHERE [TypeCode] = 'ADJUSTMENT' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [TransactionTypes] SET [TypeNameEn] = 'Opening balance' WHERE [TypeCode] = 'OPENING' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [TransactionTypes] SET [TypeNameEn] = 'Transfer out to another warehouse' WHERE [TypeCode] = 'TRANSFER_OUT' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [TransactionTypes] SET [TypeNameEn] = 'Transfer in from another warehouse' WHERE [TypeCode] = 'TRANSFER_IN' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [TransactionTypes] SET [TypeNameEn] = 'Issue to a party (issue voucher)' WHERE [TypeCode] = 'PARTY_ISSUE' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [TransactionTypes] SET [TypeNameEn] = 'Receipt from a party (receipt voucher)' WHERE [TypeCode] = 'PARTY_RECEIPT' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [TransactionTypes] SET [TypeNameEn] = 'Delivery to a customer (delivery note)' WHERE [TypeCode] = 'DELIVERY_NOTE' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [TransactionTypes] SET [TypeNameEn] = 'Receipt from a supplier (receipt note)' WHERE [TypeCode] = 'RECEIPT_NOTE' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [TransactionTypes] SET [TypeNameEn] = 'Landed costs added to the cost' WHERE [TypeCode] = 'LANDED_COST' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [TransactionTypes] SET [TypeNameEn] = 'Components issued to an assembly order' WHERE [TypeCode] = 'ASSEMBLY_ISSUE' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [TransactionTypes] SET [TypeNameEn] = 'Assembled product received (assembly order)' WHERE [TypeCode] = 'ASSEMBLY_RECEIPT' AND [TypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Roles] SET [RoleNameEn] = 'System administrator' WHERE [RoleID] = 1 AND [RoleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Roles] SET [RoleNameEn] = 'Manager' WHERE [RoleID] = 2 AND [RoleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Roles] SET [RoleNameEn] = 'Cashier' WHERE [RoleID] = 3 AND [RoleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Point of sale' WHERE [PermissionKey] = 'SALES_POS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'View and reprint invoices' WHERE [PermissionKey] = 'SALES_VIEW' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Sales returns' WHERE [PermissionKey] = 'SALES_RETURN' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Change the sale price in the invoice' WHERE [PermissionKey] = 'PRICE_OVERRIDE' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Discount above the allowed limit' WHERE [PermissionKey] = 'DISCOUNT_OVERRIDE' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Sell more than the available quantity' WHERE [PermissionKey] = 'ALLOW_NEGATIVE_STOCK' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Manage customers' WHERE [PermissionKey] = 'CUSTOMERS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Receipt vouchers' WHERE [PermissionKey] = 'CUSTOMER_PAYMENTS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Instalment sales: plans and collection' WHERE [PermissionKey] = 'INSTALLMENTS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Loyalty points and gift cards' WHERE [PermissionKey] = 'LOYALTY' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Serial numbers, warranty and repairs' WHERE [PermissionKey] = 'SERIALS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Batches, expiry dates and write-offs' WHERE [PermissionKey] = 'BATCHES' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Landed costs: spread over the purchase lines and posted' WHERE [PermissionKey] = 'LANDED_COSTS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Assembly and manufacturing: bills of materials and assembly orders' WHERE [PermissionKey] = 'ASSEMBLY' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Human resources: employee documents, contracts and attendance' WHERE [PermissionKey] = 'HR' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Approval workflow: the approval levels and every request' WHERE [PermissionKey] = 'APPROVALS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Attachments: attach files to documents, open and delete them' WHERE [PermissionKey] = 'ATTACHMENTS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Messages: send invoices, payment reminders and order ready notices by SMS or WhatsApp' WHERE [PermissionKey] = 'MESSAGES' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Purchase invoices' WHERE [PermissionKey] = 'PURCHASES' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Purchase returns' WHERE [PermissionKey] = 'PURCHASE_RETURN' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Purchase orders and the purchase suggestion' WHERE [PermissionKey] = 'PURCHASE_ORDERS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Manage suppliers' WHERE [PermissionKey] = 'SUPPLIERS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Payment vouchers' WHERE [PermissionKey] = 'SUPPLIER_PAYMENTS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Manage products and prices' WHERE [PermissionKey] = 'PRODUCTS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Manual stock addition and deduction' WHERE [PermissionKey] = 'INVENTORY_ADJUST' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Stock count' WHERE [PermissionKey] = 'STOCK_COUNT' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Expenses' WHERE [PermissionKey] = 'EXPENSES' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Treasury: receipt, payment and transfer vouchers and boxes' WHERE [PermissionKey] = 'CASH_BOX' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Daily cashier closing' WHERE [PermissionKey] = 'CASH_CLOSING' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Pay and transfer from every box, not only own boxes' WHERE [PermissionKey] = 'CASH_ALL_BOXES' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Transfers between warehouses: sending and receiving' WHERE [PermissionKey] = 'STOCK_TRANSFER' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Stock issue and receipt vouchers and their parties' WHERE [PermissionKey] = 'STOCK_DOCS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Delivery notes to customers and goods receipt notes from suppliers' WHERE [PermissionKey] = 'STOCK_NOTES' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Customer orders: entry, approval, preparation and cancellation' WHERE [PermissionKey] = 'SALES_ORDERS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Customer quotations: entry, issue and conversion' WHERE [PermissionKey] = 'QUOTATIONS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Rep day: van loading, selling in the rep name and settlement' WHERE [PermissionKey] = 'REP_DAYS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Rep routes, visits and rep price lists' WHERE [PermissionKey] = 'REP_ROUTES' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Journal entries, chart of accounts and trial balance' WHERE [PermissionKey] = 'JOURNAL' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Manual entries: add, edit and delete' WHERE [PermissionKey] = 'MANUAL_ENTRY' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Close and reopen periods and the fiscal year' WHERE [PermissionKey] = 'PERIOD_CLOSE' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'VAT return: approval and payment' WHERE [PermissionKey] = 'VAT_RETURN' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Banks: accounts, bank transactions and reconciliation' WHERE [PermissionKey] = 'BANKS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Received and issued cheques: recording, collection and bounce' WHERE [PermissionKey] = 'CHEQUES' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Fixed assets and depreciation' WHERE [PermissionKey] = 'FIXED_ASSETS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Payroll: preparation, posting and payment' WHERE [PermissionKey] = 'PAYROLL' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Budget: preparation and comparison with actuals' WHERE [PermissionKey] = 'BUDGET' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Currencies and exchange rates' WHERE [PermissionKey] = 'CURRENCIES' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Start-up opening balances: date, accounts, customers, suppliers, cash boxes, banks and stock' WHERE [PermissionKey] = 'OPENING_BALANCES' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Sales reps: data, targets, commissions and reports' WHERE [PermissionKey] = 'SALES_REPS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Operating reports' WHERE [PermissionKey] = 'REPORTS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Profit and VAT reports' WHERE [PermissionKey] = 'REPORTS_PROFIT' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Financial figures on the dashboard' WHERE [PermissionKey] = 'DASHBOARD_FINANCIAL' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Store settings' WHERE [PermissionKey] = 'SETTINGS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Users and permissions' WHERE [PermissionKey] = 'USERS' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Backup' WHERE [PermissionKey] = 'BACKUP' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'SQL Server database: connection, data transfer and running on the server' WHERE [PermissionKey] = 'SQL_SERVER' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Office tasks: journal update and e-invoice sending for web and POS documents' WHERE [PermissionKey] = 'OFFICE_SYNC' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'Audit trail: who added, edited or deleted, with the values before and after' WHERE [PermissionKey] = 'AUDIT_LOG' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [PermissionNameEn] = 'E-invoicing: follow-up and resending' WHERE [PermissionKey] = 'EINVOICE' AND [PermissionNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [ModuleNameEn] = 'Sales' WHERE [ModuleName] = 'المبيعات' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [ModuleNameEn] = 'Customers' WHERE [ModuleName] = 'العملاء' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [ModuleNameEn] = 'Purchases' WHERE [ModuleName] = 'المشتريات' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [ModuleNameEn] = 'Suppliers' WHERE [ModuleName] = 'الموردون' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [ModuleNameEn] = 'Inventory' WHERE [ModuleName] = 'المخزون' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [ModuleNameEn] = 'Expenses' WHERE [ModuleName] = 'المصروفات' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [ModuleNameEn] = 'Treasury' WHERE [ModuleName] = 'الخزينة' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [ModuleNameEn] = 'Accounting' WHERE [ModuleName] = 'الحسابات' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [ModuleNameEn] = 'Reports' WHERE [ModuleName] = 'التقارير' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [ModuleNameEn] = 'System' WHERE [ModuleName] = 'النظام' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Point of sale (shops)' WHERE [ScreenName] = 'frmPOS' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Point of sale (restaurants)' WHERE [ScreenName] = 'frmTouchPOS' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Point of sale (cafes)' WHERE [ScreenName] = 'frmCafePOS' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'View and reprint invoices' WHERE [ScreenName] = 'frmSalesInvoice' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Sales returns' WHERE [ScreenName] = 'frmSalesReturn' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Customers' WHERE [ScreenName] = 'frmCustomers' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Customer receipt vouchers' WHERE [ScreenName] = 'frmCustomerPayment' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Purchase invoices' WHERE [ScreenName] = 'frmPurchaseInvoice' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'View purchase invoices' WHERE [ScreenName] = 'frmPurchaseView' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Purchase returns' WHERE [ScreenName] = 'frmPurchaseReturn' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Suppliers' WHERE [ScreenName] = 'frmSuppliers' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Supplier payment vouchers' WHERE [ScreenName] = 'frmSupplierPayment' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Products and prices' WHERE [ScreenName] = 'frmProducts' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Categories' WHERE [ScreenName] = 'frmCategories' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Units' WHERE [ScreenName] = 'frmUnits' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Product units' WHERE [ScreenName] = 'frmProductUnits' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Price lists' WHERE [ScreenName] = 'frmPriceLists' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Purchase orders' WHERE [ScreenName] = 'frmPurchaseOrder' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Customer quotations' WHERE [ScreenName] = 'frmQuotation' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Price list prices' WHERE [ScreenName] = 'frmPriceListItems' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Promotions and discounts' WHERE [ScreenName] = 'frmPromotions' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Discount coupons' WHERE [ScreenName] = 'frmCoupons' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Instalment sales' WHERE [ScreenName] = 'frmInstallments' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Loyalty points and gift cards' WHERE [ScreenName] = 'frmLoyalty' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Serial numbers and warranty' WHERE [ScreenName] = 'frmSerials' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Batches and expiry dates' WHERE [ScreenName] = 'frmBatches' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Landed costs' WHERE [ScreenName] = 'frmLandedCosts' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Assembly and manufacturing' WHERE [ScreenName] = 'frmAssembly' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Human resources: documents and contracts' WHERE [ScreenName] = 'frmHR' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Attendance' WHERE [ScreenName] = 'frmAttendance' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Sizes and colours' WHERE [ScreenName] = 'frmProductVariants' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Attachments' WHERE [ScreenName] = 'frmAttachments' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'SMS and WhatsApp messages' WHERE [ScreenName] = 'frmMessages' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Stock and manual moves' WHERE [ScreenName] = 'frmInventory' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Stock count' WHERE [ScreenName] = 'frmStockCount' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Barcode labels' WHERE [ScreenName] = 'frmBarcodeLabels' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Label settings' WHERE [ScreenName] = 'frmLabelSettings' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Expenses' WHERE [ScreenName] = 'frmExpenses' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Expense types' WHERE [ScreenName] = 'frmExpenseTypes' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Recurring expenses' WHERE [ScreenName] = 'frmRecurring' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Treasury' WHERE [ScreenName] = 'frmTreasury' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Cash and transfer vouchers' WHERE [ScreenName] = 'frmCashVoucher' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Daily cashier closing' WHERE [ScreenName] = 'frmCashClosing' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Boxes' WHERE [ScreenName] = 'frmCashBoxes' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Box custodians' WHERE [ScreenName] = 'frmCashBoxUsers' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Receipt of transfers between boxes' WHERE [ScreenName] = 'frmCashTransfers' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Warehouses' WHERE [ScreenName] = 'frmWarehouses' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Transfers between warehouses' WHERE [ScreenName] = 'frmStockTransfer' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Stock issue and receipt parties' WHERE [ScreenName] = 'frmStockParties' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Stock issue and receipt vouchers' WHERE [ScreenName] = 'frmStockDocument' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Delivery and goods receipt notes' WHERE [ScreenName] = 'frmStockNote' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Customer orders' WHERE [ScreenName] = 'frmSalesOrder' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Rep day and van sales' WHERE [ScreenName] = 'frmRepDay' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Rep visits and the day plan' WHERE [ScreenName] = 'frmRepVisits' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Rep routes' WHERE [ScreenName] = 'frmRouteStops' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Rep price lists' WHERE [ScreenName] = 'frmRepPrices' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Fixed asset revaluation and transfer' WHERE [ScreenName] = 'frmAssetChanges' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Accounting and finance' WHERE [ScreenName] = 'frmAccounting' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Journal entries' WHERE [ScreenName] = 'frmJournal' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Chart of accounts' WHERE [ScreenName] = 'frmAccounts' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Manual entries' WHERE [ScreenName] = 'frmManualEntry' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Account statement and general ledger' WHERE [ScreenName] = 'frmLedger' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Financial statements' WHERE [ScreenName] = 'frmFinancials' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Period and fiscal year closing' WHERE [ScreenName] = 'frmPeriodClosing' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Fiscal periods' WHERE [ScreenName] = 'frmFiscalPeriods' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'VAT return' WHERE [ScreenName] = 'frmVatReturn' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Start-up opening balances' WHERE [ScreenName] = 'frmOpeningBalances' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Aging (customers and suppliers)' WHERE [ScreenName] = 'frmAging' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Banks' WHERE [ScreenName] = 'frmBanks' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Bank transactions' WHERE [ScreenName] = 'frmBankTx' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Bank reconciliation' WHERE [ScreenName] = 'frmBankRecon' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Received and issued cheques' WHERE [ScreenName] = 'frmCheques' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Fixed assets' WHERE [ScreenName] = 'frmAssets' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Monthly depreciation' WHERE [ScreenName] = 'frmDepreciation' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Payroll' WHERE [ScreenName] = 'frmPayroll' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Salary tax brackets' WHERE [ScreenName] = 'frmSalaryTaxBrackets' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Cost centers and branches' WHERE [ScreenName] = 'frmCostCenters' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Budget' WHERE [ScreenName] = 'frmBudget' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Currencies' WHERE [ScreenName] = 'frmCurrencies' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Sales reps' WHERE [ScreenName] = 'frmSalesReps' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Sales rep targets' WHERE [ScreenName] = 'frmRepTargets' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Sales rep commissions' WHERE [ScreenName] = 'frmCommissions' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Exchange rates' WHERE [ScreenName] = 'frmCurrencyRates' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Match payments to invoices' WHERE [ScreenName] = 'frmAllocation' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Reports' WHERE [ScreenName] = 'frmReportCenter' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Search' WHERE [ScreenName] = 'frmSearch' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Store settings' WHERE [ScreenName] = 'frmSettings' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Users' WHERE [ScreenName] = 'frmUsers' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Roles and permissions' WHERE [ScreenName] = 'frmRoles' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Screen permissions of users' WHERE [ScreenName] = 'frmUserScreens' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Audit trail' WHERE [ScreenName] = 'frmAuditLog' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Backup' WHERE [ScreenName] = 'frmBackup' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'SQL Server database' WHERE [ScreenName] = 'frmSqlServer' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Office tasks' WHERE [ScreenName] = 'frmOfficeSync' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'English names' WHERE [ScreenName] = 'frmEnglishNames' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'E-invoicing' WHERE [ScreenName] = 'frmEInvoices' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'Fatoora connection setup' WHERE [ScreenName] = 'frmZatcaSetup' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ScreenTitleEn] = 'E-receipt connection setup' WHERE [ScreenName] = 'frmEtaSetup' AND [ScreenTitleEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ModuleNameEn] = 'Sales' WHERE [ModuleName] = 'المبيعات' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ModuleNameEn] = 'Customers' WHERE [ModuleName] = 'العملاء' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ModuleNameEn] = 'Purchases' WHERE [ModuleName] = 'المشتريات' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ModuleNameEn] = 'Suppliers' WHERE [ModuleName] = 'الموردون' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ModuleNameEn] = 'Inventory' WHERE [ModuleName] = 'المخزون' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ModuleNameEn] = 'Expenses' WHERE [ModuleName] = 'المصروفات' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ModuleNameEn] = 'Treasury' WHERE [ModuleName] = 'الخزينة' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ModuleNameEn] = 'Accounting' WHERE [ModuleName] = 'الحسابات' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ModuleNameEn] = 'Reports' WHERE [ModuleName] = 'التقارير' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ModuleNameEn] = 'System' WHERE [ModuleName] = 'النظام' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Categories] SET [CategoryNameEn] = 'General' WHERE [CategoryID] = 1 AND [CategoryNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Units] SET [UnitNameEn] = 'Piece' WHERE [UnitID] = 1 AND [UnitNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Units] SET [UnitNameEn] = 'Box' WHERE [UnitID] = 2 AND [UnitNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Units] SET [UnitNameEn] = 'Carton' WHERE [UnitID] = 3 AND [UnitNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Units] SET [UnitNameEn] = 'Pack' WHERE [UnitID] = 4 AND [UnitNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Units] SET [UnitNameEn] = 'Kilo' WHERE [UnitID] = 5 AND [UnitNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Units] SET [UnitNameEn] = 'Litre' WHERE [UnitID] = 6 AND [UnitNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Units] SET [UnitNameEn] = 'Metre' WHERE [UnitID] = 7 AND [UnitNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Units] SET [UnitNameEn] = 'Set' WHERE [UnitID] = 8 AND [UnitNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [ExpenseTypes] SET [ExpenseTypeNameEn] = 'Rent' WHERE [ExpenseTypeID] = 1 AND [ExpenseTypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [ExpenseTypes] SET [ExpenseTypeNameEn] = 'Electricity' WHERE [ExpenseTypeID] = 2 AND [ExpenseTypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [ExpenseTypes] SET [ExpenseTypeNameEn] = 'Water' WHERE [ExpenseTypeID] = 3 AND [ExpenseTypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [ExpenseTypes] SET [ExpenseTypeNameEn] = 'Internet and telecom' WHERE [ExpenseTypeID] = 4 AND [ExpenseTypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [ExpenseTypes] SET [ExpenseTypeNameEn] = 'Transport' WHERE [ExpenseTypeID] = 5 AND [ExpenseTypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [ExpenseTypes] SET [ExpenseTypeNameEn] = 'Maintenance' WHERE [ExpenseTypeID] = 6 AND [ExpenseTypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [ExpenseTypes] SET [ExpenseTypeNameEn] = 'Salaries' WHERE [ExpenseTypeID] = 7 AND [ExpenseTypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [ExpenseTypes] SET [ExpenseTypeNameEn] = 'Supplies' WHERE [ExpenseTypeID] = 8 AND [ExpenseTypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [ExpenseTypes] SET [ExpenseTypeNameEn] = 'Other expenses' WHERE [ExpenseTypeID] = 9 AND [ExpenseTypeNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Customers] SET [CustomerNameEn] = 'Cash customer' WHERE [CustomerID] = 1 AND [CustomerNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [CashBoxes] SET [BoxNameEn] = 'Main treasury' WHERE [CashBoxID] = 1 AND [BoxNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [CashBoxes] SET [BoxNameEn] = 'Cashier box' WHERE [CashBoxID] = 2 AND [BoxNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Warehouses] SET [WarehouseNameEn] = 'Main warehouse' WHERE [WarehouseID] = 1 AND [WarehouseNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [StockParties] SET [PartyNameEn] = 'Waste and damage' WHERE [StockPartyID] = 1 AND [PartyNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Currencies] SET [CurrencyNameEn] = 'Saudi Riyal' WHERE [CurrencyCode] = 'SAR' AND [CurrencyNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Currencies] SET [CurrencyNameEn] = 'US Dollar' WHERE [CurrencyCode] = 'USD' AND [CurrencyNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Currencies] SET [CurrencyNameEn] = 'Euro' WHERE [CurrencyCode] = 'EUR' AND [CurrencyNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Currencies] SET [CurrencyNameEn] = 'UAE Dirham' WHERE [CurrencyCode] = 'AED' AND [CurrencyNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Currencies] SET [CurrencyNameEn] = 'Kuwaiti Dinar' WHERE [CurrencyCode] = 'KWD' AND [CurrencyNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Currencies] SET [CurrencyNameEn] = 'Bahraini Dinar' WHERE [CurrencyCode] = 'BHD' AND [CurrencyNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Currencies] SET [CurrencyNameEn] = 'Qatari Riyal' WHERE [CurrencyCode] = 'QAR' AND [CurrencyNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Currencies] SET [CurrencyNameEn] = 'Omani Rial' WHERE [CurrencyCode] = 'OMR' AND [CurrencyNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Currencies] SET [CurrencyNameEn] = 'Egyptian Pound' WHERE [CurrencyCode] = 'EGP' AND [CurrencyNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Currencies] SET [CurrencyNameEn] = 'Pound Sterling' WHERE [CurrencyCode] = 'GBP' AND [CurrencyNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Currencies] SET [CurrencyNameEn] = 'Chinese Yuan' WHERE [CurrencyCode] = 'CNY' AND [CurrencyNameEn] Is Null", dbFailOnError
End Sub

Private Sub UpgradeFieldRules()
    SetFieldRule "CashBoxes", "BoxType", "In (""MAIN"",""CASHIER"",""CUSTODY"")", "MAIN = خزينة رئيسية، CASHIER = صندوق كاشير، CUSTODY = عهدة مندوب"
    SetFieldRule "Settings", "CountryCode", "In (""SA"",""EG"")", "SA = السعودية، EG = مصر"
    SetFieldRule "Settings", "VATNumber", "Is Null Or Like ""3#############3"" Or Like ""#########""", "الرقم الضريبي: 15 رقمًا يبدأ وينتهي بالرقم 3 (السعودية)، أو 9 أرقام (مصر)"
    SetFieldRule "Customers", "VATNumber", "Is Null Or Like ""3#############3"" Or Like ""#########""", "الرقم الضريبي: 15 رقمًا يبدأ وينتهي بالرقم 3 (السعودية)، أو 9 أرقام (مصر)"
    SetFieldRule "Suppliers", "VATNumber", "Is Null Or Like ""3#############3"" Or Like ""#########""", "الرقم الضريبي: 15 رقمًا يبدأ وينتهي بالرقم 3 (السعودية)، أو 9 أرقام (مصر)"
    SetFieldRule "SalesInvoices", "ZatcaStatus", "In (""NOT_SENT"",""PENDING"",""REPORTED"",""CLEARED"",""WARNING"",""REJECTED"",""SUBMITTED"",""VALID"",""INVALID"",""CANCELLED"")", "حالة غير معروفة"
    SetFieldRule "SalesReturns", "ZatcaStatus", "In (""NOT_SENT"",""PENDING"",""REPORTED"",""CLEARED"",""WARNING"",""REJECTED"",""SUBMITTED"",""VALID"",""INVALID"",""CANCELLED"")", "حالة غير معروفة"
End Sub

Private Sub UpgradeIndexes()
    DropOldIndex "OpeningStock", "UX_ProductID"
End Sub
