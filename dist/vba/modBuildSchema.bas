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
        MsgBox "„”«— „·› «·»Ì«‰«  ÌÃ» √‰ ÌŒ ·› ⁄‰ „·› «·Ê«ÃÂ… «·Õ«·Ì.", vbExclamation + MSG_RTL
        Exit Function
    End If
    If TablesOnServer() Then                 ' plan 5C: never relink a server front-end to the old Access file
        MsgBox "«·»—‰«„Ã Ì⁄„· ⁄·Ï SQL Server: ﬁ«⁄œ… «·Œ«œ„  ıÕœÛ¯À „‰ ‘«‘… ´SQL Serverª »“— ´ ÃÂÌ“ «·ﬁ«⁄œ…ª." & vbCrLf & _
               "BuildSchema ·„ Ì€Ì¯— ‘Ì∆«.", vbInformation + MSG_RTL, "BuildSchema"
        BuildSchema = True
        Exit Function
    End If

    m_log = "": m_created = 0: m_skipped = 0: m_seeded = 0: m_addedFields = 0
    LogLine "=== BuildSchema " & SCHEMA_VERSION & "  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="

    m_currentStep = "open back-end"
    If Len(Dir$(BackEndPath)) = 0 Then
        Set m_db = DBEngine.CreateDatabase(BackEndPath, dbLangArabic, DB_VERSION_120)
        LogLine " „ ≈‰‘«¡ „·› «·»Ì«‰« : " & BackEndPath
    Else
        Set m_db = DBEngine.OpenDatabase(BackEndPath)
        LogLine "„·› «·»Ì«‰«  „ÊÃÊœ: " & BackEndPath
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

    LogLine "--- Ãœ«Ê· ÃœÌœ…: " & m_created & " | „ÊÃÊœ… „”»ﬁ«: " & m_skipped & _
            " | Ãœ«Ê·  „   ⁄»∆ Â«: " & m_seeded
    MsgBox " „ »‰«¡ «·Ãœ«Ê· »‰Ã«Õ." & vbCrLf & vbCrLf & _
           "Ãœ«Ê· ÃœÌœ…: " & m_created & vbCrLf & _
           "Ãœ«Ê· „ÊÃÊœ… „”»ﬁ«: " & m_skipped & vbCrLf & _
           "ÕﬁÊ· ÃœÌœ… √ı÷Ì›  ·Ãœ«Ê· „ÊÃÊœ…: " & m_addedFields & vbCrLf & _
           "Ãœ«Ê·  „   ⁄»∆… »Ì«‰« Â« «·√”«”Ì…: " & m_seeded & vbCrLf & vbCrLf & _
           "«· ›«’Ì· ›Ì ‰«›–… Immediate (Ctrl+G)." & vbCrLf & _
           "«·ŒÿÊ… «· «·Ì…: ‘€¯· VerifySchema", vbInformation + MSG_RTL, "BuildSchema"
    BuildSchema = True
    Exit Function

EH:
    Dim errText As String
    errText = "Œÿ√ " & Err.Number & " √À‰«¡ [" & m_currentStep & "]: " & Err.Description
    If m_inTrans Then
        DBEngine.Workspaces(0).Rollback
        m_inTrans = False
    End If
    LogLine errText
    On Error Resume Next
    If Not m_db Is Nothing Then m_db.Close
    Set m_db = Nothing
    MsgBox errText & vbCrLf & vbCrLf & "Ì„ﬂ‰ ≈⁄«œ…  ‘€Ì· BuildSchema »⁄œ «·≈’·«Õ∫ " & _
           "«·Ãœ«Ê· «· Ì √ı‰‘∆  ·‰   ﬂ——.", vbCritical + MSG_RTL, "BuildSchema"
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
                    LogLine " ‰»ÌÂ: ÌÊÃœ ÃœÊ· „Õ·Ì »‰›” «·«”„ ›Ì «·Ê«ÃÂ… Ê·„ Ì „ —»ÿÂ: " & tdfBE.Name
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
    LogLine "«·—»ÿ: " & linked & " ÃœÊ· ÃœÌœ° " & refreshed & " ÃœÊ·  „  ÕœÌÀ —»ÿÂ."
End Sub

Public Function VerifySchema(Optional ByVal BackEndPath As String = "") As Boolean
    Dim db As DAO.Database, rs As DAO.Recordset
    Dim items() As String, parts() As String, i As Long
    Dim problems As Long, report As String, s As String

    If Len(BackEndPath) = 0 Then BackEndPath = DefaultBackEndPath()
    If Len(Dir$(BackEndPath)) = 0 Then
        Call ResultBox("„·› «·»Ì«‰«  €Ì— „ÊÃÊœ: " & BackEndPath, vbCritical + MSG_RTL)
        Exit Function
    End If
    Set db = DBEngine.OpenDatabase(BackEndPath, False, True)

    ' 1) every table exists with the expected number of fields
    items = Split(EXPECTED_FIELD_COUNTS, ";")
    For i = 0 To UBound(items)
        parts = Split(items(i), "=")
        If Not TableExistsIn(db, parts(0)) Then
            s = "[X] «·ÃœÊ· €Ì— „ÊÃÊœ: " & parts(0)
            problems = problems + 1
        ElseIf db.TableDefs(parts(0)).Fields.Count <> CLng(parts(1)) Then
            s = "[X] " & parts(0) & ": ⁄œœ «·ÕﬁÊ· " & db.TableDefs(parts(0)).Fields.Count & _
                " Ê«·„ Êﬁ⁄ " & parts(1)
            problems = problems + 1
        Else
            s = "[OK] " & parts(0) & " (" & parts(1) & " Õﬁ·)"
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
                s = "[X] " & parts(0) & ": " & rs(0) & " ”Ã· Ê«·„ Êﬁ⁄ " & parts(1) & " ⁄·Ï «·√ﬁ·"
                problems = problems + 1
                report = report & s & vbCrLf
            Else
                s = "[OK] »Ì«‰«  " & parts(0) & ": " & rs(0) & " ”Ã·"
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
                s = "[X] «·‰’ «·⁄—»Ì „Õ›ÊŸ »‘ﬂ· Œ«ÿ∆ (" & rs!RoleName & ")." & vbCrLf & _
                    "    «÷»ÿ Windows > Region > Administrative > Language for non-Unicode programs = Arabic" & _
                    " À„ √⁄œ «·«” Ì—«œ Ê«·»‰«¡."
                problems = problems + 1
                report = report & s & vbCrLf
            Else
                s = "[OK] «·‰’ «·⁄—»Ì ”·Ì„: " & rs!RoleName
            End If
            Debug.Print s
        End If
        rs.Close
    End If

    db.Close
    If problems = 0 Then
        Call ResultBox("«·›Õ’ ‰«ÃÕ: Ã„Ì⁄ «·Ãœ«Ê· (" & (UBound(Split(SCHEMA_TABLES, ",")) + 1) & _
               ") Ê«·»Ì«‰«  «·√”«”Ì… ”·Ì„….", vbInformation + MSG_RTL, "VerifySchema")
        VerifySchema = True
    Else
        Call ResultBox("⁄œœ «·„‘ﬂ·« : " & problems & vbCrLf & vbCrLf & report, vbExclamation + MSG_RTL, _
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

    If InputBox("”Ì „ Õ–› Ã„Ì⁄ Ãœ«Ê· «·‰Ÿ«„ Ê»Ì«‰« Â« ‰Â«∆Ì«." & vbCrLf & _
                "·· √ﬂÌœ «ﬂ » DELETE", "DropSchema") <> "DELETE" Then Exit Sub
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
    MsgBox " „ Õ–› Ãœ«Ê· «·‰Ÿ«„.", vbInformation + MSG_RTL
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
        LogLine "  = „ÊÃÊœ „”»ﬁ«: " & TableName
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
                LogLine "  ~ √ı“Ì· ‘—ÿ «·Õﬁ·: " & tdf.Name & "." & FieldName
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
        LogLine "  + Õﬁ· ÃœÌœ: " & tdf.Name & "." & FieldName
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
    LogLine "  +  „ ≈‰‘«¡ «·ÃœÊ·: " & tdf.Name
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
        LogLine " ‰»ÌÂ: ÌÊÃœ „” Œœ„ »«”„ developer Ê·Ì” ÂÊ «·„»—„Ã∫ ·„ Ìı‰‘√ Õ”«» «·„»—„Ã."
        Exit Sub
    End If
    Do
        pwd = InputBox("≈‰‘«¡ Õ”«» «·„»—„Ã («”„ «·„” Œœ„: developer)." & vbCrLf & vbCrLf & _
                       "«ﬂ » ﬂ·„… „—Ê— ·Â (6 √Õ—› ⁄·Ï «·√ﬁ·) Ê«Õ ›Ÿ »Â«. ·«  ⁄ÿÂ« ·√Õœ." & vbCrLf & vbCrLf & _
                       "≈·€«¡ = ·« Ìı‰‘√ «·¬‰° ÊÌıÿ·» ›Ì «· ‘€Ì· «· «·Ì ·‹ BuildSchema.", "Õ”«» «·„»—„Ã")
        If Len(pwd) = 0 Then
            LogLine "·„ Ìı‰‘√ Õ”«» «·„»—„Ã: ·„  ıﬂ » ﬂ·„… „—Ê—."
            Exit Sub
        End If
        If Len(pwd) >= 6 And pwd = Trim$(pwd) And pwd <> "developer" Then Exit Do
        MsgBox "ﬂ·„… «·„—Ê— 6 √Õ—› ⁄·Ï «·√ﬁ·° »œÊ‰ „”«›… ›Ì √Ê·Â« √Ê ¬Œ—Â«° Ê·«  ”«ÊÌ «”„ «·„” Œœ„.", _
               vbExclamation + MSG_RTL, "Õ”«» «·„»—„Ã"
    Loop
    salt = Application.Run("NewSalt")
    m_db.Execute "INSERT INTO [Employees] ([EmployeeName], [JobTitle], [Username], [RoleID], [MaxDiscountPercent], " & _
                 "[MustChangePassword], [IsActive], [IsDeveloper], [PasswordSalt], [PasswordHash]) VALUES " & _
                 "('«·„»—„Ã', '«·„»—„Ã', 'developer', 1, 1, False, True, True, '" & salt & "', '" & _
                 Application.Run("PasswordHash", pwd, salt) & "')", dbFailOnError
    LogLine " „ ≈‰‘«¡ Õ”«» «·„»—„Ã: developer"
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
        If m_seedAdded > 0 Then LogLine "  * ”Ã·«  ÃœÌœ…: " & TableName & " (" & m_seedAdded & " ”Ã·)"
        Exit Sub
    End If
    m_seeded = m_seeded + 1
    LogLine "  * »Ì«‰«  √”«”Ì…: " & TableName & " (" & RowCount & " ”Ã·)"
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
        LogLine "  ~  €Ì¯— ‘—ÿ «·Õﬁ·: " & TableName & "." & FieldName
    End If
    Exit Sub
Failed:
    LogLine "  !  ⁄–¯—  €ÌÌ— ‘—ÿ «·Õﬁ· " & TableName & "." & FieldName & ": " & Err.Description
End Sub

Private Sub DropOldIndex(ByVal TableName As String, ByVal IndexName As String)
    ' An index the schema replaced (schema.DROPPED_INDEXES): its new index was added by CreateAllTables.
    Dim idx As DAO.Index
    On Error GoTo Failed
    For Each idx In m_db.TableDefs(TableName).Indexes
        If StrComp(idx.Name, IndexName, vbTextCompare) = 0 Then
            m_db.TableDefs(TableName).Indexes.Delete IndexName
            LogLine "  - √ı“Ì· «·›Â—” «·ﬁœÌ„: " & TableName & "." & IndexName
            Exit Sub
        End If
    Next
    Exit Sub
Failed:
    LogLine "  !  ⁄–¯— Õ–› «·›Â—” " & TableName & "." & IndexName & ": " & Err.Description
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
             "=1", "Ì”„Õ »”Ã· ≈⁄œ«œ«  Ê«Õœ ›ﬁÿ", "—ﬁ„ «·≈⁄œ«œ", ""
    AddField tdf, "StoreName", "TEXT", 150, True, "", _
             "", "", "«”„ «·„Õ·", ""
    AddField tdf, "StoreNameEn", "TEXT", 150, False, "", _
             "", "", "«”„ «·„Õ· »«·≈‰Ã·Ì“Ì…", ""
    AddField tdf, "VATNumber", "TEXT", 15, False, "", _
             "Is Null Or Like ""3#############3"" Or Like ""#########""", "«·—ﬁ„ «·÷—Ì»Ì: 15 —ﬁ„« Ì»œ√ ÊÌ‰ ÂÌ »«·—ﬁ„ 3 («·”⁄ÊœÌ…)° √Ê 9 √—ﬁ«„ („’—)", "«·—ﬁ„ «·÷—Ì»Ì", ""
    AddField tdf, "CRNumber", "TEXT", 20, False, "", _
             "", "", "«·”Ã· «· Ã«—Ì", ""
    AddField tdf, "BuildingNo", "TEXT", 10, False, "", _
             "", "", "—ﬁ„ «·„»‰Ï", ""
    AddField tdf, "StreetName", "TEXT", 100, False, "", _
             "", "", "«·‘«—⁄", ""
    AddField tdf, "District", "TEXT", 100, False, "", _
             "", "", "«·ÕÌ", ""
    AddField tdf, "City", "TEXT", 50, False, "", _
             "", "", "«·„œÌ‰…", ""
    AddField tdf, "PostalCode", "TEXT", 10, False, "", _
             "", "", "«·—„“ «·»—ÌœÌ", ""
    AddField tdf, "AdditionalNo", "TEXT", 10, False, "", _
             "", "", "«·—ﬁ„ «·≈÷«›Ì", ""
    AddField tdf, "CountryCode", "TEXT", 2, True, """SA""", _
             "In (""SA"",""EG"")", "SA = «·”⁄ÊœÌ…° EG = „’—", "œÊ·… «· ‘€Ì·", " Õœœ ⁄„·… «·»—‰«„Ã Ê«·÷—Ì»… Ê«·—ﬁ„ «·÷—Ì»Ì Ê«·›« Ê—… «·≈·ﬂ —Ê‰Ì… (docs/44)"
    AddField tdf, "Phone", "TEXT", 20, False, "", _
             "", "", "«·Â« ›", ""
    AddField tdf, "Email", "TEXT", 100, False, "", _
             "", "", "«·»—Ìœ «·≈·ﬂ —Ê‰Ì", ""
    AddField tdf, "VATRate", "RATE", 0, True, "0.15", _
             ">=0 And <1", "«·‰”»… ÌÃ» √‰  ﬂÊ‰ »Ì‰ 0% Ê 100%", "‰”»… «·÷—Ì»…", ""
    AddField tdf, "PricesIncludeVAT", "BOOL", 0, False, "True", _
             "", "", "«·√”⁄«— ‘«„·… «·÷—Ì»…", ""
    AddField tdf, "AllowNegativeStock", "BOOL", 0, False, "False", _
             "", "", "«·”„«Õ »«·»Ì⁄ »«·”«·»", ""
    AddField tdf, "CurrencyCode", "TEXT", 3, True, """SAR""", _
             "", "", "«·⁄„·…", ""
    AddField tdf, "DefaultCustomerID", "LONG", 0, True, "1", _
             "", "", "«·⁄„Ì· «·«› —«÷Ì", ""
    AddField tdf, "ZatcaPhase", "BYTE", 0, True, "1", _
             "In (1,2)", "«·„—Õ·… 1 √Ê 2", "„—Õ·… ›« Ê—…", ""
    AddField tdf, "ZatcaEnvironment", "TEXT", 20, False, "", _
             "", "", "»Ì∆… «·—»ÿ „⁄ «·ÂÌ∆…", "€Ì— „” Œœ„: EInvoiceEnvironment"
    AddField tdf, "LastInvoiceHash", "TEXT", 255, False, "", _
             "", "", "»’„… ¬Œ— „” ‰œ", " »œ√ »«·ﬁÌ„… «·«› —«÷Ì… «· Ì  ÕœœÂ« «·ÂÌ∆… ·√Ê· ›« Ê—…"
    AddField tdf, "BackupFolder", "TEXT", 255, False, "", _
             "", "", "„Ã·œ «·‰”Œ «·«Õ Ì«ÿÌ", ""
    AddField tdf, "BackupKeepCount", "INT", 0, True, "30", _
             ">=1", "«Õ ›Ÿ »‰”Œ… Ê«Õœ… ⁄·Ï «·√ﬁ·", "⁄œœ «·‰”Œ «·„Õ ›Ÿ »Â«", ""
    AddField tdf, "SlowMovingDays", "INT", 0, True, "90", _
             ">=1", "⁄œœ «·√Ì«„ ÌÃ» √‰ ÌﬂÊ‰ 1 √Ê √ﬂÀ—", "√Ì«„ ⁄œ„ «·Õ—ﬂ…", ""
    AddField tdf, "ReceiptFooter", "TEXT", 255, False, "", _
             "", "", " –ÌÌ· «·›« Ê—…", ""
    AddField tdf, "LogoPath", "TEXT", 255, False, "", _
             "", "", "„”«— «·‘⁄«—", ""
    AddField tdf, "UpdatedAt", "DATETIME", 0, False, "", _
             "", "", "¬Œ—  ⁄œÌ·", ""
    AddField tdf, "POSMode", "TEXT", 10, True, """RETAIL""", _
             "In (""RETAIL"",""RESTAURANT"",""CAFE"")", "«Œ — ‘«‘… «·»Ì⁄ „‰ «·ﬁ«∆„…", "‘«‘… «·»Ì⁄", "RETAIL = «·„Õ·«  (»«—ﬂÊœ)° RESTAURANT = «·„ÿ«⁄„ (·„”)° CAFE = «·ﬂ«›ÌÂ«  (·„”)"
    AddField tdf, "ImagesFolder", "TEXT", 255, False, "", _
             "", "", "„Ã·œ ’Ê— «·„‰ Ã« ", "«·„”«—«  «·‰”»Ì… ··’Ê—  ıﬁ—√ „‰Â∫ ›«—€ = „Ã·œ Images »Ã«‰» „·› «·»Ì«‰« "
    AddField tdf, "InvoicePrintMode", "TEXT", 10, True, """PREVIEW""", _
             "In (""DIRECT"",""PREVIEW"",""NONE"")", "«Œ — ÿ—Ìﬁ… «·ÿ»«⁄… „‰ «·ﬁ«∆„…", "«·ÿ»«⁄… ⁄‰œ Õ›Ÿ «·›« Ê—…", "DIRECT = ÿ»«⁄… „»«‘—… »œÊ‰ „⁄«Ì‰…° PREVIEW = ⁄—÷ «·„⁄«Ì‰…° NONE = »œÊ‰ ÿ»«⁄…"
    AddField tdf, "AllowAdminCompanyName", "BOOL", 0, False, "False", _
             "", "", "«·”„«Õ ·„œÌ— «·‰Ÿ«„ » €ÌÌ— «”„ «·„Õ·", ""
    AddField tdf, "ClosedThrough", "DATETIME", 0, False, "", _
             "", "", "«·› —… „ﬁ›·… Õ Ï (·« Ìı÷«› Ê·« Ìı⁄œÛ¯· „” ‰œ » «—ÌŒ Õ Ï Â–« «·ÌÊ„)", ""
    AddField tdf, "OpeningDate", "DATE", 0, False, "", _
             "", "", " «—ÌŒ »œ¡ «· ‘€Ì· ( «—ÌŒ ﬂ· «·√—’œ… «·«›  «ÕÌ…° docs/52)", ""
    AddField tdf, "DefaultBankID", "LONG", 0, False, "", _
             "", "", "«·»‰ﬂ «·«› —«÷Ì ·· ÕÊÌ·«  «·»‰ﬂÌ…", "«·„»«·€ «·„œ›Ê⁄… √Ê «·„” ·„… »ÿ—Ìﬁ… ´ ÕÊÌ· »‰ﬂÌª  ıﬁÌÛ¯œ ›Ì Õ”«» Â–« «·»‰ﬂ"
    AddField tdf, "GosiEmployeeRate", "RATE", 0, True, "0.0975", _
             ">=0 And <1", "«·‰”»… ÌÃ» √‰  ﬂÊ‰ »Ì‰ 0% Ê 100%", "«· √„Ì‰« : Õ’… «·„ÊŸ› «·„Ê«ÿ‰", ""
    AddField tdf, "GosiEmployerRate", "RATE", 0, True, "0.1175", _
             ">=0 And <1", "«·‰”»… ÌÃ» √‰  ﬂÊ‰ »Ì‰ 0% Ê 100%", "«· √„Ì‰« : Õ’… «·„‰‘√… ⁄‰ «·„Ê«ÿ‰", ""
    AddField tdf, "GosiNonSaudiRate", "RATE", 0, True, "0.02", _
             ">=0 And <1", "«·‰”»… ÌÃ» √‰  ﬂÊ‰ »Ì‰ 0% Ê 100%", "«· √„Ì‰« : Õ’… «·„‰‘√… ⁄‰ €Ì— «·„Ê«ÿ‰ («·√Œÿ«— «·„Â‰Ì…)", ""
    AddField tdf, "GosiMaxWage", "MONEY", 0, True, "45000", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«· √„Ì‰« : «·Õœ «·√⁄·Ï ··√Ã— «·Œ«÷⁄", ""
    AddField tdf, "GosiMinWage", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«· √„Ì‰« : «·Õœ «·√œ‰Ï ·√Ã— «·«‘ —«ﬂ", "0 = »·« Õœ √œ‰Ï∫ „’—: «·Õœ «·√œ‰Ï ·√Ã— «·«‘ —«ﬂ ›Ì «·”‰… (docs/116)"
    AddField tdf, "SalaryTaxExemption", "MONEY", 0, True, "20000", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "÷—Ì»… ﬂ”» «·⁄„·: «·≈⁄›«¡ «·‘Œ’Ì «·”‰ÊÌ", "„’— ›ﬁÿ (docs/117): Ìıÿ—Õ „‰ «·œŒ· «·”‰ÊÌ ﬁ»· «·‘—«∆Õ"
    AddField tdf, "LoyaltyEnabled", "BOOL", 0, False, "False", _
             "", "", " ›⁄Ì· ‰ﬁ«ÿ «·Ê·«¡", ""
    AddField tdf, "LoyaltyEarnAmount", "MONEY", 0, True, "10", _
             ">0", "„»·€ «·‰ﬁÿ… ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "‰ﬁ«ÿ «·Ê·«¡: ﬂ· „»·€ „‘ —Ì«  Ìﬂ”» ‰ﬁÿ…", ""
    AddField tdf, "LoyaltyPointValue", "MONEY", 0, True, "0.1", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "‰ﬁ«ÿ «·Ê·«¡: ﬁÌ„… «·‰ﬁÿ… ⁄‰œ «·«” »œ«·", ""
    AddField tdf, "LoyaltyMinRedeem", "LONG", 0, False, "100", _
             ">=1", "√ﬁ· ⁄œœ ··«” »œ«· ‰ﬁÿ… Ê«Õœ…", "‰ﬁ«ÿ «·Ê·«¡: √ﬁ· ⁄œœ Ìı” »œ·", ""
    AddField tdf, "LoyaltyCouponDays", "INT", 0, False, "30", _
             ">=1", "’·«ÕÌ… «·ﬂÊ»Ê‰ ÌÊ„ Ê«Õœ ⁄·Ï «·√ﬁ·", "‰ﬁ«ÿ «·Ê·«¡: ’·«ÕÌ… ﬂÊ»Ê‰ «·«” »œ«· (ÌÊ„)", ""
    AddField tdf, "LoyaltyStartDate", "DATE", 0, False, "", _
             "", "", "‰ﬁ«ÿ «·Ê·«¡:  Õ ”» «·›Ê« Ì— „‰", ""
    AddField tdf, "CreditBlockDays", "INT", 0, False, "0", _
             ">=0", "⁄œœ «·√Ì«„ ·« ÌﬂÊ‰ ”«·»«", "≈Ìﬁ«› «·»Ì⁄ «·¬Ã· ·⁄„Ì· „ √Œ— √ﬂÀ— „‰ (ÌÊ„)", ""
    AddField tdf, "EInvoiceEnabled", "BOOL", 0, False, "False", _
             "", "", " ›⁄Ì· «·›« Ê—… «·≈·ﬂ —Ê‰Ì…", ""
    AddField tdf, "OpenSslPath", "TEXT", 255, False, "", _
             "", "", "„”«— »—‰«„Ã OpenSSL", "›«—€ = openssl ›Ì „”«— «·‰Ÿ«„ (docs/46)"
    AddField tdf, "ZatcaKeyFile", "TEXT", 255, False, "", _
             "", "", "„·› «·„› «Õ «·Œ«’ ··ÃÂ«“", "secp256k1° ⁄·Ï ÃÂ«“ ¬„‰∫ ·« ÌıÕ›Ÿ ›Ì «·»Ì«‰« "
    AddField tdf, "ZatcaCertificate", "MEMO", 0, False, "", _
             "", "", "‘Â«œ… «·ÃÂ«“ (CSID)", ""
    AddField tdf, "ZatcaDeviceSerial", "TEXT", 36, False, "", _
             "", "", "«·—ﬁ„ «· ”·”·Ì ··ÃÂ«“ ·œÏ «·ÂÌ∆…", "UUID Ìı‰‘√ ⁄‰œ √Ê·  ”ÃÌ· (docs/47)"
    AddField tdf, "ZatcaBranchName", "TEXT", 100, False, "", _
             "", "", "«”„ «·›—⁄ ›Ì ‘Â«œ… «·ÃÂ«“", ""
    AddField tdf, "ZatcaIndustry", "TEXT", 100, False, "", _
             "", "", "‰‘«ÿ «·„‰‘√… ›Ì ‘Â«œ… «·ÃÂ«“", ""
    AddField tdf, "ZatcaCsr", "MEMO", 0, False, "", _
             "", "", "ÿ·» ‘Â«œ… «·ÃÂ«“ (CSR)", ""
    AddField tdf, "ZatcaComplianceToken", "MEMO", 0, False, "", _
             "", "", "‘Â«œ… «·«„ À«· (binarySecurityToken)", ""
    AddField tdf, "ZatcaComplianceSecret", "TEXT", 255, False, "", _
             "", "", "«·ﬂ·„… «·”—Ì… ·‘Â«œ… «·«„ À«·", "·«  ıﬂ » ›Ì ”Ã· «·≈—”«·"
    AddField tdf, "ZatcaRequestId", "TEXT", 30, False, "", _
             "", "", "—ﬁ„ ÿ·» ‘Â«œ… «·«„ À«·", ""
    AddField tdf, "ZatcaProductionToken", "MEMO", 0, False, "", _
             "", "", "«·‘Â«œ… «·›⁄·Ì… (binarySecurityToken)", ""
    AddField tdf, "ZatcaProductionSecret", "TEXT", 255, False, "", _
             "", "", "«·ﬂ·„… «·”—Ì… ··‘Â«œ… «·›⁄·Ì…", "·«  ıﬂ » ›Ì ”Ã· «·≈—”«·"
    AddField tdf, "ZatcaOnboardEnv", "TEXT", 12, False, "", _
             "", "", "«·»Ì∆… «· Ì ”ıÃ¯· ›ÌÂ« «·ÃÂ«“", ""
    AddField tdf, "ZatcaOnboardStage", "TEXT", 20, False, "", _
             "", "", "„—Õ·…  ”ÃÌ· «·ÃÂ«“", "COMPLIANCE À„ CHECKED À„ PRODUCTION (docs/47)"
    AddField tdf, "EtaClientId", "TEXT", 100, False, "", _
             "", "", "„’—: Client ID ·ÃÂ«“ ‰ﬁÿ… «·»Ì⁄", "„‰ »Ê«»… «·„’·Õ… ⁄‰œ  ”ÃÌ· «·ÃÂ«“ (docs/48)"
    AddField tdf, "EtaClientSecret", "TEXT", 255, False, "", _
             "", "", "„’—: Client Secret ·ÃÂ«“ ‰ﬁÿ… «·»Ì⁄", "·« Ìıﬂ » ›Ì ”Ã· «·≈—”«·"
    AddField tdf, "EtaPosSerial", "TEXT", 100, False, "", _
             "", "", "„’—: «·—ﬁ„ «· ”·”·Ì ·ÃÂ«“ ‰ﬁÿ… «·»Ì⁄", ""
    AddField tdf, "EtaPosOsVersion", "TEXT", 50, False, "", _
             "", "", "„’—: ‰Ÿ«„  ‘€Ì· «·ÃÂ«“", "›«—€ = Windows"
    AddField tdf, "EtaPreSharedKey", "TEXT", 255, False, "", _
             "", "", "„’—: «·„› «Õ «·„‘ —ﬂ ··ÃÂ«“ (≈‰ ÊıÃœ)", ""
    AddField tdf, "EtaBranchCode", "TEXT", 10, False, "", _
             "", "", "„’—: ﬂÊœ «·›—⁄", "›«—€ = 0 («·›—⁄ «·—∆Ì”Ì)"
    AddField tdf, "EtaActivityCode", "TEXT", 8, False, "", _
             "", "", "„’—: ﬂÊœ «·‰‘«ÿ", ""
    AddField tdf, "EtaGovernate", "TEXT", 50, False, "", _
             "", "", "„’—: «·„Õ«›Ÿ…", ""
    AddField tdf, "EtaLastUUID", "TEXT", 64, False, "", _
             "", "", "„’—: „⁄—¯› ¬Œ— ≈Ì’«· ··ÃÂ«“", "”·”·… «·≈Ì’«·«  (previousUUID)"
    AddField tdf, "EtaErpClientId", "TEXT", 100, False, "", _
             "", "", "„’—: Client ID ··»—‰«„Ã («·›« Ê—… «·≈·ﬂ —Ê‰Ì…)", "docs/49"
    AddField tdf, "EtaErpClientSecret", "TEXT", 255, False, "", _
             "", "", "„’—: Client Secret ··»—‰«„Ã", "·« Ìıﬂ » ›Ì ”Ã· «·≈—”«·"
    AddField tdf, "EtaSignerPath", "TEXT", 255, False, "", _
             "", "", "„’—: »—‰«„Ã «· ÊﬁÌ⁄ (›·«‘… «· ÊﬁÌ⁄)", "›«—€ = «·‰”Œ… 0.9 »·«  ÊﬁÌ⁄° ›Ì »Ì∆… „« ﬁ»· «·≈‰ «Ã ›ﬁÿ"
    AddField tdf, "EtaSignerArgs", "TEXT", 255, False, "", _
             "", "", "„’—: „⁄«„·«  »—‰«„Ã «· ÊﬁÌ⁄", "›«—€ = ""{IN}"" ""{OUT}"" ""{PIN}"""
    AddField tdf, "EtaTokenPin", "TEXT", 50, False, "", _
             "", "", "„’—: «·—ﬁ„ «·”—Ì ·›·«‘… «· ÊﬁÌ⁄", "›«—€ ≈–« ﬂ«‰ »—‰«„Ã «· ÊﬁÌ⁄ Ìÿ·»Â »‰›”Â"
    AddField tdf, "EInvoiceEnvironment", "TEXT", 12, True, """TEST""", _
             "In (""TEST"",""SIMULATION"",""PRODUCTION"")", "TEST =  Ã—Ì»Ì…° SIMULATION = „Õ«ﬂ«…° PRODUCTION = ›⁄·Ì…", "»Ì∆… «·›« Ê—… «·≈·ﬂ —Ê‰Ì…", "«·”⁄ÊœÌ…: »Ê«»… «·„ÿÊ—Ì‰ / «·„Õ«ﬂ«… / «·›⁄·Ì…∫ „’—: „« ﬁ»· «·≈‰ «Ã / «·›⁄·Ì… (docs/45)"
    AddField tdf, "ServerLiveSince", "DATETIME", 0, False, "", _
             "", "", "«·»Ì«‰«  «·›⁄·Ì… ⁄·Ï SQL Server „‰–", "Ìıﬂ » ⁄·Ï «·Œ«œ„ ⁄‰œ —»ÿ «·»—‰«„Ã »Â (docs/70): ·« Ìı‰ﬁ· ›ÊﬁÂ „‰ „·› Access° Ê«·√ÃÂ“… «·√Œ—Ï  ı—»ÿ »·« „ÿ«»ﬁ…"
    AddField tdf, "OfficeSyncComputer", "TEXT", 64, False, "", _
             "", "", "ÃÂ«“ „Â«„ «·„ﬂ »", "«”„ ÃÂ«“ Access «·–Ì ÌÕœ¯À «·ﬁÌÊœ ÊÌ—”· «·›Ê« Ì— «·≈·ﬂ —Ê‰Ì…  ·ﬁ«∆Ì« (docs/84)∫ ›«—€ = ·«  ‘€Ì·  ·ﬁ«∆Ì"
    AddField tdf, "OfficeSyncMinutes", "INT", 0, False, "15", _
             ">=0 And <=1440", "„‰ 0 ≈·Ï 1440 œﬁÌﬁ…∫ 0 = ÌœÊÌ« ›ﬁÿ", " ‘€Ì· „Â«„ «·„ﬂ » ﬂ· (œﬁÌﬁ…)", ""
    AddField tdf, "OfficeSyncLastAt", "DATETIME", 0, False, "", _
             "", "", "¬Œ—  ‘€Ì· ·„Â«„ «·„ﬂ »", ""
    AddField tdf, "OfficeSyncLastResult", "TEXT", 255, False, "", _
             "", "", "‰ ÌÃ… ¬Œ—  ‘€Ì· ·„Â«„ «·„ﬂ »", "›«—€ = »·« „‘ﬂ·…"
    AddField tdf, "HrWorkStart", "TEXT", 5, True, """08:00""", _
             "", "", "»œ«Ì… «·œÊ«„", "”«⁄…:œﬁÌﬁ…° „À· 08:30∫ «· √ŒÌ— ÌıÕ”» „‰Â° Ê ›Õ’ ’Ì€ Â «·‘«‘… (docs/124)"
    AddField tdf, "HrWorkEnd", "TEXT", 5, True, """17:00""", _
             "", "", "‰Â«Ì… «·œÊ«„", "«·«‰’—«› «·„»ﬂ— Ê«·⁄„· «·≈÷«›Ì ÌıÕ”»«‰ „‰Â"
    AddField tdf, "HrGraceMinutes", "INT", 0, True, "15", _
             ">=0 And <=240", "„‰ 0 ≈·Ï 240 œﬁÌﬁ…", "”„«Õ «· √ŒÌ— (œﬁÌﬁ…)", ""
    AddField tdf, "HrAlertDays", "INT", 0, True, "30", _
             ">=0 And <=365", "„‰ 0 ≈·Ï 365 ÌÊ„«", "«· ‰»ÌÂ ﬁ»· «‰ Â«¡ «·ÊÀ«∆ﬁ Ê«·⁄ﬁÊœ (√Ì«„)", ""
    AddField tdf, "HrSelfAttendance", "BOOL", 0, False, "True", _
             "", "", "Ì”Ã¯· «·„ÊŸ› Õ÷Ê—Â Ê«‰’—«›Â »‰›”Â", ""
    AddField tdf, "AttachMaxKB", "LONG", 0, True, "2048", _
             ">=10 And <=10240", "„‰ 10 ≈·Ï 10240 ﬂÌ·Ê»«Ì ", "«·Õœ «·√ﬁ’Ï ·ÕÃ„ «·„—›ﬁ (ﬂÌ·Ê»«Ì )", "Ì€Ì¯—Â „‰ Ì„·ﬂ ’·«ÕÌ… «·≈⁄œ«œ«  „‰ ‘«‘… «·„—›ﬁ«  (docs/126)"
    AddField tdf, "MsgSmsUrl", "TEXT", 255, False, "", _
             "", "", "⁄‰Ê«‰ »Ê«»… «·—”«∆· «·‰’Ì…", "https://... »«·—„Ê“ {PHONE} Ê{TEXT} Ê{SENDER}∫ ›«—€ = ·„  ı÷»ÿ (docs/127)"
    AddField tdf, "MsgSmsBody", "TEXT", 255, False, "", _
             "", "", "„Õ ÊÏ ÿ·» «·—”«∆· «·‰’Ì…", "›«—€ = ÿ·» GET∫ Ì»œ√ »‹ { = JSON° Ê≈·« ‰„Ê–Ã∫ »«·—„Ê“ ‰›”Â«"
    AddField tdf, "MsgSmsToken", "TEXT", 255, False, "", _
             "", "", "„› «Õ »Ê«»… «·—”«∆· «·‰’Ì…", "”—¯Ì: ·« ÌŸÂ— ›Ì ”Ã· «· œﬁÌﬁ Ê·« ÌŒ—Ã „‰ «·Œ«œ„"
    AddField tdf, "MsgSmsSender", "TEXT", 30, False, "", _
             "", "", "«”„ «·„—”· ›Ì «·—”«∆· «·‰’Ì…", ""
    AddField tdf, "MsgWaMode", "TEXT", 10, True, """LINK""", _
             "In (""LINK"",""API"")", "ÿ—Ìﬁ… Ê« ”«»: LINK —«»ÿ «·„Õ«œÀ… √Ê API »Ê«»…", "ÿ—Ìﬁ… Ê« ”«»", ""
    AddField tdf, "MsgWaUrl", "TEXT", 255, False, "", _
             "", "", "⁄‰Ê«‰ »Ê«»… Ê« ”«»", "··ÿ—Ìﬁ… API ›ﬁÿ° »«·—„Ê“ ‰›”Â«"
    AddField tdf, "MsgWaBody", "TEXT", 255, False, "", _
             "", "", "„Õ ÊÏ ÿ·» Ê« ”«»", ""
    AddField tdf, "MsgWaToken", "TEXT", 255, False, "", _
             "", "", "„› «Õ »Ê«»… Ê« ”«»", "”—¯Ì „À· „› «Õ «·—”«∆· «·‰’Ì…"
    AddIndex tdf, "PrimaryKey", "SettingID", True, True, False
    EndTable tdf, "≈⁄œ«œ«  «·„Õ·: ”Ã· Ê«Õœ ›ﬁÿ ÌÕ ÊÌ »Ì«‰«  «·„Õ· «·÷—Ì»Ì… Ê≈⁄œ«œ«  «· ‘€Ì·.", "", ""
End Sub

Private Sub CreateTable_Sequences()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Sequences") Then Exit Sub
    AddField tdf, "SequenceName", "TEXT", 30, True, "", _
             "", "", "«”„ «·⁄œ¯«œ", ""
    AddField tdf, "Prefix", "TEXT", 10, False, "", _
             "", "", "«·»«œ∆…", ""
    AddField tdf, "NextValue", "LONG", 0, True, "1", _
             ">=1", "«·—ﬁ„ «· «·Ì ÌÃ» √‰ ÌﬂÊ‰ 1 √Ê √ﬂÀ—", "«·—ﬁ„ «· «·Ì", ""
    AddField tdf, "PadLength", "BYTE", 0, True, "6", _
             "Between 0 And 12", "„‰ 0 ≈·Ï 12 Œ«‰…", "⁄œœ «·Œ«‰« ", ""
    AddField tdf, "Description", "TEXT", 100, False, "", _
             "", "", "«·Ê’›", ""
    AddIndex tdf, "PrimaryKey", "SequenceName", True, True, False
    EndTable tdf, "⁄œ¯«œ«  «· —ﬁÌ„: ÌÊ·¯œ √—ﬁ«„«  ”·”·Ì… »œÊ‰ ›ÃÊ«  ··›Ê« Ì— Ê«·”‰œ«  (Ìı“«œ œ«Œ· ‰›” „⁄«„·… «·Õ›Ÿ).", "", ""
End Sub

Private Sub CreateTable_Roles()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Roles") Then Exit Sub
    AddField tdf, "RoleID", "LONG", 0, True, "", _
             "", "", "—ﬁ„ «·œÊ—", ""
    AddField tdf, "RoleCode", "TEXT", 20, True, "", _
             "", "", "—„“ «·œÊ—", ""
    AddField tdf, "RoleName", "TEXT", 50, True, "", _
             "", "", "«”„ «·œÊ—", ""
    AddField tdf, "RoleNameEn", "TEXT", 50, False, "", _
             "", "", "«·«”„ »«·≈‰Ã·Ì“Ì…", "ÌŸÂ— ›Ì «·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…"
    AddField tdf, "Description", "TEXT", 255, False, "", _
             "", "", "«·Ê’›", ""
    AddIndex tdf, "PrimaryKey", "RoleID", True, True, False
    AddIndex tdf, "UX_RoleCode", "RoleCode", False, True, False
    EndTable tdf, "«·√œÊ«—: „” ÊÌ«  «·’·«ÕÌ« : „œÌ— «·‰Ÿ«„° „œÌ—° ﬂ«‘Ì—.", "", ""
End Sub

Private Sub CreateTable_Permissions()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Permissions") Then Exit Sub
    AddField tdf, "PermissionKey", "TEXT", 50, True, "", _
             "", "", "—„“ «·’·«ÕÌ…", ""
    AddField tdf, "PermissionName", "TEXT", 100, True, "", _
             "", "", "«”„ «·’·«ÕÌ…", ""
    AddField tdf, "PermissionNameEn", "TEXT", 100, False, "", _
             "", "", "«·«”„ »«·≈‰Ã·Ì“Ì…", "ÌŸÂ— ›Ì «·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…"
    AddField tdf, "ModuleName", "TEXT", 50, False, "", _
             "", "", "«·ﬁ”„", ""
    AddField tdf, "ModuleNameEn", "TEXT", 50, False, "", _
             "", "", "«·ﬁ”„ »«·≈‰Ã·Ì“Ì…", "ÌŸÂ— ›Ì «·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…"
    AddField tdf, "SortOrder", "INT", 0, True, "0", _
             "", "", "«· — Ì»", ""
    AddIndex tdf, "PrimaryKey", "PermissionKey", True, True, False
    EndTable tdf, "«·’·«ÕÌ« : ﬁ«∆„… «·’·«ÕÌ«  «· Ì Ì„ﬂ‰ „‰ÕÂ« ··√œÊ«—.", "", ""
End Sub

Private Sub CreateTable_RolePermissions()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "RolePermissions") Then Exit Sub
    AddField tdf, "RoleID", "LONG", 0, True, "", _
             "", "", "«·œÊ—", ""
    AddField tdf, "PermissionKey", "TEXT", 50, True, "", _
             "", "", "«·’·«ÕÌ…", ""
    AddIndex tdf, "PrimaryKey", "RoleID,PermissionKey", True, True, False
    EndTable tdf, "’·«ÕÌ«  «·√œÊ«—: —»ÿ ﬂ· œÊ— »«·’·«ÕÌ«  «·„„‰ÊÕ… ·Â (⁄·«ﬁ… „ ⁄œœ ·„ ⁄œœ).", "", ""
End Sub

Private Sub CreateTable_Employees()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Employees") Then Exit Sub
    AddField tdf, "EmployeeID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·„ÊŸ›", ""
    AddField tdf, "EmployeeName", "TEXT", 100, True, "", _
             "", "", "«”„ «·„ÊŸ›", ""
    AddField tdf, "JobTitle", "TEXT", 50, False, "", _
             "", "", "«·„”„Ï «·ÊŸÌ›Ì", ""
    AddField tdf, "Mobile", "TEXT", 20, False, "", _
             "", "", "«·ÃÊ«·", ""
    AddField tdf, "Username", "TEXT", 30, True, "", _
             "", "", "«”„ «·„” Œœ„", ""
    AddField tdf, "PasswordHash", "TEXT", 64, False, "", _
             "", "", "»’„… ﬂ·„… «·„—Ê—", "SHA-256 »’Ì€… hex∫ ﬂ·„… «·„—Ê— ‰›”Â« ·«  ıÕ›Ÿ √»œ«"
    AddField tdf, "PasswordSalt", "TEXT", 32, False, "", _
             "", "", "„·Õ «· ‘›Ì—", ""
    AddField tdf, "RoleID", "LONG", 0, True, "", _
             "", "", "«·œÊ—", ""
    AddField tdf, "MaxDiscountPercent", "RATE", 0, True, "0", _
             ">=0 And <=1", "«·‰”»… »Ì‰ 0% Ê 100%", "√ﬁ’Ï ‰”»… Œ’„", ""
    AddField tdf, "MustChangePassword", "BOOL", 0, False, "True", _
             "", "", "ÌÃ»  €ÌÌ— ﬂ·„… «·„—Ê—", ""
    AddField tdf, "FailedLoginCount", "INT", 0, True, "0", _
             "", "", "„Õ«Ê·«  «·œŒÊ· «·›«‘·…", ""
    AddField tdf, "LockedUntil", "DATETIME", 0, False, "", _
             "", "", "„ﬁ›· Õ Ï", ""
    AddField tdf, "LastLoginAt", "DATETIME", 0, False, "", _
             "", "", "¬Œ— œŒÊ·", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddField tdf, "Notes", "MEMO", 0, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "’‰œÊﬁ «·‰ﬁœÌ…", " œŒ· ›ÌÂ ‰ﬁœÌ… „»Ì⁄« Â Ê”‰œ« Â∫ ›«—€ = √Ê· ’‰œÊﬁ ﬂ«‘Ì— ‰‘ÿ"
    AddField tdf, "IsDeveloper", "BOOL", 0, False, "False", _
             "", "", "«·„»—„Ã", ""
    AddField tdf, "CustomScreens", "BOOL", 0, False, "False", _
             "", "", "’·«ÕÌ«  ‘«‘«  Œ«’…", ""
    AddField tdf, "OnPayroll", "BOOL", 0, False, "False", _
             "", "", "›Ì „”Ì— «·—Ê« »", ""
    AddField tdf, "BasicSalary", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·—« » «·√”«”Ì", ""
    AddField tdf, "HousingAllowance", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "»œ· «·”ﬂ‰", ""
    AddField tdf, "TransportAllowance", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "»œ· «·‰ﬁ·", ""
    AddField tdf, "OtherAllowance", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "»œ·«  √Œ—Ï", ""
    AddField tdf, "IsSaudi", "BOOL", 0, False, "False", _
             "", "", "„Ê«ÿ‰ («· √„Ì‰«  »Õ’ Ì «·„ÊŸ› Ê«·„‰‘√…)", ""
    AddField tdf, "AdvanceInstallment", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "ﬁ”ÿ «·”·›… «·‘Â—Ì", "0 = ÌıŒ’„ ﬂ· «·—’Ìœ ›Ì √Ê· „”Ì—"
    AddField tdf, "InsuredWage", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "√Ã— «·«‘ —«ﬂ ›Ì «· √„Ì‰« ", "0 = ÌıÕ”» „‰ «·—« » («·”⁄ÊœÌ…: «·√”«”Ì + «·”ﬂ‰° „’—: «·√”«”Ì + ﬂ· «·»œ·«  «·À«» …)∫ docs/116"
    AddField tdf, "SalaryTaxExempt", "BOOL", 0, False, "False", _
             "", "", "„⁄›Ï „‰ ÷—Ì»… ﬂ”» «·⁄„·", ""
    AddField tdf, "NationalID", "TEXT", 15, False, "", _
             "", "", "—ﬁ„ «·ÂÊÌ… / «·≈ﬁ«„…", ""
    AddField tdf, "IBAN", "TEXT", 34, False, "", _
             "", "", "¬Ì»«‰ «·„ÊŸ›", ""
    AddField tdf, "HireDate", "DATE", 0, False, "", _
             "", "", " «—ÌŒ «· ⁄ÌÌ‰", ""
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "„—ﬂ“ «· ﬂ·›…", "„»Ì⁄« Â Ê„”Ì— —« »Â ⁄·Ï Â–« «·„—ﬂ“"
    AddField tdf, "WarehouseID", "LONG", 0, False, "", _
             "", "", "„Œ“‰ «·„” Œœ„", "›«—€ = «·„Œ“‰ «·—∆Ì”Ì"
    AddIndex tdf, "PrimaryKey", "EmployeeID", True, True, False
    AddIndex tdf, "UX_Username", "Username", False, True, False
    EndTable tdf, "«·„ÊŸ›Ê‰ Ê«·„” Œœ„Ê‰: ﬂ· „ÊŸ› ÂÊ „” Œœ„ ··‰Ÿ«„∫ ·« ÌıÕ–› »· Ìı⁄ÿÛ¯· ··Õ›«Ÿ ⁄·Ï ”Ã· ⁄„·Ì« Â.", "", ""
End Sub

Private Sub CreateTable_Screens()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Screens") Then Exit Sub
    AddField tdf, "ScreenName", "TEXT", 64, True, "", _
             "", "", "«”„ «·‘«‘… ›Ì Access", ""
    AddField tdf, "ScreenTitle", "TEXT", 100, True, "", _
             "", "", "«·‘«‘…", ""
    AddField tdf, "ScreenTitleEn", "TEXT", 100, False, "", _
             "", "", "«·«”„ »«·≈‰Ã·Ì“Ì…", "ÌŸÂ— ›Ì «·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…"
    AddField tdf, "ModuleName", "TEXT", 50, False, "", _
             "", "", "«·ﬁ”„", ""
    AddField tdf, "ModuleNameEn", "TEXT", 50, False, "", _
             "", "", "«·ﬁ”„ »«·≈‰Ã·Ì“Ì…", "ÌŸÂ— ›Ì «·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…"
    AddField tdf, "SortOrder", "INT", 0, True, "0", _
             "", "", "«· — Ì»", ""
    AddField tdf, "PermissionKey", "TEXT", 50, False, "", _
             "", "", "’·«ÕÌ… «·œÊ—", "›«—€ = „ «Õ… ·ﬂ· «·„” Œœ„Ì‰∫  ı” Œœ„ ··„” Œœ„ «·–Ì ·Ì”  ·Â ’·«ÕÌ«  ‘«‘«  Œ«’…"
    AddField tdf, "HasAdd", "BOOL", 0, False, "False", _
             "", "", "›ÌÂ« ≈÷«›… / Õ›Ÿ „” ‰œ", ""
    AddField tdf, "HasEdit", "BOOL", 0, False, "False", _
             "", "", "›ÌÂ«  ⁄œÌ·", ""
    AddField tdf, "HasDelete", "BOOL", 0, False, "False", _
             "", "", "›ÌÂ« Õ–›", ""
    AddIndex tdf, "PrimaryKey", "ScreenName", True, True, False
    EndTable tdf, "«·‘«‘« : ﬂ· ‘«‘… ›Ì «·»—‰«„Ã° Ê„« Ì‰ÿ»ﬁ ⁄·ÌÂ« „‰ ≈÷«›… Ê ⁄œÌ· ÊÕ–›° Ê’·«ÕÌ… «·œÊ— «· Ì  › ÕÂ«.", "", ""
End Sub

Private Sub CreateTable_UserScreens()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "UserScreens") Then Exit Sub
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„” Œœ„", ""
    AddField tdf, "ScreenName", "TEXT", 64, True, "", _
             "", "", "«·‘«‘…", ""
    AddField tdf, "CanOpen", "BOOL", 0, False, "False", _
             "", "", "› Õ", ""
    AddField tdf, "CanAdd", "BOOL", 0, False, "False", _
             "", "", "≈÷«›…", ""
    AddField tdf, "CanEdit", "BOOL", 0, False, "False", _
             "", "", " ⁄œÌ·", ""
    AddField tdf, "CanDelete", "BOOL", 0, False, "False", _
             "", "", "Õ–›", ""
    AddIndex tdf, "PrimaryKey", "EmployeeID,ScreenName", True, True, False
    EndTable tdf, "’·«ÕÌ«  «·‘«‘«  ··„” Œœ„: ··„” Œœ„ «·–Ì ›ı⁄¯·  ·Â ´’·«ÕÌ«  ‘«‘«  Œ«’…ª: «·‘«‘«  «· Ì Ì› ÕÂ«° Ê«·≈÷«›… Ê«· ⁄œÌ· Ê«·Õ–› ›Ì ﬂ· ‘«‘….", "", ""
End Sub

Private Sub CreateTable_Activations()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Activations") Then Exit Sub
    AddField tdf, "ActivationID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «· ›⁄Ì·", ""
    AddField tdf, "MachineID", "TEXT", 24, True, "", _
             "", "", "—ﬁ„ «·ÃÂ«“", "»’„… ·ÊÕ… «·√„ Ê«·„⁄«·Ã Êﬁ—’ «·‰Ÿ«„ (modActivation.MachineID)"
    AddField tdf, "ActivationCode", "TEXT", 30, True, "", _
             "", "", "ﬂÊœ «· ›⁄Ì·", ""
    AddField tdf, "ComputerName", "TEXT", 64, False, "", _
             "", "", "«”„ «·ÃÂ«“", ""
    AddField tdf, "ActivatedAt", "DATETIME", 0, False, "Now()", _
             "", "", " «—ÌŒ «· ›⁄Ì·", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "›⁄¯·Â", ""
    AddIndex tdf, "PrimaryKey", "ActivationID", True, True, False
    AddIndex tdf, "UX_MachineID", "MachineID", False, True, False
    EndTable tdf, " ›⁄Ì· «·»—‰«„Ã: «·√ÃÂ“… «·„›⁄¯· ⁄·ÌÂ« «·»—‰«„Ã: —ﬁ„ «·ÃÂ«“ ÊﬂÊœ «· ›⁄Ì· «·’«œ— „‰ «·„»—„Ã.", "", ""
End Sub

Private Sub CreateTable_Categories()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Categories") Then Exit Sub
    AddField tdf, "CategoryID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «· ’‰Ì›", ""
    AddField tdf, "CategoryName", "TEXT", 100, True, "", _
             "", "", "«”„ «· ’‰Ì›", ""
    AddField tdf, "CategoryNameEn", "TEXT", 100, False, "", _
             "", "", "«·«”„ »«·≈‰Ã·Ì“Ì…", "ÌŸÂ— ›Ì «·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…"
    AddField tdf, "Description", "TEXT", 255, False, "", _
             "", "", "«·Ê’›", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddField tdf, "ImagePath", "TEXT", 255, False, "", _
             "", "", "’Ê—… «· ’‰Ì›", ""
    AddField tdf, "TileColor", "TEXT", 10, True, """BLUE""", _
             "In (""BLUE"",""GREEN"",""ORANGE"",""PURPLE"",""RED"",""INDIGO"",""TEAL"",""PINK"",""BROWN"",""GREY"")", "«Œ — «··Ê‰ „‰ «·ﬁ«∆„…", "·Ê‰ «·“—", ""
    AddField tdf, "SortOrder", "INT", 0, True, "0", _
             "", "", " — Ì» «·⁄—÷", ""
    AddField tdf, "IsAddOn", "BOOL", 0, False, "False", _
             "", "", "›∆… ≈÷«›« ", ""
    AddIndex tdf, "PrimaryKey", "CategoryID", True, True, False
    AddIndex tdf, "UX_CategoryName", "CategoryName", False, True, False
    EndTable tdf, "«· ’‰Ì›« :  ’‰Ì›«  «·„‰ Ã«  (≈·ﬂ —Ê‰Ì« ° „Ê«œ €–«∆Ì…° ...).", "", ""
End Sub

Private Sub CreateTable_Units()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Units") Then Exit Sub
    AddField tdf, "UnitID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·ÊÕœ…", ""
    AddField tdf, "UnitName", "TEXT", 30, True, "", _
             "", "", "«”„ «·ÊÕœ…", ""
    AddField tdf, "UnitNameEn", "TEXT", 30, False, "", _
             "", "", "«·«”„ »«·≈‰Ã·Ì“Ì…", "ÌŸÂ— ›Ì «·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…"
    AddField tdf, "ZatcaUnitCode", "TEXT", 10, False, "", _
             "", "", "—„“ «·ÊÕœ… (UN/ECE)", ""
    AddField tdf, "EtaUnitCode", "TEXT", 10, False, "", _
             "", "", "—„“ «·ÊÕœ… ·œÏ „’·Õ… «·÷—«∆» «·„’—Ì…", "›«—€ = EA (docs/48)"
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddIndex tdf, "PrimaryKey", "UnitID", True, True, False
    AddIndex tdf, "UX_UnitName", "UnitName", False, True, False
    EndTable tdf, "ÊÕœ«  «·ﬁÌ«”: ÊÕœ«  «·»Ì⁄ (Õ»…° ﬂ— Ê‰° ﬂÌ·Ê° ...) „⁄ —„“Â« ›Ì ›« Ê—… «·ÂÌ∆….", "", ""
End Sub

Private Sub CreateTable_PaymentMethods()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PaymentMethods") Then Exit Sub
    AddField tdf, "PaymentMethodID", "LONG", 0, True, "", _
             "", "", "—ﬁ„ «·ÿ—Ìﬁ…", ""
    AddField tdf, "MethodName", "TEXT", 50, True, "", _
             "", "", "ÿ—Ìﬁ… «·œ›⁄", ""
    AddField tdf, "MethodNameEn", "TEXT", 50, False, "", _
             "", "", "«·«”„ »«·≈‰Ã·Ì“Ì…", "ÌŸÂ— ›Ì «·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…"
    AddField tdf, "ZatcaCode", "TEXT", 5, False, "", _
             "", "", "—„“ «·ÂÌ∆…", ""
    AddField tdf, "SortOrder", "INT", 0, True, "0", _
             "", "", "«· — Ì»", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddIndex tdf, "PrimaryKey", "PaymentMethodID", True, True, False
    AddIndex tdf, "UX_MethodName", "MethodName", False, True, False
    EndTable tdf, "ÿ—ﬁ «·œ›⁄: ÿ—ﬁ œ›⁄ «·„»«·€ «·„”œœ… „⁄ —„“Â« ›Ì ›« Ê—… «·ÂÌ∆… (UNTDID 4461).", "", ""
End Sub

Private Sub CreateTable_Currencies()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Currencies") Then Exit Sub
    AddField tdf, "CurrencyCode", "TEXT", 3, True, "", _
             "Len([CurrencyCode])=3", "—„“ «·⁄„·… 3 √Õ—› (ISO 4217) „À· USD", "—„“ «·⁄„·…", ""
    AddField tdf, "CurrencyName", "TEXT", 50, True, "", _
             "", "", "«”„ «·⁄„·…", ""
    AddField tdf, "CurrencyNameEn", "TEXT", 50, False, "", _
             "", "", "«”„ «·⁄„·… »«·≈‰Ã·Ì“Ì…", ""
    AddField tdf, "Symbol", "TEXT", 10, False, "", _
             "", "", "«·—„“ «·„Œ ’—", ""
    AddField tdf, "DecimalPlaces", "BYTE", 0, True, "2", _
             "Between 0 And 3", "„‰ 0 ≈·Ï 3 Œ«‰« ", "⁄œœ «·Œ«‰«  «·⁄‘—Ì…", ""
    AddField tdf, "SortOrder", "INT", 0, True, "0", _
             "", "", "«· — Ì»", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddIndex tdf, "PrimaryKey", "CurrencyCode", True, True, False
    AddIndex tdf, "UX_CurrencyName", "CurrencyName", False, True, False
    EndTable tdf, "«·⁄„·« : ⁄„·«  «· ⁄«„·. ⁄„·… «·»—‰«„Ã ÂÌ Settings.CurrencyCode («·—Ì«·)° Êﬂ· «·„»«·€  ıÕ›Ÿ »Â«∫ «·„” ‰œ »⁄„·… √Œ—Ï ÌÕ›Ÿ ⁄„· Â Ê„⁄«„·Â Ê„»·€Â »Â«.", "", ""
End Sub

Private Sub CreateTable_CurrencyRates()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "CurrencyRates") Then Exit Sub
    AddField tdf, "CurrencyRateID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "CurrencyCode", "TEXT", 3, True, "", _
             "", "", "«·⁄„·…", ""
    AddField tdf, "RateDate", "DATE", 0, True, "Date()", _
             "", "", "«· «—ÌŒ", ""
    AddField tdf, "Rate", "RATE", 0, True, "1", _
             ">0", "«·„⁄«„· ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "«·„⁄«„·", ""
    AddField tdf, "Notes", "TEXT", 100, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "CurrencyRateID", True, True, False
    AddIndex tdf, "UX_CurrencyCode_RateDate", "CurrencyCode,RateDate", False, True, False
    EndTable tdf, "√”⁄«— «·⁄„·« : „⁄«„· ﬂ· ⁄„·… ›Ì  «—ÌŒ: ﬁÌ„… ÊÕœ… Ê«Õœ… „‰Â« »⁄„·… «·»—‰«„Ã. «·„” ‰œ Ì√Œ– ¬Œ— ”⁄— ›Ì  «—ÌŒÂ √Ê ﬁ»·Â.", "", ""
End Sub

Private Sub CreateTable_CashBoxes()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "CashBoxes") Then Exit Sub
    AddField tdf, "CashBoxID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·’‰œÊﬁ", ""
    AddField tdf, "BoxName", "TEXT", 50, True, "", _
             "", "", "«”„ «·’‰œÊﬁ", ""
    AddField tdf, "BoxNameEn", "TEXT", 50, False, "", _
             "", "", "«·«”„ »«·≈‰Ã·Ì“Ì…", "ÌŸÂ— ›Ì «·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…"
    AddField tdf, "BoxType", "TEXT", 10, True, """CASHIER""", _
             "In (""MAIN"",""CASHIER"",""CUSTODY"")", "MAIN = Œ“Ì‰… —∆Ì”Ì…° CASHIER = ’‰œÊﬁ ﬂ«‘Ì—° CUSTODY = ⁄Âœ… „‰œÊ»", "«·‰Ê⁄", ""
    AddField tdf, "OpeningBalance", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·—’Ìœ «·«›  «ÕÌ", ""
    AddField tdf, "OpeningDate", "DATE", 0, True, "Date()", _
             "", "", " «—ÌŒ «·—’Ìœ «·«›  «ÕÌ", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddField tdf, "SalesRepID", "LONG", 0, False, "", _
             "", "", "«·„‰œÊ» ’«Õ» «·⁄Âœ…", "·’‰œÊﬁ ⁄Âœ… «·„‰œÊ»"
    AddField tdf, "ConfirmReceipt", "BOOL", 0, False, "False", _
             "", "", "«· ÕÊÌ· ≈·ÌÂ ÌÕ «Ã  √ﬂÌœ «·«” ·«„", ""
    AddIndex tdf, "PrimaryKey", "CashBoxID", True, True, False
    AddIndex tdf, "UX_BoxName", "BoxName", False, True, False
    EndTable tdf, "«·Œ“Ì‰… Ê«·’‰«œÌﬁ: «·Œ“Ì‰… «·—∆Ì”Ì… Ê’‰«œÌﬁ «·ﬂ«‘Ì—. «·—’Ìœ ·« ÌıŒ“Û¯‰: ÌıÕ”» „‰ «·Õ—ﬂ«  (qryCashMovements).", "", ""
End Sub

Private Sub CreateTable_CashBoxUsers()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "CashBoxUsers") Then Exit Sub
    AddField tdf, "CashBoxUserID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "CashBoxID", "LONG", 0, True, "", _
             "", "", "«·’‰œÊﬁ", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„” Œœ„", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "CashBoxUserID", True, True, False
    AddIndex tdf, "UX_CashBoxID_EmployeeID", "CashBoxID,EmployeeID", False, True, False
    EndTable tdf, "√„‰«¡ «·’‰«œÌﬁ: «·„” Œœ„Ê‰ «·„”ƒÊ·Ê‰ ⁄‰ ﬂ· ’‰œÊﬁ: Ì’—›Ê‰ „‰Â ÊÌÕÊ¯·Ê‰ ÊÌ’›¯Ê‰Â ÊÌ” ·„Ê‰ «· ÕÊÌ·«  ≈·ÌÂ. ’‰œÊﬁ »·« √„‰«¡ Ì’—› „‰Â ﬂ· „‰ ·Â ’·«ÕÌ… «·Œ“Ì‰….", "", ""
End Sub

Private Sub CreateTable_Warehouses()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Warehouses") Then Exit Sub
    AddField tdf, "WarehouseID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·„Œ“‰", ""
    AddField tdf, "WarehouseCode", "TEXT", 20, False, "", _
             "", "", "ﬂÊœ «·„Œ“‰", ""
    AddField tdf, "WarehouseName", "TEXT", 50, True, "", _
             "", "", "«”„ «·„Œ“‰", ""
    AddField tdf, "WarehouseNameEn", "TEXT", 50, False, "", _
             "", "", "«·«”„ »«·≈‰Ã·Ì“Ì…", "ÌŸÂ— ›Ì «·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…"
    AddField tdf, "WarehouseType", "TEXT", 10, True, """MAIN""", _
             "In (""MAIN"",""BRANCH"",""VAN"",""WIP"")", "MAIN = —∆Ì”Ì° BRANCH = ›—⁄° VAN = ”Ì«—… „‰œÊ»° WIP =  Õ  «· ‘€Ì·", "«·‰Ê⁄", ""
    AddField tdf, "KeeperID", "LONG", 0, False, "", _
             "", "", "√„Ì‰ «·„Œ“‰", ""
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "„—ﬂ“ «· ﬂ·›…", ""
    AddField tdf, "SalesRepID", "LONG", 0, False, "", _
             "", "", "«·„‰œÊ» (”Ì«—…)", ""
    AddField tdf, "ConfirmReceipt", "BOOL", 0, False, "False", _
             "", "", "«· ÕÊÌ· ≈·ÌÂ ÌÕ «Ã  √ﬂÌœ «·«” ·«„", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "WarehouseID", True, True, False
    AddIndex tdf, "UX_WarehouseName", "WarehouseName", False, True, False
    EndTable tdf, "«·„Œ«“‰: «·„Œ“‰ «·—∆Ì”Ì Ê«·›—Ê⁄ Ê”Ì«—«  «·„‰œÊ»Ì‰ Ê Õ  «· ‘€Ì·. —’Ìœ «·’‰› ›Ì «·„Œ“‰ = „Ã„Ê⁄ Õ—ﬂ« Â ›ÌÂ (InventoryTransactions.WarehouseID)∫ Ê«· ﬂ·›… „ Ê”ÿ Ê«Õœ ··’‰› ›Ì ﬂ· «·„Œ«“‰ (docs/57). Õ”«» „Œ“Ê‰ «·„Œ“‰ «·—∆Ì”Ì 1400° Ê€Ì—Â 140000 + —ﬁ„Â (docs/58).", "", ""
End Sub

Private Sub CreateTable_Suppliers()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Suppliers") Then Exit Sub
    AddField tdf, "SupplierID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·„Ê—œ", ""
    AddField tdf, "SupplierName", "TEXT", 150, True, "", _
             "", "", "«”„ «·„Ê—œ", ""
    AddField tdf, "SupplierNameEn", "TEXT", 150, False, "", _
             "", "", "«·«”„ »«·≈‰Ã·Ì“Ì…", "ÌŸÂ— ›Ì «·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…"
    AddField tdf, "ContactPerson", "TEXT", 100, False, "", _
             "", "", "«·‘Œ’ «·„”ƒÊ·", ""
    AddField tdf, "Mobile", "TEXT", 20, False, "", _
             "", "", "«·ÃÊ«·", ""
    AddField tdf, "Phone", "TEXT", 20, False, "", _
             "", "", "«·Â« ›", ""
    AddField tdf, "Email", "TEXT", 100, False, "", _
             "", "", "«·»—Ìœ «·≈·ﬂ —Ê‰Ì", ""
    AddField tdf, "VATNumber", "TEXT", 15, False, "", _
             "Is Null Or Like ""3#############3"" Or Like ""#########""", "«·—ﬁ„ «·÷—Ì»Ì: 15 —ﬁ„« Ì»œ√ ÊÌ‰ ÂÌ »«·—ﬁ„ 3 («·”⁄ÊœÌ…)° √Ê 9 √—ﬁ«„ („’—)", "«·—ﬁ„ «·÷—Ì»Ì", ""
    AddField tdf, "CRNumber", "TEXT", 20, False, "", _
             "", "", "«·”Ã· «· Ã«—Ì", ""
    AddField tdf, "Address", "TEXT", 255, False, "", _
             "", "", "«·⁄‰Ê«‰", ""
    AddField tdf, "City", "TEXT", 50, False, "", _
             "", "", "«·„œÌ‰…", ""
    AddField tdf, "OpeningBalance", "MONEY", 0, True, "0", _
             "", "", "«·—’Ìœ «·«›  «ÕÌ", "„ÊÃ» = «·„Õ· „œÌ‰ ··„Ê—œ"
    AddField tdf, "CurrentBalance", "MONEY", 0, True, "0", _
             "", "", "«·—’Ìœ «·Õ«·Ì", "ﬁÌ„… „”«⁄œ…∫ «·„—Ã⁄ ÂÊ SupplierBalanceQuery"
    AddField tdf, "PaymentTermsDays", "INT", 0, False, "30", _
             ">=0", "⁄œœ «·√Ì«„ ·« ÌﬂÊ‰ ”«·»«", "„œ… «·”œ«œ (ÌÊ„)", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddField tdf, "Notes", "MEMO", 0, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddField tdf, "CurrencyCode", "TEXT", 3, False, """SAR""", _
             "", "", "⁄„·… «· ⁄«„·", " ıﬁ —Õ ›Ì ›Ê« Ì—Â Ê”‰œ« Â"
    AddIndex tdf, "PrimaryKey", "SupplierID", True, True, False
    AddIndex tdf, "IX_SupplierName", "SupplierName", False, False, False
    AddIndex tdf, "IX_Mobile", "Mobile", False, False, False
    EndTable tdf, "«·„Ê—œÊ‰: »Ì«‰«  «·„Ê—œÌ‰. «·—’Ìœ «·Õ«·Ì ﬁÌ„… „”«⁄œ…  ıÕœÛ¯À »«·ﬂÊœ ÊÌ„ﬂ‰ ≈⁄«œ… «Õ ”«»Â« „‰ «·Õ—ﬂ« .", "", ""
End Sub

Private Sub CreateTable_PriceLists()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PriceLists") Then Exit Sub
    AddField tdf, "PriceListID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·ﬁ«∆„…", ""
    AddField tdf, "ListName", "TEXT", 100, True, "", _
             "", "", "«”„ «·ﬁ«∆„…", ""
    AddField tdf, "ListNameEn", "TEXT", 100, False, "", _
             "", "", "«·«”„ »«·≈‰Ã·Ì“Ì…", "ÌŸÂ— ›Ì «·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…"
    AddField tdf, "DiscountPercent", "RATE", 0, True, "0", _
             ">=0 And <1", "«·‰”»… ÌÃ» √‰  ﬂÊ‰ »Ì‰ 0% Ê 100%", "Œ’„ «·√’‰«› €Ì— «·„”⁄¯—… ›ÌÂ«", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "PriceListID", True, True, False
    AddIndex tdf, "UX_ListName", "ListName", False, True, False
    EndTable tdf, "ﬁÊ«∆„ «·√”⁄«—: ﬁÊ«∆„ √”⁄«— «·»Ì⁄ (docs/73):  Ã“∆… / Ã„·… / „Ê“⁄.  ı”‰œ ··⁄„Ì· (Customers.PriceListID)∫ √”⁄«— √’‰«›Â« ›Ì PriceListItems° Ê«·’‰› «·–Ì ·Ì” ›ÌÂ« Ìı»«⁄ »”⁄—Â «·„⁄ «œ ‰«ﬁ’ ‰”»… Œ’„ «·ﬁ«∆„….", "", ""
End Sub

Private Sub CreateTable_Customers()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Customers") Then Exit Sub
    AddField tdf, "CustomerID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·⁄„Ì·", ""
    AddField tdf, "CustomerName", "TEXT", 150, True, "", _
             "", "", "«”„ «·⁄„Ì·", ""
    AddField tdf, "CustomerNameEn", "TEXT", 150, False, "", _
             "", "", "«·«”„ »«·≈‰Ã·Ì“Ì…", "ÌŸÂ— ›Ì «·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…"
    AddField tdf, "Mobile", "TEXT", 20, False, "", _
             "", "", "«·ÃÊ«·", ""
    AddField tdf, "Phone", "TEXT", 20, False, "", _
             "", "", "«·Â« ›", ""
    AddField tdf, "Email", "TEXT", 100, False, "", _
             "", "", "«·»—Ìœ «·≈·ﬂ —Ê‰Ì", ""
    AddField tdf, "VATNumber", "TEXT", 15, False, "", _
             "Is Null Or Like ""3#############3"" Or Like ""#########""", "«·—ﬁ„ «·÷—Ì»Ì: 15 —ﬁ„« Ì»œ√ ÊÌ‰ ÂÌ »«·—ﬁ„ 3 («·”⁄ÊœÌ…)° √Ê 9 √—ﬁ«„ („’—)", "«·—ﬁ„ «·÷—Ì»Ì", "≈–« ÊıÃœ  ’œ— ··⁄„Ì· ›« Ê—… ÷—Ì»Ì… B2B"
    AddField tdf, "CRNumber", "TEXT", 20, False, "", _
             "", "", "«·”Ã· «· Ã«—Ì", ""
    AddField tdf, "BuildingNo", "TEXT", 10, False, "", _
             "", "", "—ﬁ„ «·„»‰Ï", ""
    AddField tdf, "StreetName", "TEXT", 100, False, "", _
             "", "", "«·‘«—⁄", ""
    AddField tdf, "District", "TEXT", 100, False, "", _
             "", "", "«·ÕÌ", ""
    AddField tdf, "City", "TEXT", 50, False, "", _
             "", "", "«·„œÌ‰…", ""
    AddField tdf, "PostalCode", "TEXT", 10, False, "", _
             "", "", "«·—„“ «·»—ÌœÌ", ""
    AddField tdf, "Address", "TEXT", 255, False, "", _
             "", "", "«·⁄‰Ê«‰", ""
    AddField tdf, "NationalID", "TEXT", 20, False, "", _
             "", "", "—ﬁ„ «·ÂÊÌ… / «·—ﬁ„ «·ﬁÊ„Ì", "„’—: ··≈Ì’«· 150 √·› Ã‰ÌÂ √Ê √ﬂÀ— (docs/48)"
    AddField tdf, "OpeningBalance", "MONEY", 0, True, "0", _
             "", "", "«·—’Ìœ «·«›  «ÕÌ", "„ÊÃ» = «·⁄„Ì· „œÌ‰ ··„Õ·"
    AddField tdf, "CurrentBalance", "MONEY", 0, True, "0", _
             "", "", "«·—’Ìœ «·Õ«·Ì", "ﬁÌ„… „”«⁄œ…∫ «·„—Ã⁄ ÂÊ CustomerBalanceQuery"
    AddField tdf, "AllowCredit", "BOOL", 0, False, "True", _
             "", "", "Ì”„Õ »«·»Ì⁄ «·¬Ã·", ""
    AddField tdf, "CreditLimit", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "Õœ «·«∆ „«‰", "0 = »œÊ‰ Õœ"
    AddField tdf, "PaymentTermsDays", "INT", 0, False, "30", _
             ">=0", "⁄œœ «·√Ì«„ ·« ÌﬂÊ‰ ”«·»«", "„œ… «·”œ«œ (ÌÊ„)", ""
    AddField tdf, "IsSystem", "BOOL", 0, False, "False", _
             "", "", "”Ã· ‰Ÿ«„", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddField tdf, "Notes", "MEMO", 0, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddField tdf, "SalesRepID", "LONG", 0, False, "", _
             "", "", "«·„‰œÊ»", "«·„‰œÊ» «·„”ƒÊ· ⁄‰ «·⁄„Ì·:  ı‰”» ·Â ›Ê« Ì—Â Ê Õ’Ì·« Â"
    AddField tdf, "PriceListID", "LONG", 0, False, "", _
             "", "", "ﬁ«∆„… «·√”⁄«—", "›«—€ = ”⁄— «·»Ì⁄ «·„⁄ «œ (docs/73)∫ «·ﬁ«∆„… ÂÌ ›∆… «·⁄„Ì·:  Ã“∆… / Ã„·… / „Ê“⁄"
    AddIndex tdf, "PrimaryKey", "CustomerID", True, True, False
    AddIndex tdf, "IX_CustomerName", "CustomerName", False, False, False
    AddIndex tdf, "IX_Mobile", "Mobile", False, False, False
    EndTable tdf, "«·⁄„·«¡: »Ì«‰«  «·⁄„·«¡. «·”Ã· —ﬁ„ 1 ÂÊ ""⁄„Ì· ‰ﬁœÌ"" «·«› —«÷Ì Ê·« ÌıÕ–›.", "", ""
End Sub

Private Sub CreateTable_Products()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Products") Then Exit Sub
    AddField tdf, "ProductID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·„‰ Ã", ""
    AddField tdf, "ProductCode", "TEXT", 30, True, "", _
             "", "", "ﬂÊœ «·„‰ Ã", ""
    AddField tdf, "Barcode", "TEXT", 50, False, "", _
             "", "", "«·»«—ﬂÊœ", ""
    AddField tdf, "ProductName", "TEXT", 150, True, "", _
             "", "", "«”„ «·„‰ Ã", ""
    AddField tdf, "ProductNameEn", "TEXT", 150, False, "", _
             "", "", "«·«”„ »«·≈‰Ã·Ì“Ì…", ""
    AddField tdf, "CategoryID", "LONG", 0, True, "1", _
             "", "", "«· ’‰Ì›", ""
    AddField tdf, "UnitID", "LONG", 0, True, "1", _
             "", "", "«·ÊÕœ…", ""
    AddField tdf, "PurchasePrice", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "¬Œ— ”⁄— ‘—«¡", "»œÊ‰ ÷—Ì»…"
    AddField tdf, "AverageCost", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "„ Ê”ÿ «· ﬂ·›…", "«·„ Ê”ÿ «·„—Ã¯Õ° ÌıÕœÛ¯À „⁄ ﬂ· ‘—«¡"
    AddField tdf, "SellingPrice", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "”⁄— «·»Ì⁄", "‘«„· «·÷—Ì»… ≈–« ﬂ«‰ «·≈⁄œ«œ PricesIncludeVAT „›⁄¯·«"
    AddField tdf, "VATCategory", "TEXT", 1, True, """S""", _
             "In (""S"",""Z"",""E"")", "S = Œ«÷⁄ 15%° Z = ‰”»… ’›—Ì…° E = „⁄›Ï", "«·›∆… «·÷—Ì»Ì…", ""
    AddField tdf, "CurrentQuantity", "QTY", 0, True, "0", _
             "", "", "«·ﬂ„Ì… «·Õ«·Ì…", ""
    AddField tdf, "MinimumQuantity", "QTY", 0, True, "0", _
             ">=0", "«·Õœ «·√œ‰Ï ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "Õœ ≈⁄«œ… «·ÿ·»", ""
    AddField tdf, "SupplierID", "LONG", 0, False, "", _
             "", "", "«·„Ê—œ «·«› —«÷Ì", ""
    AddField tdf, "ProductLocation", "TEXT", 50, False, "", _
             "", "", "„ﬂ«‰ «·„‰ Ã", ""
    AddField tdf, "Notes", "MEMO", 0, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddField tdf, "UpdatedAt", "DATETIME", 0, False, "", _
             "", "", "¬Œ—  ⁄œÌ·", ""
    AddField tdf, "ImagePath", "TEXT", 255, False, "", _
             "", "", "’Ê—… «·„‰ Ã", "·‘«‘«  «··„”∫ „”«— ﬂ«„· √Ê «”„ „·› ›Ì „Ã·œ «·’Ê—"
    AddField tdf, "TrackStock", "BOOL", 0, False, "True", _
             "", "", "Ì «»⁄ «·„Œ“Ê‰", ""
    AddField tdf, "HasSerial", "BOOL", 0, False, "False", _
             "", "", "Ìı  »⁄ »«·—ﬁ„ «· ”·”·Ì", ""
    AddField tdf, "WarrantyMonths", "INT", 0, False, "0", _
             ">=0", "„œ… «·÷„«‰ ·«  ﬂÊ‰ ”«·»…", "„œ… «·÷„«‰ (‘ÂÊ—)", ""
    AddField tdf, "SizePriceM", "MONEY", 0, False, "", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "”⁄— «·ÕÃ„ «·Ê”ÿ", ""
    AddField tdf, "SizePriceL", "MONEY", 0, False, "", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "”⁄— «·ÕÃ„ «·ﬂ»Ì—", ""
    AddField tdf, "EtaItemType", "TEXT", 3, False, "", _
             "", "", "„’—: ‰Ê⁄ ﬂÊœ «·’‰›", "EGS (ﬂÊœ œ«Œ·Ì „”Ã¯·) √Ê GS1∫ ›«—€ = EGS (docs/48)"
    AddField tdf, "EtaItemCode", "TEXT", 100, False, "", _
             "", "", "„’—: ﬂÊœ «·’‰› ·œÏ «·„’·Õ…", "„À· EG-123456789-1001° „”Ã¯· ›Ì »Ê«»… «·„’·Õ…"
    AddField tdf, "ReorderQuantity", "QTY", 0, True, "0", _
             ">=0", "«·ﬂ„Ì… ·«  ﬂÊ‰ ”«·»…", "ﬂ„Ì… ≈⁄«œ… «·ÿ·»", "docs/74: „« Ìıﬁ —Õ ‘—«ƒÂ ÕÌ‰ Ì’· «·—’Ìœ ·Õœ ≈⁄«œ… «·ÿ·»∫ 0 = „« Ì—›⁄ «·—’Ìœ ·÷⁄› «·Õœ"
    AddField tdf, "HasVariants", "BOOL", 0, False, "False", _
             "", "", "·Â „ﬁ«”«  Ê√·Ê«‰", ""
    AddField tdf, "ParentProductID", "LONG", 0, False, "", _
             "", "", "«·„ÊœÌ·", "»œÊ‰ ⁄·«ﬁ…: «·’‰› «·√» ·„ﬁ«” √Ê ·Ê‰ (docs/120)"
    AddField tdf, "VariantSize", "TEXT", 20, False, "", _
             "", "", "«·„ﬁ«”", ""
    AddField tdf, "VariantColor", "TEXT", 30, False, "", _
             "", "", "«··Ê‰", ""
    AddField tdf, "HasExpiry", "BOOL", 0, False, "False", _
             "", "", "Ìı  »⁄ »«· ‘€Ì·… Ê «—ÌŒ «·«‰ Â«¡", ""
    AddField tdf, "ExpiryAlertDays", "INT", 0, False, "30", _
             ">=0", "√Ì«„ «· ‰»ÌÂ ·«  ﬂÊ‰ ”«·»…", "«· ‰»ÌÂ ﬁ»· «·«‰ Â«¡ (√Ì«„)", ""
    AddIndex tdf, "PrimaryKey", "ProductID", True, True, False
    AddIndex tdf, "UX_ProductCode", "ProductCode", False, True, False
    AddIndex tdf, "UX_Barcode", "Barcode", False, True, True
    AddIndex tdf, "IX_ProductName", "ProductName", False, False, False
    AddIndex tdf, "IX_ParentProductID", "ParentProductID", False, False, False
    EndTable tdf, "«·„‰ Ã« : «·√’‰«› Ê√”⁄«—Â«. CurrentQuantity ﬁÌ„… „”«⁄œ…∫ «·„—Ã⁄ ÂÊ „Ã„Ê⁄ InventoryTransactions.", "", ""
End Sub

Private Sub CreateTable_ProductUnits()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "ProductUnits") Then Exit Sub
    AddField tdf, "ProductUnitID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "«·’‰›", ""
    AddField tdf, "UnitID", "LONG", 0, True, "", _
             "", "", "«·ÊÕœ…", ""
    AddField tdf, "UnitFactor", "QTY", 0, True, "", _
             ">0 And <>1", "⁄œœ «·ÊÕœ«  «·’€—Ï ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›— Ê€Ì— 1", "⁄œœ «·ÊÕœ«  «·’€—Ï ›ÌÂ«", ""
    AddField tdf, "Barcode", "TEXT", 50, False, "", _
             "", "", "»«—ﬂÊœ «·ÊÕœ…", ""
    AddField tdf, "SellingPrice", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "”⁄— »Ì⁄ «·ÊÕœ…", "0 = ”⁄— »Ì⁄ «·’‰› ◊ «·⁄œœ"
    AddField tdf, "PurchasePrice", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "”⁄— ‘—«¡ «·ÊÕœ…", "»œÊ‰ ÷—Ì»…∫ 0 = ¬Œ— ”⁄— ‘—«¡ ··’‰› ◊ «·⁄œœ"
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "ProductUnitID", True, True, False
    AddIndex tdf, "UX_ProductID_UnitID", "ProductID,UnitID", False, True, False
    AddIndex tdf, "UX_Barcode", "Barcode", False, True, True
    EndTable tdf, "ÊÕœ«  «·√’‰«›: «·ÊÕœ«  «·√ﬂ»— ··’‰› (docs/72): ﬂ— Ê‰… √Ê ⁄·»… = ⁄œœ „‰ ÊÕœ Â «·’€—Ï (Products.UnitID)° Ê·Â« »«—ﬂÊœÂ« Ê”⁄—Â«. «·„Œ“Ê‰ Ê«· ﬂ·›… »«·ÊÕœ… «·’€—Ï œ«∆„«∫ ”ÿ— «·»Ì⁄ √Ê «·‘—«¡ »√Ì ÊÕœ… ÌÕ›Ÿ ﬂ„Ì Â« Ê”⁄—Â« Ê„⁄«„·Â«.", "", ""
End Sub

Private Sub CreateTable_PriceListItems()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PriceListItems") Then Exit Sub
    AddField tdf, "PriceListItemID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "PriceListID", "LONG", 0, True, "", _
             "", "", "ﬁ«∆„… «·√”⁄«—", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "«·’‰›", ""
    AddField tdf, "UnitID", "LONG", 0, False, "", _
             "", "", "«·ÊÕœ…", "›«—€ = «·ÊÕœ… «·’€—Ï ··’‰›"
    AddField tdf, "UnitPrice", "MONEY", 0, True, "0", _
             ">0", "«·”⁄— ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "«·”⁄— ›Ì «·ﬁ«∆„…", ""
    AddField tdf, "ValidFrom", "DATE", 0, False, "", _
             "", "", "”«—Ì „‰", ""
    AddField tdf, "ValidTo", "DATE", 0, False, "", _
             "", "", "”«—Ì Õ Ï", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "PriceListItemID", True, True, False
    AddIndex tdf, "IX_PriceListID_ProductID", "PriceListID,ProductID", False, False, False
    AddIndex tdf, "IX_ProductID", "ProductID", False, False, False
    EndTable tdf, "√”⁄«— ﬁÊ«∆„ «·√”⁄«—: ”⁄— «·’‰› ›Ì ﬁ«∆„… √”⁄«— (docs/73) ·ÊÕœ… „‰Â (›«—€ = «·ÊÕœ… «·’€—Ï)° ‘«„· «·÷—Ì»… ﬂ”⁄— «·’‰›° ”«—Ì« „‰  «—ÌŒ ≈·Ï  «—ÌŒ (›«—€ = »·« Õœ). »Ì‰ «·√”⁄«— «·”«—Ì… ›Ì ÌÊ„ ÌıƒŒ– «·–Ì »œ√ ¬Œ—«.", "", ""
End Sub

Private Sub CreateTable_Promotions()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Promotions") Then Exit Sub
    AddField tdf, "PromotionID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·⁄—÷", ""
    AddField tdf, "PromoName", "TEXT", 100, True, "", _
             "", "", "«”„ «·⁄—÷", ""
    AddField tdf, "PromoType", "TEXT", 10, True, """PERCENT""", _
             "In (""PERCENT"",""BUY_GET"")", "‰Ê⁄ «·⁄—÷: ‰”»… Œ’„° √Ê «‘ —ˆ Ê«Õ’·", "‰Ê⁄ «·⁄—÷", ""
    AddField tdf, "ProductID", "LONG", 0, False, "", _
             "", "", "«·’‰›", "‰”»… «·Œ’„: ›«—€ „⁄ ›—«€ «· ’‰Ì› = ﬂ· «·√’‰«›∫ «‘ —ˆ Ê«Õ’·: «·’‰› «·–Ì Ìı‘ —Ï"
    AddField tdf, "CategoryID", "LONG", 0, False, "", _
             "", "", "«· ’‰Ì›", "‰”»… «·Œ’„ ›ﬁÿ"
    AddField tdf, "DiscountPercent", "RATE", 0, True, "0", _
             ">=0 And <1", "«·‰”»… ÌÃ» √‰  ﬂÊ‰ »Ì‰ 0% Ê 100%", "‰”»… «·Œ’„", ""
    AddField tdf, "MinQty", "QTY", 0, True, "0", _
             ">=0", "«·ﬂ„Ì… ·«  ﬂÊ‰ ”«·»…", "√ﬁ· ﬂ„Ì… ›Ì «·”ÿ—", "‰”»… «·Œ’„: »«·ÊÕœ… «·’€—Ï∫ 0 = √Ì ﬂ„Ì…"
    AddField tdf, "BuyQty", "QTY", 0, True, "0", _
             ">=0", "«·ﬂ„Ì… ·«  ﬂÊ‰ ”«·»…", "ﬂ„Ì… «·‘—«¡", "»«·ÊÕœ… «·’€—Ï"
    AddField tdf, "GetProductID", "LONG", 0, False, "", _
             "", "", "’‰› «·ÂœÌ…", "›«—€ = «·’‰› ‰›”Â"
    AddField tdf, "GetQty", "QTY", 0, True, "0", _
             ">=0", "«·ﬂ„Ì… ·«  ﬂÊ‰ ”«·»…", "ﬂ„Ì… «·ÂœÌ…", "»«·ÊÕœ… «·’€—Ï"
    AddField tdf, "GetPercent", "RATE", 0, True, "1", _
             ">0 And <=1", "Œ’„ «·ÂœÌ… »Ì‰ 0% Ê100% (100% = „Ã«‰«)", "Œ’„ «·ÂœÌ…", ""
    AddField tdf, "ValidFrom", "DATE", 0, False, "", _
             "", "", "”«—Ì „‰", ""
    AddField tdf, "ValidTo", "DATE", 0, False, "", _
             "", "", "”«—Ì Õ Ï", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "PromotionID", True, True, False
    AddIndex tdf, "UX_PromoName", "PromoName", False, True, False
    EndTable tdf, "«·⁄—Ê÷ Ê«·Œ’Ê„« : ⁄—Ê÷ «·»Ì⁄ (docs/114): PERCENT = ‰”»… Œ’„ ⁄·Ï ’‰› √Ê  ’‰Ì› √Ê ﬂ· «·√’‰«›° BUY_GET = «‘ —ˆ ﬂ„Ì… „‰ ’‰› Ê«Õ’· ⁄·Ï ﬂ„Ì… „‰ ’‰› (√Ê „‰Â) »Œ’„ (100% = „Ã«‰«). Ìıÿ»¯ﬁ ›Ì ‰ﬁÿ… «·»Ì⁄ «·⁄—÷ «·”«—Ì ÌÊ„ «·»Ì⁄° Ê·ﬂ· ”ÿ— ⁄—÷ Ê«Õœ: «·√ﬂ»— Œ’„«. Œ’„ «·⁄—÷ ·« ÌıÕ”» „‰ Õœ Œ’„ «·„” Œœ„.", "", ""
End Sub

Private Sub CreateTable_Coupons()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Coupons") Then Exit Sub
    AddField tdf, "CouponID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·ﬂÊ»Ê‰", ""
    AddField tdf, "CouponCode", "TEXT", 30, True, "", _
             "", "", "ﬂÊœ «·ﬂÊ»Ê‰", ""
    AddField tdf, "CouponName", "TEXT", 100, False, "", _
             "", "", "Ê’› «·ﬂÊ»Ê‰", ""
    AddField tdf, "DiscountPercent", "RATE", 0, True, "0", _
             ">=0 And <1", "«·‰”»… ÌÃ» √‰  ﬂÊ‰ »Ì‰ 0% Ê 100%", "‰”»… «·Œ’„", ""
    AddField tdf, "DiscountAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "„»·€ «·Œ’„", ""
    AddField tdf, "MinInvoice", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "√ﬁ· ﬁÌ„… ··›« Ê—…", ""
    AddField tdf, "MaxUses", "LONG", 0, False, "0", _
             ">=0", "⁄œœ «·„—«  ·« ÌﬂÊ‰ ”«·»«", "⁄œœ „—«  «·«” ⁄„«·", ""
    AddField tdf, "ValidFrom", "DATE", 0, False, "", _
             "", "", "”«—Ì „‰", ""
    AddField tdf, "ValidTo", "DATE", 0, False, "", _
             "", "", "”«—Ì Õ Ï", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "CouponID", True, True, False
    AddIndex tdf, "UX_CouponCode", "CouponCode", False, True, False
    EndTable tdf, "«·ﬂÊ»Ê‰« : ﬂÊ»Ê‰«  «·Œ’„ (docs/114): ﬂÊœ Ìﬂ »Â «·ﬂ«‘Ì— ›ÌıŒ’„ „‰ «·›« Ê—… ‰”»… „‰Â« √Ê „»·€° »⁄œ Œ’Ê„«  «·√”ÿ— Ê«·⁄—Ê÷° »Õœ √œ‰Ï ··›« Ê—… Ê⁄œœ „—«  «” ⁄„«· (0 = »·« Õœ) Ê› —… ”—Ì«‰. Œ’„ «·ﬂÊ»Ê‰ ·« ÌıÕ”» „‰ Õœ Œ’„ «·„” Œœ„.", "", ""
End Sub

Private Sub CreateTable_SalesInvoices()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SalesInvoices") Then Exit Sub
    AddField tdf, "SalesInvoiceID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "InvoiceNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·›« Ê—…", ""
    AddField tdf, "InvoiceDate", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ ÊÊﬁ  «·›« Ê—…", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "1", _
             "", "", "«·⁄„Ì·", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·ﬂ«‘Ì—", ""
    AddField tdf, "PaymentType", "TEXT", 10, True, """CASH""", _
             "In (""CASH"",""CREDIT"")", "CASH = ‰ﬁœÌ° CREDIT = ¬Ã·", "‰Ê⁄ «·»Ì⁄", ""
    AddField tdf, "PaymentMethodID", "LONG", 0, False, "", _
             "", "", "ÿ—Ìﬁ… «·œ›⁄", ""
    AddField tdf, "SubTotal", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„Ã„Ê⁄ ﬁ»· «·Œ’„", "„Ã„Ê⁄ («·ﬂ„Ì… ◊ ”⁄— «·ÊÕœ…) »œÊ‰ ÷—Ì»…"
    AddField tdf, "Discount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·Œ’„", "„Ã„Ê⁄ Œ’Ê„«  «·√”ÿ— (Œ’„ «·›« Ê—… ÌÊ“Û¯⁄ ⁄·Ï «·√”ÿ—)"
    AddField tdf, "TaxableAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·Œ«÷⁄ ··÷—Ì»…", "SubTotal - Discount"
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "÷—Ì»… «·ﬁÌ„… «·„÷«›…", "„Ã„Ê⁄ ÷—Ì»… «·√”ÿ—"
    AddField tdf, "TotalAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·≈Ã„«·Ì ‘«„· «·÷—Ì»…", "TaxableAmount + Tax"
    AddField tdf, "PaidAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„œ›Ê⁄", "«·„»·€ «·„Õ ”» „‰ «·›« Ê—… (·« Ì Ã«Ê“ «·≈Ã„«·Ì)"
    AddField tdf, "RemainingAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„ »ﬁÌ", "Ìı÷«› ≈·Ï —’Ìœ «·⁄„Ì· ›Ì «·»Ì⁄ «·¬Ã·"
    AddField tdf, "AmountTendered", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„»·€ «·„” ·„", "„« ”·¯„Â «·⁄„Ì· ‰ﬁœ«"
    AddField tdf, "ChangeDue", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·»«ﬁÌ ··⁄„Ì·", ""
    AddField tdf, "DueDate", "DATE", 0, False, "", _
             "", "", " «—ÌŒ «·«” Õﬁ«ﬁ", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "InvoiceSubType", "TEXT", 10, True, """SIMPLIFIED""", _
             "In (""SIMPLIFIED"",""STANDARD"")", "SIMPLIFIED = ›« Ê—… „»”ÿ…° STANDARD = ›« Ê—… ÷—Ì»Ì…", "‰Ê⁄ «·›« Ê—… «·÷—Ì»Ì…", "„»”ÿ… ··√›—«œ B2C° ÷—Ì»Ì… ··„‰‘¬  B2B (··⁄„Ì· —ﬁ„ ÷—Ì»Ì)"
    AddField tdf, "InvoiceTypeCode", "TEXT", 3, True, """388""", _
             "In (""388"",""381"",""383"")", "388 ›« Ê—…° 381 ≈‘⁄«— œ«∆‰° 383 ≈‘⁄«— „œÌ‰", "—„“ ‰Ê⁄ «·„” ‰œ", ""
    AddField tdf, "InvoiceUUID", "TEXT", 36, False, "", _
             "", "", "«·„⁄—¯› «·›—Ìœ UUID", ""
    AddField tdf, "ICV", "LONG", 0, False, "", _
             "", "", "⁄œ¯«œ «·›Ê« Ì— ICV", " ”·”· „‘ —ﬂ ·ﬂ· «·„” ‰œ«  «·„—”·… ··ÂÌ∆…"
    AddField tdf, "InvoiceHash", "TEXT", 255, False, "", _
             "", "", "»’„… «·„” ‰œ", ""
    AddField tdf, "PreviousInvoiceHash", "TEXT", 255, False, "", _
             "", "", "»’„… «·„” ‰œ «·”«»ﬁ", ""
    AddField tdf, "QRCodeData", "MEMO", 0, False, "", _
             "", "", "»Ì«‰«  —„“ QR", ""
    AddField tdf, "ZatcaStatus", "TEXT", 20, True, """NOT_SENT""", _
             "In (""NOT_SENT"",""PENDING"",""REPORTED"",""CLEARED"",""WARNING"",""REJECTED"",""SUBMITTED"",""VALID"",""INVALID"",""CANCELLED"")", "Õ«·… €Ì— „⁄—Ê›…", "Õ«·… «·›« Ê—… «·≈·ﬂ —Ê‰Ì…", "«·”⁄ÊœÌ…: REPORTED / CLEARED° „’—: SUBMITTED / VALID / INVALID (docs/45)"
    AddField tdf, "ZatcaSubmittedAt", "DATETIME", 0, False, "", _
             "", "", " «—ÌŒ «·≈—”«· ··ÂÌ∆…", ""
    AddField tdf, "ZatcaResponse", "MEMO", 0, False, "", _
             "", "", "—œ «·ÂÌ∆…", ""
    AddField tdf, "SignedXmlPath", "TEXT", 255, False, "", _
             "", "", "„”«— „·› XML «·„Êﬁ¯⁄", ""
    AddField tdf, "EInvoiceAttempts", "INT", 0, False, "0", _
             "", "", "„Õ«Ê·«  «·≈—”«·", ""
    AddField tdf, "EInvoiceXml", "MEMO", 0, False, "", _
             "", "", "„·› «·›« Ê—… «·≈·ﬂ —Ê‰Ì… «·„Êﬁ¯⁄", ""
    AddField tdf, "EInvoiceError", "TEXT", 255, False, "", _
             "", "", "¬Œ— Œÿ√ ›Ì «·≈—”«·", ""
    AddField tdf, "EtaUUID", "TEXT", 64, False, "", _
             "", "", "„⁄—¯› «·≈Ì’«· «·≈·ﬂ —Ê‰Ì «·„’—Ì", "SHA-256 ··≈Ì’«· (docs/48)"
    AddField tdf, "EtaPreviousUUID", "TEXT", 64, False, "", _
             "", "", "„⁄—¯› «·≈Ì’«· «·”«»ﬁ ··ÃÂ«“", ""
    AddField tdf, "EtaSubmissionId", "TEXT", 50, False, "", _
             "", "", "—ﬁ„ «·≈—”«· ·œÏ «·„’·Õ…", ""
    AddField tdf, "EtaLongId", "TEXT", 100, False, "", _
             "", "", "«·—ﬁ„ «·ÿÊÌ· ··›« Ê—… «·≈·ﬂ —Ê‰Ì… «·„’—Ì…", "·—«»ÿ «·„” ‰œ Ê—„“ QR (docs/49)"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddField tdf, "OrderType", "TEXT", 10, False, "", _
             "Is Null Or In (""DINE_IN"",""TAKEAWAY"",""DELIVERY"")", "‰Ê⁄ «·ÿ·»: œ«Œ·Ì √Ê ”›—Ì √Ê  Ê’Ì·", "‰Ê⁄ «·ÿ·»", ""
    AddField tdf, "TableNo", "TEXT", 10, False, "", _
             "", "", "—ﬁ„ «·ÿ«Ê·…", ""
    AddField tdf, "DeliveryPhone", "TEXT", 20, False, "", _
             "", "", "ÃÊ«· «· Ê’Ì·", ""
    AddField tdf, "DeliveryAddress", "TEXT", 255, False, "", _
             "", "", "⁄‰Ê«‰ «· Ê’Ì·", ""
    AddField tdf, "OrderName", "TEXT", 50, False, "", _
             "", "", "«”„ «·⁄„Ì· ⁄·Ï «·ÿ·»", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "’‰œÊﬁ «·‰ﬁœÌ…", "Ìı„·√ ⁄‰œ «·œ›⁄ «·‰ﬁœÌ: «·„»·€ «·„œ›Ê⁄ ÌœŒ· Â–« «·’‰œÊﬁ"
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "«·»‰ﬂ", "«·„»·€ «·„ÕÊÛ¯· »‰ﬂÌ« ÌıﬁÌÛ¯œ ›Ì Õ”«» Â–« «·»‰ﬂ"
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "„—ﬂ“ «· ﬂ·›…", "„‰ „—ﬂ“ «·ﬂ«‘Ì—° Ê≈·« «·„—ﬂ“ «·«› —«÷Ì"
    AddField tdf, "SalesRepID", "LONG", 0, False, "", _
             "", "", "«·„‰œÊ»", "„‰ „‰œÊ» «·⁄„Ì·° Ê≈·« „‰œÊ» «·„” Œœ„"
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "«·„Œ“‰", ""
    AddField tdf, "ClientRef", "TEXT", 40, False, "", _
             "", "", "—ﬁ„ «·›« Ê—… ›Ì ÃÂ«“ ‰ﬁÿ… «·»Ì⁄", "„‰ ‰ﬁÿ… «·»Ì⁄ ⁄·Ï Windows (docs/83): Ì„‰⁄  ﬂ—«— «·›« Ê—… ≈–« √ı⁄Ìœ ≈—”«·Â« »⁄œ «‰ﬁÿ«⁄ «·« ’«·"
    AddField tdf, "CouponID", "LONG", 0, False, "", _
             "", "", "«·ﬂÊ»Ê‰", "docs/114: «·ﬂÊ»Ê‰ «·–Ì Œı’„ „‰ «·›« Ê—…"
    AddIndex tdf, "PrimaryKey", "SalesInvoiceID", True, True, False
    AddIndex tdf, "UX_InvoiceNumber", "InvoiceNumber", False, True, False
    AddIndex tdf, "IX_InvoiceDate", "InvoiceDate", False, False, False
    AddIndex tdf, "UX_InvoiceUUID", "InvoiceUUID", False, True, True
    AddIndex tdf, "IX_ZatcaStatus", "ZatcaStatus", False, False, False
    AddIndex tdf, "UX_ClientRef", "ClientRef", False, True, True
    EndTable tdf, "›Ê« Ì— «·„»Ì⁄« : —√” ›« Ê—… «·»Ì⁄. ·«  ıÕ–› Ê·«  ı⁄œÛ¯· »⁄œ «·Õ›Ÿ∫ «· ’ÕÌÕ »„— Ã⁄.", "[PaidAmount]<=[TotalAmount] And [RemainingAmount]=[TotalAmount]-[PaidAmount]", "«·„œ›Ê⁄ ·« Ì Ã«Ê“ «·≈Ã„«·Ì° Ê«·„ »ﬁÌ = «·≈Ã„«·Ì - «·„œ›Ê⁄"
End Sub

Private Sub CreateTable_SalesInvoiceDetails()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SalesInvoiceDetails") Then Exit Sub
    AddField tdf, "SalesDetailID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·”ÿ— «·œ«Œ·Ì", ""
    AddField tdf, "SalesInvoiceID", "LONG", 0, True, "", _
             "", "", "«·›« Ê—…", ""
    AddField tdf, "LineNumber", "INT", 0, True, "", _
             "", "", "—ﬁ„ «·”ÿ—", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "«·„‰ Ã", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             ">0", "«·ﬂ„Ì… ÌÃ» √‰  ﬂÊ‰ √ﬂ»— „‰ ’›—", "«·ﬂ„Ì…", ""
    AddField tdf, "UnitPrice", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "”⁄— «·ÊÕœ…", "»œÊ‰ ÷—Ì»…"
    AddField tdf, "Discount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·Œ’„", "ﬁÌ„… «·Œ’„ ⁄·Ï «·”ÿ— »œÊ‰ ÷—Ì»…"
    AddField tdf, "NetAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·’«›Ì ﬁ»· «·÷—Ì»…", "Quantity ◊ UnitPrice - Discount"
    AddField tdf, "VATCategory", "TEXT", 1, True, """S""", _
             "In (""S"",""Z"",""E"")", "S = Œ«÷⁄ 15%° Z = ‰”»… ’›—Ì…° E = „⁄›Ï", "«·›∆… «·÷—Ì»Ì…", ""
    AddField tdf, "VATRate", "RATE", 0, True, "0.15", _
             ">=0 And <1", "«·‰”»… ÌÃ» √‰  ﬂÊ‰ »Ì‰ 0% Ê 100%", "‰”»… «·÷—Ì»…", ""
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·÷—Ì»…", ""
    AddField tdf, "LineTotal", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·≈Ã„«·Ì ‘«„· «·÷—Ì»…", "NetAmount + Tax"
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", " ﬂ·›… «·ÊÕœ…", "AverageCost ·ÕŸ… «·»Ì⁄"
    AddField tdf, "LineNote", "TEXT", 100, False, "", _
             "", "", "„·«ÕŸ… «·”ÿ—", "«·ÕÃ„ Ê«·ŒÌ«—«  («·ﬂ«›ÌÂ)"
    AddField tdf, "UnitID", "LONG", 0, False, "", _
             "", "", "ÊÕœ… «·”ÿ—", "›«—€ = «·ÊÕœ… «·’€—Ï ··’‰› (Products.UnitID)"
    AddField tdf, "UnitFactor", "QTY", 0, True, "1", _
             ">0", "⁄œœ «·ÊÕœ«  «·’€—Ï ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "⁄œœ «·ÊÕœ«  «·’€—Ï ›Ì ÊÕœ… «·”ÿ—", ""
    AddField tdf, "PromotionID", "LONG", 0, False, "", _
             "", "", "«·⁄—÷", "docs/114: «·⁄—÷ «·–Ì Œ’„ „‰ «·”ÿ— (Œ’„ «·”ÿ— Ì‘„·Â)"
    AddIndex tdf, "PrimaryKey", "SalesDetailID", True, True, False
    AddIndex tdf, "UX_SalesInvoiceID_LineNumber", "SalesInvoiceID,LineNumber", False, True, False
    EndTable tdf, " ›«’Ì· ›Ê« Ì— «·„»Ì⁄« : √”ÿ— ›« Ê—… «·»Ì⁄° „⁄ Õ›Ÿ  ﬂ·›… «·’‰› ·ÕŸ… «·»Ì⁄ ·Õ”«» «·—»Õ »œﬁ….", "", ""
End Sub

Private Sub CreateTable_SalesReturns()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SalesReturns") Then Exit Sub
    AddField tdf, "SalesReturnID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "ReturnNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·„— Ã⁄", ""
    AddField tdf, "ReturnDate", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·„— Ã⁄", ""
    AddField tdf, "SalesInvoiceID", "LONG", 0, True, "", _
             "", "", "«·›« Ê—… «·√’·Ì…", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "", _
             "", "", "«·⁄„Ì·", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", ""
    AddField tdf, "Reason", "TEXT", 255, True, "", _
             "", "", "”»» «·≈—Ã«⁄", "≈·“«„Ì ›Ì «·≈‘⁄«— «·œ«∆‰ Õ”» „ ÿ·»«  «·ÂÌ∆…"
    AddField tdf, "RefundType", "TEXT", 10, True, """CASH""", _
             "In (""CASH"",""CREDIT"")", "CASH = —œ ‰ﬁœÌ° CREDIT = Œ’„ „‰ —’Ìœ «·⁄„Ì·", "ÿ—Ìﬁ… —œ «·„»·€", ""
    AddField tdf, "PaymentMethodID", "LONG", 0, False, "", _
             "", "", "ÿ—Ìﬁ… «·—œ", ""
    AddField tdf, "SubTotal", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„Ã„Ê⁄ ﬁ»· «·Œ’„", "„Ã„Ê⁄ («·ﬂ„Ì… ◊ ”⁄— «·ÊÕœ…) »œÊ‰ ÷—Ì»…"
    AddField tdf, "Discount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·Œ’„", "„Ã„Ê⁄ Œ’Ê„«  «·√”ÿ— (Œ’„ «·›« Ê—… ÌÊ“Û¯⁄ ⁄·Ï «·√”ÿ—)"
    AddField tdf, "TaxableAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·Œ«÷⁄ ··÷—Ì»…", "SubTotal - Discount"
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "÷—Ì»… «·ﬁÌ„… «·„÷«›…", "„Ã„Ê⁄ ÷—Ì»… «·√”ÿ—"
    AddField tdf, "TotalAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·≈Ã„«·Ì ‘«„· «·÷—Ì»…", "TaxableAmount + Tax"
    AddField tdf, "RefundedAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„»·€ «·„—œÊœ ‰ﬁœ«", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "InvoiceSubType", "TEXT", 10, True, """SIMPLIFIED""", _
             "In (""SIMPLIFIED"",""STANDARD"")", "SIMPLIFIED = ›« Ê—… „»”ÿ…° STANDARD = ›« Ê—… ÷—Ì»Ì…", "‰Ê⁄ «·›« Ê—… «·÷—Ì»Ì…", "„»”ÿ… ··√›—«œ B2C° ÷—Ì»Ì… ··„‰‘¬  B2B (··⁄„Ì· —ﬁ„ ÷—Ì»Ì)"
    AddField tdf, "InvoiceTypeCode", "TEXT", 3, True, """381""", _
             "In (""388"",""381"",""383"")", "388 ›« Ê—…° 381 ≈‘⁄«— œ«∆‰° 383 ≈‘⁄«— „œÌ‰", "—„“ ‰Ê⁄ «·„” ‰œ", ""
    AddField tdf, "InvoiceUUID", "TEXT", 36, False, "", _
             "", "", "«·„⁄—¯› «·›—Ìœ UUID", ""
    AddField tdf, "ICV", "LONG", 0, False, "", _
             "", "", "⁄œ¯«œ «·›Ê« Ì— ICV", " ”·”· „‘ —ﬂ ·ﬂ· «·„” ‰œ«  «·„—”·… ··ÂÌ∆…"
    AddField tdf, "InvoiceHash", "TEXT", 255, False, "", _
             "", "", "»’„… «·„” ‰œ", ""
    AddField tdf, "PreviousInvoiceHash", "TEXT", 255, False, "", _
             "", "", "»’„… «·„” ‰œ «·”«»ﬁ", ""
    AddField tdf, "QRCodeData", "MEMO", 0, False, "", _
             "", "", "»Ì«‰«  —„“ QR", ""
    AddField tdf, "ZatcaStatus", "TEXT", 20, True, """NOT_SENT""", _
             "In (""NOT_SENT"",""PENDING"",""REPORTED"",""CLEARED"",""WARNING"",""REJECTED"",""SUBMITTED"",""VALID"",""INVALID"",""CANCELLED"")", "Õ«·… €Ì— „⁄—Ê›…", "Õ«·… «·›« Ê—… «·≈·ﬂ —Ê‰Ì…", "«·”⁄ÊœÌ…: REPORTED / CLEARED° „’—: SUBMITTED / VALID / INVALID (docs/45)"
    AddField tdf, "ZatcaSubmittedAt", "DATETIME", 0, False, "", _
             "", "", " «—ÌŒ «·≈—”«· ··ÂÌ∆…", ""
    AddField tdf, "ZatcaResponse", "MEMO", 0, False, "", _
             "", "", "—œ «·ÂÌ∆…", ""
    AddField tdf, "SignedXmlPath", "TEXT", 255, False, "", _
             "", "", "„”«— „·› XML «·„Êﬁ¯⁄", ""
    AddField tdf, "EInvoiceAttempts", "INT", 0, False, "0", _
             "", "", "„Õ«Ê·«  «·≈—”«·", ""
    AddField tdf, "EInvoiceXml", "MEMO", 0, False, "", _
             "", "", "„·› «·›« Ê—… «·≈·ﬂ —Ê‰Ì… «·„Êﬁ¯⁄", ""
    AddField tdf, "EInvoiceError", "TEXT", 255, False, "", _
             "", "", "¬Œ— Œÿ√ ›Ì «·≈—”«·", ""
    AddField tdf, "EtaUUID", "TEXT", 64, False, "", _
             "", "", "„⁄—¯› «·≈Ì’«· «·≈·ﬂ —Ê‰Ì «·„’—Ì", "SHA-256 ··≈Ì’«· (docs/48)"
    AddField tdf, "EtaPreviousUUID", "TEXT", 64, False, "", _
             "", "", "„⁄—¯› «·≈Ì’«· «·”«»ﬁ ··ÃÂ«“", ""
    AddField tdf, "EtaSubmissionId", "TEXT", 50, False, "", _
             "", "", "—ﬁ„ «·≈—”«· ·œÏ «·„’·Õ…", ""
    AddField tdf, "EtaLongId", "TEXT", 100, False, "", _
             "", "", "«·—ﬁ„ «·ÿÊÌ· ··›« Ê—… «·≈·ﬂ —Ê‰Ì… «·„’—Ì…", "·—«»ÿ «·„” ‰œ Ê—„“ QR (docs/49)"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "’‰œÊﬁ «·‰ﬁœÌ…", "«·—œ «·‰ﬁœÌ ÌŒ—Ã „‰ Â–« «·’‰œÊﬁ"
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "«·»‰ﬂ", "«·„»·€ «·„ÕÊÛ¯· »‰ﬂÌ« ÌıﬁÌÛ¯œ ›Ì Õ”«» Â–« «·»‰ﬂ"
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "„—ﬂ“ «· ﬂ·›…", "„—ﬂ“ «·›« Ê—… «·√’·Ì…"
    AddField tdf, "SalesRepID", "LONG", 0, False, "", _
             "", "", "«·„‰œÊ»", "„‰œÊ» «·›« Ê—… «·√’·Ì…"
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "«·„Œ“‰", ""
    AddField tdf, "ClientRef", "TEXT", 40, False, "", _
             "", "", "—ﬁ„ «·„— Ã⁄ ›Ì ÃÂ«“ ‰ﬁÿ… «·»Ì⁄", "„‰ ‰ﬁÿ… «·»Ì⁄ ⁄·Ï Windows (docs/86): Ì„‰⁄  ﬂ—«— «·„— Ã⁄ ≈–« √ı⁄Ìœ ≈—”«·Â »⁄œ «‰ﬁÿ«⁄ «·« ’«·"
    AddIndex tdf, "PrimaryKey", "SalesReturnID", True, True, False
    AddIndex tdf, "UX_ReturnNumber", "ReturnNumber", False, True, False
    AddIndex tdf, "IX_ReturnDate", "ReturnDate", False, False, False
    AddIndex tdf, "UX_InvoiceUUID", "InvoiceUUID", False, True, True
    AddIndex tdf, "UX_ClientRef", "ClientRef", False, True, True
    EndTable tdf, "„— Ã⁄«  «·„»Ì⁄« : ≈‘⁄«— œ«∆‰ „— »ÿ »«·›« Ê—… «·√’·Ì…∫ Ì⁄Ìœ «·ﬂ„Ì… ··„Œ“Ê‰ ÊÌ⁄ﬂ” «·„»·€.", "[RefundedAmount]<=[TotalAmount]", "«·„»·€ «·„—œÊœ ·« Ì Ã«Ê“ ﬁÌ„… «·„— Ã⁄"
End Sub

Private Sub CreateTable_SalesReturnDetails()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SalesReturnDetails") Then Exit Sub
    AddField tdf, "ReturnDetailID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·”ÿ— «·œ«Œ·Ì", ""
    AddField tdf, "SalesReturnID", "LONG", 0, True, "", _
             "", "", "«·„— Ã⁄", ""
    AddField tdf, "SalesDetailID", "LONG", 0, True, "", _
             "", "", "”ÿ— «·›« Ê—… «·√’·Ì", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "«·„‰ Ã", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             ">0", "«·ﬂ„Ì… ÌÃ» √‰  ﬂÊ‰ √ﬂ»— „‰ ’›—", "«·ﬂ„Ì… «·„— Ã⁄…", ""
    AddField tdf, "UnitPrice", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "”⁄— «·ÊÕœ…", ""
    AddField tdf, "Discount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·Œ’„", ""
    AddField tdf, "NetAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·’«›Ì ﬁ»· «·÷—Ì»…", ""
    AddField tdf, "VATCategory", "TEXT", 1, True, """S""", _
             "In (""S"",""Z"",""E"")", "S = Œ«÷⁄ 15%° Z = ‰”»… ’›—Ì…° E = „⁄›Ï", "«·›∆… «·÷—Ì»Ì…", ""
    AddField tdf, "VATRate", "RATE", 0, True, "0.15", _
             ">=0 And <1", "«·‰”»… ÌÃ» √‰  ﬂÊ‰ »Ì‰ 0% Ê 100%", "‰”»… «·÷—Ì»…", ""
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·÷—Ì»…", ""
    AddField tdf, "LineTotal", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·≈Ã„«·Ì ‘«„· «·÷—Ì»…", ""
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", " ﬂ·›… «·ÊÕœ…", "‰›”  ﬂ·›… ”ÿ— «·»Ì⁄ «·√’·Ì"
    AddField tdf, "ReturnToStock", "BOOL", 0, False, "True", _
             "", "", "Ì⁄«œ ··„Œ“Ê‰", ""
    AddField tdf, "UnitID", "LONG", 0, False, "", _
             "", "", "ÊÕœ… «·”ÿ—", "›«—€ = «·ÊÕœ… «·’€—Ï ··’‰› (Products.UnitID)"
    AddField tdf, "UnitFactor", "QTY", 0, True, "1", _
             ">0", "⁄œœ «·ÊÕœ«  «·’€—Ï ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "⁄œœ «·ÊÕœ«  «·’€—Ï ›Ì ÊÕœ… «·”ÿ—", ""
    AddIndex tdf, "PrimaryKey", "ReturnDetailID", True, True, False
    EndTable tdf, " ›«’Ì· „— Ã⁄«  «·„»Ì⁄« : «·√”ÿ— «·„— Ã⁄…° ﬂ· ”ÿ— Ì‘Ì— ≈·Ï ”ÿ— «·›« Ê—… «·√’·Ì ·„‰⁄ ≈—Ã«⁄ √ﬂÀ— „„« »Ì⁄.", "", ""
End Sub

Private Sub CreateTable_PurchaseInvoices()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PurchaseInvoices") Then Exit Sub
    AddField tdf, "PurchaseInvoiceID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "InvoiceNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·›« Ê—… «·œ«Œ·Ì", ""
    AddField tdf, "SupplierInvoiceNo", "TEXT", 30, False, "", _
             "", "", "—ﬁ„ ›« Ê—… «·„Ê—œ", ""
    AddField tdf, "InvoiceDate", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·›« Ê—…", ""
    AddField tdf, "SupplierID", "LONG", 0, True, "", _
             "", "", "«·„Ê—œ", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", ""
    AddField tdf, "PaymentType", "TEXT", 10, True, """CASH""", _
             "In (""CASH"",""CREDIT"")", "CASH = ‰ﬁœÌ° CREDIT = ¬Ã·", "‰Ê⁄ «·‘—«¡", ""
    AddField tdf, "PaymentMethodID", "LONG", 0, False, "", _
             "", "", "ÿ—Ìﬁ… «·œ›⁄", ""
    AddField tdf, "SubTotal", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„Ã„Ê⁄ ﬁ»· «·Œ’„", "„Ã„Ê⁄ («·ﬂ„Ì… ◊ ”⁄— «·ÊÕœ…) »œÊ‰ ÷—Ì»…"
    AddField tdf, "Discount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·Œ’„", "„Ã„Ê⁄ Œ’Ê„«  «·√”ÿ— (Œ’„ «·›« Ê—… ÌÊ“Û¯⁄ ⁄·Ï «·√”ÿ—)"
    AddField tdf, "TaxableAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·Œ«÷⁄ ··÷—Ì»…", "SubTotal - Discount"
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "÷—Ì»… «·ﬁÌ„… «·„÷«›…", "„Ã„Ê⁄ ÷—Ì»… «·√”ÿ—"
    AddField tdf, "TotalAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·≈Ã„«·Ì ‘«„· «·÷—Ì»…", "TaxableAmount + Tax"
    AddField tdf, "PaidAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„œ›Ê⁄", ""
    AddField tdf, "RemainingAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„ »ﬁÌ", "Ìı÷«› ≈·Ï —’Ìœ «·„Ê—œ"
    AddField tdf, "DueDate", "DATE", 0, False, "", _
             "", "", " «—ÌŒ «·«” Õﬁ«ﬁ", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "’‰œÊﬁ «·‰ﬁœÌ…", "«·„œ›Ê⁄ ‰ﬁœ« ÌŒ—Ã „‰ Â–« «·’‰œÊﬁ"
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "«·»‰ﬂ", "«·„»·€ «·„ÕÊÛ¯· »‰ﬂÌ« ÌıﬁÌÛ¯œ ›Ì Õ”«» Â–« «·»‰ﬂ"
    AddField tdf, "CurrencyCode", "TEXT", 3, False, """SAR""", _
             "", "", "«·⁄„·…", "›«—€ = ⁄„·… «·»—‰«„Ã (Settings.CurrencyCode)"
    AddField tdf, "ExchangeRate", "RATE", 0, True, "1", _
             ">0", "«·„⁄«„· ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "„⁄«„· «· ÕÊÌ·", "ﬁÌ„… ÊÕœ… Ê«Õœ… „‰ «·⁄„·… »⁄„·… «·»—‰«„Ã"
    AddField tdf, "ForeignAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„»·€ »«·⁄„·…", "«·≈Ã„«·Ì »⁄„·… «·„” ‰œ (0 ··„” ‰œ«  «·ﬁœÌ„…)"
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "«·„Œ“‰", ""
    AddIndex tdf, "PrimaryKey", "PurchaseInvoiceID", True, True, False
    AddIndex tdf, "UX_InvoiceNumber", "InvoiceNumber", False, True, False
    AddIndex tdf, "IX_InvoiceDate", "InvoiceDate", False, False, False
    AddIndex tdf, "IX_SupplierInvoiceNo", "SupplierInvoiceNo", False, False, False
    EndTable tdf, "›Ê« Ì— «·„‘ —Ì« : —√” ›« Ê—… «·‘—«¡ „‰ «·„Ê—œ.", "[PaidAmount]<=[TotalAmount] And [RemainingAmount]=[TotalAmount]-[PaidAmount]", "«·„œ›Ê⁄ ·« Ì Ã«Ê“ «·≈Ã„«·Ì° Ê«·„ »ﬁÌ = «·≈Ã„«·Ì - «·„œ›Ê⁄"
End Sub

Private Sub CreateTable_PurchaseInvoiceDetails()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PurchaseInvoiceDetails") Then Exit Sub
    AddField tdf, "PurchaseDetailID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·”ÿ— «·œ«Œ·Ì", ""
    AddField tdf, "PurchaseInvoiceID", "LONG", 0, True, "", _
             "", "", "«·›« Ê—…", ""
    AddField tdf, "LineNumber", "INT", 0, True, "", _
             "", "", "—ﬁ„ «·”ÿ—", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "«·„‰ Ã", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             ">0", "«·ﬂ„Ì… ÌÃ» √‰  ﬂÊ‰ √ﬂ»— „‰ ’›—", "«·ﬂ„Ì…", ""
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", " ﬂ·›… «·ÊÕœ…", "»œÊ‰ ÷—Ì»…"
    AddField tdf, "Discount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·Œ’„", ""
    AddField tdf, "NetAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·’«›Ì ﬁ»· «·÷—Ì»…", ""
    AddField tdf, "VATRate", "RATE", 0, True, "0.15", _
             ">=0 And <1", "«·‰”»… ÌÃ» √‰  ﬂÊ‰ »Ì‰ 0% Ê 100%", "‰”»… «·÷—Ì»…", ""
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "÷—Ì»… «·„œŒ·« ", ""
    AddField tdf, "LineTotal", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·≈Ã„«·Ì ‘«„· «·÷—Ì»…", ""
    AddField tdf, "UnitID", "LONG", 0, False, "", _
             "", "", "ÊÕœ… «·”ÿ—", "›«—€ = «·ÊÕœ… «·’€—Ï ··’‰› (Products.UnitID)"
    AddField tdf, "UnitFactor", "QTY", 0, True, "1", _
             ">0", "⁄œœ «·ÊÕœ«  «·’€—Ï ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "⁄œœ «·ÊÕœ«  «·’€—Ï ›Ì ÊÕœ… «·”ÿ—", ""
    AddIndex tdf, "PrimaryKey", "PurchaseDetailID", True, True, False
    AddIndex tdf, "UX_PurchaseInvoiceID_LineNumber", "PurchaseInvoiceID,LineNumber", False, True, False
    EndTable tdf, " ›«’Ì· ›Ê« Ì— «·„‘ —Ì« : √”ÿ— ›« Ê—… «·‘—«¡.", "", ""
End Sub

Private Sub CreateTable_PurchaseReturns()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PurchaseReturns") Then Exit Sub
    AddField tdf, "PurchaseReturnID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "ReturnNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·„— Ã⁄", ""
    AddField tdf, "ReturnDate", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·„— Ã⁄", ""
    AddField tdf, "PurchaseInvoiceID", "LONG", 0, True, "", _
             "", "", "›« Ê—… «·‘—«¡ «·√’·Ì…", ""
    AddField tdf, "SupplierID", "LONG", 0, True, "", _
             "", "", "«·„Ê—œ", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", ""
    AddField tdf, "Reason", "TEXT", 255, True, "", _
             "", "", "”»» «·≈—Ã«⁄", ""
    AddField tdf, "RefundType", "TEXT", 10, True, """CREDIT""", _
             "In (""CASH"",""CREDIT"")", "CASH = «” —œ«œ ‰ﬁœÌ° CREDIT = Œ’„ „‰ —’Ìœ «·„Ê—œ", "ÿ—Ìﬁ… «·«” —œ«œ", ""
    AddField tdf, "PaymentMethodID", "LONG", 0, False, "", _
             "", "", "ÿ—Ìﬁ… «·«” —œ«œ", ""
    AddField tdf, "SubTotal", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„Ã„Ê⁄ ﬁ»· «·Œ’„", "„Ã„Ê⁄ («·ﬂ„Ì… ◊ ”⁄— «·ÊÕœ…) »œÊ‰ ÷—Ì»…"
    AddField tdf, "Discount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·Œ’„", "„Ã„Ê⁄ Œ’Ê„«  «·√”ÿ— (Œ’„ «·›« Ê—… ÌÊ“Û¯⁄ ⁄·Ï «·√”ÿ—)"
    AddField tdf, "TaxableAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·Œ«÷⁄ ··÷—Ì»…", "SubTotal - Discount"
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "÷—Ì»… «·ﬁÌ„… «·„÷«›…", "„Ã„Ê⁄ ÷—Ì»… «·√”ÿ—"
    AddField tdf, "TotalAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·≈Ã„«·Ì ‘«„· «·÷—Ì»…", "TaxableAmount + Tax"
    AddField tdf, "RefundedAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„»·€ «·„” —œ ‰ﬁœ«", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "’‰œÊﬁ «·‰ﬁœÌ…", "«·«” —œ«œ «·‰ﬁœÌ ÌœŒ· Â–« «·’‰œÊﬁ"
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "«·»‰ﬂ", "«·„»·€ «·„ÕÊÛ¯· »‰ﬂÌ« ÌıﬁÌÛ¯œ ›Ì Õ”«» Â–« «·»‰ﬂ"
    AddField tdf, "CurrencyCode", "TEXT", 3, False, """SAR""", _
             "", "", "«·⁄„·…", "›«—€ = ⁄„·… «·»—‰«„Ã (Settings.CurrencyCode)"
    AddField tdf, "ExchangeRate", "RATE", 0, True, "1", _
             ">0", "«·„⁄«„· ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "„⁄«„· «· ÕÊÌ·", "ﬁÌ„… ÊÕœ… Ê«Õœ… „‰ «·⁄„·… »⁄„·… «·»—‰«„Ã"
    AddField tdf, "ForeignAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„»·€ »«·⁄„·…", "«·≈Ã„«·Ì »⁄„·… «·„” ‰œ (0 ··„” ‰œ«  «·ﬁœÌ„…)"
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "«·„Œ“‰", ""
    AddIndex tdf, "PrimaryKey", "PurchaseReturnID", True, True, False
    AddIndex tdf, "UX_ReturnNumber", "ReturnNumber", False, True, False
    AddIndex tdf, "IX_ReturnDate", "ReturnDate", False, False, False
    EndTable tdf, "„— Ã⁄«  «·„‘ —Ì« : ≈—Ã«⁄ »÷«⁄… ··„Ê—œ „— »ÿ »›« Ê—… «·‘—«¡ «·√’·Ì….", "[RefundedAmount]<=[TotalAmount]", "«·„»·€ «·„” —œ ·« Ì Ã«Ê“ ﬁÌ„… «·„— Ã⁄"
End Sub

Private Sub CreateTable_PurchaseReturnDetails()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PurchaseReturnDetails") Then Exit Sub
    AddField tdf, "PurchaseReturnDetailID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·”ÿ— «·œ«Œ·Ì", ""
    AddField tdf, "PurchaseReturnID", "LONG", 0, True, "", _
             "", "", "«·„— Ã⁄", ""
    AddField tdf, "PurchaseDetailID", "LONG", 0, True, "", _
             "", "", "”ÿ— «·›« Ê—… «·√’·Ì", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "«·„‰ Ã", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             ">0", "«·ﬂ„Ì… ÌÃ» √‰  ﬂÊ‰ √ﬂ»— „‰ ’›—", "«·ﬂ„Ì… «·„— Ã⁄…", ""
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", " ﬂ·›… «·ÊÕœ…", ""
    AddField tdf, "Discount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·Œ’„", ""
    AddField tdf, "NetAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·’«›Ì ﬁ»· «·÷—Ì»…", ""
    AddField tdf, "VATRate", "RATE", 0, True, "0.15", _
             ">=0 And <1", "«·‰”»… ÌÃ» √‰  ﬂÊ‰ »Ì‰ 0% Ê 100%", "‰”»… «·÷—Ì»…", ""
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·÷—Ì»…", ""
    AddField tdf, "LineTotal", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·≈Ã„«·Ì ‘«„· «·÷—Ì»…", ""
    AddField tdf, "UnitID", "LONG", 0, False, "", _
             "", "", "ÊÕœ… «·”ÿ—", "›«—€ = «·ÊÕœ… «·’€—Ï ··’‰› (Products.UnitID)"
    AddField tdf, "UnitFactor", "QTY", 0, True, "1", _
             ">0", "⁄œœ «·ÊÕœ«  «·’€—Ï ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "⁄œœ «·ÊÕœ«  «·’€—Ï ›Ì ÊÕœ… «·”ÿ—", ""
    AddIndex tdf, "PrimaryKey", "PurchaseReturnDetailID", True, True, False
    EndTable tdf, " ›«’Ì· „— Ã⁄«  «·„‘ —Ì« : «·√”ÿ— «·„— Ã⁄… ··„Ê—œ.", "", ""
End Sub

Private Sub CreateTable_CustomerPayments()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "CustomerPayments") Then Exit Sub
    AddField tdf, "PaymentID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "PaymentNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·”‰œ", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "", _
             "", "", "«·⁄„Ì·", ""
    AddField tdf, "PaymentDate", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·œ›⁄…", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "«·„»·€ ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "«·„»·€", ""
    AddField tdf, "PaymentMethodID", "LONG", 0, True, "1", _
             "", "", "ÿ—Ìﬁ… «·œ›⁄", ""
    AddField tdf, "SalesInvoiceID", "LONG", 0, False, "", _
             "", "", "⁄‰ ›« Ê—… («Œ Ì«—Ì)", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "’‰œÊﬁ «·‰ﬁœÌ…", "«·„»·€ «·‰ﬁœÌ ÌœŒ· Â–« «·’‰œÊﬁ"
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "«·»‰ﬂ", "«·„»·€ «·„ÕÊÛ¯· »‰ﬂÌ« ÌıﬁÌÛ¯œ ›Ì Õ”«» Â–« «·»‰ﬂ"
    AddField tdf, "CurrencyCode", "TEXT", 3, False, """SAR""", _
             "", "", "«·⁄„·…", "›«—€ = ⁄„·… «·»—‰«„Ã (Settings.CurrencyCode)"
    AddField tdf, "ExchangeRate", "RATE", 0, True, "1", _
             ">0", "«·„⁄«„· ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "„⁄«„· «· ÕÊÌ·", "ﬁÌ„… ÊÕœ… Ê«Õœ… „‰ «·⁄„·… »⁄„·… «·»—‰«„Ã"
    AddField tdf, "ForeignAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„»·€ »«·⁄„·…", "«·≈Ã„«·Ì »⁄„·… «·„” ‰œ (0 ··„” ‰œ«  «·ﬁœÌ„…)"
    AddField tdf, "SalesRepID", "LONG", 0, False, "", _
             "", "", "«·„‰œÊ»", "«·„Õ’ˆ¯·: „‰œÊ» «·⁄„Ì·° Ê≈·« „‰œÊ» «·„” Œœ„"
    AddField tdf, "ClientRef", "TEXT", 40, False, "", _
             "", "", "—ﬁ„ «·”‰œ ›Ì ÃÂ«“ ‰ﬁÿ… «·»Ì⁄", "„‰ ‰ﬁÿ… «·»Ì⁄ ⁄·Ï Windows (docs/86): Ì„‰⁄  ﬂ—«— «·”‰œ ≈–« √ı⁄Ìœ ≈—”«·Â »⁄œ «‰ﬁÿ«⁄ «·« ’«·"
    AddIndex tdf, "PrimaryKey", "PaymentID", True, True, False
    AddIndex tdf, "UX_PaymentNumber", "PaymentNumber", False, True, False
    AddIndex tdf, "IX_PaymentDate", "PaymentDate", False, False, False
    AddIndex tdf, "UX_ClientRef", "ClientRef", False, True, True
    EndTable tdf, "œ›⁄«  «·⁄„·«¡ (”‰œ«  «·ﬁ»÷): «·„»«·€ «·„” ·„… „‰ «·⁄„·«¡ ·”œ«œ √—’œ Â„ «·¬Ã·….", "", ""
End Sub

Private Sub CreateTable_SupplierPayments()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SupplierPayments") Then Exit Sub
    AddField tdf, "PaymentID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "PaymentNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·”‰œ", ""
    AddField tdf, "SupplierID", "LONG", 0, True, "", _
             "", "", "«·„Ê—œ", ""
    AddField tdf, "PaymentDate", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·œ›⁄…", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "«·„»·€ ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "«·„»·€", ""
    AddField tdf, "PaymentMethodID", "LONG", 0, True, "1", _
             "", "", "ÿ—Ìﬁ… «·œ›⁄", ""
    AddField tdf, "PurchaseInvoiceID", "LONG", 0, False, "", _
             "", "", "⁄‰ ›« Ê—… («Œ Ì«—Ì)", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "’‰œÊﬁ «·‰ﬁœÌ…", "«·„»·€ «·‰ﬁœÌ ÌŒ—Ã „‰ Â–« «·’‰œÊﬁ"
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "«·»‰ﬂ", "«·„»·€ «·„ÕÊÛ¯· »‰ﬂÌ« ÌıﬁÌÛ¯œ ›Ì Õ”«» Â–« «·»‰ﬂ"
    AddField tdf, "CurrencyCode", "TEXT", 3, False, """SAR""", _
             "", "", "«·⁄„·…", "›«—€ = ⁄„·… «·»—‰«„Ã (Settings.CurrencyCode)"
    AddField tdf, "ExchangeRate", "RATE", 0, True, "1", _
             ">0", "«·„⁄«„· ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "„⁄«„· «· ÕÊÌ·", "ﬁÌ„… ÊÕœ… Ê«Õœ… „‰ «·⁄„·… »⁄„·… «·»—‰«„Ã"
    AddField tdf, "ForeignAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„»·€ »«·⁄„·…", "«·≈Ã„«·Ì »⁄„·… «·„” ‰œ (0 ··„” ‰œ«  «·ﬁœÌ„…)"
    AddIndex tdf, "PrimaryKey", "PaymentID", True, True, False
    AddIndex tdf, "UX_PaymentNumber", "PaymentNumber", False, True, False
    AddIndex tdf, "IX_PaymentDate", "PaymentDate", False, False, False
    EndTable tdf, "œ›⁄«  «·„Ê—œÌ‰ (”‰œ«  «·’—›): «·„»«·€ «·„œ›Ê⁄… ··„Ê—œÌ‰ ·”œ«œ √—’œ Â„.", "", ""
End Sub

Private Sub CreateTable_Banks()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Banks") Then Exit Sub
    AddField tdf, "BankID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·»‰ﬂ", ""
    AddField tdf, "BankName", "TEXT", 100, True, "", _
             "", "", "«”„ «·»‰ﬂ / «·Õ”«»", ""
    AddField tdf, "BankNameEn", "TEXT", 100, False, "", _
             "", "", "«·«”„ »«·≈‰Ã·Ì“Ì…", "ÌŸÂ— ›Ì «·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…"
    AddField tdf, "AccountNo", "TEXT", 30, False, "", _
             "", "", "—ﬁ„ «·Õ”«»", ""
    AddField tdf, "IBAN", "TEXT", 34, False, "", _
             "", "", "«·¬Ì»«‰", ""
    AddField tdf, "OpeningBalance", "MONEY", 0, True, "0", _
             "", "", "«·—’Ìœ «·«›  «ÕÌ", "—’Ìœ «·Õ”«» ›Ì «·»‰ﬂ ⁄‰œ »œ¡ «” Œœ«„ «·»—‰«„Ã"
    AddField tdf, "OpeningDate", "DATE", 0, True, "Date()", _
             "", "", " «—ÌŒ «·—’Ìœ «·«›  «ÕÌ", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "BankID", True, True, False
    AddIndex tdf, "UX_BankName", "BankName", False, True, False
    EndTable tdf, "«·»‰Êﬂ: ﬂ· Õ”«» »‰ﬂÌ ··„Õ·. Õ”«»Â ›Ì «·œ·Ì· 120000 + —ﬁ„Â  Õ  ´«·Õ”«»«  «·»‰ﬂÌ…ª (1210).", "", ""
End Sub

Private Sub CreateTable_BankTransactions()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "BankTransactions") Then Exit Sub
    AddField tdf, "BankTxID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "TxNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·Õ—ﬂ…", ""
    AddField tdf, "TxDate", "DATE", 0, True, "Date()", _
             "", "", "«· «—ÌŒ", ""
    AddField tdf, "TxType", "TEXT", 12, True, "", _
             "In (""DEPOSIT"",""WITHDRAW"",""SETTLEMENT"",""TRANSFER"",""OTHER_IN"",""OTHER_OUT"")", "≈Ìœ«⁄° ”Õ»°  ”ÊÌ… „œÏ°  ÕÊÌ·° Ê«—œ ¬Œ—° ’«œ— ¬Œ—", "«·‰Ê⁄", ""
    AddField tdf, "BankID", "LONG", 0, True, "", _
             "", "", "«·»‰ﬂ", ""
    AddField tdf, "ToBankID", "LONG", 0, False, "", _
             "", "", "≈·Ï »‰ﬂ", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "«·’‰œÊﬁ", ""
    AddField tdf, "CounterAccount", "LONG", 0, False, "", _
             "", "", "«·Õ”«» «·„ﬁ«»·", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "«·„»·€ ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "«·„»·€", "›Ì  ”ÊÌ… „œÏ: ≈Ã„«·Ì «· Õ’Ì·«  ﬁ»· «·⁄„Ê·…"
    AddField tdf, "FeeAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·⁄„Ê·…", " ”ÊÌ… „œÏ: ⁄„Ê·… «·»‰ﬂ »œÊ‰ ÷—Ì»…"
    AddField tdf, "FeeVAT", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "÷—Ì»… «·⁄„Ê·…", "÷—Ì»… „œŒ·«  ⁄·Ï «·⁄„Ê·…"
    AddField tdf, "Reference", "TEXT", 40, False, "", _
             "", "", "„—Ã⁄ «·»‰ﬂ", ""
    AddField tdf, "Description", "TEXT", 255, False, "", _
             "", "", "«·»Ì«‰", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "BankTxID", True, True, False
    AddIndex tdf, "UX_TxNumber", "TxNumber", False, True, False
    AddIndex tdf, "IX_TxDate", "TxDate", False, False, False
    EndTable tdf, "«·Õ—ﬂ«  «·»‰ﬂÌ…: ≈Ìœ«⁄ ‰ﬁœÌ… „‰ ’‰œÊﬁ° ”Õ» ≈·Ï ’‰œÊﬁ°  ”ÊÌ…  Õ’Ì·«  „œÏ (»⁄„Ê· Â«)°  ÕÊÌ· »Ì‰ »‰ﬂÌ‰° ÊÕ—ﬂ«  √Œ—Ï (⁄„Ê·« ° ›Ê«∆œ° ﬁ—Ê÷...) »Õ”«» „ﬁ«»·.", "[FeeAmount]+[FeeVAT]<[Amount] Or [TxType]<>""SETTLEMENT""", "«·⁄„Ê·… Ê÷—Ì» Â« √ﬁ· „‰ „»·€ «· ”ÊÌ…"
End Sub

Private Sub CreateTable_Cheques()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Cheques") Then Exit Sub
    AddField tdf, "ChequeID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "ChequeRef", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·ﬁÌœ «·œ«Œ·Ì", ""
    AddField tdf, "Direction", "TEXT", 3, True, "", _
             "In (""IN"",""OUT"")", "IN = Ê«—œ° OUT = ’«œ—", "«·« Ã«Â", ""
    AddField tdf, "CustomerID", "LONG", 0, False, "", _
             "", "", "«·⁄„Ì· («·Ê«—œ)", ""
    AddField tdf, "SupplierID", "LONG", 0, False, "", _
             "", "", "«·„Ê—œ («·’«œ—)", ""
    AddField tdf, "ChequeNo", "TEXT", 30, True, "", _
             "", "", "—ﬁ„ «·‘Ìﬂ", ""
    AddField tdf, "DrawerBank", "TEXT", 100, False, "", _
             "", "", "»‰ﬂ «·”«Õ» («·Ê«—œ)", ""
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "»‰ﬂ‰«", "«·Ê«—œ: «·»‰ﬂ «·–Ì Õı’ˆ¯· ›ÌÂ∫ «·’«œ—: «·»‰ﬂ «·„”ÕÊ» ⁄·ÌÂ"
    AddField tdf, "IssueDate", "DATE", 0, True, "Date()", _
             "", "", " «—ÌŒ «·«” ·«„ / «·≈’œ«—", ""
    AddField tdf, "DueDate", "DATE", 0, True, "Date()", _
             "", "", " «—ÌŒ «·«” Õﬁ«ﬁ", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "«·„»·€ ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "«·„»·€", ""
    AddField tdf, "Status", "TEXT", 10, True, """PENDING""", _
             "In (""PENDING"",""COLLECTED"",""BOUNCED"")", "PENDING =  Õ  «· Õ’Ì·° COLLECTED = „Õ’Û¯· / „’—Ê›° BOUNCED = „— œ", "«·Õ«·…", ""
    AddField tdf, "StatusDate", "DATE", 0, False, "", _
             "", "", " «—ÌŒ «· Õ’Ì· / «·«— œ«œ", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "ChequeID", True, True, False
    AddIndex tdf, "UX_ChequeRef", "ChequeRef", False, True, False
    AddIndex tdf, "IX_DueDate", "DueDate", False, False, False
    AddIndex tdf, "IX_ChequeNo", "ChequeNo", False, False, False
    EndTable tdf, "«·‘Ìﬂ«  «·Ê«—œ… Ê«·’«œ—…: ‘Ìﬂ Ê«—œ „‰ ⁄„Ì· (Ì”œœ —’ÌœÂ ÊÌ»ﬁÏ ›Ì ´‘Ìﬂ«   Õ  «· Õ’Ì·ª Õ Ï ÌıÕ’Û¯· ›Ì «·»‰ﬂ √Ê Ì— œ) √Ê ’«œ— ·„Ê—œ (Ì”œœ —’ÌœÂ ÊÌ»ﬁÏ ›Ì ´√Ê—«ﬁ «·œ›⁄ª Õ Ï Ì’—›Â «·»‰ﬂ √Ê Ì— œ).", "([Direction]=""IN"" And [CustomerID] Is Not Null And [SupplierID] Is Null) Or ([Direction]=""OUT"" And [SupplierID] Is Not Null And [CustomerID] Is Null)", "«·‘Ìﬂ «·Ê«—œ ·⁄„Ì·° Ê«·’«œ— ·„Ê—œ"
End Sub

Private Sub CreateTable_FixedAssets()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "FixedAssets") Then Exit Sub
    AddField tdf, "AssetID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "AssetCode", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·√’·", ""
    AddField tdf, "AssetName", "TEXT", 150, True, "", _
             "", "", "«”„ «·√’·", ""
    AddField tdf, "AssetAccount", "LONG", 0, True, "", _
             "", "", "Õ”«» «·√’·", "Õ”«» ›—⁄Ì „‰ «·√’Ê· €Ì— «·„ œ«Ê·… (12)° „À· «·√À«À √Ê «·√ÃÂ“…"
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "„—ﬂ“ «· ﬂ·›…", "Ì–Â» ≈·ÌÂ ≈Â·«ﬂ «·√’· Ê—»Õ √Ê Œ”«—… »Ì⁄Â"
    AddField tdf, "PurchaseDate", "DATE", 0, True, "Date()", _
             "", "", " «—ÌŒ «·‘—«¡", ""
    AddField tdf, "Cost", "MONEY", 0, True, "0", _
             ">0", "«· ﬂ·›… √ﬂ»— „‰ ’›—", "«· ﬂ·›… »œÊ‰ «·÷—Ì»…", ""
    AddField tdf, "InputVAT", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "÷—Ì»… «·„œŒ·« ", ""
    AddField tdf, "SalvageValue", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·ﬁÌ„… «·„ »ﬁÌ… ›Ì ¬Œ— «·⁄„—", ""
    AddField tdf, "UsefulLifeMonths", "INT", 0, True, "", _
             ">0", "«·⁄„— «·≈‰ «ÃÌ ‘Â— ⁄·Ï «·√ﬁ·", "«·⁄„— «·≈‰ «ÃÌ (‘Â—)", ""
    AddField tdf, "DepStartDate", "DATE", 0, True, "Date()", _
             "", "", "»œ«Ì… «·≈Â·«ﬂ (ÌıÂ·ﬂ „‰ ‘Â— Â–« «· «—ÌŒ)", ""
    AddField tdf, "DepMethod", "TEXT", 2, True, """SL""", _
             "In (""SL"",""DB"")", "SL = «·ﬁ”ÿ «·À«» ° DB = «·ﬁ”ÿ «·„ ‰«ﬁ’", "ÿ—Ìﬁ… «·≈Â·«ﬂ", ""
    AddField tdf, "DepRate", "RATE", 0, True, "0", _
             ">=0 And <=1", "«·‰”»… ÌÃ» √‰  ﬂÊ‰ »Ì‰ 0% Ê 100%", "‰”»… «·ﬁ”ÿ «·„ ‰«ﬁ’ «·”‰ÊÌ… (0 = ÷⁄› ‰”»… «·ﬁ”ÿ «·À«» )", ""
    AddField tdf, "SourceType", "TEXT", 10, True, """BANK""", _
             "In (""OPENING"",""BANK"",""CASHBOX"",""ACCOUNT"")", "—’Ìœ «›  «ÕÌ° »‰ﬂ° ’‰œÊﬁ° √Ê Õ”«» ¬Œ—", "„’œ— «·‘—«¡", ""
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "«·»‰ﬂ", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "«·’‰œÊﬁ", ""
    AddField tdf, "CounterAccount", "LONG", 0, False, "", _
             "", "", "«·Õ”«» «·œ«∆‰ (Õ”«» ¬Œ—)", ""
    AddField tdf, "OpeningAccumDep", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "≈Â·«ﬂ ”«»ﬁ (··√’Ê· «·„ÊÃÊœ… ﬁ»· «·»—‰«„Ã)", ""
    AddField tdf, "Status", "TEXT", 10, True, """ACTIVE""", _
             "In (""ACTIVE"",""DISPOSED"")", "ACTIVE = ﬁ«∆„° DISPOSED = „” »⁄œ", "«·Õ«·…", ""
    AddField tdf, "DisposalDate", "DATE", 0, False, "", _
             "", "", " «—ÌŒ «·»Ì⁄ / «·«” »⁄«œ", ""
    AddField tdf, "DisposalProceeds", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "À„‰ «·»Ì⁄", ""
    AddField tdf, "DisposalTo", "TEXT", 10, False, "", _
             "Is Null Or In (""NONE"",""BANK"",""CASHBOX"")", "»œÊ‰ À„‰° »‰ﬂ° ’‰œÊﬁ", "«” ·«„ «·À„‰", ""
    AddField tdf, "DisposalBankID", "LONG", 0, False, "", _
             "", "", "»‰ﬂ «” ·«„ «·À„‰", ""
    AddField tdf, "DisposalCashBoxID", "LONG", 0, False, "", _
             "", "", "’‰œÊﬁ «” ·«„ «·À„‰", ""
    AddField tdf, "DisposalAccumDep", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "„Ã„⁄ «·≈Â·«ﬂ ÌÊ„ «·«” »⁄«œ", ""
    AddField tdf, "DisposalVAT", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "÷—Ì»… «·„Œ—Ã«  ⁄·Ï À„‰ «·»Ì⁄", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "AssetID", True, True, False
    AddIndex tdf, "UX_AssetCode", "AssetCode", False, True, False
    AddIndex tdf, "IX_AssetAccount", "AssetAccount", False, False, False
    EndTable tdf, "«·√’Ê· «·À«» …: ”Ã· «·√’Ê·: «· ﬂ·›… ÊÕ”«» «·√’·° Ê«·⁄„— «·≈‰ «ÃÌ »«·√‘Â—° Ê«·ﬁÌ„… «·„ »ﬁÌ…° Ê„’œ— «·‘—«¡. ÌıÂ·ﬂ ‘Â—Ì« »«·ﬁ”ÿ «·À«»  √Ê «·„ ‰«ﬁ’° ÊÌı⁄«œ  ﬁÌÌ„Â° ÊÌı‰ﬁ· »Ì‰ „—«ﬂ“ «· ﬂ·›…° ÊÌı” »⁄œ ⁄‰œ »Ì⁄Â √Ê  ·›Â.", "[SalvageValue]+[OpeningAccumDep]<=[Cost]", "«·ﬁÌ„… «·„ »ﬁÌ… Ê«·≈Â·«ﬂ «·”«»ﬁ ·« Ì Ã«Ê“«‰ «· ﬂ·›…"
End Sub

Private Sub CreateTable_DepreciationRuns()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "DepreciationRuns") Then Exit Sub
    AddField tdf, "RunID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "RunNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·ﬁÌœ", ""
    AddField tdf, "RunMonth", "DATE", 0, True, "Date()", _
             "", "", "«·‘Â— (¬Œ— ÌÊ„ ›ÌÂ)", ""
    AddField tdf, "TotalAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "≈Ã„«·Ì «·≈Â·«ﬂ", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "RunID", True, True, False
    AddIndex tdf, "UX_RunNumber", "RunNumber", False, True, False
    AddIndex tdf, "UX_RunMonth", "RunMonth", False, True, False
    EndTable tdf, "ﬁÌÊœ «·≈Â·«ﬂ «·‘Â—Ì…: ﬁÌœ ≈Â·«ﬂ ﬂ· ‘Â—: „’—Ê› «·≈Â·«ﬂ (5600) „œÌ‰ Ê„Ã„⁄ «·≈Â·«ﬂ (1790) œ«∆‰° »”ÿ— ·ﬂ· √’·.", "", ""
End Sub

Private Sub CreateTable_AssetDepreciations()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "AssetDepreciations") Then Exit Sub
    AddField tdf, "DepreciationID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "RunID", "LONG", 0, True, "", _
             "", "", "ﬁÌœ «·≈Â·«ﬂ", ""
    AddField tdf, "LineNo", "INT", 0, True, "", _
             "", "", "—ﬁ„ «·”ÿ— ›Ì «·ﬁÌœ", ""
    AddField tdf, "AssetID", "LONG", 0, True, "", _
             "", "", "«·√’·", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "«·≈Â·«ﬂ √ﬂ»— „‰ ’›—", "«·≈Â·«ﬂ", ""
    AddField tdf, "DepCenter", "LONG", 0, False, "", _
             "", "", "„—ﬂ“ «· ﬂ·›… Êﬁ  «·≈Â·«ﬂ", "0 = »·« „—ﬂ“∫ ›«—€ (ﬁÌÊœ ﬁœÌ„…) = „—ﬂ“ «·√’· «·Õ«·Ì. Ì»ﬁÏ «·≈Â·«ﬂ ⁄·Ï „—ﬂ“Â »⁄œ ‰ﬁ· «·√’·"
    AddIndex tdf, "PrimaryKey", "DepreciationID", True, True, False
    AddIndex tdf, "UX_RunID_AssetID", "RunID,AssetID", False, True, False
    AddIndex tdf, "IX_AssetID", "AssetID", False, False, False
    EndTable tdf, "≈Â·«ﬂ ﬂ· √’· ›Ì ﬂ· ‘Â—: √”ÿ— ﬁÌœ «·≈Â·«ﬂ «·‘Â—Ì.", "", ""
End Sub

Private Sub CreateTable_AssetRevaluations()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "AssetRevaluations") Then Exit Sub
    AddField tdf, "RevaluationID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "RevalNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ ≈⁄«œ… «· ﬁÌÌ„", ""
    AddField tdf, "AssetID", "LONG", 0, True, "", _
             "", "", "«·√’·", ""
    AddField tdf, "RevalDate", "DATE", 0, True, "Date()", _
             "", "", " «—ÌŒ ≈⁄«œ… «· ﬁÌÌ„", ""
    AddField tdf, "BookValueBefore", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·ﬁÌ„… «·œ› —Ì… ﬁ»·Â«", ""
    AddField tdf, "NewValue", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·ﬁÌ„… «·ÃœÌœ…", ""
    AddField tdf, "ValueChange", "MONEY", 0, True, "0", _
             "", "", "«·›—ﬁ (+ “Ì«œ… / - ‰ﬁ’)", ""
    AddField tdf, "SurplusPart", "MONEY", 0, True, "0", _
             "", "", "«· €Ì— ›Ì ›«∆÷ ≈⁄«œ… «· ﬁÌÌ„ 3500", ""
    AddField tdf, "LossPart", "MONEY", 0, True, "0", _
             "", "", "Œ”«—… «·«‰Œ›«÷ 5660 (”«·» = ≈·€«¡ Œ”«—… ”«»ﬁ…)", ""
    AddField tdf, "MonthsLeft", "INT", 0, True, "", _
             ">0", "«·⁄„— «·»«ﬁÌ ‘Â— ⁄·Ï «·√ﬁ·", "«·⁄„— «·»«ﬁÌ (‘Â—° „‰ ‘Â— ≈⁄«œ… «· ﬁÌÌ„)", ""
    AddField tdf, "RevalCenter", "LONG", 0, False, "", _
             "", "", "„—ﬂ“ «· ﬂ·›… Êﬁ Â«", "0 = »·« „—ﬂ“"
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "RevaluationID", True, True, False
    AddIndex tdf, "UX_RevalNumber", "RevalNumber", False, True, False
    AddIndex tdf, "IX_AssetID", "AssetID", False, False, False
    EndTable tdf, "≈⁄«œ…  ﬁÌÌ„ «·√’Ê· «·À«» …: «·ﬁÌ„… «·ÃœÌœ… ··√’· ›Ì  «—ÌŒ° Ê⁄„—Â «·»«ﬁÌ. «·“Ì«œ…  ·€Ì Œ”«∆— «‰Œ›«÷ ”«»ﬁ… ··√’· (5660) À„  –Â» ·›«∆÷ ≈⁄«œ… «· ﬁÌÌ„ (3500)° Ê«·‰ﬁ’ ÌŒ’„ „‰ ›«∆÷ «·√’· À„ ÌﬂÊ‰ Œ”«—… (5660). «·≈Â·«ﬂ »⁄œÂ« „‰ «·ﬁÌ„… «·ÃœÌœ….", "", ""
End Sub

Private Sub CreateTable_AssetTransfers()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "AssetTransfers") Then Exit Sub
    AddField tdf, "TransferID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "TransferNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·‰ﬁ·", ""
    AddField tdf, "AssetID", "LONG", 0, True, "", _
             "", "", "«·√’·", ""
    AddField tdf, "TransferDate", "DATE", 0, True, "Date()", _
             "", "", " «—ÌŒ «·‰ﬁ·", ""
    AddField tdf, "FromCenterID", "LONG", 0, False, "", _
             "", "", "„‰ „—ﬂ“ «· ﬂ·›…", ""
    AddField tdf, "ToCenterID", "LONG", 0, False, "", _
             "", "", "≈·Ï „—ﬂ“ «· ﬂ·›…", ""
    AddField tdf, "AssetValue", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "ﬁÌ„… «·√’· («· ﬂ·›… Ê≈⁄«œ… «· ﬁÌÌ„)", ""
    AddField tdf, "AccumDep", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "„Ã„⁄ «·≈Â·«ﬂ ÌÊ„ «·‰ﬁ·", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "TransferID", True, True, False
    AddIndex tdf, "UX_TransferNumber", "TransferNumber", False, True, False
    AddIndex tdf, "IX_AssetID", "AssetID", False, False, False
    EndTable tdf, "‰ﬁ· «·√’Ê· «·À«» … »Ì‰ „—«ﬂ“ «· ﬂ·›…: ‰ﬁ· «·√’· „‰ ›—⁄ √Ê „—ﬂ“  ﬂ·›… ≈·Ï ¬Œ—: ﬁÌ„ Â Ê„Ã„⁄ ≈Â·«ﬂÂ Ì‰ ﬁ·«‰ »ﬁÌœ° Ê≈Â·«ﬂÂ »⁄œ «·‰ﬁ· ⁄·Ï «·„—ﬂ“ «·ÃœÌœ.", "", ""
End Sub

Private Sub CreateTable_CostCenters()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "CostCenters") Then Exit Sub
    AddField tdf, "CostCenterID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·„—ﬂ“", ""
    AddField tdf, "CenterCode", "TEXT", 10, True, "", _
             "", "", "—„“ «·„—ﬂ“", ""
    AddField tdf, "CenterName", "TEXT", 100, True, "", _
             "", "", "«”„ «·„—ﬂ“", ""
    AddField tdf, "CenterNameEn", "TEXT", 100, False, "", _
             "", "", "«·«”„ »«·≈‰Ã·Ì“Ì…", "ÌŸÂ— ›Ì «·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…"
    AddField tdf, "IsDefault", "BOOL", 0, False, "False", _
             "", "", "«·„—ﬂ“ «·«› —«÷Ì", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "CostCenterID", True, True, False
    AddIndex tdf, "UX_CenterCode", "CenterCode", False, True, False
    AddIndex tdf, "UX_CenterName", "CenterName", False, True, False
    EndTable tdf, "„—«ﬂ“ «· ﬂ·›… Ê«·›—Ê⁄: «·›—Ê⁄ √Ê «·√ﬁ”«„ («· Ã“∆…° «·„ÿ⁄„° «·„ﬁÂÏ...).  ıÊ“Û¯⁄ ⁄·ÌÂ« «·≈Ì—«œ«  Ê«·„’—Ê›«  ›Ì «·ﬁÌÊœ° Ê„‰Â« ﬁ«∆„… œŒ· ·ﬂ· „—ﬂ“.", "", ""
End Sub

Private Sub CreateTable_SalesReps()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SalesReps") Then Exit Sub
    AddField tdf, "SalesRepID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "RepCode", "TEXT", 20, True, "", _
             "", "", "ﬂÊœ «·„‰œÊ»", ""
    AddField tdf, "RepName", "TEXT", 100, True, "", _
             "", "", "«”„ «·„‰œÊ»", ""
    AddField tdf, "RepNameEn", "TEXT", 100, False, "", _
             "", "", "«·«”„ »«·≈‰Ã·Ì“Ì…", "ÌŸÂ— ›Ì «·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…"
    AddField tdf, "Mobile", "TEXT", 20, False, "", _
             "", "", "«·ÃÊ«·", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "„” Œœ„ «·»—‰«„Ã", "„»Ì⁄«  Â–« «·„” Œœ„ ·⁄„Ì· »·« „‰œÊ»  ı‰”» ·Â–« «·„‰œÊ»"
    AddField tdf, "Region", "TEXT", 50, False, "", _
             "", "", "«·„‰ÿﬁ… / Œÿ «·”Ì—", ""
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "„—ﬂ“ «· ﬂ·›…", "„—ﬂ“ ﬁÌœ ⁄„Ê· Â"
    AddField tdf, "CommissionRate", "RATE", 0, True, "0", _
             ">=0 And <1", "«·‰”»… ÌÃ» √‰  ﬂÊ‰ »Ì‰ 0% Ê 100%", "‰”»… «·⁄„Ê·…", ""
    AddField tdf, "CommissionBase", "TEXT", 10, True, """SALES""", _
             "In (""SALES"",""COLLECTION"")", "SALES = ’«›Ì «·„»Ì⁄« ° COLLECTION = «· Õ’Ì·", "√”«” «·⁄„Ê·…", ""
    AddField tdf, "CreditLimit", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "Õœ «∆ „«‰ ⁄„·«¡ «·„‰œÊ»", "„Ã„Ê⁄ √—’œ… ⁄„·«∆Â∫ 0 = »·« Õœ (docs/64)"
    AddField tdf, "MaxDiscountPercent", "RATE", 0, True, "0", _
             ">=0 And <=1", "«·‰”»… »Ì‰ 0% Ê 100%", "√ﬁ’Ï Œ’„ ··„‰œÊ»", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "SalesRepID", True, True, False
    AddIndex tdf, "UX_RepCode", "RepCode", False, True, False
    AddIndex tdf, "UX_RepName", "RepName", False, True, False
    EndTable tdf, "«·„‰œÊ»Ì‰: „‰œÊ»Ê «·„»Ì⁄« : «·⁄„·«¡ «·„”‰œÊ‰ ·ﬂ· „‰œÊ»° Ê„»Ì⁄« Â Ê Õ’Ì·« Â ÊÂœ›Â «·‘Â—Ì Ê⁄„Ê· Â.", "", ""
End Sub

Private Sub CreateTable_SalesRepTargets()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SalesRepTargets") Then Exit Sub
    AddField tdf, "TargetID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "SalesRepID", "LONG", 0, True, "", _
             "", "", "«·„‰œÊ»", ""
    AddField tdf, "TargetYear", "INT", 0, True, "", _
             "Between 2000 And 2100", "”‰… €Ì— ’ÕÌÕ…", "«·”‰…", ""
    AddField tdf, "TargetMonth", "BYTE", 0, True, "1", _
             "Between 1 And 12", "«·‘Â— „‰ 1 ≈·Ï 12", "«·‘Â—", ""
    AddField tdf, "TargetAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·Âœ›", ""
    AddIndex tdf, "PrimaryKey", "TargetID", True, True, False
    AddIndex tdf, "UX_SalesRepID_TargetYear_TargetMonth", "SalesRepID,TargetYear,TargetMonth", False, True, False
    EndTable tdf, "√Âœ«› «·„‰œÊ»Ì‰: «·Âœ› «·‘Â—Ì ·„»Ì⁄«  ﬂ· „‰œÊ» (’«›Ì «·„»Ì⁄«  »œÊ‰ «·÷—Ì»…).", "", ""
End Sub

Private Sub CreateTable_CommissionRuns()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "CommissionRuns") Then Exit Sub
    AddField tdf, "CommissionRunID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "RunNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·„”Ì—", ""
    AddField tdf, "RunMonth", "DATE", 0, True, "Date()", _
             "", "", "«·‘Â— (¬Œ— ÌÊ„)", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""POSTED"")", "DRAFT = „”Êœ…° POSTED = „—ÕÛ¯·", "«·Õ«·…", ""
    AddField tdf, "TotalAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "≈Ã„«·Ì «·⁄„Ê·« ", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", ""
    AddField tdf, "PostedAt", "DATETIME", 0, False, "", _
             "", "", " «—ÌŒ «· —ÕÌ·", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "CommissionRunID", True, True, False
    AddIndex tdf, "UX_RunNumber", "RunNumber", False, True, False
    AddIndex tdf, "UX_RunMonth", "RunMonth", False, True, False
    EndTable tdf, "„”Ì—«  «·⁄„Ê·« : ⁄„Ê·«  «·„‰œÊ»Ì‰ ·‘Â—: „”Êœ…  ı⁄œÛ¯·° À„ Ìı—ÕÛ¯· ﬁÌœÂ« („’—Ê› «·⁄„Ê·«  5530 ⁄·Ï ⁄„Ê·«  „” Õﬁ… 2330)° Ê ı’—› »”‰œ ’—› ‰ﬁœÌ… „‰ »‰œ ´’—› ⁄„Ê·… „‰œÊ»ª.", "", ""
End Sub

Private Sub CreateTable_CommissionLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "CommissionLines") Then Exit Sub
    AddField tdf, "CommissionLineID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "CommissionRunID", "LONG", 0, True, "", _
             "", "", "«·„”Ì—", ""
    AddField tdf, "SalesRepID", "LONG", 0, True, "", _
             "", "", "«·„‰œÊ»", ""
    AddField tdf, "RepName", "TEXT", 100, False, "", _
             "", "", "«”„ «·„‰œÊ»", ""
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "„—ﬂ“ «· ﬂ·›…", ""
    AddField tdf, "NetSales", "MONEY", 0, True, "0", _
             "", "", "’«›Ì «·„»Ì⁄« ", ""
    AddField tdf, "Collections", "MONEY", 0, True, "0", _
             "", "", "«· Õ’Ì·", ""
    AddField tdf, "CommissionBase", "TEXT", 10, True, """SALES""", _
             "", "", "«·√”«”", ""
    AddField tdf, "BaseAmount", "MONEY", 0, True, "0", _
             "", "", "„»·€ «·√”«”", ""
    AddField tdf, "CommissionRate", "RATE", 0, True, "0", _
             ">=0 And <1", "«·‰”»… ÌÃ» √‰  ﬂÊ‰ »Ì‰ 0% Ê 100%", "«·‰”»…", ""
    AddField tdf, "Adjustment", "MONEY", 0, True, "0", _
             "", "", " ⁄œÌ· (+/-)", ""
    AddField tdf, "Commission", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·⁄„Ê·…", "«·√”«” ◊ «·‰”»… + «· ⁄œÌ·° Ê·«  ﬁ· ⁄‰ ’›—"
    AddField tdf, "Notes", "TEXT", 150, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddIndex tdf, "PrimaryKey", "CommissionLineID", True, True, False
    AddIndex tdf, "UX_CommissionRunID_SalesRepID", "CommissionRunID,SalesRepID", False, True, False
    EndTable tdf, "√”ÿ— „”Ì— «·⁄„Ê·« : ⁄„Ê·… ﬂ· „‰œÊ» ›Ì «·‘Â—: ’«›Ì „»Ì⁄« Â Ê Õ’Ì·« Â° Ê«·√”«” Ê«·‰”»…° Ê«· ⁄œÌ· «·ÌœÊÌ.", "", ""
End Sub

Private Sub CreateTable_Budgets()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Budgets") Then Exit Sub
    AddField tdf, "BudgetID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "BudgetYear", "INT", 0, True, "", _
             "", "", "«·”‰…", ""
    AddField tdf, "BudgetName", "TEXT", 100, True, "", _
             "", "", "«”„ «·„Ê«“‰…", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "√⁄œ¯Â«", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "BudgetID", True, True, False
    AddIndex tdf, "UX_BudgetYear", "BudgetYear", False, True, False
    EndTable tdf, "«·„Ê«“‰«  «· ﬁœÌ—Ì…: „Ê«“‰… ﬂ· ”‰…: „»·€ ‘Â—Ì ·ﬂ· Õ”«» ≈Ì—«œ«  √Ê „’—Ê›« ° ÊÌ„ﬂ‰ ·ﬂ· „—ﬂ“  ﬂ·›….", "", ""
End Sub

Private Sub CreateTable_BudgetLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "BudgetLines") Then Exit Sub
    AddField tdf, "BudgetLineID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "BudgetID", "LONG", 0, True, "", _
             "", "", "«·„Ê«“‰…", ""
    AddField tdf, "AccountCode", "LONG", 0, True, "", _
             "", "", "«·Õ”«»", ""
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "„—ﬂ“ «· ﬂ·›…", "›«—€ = ﬂ· «·„—«ﬂ“"
    AddField tdf, "M1", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·‘Â— 1", ""
    AddField tdf, "M2", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·‘Â— 2", ""
    AddField tdf, "M3", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·‘Â— 3", ""
    AddField tdf, "M4", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·‘Â— 4", ""
    AddField tdf, "M5", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·‘Â— 5", ""
    AddField tdf, "M6", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·‘Â— 6", ""
    AddField tdf, "M7", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·‘Â— 7", ""
    AddField tdf, "M8", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·‘Â— 8", ""
    AddField tdf, "M9", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·‘Â— 9", ""
    AddField tdf, "M10", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·‘Â— 10", ""
    AddField tdf, "M11", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·‘Â— 11", ""
    AddField tdf, "M12", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·‘Â— 12", ""
    AddField tdf, "Notes", "TEXT", 150, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddIndex tdf, "PrimaryKey", "BudgetLineID", True, True, False
    AddIndex tdf, "IX_BudgetID", "BudgetID", False, False, False
    AddIndex tdf, "IX_AccountCode", "AccountCode", False, False, False
    EndTable tdf, "√”ÿ— «·„Ê«“‰…: Õ”«» (Ê„—ﬂ“  ﬂ·›… «Œ Ì«—Ì) Ê„»·€Â ›Ì ﬂ· ‘Â—. »·« „—ﬂ“ = «·Õ”«» ›Ì ﬂ· «·„—«ﬂ“.", "", ""
End Sub

Private Sub CreateTable_PayrollRuns()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PayrollRuns") Then Exit Sub
    AddField tdf, "PayrollRunID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "RunNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·„”Ì—", ""
    AddField tdf, "PayMonth", "DATE", 0, True, "Date()", _
             "", "", "«·‘Â— (¬Œ— ÌÊ„ ›ÌÂ)", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""POSTED"")", "DRAFT = „”Êœ…° POSTED = „—ÕÛ¯·", "«·Õ«·…", ""
    AddField tdf, "PaidDate", "DATE", 0, False, "", _
             "", "", " «—ÌŒ «·’—›", ""
    AddField tdf, "PaidFrom", "TEXT", 10, False, "", _
             "Is Null Or In (""BANK"",""CASHBOX"")", "»‰ﬂ √Ê ’‰œÊﬁ", "«·’—› „‰", ""
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "«·»‰ﬂ", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "«·’‰œÊﬁ", ""
    AddField tdf, "PaidAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„»·€ «·„’—Ê›", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "√⁄œ¯Â", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "PayrollRunID", True, True, False
    AddIndex tdf, "UX_RunNumber", "RunNumber", False, True, False
    AddIndex tdf, "UX_PayMonth", "PayMonth", False, True, False
    EndTable tdf, "„”Ì—«  «·—Ê« »: „”Ì— ﬂ· ‘Â—: „”Êœ…  ı⁄œÛ¯·° À„ Ìı—ÕÛ¯· ﬁÌœÂ ›Ì ¬Œ— ÌÊ„ „‰ «·‘Â—° À„ Ìı”ÃÛ¯· ’—›Â „‰ »‰ﬂ √Ê ’‰œÊﬁ.", "", ""
End Sub

Private Sub CreateTable_PayrollLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PayrollLines") Then Exit Sub
    AddField tdf, "PayrollLineID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "PayrollRunID", "LONG", 0, True, "", _
             "", "", "«·„”Ì—", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", ""
    AddField tdf, "EmployeeName", "TEXT", 100, False, "", _
             "", "", "«”„ «·„ÊŸ›", ""
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "„—ﬂ“ «· ﬂ·›…", "„—ﬂ“ «·„ÊŸ› ÌÊ„ ≈‰‘«¡ «·„”Ì—"
    AddField tdf, "IsSaudi", "BOOL", 0, False, "False", _
             "", "", "„Ê«ÿ‰", ""
    AddField tdf, "Basic", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·√”«”Ì", ""
    AddField tdf, "Housing", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "»œ· «·”ﬂ‰", ""
    AddField tdf, "OtherAllow", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "»œ·«  √Œ—Ï («·‰ﬁ· Ê€Ì—Â)", ""
    AddField tdf, "Overtime", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·⁄„· «·≈÷«›Ì", ""
    AddField tdf, "Additions", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "„ﬂ«›¬  Ê≈÷«›« ", ""
    AddField tdf, "AbsenceDeduction", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "Œ’„ «·€Ì«»", ""
    AddField tdf, "AdvanceDeduction", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "Œ’„ «·”·›…", ""
    AddField tdf, "OtherDeduction", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "Œ’Ê„«  √Œ—Ï (Ã“«¡« )", ""
    AddField tdf, "InsuredWage", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "√Ã— «·«‘ —«ﬂ «·„”ÃÛ¯· ··„ÊŸ›", "0 = „‰ «·—« »∫ docs/116"
    AddField tdf, "GosiWage", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·√Ã— «·Œ«÷⁄ ·· √„Ì‰« ", ""
    AddField tdf, "GosiEmployee", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«· √„Ì‰«  - Õ’… «·„ÊŸ›", ""
    AddField tdf, "GosiEmployer", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«· √„Ì‰«  - Õ’… «·„‰‘√…", ""
    AddField tdf, "SalaryTaxExempt", "BOOL", 0, False, "False", _
             "", "", "„⁄›Ï „‰ ÷—Ì»… ﬂ”» «·⁄„·", ""
    AddField tdf, "SalaryTax", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "÷—Ì»… ﬂ”» «·⁄„·", "„’— ›ﬁÿ (docs/117)"
    AddField tdf, "NetPay", "MONEY", 0, True, "0", _
             "", "", "’«›Ì «·—« »", "ﬁœ ÌﬂÊ‰ ”«·»« ›Ì «·„”Êœ…∫ «· —ÕÌ· Ì—›÷Â («·Œ’Ê„«  √ﬂ»— „‰ «·—« »)"
    AddField tdf, "Notes", "TEXT", 150, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddIndex tdf, "PrimaryKey", "PayrollLineID", True, True, False
    AddIndex tdf, "UX_PayrollRunID_EmployeeID", "PayrollRunID,EmployeeID", False, True, False
    EndTable tdf, "√”ÿ— „”Ì— «·—Ê« »: ”ÿ— ﬂ· „ÊŸ›: «·—« » Ê«·»œ·«  Ê«·≈÷«›Ì Ê«·Œ’Ê„«  Ê«· √„Ì‰«  Ê’«›Ì «·—« ».", "", ""
End Sub

Private Sub CreateTable_SalaryTaxBrackets()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SalaryTaxBrackets") Then Exit Sub
    AddField tdf, "BracketID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·‘—ÌÕ…", ""
    AddField tdf, "UpTo", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "Õ Ï œŒ· ”‰ÊÌ", "0 = »·« Õœ √⁄·Ï («·‘—ÌÕ… «·√ŒÌ—…)"
    AddField tdf, "TaxRate", "RATE", 0, True, "0", _
             ">=0 And <1", "«·‰”»… ÌÃ» √‰  ﬂÊ‰ »Ì‰ 0% Ê 100%", "‰”»… «·÷—Ì»…", ""
    AddField tdf, "FlatAbove", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "Ìı·€Ï „« ﬁ»·Â« ≈–« “«œ «·œŒ· ⁄·Ï", "0 = ·« Ìı·€Ï"
    AddField tdf, "Notes", "TEXT", 100, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddIndex tdf, "PrimaryKey", "BracketID", True, True, False
    AddIndex tdf, "UX_UpTo", "UpTo", False, True, False
    EndTable tdf, "‘—«∆Õ ÷—Ì»… ﬂ”» «·⁄„·: ‘—«∆Õ «·÷—Ì»… ⁄·Ï «·„— »«  ›Ì „’— (docs/117° «·ﬁ«‰Ê‰ 7 ·”‰… 2024): «·œŒ· «·”‰ÊÌ »⁄œ «· √„Ì‰«  Ê«·≈⁄›«¡ «·‘Œ’Ì Ìıﬁ”Û¯„ ⁄·Ï «·‘—«∆Õ »«· — Ì». ´Ìı·€Ï „« ﬁ»·Â« ›Êﬁª = ≈–« “«œ «·œŒ· ⁄·Ï Â–« «·„»·€ Õı”»  «·÷—Ì»… „‰ √Ê· Ã‰ÌÂ »‰”»… Â–Â «·‘—ÌÕ… Õ Ï ÕœÂ« «·√⁄·Ï° À„ „« ›ÊﬁÂ »«·‘—«∆Õ «· «·Ì….", "", ""
End Sub

Private Sub CreateTable_BankReconciliations()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "BankReconciliations") Then Exit Sub
    AddField tdf, "ReconciliationID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "ReconNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «· ”ÊÌ…", ""
    AddField tdf, "BankID", "LONG", 0, True, "", _
             "", "", "«·»‰ﬂ", ""
    AddField tdf, "StatementDate", "DATE", 0, True, "Date()", _
             "", "", " «—ÌŒ ﬂ‘› «·»‰ﬂ", ""
    AddField tdf, "StatementBalance", "MONEY", 0, True, "0", _
             "", "", "—’Ìœ ﬂ‘› «·»‰ﬂ", ""
    AddField tdf, "BookBalance", "MONEY", 0, True, "0", _
             "", "", "«·—’Ìœ ›Ì «·œ›« — ›Ì «· «—ÌŒ", ""
    AddField tdf, "Outstanding", "MONEY", 0, True, "0", _
             "", "", "Õ—ﬂ«  ·„  ŸÂ— ›Ì «·ﬂ‘› (’«›Ì)", ""
    AddField tdf, "Difference", "MONEY", 0, True, "0", _
             "", "", "«·›—ﬁ", ""
    AddField tdf, "Status", "TEXT", 10, True, """OPEN""", _
             "In (""OPEN"",""DONE"")", "OPEN = Ã«—Ì…° DONE = „⁄ „œ…", "«·Õ«·…", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "ReconciliationID", True, True, False
    AddIndex tdf, "UX_ReconNumber", "ReconNumber", False, True, False
    AddIndex tdf, "IX_BankID", "BankID", False, False, False
    EndTable tdf, "«· ”ÊÌ«  «·»‰ﬂÌ…: „ÿ«»ﬁ… ﬂ‘› «·»‰ﬂ ›Ì  «—ÌŒ „⁄ «·œ›« —: —’Ìœ «·ﬂ‘›° Ê«·—’Ìœ ›Ì «·œ›« —° Ê«·Õ—ﬂ«  €Ì— «·Ÿ«Â—… ›Ì «·ﬂ‘›.", "", ""
End Sub

Private Sub CreateTable_BankClearings()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "BankClearings") Then Exit Sub
    AddField tdf, "ClearingID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "ReconciliationID", "LONG", 0, True, "", _
             "", "", "«· ”ÊÌ…", ""
    AddField tdf, "BankID", "LONG", 0, True, "", _
             "", "", "«·»‰ﬂ", ""
    AddField tdf, "SourceType", "TEXT", 20, True, "", _
             "", "", "‰Ê⁄ «·⁄„·Ì…", ""
    AddField tdf, "SourceID", "LONG", 0, True, "", _
             "", "", "—ﬁ„ «·⁄„·Ì…", ""
    AddField tdf, "ClearedAmount", "MONEY", 0, True, "0", _
             "", "", "«·„»·€ ÌÊ„ «·„ÿ«»ﬁ… („œÌ‰ „ÊÃ»)", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "ClearingID", True, True, False
    AddIndex tdf, "UX_BankID_SourceType_SourceID", "BankID,SourceType,SourceID", False, True, False
    EndTable tdf, "Õ—ﬂ«  «·œ›« — «·„ÿ«»ﬁ… ·ﬂ‘› «·»‰ﬂ: ﬂ· ⁄„·Ì… ﬁÌœÂ« ⁄·Ï Õ”«» «·»‰ﬂ ŸÂ—  ›Ì ﬂ‘› «·»‰ﬂ: ‰Ê⁄ «·⁄„·Ì… Ê—ﬁ„Â« Ê„»·€Â« ÌÊ„ «·„ÿ«»ﬁ….", "", ""
End Sub

Private Sub CreateTable_CustomerAllocations()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "CustomerAllocations") Then Exit Sub
    AddField tdf, "AllocationID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "PaymentID", "LONG", 0, True, "", _
             "", "", "”‰œ «·ﬁ»÷", ""
    AddField tdf, "SalesInvoiceID", "LONG", 0, True, "", _
             "", "", "«·›« Ê—…", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "«·„»·€ ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "«·„»·€", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "AllocationID", True, True, False
    AddIndex tdf, "UX_PaymentID_SalesInvoiceID", "PaymentID,SalesInvoiceID", False, True, False
    AddIndex tdf, "IX_SalesInvoiceID", "SalesInvoiceID", False, False, False
    EndTable tdf, "—»ÿ ”‰œ«  «·ﬁ»÷ »«·›Ê« Ì—: ﬂ„ „‰ ”‰œ «·ﬁ»÷ ”œ¯œ ﬂ· ›« Ê—… ¬Ã·…. „« ·« Ìı—»ÿ »›« Ê—… Ì”œœ √ﬁœ„ «·›Ê« Ì— «” Õﬁ«ﬁ«.", "", ""
End Sub

Private Sub CreateTable_InstallmentPlans()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "InstallmentPlans") Then Exit Sub
    AddField tdf, "PlanID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·ÃœÊ·", ""
    AddField tdf, "SalesInvoiceID", "LONG", 0, True, "", _
             "", "", "«·›« Ê—…", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "", _
             "", "", "«·⁄„Ì·", ""
    AddField tdf, "PlanDate", "DATE", 0, True, "Date()", _
             "", "", " «—ÌŒ «·ÃœÊ·", ""
    AddField tdf, "FinancedAmount", "MONEY", 0, True, "0", _
             ">0", "„»·€ «· ﬁ”Ìÿ ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "„»·€ «· ﬁ”Ìÿ", "«·„ »ﬁÌ «·¬Ã· „‰ «·›« Ê—… ⁄‰œ ≈‰‘«¡ «·ÃœÊ·"
    AddField tdf, "InstallmentCount", "INT", 0, True, "1", _
             "Between 1 And 120", "⁄œœ «·√ﬁ”«ÿ „‰ 1 ≈·Ï 120", "⁄œœ «·√ﬁ”«ÿ", ""
    AddField tdf, "FirstDueDate", "DATE", 0, True, "", _
             "", "", " «—ÌŒ √Ê· ﬁ”ÿ", ""
    AddField tdf, "IntervalMonths", "BYTE", 0, True, "1", _
             "Between 1 And 12", "«·› —… »Ì‰ «·√ﬁ”«ÿ „‰ 1 ≈·Ï 12 ‘Â—«", "«·› —… »Ì‰ «·√ﬁ”«ÿ (‘ÂÊ—)", ""
    AddField tdf, "OldDueDate", "DATE", 0, False, "", _
             "", "", " «—ÌŒ «·«” Õﬁ«ﬁ ﬁ»· «·ÃœÊ·", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "PlanID", True, True, False
    AddIndex tdf, "UX_SalesInvoiceID", "SalesInvoiceID", False, True, False
    AddIndex tdf, "IX_CustomerID", "CustomerID", False, False, False
    EndTable tdf, "Ãœ«Ê· √ﬁ”«ÿ ›Ê« Ì— «·»Ì⁄: «·»Ì⁄ »«· ﬁ”Ìÿ (docs/115): ÃœÊ· √ﬁ”«ÿ ·›« Ê—… »Ì⁄ ¬Ã·… Ìﬁ”„ «·„ »ﬁÌ „‰Â« (RemainingAmount) ⁄·Ï √ﬁ”«ÿ ‘Â—Ì…. ÌıÕ’Û¯· «·ﬁ”ÿ »”‰œ ﬁ»÷ „—»Êÿ »«·›« Ê—… (CustomerAllocations)° ›«·„”œÛ¯œ „‰ «·ÃœÊ· = „« —ı»ÿ »«·›« Ê—… Ê„— Ã⁄« Â«° Ì”œœ «·√ﬁ”«ÿ » — Ì»Â«. ·« ﬁÌœ ÃœÌœ: «·ﬁÌœ ﬁÌœ «·›« Ê—… Ê”‰œ «·ﬁ»÷.", "", ""
End Sub

Private Sub CreateTable_InstallmentLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "InstallmentLines") Then Exit Sub
    AddField tdf, "InstallmentLineID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "PlanID", "LONG", 0, True, "", _
             "", "", "«·ÃœÊ·", ""
    AddField tdf, "InstallmentNo", "INT", 0, True, "", _
             ">=1", "—ﬁ„ «·ﬁ”ÿ Ì»œ√ „‰ 1", "—ﬁ„ «·ﬁ”ÿ", ""
    AddField tdf, "DueDate", "DATE", 0, True, "", _
             "", "", " «—ÌŒ «·«” Õﬁ«ﬁ", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "„»·€ «·ﬁ”ÿ ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "„»·€ «·ﬁ”ÿ", ""
    AddIndex tdf, "PrimaryKey", "InstallmentLineID", True, True, False
    AddIndex tdf, "UX_PlanID_InstallmentNo", "PlanID,InstallmentNo", False, True, False
    AddIndex tdf, "IX_DueDate", "DueDate", False, False, False
    EndTable tdf, "√ﬁ”«ÿ «·Ãœ«Ê·: ﬁ”ÿ „‰ ÃœÊ· √ﬁ”«ÿ: —ﬁ„Â Ê «—ÌŒ «” Õﬁ«ﬁÂ Ê„»·€Â. «·„”œÛ¯œ „‰Â Ê«·„ √Œ— ÌıÕ”»«‰ (qryInstallmentStatus).", "", ""
End Sub

Private Sub CreateTable_LoyaltyMoves()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "LoyaltyMoves") Then Exit Sub
    AddField tdf, "MoveID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·Õ—ﬂ…", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "", _
             "", "", "«·⁄„Ì·", ""
    AddField tdf, "MoveDate", "DATETIME", 0, True, "Now()", _
             "", "", "«· «—ÌŒ", ""
    AddField tdf, "MoveType", "TEXT", 10, True, """EARN""", _
             "In (""EARN"",""REDEEM"",""ADJUST"")", "‰Ê⁄ «·Õ—ﬂ…: ﬂ”» √Ê «” »œ«· √Ê  ⁄œÌ·", "‰Ê⁄ «·Õ—ﬂ…", ""
    AddField tdf, "SalesInvoiceID", "LONG", 0, False, "", _
             "", "", "«·›« Ê—…", "«·ﬂ”» ›ﬁÿ"
    AddField tdf, "Points", "LONG", 0, True, "0", _
             "", "", "«·‰ﬁ«ÿ", "„ÊÃ»… ··ﬂ”»° ”«·»… ··«” »œ«·"
    AddField tdf, "EarnAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "„»·€ «·‰ﬁÿ…", "«·ﬂ”»: „»·€ «·‰ﬁÿ… ÌÊ„ Õı”»  «·›« Ê—…"
    AddField tdf, "PointValue", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "ﬁÌ„… «·‰ﬁÿ…", "⁄‰œ «·«” »œ«·"
    AddField tdf, "CouponID", "LONG", 0, False, "", _
             "", "", "«·ﬂÊ»Ê‰", "ﬂÊ»Ê‰ «·«” »œ«·"
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "«·„ÊŸ›", "»œÊ‰ ⁄·«ﬁ…"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "MoveID", True, True, False
    AddIndex tdf, "UX_SalesInvoiceID", "SalesInvoiceID", False, True, True
    AddIndex tdf, "IX_CustomerID", "CustomerID", False, False, False
    AddIndex tdf, "UX_CouponID", "CouponID", False, True, True
    EndTable tdf, "Õ—ﬂ«  ‰ﬁ«ÿ «·Ê·«¡: ‰ﬁ«ÿ «·Ê·«¡ (docs/118): EARN = ‰ﬁ«ÿ ›« Ê—… »Ì⁄ ·⁄„Ì· „”ÃÛ¯· (”ÿ— ·ﬂ· ›« Ê—…° ÌıÕœÛ¯À »„— Ã⁄« Â«: Int(’«›Ì «·›« Ê—… / „»·€ «·‰ﬁÿ…))° REDEEM = «” »œ«· ‰ﬁ«ÿ »ﬂÊ»Ê‰ Œ’„ ·„—… Ê«Õœ…° ADJUST =  ⁄œÌ· ÌœÊÌ. —’Ìœ «·⁄„Ì· = „Ã„Ê⁄ «·‰ﬁ«ÿ.", "", ""
End Sub

Private Sub CreateTable_ProductSerials()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "ProductSerials") Then Exit Sub
    AddField tdf, "SerialID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "«·’‰›", ""
    AddField tdf, "SerialNo", "TEXT", 50, True, "", _
             "", "", "«·—ﬁ„ «· ”·”·Ì", ""
    AddField tdf, "Status", "TEXT", 10, True, """IN_STOCK""", _
             "In (""IN_STOCK"",""SOLD"")", "«·Õ«·…: ›Ì «·„Œ“Ê‰ √Ê „»«⁄", "«·Õ«·…", ""
    AddField tdf, "PurchaseInvoiceID", "LONG", 0, False, "", _
             "", "", "›« Ê—… «·‘—«¡", ""
    AddField tdf, "ReceivedDate", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·«” ·«„", ""
    AddField tdf, "SalesInvoiceID", "LONG", 0, False, "", _
             "", "", "›« Ê—… «·»Ì⁄", ""
    AddField tdf, "SoldDate", "DATE", 0, False, "", _
             "", "", " «—ÌŒ «·»Ì⁄", ""
    AddField tdf, "CustomerID", "LONG", 0, False, "", _
             "", "", "«·⁄„Ì·", ""
    AddField tdf, "WarrantyUntil", "DATE", 0, False, "", _
             "", "", "«·÷„«‰ Õ Ï", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "«·„ÊŸ›", "»œÊ‰ ⁄·«ﬁ…"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "SerialID", True, True, False
    AddIndex tdf, "UX_ProductID_SerialNo", "ProductID,SerialNo", False, True, False
    AddIndex tdf, "IX_SerialNo", "SerialNo", False, False, False
    AddIndex tdf, "IX_SalesInvoiceID", "SalesInvoiceID", False, False, False
    EndTable tdf, "«·√—ﬁ«„ «· ”·”·Ì…: —ﬁ„  ”·”·Ì ·ﬂ· ﬁÿ⁄… „‰ ’‰› Ìı  »⁄ »«·—ﬁ„ «· ”·”·Ì (docs/119): Ìı”ÃÛ¯· ⁄‰œ «·«” ·«„ („⁄ ›« Ê—… «·‘—«¡)° ÊÌı—»ÿ »›« Ê—… «·»Ì⁄ ›Ì’Ì— „»«⁄« ··⁄„Ì· ÊÌ»œ√ ÷„«‰Â „‰  «—ÌŒ «·›« Ê—… »„œ… ÷„«‰ «·’‰›∫ «·„— Ã⁄ Ì⁄ÌœÂ ··„Œ“Ê‰.", "", ""
End Sub

Private Sub CreateTable_ProductBatches()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "ProductBatches") Then Exit Sub
    AddField tdf, "BatchID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "«·’‰›", ""
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "«·„Œ“‰", ""
    AddField tdf, "BatchNo", "TEXT", 30, True, "", _
             "", "", "—ﬁ„ «· ‘€Ì·…", ""
    AddField tdf, "ExpiryDate", "DATE", 0, True, "", _
             "", "", " «—ÌŒ «·«‰ Â«¡", ""
    AddField tdf, "ProductionDate", "DATE", 0, False, "", _
             "", "", " «—ÌŒ «·≈‰ «Ã", ""
    AddField tdf, "ReceivedDate", "DATE", 0, True, "Date()", _
             "", "", " «—ÌŒ «·«” ·«„", ""
    AddField tdf, "PurchaseInvoiceID", "LONG", 0, False, "", _
             "", "", "›« Ê—… «·‘—«¡", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "«·„ÊŸ›", "»œÊ‰ ⁄·«ﬁ…"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "BatchID", True, True, False
    AddIndex tdf, "UX_ProductID_WarehouseID_BatchNo", "ProductID,WarehouseID,BatchNo", False, True, False
    AddIndex tdf, "IX_ExpiryDate", "ExpiryDate", False, False, False
    EndTable tdf, "«· ‘€Ì·« :  ‘€Ì·… ’‰› Ìı  »⁄ »«· ‘€Ì·… Ê «—ÌŒ «·«‰ Â«¡ ›Ì „Œ“‰ (docs/121): —ﬁ„Â« Ê «—ÌŒ «‰ Â«∆Â« Ê «—ÌŒ «” ·«„Â« ( «—ÌŒ ›« Ê—… «·‘—«¡ ≈‰ «Œ Ì— ). —’ÌœÂ« „Ã„Ê⁄ Õ—ﬂ« Â« ›Ì BatchMoves∫ «·»Ì⁄ Ì√Œ– „‰ «·√ﬁ—» «‰ Â«¡ (FEFO).", "", ""
End Sub

Private Sub CreateTable_BatchMoves()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "BatchMoves") Then Exit Sub
    AddField tdf, "MoveID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "BatchID", "LONG", 0, True, "", _
             "", "", "«· ‘€Ì·…", ""
    AddField tdf, "MoveType", "TEXT", 10, True, "", _
             "In (""RECEIVE"",""SALE"",""RETURN"",""WRITE_OFF"",""ADJUST"",""TRANSFER"")", "«·‰Ê⁄: «” ·«„ √Ê »Ì⁄ √Ê „— Ã⁄ √Ê ≈ ·«› √Ê  ”ÊÌ… √Ê ‰ﬁ·", "‰Ê⁄ «·Õ—ﬂ…", ""
    AddField tdf, "MoveDate", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·Õ—ﬂ…", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             "<>0", "ﬂ„Ì… «·Õ—ﬂ… ·«  ﬂÊ‰ ’›—«", "«·ﬂ„Ì… (+ œ«Œ·° - Œ«—Ã)", ""
    AddField tdf, "SalesDetailID", "LONG", 0, False, "", _
             "", "", "”ÿ— ›« Ê—… «·»Ì⁄", "»œÊ‰ ⁄·«ﬁ…"
    AddField tdf, "ReturnDetailID", "LONG", 0, False, "", _
             "", "", "”ÿ— „— Ã⁄ «·»Ì⁄", "»œÊ‰ ⁄·«ﬁ…"
    AddField tdf, "StockDocumentID", "LONG", 0, False, "", _
             "", "", "”‰œ «·≈ ·«›", "»œÊ‰ ⁄·«ﬁ…"
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "«·„ÊŸ›", "»œÊ‰ ⁄·«ﬁ…"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "MoveID", True, True, False
    AddIndex tdf, "IX_SalesDetailID", "SalesDetailID", False, False, False
    AddIndex tdf, "IX_ReturnDetailID", "ReturnDetailID", False, False, False
    EndTable tdf, "Õ—ﬂ«  «· ‘€Ì·« : Õ—ﬂ… ﬂ„Ì… ⁄·Ï  ‘€Ì·… (docs/121): RECEIVE «” ·«„ (+)° SALE »Ì⁄ »«·√ﬁ—» «‰ Â«¡ (-° ”ÿ— ›« Ê—… «·»Ì⁄)° RETURN „— Ã⁄ »Ì⁄ (+° Ì⁄Êœ · ‘€Ì·… «·»Ì⁄)° WRITE_OFF ≈ ·«› (-° ”‰œ «·’—› ·ÃÂ… «·Â«·ﬂ)° ADJUST  ”ÊÌ… »”»» (±)° TRANSFER ‰ﬁ· ·„Œ“‰ ¬Œ— (- À„ +). Õ—ﬂ«  «·»Ì⁄ Ê«·„— Ã⁄  ﬂ »Â« SyncBatches »⁄œ «·„” ‰œ° ·«  —ÕÌ· «·»Ì⁄.", "", ""
End Sub

Private Sub CreateTable_LandedCosts()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "LandedCosts") Then Exit Sub
    AddField tdf, "LandedCostID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "CostNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·„” ‰œ", ""
    AddField tdf, "CostDate", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·„” ‰œ («· —ÕÌ·)", ""
    AddField tdf, "PurchaseInvoiceID", "LONG", 0, True, "", _
             "", "", "›« Ê—… «·‘—«¡", ""
    AddField tdf, "SupplierID", "LONG", 0, True, "", _
             "", "", "„Ê—œ «·Œœ„…", "«·‘«Õ‰ √Ê «·„Œ·¯’ √Ê «·Ã„«—ﬂ: Ìı÷«› «·≈Ã„«·Ì ·—’ÌœÂ"
    AddField tdf, "SupplierInvoiceNo", "TEXT", 30, False, "", _
             "", "", "—ﬁ„ ›« Ê—… „Ê—œ «·Œœ„…", ""
    AddField tdf, "Method", "TEXT", 10, True, """VALUE""", _
             "In (""VALUE"",""QTY"")", "ÿ—Ìﬁ… «· Ê“Ì⁄: »«·ﬁÌ„… √Ê »«·ﬂ„Ì…", "ÿ—Ìﬁ… «· Ê“Ì⁄", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""POSTED"")", "«·Õ«·…: „”Êœ… √Ê „ı—ÕÛ¯·", "«·Õ«·…", ""
    AddField tdf, "ChargesAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«· ﬂ«·Ì› «·„Ê“Û¯⁄…", "„Ã„Ê⁄ «· ﬂ«·Ì› »⁄„·… «·»—‰«„Ã"
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "÷—Ì»… «·„œŒ·« ", "÷—Ì»… «·ﬁÌ„… «·„÷«›… ⁄·Ï «·Œœ„… √Ê «·«” Ì—«œ∫ ·«  œŒ· ›Ì «· ﬂ·›…"
    AddField tdf, "TotalAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·≈Ã„«·Ì «·„” Õﬁ ··„Ê—œ", "«· ﬂ«·Ì› + «·÷—Ì»…"
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "«·„ÊŸ›", "»œÊ‰ ⁄·«ﬁ…"
    AddField tdf, "PostedAt", "DATETIME", 0, False, "", _
             "", "", " «—ÌŒ «· —ÕÌ·", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddField tdf, "CurrencyCode", "TEXT", 3, False, """SAR""", _
             "", "", "«·⁄„·…", "›«—€ = ⁄„·… «·»—‰«„Ã (Settings.CurrencyCode)"
    AddField tdf, "ExchangeRate", "RATE", 0, True, "1", _
             ">0", "«·„⁄«„· ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "„⁄«„· «· ÕÊÌ·", "ﬁÌ„… ÊÕœ… Ê«Õœ… „‰ «·⁄„·… »⁄„·… «·»—‰«„Ã"
    AddField tdf, "ForeignAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„»·€ »«·⁄„·…", "«·≈Ã„«·Ì »⁄„·… «·„” ‰œ (0 ··„” ‰œ«  «·ﬁœÌ„…)"
    AddIndex tdf, "PrimaryKey", "LandedCostID", True, True, False
    AddIndex tdf, "UX_CostNumber", "CostNumber", False, True, False
    AddIndex tdf, "IX_PurchaseInvoiceID", "PurchaseInvoiceID", False, False, False
    AddIndex tdf, "IX_CostDate", "CostDate", False, False, False
    EndTable tdf, " ﬂ«·Ì› «·«” Ì—«œ: ›« Ê—… „Ê—œ Œœ„… («·‘Õ‰ √Ê «·Ã„«—ﬂ √Ê «· Œ·Ì’) ⁄·Ï ›« Ê—… ‘—«¡ (docs/122): „”Êœ…  ı÷«› ≈·ÌÂ« «· ﬂ«·Ì›° À„ ´ —ÕÌ·ª ÌÊ“¯⁄Â« ⁄·Ï √’‰«› «·›« Ê—… »«·ﬁÌ„… √Ê »«·ﬂ„Ì…° ›Ì—›⁄ „ Ê”ÿ  ﬂ·›… „« »ﬁÌ „‰Â« ›Ì «·„Œ“Ê‰ ÊÌÕ„¯· ‰’Ì» „« »Ì⁄ ⁄·Ï  ﬂ·›… «·„»Ì⁄« ° ÊÌ÷Ì› «·≈Ã„«·Ì ·—’Ìœ „Ê—œ «·Œœ„…. «·ﬁÌœ LANDED_COST.", "[TotalAmount]=[ChargesAmount]+[Tax]", "«·≈Ã„«·Ì = «· ﬂ«·Ì› + «·÷—Ì»…"
End Sub

Private Sub CreateTable_LandedCostCharges()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "LandedCostCharges") Then Exit Sub
    AddField tdf, "ChargeID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "LandedCostID", "LONG", 0, True, "", _
             "", "", "«·„” ‰œ", ""
    AddField tdf, "ChargeType", "TEXT", 10, True, "", _
             "In (""FREIGHT"",""CUSTOMS"",""CLEARANCE"",""INSURANCE"",""OTHER"")", "«·‰Ê⁄: ‘Õ‰ √Ê Ã„«—ﬂ √Ê  Œ·Ì’ √Ê  √„Ì‰ √Ê √Œ—Ï", "‰Ê⁄ «· ﬂ·›…", ""
    AddField tdf, "Description", "TEXT", 100, False, "", _
             "", "", "«·»Ì«‰", ""
    AddField tdf, "ForeignAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„»·€ »⁄„·… «·„” ‰œ", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "„»·€ «· ﬂ·›… √ﬂ»— „‰ ’›—", "«·„»·€", ""
    AddIndex tdf, "PrimaryKey", "ChargeID", True, True, False
    AddIndex tdf, "IX_LandedCostID", "LandedCostID", False, False, False
    EndTable tdf, "»‰Êœ  ﬂ«·Ì› «·«” Ì—«œ: »‰œ  ﬂ·›… ›Ì „” ‰œ  ﬂ«·Ì› «·«” Ì—«œ (docs/122): ‘Õ‰ √Ê Ã„«—ﬂ √Ê  Œ·Ì’ √Ê  √„Ì‰ √Ê €Ì—Â«° »⁄„·… «·„” ‰œ Ê»⁄„·… «·»—‰«„Ã.", "", ""
End Sub

Private Sub CreateTable_LandedCostLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "LandedCostLines") Then Exit Sub
    AddField tdf, "LineID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "LandedCostID", "LONG", 0, True, "", _
             "", "", "«·„” ‰œ", ""
    AddField tdf, "LineNumber", "INT", 0, True, "", _
             "", "", "—ﬁ„ «·”ÿ—", ""
    AddField tdf, "PurchaseDetailID", "LONG", 0, False, "", _
             "", "", "”ÿ— ›« Ê—… «·‘—«¡", "»œÊ‰ ⁄·«ﬁ…"
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "«·’‰›", "»œÊ‰ ⁄·«ﬁ…: Õœ «·›Â«—” ›Ì ÃœÊ· «·√’‰«›"
    AddField tdf, "Pieces", "QTY", 0, True, "0", _
             "", "", "«·ﬁÿ⁄ «·„‘ —«…", ""
    AddField tdf, "LineValue", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "ﬁÌ„… «·”ÿ—", ""
    AddField tdf, "Allocated", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "‰’Ì» «·”ÿ—", ""
    AddField tdf, "OnHandQty", "QTY", 0, True, "0", _
             "", "", "«·—’Ìœ ÌÊ„ «· —ÕÌ·", ""
    AddField tdf, "StockPart", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "‰’Ì» «·„Œ“Ê‰", ""
    AddField tdf, "CostPart", "MONEY", 0, True, "0", _
             "", "", "‰’Ì»  ﬂ·›… «·„»Ì⁄« ", ""
    AddField tdf, "AvgBefore", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "„ Ê”ÿ «· ﬂ·›… ﬁ»·", ""
    AddField tdf, "AvgAfter", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "„ Ê”ÿ «· ﬂ·›… »⁄œ", ""
    AddIndex tdf, "PrimaryKey", "LineID", True, True, False
    AddIndex tdf, "IX_LandedCostID", "LandedCostID", False, False, False
    EndTable tdf, " Ê“Ì⁄  ﬂ«·Ì› «·«” Ì—«œ: ‰’Ì» ﬂ· ”ÿ— „‰ √”ÿ— ›« Ê—… «·‘—«¡ (√’‰«›   «»⁄ «·„Œ“Ê‰) „‰ «· ﬂ«·Ì› (docs/122): ÌıÕ”» ›Ì «·„”Êœ… ··⁄—÷ ÊÌıÀ»  ⁄‰œ «· —ÕÌ· „⁄ «·—’Ìœ ÌÊ„Â« Ê„ Ê”ÿ «· ﬂ·›… ﬁ»·Â Ê»⁄œÂ∫ ‰’Ì» «·—’Ìœ ÌœŒ· «·„Œ“Ê‰ Ê‰’Ì» „« »Ì⁄ ÌœŒ·  ﬂ·›… «·„»Ì⁄« .", "", ""
End Sub

Private Sub CreateTable_ProductComponents()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "ProductComponents") Then Exit Sub
    AddField tdf, "ComponentLineID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "«·’‰› «·„Ã„Û¯⁄", "»œÊ‰ ⁄·«ﬁ…: Õœ «·›Â«—” ›Ì ÃœÊ· «·√’‰«›"
    AddField tdf, "ComponentID", "LONG", 0, True, "", _
             "", "", "«·„ﬂÊ¯‰", "’‰› Ì «»⁄ «·„Œ“Ê‰∫ »œÊ‰ ⁄·«ﬁ…: Õœ «·›Â«—” ›Ì ÃœÊ· «·√’‰«›"
    AddField tdf, "Quantity", "QTY", 0, True, "0", _
             ">0", "ﬂ„Ì… «·„ﬂÊ¯‰ √ﬂ»— „‰ ’›—", "«·ﬂ„Ì… ·ﬁÿ⁄… Ê«Õœ…", "»«·ÊÕœ… «·’€—Ï ··„ﬂÊ¯‰° Ê ﬁ»· «·ﬂ”Ê— (ﬂÌ·Ê° „ —)"
    AddField tdf, "Notes", "TEXT", 100, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddIndex tdf, "PrimaryKey", "ComponentLineID", True, True, False
    AddIndex tdf, "UX_ProductID_ComponentID", "ProductID,ComponentID", False, True, False
    EndTable tdf, "„ﬂÊ‰«  «·√’‰«›: ﬁ«∆„… „ﬂÊ‰«  «·’‰› «·„Ã„Û¯⁄ √Ê «·„’‰Û¯⁄ (docs/123): ﬂ· „ﬂÊ¯‰ Êﬂ„Ì Â ·ﬁÿ⁄… Ê«Õœ… „‰ «·’‰› »«·ÊÕœ… «·’€—Ï. √„— «· Ã„Ì⁄ Ì’—› «·„ﬂÊ‰«  »Â–Â «·ﬂ„Ì«  ÊÌ” ·„ «·’‰› »„Ã„Ê⁄  ﬂ·› Â«.", "", ""
End Sub

Private Sub CreateTable_AssemblyOrders()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "AssemblyOrders") Then Exit Sub
    AddField tdf, "AssemblyID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "AssemblyNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·√„—", ""
    AddField tdf, "AssemblyDate", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·√„— («· —ÕÌ·)", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "«·’‰› «·„Ã„Û¯⁄", "»œÊ‰ ⁄·«ﬁ…: Õœ «·›Â«—” ›Ì ÃœÊ· «·√’‰«› (Õ—ﬂ« Â  Õ„ÌÂ „‰ «·Õ–›)"
    AddField tdf, "Quantity", "QTY", 0, True, "0", _
             ">0", "«·ﬂ„Ì… «·„ÿ·Ê»  Ã„Ì⁄Â« √ﬂ»— „‰ ’›—", "«·ﬂ„Ì… «·„Ã„Û¯⁄…", ""
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "«·„Œ“‰", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""POSTED"")", "«·Õ«·…: „”Êœ… √Ê „ı—ÕÛ¯·", "«·Õ«·…", ""
    AddField tdf, "ComponentsCost", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", " ﬂ·›… «·„ﬂÊ‰« ", "„Ã„Ê⁄  ﬂ·›… «·„ﬂÊ‰«  «·„’—Ê›… ÌÊ„ «· —ÕÌ·"
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", " ﬂ·›… «·ﬁÿ⁄…", " ﬂ·›… «·„ﬂÊ‰«  / «·ﬂ„Ì… (4 „‰«“·):  ﬂ·›… «” ·«„ «·’‰›"
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "«·„ÊŸ›", "»œÊ‰ ⁄·«ﬁ…"
    AddField tdf, "PostedAt", "DATETIME", 0, False, "", _
             "", "", " «—ÌŒ «· —ÕÌ·", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "AssemblyID", True, True, False
    AddIndex tdf, "UX_AssemblyNumber", "AssemblyNumber", False, True, False
    AddIndex tdf, "IX_ProductID", "ProductID", False, False, False
    AddIndex tdf, "IX_AssemblyDate", "AssemblyDate", False, False, False
    EndTable tdf, "√Ê«„— «· Ã„Ì⁄: √„—  Ã„Ì⁄ √Ê  ’‰Ì⁄ »”Ìÿ (docs/123): „”Êœ… ·’‰› Êﬂ„Ì… Ê„Œ“‰° √”ÿ—Â« „‰ ﬁ«∆„… „ﬂÊ‰« Â∫ ´«· —ÕÌ·ª Ì’—› «·„ﬂÊ‰«  „‰ «·„Œ“‰ »„ Ê”ÿ  ﬂ·› Â« ÊÌ” ·„ «·’‰› ›ÌÂ »„Ã„Ê⁄Â«° › »ﬁÏ ﬁÌ„… «·„Œ“‰ ﬂ„« ÂÌ Ê·« ﬁÌœ ·Â.", "", ""
End Sub

Private Sub CreateTable_AssemblyLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "AssemblyLines") Then Exit Sub
    AddField tdf, "LineID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "AssemblyID", "LONG", 0, True, "", _
             "", "", "«·√„—", ""
    AddField tdf, "LineNumber", "INT", 0, True, "", _
             "", "", "—ﬁ„ «·”ÿ—", ""
    AddField tdf, "ComponentID", "LONG", 0, True, "", _
             "", "", "«·„ﬂÊ¯‰", "»œÊ‰ ⁄·«ﬁ…: Õœ «·›Â«—” ›Ì ÃœÊ· «·√’‰«›"
    AddField tdf, "QtyPer", "QTY", 0, True, "0", _
             "", "", "«·ﬂ„Ì… ·ﬁÿ⁄… Ê«Õœ…", ""
    AddField tdf, "Quantity", "QTY", 0, True, "0", _
             "", "", "«·ﬂ„Ì… «·„’—Ê›…", ""
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "„ Ê”ÿ «· ﬂ·›… ÌÊ„ «· —ÕÌ·", ""
    AddField tdf, "LineCost", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", " ﬂ·›… «·”ÿ—", ""
    AddIndex tdf, "PrimaryKey", "LineID", True, True, False
    AddIndex tdf, "IX_AssemblyID", "AssemblyID", False, False, False
    EndTable tdf, "„ﬂÊ‰«  √„— «· Ã„Ì⁄: «·„ﬂÊ‰«  «· Ì Ì’—›Â« √„— «· Ã„Ì⁄ (docs/123):  ı»‰Ï „‰ ﬁ«∆„… „ﬂÊ‰«  «·’‰› „« œ«„ «·√„— „”Êœ…° Ê ıÀ»  ⁄‰œ «· —ÕÌ· »„ Ê”ÿ  ﬂ·›… ﬂ· „ﬂÊ¯‰ ÌÊ„Â«.", "", ""
End Sub

Private Sub CreateTable_EmployeeDocuments()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "EmployeeDocuments") Then Exit Sub
    AddField tdf, "DocumentID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", "»œÊ‰ ⁄·«ﬁ…: Ìı»ﬁÌ ›Â«—” ÃœÊ· «·„ÊŸ›Ì‰ (28 „‰ 32) ··ÊÕœ«  «· «·Ì…"
    AddField tdf, "DocType", "TEXT", 15, True, "", _
             "In (""IQAMA"",""NATIONAL_ID"",""PASSPORT"",""WORK_PERMIT"",""HEALTH_CARD"",""DRIVING"",""OTHER"")", "«·‰Ê⁄: ≈ﬁ«„…° ÂÊÌ… Êÿ‰Ì…° ÃÊ«“ ”›—° —Œ’… ⁄„·° ‘Â«œ… ’ÕÌ…° —Œ’… ﬁÌ«œ…° √Œ—Ï", "‰Ê⁄ «·ÊÀÌﬁ…", ""
    AddField tdf, "DocNumber", "TEXT", 30, True, "", _
             "", "", "—ﬁ„ «·ÊÀÌﬁ…", ""
    AddField tdf, "IssueDate", "DATE", 0, False, "", _
             "", "", " «—ÌŒ «·≈’œ«—", ""
    AddField tdf, "ExpiryDate", "DATE", 0, False, "", _
             "", "", " «—ÌŒ «·«‰ Â«¡", "›«—€ = ·«  ‰ ÂÌ"
    AddField tdf, "IssuePlace", "TEXT", 50, False, "", _
             "", "", "ÃÂ… «·≈’œ«—", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "DocumentID", True, True, False
    AddIndex tdf, "UX_EmployeeID_DocType_DocNumber", "EmployeeID,DocType,DocNumber", False, True, False
    AddIndex tdf, "IX_ExpiryDate", "ExpiryDate", False, False, False
    EndTable tdf, "ÊÀ«∆ﬁ «·„ÊŸ›Ì‰: ÂÊÌ… «·„ÊŸ› √Ê ≈ﬁ«„ Â √Ê ÃÊ«“Â √Ê —Œ’Â (docs/124): «·—ﬁ„ Ê «—ÌŒ «·≈’œ«— Ê«·«‰ Â«¡° ÊÌ‰»¯Â «·»—‰«„Ã ﬁ»· «‰ Â«∆Â« »√Ì«„ «· ‰»ÌÂ ›Ì «·≈⁄œ«œ« .", "", ""
End Sub

Private Sub CreateTable_EmployeeContracts()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "EmployeeContracts") Then Exit Sub
    AddField tdf, "ContractID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "ContractNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·⁄ﬁœ", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", "»œÊ‰ ⁄·«ﬁ…: Ìı»ﬁÌ ›Â«—” ÃœÊ· «·„ÊŸ›Ì‰ (28 „‰ 32) ··ÊÕœ«  «· «·Ì…"
    AddField tdf, "ContractType", "TEXT", 10, True, """FIXED""", _
             "In (""FIXED"",""OPEN"")", "FIXED = „Õœœ «·„œ…° OPEN = €Ì— „Õœœ «·„œ…", "‰Ê⁄ «·⁄ﬁœ", ""
    AddField tdf, "StartDate", "DATE", 0, True, "Date()", _
             "", "", "»œ«Ì… «·⁄ﬁœ", ""
    AddField tdf, "EndDate", "DATE", 0, False, "", _
             "", "", "‰Â«Ì… «·⁄ﬁœ", "·«“„… ··⁄ﬁœ „Õœœ «·„œ…"
    AddField tdf, "ProbationDays", "INT", 0, True, "90", _
             ">=0 And <=365", "„‰ 0 ≈·Ï 365 ÌÊ„«", "› —… «· Ã—»… (√Ì«„)", ""
    AddField tdf, "JobTitle", "TEXT", 50, False, "", _
             "", "", "«·„”„Ï «·ÊŸÌ›Ì", ""
    AddField tdf, "BasicSalary", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·—« » «·√”«”Ì", ""
    AddField tdf, "HousingAllowance", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "»œ· «·”ﬂ‰", ""
    AddField tdf, "TransportAllowance", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "»œ· «·‰ﬁ·", ""
    AddField tdf, "OtherAllowance", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "»œ·«  √Œ—Ï", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""ACTIVE"",""ENDED"")", "«·Õ«·…: „”Êœ… √Ê ”«—Ì √Ê „‰ ÂÚ", "«·Õ«·…", ""
    AddField tdf, "ActivatedAt", "DATETIME", 0, False, "", _
             "", "", " «—ÌŒ «· ›⁄Ì·", ""
    AddField tdf, "EndedOn", "DATE", 0, False, "", _
             "", "", " «—ÌŒ ≈‰Â«¡ «·⁄ﬁœ", ""
    AddField tdf, "EndReason", "TEXT", 100, False, "", _
             "", "", "”»» «·≈‰Â«¡", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "RecordedBy", "LONG", 0, False, "", _
             "", "", "”Ã¯·Â", "»œÊ‰ ⁄·«ﬁ…"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "ContractID", True, True, False
    AddIndex tdf, "UX_ContractNumber", "ContractNumber", False, True, False
    AddIndex tdf, "IX_EmployeeID", "EmployeeID", False, False, False
    EndTable tdf, "⁄ﬁÊœ «·„ÊŸ›Ì‰: ⁄ﬁœ ⁄„· «·„ÊŸ› (docs/124): „Õœœ «·„œ… √Ê €Ì— „Õœœ° »œ«Ì Â Ê‰Â«Ì Â Ê› —… «· Ã—»… Ê«·„”„Ï Ê«·—« » Ê«·»œ·« . «·„”Êœ…  ı›⁄Û¯· ›Ì’»Õ «·⁄ﬁœ ”«—Ì«° ÊÌı‰ﬁ· —« »Â Ê»œ·« Â ≈·Ï »Ì«‰«  «·„ÊŸ› („”Ì— «·—Ê« »)° ÊÌ‰ ÂÌ «·⁄ﬁœ «·”«—Ì ﬁ»·Â ( ÃœÌœ)∫ À„ Ìı‰ÂÏ «·⁄ﬁœ » «—ÌŒ Ê”»».", "", ""
End Sub

Private Sub CreateTable_Attendance()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Attendance") Then Exit Sub
    AddField tdf, "AttendanceID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", "»œÊ‰ ⁄·«ﬁ…: Ìı»ﬁÌ ›Â«—” ÃœÊ· «·„ÊŸ›Ì‰ (28 „‰ 32) ··ÊÕœ«  «· «·Ì…"
    AddField tdf, "WorkDate", "DATE", 0, True, "Date()", _
             "", "", "«·ÌÊ„", ""
    AddField tdf, "Status", "TEXT", 10, True, """PRESENT""", _
             "In (""PRESENT"",""ABSENT"",""LEAVE"")", "«·Õ«·…: Õ«÷— √Ê €«∆» √Ê ≈Ã«“…", "Õ«·… «·ÌÊ„", ""
    AddField tdf, "CheckIn", "DATETIME", 0, False, "", _
             "", "", "Êﬁ  «·Õ÷Ê—", ""
    AddField tdf, "CheckOut", "DATETIME", 0, False, "", _
             "", "", "Êﬁ  «·«‰’—«›", ""
    AddField tdf, "WorkedMinutes", "INT", 0, True, "0", _
             "", "", "œﬁ«∆ﬁ «·⁄„·", ""
    AddField tdf, "LateMinutes", "INT", 0, True, "0", _
             "", "", "œﬁ«∆ﬁ «· √ŒÌ—", ""
    AddField tdf, "EarlyMinutes", "INT", 0, True, "0", _
             "", "", "œﬁ«∆ﬁ «·«‰’—«› «·„»ﬂ—", ""
    AddField tdf, "OvertimeMinutes", "INT", 0, True, "0", _
             "", "", "œﬁ«∆ﬁ «·⁄„· «·≈÷«›Ì", ""
    AddField tdf, "Source", "TEXT", 10, True, """MANUAL""", _
             "In (""SELF"",""MANUAL"")", "SELF = «·„ÊŸ› »‰›”Â° MANUAL = „”ƒÊ· «·„Ê«—œ «·»‘—Ì…", "ÿ—Ìﬁ… «· ”ÃÌ·", ""
    AddField tdf, "Notes", "TEXT", 100, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "RecordedBy", "LONG", 0, False, "", _
             "", "", "”Ã¯·Â", "»œÊ‰ ⁄·«ﬁ…"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "AttendanceID", True, True, False
    AddIndex tdf, "UX_EmployeeID_WorkDate", "EmployeeID,WorkDate", False, True, False
    AddIndex tdf, "IX_WorkDate", "WorkDate", False, False, False
    EndTable tdf, "«·Õ÷Ê— Ê«·«‰’—«›: ÌÊ„ ⁄„· «·„ÊŸ› (docs/124): Õ«÷— »Êﬁ Ì «·Õ÷Ê— Ê«·«‰’—«›° √Ê €«∆»° √Ê ≈Ã«“…. œﬁ«∆ﬁ «·⁄„· Ê«· √ŒÌ— Ê«·«‰’—«› «·„»ﬂ— Ê«·⁄„· «·≈÷«›Ì  ıÕ”» ⁄‰œ «·Õ›Ÿ „‰ «·œÊ«„ Ê”„«Õ «· √ŒÌ— ›Ì «·≈⁄œ«œ« . ”Ã· Ê«Õœ ··„ÊŸ› ›Ì «·ÌÊ„.", "", ""
End Sub

Private Sub CreateTable_ApprovalRules()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "ApprovalRules") Then Exit Sub
    AddField tdf, "RuleID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "DocType", "TEXT", 15, True, "", _
             "In (""PURCHASE_ORDER"",""DISCOUNT"",""EXPENSE"")", "«·‰Ê⁄: √„— ‘—«¡° √Ê Œ’„° √Ê „’—Ê›", "‰Ê⁄ «·ÿ·»", ""
    AddField tdf, "LevelNo", "INT", 0, True, "1", _
             ">=1 And <=9", "«·„” ÊÏ „‰ 1 ≈·Ï 9", "«·„” ÊÏ", ""
    AddField tdf, "MinAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "Ì·“„ „‰ „»·€", "«·„” ÊÏ Ì·“„ «·ÿ·» «·–Ì „»·€Â ·« Ìﬁ· ⁄‰ Â–« «·Õœ (··Œ’„: ﬁÌ„… «·Œ’„)"
    AddField tdf, "RoleID", "LONG", 0, True, "", _
             "", "", "œÊ— «·„⁄ „ˆœ", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddField tdf, "Notes", "TEXT", 100, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "RuleID", True, True, False
    AddIndex tdf, "UX_DocType_LevelNo", "DocType,LevelNo", False, True, False
    EndTable tdf, "„” ÊÌ«  «·«⁄ „«œ: „” ÊÌ«  «⁄ „«œ ﬂ· ‰Ê⁄ (docs/125): √„— «·‘—«¡° Ê«·Œ’„ ›Êﬁ Õœ «·„” Œœ„° Ê«·„’—Ê›. Ì·“„ «·„” ÊÏ ÿ·»« „»·€Â ·« Ìﬁ· ⁄‰ ÕœÂ° ÊÌ⁄ „œÂ „” Œœ„ „‰ œÊ—Â∫ Ê ı⁄ „œ «·„” ÊÌ«  «··«“„… » — Ì» —ﬁ„Â«.", "", ""
End Sub

Private Sub CreateTable_ApprovalRequests()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "ApprovalRequests") Then Exit Sub
    AddField tdf, "RequestID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "RequestNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·ÿ·»", ""
    AddField tdf, "DocType", "TEXT", 15, True, "", _
             "In (""PURCHASE_ORDER"",""DISCOUNT"",""EXPENSE"")", "«·‰Ê⁄: √„— ‘—«¡° √Ê Œ’„° √Ê „’—Ê›", "‰Ê⁄ «·ÿ·»", ""
    AddField tdf, "DocID", "LONG", 0, False, "", _
             "", "", "«·„” ‰œ", "√„— «·‘—«¡ (PurchaseOrderID)∫ ›«—€ ··Œ’„ Ê«·„’—Ê›° ›«·„” ‰œ ·„ ÌıÕ›Ÿ »⁄œ"
    AddField tdf, "DocNumber", "TEXT", 20, False, "", _
             "", "", "—ﬁ„ «·„” ‰œ", "—ﬁ„ √„— «·‘—«¡"
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„»·€", "„»·€ √„— «·‘—«¡ √Ê «·„’—Ê›° √Ê ﬁÌ„… «·Œ’„"
    AddField tdf, "DiscountPercent", "RATE", 0, True, "0", _
             ">=0 And <=1", "„‰ 0 ≈·Ï 100%", "‰”»… «·Œ’„", ""
    AddField tdf, "CustomerID", "LONG", 0, False, "", _
             "", "", "«·⁄„Ì·", "»œÊ‰ ⁄·«ﬁ…∫ ··Œ’„° ›«—€ = √Ì ⁄„Ì·"
    AddField tdf, "ExpenseTypeID", "LONG", 0, False, "", _
             "", "", "‰Ê⁄ «·„’—Ê›", "»œÊ‰ ⁄·«ﬁ…∫ ··„’—Ê›"
    AddField tdf, "Description", "TEXT", 255, False, "", _
             "", "", "«·»Ì«‰", ""
    AddField tdf, "Status", "TEXT", 10, True, """PENDING""", _
             "In (""PENDING"",""APPROVED"",""REJECTED"",""CANCELLED"",""USED"")", "«·Õ«·…: „⁄·¯ﬁ° „⁄ „œ° „—›Ê÷° „·€Ï° „” ⁄„·", "«·Õ«·…", ""
    AddField tdf, "CurrentLevel", "INT", 0, True, "1", _
             "", "", "«·„” ÊÏ «·Õ«·Ì (0 = »·« «‰ Ÿ«—)", ""
    AddField tdf, "LevelCount", "INT", 0, True, "1", _
             "", "", "⁄œœ «·„” ÊÌ« ", ""
    AddField tdf, "RequestedBy", "LONG", 0, True, "", _
             "", "", "’«Õ» «·ÿ·»", "»œÊ‰ ⁄·«ﬁ…: Õœ ›Â«—” ÃœÊ· «·„ÊŸ›Ì‰"
    AddField tdf, "RequestedAt", "DATETIME", 0, True, "Now()", _
             "", "", "Êﬁ  «·ÿ·»", ""
    AddField tdf, "DecidedAt", "DATETIME", 0, False, "", _
             "", "", "Êﬁ  «·ﬁ—«— «·√ŒÌ—", ""
    AddField tdf, "UsedDocNumber", "TEXT", 20, False, "", _
             "", "", "«” ı⁄„· ›Ì", "—ﬁ„ «·›« Ê—… √Ê «·”‰œ √Ê √„— «·‘—«¡ «·–Ì «” ⁄„· «·«⁄ „«œ"
    AddField tdf, "UsedAt", "DATETIME", 0, False, "", _
             "", "", "Êﬁ  «·«” ⁄„«·", ""
    AddIndex tdf, "PrimaryKey", "RequestID", True, True, False
    AddIndex tdf, "UX_RequestNumber", "RequestNumber", False, True, False
    AddIndex tdf, "IX_Status", "Status", False, False, False
    AddIndex tdf, "IX_RequestedBy", "RequestedBy", False, False, False
    EndTable tdf, "ÿ·»«  «·«⁄ „«œ: ÿ·» «⁄ „«œ (docs/125) Ì‰‘∆Â «·»—‰«„Ã ÕÌ‰ ÌÕ «Ã √„— «·‘—«¡ √Ê «·Œ’„ √Ê «·„’—Ê› «⁄ „«œ«: „⁄·¯ﬁ Õ Ï  ⁄ „œÂ «·„” ÊÌ«  «··«“„… »«· — Ì» ›Ì’»Õ „⁄ „œ«° √Ê Ì—›÷Â √ÕœÂ«° √Ê Ì·€ÌÂ ’«Õ»Â∫ Ê«·„⁄ „œ Ìı” ⁄„· „—… Ê«Õœ… ›Ì «·„” ‰œ «·–Ì ÿı·» ·Â.", "", ""
End Sub

Private Sub CreateTable_ApprovalSteps()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "ApprovalSteps") Then Exit Sub
    AddField tdf, "StepID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "RequestID", "LONG", 0, True, "", _
             "", "", "«·ÿ·»", ""
    AddField tdf, "LevelNo", "INT", 0, True, "1", _
             "", "", "«·„” ÊÏ", ""
    AddField tdf, "RoleID", "LONG", 0, True, "", _
             "", "", "œÊ— «·„⁄ „ˆœ", ""
    AddField tdf, "Decision", "TEXT", 10, True, """PENDING""", _
             "In (""PENDING"",""APPROVED"",""REJECTED"")", "«·ﬁ—«—: „⁄·¯ﬁ° „⁄ „œ° „—›Ê÷", "«·ﬁ—«—", ""
    AddField tdf, "DecidedBy", "LONG", 0, False, "", _
             "", "", "ﬁ——Â", "»œÊ‰ ⁄·«ﬁ…"
    AddField tdf, "DecidedAt", "DATETIME", 0, False, "", _
             "", "", "Êﬁ  «·ﬁ—«—", ""
    AddField tdf, "Comment", "TEXT", 255, False, "", _
             "", "", "«· ⁄·Ìﬁ", ""
    AddIndex tdf, "PrimaryKey", "StepID", True, True, False
    AddIndex tdf, "UX_RequestID_LevelNo", "RequestID,LevelNo", False, True, False
    EndTable tdf, "„” ÊÌ«  ÿ·» «·«⁄ „«œ: „” ÊÌ«  ÿ·» «·«⁄ „«œ «··«“„… ÌÊ„ «·ÿ·» (docs/125)° »œÊ— ﬂ· „” ÊÏ Êﬁ—«—Â: „⁄·¯ﬁ √Ê „⁄ „œ √Ê „—›Ê÷° Ê„‰ ﬁ——Â Ê„ Ï Ê ⁄·ÌﬁÂ.", "", ""
End Sub

Private Sub CreateTable_Attachments()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Attachments") Then Exit Sub
    AddField tdf, "AttachmentID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "DocType", "TEXT", 15, True, "", _
             "In (""PURCHASE"",""SALE"",""PURCHASE_ORDER"",""EXPENSE"",""CASH_VOUCHER"",""CHEQUE"",""MANUAL_ENTRY"",""ASSET"",""CONTRACT"",""EMPLOYEE"",""CUSTOMER"",""SUPPLIER"")", "‰Ê⁄ «·„” ‰œ €Ì— „⁄—Ê›", "‰Ê⁄ «·„” ‰œ", ""
    AddField tdf, "DocID", "LONG", 0, True, "", _
             "", "", "«·„” ‰œ", "«·—ﬁ„ «·œ«Œ·Ì ··„” ‰œ √Ê «·”Ã· ›Ì ÃœÊ·Â∫ »œÊ‰ ⁄·«ﬁ… (√ﬂÀ— „‰ ÃœÊ·)"
    AddField tdf, "DocNumber", "TEXT", 30, False, "", _
             "", "", "—ﬁ„ «·„” ‰œ", "—ﬁ„ «·„” ‰œ ÌÊ„ «·≈—›«ﬁ∫ ›«—€ ··⁄„Ì· Ê«·„Ê—œ Ê«·„ÊŸ› (ÌŸÂ— «”„Â)"
    AddField tdf, "FileName", "TEXT", 255, True, "", _
             "", "", "«”„ «·„·›", ""
    AddField tdf, "FileExt", "TEXT", 10, True, "", _
             "", "", "«„ œ«œ «·„·›", ""
    AddField tdf, "FileSize", "LONG", 0, True, "0", _
             ">0", "«·„·› ›«—€", "ÕÃ„ «·„·› (»«Ì )", ""
    AddField tdf, "FileData", "MEMO", 0, False, "", _
             "", "", "„Õ ÊÏ «·„·›", ""
    AddField tdf, "Description", "TEXT", 255, False, "", _
             "", "", "«·Ê’›", ""
    AddField tdf, "CreatedBy", "LONG", 0, True, "", _
             "", "", "√÷«›Â", "»œÊ‰ ⁄·«ﬁ…: Õœ ›Â«—” ÃœÊ· «·„ÊŸ›Ì‰"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "Êﬁ  «·≈—›«ﬁ", ""
    AddIndex tdf, "PrimaryKey", "AttachmentID", True, True, False
    AddIndex tdf, "IX_DocType_DocID", "DocType,DocID", False, False, False
    AddIndex tdf, "IX_CreatedAt", "CreatedAt", False, False, False
    EndTable tdf, "«·„—›ﬁ« : „·› „—›ﬁ »„” ‰œ √Ê ”Ã· (docs/126): ’Ê—… ›« Ê—… «·„Ê—œ° Ê«·⁄ﬁœ° Ê«·‘Ìﬂ... ÌıÕ›Ÿ œ«Œ· ﬁ«⁄œ… «·»Ì«‰«  ‰’¯« » —„Ì“ Base64 ›Ì—«Â Access Ê«·ÊÌ» ÊSQL Server „⁄«∫ »‰Ê⁄ «·„” ‰œ Ê—ﬁ„Â «·œ«Œ·Ì° Ê »ﬁÏ »⁄œ Õ–› «·„” ‰œ »—ﬁ„Â «·„Õ›ÊŸ.", "", ""
End Sub

Private Sub CreateTable_MessageTemplates()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "MessageTemplates") Then Exit Sub
    AddField tdf, "MessageKind", "TEXT", 20, True, "", _
             "In (""INVOICE"",""REMINDER"",""ORDER_READY"")", "‰Ê⁄ «·—”«·… €Ì— „⁄—Ê›", "‰Ê⁄ «·—”«·…", ""
    AddField tdf, "TemplateText", "TEXT", 255, True, "", _
             "", "", "‰’ «·ﬁ«·»", ""
    AddIndex tdf, "PrimaryKey", "MessageKind", True, True, False
    EndTable tdf, "ﬁÊ«·» «·—”«∆·: ‰’ ﬂ· ‰Ê⁄ „‰ —”«∆· «·⁄„·«¡ (docs/127) »«·—„Ê“ {CUSTOMER} Ê{STORE} Ê{NUMBER} Ê{DATE} Ê{AMOUNT} Ê{BALANCE} Ê{CURRENCY}∫ Ì€Ì¯—Â „‰ Ì„·ﬂ ’·«ÕÌ… «·≈⁄œ«œ« .", "", ""
End Sub

Private Sub CreateTable_Messages()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Messages") Then Exit Sub
    AddField tdf, "MessageID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "MessageKind", "TEXT", 20, True, "", _
             "In (""INVOICE"",""REMINDER"",""ORDER_READY"",""CUSTOM"")", "‰Ê⁄ «·—”«·… €Ì— „⁄—Ê›", "‰Ê⁄ «·—”«·…", ""
    AddField tdf, "Channel", "TEXT", 10, True, "", _
             "In (""SMS"",""WHATSAPP"")", "«·ﬁ‰«…: SMS √Ê WHATSAPP", "«·ﬁ‰«…", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "", _
             "", "", "«·⁄„Ì·", ""
    AddField tdf, "DocID", "LONG", 0, False, "", _
             "", "", "«·„” ‰œ", "«·›« Ê—… √Ê «·ÿ·»Ì…∫ »œÊ‰ ⁄·«ﬁ… (ÃœÊ·«‰)∫ ›«—€ ·· –ﬂÌ— Ê«·—”«·… «·Õ—…"
    AddField tdf, "DocNumber", "TEXT", 30, False, "", _
             "", "", "—ﬁ„ «·„” ‰œ", ""
    AddField tdf, "Phone", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·ÃÊ«·", "√—ﬁ«„ ›ﬁÿ »„› «Õ «·œÊ·…° „À· 9665xxxxxxxx"
    AddField tdf, "MessageText", "MEMO", 0, False, "", _
             "", "", "‰’ «·—”«·…", ""
    AddField tdf, "Status", "TEXT", 10, True, """PENDING""", _
             "In (""PENDING"",""SENT"",""FAILED"",""CANCELLED"")", "«·Õ«·… €Ì— „⁄—Ê›…", "«·Õ«·…", ""
    AddField tdf, "Attempts", "INT", 0, True, "0", _
             "", "", "„Õ«Ê·«  «·≈—”«·", ""
    AddField tdf, "LastError", "TEXT", 255, False, "", _
             "", "", "¬Œ— Œÿ√", ""
    AddField tdf, "CreatedBy", "LONG", 0, True, "", _
             "", "", "√÷«›Â«", "»œÊ‰ ⁄·«ﬁ…: Õœ ›Â«—” ÃœÊ· «·„ÊŸ›Ì‰"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", "Êﬁ  «·≈÷«›…", ""
    AddField tdf, "SentBy", "LONG", 0, False, "", _
             "", "", "√—”·Â«", ""
    AddField tdf, "SentAt", "DATETIME", 0, False, "", _
             "", "", "Êﬁ  «·≈—”«·", ""
    AddIndex tdf, "PrimaryKey", "MessageID", True, True, False
    AddIndex tdf, "IX_Status", "Status", False, False, False
    AddIndex tdf, "IX_MessageKind_DocID", "MessageKind,DocID", False, False, False
    AddIndex tdf, "IX_CreatedAt", "CreatedAt", False, False, False
    EndTable tdf, "«·—”«∆·: —”«·… ‰’Ì… √Ê Ê« ”«» ·⁄„Ì· (docs/127): ›« Ê—… »Ì⁄° √Ê  –ﬂÌ— »«·”œ«œ° √Ê Ã«Â“Ì… ÿ·»Ì…° √Ê —”«·… Õ—…∫  ı÷«› »«‰ Ÿ«— «·≈—”«· »‰’Â« «·‰Â«∆Ì Ê—ﬁ„ «·ÃÊ«· «·œÊ·Ì° À„  ı—”· ⁄»— «·»Ê«»… √Ê »—«»ÿ „Õ«œÀ… Ê« ”«»° √Ê  ›‘· › ı⁄«œ° √Ê  ı·€Ï.", "", ""
End Sub

Private Sub CreateTable_SerialRepairs()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SerialRepairs") Then Exit Sub
    AddField tdf, "RepairID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "RepairNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·ÿ·»", ""
    AddField tdf, "SerialID", "LONG", 0, True, "", _
             "", "", "«·—ﬁ„ «· ”·”·Ì", ""
    AddField tdf, "ReceivedDate", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·«” ·«„", ""
    AddField tdf, "Problem", "TEXT", 255, True, "", _
             "", "", "«·⁄ÿ·", ""
    AddField tdf, "InWarranty", "BOOL", 0, False, "False", _
             "", "", "œ«Œ· «·÷„«‰", ""
    AddField tdf, "Status", "TEXT", 10, True, """OPEN""", _
             "In (""OPEN"",""DONE"",""DELIVERED"")", "«·Õ«·…: „› ÊÕ √Ê  „ √Ê ”ı·ˆ¯„", "«·Õ«·…", ""
    AddField tdf, "Result", "TEXT", 255, False, "", _
             "", "", "«·‰ ÌÃ…", ""
    AddField tdf, "Cost", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«· ﬂ·›…", ""
    AddField tdf, "DoneDate", "DATETIME", 0, False, "", _
             "", "", " «—ÌŒ «·≈‰Â«¡", ""
    AddField tdf, "DeliveredDate", "DATETIME", 0, False, "", _
             "", "", " «—ÌŒ «· ”·Ì„", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "«·„ÊŸ›", "»œÊ‰ ⁄·«ﬁ…"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "RepairID", True, True, False
    AddIndex tdf, "UX_RepairNumber", "RepairNumber", False, True, False
    AddIndex tdf, "IX_SerialID", "SerialID", False, False, False
    EndTable tdf, "ÿ·»«  «·’Ì«‰…: ﬁÿ⁄… »—ﬁ„Â« «· ”·”·Ì Ã«¡  ··’Ì«‰… (docs/119): œ«Œ· «·÷„«‰ √Ê Œ«—ÃÂ ÌÊ„ «·«” ·«„° Ê«·⁄ÿ·° À„ «·‰ ÌÃ… Ê«· ﬂ·›… ⁄‰œ «·≈‰Â«¡° À„ «· ”·Ì„ ··⁄„Ì·. «· ﬂ·›… Œ«—Ã «·÷„«‰  ıÕ’Û¯· »›« Ê—… »Ì⁄ ·’‰› Œœ„….", "", ""
End Sub

Private Sub CreateTable_GiftCards()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "GiftCards") Then Exit Sub
    AddField tdf, "GiftCardID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·»ÿ«ﬁ…", ""
    AddField tdf, "CardCode", "TEXT", 20, True, "", _
             "", "", "ﬂÊœ «·»ÿ«ﬁ…", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "", _
             "", "", "⁄„Ì· «·»ÿ«ﬁ…", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "ﬁÌ„… «·»ÿ«ﬁ… ÌÃ» √‰  ﬂÊ‰ √ﬂ»— „‰ ’›—", "ﬁÌ„… «·»ÿ«ﬁ…", ""
    AddField tdf, "HolderName", "TEXT", 100, False, "", _
             "", "", "«”„ ’«Õ» «·»ÿ«ﬁ…", ""
    AddField tdf, "PaymentID", "LONG", 0, False, "", _
             "", "", "”‰œ «·ﬁ»÷", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "«·„ÊŸ›", "»œÊ‰ ⁄·«ﬁ…"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "GiftCardID", True, True, False
    AddIndex tdf, "UX_CardCode", "CardCode", False, True, False
    AddIndex tdf, "UX_CustomerID", "CustomerID", False, True, False
    EndTable tdf, "»ÿ«ﬁ«  «·Âœ«Ì«: »ÿ«ﬁ… ÂœÌ… „”»ﬁ… «·œ›⁄ (docs/118):  ı»«⁄ »”‰œ ﬁ»÷ ‰ﬁœÌ ⁄·Ï ⁄„Ì· Œ«’ »«·»ÿ«ﬁ… («”„Â ﬂÊœ «·»ÿ«ﬁ…)° ›—’ÌœÂ« = «·—’Ìœ «·œ«∆‰ ·–·ﬂ «·⁄„Ì·∫  ı” ⁄„· ›Ì ‰ﬁÿ… «·»Ì⁄ »»Ì⁄ ¬Ã· ⁄·Ï ⁄„Ì· «·»ÿ«ﬁ…° Õ Ï Ì‰›œ —’ÌœÂ«.", "", ""
End Sub

Private Sub CreateTable_SupplierAllocations()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SupplierAllocations") Then Exit Sub
    AddField tdf, "AllocationID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "PaymentID", "LONG", 0, True, "", _
             "", "", "”‰œ «·’—›", ""
    AddField tdf, "PurchaseInvoiceID", "LONG", 0, True, "", _
             "", "", "«·›« Ê—…", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "«·„»·€ ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "«·„»·€", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "AllocationID", True, True, False
    AddIndex tdf, "UX_PaymentID_PurchaseInvoiceID", "PaymentID,PurchaseInvoiceID", False, True, False
    AddIndex tdf, "IX_PurchaseInvoiceID", "PurchaseInvoiceID", False, False, False
    EndTable tdf, "—»ÿ ”‰œ«  «·’—› »›Ê« Ì— «·‘—«¡: ﬂ„ „‰ ”‰œ «·’—› ”œ¯œ ﬂ· ›« Ê—… ‘—«¡ ¬Ã·…. „« ·« Ìı—»ÿ »›« Ê—… Ì”œœ √ﬁœ„ «·›Ê« Ì— «” Õﬁ«ﬁ«.", "", ""
End Sub

Private Sub CreateTable_ExpenseTypes()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "ExpenseTypes") Then Exit Sub
    AddField tdf, "ExpenseTypeID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·‰Ê⁄", ""
    AddField tdf, "ExpenseTypeName", "TEXT", 50, True, "", _
             "", "", "‰Ê⁄ «·„’—Ê›", ""
    AddField tdf, "ExpenseTypeNameEn", "TEXT", 50, False, "", _
             "", "", "«·«”„ »«·≈‰Ã·Ì“Ì…", "ÌŸÂ— ›Ì «·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…"
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddIndex tdf, "PrimaryKey", "ExpenseTypeID", True, True, False
    AddIndex tdf, "UX_ExpenseTypeName", "ExpenseTypeName", False, True, False
    EndTable tdf, "√‰Ê«⁄ «·„’—Ê›« : ﬁ«∆„… À«» … ·√‰Ê«⁄ «·„’—Ê›«  ·÷„«‰ œﬁ… «· ﬁ«—Ì— «·„Ã„¯⁄….", "", ""
End Sub

Private Sub CreateTable_Expenses()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Expenses") Then Exit Sub
    AddField tdf, "ExpenseID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "ExpenseNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·„’—Ê›", ""
    AddField tdf, "ExpenseDate", "DATE", 0, True, "Date()", _
             "", "", " «—ÌŒ «·„’—Ê›", ""
    AddField tdf, "ExpenseTypeID", "LONG", 0, True, "", _
             "", "", "‰Ê⁄ «·„’—Ê›", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "«·„»·€ ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "«·„»·€ ﬁ»· «·÷—Ì»…", ""
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "÷—Ì»… «·„œŒ·« ", "›ﬁÿ ≈–« ﬂ«‰  ·œÏ «·„Õ· ›« Ê—… ÷—Ì»Ì… »«·„’—Ê›"
    AddField tdf, "TotalAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·≈Ã„«·Ì", ""
    AddField tdf, "PaymentMethodID", "LONG", 0, False, "", _
             "", "", "ÿ—Ìﬁ… «·œ›⁄", ""
    AddField tdf, "SupplierInvoiceRef", "TEXT", 30, False, "", _
             "", "", "—ﬁ„ ›« Ê—… «·„’—Ê›", ""
    AddField tdf, "Description", "TEXT", 255, False, "", _
             "", "", "«·Ê’›", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "’ı—› „‰ ’‰œÊﬁ", "«·„’—Ê› «·‰ﬁœÌ ÌŒ—Ã „‰ Â–« «·’‰œÊﬁ∫ ›«—€ = ·„ Ìıœ›⁄ „‰ ’‰œÊﬁ"
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "«·»‰ﬂ", "«·„»·€ «·„ÕÊÛ¯· »‰ﬂÌ« ÌıﬁÌÛ¯œ ›Ì Õ”«» Â–« «·»‰ﬂ"
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "„—ﬂ“ «· ﬂ·›…", ""
    AddField tdf, "RecurringID", "LONG", 0, False, "", _
             "", "", "„‰ „’—Ê› „ ﬂ——", "√‰‘√Â «·»—‰«„Ã „‰ «·„’—Ê› «·„ ﬂ—— » «—ÌŒ «” Õﬁ«ﬁÂ"
    AddField tdf, "CurrencyCode", "TEXT", 3, False, """SAR""", _
             "", "", "«·⁄„·…", "›«—€ = ⁄„·… «·»—‰«„Ã (Settings.CurrencyCode)"
    AddField tdf, "ExchangeRate", "RATE", 0, True, "1", _
             ">0", "«·„⁄«„· ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "„⁄«„· «· ÕÊÌ·", "ﬁÌ„… ÊÕœ… Ê«Õœ… „‰ «·⁄„·… »⁄„·… «·»—‰«„Ã"
    AddField tdf, "ForeignAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„»·€ »«·⁄„·… (»œÊ‰ «·÷—Ì»…)", "«·≈Ã„«·Ì »⁄„·… «·„” ‰œ (0 ··„” ‰œ«  «·ﬁœÌ„…)"
    AddField tdf, "ForeignTax", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·÷—Ì»… »«·⁄„·…", ""
    AddIndex tdf, "PrimaryKey", "ExpenseID", True, True, False
    AddIndex tdf, "UX_ExpenseNumber", "ExpenseNumber", False, True, False
    AddIndex tdf, "IX_ExpenseDate", "ExpenseDate", False, False, False
    EndTable tdf, "«·„’—Ê›« : „’—Ê›«  «·„Õ· «· ‘€Ì·Ì…∫ «·„»·€ »œÊ‰ ÷—Ì»… Ê«·÷—Ì»… „‰›’·… (÷—Ì»… „œŒ·« ).", "[TotalAmount]=[Amount]+[Tax]", "«·≈Ã„«·Ì = «·„»·€ + «·÷—Ì»…"
End Sub

Private Sub CreateTable_RecurringExpenses()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "RecurringExpenses") Then Exit Sub
    AddField tdf, "RecurringID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "RecurringName", "TEXT", 100, True, "", _
             "", "", "«”„ «·„’—Ê›", ""
    AddField tdf, "ExpenseTypeID", "LONG", 0, True, "", _
             "", "", "‰Ê⁄ «·„’—Ê›", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "«·„»·€ ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "«·„»·€ ﬁ»· «·÷—Ì»…", ""
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "÷—Ì»… «·„œŒ·« ", ""
    AddField tdf, "PaymentMethodID", "LONG", 0, True, "", _
             "", "", "ÿ—Ìﬁ… «·œ›⁄", ""
    AddField tdf, "CashBoxID", "LONG", 0, False, "", _
             "", "", "„‰ ’‰œÊﬁ", "··œ›⁄ «·‰ﬁœÌ∫ ›«—€ = ’‰œÊﬁ „‰ Ìı‰‘∆ «·„’—Ê›"
    AddField tdf, "BankID", "LONG", 0, False, "", _
             "", "", "„‰ »‰ﬂ", "·· ÕÊÌ· «·»‰ﬂÌ∫ ›«—€ = «·»‰ﬂ «·«› —«÷Ì"
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "„—ﬂ“ «· ﬂ·›…", ""
    AddField tdf, "Frequency", "TEXT", 10, True, """MONTHLY""", _
             "In (""MONTHLY"",""QUARTERLY"",""YEARLY"")", "MONTHLY = ‘Â—Ì° QUARTERLY = ﬂ· 3 √‘Â—° YEARLY = ”‰ÊÌ", "«· ﬂ—«—", ""
    AddField tdf, "DueDay", "INT", 0, True, "1", _
             "Between 1 And 28", "ÌÊ„ «·«” Õﬁ«ﬁ „‰ 1 ≈·Ï 28", "ÌÊ„ «·«” Õﬁ«ﬁ", ""
    AddField tdf, "StartDate", "DATE", 0, True, "Date()", _
             "", "", "Ì»œ√ „‰", ""
    AddField tdf, "EndDate", "DATE", 0, False, "", _
             "", "", "Ì‰ ÂÌ ›Ì", ""
    AddField tdf, "NextDueDate", "DATE", 0, False, "", _
             "", "", "«·«” Õﬁ«ﬁ «· «·Ì", ""
    AddField tdf, "LastCreatedDate", "DATE", 0, False, "", _
             "", "", "¬Œ— „’—Ê› √ı‰‘∆", ""
    AddField tdf, "Description", "TEXT", 255, False, "", _
             "", "", "«·Ê’›", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "RecurringID", True, True, False
    AddIndex tdf, "UX_RecurringName", "RecurringName", False, True, False
    AddIndex tdf, "IX_NextDueDate", "NextDueDate", False, False, False
    EndTable tdf, "«·„’—Ê›«  «·„ ﬂ——…: „’—Ê› À«»  Ì ﬂ—— («·≈ÌÃ«—° «·ﬂÂ—»«¡° «·«‘ —«ﬂ« ): Ìı‰‘∆ «·»—‰«„Ã «·„’—Ê› ›Ì  «—ÌŒ «” Õﬁ«ﬁÂ° „—… Ê«Õœ… ·ﬂ·  «—ÌŒ.", "", ""
End Sub

Private Sub CreateTable_CashVouchers()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "CashVouchers") Then Exit Sub
    AddField tdf, "CashVoucherID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "VoucherNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·”‰œ", ""
    AddField tdf, "VoucherDate", "DATETIME", 0, True, "Now()", _
             "", "", "«· «—ÌŒ", ""
    AddField tdf, "VoucherType", "TEXT", 10, True, "", _
             "In (""IN"",""OUT"",""TRANSFER"")", "IN = ﬁ»÷° OUT = ’—›° TRANSFER =  ÕÊÌ· »Ì‰ ’‰œÊﬁÌ‰", "‰Ê⁄ «·”‰œ", ""
    AddField tdf, "CashBoxID", "LONG", 0, True, "", _
             "", "", "«·’‰œÊﬁ", "«·ﬁ»÷ ÌœŒ·Â° Ê«·’—› Ê«· ÕÊÌ· ÌŒ—Ã«‰ „‰Â"
    AddField tdf, "ToCashBoxID", "LONG", 0, False, "", _
             "", "", "≈·Ï ’‰œÊﬁ", "·· ÕÊÌ· ›ﬁÿ"
    AddField tdf, "Category", "TEXT", 10, True, """OTHER""", _
             "In (""OTHER"",""OWNER"",""EXPENSE"",""ADVANCE"",""SHORTAGE"",""OVERAGE"",""TRANSFER"",""COMMISSION"")", "«Œ — «·»‰œ „‰ «·ﬁ«∆„…", "«·»‰œ", ""
    AddField tdf, "Amount", "MONEY", 0, True, "0", _
             ">0", "«·„»·€ ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "«·„»·€", ""
    AddField tdf, "PartyName", "TEXT", 100, False, "", _
             "", "", "«·„” ·„ / «·„”·ˆ¯„", ""
    AddField tdf, "Description", "TEXT", 255, False, "", _
             "", "", "«·»Ì«‰", ""
    AddField tdf, "ExpenseID", "LONG", 0, False, "", _
             "", "", "«·„’—Ê› «·„”ÃÛ¯·", "’—› »‰œ „’—Ê› Ì”Ã· „’—Ê›« »‰›” «·„»·€ ›Ì «·„’—Ê›« "
    AddField tdf, "ClosingID", "LONG", 0, False, "", _
             "", "", " ’›Ì… «·ﬂ«‘Ì—", ""
    AddField tdf, "AdvanceEmployeeID", "LONG", 0, False, "", _
             "", "", "«·„ÊŸ› ’«Õ» «·”·›…", "”·›… „ÊŸ› (’—›) √Ê ”œ«œÂ« ‰ﬁœ« (ﬁ»÷)"
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "„—ﬂ“ «· ﬂ·›…", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "«·„ÊŸ›", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddField tdf, "SalesRepID", "LONG", 0, False, "", _
             "", "", "«·„‰œÊ»", "’—› ⁄„Ê·… «·„‰œÊ»"
    AddField tdf, "InTransit", "BOOL", 0, False, "False", _
             "", "", "»«‰ Ÿ«— «·«” ·«„ (ÌœŒ· «·’‰œÊﬁ «·„” ·„ ⁄‰œ  √ﬂÌœ «” ·«„Â)", ""
    AddField tdf, "ReceivedAt", "DATETIME", 0, False, "", _
             "", "", " «—ÌŒ «·«” ·«„", ""
    AddField tdf, "ReceivedByID", "LONG", 0, False, "", _
             "", "", "«” ·„Â", ""
    AddIndex tdf, "PrimaryKey", "CashVoucherID", True, True, False
    AddIndex tdf, "UX_VoucherNumber", "VoucherNumber", False, True, False
    AddIndex tdf, "IX_VoucherDate", "VoucherDate", False, False, False
    AddIndex tdf, "IX_CashBoxID", "CashBoxID", False, False, False
    EndTable tdf, "”‰œ«  «·‰ﬁœÌ…: ﬁ»÷ ‰ﬁœÌ… ·’‰œÊﬁ° √Ê ’—› „‰Â° √Ê  ÕÊÌ· »Ì‰ ’‰œÊﬁÌ‰ (Ê„‰Â«  —ÕÌ· ÌÊ„Ì… «·ﬂ«‘Ì—).", "[VoucherType]<>""TRANSFER"" Or ([ToCashBoxID] Is Not Null And [ToCashBoxID]<>[CashBoxID])", "«· ÕÊÌ· ÌÕ «Ã ’‰œÊﬁ« ¬Œ— €Ì— ’‰œÊﬁ «·’—›"
End Sub

Private Sub CreateTable_CashClosings()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "CashClosings") Then Exit Sub
    AddField tdf, "ClosingID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "ClosingNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «· ’›Ì…", ""
    AddField tdf, "ClosingDate", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «· ’›Ì…", ""
    AddField tdf, "CashBoxID", "LONG", 0, True, "", _
             "", "", "«·’‰œÊﬁ", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "√Ã—«Â«", ""
    AddField tdf, "PeriodStart", "DATETIME", 0, False, "", _
             "", "", "„‰ (¬Œ—  ’›Ì…)", ""
    AddField tdf, "OpeningBalance", "MONEY", 0, True, "0", _
             "", "", "—’Ìœ «·»œ«Ì…", ""
    AddField tdf, "CashIn", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„ﬁ»Ê÷« ", ""
    AddField tdf, "CashOut", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„œ›Ê⁄« ", ""
    AddField tdf, "ExpectedBalance", "MONEY", 0, True, "0", _
             "", "", "«·—’Ìœ «·œ› —Ì", ""
    AddField tdf, "CountedAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·‰ﬁœÌ… «·›⁄·Ì…", ""
    AddField tdf, "Difference", "MONEY", 0, True, "0", _
             "", "", "«·›—ﬁ", "”«·» = ⁄Ã“° „ÊÃ» = “Ì«œ…"
    AddField tdf, "Destination", "TEXT", 10, True, """MAIN""", _
             "In (""MAIN"",""OWNER"",""KEEP"")", "MAIN = «·Œ“Ì‰… «·—∆Ì”Ì…° OWNER =  ”ÊÌ… „⁄ «·„«·ﬂ° KEEP = Ì»ﬁÏ ›Ì «·’‰œÊﬁ", "«· —ÕÌ· ≈·Ï", ""
    AddField tdf, "ToCashBoxID", "LONG", 0, False, "", _
             "", "", "«·Œ“Ì‰… «·„” ·„…", ""
    AddField tdf, "TransferAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„»·€ «·„—ÕÛ¯·", ""
    AddField tdf, "KeptAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„ »ﬁÌ ›Ì «·’‰œÊﬁ (⁄Âœ…)", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddField tdf, "ClientRef", "TEXT", 40, False, "", _
             "", "", "—ﬁ„ «· ’›Ì… ›Ì ÃÂ«“ ‰ﬁÿ… «·»Ì⁄", "„‰ ‰ﬁÿ… «·»Ì⁄ ⁄·Ï Windows (docs/86): Ì„‰⁄  ﬂ—«— «· ’›Ì… ≈–« √ı⁄Ìœ ≈—”«·Â« »⁄œ «‰ﬁÿ«⁄ «·« ’«·"
    AddIndex tdf, "PrimaryKey", "ClosingID", True, True, False
    AddIndex tdf, "UX_ClosingNumber", "ClosingNumber", False, True, False
    AddIndex tdf, "IX_CashBoxID_ClosingDate", "CashBoxID,ClosingDate", False, False, False
    AddIndex tdf, "UX_ClientRef", "ClientRef", False, True, True
    EndTable tdf, " ’›Ì… ÌÊ„Ì… «·ﬂ«‘Ì—: Ã—œ ‰ﬁœÌ… ’‰œÊﬁ «·ﬂ«‘Ì— ›Ì ‰Â«Ì… «·Ê—œÌ… Ê —ÕÌ·Â« ··Œ“Ì‰… «·—∆Ì”Ì… √Ê  ”ÊÌ Â« „⁄ «·„«·ﬂ.", "[TransferAmount]+[KeptAmount]=[CountedAmount]", "«·„—ÕÛ¯· + «·„ »ﬁÌ = «·‰ﬁœÌ… «·›⁄·Ì…"
End Sub

Private Sub CreateTable_Accounts()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Accounts") Then Exit Sub
    AddField tdf, "AccountCode", "LONG", 0, True, "", _
             ">0", "—ﬁ„ «·Õ”«» √ﬂ»— „‰ ’›—", "—ﬁ„ «·Õ”«»", ""
    AddField tdf, "AccountName", "TEXT", 100, True, "", _
             "", "", "«”„ «·Õ”«»", ""
    AddField tdf, "AccountNameEn", "TEXT", 100, False, "", _
             "", "", "«·«”„ »«·≈‰Ã·Ì“Ì…", "ÌŸÂ— ›Ì «·Ê«ÃÂ… «·≈‰Ã·Ì“Ì… Ê«·ﬁÊ«∆„ «·„«·Ì… »Â«"
    AddField tdf, "AccountType", "TEXT", 10, True, "", _
             "In (""ASSET"",""LIABILITY"",""EQUITY"",""REVENUE"",""EXPENSE"")", "√’Ê·° Œ’Ê„° ÕﬁÊﬁ „·ﬂÌ…° ≈Ì—«œ« ° „’—Ê›« ", "‰Ê⁄ «·Õ”«»", ""
    AddField tdf, "ParentCode", "LONG", 0, False, "", _
             "", "", "«·Õ”«» «·—∆Ì”Ì", "›«—€ ··Õ”«»«  «·Œ„”… ›Ì «·„” ÊÏ «·√Ê· ›ﬁÿ"
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddField tdf, "IsPosting", "BOOL", 0, False, "True", _
             "", "", "Õ”«» ›—⁄Ì (Ìﬁ»· «·ﬁÌÊœ)", ""
    AddField tdf, "IsSystem", "BOOL", 0, False, "False", _
             "", "", "Õ”«» √”«”Ì ›Ì «·‰Ÿ«„", ""
    AddField tdf, "AccountLevel", "BYTE", 0, True, "1", _
             "", "", "«·„” ÊÏ", ""
    AddField tdf, "TreeKey", "TEXT", 60, False, "", _
             "", "", "„› «Õ «· — Ì» ›Ì «·‘Ã—…", "ÌÕ”»Â «·»—‰«„Ã (modAccounts.RebuildAccountTree): —ﬁ„ ﬂ· „” ÊÏ »⁄‘— Œ«‰« "
    AddField tdf, "Level1Code", "LONG", 0, False, "", _
             "", "", "Õ”«» «·„” ÊÏ 1", ""
    AddField tdf, "Level2Code", "LONG", 0, False, "", _
             "", "", "Õ”«» «·„” ÊÏ 2", ""
    AddField tdf, "Level3Code", "LONG", 0, False, "", _
             "", "", "Õ”«» «·„” ÊÏ 3", ""
    AddField tdf, "Level4Code", "LONG", 0, False, "", _
             "", "", "Õ”«» «·„” ÊÏ 4", ""
    AddField tdf, "Level5Code", "LONG", 0, False, "", _
             "", "", "Õ”«» «·„” ÊÏ 5", ""
    AddIndex tdf, "PrimaryKey", "AccountCode", True, True, False
    AddIndex tdf, "IX_ParentCode", "ParentCode", False, False, False
    AddIndex tdf, "IX_TreeKey", "TreeKey", False, False, False
    EndTable tdf, "œ·Ì· «·Õ”«»«  (‘Ã—… «·Õ”«»« ): ‘Ã—… „‰ Œ„”… „” ÊÌ«  ⁄·Ï «·√ﬂÀ—: «·Õ”«»«  «·—∆Ì”Ì… ( Ã„Ì⁄Ì…) Ê«·Õ”«»«  «·›—⁄Ì… «· Ì  ı—ÕÛ¯· ≈·ÌÂ« «·ﬁÌÊœ. Õ”«»«  «·’‰«œÌﬁ (110000 + —ﬁ„ «·’‰œÊﬁ) Ê√‰Ê«⁄ «·„’—Ê›«  (530000 + —ﬁ„ «·‰Ê⁄)  ı‰‘√  ·ﬁ«∆Ì«.", "", ""
End Sub

Private Sub CreateTable_JournalSourceTypes()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "JournalSourceTypes") Then Exit Sub
    AddField tdf, "SourceType", "TEXT", 20, True, "", _
             "", "", "‰Ê⁄ «·⁄„·Ì…", ""
    AddField tdf, "TypeName", "TEXT", 50, True, "", _
             "", "", "«·«”„", ""
    AddField tdf, "TypeNameEn", "TEXT", 50, False, "", _
             "", "", "«·«”„ »«·≈‰Ã·Ì“Ì…", ""
    AddField tdf, "SortOrder", "INT", 0, True, "0", _
             "", "", "«· — Ì»", ""
    AddIndex tdf, "PrimaryKey", "SourceType", True, True, False
    EndTable tdf, "√‰Ê«⁄ „’«œ— «·ﬁÌÊœ: √‰Ê«⁄ «·⁄„·Ì«  «· Ì Ìı‰‘√ ⁄‰Â« ﬁÌœ ¬·Ì° Ê„‰Â« Ìı⁄—› √’· «·ﬁÌœ.", "", ""
End Sub

Private Sub CreateTable_JournalEntries()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "JournalEntries") Then Exit Sub
    AddField tdf, "EntryID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "EntryNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·ﬁÌœ", ""
    AddField tdf, "EntryDate", "DATETIME", 0, True, "", _
             "", "", " «—ÌŒ «·ﬁÌœ", ""
    AddField tdf, "SourceType", "TEXT", 20, True, "", _
             "", "", "‰Ê⁄ «·⁄„·Ì…", ""
    AddField tdf, "SourceID", "LONG", 0, True, "", _
             "", "", "—ﬁ„ «·⁄„·Ì… «·œ«Œ·Ì", ""
    AddField tdf, "SourceNumber", "TEXT", 20, False, "", _
             "", "", "—ﬁ„ „” ‰œ «·⁄„·Ì…", ""
    AddField tdf, "Description", "TEXT", 255, False, "", _
             "", "", "«·»Ì«‰", ""
    AddField tdf, "TotalDebit", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "≈Ã„«·Ì «·„œÌ‰", ""
    AddField tdf, "TotalCredit", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "≈Ã„«·Ì «·œ«∆‰", ""
    AddField tdf, "LineCount", "INT", 0, True, "0", _
             "", "", "⁄œœ «·√”ÿ—", ""
    AddField tdf, "Signature", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "»’„… «·ﬁÌœ", " ﬂ‘›  €Ì¯— «·⁄„·Ì… »⁄œ ≈‰‘«¡ «·ﬁÌœ"
    AddField tdf, "UpdatedAt", "DATETIME", 0, False, "", _
             "", "", "¬Œ—  ÕœÌÀ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddField tdf, "CurrencyCode", "TEXT", 3, False, """SAR""", _
             "", "", "«·⁄„·…", "›«—€ = ⁄„·… «·»—‰«„Ã (Settings.CurrencyCode)"
    AddField tdf, "ExchangeRate", "RATE", 0, True, "1", _
             ">0", "«·„⁄«„· ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "„⁄«„· «· ÕÊÌ·", "ﬁÌ„… ÊÕœ… Ê«Õœ… „‰ «·⁄„·… »⁄„·… «·»—‰«„Ã"
    AddField tdf, "ForeignAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "„»·€ «·„” ‰œ »⁄„· Â", "«·≈Ã„«·Ì »⁄„·… «·„” ‰œ (0 ··„” ‰œ«  «·ﬁœÌ„…)"
    AddIndex tdf, "PrimaryKey", "EntryID", True, True, False
    AddIndex tdf, "UX_EntryNumber", "EntryNumber", False, True, False
    AddIndex tdf, "UX_SourceType_SourceID", "SourceType,SourceID", False, True, False
    AddIndex tdf, "IX_EntryDate", "EntryDate", False, False, False
    EndTable tdf, "ﬁÌÊœ «·ÌÊ„Ì…: ﬁÌœ ¬·Ì ·ﬂ· ⁄„·Ì…° „—»Êÿ »√’·Â« (SourceType + SourceID). ÌıÕœÛ¯À ≈–«  €Ì—  «·⁄„·Ì….", "[TotalDebit]=[TotalCredit]", "«·ﬁÌœ €Ì— „ Ê«“‰: «·„œÌ‰ ÌÃ» √‰ Ì”«ÊÌ «·œ«∆‰"
End Sub

Private Sub CreateTable_JournalLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "JournalLines") Then Exit Sub
    AddField tdf, "JournalLineID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·”ÿ— «·œ«Œ·Ì", ""
    AddField tdf, "EntryID", "LONG", 0, True, "", _
             "", "", "«·ﬁÌœ", ""
    AddField tdf, "LineNumber", "INT", 0, True, "", _
             "", "", "—ﬁ„ «·”ÿ—", ""
    AddField tdf, "AccountCode", "LONG", 0, True, "", _
             "", "", "«·Õ”«»", ""
    AddField tdf, "Debit", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "„œÌ‰", ""
    AddField tdf, "Credit", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "œ«∆‰", ""
    AddField tdf, "LineText", "TEXT", 255, False, "", _
             "", "", "«·»Ì«‰", ""
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "„—ﬂ“ «· ﬂ·›…", "„‰ „” ‰œ «·⁄„·Ì…∫ ›«—€ = €Ì— „Ê“⁄"
    AddIndex tdf, "PrimaryKey", "JournalLineID", True, True, False
    AddIndex tdf, "UX_EntryID_LineNumber", "EntryID,LineNumber", False, True, False
    AddIndex tdf, "IX_AccountCode", "AccountCode", False, False, False
    EndTable tdf, "√”ÿ— «·ﬁÌÊœ: «·ÿ—› «·„œÌ‰ Ê«·ÿ—› «·œ«∆‰ ·ﬂ· ﬁÌœ.", "", ""
End Sub

Private Sub CreateTable_PeriodClosings()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PeriodClosings") Then Exit Sub
    AddField tdf, "PeriodClosingID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "ActionType", "TEXT", 12, True, "", _
             "In (""CLOSE"",""REOPEN"",""YEAR_CLOSE"",""YEAR_OPEN"")", "≈ﬁ›«·° ≈⁄«œ… › Õ° ≈ﬁ›«· ”‰…° ≈⁄«œ… › Õ ”‰…", "«·⁄„·Ì…", ""
    AddField tdf, "ClosedThrough", "DATETIME", 0, False, "", _
             "", "", "„ﬁ›·… Õ Ï (»⁄œ «·⁄„·Ì…)", ""
    AddField tdf, "PreviousThrough", "DATETIME", 0, False, "", _
             "", "", "„ﬁ›·… Õ Ï (ﬁ»· «·⁄„·Ì…)", ""
    AddField tdf, "FiscalYear", "INT", 0, False, "", _
             "", "", "«·”‰… «·„«·Ì…", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "«·”»» / „·«ÕŸ« ", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "ﬁ«„ »Â", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "PeriodClosingID", True, True, False
    EndTable tdf, "”Ã· ≈ﬁ›«· «·› —« : ﬂ· ≈ﬁ›«· √Ê ≈⁄«œ… › Õ ·› —… √Ê ”‰… „«·Ì…: «· «—ÌŒ «·ÃœÌœ ··≈ﬁ›«· Ê«·”«»ﬁ° Ê„‰ ﬁ«„ »Â Ê«·”»».", "", ""
End Sub

Private Sub CreateTable_FiscalPeriods()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "FiscalPeriods") Then Exit Sub
    AddField tdf, "FiscalPeriodID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "PeriodName", "TEXT", 50, True, "", _
             "", "", "«”„ «·› —…", ""
    AddField tdf, "StartDate", "DATE", 0, True, "", _
             "", "", "»œ«Ì… «·› —…", ""
    AddField tdf, "EndDate", "DATE", 0, True, "", _
             "", "", "‰Â«Ì… «·› —…", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "FiscalPeriodID", True, True, False
    AddIndex tdf, "UX_PeriodName", "PeriodName", False, True, False
    AddIndex tdf, "UX_StartDate", "StartDate", False, True, False
    AddIndex tdf, "UX_EndDate", "EndDate", False, True, False
    EndTable tdf, "«·› —«  «·„«·Ì…: «·”‰Ê«  √Ê «·› —«  «·„«·Ì… ﬂ„« Ì÷Ì›Â« «·„Õ«”»° »«· — Ì»: ﬂ· › —…  »œ√ ›Ì «·ÌÊ„ «· «·Ì ·‰Â«Ì… «· Ì ﬁ»·Â«° ›·«  œ«Œ· Ê·« ›ÃÊ…. ≈ﬁ›«· «·› —… ÌﬂÊ‰ » «—ÌŒ ‰Â«Ì Â«° Ê„› «ÕÂ ›Ì FiscalYearClosings ”‰… ‰Â«Ì Â« (›·«  ‰ ÂÌ › — «‰ ›Ì ”‰… „Ì·«œÌ… Ê«Õœ…). ﬁ»· √Ê· › —…  »ﬁÏ «·”‰Ê«  «·„Ì·«œÌ… (docs/54).", "[EndDate]>=[StartDate]", "‰Â«Ì… «·› —… ·«  ﬂÊ‰ ﬁ»· »œ«Ì Â«"
End Sub

Private Sub CreateTable_FiscalYearClosings()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "FiscalYearClosings") Then Exit Sub
    AddField tdf, "YearClosingID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "FiscalYear", "INT", 0, True, "", _
             "", "", "«·”‰… «·„«·Ì…", ""
    AddField tdf, "ClosingNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·≈ﬁ›«·", ""
    AddField tdf, "ClosingDate", "DATE", 0, True, "Date()", _
             "", "", " «—ÌŒ «·≈ﬁ›«·", ""
    AddField tdf, "NetProfit", "MONEY", 0, True, "0", _
             "", "", "’«›Ì —»Õ (Œ”«—…) «·”‰…", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "√ﬁ›·Â«", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "YearClosingID", True, True, False
    AddIndex tdf, "UX_FiscalYear", "FiscalYear", False, True, False
    AddIndex tdf, "UX_ClosingNumber", "ClosingNumber", False, True, False
    EndTable tdf, "≈ﬁ›«· «·”‰Ê«  «·„«·Ì…: ﬁÌœ ≈ﬁ›«· ﬂ· ”‰…: √—’œ… «·≈Ì—«œ«  Ê«·„’—Ê›«  ›Ì 31 œÌ”„»—  ıﬁ›· ›Ì «·√—»«Õ «·„Õ Ã“… (3300). √”ÿ—Â „Õ›ÊŸ… ﬂ„« ﬂ«‰  ÌÊ„ «·≈ﬁ›«·° ÊÌı—ÕÛ¯· ··ÌÊ„Ì… ﬂ⁄„·Ì… ´ﬁÌœ ≈ﬁ›«· «·”‰…ª.", "", ""
End Sub

Private Sub CreateTable_FiscalYearClosingLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "FiscalYearClosingLines") Then Exit Sub
    AddField tdf, "YearClosingLineID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·”ÿ— «·œ«Œ·Ì", ""
    AddField tdf, "YearClosingID", "LONG", 0, True, "", _
             "", "", "≈ﬁ›«· «·”‰…", ""
    AddField tdf, "LineNumber", "INT", 0, True, "", _
             "", "", "—ﬁ„ «·”ÿ—", ""
    AddField tdf, "AccountCode", "LONG", 0, True, "", _
             "", "", "«·Õ”«»", ""
    AddField tdf, "Debit", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "„œÌ‰", ""
    AddField tdf, "Credit", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "œ«∆‰", ""
    AddField tdf, "LineText", "TEXT", 150, False, "", _
             "", "", "«·»Ì«‰", ""
    AddIndex tdf, "PrimaryKey", "YearClosingLineID", True, True, False
    AddIndex tdf, "UX_YearClosingID_LineNumber", "YearClosingID,LineNumber", False, True, False
    EndTable tdf, "√”ÿ— ﬁÌÊœ ≈ﬁ›«· «·”‰Ê« : ·ﬂ· Õ”«» ≈Ì—«œ«  √Ê „’—Ê›«  —’ÌœÂ „⁄ﬂÊ”«° À„ ’«›Ì «·—»Õ ›Ì «·√—»«Õ «·„Õ Ã“….", "", ""
End Sub

Private Sub CreateTable_VatReturns()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "VatReturns") Then Exit Sub
    AddField tdf, "VatReturnID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "ReturnNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·≈ﬁ—«—", "VAT-yyyymmdd (¬Œ— ÌÊ„ ›Ì «·› —…)"
    AddField tdf, "PeriodFrom", "DATE", 0, True, "", _
             "", "", "»œ«Ì… «·› —…", ""
    AddField tdf, "PeriodTo", "DATE", 0, True, "", _
             "", "", "‰Â«Ì… «·› —…", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""FILED"")", "DRAFT = „”Êœ…° FILED = „⁄ „œ", "«·Õ«·…", ""
    AddField tdf, "SalesStdAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "1- «·„»Ì⁄«  «·Œ«÷⁄… ··‰”»… «·√”«”Ì…", ""
    AddField tdf, "SalesStdAdjust", "MONEY", 0, True, "0", _
             "", "", "1-  ⁄œÌ·«  („— Ã⁄« ) «·„»Ì⁄«  «·Œ«÷⁄…", ""
    AddField tdf, "SalesStdVAT", "MONEY", 0, True, "0", _
             "", "", "1- ÷—Ì»… «·„»Ì⁄«  «·Œ«÷⁄…", ""
    AddField tdf, "SalesZeroAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "3- «·„»Ì⁄«  »‰”»… ’›—Ì…", ""
    AddField tdf, "SalesZeroAdjust", "MONEY", 0, True, "0", _
             "", "", "3-  ⁄œÌ·«  «·„»Ì⁄«  »‰”»… ’›—Ì…", ""
    AddField tdf, "SalesExemptAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "5- «·„»Ì⁄«  «·„⁄›«…", ""
    AddField tdf, "SalesExemptAdjust", "MONEY", 0, True, "0", _
             "", "", "5-  ⁄œÌ·«  «·„»Ì⁄«  «·„⁄›«…", ""
    AddField tdf, "PurchStdAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "7- «·„‘ —Ì«  Ê«·„’—Ê›«  «·Œ«÷⁄… ··‰”»… «·√”«”Ì…", ""
    AddField tdf, "PurchStdAdjust", "MONEY", 0, True, "0", _
             "", "", "7-  ⁄œÌ·«  („— Ã⁄« ) «·„‘ —Ì«  «·Œ«÷⁄…", ""
    AddField tdf, "PurchStdVAT", "MONEY", 0, True, "0", _
             "", "", "7- ÷—Ì»… «·„‘ —Ì«  «·Œ«÷⁄…", ""
    AddField tdf, "PurchZeroAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "10- «·„‘ —Ì«  »‰”»… ’›—Ì…", ""
    AddField tdf, "PurchZeroAdjust", "MONEY", 0, True, "0", _
             "", "", "10-  ⁄œÌ·«  «·„‘ —Ì«  »‰”»… ’›—Ì…", ""
    AddField tdf, "Corrections", "MONEY", 0, True, "0", _
             "", "", "14-  ’ÕÌÕ«  „‰ «·› —«  «·”«»ﬁ…", "„ÊÃ»…  “Ìœ «·÷—Ì»… «·„” Õﬁ…° ”«·»…  ‰ﬁ’Â«"
    AddField tdf, "CarriedCredit", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "15- «·—’Ìœ «·œ«∆‰ «·„—ÕÛ¯· „‰ «·› —«  «·”«»ﬁ…", ""
    AddField tdf, "NetDue", "MONEY", 0, True, "0", _
             "", "", "16- ’«›Ì «·÷—Ì»… «·„” Õﬁ… (”«·» = „” —œ…)", "SalesStdVAT - PurchStdVAT + Corrections - CarriedCredit"
    AddField tdf, "FiledDate", "DATE", 0, False, "", _
             "", "", " «—ÌŒ «·«⁄ „«œ ( «—ÌŒ ﬁÌœ «· ”ÊÌ…)", ""
    AddField tdf, "FilingRef", "TEXT", 30, False, "", _
             "", "", "—ﬁ„ «·≈ﬁ—«— ·œÏ «·ÂÌ∆…", ""
    AddField tdf, "PaidDate", "DATE", 0, False, "", _
             "", "", " «—ÌŒ «·”œ«œ", ""
    AddField tdf, "PaidAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·„»·€ «·„”œœ", ""
    AddField tdf, "PaidAccount", "LONG", 0, False, "", _
             "", "", "Õ”«» «·”œ«œ («·»‰ﬂ)", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "√⁄œ¯Â / «⁄ „œÂ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "VatReturnID", True, True, False
    AddIndex tdf, "UX_ReturnNumber", "ReturnNumber", False, True, False
    AddIndex tdf, "IX_PeriodFrom", "PeriodFrom", False, False, False
    EndTable tdf, "≈ﬁ—«—«  ÷—Ì»… «·ﬁÌ„… «·„÷«›…: ≈ﬁ—«— ﬂ· › —… ÷—Ì»Ì… (‘Â— √Ê —»⁄ ”‰…) »Œ«‰«  ‰„Ê–Ã ÂÌ∆… «·“ﬂ«… Ê«·÷—Ì»… Ê«·Ã„«—ﬂ. «·„”Êœ…  ıÕ”» „‰ «·„” ‰œ« ° Ê⁄‰œ «·«⁄ „«œ  ıÕ›Ÿ ﬁÌ„Â« ﬂ„« ÂÌ ÊÌı‰‘√ ﬁÌœ «· ”ÊÌ… (÷—Ì»… «·„Œ—Ã«  Ê«·„œŒ·«  ≈·Ï Õ”«» «· ”ÊÌ… 2250)° À„ ﬁÌœ «·”œ«œ ⁄‰œ  ”ÃÌ·Â.", "[PeriodTo]>=[PeriodFrom] And ([PaidAmount]=0 Or [PaidAmount]<=[NetDue])", "‰Â«Ì… «·› —… ﬁ»· »œ«Ì Â«° √Ê «·„”œœ √ﬂ»— „‰ «·÷—Ì»… «·„” Õﬁ…"
End Sub

Private Sub CreateTable_ManualEntries()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "ManualEntries") Then Exit Sub
    AddField tdf, "ManualEntryID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "EntryNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·ﬁÌœ «·ÌœÊÌ", ""
    AddField tdf, "EntryDate", "DATE", 0, True, "Date()", _
             "", "", " «—ÌŒ «·ﬁÌœ", ""
    AddField tdf, "Description", "TEXT", 255, True, "", _
             "", "", "«·»Ì«‰", ""
    AddField tdf, "Reference", "TEXT", 50, False, "", _
             "", "", "«·„—Ã⁄", "—ﬁ„ „” ‰œ Œ«—ÃÌ: ›« Ê—…° ⁄ﬁœ° ﬂ‘› »‰ﬂ..."
    AddField tdf, "ReversalOfID", "LONG", 0, False, "", _
             "", "", "⁄ﬂ” «·ﬁÌœ", "«·ﬁÌœ «·ÌœÊÌ «·–Ì Ì⁄ﬂ”Â Â–« «·ﬁÌœ"
    AddField tdf, "TotalAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "≈Ã„«·Ì «·ﬁÌœ", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "√œŒ·Â", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddField tdf, "UpdatedAt", "DATETIME", 0, False, "", _
             "", "", "¬Œ—  ⁄œÌ·", ""
    AddField tdf, "CurrencyCode", "TEXT", 3, False, """SAR""", _
             "", "", "«·⁄„·…", "›«—€ = ⁄„·… «·»—‰«„Ã (Settings.CurrencyCode)"
    AddField tdf, "ExchangeRate", "RATE", 0, True, "1", _
             ">0", "«·„⁄«„· ÌÃ» √‰ ÌﬂÊ‰ √ﬂ»— „‰ ’›—", "„⁄«„· «· ÕÊÌ·", "ﬁÌ„… ÊÕœ… Ê«Õœ… „‰ «·⁄„·… »⁄„·… «·»—‰«„Ã"
    AddField tdf, "ForeignAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "≈Ã„«·Ì «·ﬁÌœ »«·⁄„·…", "«·≈Ã„«·Ì »⁄„·… «·„” ‰œ (0 ··„” ‰œ«  «·ﬁœÌ„…)"
    AddIndex tdf, "PrimaryKey", "ManualEntryID", True, True, False
    AddIndex tdf, "UX_EntryNumber", "EntryNumber", False, True, False
    AddIndex tdf, "IX_EntryDate", "EntryDate", False, False, False
    EndTable tdf, "«·ﬁÌÊœ «·ÌœÊÌ…: ﬁÌœ Ìﬂ »Â «·„Õ«”» »‰›”Â („” Õﬁ« °  ”ÊÌ« ° —√” «·„«·° √—’œ… «›  «ÕÌ…...). Ìı—ÕÛ¯· ··ÌÊ„Ì… ﬂ√Ì ⁄„·Ì… √Œ—Ï (SourceType = MANUAL)° ÊÌı⁄œÛ¯· √Ê ÌıÕ–› ›Ì »⁄Â ﬁÌœÂ.", "", ""
End Sub

Private Sub CreateTable_ManualEntryLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "ManualEntryLines") Then Exit Sub
    AddField tdf, "ManualLineID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·”ÿ— «·œ«Œ·Ì", ""
    AddField tdf, "ManualEntryID", "LONG", 0, True, "", _
             "", "", "«·ﬁÌœ «·ÌœÊÌ", ""
    AddField tdf, "LineNumber", "INT", 0, True, "", _
             "", "", "—ﬁ„ «·”ÿ—", ""
    AddField tdf, "AccountCode", "LONG", 0, True, "", _
             "", "", "«·Õ”«»", ""
    AddField tdf, "Debit", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "„œÌ‰", ""
    AddField tdf, "Credit", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "œ«∆‰", ""
    AddField tdf, "LineText", "TEXT", 150, False, "", _
             "", "", "»Ì«‰ «·”ÿ—", ""
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "„—ﬂ“ «· ﬂ·›…", ""
    AddField tdf, "ForeignDebit", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "„œÌ‰ »«·⁄„·…", ""
    AddField tdf, "ForeignCredit", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "œ«∆‰ »«·⁄„·…", ""
    AddIndex tdf, "PrimaryKey", "ManualLineID", True, True, False
    AddIndex tdf, "UX_ManualEntryID_LineNumber", "ManualEntryID,LineNumber", False, True, False
    AddIndex tdf, "IX_AccountCode", "AccountCode", False, False, False
    EndTable tdf, "√”ÿ— «·ﬁÌÊœ «·ÌœÊÌ…: «·ÿ—› «·„œÌ‰ Ê«·ÿ—› «·œ«∆‰ ··ﬁÌœ «·ÌœÊÌ∫ ﬂ· ”ÿ— „œÌ‰ √Ê œ«∆‰ ›ﬁÿ.", "([Debit]=0 Or [Credit]=0) And [Debit]+[Credit]>0", "ﬂ· ”ÿ— „œÌ‰ √Ê œ«∆‰ ›ﬁÿ° Ê»„»·€ √ﬂ»— „‰ ’›—"
End Sub

Private Sub CreateTable_OpeningBalances()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "OpeningBalances") Then Exit Sub
    AddField tdf, "OpeningLineID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·”ÿ— «·œ«Œ·Ì", ""
    AddField tdf, "AccountCode", "LONG", 0, True, "", _
             "", "", "«·Õ”«»", ""
    AddField tdf, "Debit", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "„œÌ‰", ""
    AddField tdf, "Credit", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "œ«∆‰", ""
    AddField tdf, "LineText", "TEXT", 150, False, "", _
             "", "", "«·»Ì«‰", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "OpeningLineID", True, True, False
    AddIndex tdf, "IX_AccountCode", "AccountCode", False, False, False
    EndTable tdf, "«·√—’œ… «·«›  «ÕÌ… ··Õ”«»« : —’Ìœ ﬂ· Õ”«» ⁄«„ ⁄‰œ »œ¡ «· ‘€Ì· (—√” «·„«·° Ê«·ﬁ—Ê÷° Ê«·„” Õﬁ« ...). ﬂ· ”ÿ— ﬁÌœ » «—ÌŒ Settings.OpeningDate Ìﬁ«»·Â Õ”«» ≈Ã„«·Ì «·√—’œ… «·«›  «ÕÌ… 3900. «·⁄„·«¡ Ê«·„Ê—œÊ‰ Ê«·’‰«œÌﬁ Ê«·»‰Êﬂ Ê«·„Œ“Ê‰ ·Â« √—’œ Â« ›Ì Ãœ«Ê·Â« (docs/52).", "([Debit]=0 Or [Credit]=0) And [Debit]+[Credit]>0", "ﬂ· ”ÿ— „œÌ‰ √Ê œ«∆‰ ›ﬁÿ° Ê»„»·€ √ﬂ»— „‰ ’›—"
End Sub

Private Sub CreateTable_OpeningStock()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "OpeningStock") Then Exit Sub
    AddField tdf, "OpeningStockID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·”ÿ— «·œ«Œ·Ì", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "«·’‰›", ""
    AddField tdf, "Quantity", "QTY", 0, True, "0", _
             ">=0", "«·ﬂ„Ì… ·«  ﬂÊ‰ ”«·»…", "«·ﬂ„Ì…", ""
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", " ﬂ·›… «·ÊÕœ…", ""
    AddField tdf, "TransactionID", "LONG", 0, False, "", _
             "", "", "Õ—ﬂ… «·„Œ“Ê‰ «·„—Õ¯·…", "›«—€ = ·„ Ìı—ÕÛ¯· »⁄œ"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "«·„Œ“‰", ""
    AddIndex tdf, "PrimaryKey", "OpeningStockID", True, True, False
    AddIndex tdf, "UX_ProductID_WarehouseID", "ProductID,WarehouseID", False, True, False
    EndTable tdf, "«·—’Ìœ «·«›  «ÕÌ ··„Œ“Ê‰: ﬂ„Ì… Ê ﬂ·›… ﬂ· ’‰› ÌÊ„ »œ¡ «· ‘€Ì·°  ıœŒ· ›Ì ÃœÊ· Ê«Õœ √Ê  ı” Ê—œ „‰ Excel. ´ —ÕÌ· «·—’Ìœª Ì”Ã· ·ﬂ· ”ÿ— Õ—ﬂ… „Œ“Ê‰ ´—’Ìœ «›  «ÕÌª » «—ÌŒ Settings.OpeningDate° ÊﬁÌœÂ« «·„Œ“Ê‰ 1400 „ﬁ«»· Õ”«» ≈Ã„«·Ì «·√—’œ… «·«›  «ÕÌ… 3900 (docs/53).", "", ""
End Sub

Private Sub CreateTable_TransactionTypes()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "TransactionTypes") Then Exit Sub
    AddField tdf, "TransactionTypeID", "LONG", 0, True, "", _
             "", "", "—ﬁ„ «·‰Ê⁄", ""
    AddField tdf, "TypeCode", "TEXT", 20, True, "", _
             "", "", "—„“ «·‰Ê⁄", ""
    AddField tdf, "TypeName", "TEXT", 50, True, "", _
             "", "", "‰Ê⁄ «·Õ—ﬂ…", ""
    AddField tdf, "TypeNameEn", "TEXT", 50, False, "", _
             "", "", "«·«”„ »«·≈‰Ã·Ì“Ì…", ""
    AddField tdf, "Direction", "INT", 0, True, "", _
             "In (-1,0,1)", "«·« Ã«Â 1 √Ê -1 √Ê 0", "«·« Ã«Â", ""
    AddField tdf, "IsManual", "BOOL", 0, False, "False", _
             "", "", "„ «Õ ··≈œŒ«· «·ÌœÊÌ", ""
    AddIndex tdf, "PrimaryKey", "TransactionTypeID", True, True, False
    AddIndex tdf, "UX_TypeCode", "TypeCode", False, True, False
    EndTable tdf, "√‰Ê«⁄ Õ—ﬂ«  «·„Œ“Ê‰: √‰Ê«⁄ «·Õ—ﬂ… Ê≈‘«— Â«: +1  “Ìœ «·„Œ“Ê‰° -1  ‰ﬁ’Â° 0  ”ÊÌ… »«·≈‘«—….", "", ""
End Sub

Private Sub CreateTable_InventoryTransactions()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "InventoryTransactions") Then Exit Sub
    AddField tdf, "TransactionID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·Õ—ﬂ…", ""
    AddField tdf, "TransactionDate", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·Õ—ﬂ…", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "«·„‰ Ã", ""
    AddField tdf, "TransactionTypeID", "LONG", 0, True, "", _
             "", "", "‰Ê⁄ «·Õ—ﬂ…", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             "<>0", "«·ﬂ„Ì… ·« Ì„ﬂ‰ √‰  ﬂÊ‰ ’›—«", "«·ﬂ„Ì… (+/-)", ""
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", " ﬂ·›… «·ÊÕœ…", ""
    AddField tdf, "QuantityAfter", "QTY", 0, True, "0", _
             "", "", "«·—’Ìœ »⁄œ «·Õ—ﬂ…", ""
    AddField tdf, "ReferenceType", "TEXT", 20, False, "", _
             "", "", "‰Ê⁄ «·„” ‰œ", "SALE, SALES_RETURN, PURCHASE, PURCHASE_RETURN, STOCK_COUNT, MANUAL"
    AddField tdf, "ReferenceID", "LONG", 0, False, "", _
             "", "", "—ﬁ„ «·„” ‰œ «·œ«Œ·Ì", ""
    AddField tdf, "ReferenceNumber", "TEXT", 20, False, "", _
             "", "", "—ﬁ„ «·„” ‰œ", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "«·„ÊŸ›", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "«·„Œ“‰", ""
    AddIndex tdf, "PrimaryKey", "TransactionID", True, True, False
    AddIndex tdf, "IX_TransactionDate", "TransactionDate", False, False, False
    AddIndex tdf, "IX_ReferenceType_ReferenceID", "ReferenceType,ReferenceID", False, False, False
    EndTable tdf, "Õ—ﬂ… «·„Œ“Ê‰: œ› — √” «– «·„Œ“Ê‰: «·ﬂ„Ì… „Œ“‰… »≈‘«— Â«° Ê—’Ìœ √Ì ’‰› = „Ã„Ê⁄ Quantity.", "", ""
End Sub

Private Sub CreateTable_StockTransfers()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "StockTransfers") Then Exit Sub
    AddField tdf, "StockTransferID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "TransferNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «· ÕÊÌ·", ""
    AddField tdf, "TransferDate", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «· ÕÊÌ· («· —ÕÌ·)", ""
    AddField tdf, "FromWarehouseID", "LONG", 0, True, "", _
             "", "", "„‰ „Œ“‰", ""
    AddField tdf, "ToWarehouseID", "LONG", 0, True, "", _
             "", "", "≈·Ï „Œ“‰", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""SENT"",""RECEIVED"")", "DRAFT „”Êœ…° SENT »«·ÿ—Ìﬁ° RECEIVED „ı” ·Û„", "«·Õ«·…", ""
    AddField tdf, "InTransit", "BOOL", 0, False, "False", _
             "", "", "„—¯ »«·ÿ—Ìﬁ (ÌÕ «Ã  √ﬂÌœ «·«” ·«„)", ""
    AddField tdf, "ReceivedAt", "DATETIME", 0, False, "", _
             "", "", " «—ÌŒ «·«” ·«„", ""
    AddField tdf, "ReceivedByID", "LONG", 0, False, "", _
             "", "", "«” ·„Â", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "√‰‘√Â", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "StockTransferID", True, True, False
    AddIndex tdf, "UX_TransferNumber", "TransferNumber", False, True, False
    AddIndex tdf, "IX_TransferDate", "TransferDate", False, False, False
    EndTable tdf, "«· ÕÊÌ· »Ì‰ «·„Œ«“‰: ”‰œ  ÕÊÌ· √’‰«› „‰ „Œ“‰ ·¬Œ—: „”Êœ…° À„ ´ —ÕÌ·ª ÌŒ’„Â« „‰ «·„—”ˆ· »„ Ê”ÿ «· ﬂ·›… ÊÌ÷Ì›Â« ··„” ·„° √Ê  »ﬁÏ »«·ÿ—Ìﬁ («·Õ”«» 1410) Õ Ï Ìƒﬂœ «·„” ·„ «” ·«„Â« ≈–« ﬂ«‰ „Œ“‰Â ÌÕ «Ã  √ﬂÌœ «·«” ·«„ (docs/58).", "[ToWarehouseID]<>[FromWarehouseID]", "«·„Œ“‰ «·„” ·„ €Ì— «·„—”ˆ·"
End Sub

Private Sub CreateTable_StockTransferLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "StockTransferLines") Then Exit Sub
    AddField tdf, "StockTransferLineID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·”ÿ—", ""
    AddField tdf, "StockTransferID", "LONG", 0, True, "", _
             "", "", "«· ÕÊÌ·", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "«·’‰›", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             ">0", "«·ﬂ„Ì… √ﬂ»— „‰ ’›—", "«·ﬂ„Ì…", ""
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", " ﬂ·›… «·ÊÕœ…", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "StockTransferLineID", True, True, False
    AddIndex tdf, "IX_StockTransferID", "StockTransferID", False, False, False
    EndTable tdf, "√”ÿ— «· ÕÊÌ· »Ì‰ «·„Œ«“‰: «·√’‰«› Êﬂ„Ì« Â«∫  ﬂ·›… «·ÊÕœ… „ Ê”ÿ  ﬂ·›… «·’‰› ⁄‰œ «· —ÕÌ·.", "", ""
End Sub

Private Sub CreateTable_StockParties()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "StockParties") Then Exit Sub
    AddField tdf, "StockPartyID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·ÃÂ…", ""
    AddField tdf, "PartyCode", "TEXT", 20, False, "", _
             "", "", "ﬂÊœ «·ÃÂ…", ""
    AddField tdf, "PartyName", "TEXT", 50, True, "", _
             "", "", "«”„ «·ÃÂ…", ""
    AddField tdf, "PartyNameEn", "TEXT", 50, False, "", _
             "", "", "«·«”„ »«·≈‰Ã·Ì“Ì…", "ÌŸÂ— ›Ì «·Ê«ÃÂ… «·≈‰Ã·Ì“Ì…"
    AddField tdf, "PartyType", "TEXT", 12, True, """DEPARTMENT""", _
             "In (""DEPARTMENT"",""PRODUCTION"",""WASTE"",""OTHER"")", "DEPARTMENT = ﬁ”„° PRODUCTION = ’«·… ≈‰ «Ã° WASTE = Â«·ﬂ° OTHER = √Œ—Ï", "«·‰Ê⁄", ""
    AddField tdf, "AccountCode", "LONG", 0, False, "", _
             "", "", "«·Õ”«» (›«—€ = Õ”«» «·‰Ê⁄)", ""
    AddField tdf, "CostCenterID", "LONG", 0, False, "", _
             "", "", "„—ﬂ“ «· ﬂ·›…", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "StockPartyID", True, True, False
    AddIndex tdf, "UX_PartyName", "PartyName", False, True, False
    EndTable tdf, "ÃÂ«  «·’—› Ê«·«” ·«„ «·„Œ“‰Ì: «·ÃÂ«  «· Ì Ìı’—› ·Â« „‰ «·„Œ“Ê‰ √Ê Ìı” ·„ „‰Â« €Ì— «·⁄„·«¡ Ê«·„Ê—œÌ‰: ﬁ”„° √Ê ’«·… ≈‰ «Ã° √Ê «·Â«·ﬂ° √Ê √Œ—Ï (docs/59). «·Õ”«» ›«—€ = Õ”«» «·‰Ê⁄: «·ﬁ”„ 5640° Ê’«·… «·≈‰ «Ã 1420  Õ  «· ‘€Ì·° Ê«·Â«·ﬂ 5250° Ê√Œ—Ï 5900.", "", ""
End Sub

Private Sub CreateTable_StockDocuments()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "StockDocuments") Then Exit Sub
    AddField tdf, "StockDocumentID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "DocNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·”‰œ", ""
    AddField tdf, "DocType", "TEXT", 10, True, "", _
             "In (""ISSUE"",""RECEIPT"")", "ISSUE = ’—›° RECEIPT = «” ·«„", "‰Ê⁄ «·”‰œ", ""
    AddField tdf, "DocDate", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·”‰œ («· —ÕÌ·)", ""
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "«·„Œ“‰", ""
    AddField tdf, "StockPartyID", "LONG", 0, True, "", _
             "", "", "«·ÃÂ…", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""POSTED"")", "DRAFT „”Êœ…° POSTED „ı—ÕÛ¯·", "«·Õ«·…", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "√‰‘√Â", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "StockDocumentID", True, True, False
    AddIndex tdf, "UX_DocNumber", "DocNumber", False, True, False
    AddIndex tdf, "IX_DocDate", "DocDate", False, False, False
    EndTable tdf, "”‰œ«  «·’—› Ê«·«” ·«„ «·„Œ“‰Ì: ’—› √’‰«› „‰ „Œ“‰ ·ÃÂ…° √Ê «” ·«„Â« „‰ ÃÂ…: „”Êœ…° À„ ´ —ÕÌ·ª ÌÕ—ﬂ «·„Œ“Ê‰ ÊÌ‰‘∆ «·ﬁÌœ («·’—› »„ Ê”ÿ «· ﬂ·›…∫ «·«” ·«„ »«· ﬂ·›… «·„œŒ·… ÊÌ⁄Ìœ Õ”«» «·„ Ê”ÿ)° À„ ´≈·€«¡ «· —ÕÌ·ª (docs/59).", "", ""
End Sub

Private Sub CreateTable_StockDocumentLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "StockDocumentLines") Then Exit Sub
    AddField tdf, "StockDocumentLineID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·”ÿ—", ""
    AddField tdf, "StockDocumentID", "LONG", 0, True, "", _
             "", "", "«·”‰œ", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "«·’‰›", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             ">0", "«·ﬂ„Ì… √ﬂ»— „‰ ’›—", "«·ﬂ„Ì…", ""
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", " ﬂ·›… «·ÊÕœ…", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "StockDocumentLineID", True, True, False
    AddIndex tdf, "IX_StockDocumentID", "StockDocumentID", False, False, False
    EndTable tdf, "√”ÿ— ”‰œ«  «·’—› Ê«·«” ·«„ «·„Œ“‰Ì: «·√’‰«› Êﬂ„Ì« Â«∫  ﬂ·›… «·’—› „ Ê”ÿ  ﬂ·›… «·’‰› ⁄‰œ «· —ÕÌ·° Ê ﬂ·›… «·«” ·«„ „œŒ·….", "", ""
End Sub

Private Sub CreateTable_StockNotes()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "StockNotes") Then Exit Sub
    AddField tdf, "StockNoteID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "NoteNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·≈–‰", ""
    AddField tdf, "NoteType", "TEXT", 10, True, "", _
             "In (""DELIVERY"",""RECEIPT"")", "DELIVERY =  ”·Ì„ ·⁄„Ì·° RECEIPT = «” ·«„ „‰ „Ê—œ", "‰Ê⁄ «·≈–‰", ""
    AddField tdf, "NoteDate", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈–‰ («· —ÕÌ·)", ""
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "«·„Œ“‰", ""
    AddField tdf, "CustomerID", "LONG", 0, False, "", _
             "", "", "«·⁄„Ì· (≈–‰ «· ”·Ì„)", ""
    AddField tdf, "SupplierID", "LONG", 0, False, "", _
             "", "", "«·„Ê—œ (≈–‰ «·«” ·«„)", ""
    AddField tdf, "SalesOrderID", "LONG", 0, False, "", _
             "", "", "ÿ·»Ì… «·⁄„Ì· (≈–‰  ”·Ì„ „‰Â«)", "docs/62: ≈–‰ «· ”·Ì„ «·„‰‘√ „‰ ÿ·»Ì…"
    AddField tdf, "PurchaseOrderID", "LONG", 0, False, "", _
             "", "", "√„— «·‘—«¡ (≈–‰ «” ·«„ „‰Â)", "docs/74: ≈–‰ «·«” ·«„ «·„‰‘√ „‰ √„— ‘—«¡"
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""POSTED"",""INVOICED"")", "DRAFT „”Êœ…° POSTED „ı—ÕÛ¯·° INVOICED ’œ—  ›« Ê— Â", "«·Õ«·…", ""
    AddField tdf, "SalesInvoiceID", "LONG", 0, False, "", _
             "", "", "›« Ê—… «·»Ì⁄ «·’«œ—… „‰Â", ""
    AddField tdf, "PurchaseInvoiceID", "LONG", 0, False, "", _
             "", "", "›« Ê—… «·‘—«¡ «·’«œ—… „‰Â", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "√‰‘√Â", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "StockNoteID", True, True, False
    AddIndex tdf, "UX_NoteNumber", "NoteNumber", False, True, False
    AddIndex tdf, "IX_NoteDate", "NoteDate", False, False, False
    EndTable tdf, "√–Ê‰«  «· ”·Ì„ Ê«·«” ·«„: ≈–‰  ”·Ì„ √’‰«› ·⁄„Ì·° √Ê ≈–‰ «” ·«„Â« „‰ „Ê—œ (docs/61): „”Êœ…° À„ ´ —ÕÌ·ª ÌÕ—ﬂ «·„Œ“Ê‰ («· ”·Ì„ »„ Ê”ÿ «· ﬂ·›… ⁄·Ï 1430° Ê«·«” ·«„ » ﬂ·› Â ⁄·Ï 2150 ÊÌ⁄Ìœ Õ”«» «·„ Ê”ÿ)° À„ ´≈‰‘«¡ «·›« Ê—…ª „‰Â ›·« Ì Õ—ﬂ «·„Œ“Ê‰ „—… À«‰Ì….", "", ""
End Sub

Private Sub CreateTable_StockNoteLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "StockNoteLines") Then Exit Sub
    AddField tdf, "StockNoteLineID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·”ÿ—", ""
    AddField tdf, "StockNoteID", "LONG", 0, True, "", _
             "", "", "«·≈–‰", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "«·’‰›", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             ">0", "«·ﬂ„Ì… √ﬂ»— „‰ ’›—", "«·ﬂ„Ì…", ""
    AddField tdf, "UnitPrice", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·”⁄— ›Ì «·›« Ê—… («·»Ì⁄° √Ê «·‘—«¡ »œÊ‰ «·÷—Ì»…)", ""
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", " ﬂ·›… «·ÊÕœ…", ""
    AddField tdf, "SalesOrderLineID", "LONG", 0, False, "", _
             "", "", "”ÿ— «·ÿ·»Ì… «·–Ì Ì”·¯„Â", ""
    AddField tdf, "PurchaseOrderLineID", "LONG", 0, False, "", _
             "", "", "”ÿ— √„— «·‘—«¡ «·–Ì Ì” ·„Â", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "StockNoteLineID", True, True, False
    AddIndex tdf, "IX_StockNoteID", "StockNoteID", False, False, False
    EndTable tdf, "√”ÿ— √–Ê‰«  «· ”·Ì„ Ê«·«” ·«„: «·√’‰«› Êﬂ„Ì« Â« Ê”⁄—Â« ›Ì «·›« Ê—…∫  ﬂ·›… «· ”·Ì„ „ Ê”ÿ  ﬂ·›… «·’‰› ⁄‰œ «· —ÕÌ·° Ê ﬂ·›… «·«” ·«„ = ”⁄— «·‘—«¡.", "", ""
End Sub

Private Sub CreateTable_SalesOrders()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SalesOrders") Then Exit Sub
    AddField tdf, "SalesOrderID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "OrderNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·ÿ·»Ì…", ""
    AddField tdf, "OrderDate", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·ÿ·»Ì…", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "", _
             "", "", "«·⁄„Ì·", ""
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "«·„Œ“‰ «·–Ì Ì”·¯„", ""
    AddField tdf, "SalesRepID", "LONG", 0, False, "", _
             "", "", "«·„‰œÊ»", "„‰œÊ» «·⁄„Ì·° Ê≈·« „‰œÊ» «·„” Œœ„"
    AddField tdf, "RequiredDate", "DATE", 0, False, "", _
             "", "", " «—ÌŒ «· ”·Ì„ «·„ÿ·Ê»", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""APPROVED"",""PREPARING"",""PARTIAL"",""DELIVERED"",""INVOICED"",""CANCELLED"",""CLOSED"")", "„”Êœ…° „⁄ „œ…° ﬁÌœ «· ÃÂÌ“° „ı”·Û¯„… Ã“∆Ì«° „ı”·Û¯„…° „›Ê —…° „·€«…° „€·ﬁ…", "«·Õ«·…", ""
    AddField tdf, "ApprovedAt", "DATETIME", 0, False, "", _
             "", "", "Êﬁ  «·«⁄ „«œ", ""
    AddField tdf, "PreparedAt", "DATETIME", 0, False, "", _
             "", "", "Êﬁ  »œ¡ «· ÃÂÌ“", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "”Ã¯·Â«", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "ClientRef", "TEXT", 40, False, "", _
             "", "", "—ﬁ„ «·ÿ·»Ì… ›Ì ÃÂ«“ «·„‰œÊ»", "„‰  ÿ»Ìﬁ «·„‰œÊ» (docs/78): Ì„‰⁄  ﬂ—«— «·ÿ·»Ì… ≈–« √ı⁄Ìœ ≈—”«·Â« »⁄œ «‰ﬁÿ«⁄ «·« ’«·"
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "SalesOrderID", True, True, False
    AddIndex tdf, "UX_OrderNumber", "OrderNumber", False, True, False
    AddIndex tdf, "IX_OrderDate", "OrderDate", False, False, False
    AddIndex tdf, "IX_Status", "Status", False, False, False
    AddIndex tdf, "UX_ClientRef", "ClientRef", False, True, True
    EndTable tdf, "ÿ·»Ì«  «·⁄„·«¡: ÿ·»Ì… ⁄„Ì· (docs/62): „”Êœ…° À„ ´«⁄ „«œª ÌÕÃ“ «·ﬂ„Ì… ›Ì «·„Œ“‰ ›·«  ı»«⁄ ·€Ì—Â«° À„ ´ﬁÌœ «· ÃÂÌ“ª° À„ «· ”·Ì„ »√–Ê‰«  «· ”·Ì„ (ﬂ·Ì« √Ê Ã“∆Ì«) À„ ›Ê — Â«° √Ê «·≈·€«¡.", "", ""
End Sub

Private Sub CreateTable_Quotations()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "Quotations") Then Exit Sub
    AddField tdf, "QuotationID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "QuotationNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·⁄—÷", ""
    AddField tdf, "QuoteDate", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·⁄—÷", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "", _
             "", "", "«·⁄„Ì·", ""
    AddField tdf, "ValidUntil", "DATE", 0, True, "Date()", _
             "", "", "”«—Ì Õ Ï", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""ISSUED"",""ORDERED"",""INVOICED"",""REJECTED"")", "„”Êœ…° ’«œ—°  ÕÊ¯· ≈·Ï ÿ·»Ì…°  ÕÊ¯· ≈·Ï ›« Ê—…° —›÷Â «·⁄„Ì·", "«·Õ«·…", ""
    AddField tdf, "IssuedAt", "DATETIME", 0, False, "", _
             "", "", "Êﬁ  «·≈’œ«—", ""
    AddField tdf, "SubTotal", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·ﬁÌ„… »œÊ‰ «·÷—Ì»…", " ıÕ”» ⁄‰œ «·≈’œ«—"
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "÷—Ì»… «·ﬁÌ„… «·„÷«›…", " ıÕ”» ⁄‰œ «·≈’œ«—"
    AddField tdf, "TotalAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·≈Ã„«·Ì ‘«„· «·÷—Ì»…", " ıÕ”» ⁄‰œ «·≈’œ«—"
    AddField tdf, "SalesOrderID", "LONG", 0, False, "", _
             "", "", "«·ÿ·»Ì… «· Ì  ÕÊ¯· ≈·ÌÂ«", ""
    AddField tdf, "SalesInvoiceID", "LONG", 0, False, "", _
             "", "", "›« Ê—… «·»Ì⁄ «· Ì  ÕÊ¯· ≈·ÌÂ«", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "”Ã¯·Â", ""
    AddField tdf, "Terms", "TEXT", 255, False, "", _
             "", "", "«·‘—Êÿ («·œ›⁄ Ê«· ”·Ì„)", " ıÿ»⁄ ›Ì «·⁄—÷"
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "QuotationID", True, True, False
    AddIndex tdf, "UX_QuotationNumber", "QuotationNumber", False, True, False
    AddIndex tdf, "IX_QuoteDate", "QuoteDate", False, False, False
    AddIndex tdf, "IX_Status", "Status", False, False, False
    EndTable tdf, "⁄—Ê÷ «·√”⁄«— ··⁄„·«¡: ⁄—÷ ”⁄— ·⁄„Ì· (docs/75): „”Êœ…° À„ ´≈’œ«—ª »’·«ÕÌ… Õ Ï  «—ÌŒ ( ıÕ”» ﬁÌ„ Â Ê÷—Ì» Â ÊÌıÿ»⁄)° À„ Ì ÕÊ· »÷€ÿ… ≈·Ï ÿ·»Ì… √Ê ›« Ê—… »Ì⁄° √Ê Ì—›÷Â «·⁄„Ì·. «·⁄—÷ «·’«œ— »⁄œ  «—ÌŒ ’·«ÕÌ Â ´„‰ ÂÌª Ê·« Ì ÕÊ·.", "", ""
End Sub

Private Sub CreateTable_QuotationLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "QuotationLines") Then Exit Sub
    AddField tdf, "QuotationLineID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·”ÿ—", ""
    AddField tdf, "QuotationID", "LONG", 0, True, "", _
             "", "", "⁄—÷ «·”⁄—", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "«·’‰›", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             ">0", "«·ﬂ„Ì… √ﬂ»— „‰ ’›—", "«·ﬂ„Ì…", ""
    AddField tdf, "UnitPrice", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "”⁄— «·»Ì⁄", ""
    AddField tdf, "NetAmount", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·’«›Ì »œÊ‰ «·÷—Ì»…", ""
    AddField tdf, "Tax", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·÷—Ì»…", ""
    AddField tdf, "LineTotal", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "«·≈Ã„«·Ì ‘«„· «·÷—Ì»…", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "QuotationLineID", True, True, False
    AddIndex tdf, "IX_QuotationID", "QuotationID", False, False, False
    EndTable tdf, "√”ÿ— ⁄—Ê÷ «·√”⁄«—: «·√’‰«› Êﬂ„Ì« Â« Ê”⁄— «·»Ì⁄ (»«·ÊÕœ… «·’€—Ï° Ê«·”⁄— ﬂ”⁄— «·’‰›: ‘«„· «·÷—Ì»… √Ê »œÊ‰Â« Õ”» «·≈⁄œ«œ« ). «·’«›Ì Ê«·÷—Ì»… Ê«·≈Ã„«·Ì  ıÕ”» ⁄‰œ «·≈’œ«— »Õ”«» «·›« Ê—… ‰›”Â.", "", ""
End Sub

Private Sub CreateTable_PurchaseOrders()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PurchaseOrders") Then Exit Sub
    AddField tdf, "PurchaseOrderID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "OrderNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ √„— «·‘—«¡", ""
    AddField tdf, "OrderDate", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·√„—", ""
    AddField tdf, "SupplierID", "LONG", 0, True, "", _
             "", "", "«·„Ê—œ", ""
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "«·„Œ“‰ «·–Ì Ì” ·„", ""
    AddField tdf, "ExpectedDate", "DATE", 0, False, "", _
             "", "", "„Ê⁄œ «·«” ·«„ «·„ Êﬁ⁄", ""
    AddField tdf, "Status", "TEXT", 10, True, """DRAFT""", _
             "In (""DRAFT"",""APPROVED"",""PARTIAL"",""RECEIVED"",""INVOICED"",""CANCELLED"",""CLOSED"")", "„”Êœ…° „⁄ „œ° „” ·„ Ã“∆Ì«° „” ·„° „›Ê —° „·€Ï° „€·ﬁ", "«·Õ«·…", ""
    AddField tdf, "ApprovedAt", "DATETIME", 0, False, "", _
             "", "", "Êﬁ  «·«⁄ „«œ", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "”Ã¯·Â", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "PurchaseOrderID", True, True, False
    AddIndex tdf, "UX_OrderNumber", "OrderNumber", False, True, False
    AddIndex tdf, "IX_OrderDate", "OrderDate", False, False, False
    AddIndex tdf, "IX_Status", "Status", False, False, False
    EndTable tdf, "√Ê«„— «·‘—«¡: √„— ‘—«¡ ·„Ê—œ (docs/74): „”Êœ… (ÌœÊÌ« √Ê „‰ «ﬁ —«Õ «·‘—«¡)° À„ ´«⁄ „«œª › ıÕ”» ﬂ„Ì« Â ´ Õ  «·ÿ·»ª° À„ «·«” ·«„ »√–Ê‰«  «·«” ·«„ „‰Â (ﬂ·Ì« √Ê Ã“∆Ì«) À„ ›Ê — Â«° √Ê «·≈·€«¡.", "", ""
End Sub

Private Sub CreateTable_PurchaseOrderLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "PurchaseOrderLines") Then Exit Sub
    AddField tdf, "PurchaseOrderLineID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·”ÿ—", ""
    AddField tdf, "PurchaseOrderID", "LONG", 0, True, "", _
             "", "", "√„— «·‘—«¡", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "«·’‰›", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             ">0", "«·ﬂ„Ì… √ﬂ»— „‰ ’›—", "«·ﬂ„Ì…", ""
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "”⁄— «·‘—«¡ »œÊ‰ «·÷—Ì»…", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "PurchaseOrderLineID", True, True, False
    AddIndex tdf, "IX_PurchaseOrderID", "PurchaseOrderID", False, False, False
    EndTable tdf, "√”ÿ— √Ê«„— «·‘—«¡: «·√’‰«› Êﬂ„Ì« Â« Ê”⁄— «·‘—«¡ (»œÊ‰ «·÷—Ì»… ﬂ›« Ê—… «·„‘ —Ì« ). «·„” ·„ = √”ÿ— √–Ê‰«  «·«” ·«„ «·„—Õ¯·… «·„— »ÿ… »«·”ÿ—° Ê Õ  «·ÿ·» = «·ﬂ„Ì… ‰«ﬁ’ «·„” ·„ „« œ«„ «·√„— „› ÊÕ«.", "", ""
End Sub

Private Sub CreateTable_RepDays()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "RepDays") Then Exit Sub
    AddField tdf, "RepDayID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "DayNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·ÌÊ„", ""
    AddField tdf, "DayDate", "DATE", 0, True, "Date()", _
             "", "", "«· «—ÌŒ", ""
    AddField tdf, "SalesRepID", "LONG", 0, True, "", _
             "", "", "«·„‰œÊ»", ""
    AddField tdf, "WarehouseID", "LONG", 0, True, "", _
             "", "", "„Œ“‰ «·”Ì«—…", ""
    AddField tdf, "CashBoxID", "LONG", 0, True, "", _
             "", "", "’‰œÊﬁ «·⁄Âœ…", ""
    AddField tdf, "StoreID", "LONG", 0, True, "1", _
             "", "", "«·„Œ“‰ «·–Ì ÌÕ„¯· „‰Â ÊÌ›—¯€ ›ÌÂ", ""
    AddField tdf, "Status", "TEXT", 10, True, """OPEN""", _
             "In (""OPEN"",""SETTLED"")", "OPEN „› ÊÕ° SETTLED  „   ”ÊÌ Â", "«·Õ«·…", ""
    AddField tdf, "OpenedAt", "DATETIME", 0, True, "Now()", _
             "", "", "Êﬁ  «·› Õ", ""
    AddField tdf, "SettledAt", "DATETIME", 0, False, "", _
             "", "", "Êﬁ  «· ”ÊÌ…", ""
    AddField tdf, "StockCountID", "LONG", 0, False, "", _
             "", "", "Ã—œ «·”Ì«—… ›Ì «· ”ÊÌ…", ""
    AddField tdf, "ClosingID", "LONG", 0, False, "", _
             "", "", " ’›Ì… ’‰œÊﬁ «·⁄Âœ… ›Ì «· ”ÊÌ…", ""
    AddField tdf, "GoodsShortage", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "⁄Ã“ »÷«⁄… «·”Ì«—… «·„Õ„Û¯· ⁄·Ï «·„‰œÊ» ”·›…", "’«›Ì ›—ﬁ Ã—œ «·”Ì«—… ›Ì «·ÌÊ„ ≈‰ ﬂ«‰ ⁄Ã“« Ê··„‰œÊ» „” Œœ„ (docs/66)"
    AddField tdf, "AdvanceEmployeeID", "LONG", 0, False, "", _
             "", "", "«·„ÊŸ› «·„Õ„Û¯· ⁄·ÌÂ «·⁄Ã“", "„” Œœ„ «·„‰œÊ» (SalesReps.EmployeeID)"
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "› ÕÂ", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "RepDayID", True, True, False
    AddIndex tdf, "UX_DayNumber", "DayNumber", False, True, False
    AddIndex tdf, "IX_DayDate", "DayDate", False, False, False
    AddIndex tdf, "IX_Status", "Status", False, False, False
    EndTable tdf, "√Ì«„ «·„‰œÊ»Ì‰: ÌÊ„ »Ì⁄ «·„‰œÊ» „‰ «·”Ì«—… (docs/63): Ìı› Õ ·„‰œÊ» ·Â „Œ“‰ ”Ì«—… Ê’‰œÊﬁ ⁄Âœ…∫ «· Õ„Ì· Ê«· ›—Ì€  ÕÊÌ·«  „Œ“‰Ì…° Ê«·»Ì⁄ Ê«·„— Ã⁄ Ê«· Õ’Ì· „‰ „Œ“‰ «·”Ì«—… Ê’‰œÊﬁ «·⁄Âœ…° À„ «· ”ÊÌ…: Ã—œ «·”Ì«—… Ê ’›Ì… «·’‰œÊﬁ.", "", ""
End Sub

Private Sub CreateTable_RouteStops()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "RouteStops") Then Exit Sub
    AddField tdf, "RouteStopID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "SalesRepID", "LONG", 0, True, "", _
             "", "", "«·„‰œÊ»", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "", _
             "", "", "«·⁄„Ì·", ""
    AddField tdf, "VisitWeekday", "BYTE", 0, True, "1", _
             "Between 1 And 7", "1 «·√Õœ ... 7 «·”» ", "ÌÊ„ «·“Ì«—…", ""
    AddField tdf, "StopOrder", "INT", 0, True, "0", _
             "", "", "«· — Ì» ›Ì Œÿ «·”Ì—", ""
    AddField tdf, "IsActive", "BOOL", 0, False, "True", _
             "", "", "‰‘ÿ", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "RouteStopID", True, True, False
    AddIndex tdf, "UX_SalesRepID_CustomerID_VisitWeekday", "SalesRepID,CustomerID,VisitWeekday", False, True, False
    EndTable tdf, "Œÿ ”Ì— «·„‰œÊ»Ì‰: √Ì«„ “Ì«—… ﬂ· ⁄„Ì· ·ﬂ· „‰œÊ» (docs/64): „‰Â«  ı‰‘√ Œÿ… “Ì«—«  «·ÌÊ„.", "", ""
End Sub

Private Sub CreateTable_RepVisits()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "RepVisits") Then Exit Sub
    AddField tdf, "RepVisitID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "VisitDate", "DATE", 0, True, "Date()", _
             "", "", " «—ÌŒ «·“Ì«—…", ""
    AddField tdf, "SalesRepID", "LONG", 0, True, "", _
             "", "", "«·„‰œÊ»", ""
    AddField tdf, "CustomerID", "LONG", 0, True, "", _
             "", "", "«·⁄„Ì·", ""
    AddField tdf, "IsPlanned", "BOOL", 0, False, "False", _
             "", "", "„‰ Œÿ «·”Ì—", ""
    AddField tdf, "StopOrder", "INT", 0, True, "0", _
             "", "", "«· — Ì»", ""
    AddField tdf, "Result", "TEXT", 10, True, """PENDING""", _
             "In (""PENDING"",""ORDER"",""SALE"",""PAYMENT"",""NO_SALE"",""CLOSED"")", "·„   „° ÿ·»Ì…° »Ì⁄°  Õ’Ì·° »·« ‰ ÌÃ…° «·„Õ· „€·ﬁ", "«·‰ ÌÃ…", ""
    AddField tdf, "VisitedAt", "DATETIME", 0, False, "", _
             "", "", "Êﬁ   ”ÃÌ· «·“Ì«—…", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "”Ã¯·Â«", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "RepVisitID", True, True, False
    AddIndex tdf, "UX_VisitDate_SalesRepID_CustomerID", "VisitDate,SalesRepID,CustomerID", False, True, False
    AddIndex tdf, "IX_SalesRepID", "SalesRepID", False, False, False
    EndTable tdf, "“Ì«—«  «·„‰œÊ»Ì‰: “Ì«—… „‰œÊ» ·⁄„Ì· ›Ì ÌÊ„ (docs/64): „‰ Œÿ… «·ÌÊ„ (Œÿ «·”Ì—) √Ê Œ«—ÃÂ«° Ê‰ ÌÃ Â«: ÿ·»Ì…° √Ê »Ì⁄° √Ê  Õ’Ì·° √Ê ·« ‘Ì¡° √Ê «·„Õ· „€·ﬁ.", "", ""
End Sub

Private Sub CreateTable_RepPrices()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "RepPrices") Then Exit Sub
    AddField tdf, "RepPriceID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "SalesRepID", "LONG", 0, True, "", _
             "", "", "«·„‰œÊ»", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "«·’‰›", ""
    AddField tdf, "UnitPrice", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "”⁄— «·»Ì⁄ ··„‰œÊ»", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "RepPriceID", True, True, False
    AddIndex tdf, "UX_SalesRepID_ProductID", "SalesRepID,ProductID", False, True, False
    EndTable tdf, "√”⁄«— «·„‰œÊ»Ì‰: ﬁ«∆„… √”⁄«— «·„‰œÊ» (docs/64): ”⁄— »Ì⁄ Œ«’ ·’‰› ⁄‰œ„« Ì»Ì⁄ «·„‰œÊ» (√Ê Ì»Ì⁄ «·„ﬂ » »«”„Â).", "", ""
End Sub

Private Sub CreateTable_SalesOrderLines()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "SalesOrderLines") Then Exit Sub
    AddField tdf, "SalesOrderLineID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·”ÿ—", ""
    AddField tdf, "SalesOrderID", "LONG", 0, True, "", _
             "", "", "«·ÿ·»Ì…", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "«·’‰›", ""
    AddField tdf, "Quantity", "QTY", 0, True, "", _
             ">0", "«·ﬂ„Ì… √ﬂ»— „‰ ’›—", "«·ﬂ„Ì… «·„ÿ·Ê»…", ""
    AddField tdf, "UnitPrice", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", "”⁄— «·»Ì⁄", ""
    AddField tdf, "CreatedAt", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·≈‰‘«¡", ""
    AddIndex tdf, "PrimaryKey", "SalesOrderLineID", True, True, False
    AddIndex tdf, "IX_SalesOrderID", "SalesOrderID", False, False, False
    EndTable tdf, "√”ÿ— ÿ·»Ì«  «·⁄„·«¡: «·√’‰«› Êﬂ„Ì« Â« Ê”⁄— «·»Ì⁄ (‘«„· «·÷—Ì»… ﬂ„« ›Ì ‰ﬁÿ… «·»Ì⁄). «·„ı”·Û¯„ = √”ÿ— √–Ê‰«  «· ”·Ì„ «·„—Õ¯·… «·„— »ÿ… »«·”ÿ—° Ê«·„ÕÃÊ“ = «·ﬂ„Ì… ‰«ﬁ’ «·„ı”·Û¯„ „« œ«„  «·ÿ·»Ì… „› ÊÕ….", "", ""
End Sub

Private Sub CreateTable_StockCounts()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "StockCounts") Then Exit Sub
    AddField tdf, "StockCountID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "CountNumber", "TEXT", 20, True, "", _
             "", "", "—ﬁ„ «·Ã—œ", ""
    AddField tdf, "CountDate", "DATETIME", 0, True, "Now()", _
             "", "", " «—ÌŒ «·Ã—œ", ""
    AddField tdf, "CategoryID", "LONG", 0, False, "", _
             "", "", " ’‰Ì› „Õœœ («Œ Ì«—Ì)", ""
    AddField tdf, "Status", "TEXT", 10, True, """OPEN""", _
             "In (""OPEN"",""POSTED"",""CANCELLED"")", "OPEN „› ÊÕ° POSTED „ı—Õ¯·° CANCELLED „·€Ï", "«·Õ«·…", ""
    AddField tdf, "EmployeeID", "LONG", 0, True, "", _
             "", "", "√Ã—«Â", ""
    AddField tdf, "PostedAt", "DATETIME", 0, False, "", _
             "", "", " «—ÌŒ «· —ÕÌ·", ""
    AddField tdf, "PostedByID", "LONG", 0, False, "", _
             "", "", "—Õ¯·Â", ""
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddField tdf, "WarehouseID", "LONG", 0, True, "1", _
             "", "", "«·„Œ“‰", ""
    AddIndex tdf, "PrimaryKey", "StockCountID", True, True, False
    AddIndex tdf, "UX_CountNumber", "CountNumber", False, True, False
    EndTable tdf, "Ã·”«  «·Ã—œ: —√” ⁄„·Ì… «·Ã—œ∫  »ﬁÏ „› ÊÕ… Õ Ï «· —ÕÌ· «·–Ì Ì‰‘∆ Õ—ﬂ«  «· ”ÊÌ….", "", ""
End Sub

Private Sub CreateTable_StockCountDetails()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "StockCountDetails") Then Exit Sub
    AddField tdf, "StockCountDetailID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·”ÿ— «·œ«Œ·Ì", ""
    AddField tdf, "StockCountID", "LONG", 0, True, "", _
             "", "", "«·Ã—œ", ""
    AddField tdf, "ProductID", "LONG", 0, True, "", _
             "", "", "«·„‰ Ã", ""
    AddField tdf, "SystemQuantity", "QTY", 0, True, "0", _
             "", "", "«·ﬂ„Ì… «·„”Ã·…", ""
    AddField tdf, "ActualQuantity", "QTY", 0, False, "", _
             "Is Null Or >=0", "«·ﬂ„Ì… «·›⁄·Ì… ·« Ì„ﬂ‰ √‰  ﬂÊ‰ ”«·»…", "«·ﬂ„Ì… «·›⁄·Ì…", ""
    AddField tdf, "Difference", "QTY", 0, True, "0", _
             "", "", "«·›—ﬁ", "ActualQuantity - SystemQuantity"
    AddField tdf, "UnitCost", "MONEY", 0, True, "0", _
             ">=0", "«·„»·€ ·« Ì„ﬂ‰ √‰ ÌﬂÊ‰ ”«·»«", " ﬂ·›… «·ÊÕœ…", ""
    AddField tdf, "DifferenceValue", "MONEY", 0, True, "0", _
             "", "", "ﬁÌ„… «·›—ﬁ", "”«·» = ⁄Ã“° „ÊÃ» = “Ì«œ…"
    AddField tdf, "Notes", "TEXT", 255, False, "", _
             "", "", "„·«ÕŸ« ", ""
    AddIndex tdf, "PrimaryKey", "StockCountDetailID", True, True, False
    AddIndex tdf, "UX_StockCountID_ProductID", "StockCountID,ProductID", False, True, False
    EndTable tdf, " ›«’Ì· «·Ã—œ: «·ﬂ„Ì… «·„”Ã·… Ê«·›⁄·Ì… Ê«·›—ﬁ ·ﬂ· ’‰› ›Ì Ã·”… «·Ã—œ.", "", ""
End Sub

Private Sub CreateTable_AuditLog()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "AuditLog") Then Exit Sub
    AddField tdf, "LogID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·”Ã·", ""
    AddField tdf, "LogDate", "DATETIME", 0, True, "Now()", _
             "", "", "«· «—ÌŒ", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "«·„ÊŸ›", ""
    AddField tdf, "ActionType", "TEXT", 30, True, "", _
             "", "", "‰Ê⁄ «·⁄„·Ì…", ""
    AddField tdf, "ObjectName", "TEXT", 50, False, "", _
             "", "", "«·ﬂ«∆‰", ""
    AddField tdf, "RecordID", "TEXT", 30, False, "", _
             "", "", "—ﬁ„ «·”Ã· «·„ √À—", ""
    AddField tdf, "Details", "MEMO", 0, False, "", _
             "", "", "«· ›«’Ì·", ""
    AddField tdf, "ComputerName", "TEXT", 50, False, "", _
             "", "", "«”„ «·ÃÂ«“", ""
    AddField tdf, "RecordLabel", "TEXT", 100, False, "", _
             "", "", "«·”Ã·", "«”„ «·”Ã· √Ê —ﬁ„Â «·„ﬁ—Ê¡ («·„‰ Ã° —ﬁ„ «·„’—Ê›...)"
    AddIndex tdf, "PrimaryKey", "LogID", True, True, False
    AddIndex tdf, "IX_LogDate", "LogDate", False, False, False
    AddIndex tdf, "IX_ActionType", "ActionType", False, False, False
    EndTable tdf, "”Ã· «·⁄„·Ì« : ”Ã· «· œﬁÌﬁ: «·œŒÊ· Ê«·Œ—ÊÃ° Ê≈÷«›… √Ì ”Ã· √Ê  ⁄œÌ·Â √Ê Õ–›Â (Ê«·ÕﬁÊ· ›Ì AuditChanges)° Ê⁄„·Ì«  «·„” ‰œ«  Ê«·⁄„·Ì«  «·Õ”«”… ( Ã«Ê“ «·„Œ“Ê‰°  ⁄œÌ· «·√”⁄«—° «·‰”Œ «·«Õ Ì«ÿÌ).", "", ""
End Sub

Private Sub CreateTable_AuditChanges()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "AuditChanges") Then Exit Sub
    AddField tdf, "ChangeID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ œ«Œ·Ì", ""
    AddField tdf, "LogID", "LONG", 0, True, "", _
             "", "", "«·⁄„·Ì…", ""
    AddField tdf, "LineNo", "INT", 0, True, "0", _
             "", "", "«· — Ì»", ""
    AddField tdf, "FieldName", "TEXT", 64, True, "", _
             "", "", "«·Õﬁ·", ""
    AddField tdf, "FieldCaption", "TEXT", 100, False, "", _
             "", "", "«”„ «·Õﬁ·", ""
    AddField tdf, "OldValue", "TEXT", 255, False, "", _
             "", "", "«·ﬁÌ„… ﬁ»·", ""
    AddField tdf, "NewValue", "TEXT", 255, False, "", _
             "", "", "«·ﬁÌ„… »⁄œ", ""
    AddIndex tdf, "PrimaryKey", "ChangeID", True, True, False
    AddIndex tdf, "IX_LogID", "LogID", False, False, False
    EndTable tdf, " ›«’Ì· ”Ã· «· œﬁÌﬁ: ÕﬁÊ· ﬂ· ⁄„·Ì… ›Ì ”Ã· «· œﬁÌﬁ: «·ﬁÌ„… ﬁ»· Ê»⁄œ («·≈÷«›…: »⁄œ ›ﬁÿ° «·Õ–›: ﬁ»· ›ﬁÿ).", "", ""
End Sub

Private Sub CreateTable_LabelSettings()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "LabelSettings") Then Exit Sub
    AddField tdf, "LabelSettingID", "LONG", 0, True, "1", _
             "=1", "Ì”„Õ »”Ã· ≈⁄œ«œ«  Ê«Õœ ›ﬁÿ", "—ﬁ„ «·≈⁄œ«œ", ""
    AddField tdf, "PrinterName", "TEXT", 255, False, "", _
             "", "", "ÿ«»⁄… «·„·’ﬁ« ", "›«—€ = «·ÿ«»⁄… «·«› —«÷Ì…"
    AddField tdf, "LabelWidth", "QTY", 0, True, "38", _
             "Between 15 And 210", "⁄—÷ «·„·’ﬁ „‰ 15 ≈·Ï 210 „„", "⁄—÷ «·„·’ﬁ („„)", ""
    AddField tdf, "LabelHeight", "QTY", 0, True, "25", _
             "Between 10 And 297", "«— ›«⁄ «·„·’ﬁ „‰ 10 ≈·Ï 297 „„", "«— ›«⁄ «·„·’ﬁ („„)", ""
    AddField tdf, "LabelsAcross", "BYTE", 0, True, "1", _
             "Between 1 And 10", "„‰ 1 ≈·Ï 10 „·’ﬁ«  ›Ì «·’›", "⁄œœ «·„·’ﬁ«  ›Ì «·’›", ""
    AddField tdf, "ColumnGap", "QTY", 0, True, "2", _
             "Between 0 And 50", "„‰ 0 ≈·Ï 50 „„", "«·„”«›… »Ì‰ «·√⁄„œ… („„)", ""
    AddField tdf, "RowGap", "QTY", 0, True, "0", _
             "Between 0 And 50", "„‰ 0 ≈·Ï 50 „„", "«·„”«›… »Ì‰ «·’›Ê› („„)", ""
    AddField tdf, "MarginTop", "QTY", 0, True, "0", _
             "Between 0 And 50", "„‰ 0 ≈·Ï 50 „„", "«·Â«„‘ «·⁄·ÊÌ („„)", ""
    AddField tdf, "MarginBottom", "QTY", 0, True, "0", _
             "Between 0 And 50", "„‰ 0 ≈·Ï 50 „„", "«·Â«„‘ «·”›·Ì („„)", ""
    AddField tdf, "MarginLeft", "QTY", 0, True, "0", _
             "Between 0 And 50", "„‰ 0 ≈·Ï 50 „„", "«·Â«„‘ «·√Ì”— („„)", ""
    AddField tdf, "MarginRight", "QTY", 0, True, "0", _
             "Between 0 And 50", "„‰ 0 ≈·Ï 50 „„", "«·Â«„‘ «·√Ì„‰ („„)", ""
    AddField tdf, "BarHeight", "QTY", 0, True, "10", _
             "Between 3 And 100", "«— ›«⁄ «·»«—ﬂÊœ „‰ 3 ≈·Ï 100 „„", "«— ›«⁄ «·»«—ﬂÊœ („„)", ""
    AddField tdf, "BarWidth", "QTY", 0, True, "0.25", _
             "Between 0.1 And 1", "⁄—÷ √—›⁄ Œÿ „‰ 0.1 ≈·Ï 1 „„ («·„⁄ «œ 0.25 - 0.33)", "⁄—÷ √—›⁄ Œÿ („„)", ""
    AddField tdf, "TopLine1", "TEXT", 10, True, """STORE""", _
             "In (""NONE"",""STORE"",""NAME"",""PRICE"",""CODE"",""BARCODE"")", "«Œ — „‰ «·ﬁ«∆„…", "«·”ÿ— «·√Ê· √⁄·Ï «·»«—ﬂÊœ", ""
    AddField tdf, "TopLine2", "TEXT", 10, True, """NAME""", _
             "In (""NONE"",""STORE"",""NAME"",""PRICE"",""CODE"",""BARCODE"")", "«Œ — „‰ «·ﬁ«∆„…", "«·”ÿ— «·À«‰Ì √⁄·Ï «·»«—ﬂÊœ", ""
    AddField tdf, "BottomLine1", "TEXT", 10, True, """BARCODE""", _
             "In (""NONE"",""STORE"",""NAME"",""PRICE"",""CODE"",""BARCODE"")", "«Œ — „‰ «·ﬁ«∆„…", "«·”ÿ— «·√Ê· √”›· «·»«—ﬂÊœ", ""
    AddField tdf, "BottomLine2", "TEXT", 10, True, """PRICE""", _
             "In (""NONE"",""STORE"",""NAME"",""PRICE"",""CODE"",""BARCODE"")", "«Œ — „‰ «·ﬁ«∆„…", "«·”ÿ— «·À«‰Ì √”›· «·»«—ﬂÊœ", ""
    AddField tdf, "ShortName", "TEXT", 30, False, "", _
             "", "", "«·«”„ «·„Œ ’— ··„Õ·", "Ìıÿ»⁄ ≈–« «Œ —  ´«·«”„ «·„Œ ’—ª"
    AddField tdf, "FontSize", "BYTE", 0, True, "7", _
             "Between 5 And 16", "ÕÃ„ «·Œÿ „‰ 5 ≈·Ï 16", "ÕÃ„ «·Œÿ", ""
    AddField tdf, "ScalePrefixes", "TEXT", 20, False, "", _
             "", "", "»«œ∆«  »«—ﬂÊœ «·„Ì“«‰", "„À· 20,21 (docs/86): »«—ﬂÊœ „‰ 13 —ﬁ„« Ì»œ√ »≈Õœ«Â« = —„“ «·’‰› À„ «·Ê“‰ √Ê «·”⁄—∫ ›«—€ = ·« „Ì“«‰"
    AddField tdf, "ScaleItemDigits", "BYTE", 0, True, "5", _
             "Between 4 And 6", "„‰ 4 ≈·Ï 6 √—ﬁ«„", "⁄œœ √—ﬁ«„ —„“ «·’‰› ›Ì »«—ﬂÊœ «·„Ì“«‰", ""
    AddField tdf, "ScaleValueKind", "TEXT", 6, True, """WEIGHT""", _
             "In (""WEIGHT"",""PRICE"")", "WEIGHT = «·Ê“‰ »«·Ã—«„° PRICE = «·”⁄— »«·Â··… √Ê «·ﬁ—‘", "»«—ﬂÊœ «·„Ì“«‰ ÌÕ„·", ""
    AddIndex tdf, "PrimaryKey", "LabelSettingID", True, True, False
    EndTable tdf, "≈⁄œ«œ«  „·’ﬁ«  «·»«—ﬂÊœ: ”Ã· Ê«Õœ: „ﬁ«” «·„·’ﬁ Ê«·Ê—ﬁ Ê«·ÂÊ«„‘° ÊÕÃ„ «·»«—ﬂÊœ° Ê«·‰’Ê’ √⁄·«Â Ê√”›·Â.", "", ""
End Sub

Private Sub CreateTable_EInvoiceLog()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "EInvoiceLog") Then Exit Sub
    AddField tdf, "LogID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·”Ã·", ""
    AddField tdf, "LoggedAt", "DATETIME", 0, True, "Now()", _
             "", "", "«·Êﬁ ", ""
    AddField tdf, "Country", "TEXT", 2, True, "", _
             "", "", "«·œÊ·…", ""
    AddField tdf, "DocKind", "TEXT", 10, False, "", _
             "", "", "‰Ê⁄ «·„” ‰œ", "SALE √Ê RETURN° ›«—€ ·ÿ·»«  «·ÃÂ«“"
    AddField tdf, "DocID", "LONG", 0, False, "", _
             "", "", "—ﬁ„ «·„” ‰œ «·œ«Œ·Ì", ""
    AddField tdf, "DocNumber", "TEXT", 30, False, "", _
             "", "", "—ﬁ„ «·„” ‰œ", ""
    AddField tdf, "Action", "TEXT", 20, True, "", _
             "", "", "«·⁄„·Ì…", "SEND° STATUS° TOKEN° ONBOARD..."
    AddField tdf, "Endpoint", "TEXT", 255, False, "", _
             "", "", "«·⁄‰Ê«‰", ""
    AddField tdf, "HttpStatus", "INT", 0, False, "0", _
             "", "", "—„“ «·—œ", ""
    AddField tdf, "Result", "TEXT", 12, True, "", _
             "In (""OK"",""WARNING"",""REJECTED"",""ERROR"",""NETWORK"")", "‰ ÌÃ… €Ì— „⁄—Ê›…", "«·‰ ÌÃ…", ""
    AddField tdf, "Message", "TEXT", 255, False, "", _
             "", "", "«·—”«·…", ""
    AddField tdf, "RequestBody", "MEMO", 0, False, "", _
             "", "", "«·ÿ·»", ""
    AddField tdf, "ResponseBody", "MEMO", 0, False, "", _
             "", "", "«·—œ", ""
    AddField tdf, "DurationMs", "LONG", 0, False, "0", _
             "", "", "«·„œ… („··Ì À«‰Ì…)", ""
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "«·„ÊŸ›", "»œÊ‰ ⁄·«ﬁ…: Employees ﬁ—Ì» „‰ Õœ «·›Â«—”"
    AddIndex tdf, "PrimaryKey", "LogID", True, True, False
    AddIndex tdf, "IX_LoggedAt", "LoggedAt", False, False, False
    AddIndex tdf, "IX_DocKind_DocID", "DocKind,DocID", False, False, False
    EndTable tdf, "”Ã· «·›« Ê—… «·≈·ﬂ —Ê‰Ì…: ﬂ· ÿ·» ··„‰ŸÊ„… «·≈·ﬂ —Ê‰Ì… (ÂÌ∆… «·“ﬂ«… Ê«·÷—Ì»… Ê«·Ã„«—ﬂ √Ê „’·Õ… «·÷—«∆» «·„’—Ì…) Ê—œÂ: «·≈—”«· Ê«·«” ⁄·«„ Ê ”ÃÌ· «·ÃÂ«“.", "", ""
End Sub

Private Sub CreateTable_OfficeSyncLog()
    Dim tdf As DAO.TableDef
    If Not BeginTable(tdf, "OfficeSyncLog") Then Exit Sub
    AddField tdf, "OfficeSyncLogID", "AUTO", 0, False, "", _
             "", "", "—ﬁ„ «·”Ã·", ""
    AddField tdf, "RunAt", "DATETIME", 0, True, "Now()", _
             "", "", "«·Êﬁ ", ""
    AddField tdf, "ComputerName", "TEXT", 64, False, "", _
             "", "", "«·ÃÂ«“", ""
    AddField tdf, "RunKind", "TEXT", 10, True, """MANUAL""", _
             "In (""AUTO"",""MANUAL"")", "AUTO =  ·ﬁ«∆Ì° MANUAL = ÌœÊÌ", "ÿ—Ìﬁ… «· ‘€Ì·", ""
    AddField tdf, "JournalAdded", "LONG", 0, False, "0", _
             "", "", "ﬁÌÊœ ÃœÌœ…", ""
    AddField tdf, "JournalUpdated", "LONG", 0, False, "0", _
             "", "", "ﬁÌÊœ „⁄œ¯·…", ""
    AddField tdf, "JournalRemoved", "LONG", 0, False, "0", _
             "", "", "ﬁÌÊœ „Õ–Ê›…", ""
    AddField tdf, "EInvoicesSent", "LONG", 0, False, "0", _
             "", "", "›Ê« Ì— √ı—”· ", ""
    AddField tdf, "EInvoicesFailed", "LONG", 0, False, "0", _
             "", "", "›Ê« Ì— ·„  ı—”·", ""
    AddField tdf, "EInvoicesChecked", "LONG", 0, False, "0", _
             "", "", "›Ê« Ì—  „  „ «»⁄ Â«", ""
    AddField tdf, "Problem", "TEXT", 255, False, "", _
             "", "", "«·„‘ﬂ·…", "›«—€ =  „ »·« „‘ﬂ·…"
    AddField tdf, "EmployeeID", "LONG", 0, False, "", _
             "", "", "«·„ÊŸ›", "»œÊ‰ ⁄·«ﬁ…: Employees ﬁ—Ì» „‰ Õœ «·›Â«—”"
    AddIndex tdf, "PrimaryKey", "OfficeSyncLogID", True, True, False
    AddIndex tdf, "IX_RunAt", "RunAt", False, False, False
    EndTable tdf, "”Ã· „Â«„ «·„ﬂ »: ﬂ·  ‘€Ì· ·„Â«„ «·„ﬂ » ›Ì Access:  ÕœÌÀ «·ﬁÌÊœ „‰ „” ‰œ«  «·ÊÌ» Ê‰ﬁ«ÿ «·»Ì⁄ Ê ÿ»Ìﬁ «·„‰œÊ»° Ê≈—”«· «·›Ê« Ì— «·≈·ﬂ —Ê‰Ì… «·„⁄·¯ﬁ… Ê„ «»⁄ Â«.", "", ""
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
    ExecSeed "INSERT INTO [Settings] ([SettingID], [StoreName], [CountryCode], [VATRate], [PricesIncludeVAT], [AllowNegativeStock], [CurrencyCode], [DefaultCustomerID], [ZatcaPhase], [LastInvoiceHash], [BackupKeepCount], [SlowMovingDays], [ReceiptFooter]) VALUES (1, '«”„ «·„Õ·', 'SA', 0.15, True, False, 'SAR', 1, 1, 'NWZlY2ViNjZmZmM4NmYzOGQ5NTI3ODZjNmQ2OTZjNzljMmRiYzIzOWRkNGU5MWI0NjcyOWQ3M2EyN2ZiNTdlOQ==', 30, 90, '‘ﬂ—« ·“Ì«— ﬂ„')"
    EndSeed "Settings", 1
End Sub

Private Sub Seed_Sequences()
    If Not BeginSeed("Sequences", True) Then Exit Sub
    SeedRow "[SequenceName] = 'SALES_INVOICE'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('SALES_INVOICE', 'INV-', 1, 6, '›Ê« Ì— «·„»Ì⁄« ')"
    SeedRow "[SequenceName] = 'SALES_RETURN'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('SALES_RETURN', 'CRN-', 1, 6, '„— Ã⁄«  «·„»Ì⁄«  (≈‘⁄«— œ«∆‰)')"
    SeedRow "[SequenceName] = 'PURCHASE_INVOICE'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('PURCHASE_INVOICE', 'PUR-', 1, 6, '›Ê« Ì— «·„‘ —Ì« ')"
    SeedRow "[SequenceName] = 'PURCHASE_RETURN'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('PURCHASE_RETURN', 'PRT-', 1, 6, '„— Ã⁄«  «·„‘ —Ì« ')"
    SeedRow "[SequenceName] = 'CUSTOMER_PAYMENT'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('CUSTOMER_PAYMENT', 'RCV-', 1, 6, '”‰œ«  «·ﬁ»÷ „‰ «·⁄„·«¡')"
    SeedRow "[SequenceName] = 'SUPPLIER_PAYMENT'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('SUPPLIER_PAYMENT', 'PAY-', 1, 6, '”‰œ«  «·’—› ··„Ê—œÌ‰')"
    SeedRow "[SequenceName] = 'EXPENSE'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('EXPENSE', 'EXP-', 1, 6, '«·„’—Ê›« ')"
    SeedRow "[SequenceName] = 'SALES_REP'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('SALES_REP', 'REP-', 1, 3, '√ﬂÊ«œ «·„‰œÊ»Ì‰')"
    SeedRow "[SequenceName] = 'COMMISSION_RUN'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('COMMISSION_RUN', 'COM-', 1, 5, '„”Ì—«  «·⁄„Ê·« ')"
    SeedRow "[SequenceName] = 'STOCK_COUNT'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('STOCK_COUNT', 'CNT-', 1, 5, 'Ã·”«  «·Ã—œ')"
    SeedRow "[SequenceName] = 'STOCK_ADJUST'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('STOCK_ADJUST', 'ADJ-', 1, 6, 'Õ—ﬂ«  «·„Œ“Ê‰ «·ÌœÊÌ…')"
    SeedRow "[SequenceName] = 'STOCK_TRANSFER'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('STOCK_TRANSFER', 'STT-', 1, 6, '«· ÕÊÌ· »Ì‰ «·„Œ«“‰')"
    SeedRow "[SequenceName] = 'STOCK_ISSUE'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('STOCK_ISSUE', 'SIS-', 1, 6, '”‰œ«  «·’—› «·„Œ“‰Ì')"
    SeedRow "[SequenceName] = 'STOCK_RECEIPT'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('STOCK_RECEIPT', 'SRC-', 1, 6, '”‰œ«  «·«” ·«„ «·„Œ“‰Ì')"
    SeedRow "[SequenceName] = 'DELIVERY_NOTE'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('DELIVERY_NOTE', 'DLV-', 1, 6, '√–Ê‰«  «· ”·Ì„ ··⁄„·«¡')"
    SeedRow "[SequenceName] = 'RECEIPT_NOTE'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('RECEIPT_NOTE', 'GRN-', 1, 6, '√–Ê‰«  «·«” ·«„ „‰ «·„Ê—œÌ‰')"
    SeedRow "[SequenceName] = 'SALES_ORDER'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('SALES_ORDER', 'SO-', 1, 6, 'ÿ·»Ì«  «·⁄„·«¡')"
    SeedRow "[SequenceName] = 'PURCHASE_ORDER'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('PURCHASE_ORDER', 'PO-', 1, 6, '√Ê«„— «·‘—«¡')"
    SeedRow "[SequenceName] = 'QUOTATION'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('QUOTATION', 'QT-', 1, 6, '⁄—Ê÷ «·√”⁄«— ··⁄„·«¡')"
    SeedRow "[SequenceName] = 'SERIAL_REPAIR'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('SERIAL_REPAIR', 'RPR-', 1, 6, 'ÿ·»«  «·’Ì«‰… Ê«·÷„«‰')"
    SeedRow "[SequenceName] = 'LOYALTY_COUPON'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('LOYALTY_COUPON', 'LP-', 1, 6, 'ﬂÊ»Ê‰«  «” »œ«· ‰ﬁ«ÿ «·Ê·«¡')"
    SeedRow "[SequenceName] = 'GIFT_CARD'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('GIFT_CARD', 'GC-', 1, 6, '»ÿ«ﬁ«  «·Âœ«Ì«')"
    SeedRow "[SequenceName] = 'LANDED_COST'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('LANDED_COST', 'LC-', 1, 6, ' ﬂ«·Ì› «·«” Ì—«œ ⁄·Ï ›Ê« Ì— «·‘—«¡')"
    SeedRow "[SequenceName] = 'ASSEMBLY'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('ASSEMBLY', 'ASM-', 1, 6, '√Ê«„— «· Ã„Ì⁄ Ê«· ’‰Ì⁄')"
    SeedRow "[SequenceName] = 'HR_CONTRACT'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('HR_CONTRACT', 'HRC-', 1, 6, '⁄ﬁÊœ «·„ÊŸ›Ì‰')"
    SeedRow "[SequenceName] = 'APPROVAL'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('APPROVAL', 'APR-', 1, 6, 'ÿ·»«  «·«⁄ „«œ')"
    SeedRow "[SequenceName] = 'REP_DAY'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('REP_DAY', 'RD-', 1, 6, '√Ì«„ «·„‰œÊ»Ì‰ («·»Ì⁄ „‰ «·”Ì«—…)')"
    SeedRow "[SequenceName] = 'PRODUCT_CODE'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('PRODUCT_CODE', 'P', 1, 5, '√ﬂÊ«œ «·„‰ Ã« ')"
    SeedRow "[SequenceName] = 'ZATCA_ICV'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('ZATCA_ICV', Null, 1, 0, '⁄œ¯«œ ICV ·„” ‰œ«  ›« Ê—…')"
    SeedRow "[SequenceName] = 'CASH_IN'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('CASH_IN', 'CIN-', 1, 6, '”‰œ«  ﬁ»÷ «·‰ﬁœÌ… («·Œ“Ì‰…)')"
    SeedRow "[SequenceName] = 'CASH_OUT'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('CASH_OUT', 'COT-', 1, 6, '”‰œ«  ’—› «·‰ﬁœÌ… («·Œ“Ì‰…)')"
    SeedRow "[SequenceName] = 'CASH_TRANSFER'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('CASH_TRANSFER', 'TRF-', 1, 6, '«· ÕÊÌ· »Ì‰ «·’‰«œÌﬁ')"
    SeedRow "[SequenceName] = 'CASH_CLOSING'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('CASH_CLOSING', 'CLS-', 1, 6, ' ’›Ì… ÌÊ„Ì… «·ﬂ«‘Ì—')"
    SeedRow "[SequenceName] = 'JOURNAL'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('JOURNAL', 'JV-', 1, 6, 'ﬁÌÊœ «·ÌÊ„Ì…')"
    SeedRow "[SequenceName] = 'MANUAL_ENTRY'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('MANUAL_ENTRY', 'MJ-', 1, 6, '«·ﬁÌÊœ «·ÌœÊÌ…')"
    SeedRow "[SequenceName] = 'BANK_TX'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('BANK_TX', 'BNK-', 1, 6, '«·Õ—ﬂ«  «·»‰ﬂÌ…')"
    SeedRow "[SequenceName] = 'BANK_RECON'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('BANK_RECON', 'REC-', 1, 6, '«· ”ÊÌ«  «·»‰ﬂÌ…')"
    SeedRow "[SequenceName] = 'CHEQUE'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('CHEQUE', 'CHQ-', 1, 6, '«·‘Ìﬂ«  «·Ê«—œ… Ê«·’«œ—…')"
    SeedRow "[SequenceName] = 'FIXED_ASSET'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('FIXED_ASSET', 'FA-', 1, 5, '«·√’Ê· «·À«» …')"
    SeedRow "[SequenceName] = 'PAYROLL'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('PAYROLL', 'PAY-', 1, 5, '„”Ì—«  «·—Ê« »')"
    SeedRow "[SequenceName] = 'DEPRECIATION'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('DEPRECIATION', 'DEP-', 1, 6, 'ﬁÌÊœ «·≈Â·«ﬂ «·‘Â—Ì…')"
    SeedRow "[SequenceName] = 'ASSET_REVAL'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('ASSET_REVAL', 'AR-', 1, 5, '≈⁄«œ…  ﬁÌÌ„ «·√’Ê· «·À«» …')"
    SeedRow "[SequenceName] = 'ASSET_TRANSFER'", "INSERT INTO [Sequences] ([SequenceName], [Prefix], [NextValue], [PadLength], [Description]) VALUES ('ASSET_TRANSFER', 'AT-', 1, 5, '‰ﬁ· «·√’Ê· «·À«» … »Ì‰ „—«ﬂ“ «· ﬂ·›…')"
    EndSeed "Sequences", 43
End Sub

Private Sub Seed_Roles()
    If Not BeginSeed("Roles", False) Then Exit Sub
    ExecSeed "INSERT INTO [Roles] ([RoleID], [RoleCode], [RoleName], [Description]) VALUES (1, 'ADMIN', '„œÌ— «·‰Ÿ«„', 'Ã„Ì⁄ «·’·«ÕÌ« ')"
    ExecSeed "INSERT INTO [Roles] ([RoleID], [RoleCode], [RoleName], [Description]) VALUES (2, 'MANAGER', '„œÌ—', '«·„»Ì⁄«  Ê«·„‘ —Ì«  Ê«·„Œ“Ê‰ Ê«· ﬁ«—Ì—')"
    ExecSeed "INSERT INTO [Roles] ([RoleID], [RoleCode], [RoleName], [Description]) VALUES (3, 'CASHIER', 'ﬂ«‘Ì—', '«·„»Ì⁄«  Ê«·⁄„·«¡ ›ﬁÿ')"
    EndSeed "Roles", 3
End Sub

Private Sub Seed_Permissions()
    If Not BeginSeed("Permissions", True) Then Exit Sub
    If SeedRow("[PermissionKey] = 'SALES_POS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('SALES_POS', '‰ﬁÿ… «·»Ì⁄', '«·„»Ì⁄« ', 10)") Then GrantNewPermission "SALES_POS", "1,2,3"
    If SeedRow("[PermissionKey] = 'SALES_VIEW'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('SALES_VIEW', '⁄—÷ Ê≈⁄«œ… ÿ»«⁄… «·›Ê« Ì—', '«·„»Ì⁄« ', 11)") Then GrantNewPermission "SALES_VIEW", "1,2,3"
    If SeedRow("[PermissionKey] = 'SALES_RETURN'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('SALES_RETURN', '„— Ã⁄«  «·„»Ì⁄« ', '«·„»Ì⁄« ', 12)") Then GrantNewPermission "SALES_RETURN", "1,2"
    If SeedRow("[PermissionKey] = 'PRICE_OVERRIDE'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('PRICE_OVERRIDE', ' ⁄œÌ· ”⁄— «·»Ì⁄ ›Ì «·›« Ê—…', '«·„»Ì⁄« ', 13)") Then GrantNewPermission "PRICE_OVERRIDE", "1,2"
    If SeedRow("[PermissionKey] = 'DISCOUNT_OVERRIDE'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('DISCOUNT_OVERRIDE', 'Œ’„ √⁄·Ï „‰ «·Õœ «·„”„ÊÕ', '«·„»Ì⁄« ', 14)") Then GrantNewPermission "DISCOUNT_OVERRIDE", "1,2"
    If SeedRow("[PermissionKey] = 'ALLOW_NEGATIVE_STOCK'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('ALLOW_NEGATIVE_STOCK', '«·»Ì⁄ »ﬂ„Ì… √ﬂ»— „‰ «·„ Ê›—', '«·„»Ì⁄« ', 15)") Then GrantNewPermission "ALLOW_NEGATIVE_STOCK", "1"
    If SeedRow("[PermissionKey] = 'SALES_ORDERS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('SALES_ORDERS', 'ÿ·»Ì«  «·⁄„·«¡: «· ”ÃÌ· Ê«·«⁄ „«œ Ê«· ÃÂÌ“ Ê«·≈·€«¡', '«·„»Ì⁄« ', 16)") Then GrantNewPermission "SALES_ORDERS", "1,2"
    If SeedRow("[PermissionKey] = 'REP_DAYS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('REP_DAYS', 'ÌÊ„ «·„‰œÊ»:  Õ„Ì· «·”Ì«—… Ê«·»Ì⁄ »«”„Â Ê ”ÊÌ Â', '«·„»Ì⁄« ', 17)") Then GrantNewPermission "REP_DAYS", "1,2"
    If SeedRow("[PermissionKey] = 'REP_ROUTES'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('REP_ROUTES', 'Œÿ «·”Ì— Ê“Ì«—«  «·„‰œÊ»Ì‰ Ê√”⁄«—Â„', '«·„»Ì⁄« ', 18)") Then GrantNewPermission "REP_ROUTES", "1,2"
    If SeedRow("[PermissionKey] = 'QUOTATIONS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('QUOTATIONS', '⁄—Ê÷ «·√”⁄«— ··⁄„·«¡: «· ”ÃÌ· Ê«·≈’œ«— Ê«· ÕÊÌ·', '«·„»Ì⁄« ', 19)") Then GrantNewPermission "QUOTATIONS", "1,2"
    If SeedRow("[PermissionKey] = 'CUSTOMERS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('CUSTOMERS', '≈œ«—… «·⁄„·«¡', '«·⁄„·«¡', 20)") Then GrantNewPermission "CUSTOMERS", "1,2,3"
    If SeedRow("[PermissionKey] = 'CUSTOMER_PAYMENTS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('CUSTOMER_PAYMENTS', '”‰œ«  «·ﬁ»÷', '«·⁄„·«¡', 21)") Then GrantNewPermission "CUSTOMER_PAYMENTS", "1,2,3"
    If SeedRow("[PermissionKey] = 'INSTALLMENTS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('INSTALLMENTS', '«·»Ì⁄ »«· ﬁ”Ìÿ: Ãœ«Ê· «·√ﬁ”«ÿ Ê Õ’Ì·Â«', '«·⁄„·«¡', 22)") Then GrantNewPermission "INSTALLMENTS", "1,2"
    If SeedRow("[PermissionKey] = 'LOYALTY'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('LOYALTY', '‰ﬁ«ÿ «·Ê·«¡ Ê»ÿ«ﬁ«  «·Âœ«Ì«', '«·⁄„·«¡', 23)") Then GrantNewPermission "LOYALTY", "1,2"
    If SeedRow("[PermissionKey] = 'PURCHASES'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('PURCHASES', '›Ê« Ì— «·„‘ —Ì« ', '«·„‘ —Ì« ', 30)") Then GrantNewPermission "PURCHASES", "1,2"
    If SeedRow("[PermissionKey] = 'PURCHASE_RETURN'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('PURCHASE_RETURN', '„— Ã⁄«  «·„‘ —Ì« ', '«·„‘ —Ì« ', 31)") Then GrantNewPermission "PURCHASE_RETURN", "1,2"
    If SeedRow("[PermissionKey] = 'PURCHASE_ORDERS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('PURCHASE_ORDERS', '√Ê«„— «·‘—«¡ Ê«ﬁ —«Õ «·‘—«¡', '«·„‘ —Ì« ', 32)") Then GrantNewPermission "PURCHASE_ORDERS", "1,2"
    If SeedRow("[PermissionKey] = 'LANDED_COSTS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('LANDED_COSTS', ' ﬂ«·Ì› «·«” Ì—«œ:  Ê“Ì⁄Â« ⁄·Ï √’‰«› ›« Ê—… «·‘—«¡ Ê —ÕÌ·Â«', '«·„‘ —Ì« ', 33)") Then GrantNewPermission "LANDED_COSTS", "1,2"
    If SeedRow("[PermissionKey] = 'SUPPLIERS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('SUPPLIERS', '≈œ«—… «·„Ê—œÌ‰', '«·„Ê—œÊ‰', 40)") Then GrantNewPermission "SUPPLIERS", "1,2"
    If SeedRow("[PermissionKey] = 'SUPPLIER_PAYMENTS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('SUPPLIER_PAYMENTS', '”‰œ«  «·’—›', '«·„Ê—œÊ‰', 41)") Then GrantNewPermission "SUPPLIER_PAYMENTS", "1,2"
    If SeedRow("[PermissionKey] = 'PRODUCTS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('PRODUCTS', '≈œ«—… «·„‰ Ã«  Ê«·√”⁄«—', '«·„Œ“Ê‰', 50)") Then GrantNewPermission "PRODUCTS", "1,2"
    If SeedRow("[PermissionKey] = 'INVENTORY_ADJUST'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('INVENTORY_ADJUST', '≈÷«›… ÊŒ’„ „Œ“Ê‰ ÌœÊÌ', '«·„Œ“Ê‰', 51)") Then GrantNewPermission "INVENTORY_ADJUST", "1,2"
    If SeedRow("[PermissionKey] = 'SERIALS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('SERIALS', '«·√—ﬁ«„ «· ”·”·Ì… Ê«·÷„«‰ Ê«·’Ì«‰…', '«·„Œ“Ê‰', 53)") Then GrantNewPermission "SERIALS", "1,2"
    If SeedRow("[PermissionKey] = 'BATCHES'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('BATCHES', '«· ‘€Ì·«  Ê Ê«—ÌŒ «·«‰ Â«¡ Ê«·≈ ·«›', '«·„Œ“Ê‰', 53)") Then GrantNewPermission "BATCHES", "1,2"
    If SeedRow("[PermissionKey] = 'STOCK_COUNT'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('STOCK_COUNT', '«·Ã—œ', '«·„Œ“Ê‰', 52)") Then GrantNewPermission "STOCK_COUNT", "1,2"
    If SeedRow("[PermissionKey] = 'STOCK_TRANSFER'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('STOCK_TRANSFER', '«· ÕÊÌ· »Ì‰ «·„Œ«“‰: «·≈—”«· Ê«·«” ·«„', '«·„Œ“Ê‰', 53)") Then GrantNewPermission "STOCK_TRANSFER", "1,2"
    If SeedRow("[PermissionKey] = 'STOCK_DOCS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('STOCK_DOCS', '”‰œ«  «·’—› Ê«·«” ·«„ «·„Œ“‰Ì ÊÃÂ« Â«', '«·„Œ“Ê‰', 54)") Then GrantNewPermission "STOCK_DOCS", "1,2"
    If SeedRow("[PermissionKey] = 'STOCK_NOTES'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('STOCK_NOTES', '√–Ê‰«  «· ”·Ì„ ··⁄„·«¡ Ê«·«” ·«„ „‰ «·„Ê—œÌ‰', '«·„Œ“Ê‰', 55)") Then GrantNewPermission "STOCK_NOTES", "1,2"
    If SeedRow("[PermissionKey] = 'ASSEMBLY'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('ASSEMBLY', '«· Ã„Ì⁄ Ê«· ’‰Ì⁄: „ﬂÊ‰«  «·√’‰«› Ê√Ê«„— «· Ã„Ì⁄', '«·„Œ“Ê‰', 56)") Then GrantNewPermission "ASSEMBLY", "1,2"
    If SeedRow("[PermissionKey] = 'EXPENSES'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('EXPENSES', '«·„’—Ê›« ', '«·„’—Ê›« ', 60)") Then GrantNewPermission "EXPENSES", "1,2"
    If SeedRow("[PermissionKey] = 'CASH_BOX'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('CASH_BOX', '«·Œ“Ì‰…: ”‰œ«  «·ﬁ»÷ Ê«·’—› Ê«· ÕÊÌ· Ê«·’‰«œÌﬁ', '«·Œ“Ì‰…', 65)") Then GrantNewPermission "CASH_BOX", "1,2"
    If SeedRow("[PermissionKey] = 'CASH_CLOSING'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('CASH_CLOSING', ' ’›Ì… ÌÊ„Ì… «·ﬂ«‘Ì—', '«·Œ“Ì‰…', 66)") Then GrantNewPermission "CASH_CLOSING", "1,2,3"
    If SeedRow("[PermissionKey] = 'CASH_ALL_BOXES'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('CASH_ALL_BOXES', '«·’—› Ê«· ÕÊÌ· „‰ ﬂ· «·’‰«œÌﬁ (·« „‰ ’‰«œÌﬁÂ ›ﬁÿ)', '«·Œ“Ì‰…', 69)") Then GrantNewPermission "CASH_ALL_BOXES", "1,2"
    If SeedRow("[PermissionKey] = 'JOURNAL'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('JOURNAL', 'ﬁÌÊœ «·ÌÊ„Ì… Êœ·Ì· «·Õ”«»«  Ê„Ì“«‰ «·„—«Ã⁄…', '«·Õ”«»« ', 75)") Then GrantNewPermission "JOURNAL", "1,2"
    If SeedRow("[PermissionKey] = 'MANUAL_ENTRY'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('MANUAL_ENTRY', '«·ﬁÌÊœ «·ÌœÊÌ…: ≈÷«›… Ê ⁄œÌ· ÊÕ–›', '«·Õ”«»« ', 76)") Then GrantNewPermission "MANUAL_ENTRY", "1,2"
    If SeedRow("[PermissionKey] = 'PERIOD_CLOSE'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('PERIOD_CLOSE', '≈ﬁ›«· «·› —«  Ê«·”‰… «·„«·Ì… Ê≈⁄«œ… › ÕÂ«', '«·Õ”«»« ', 77)") Then GrantNewPermission "PERIOD_CLOSE", "1"
    If SeedRow("[PermissionKey] = 'VAT_RETURN'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('VAT_RETURN', '≈ﬁ—«— ÷—Ì»… «·ﬁÌ„… «·„÷«›…: «·«⁄ „«œ Ê«·”œ«œ', '«·Õ”«»« ', 78)") Then GrantNewPermission "VAT_RETURN", "1,2"
    If SeedRow("[PermissionKey] = 'BANKS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('BANKS', '«·»‰Êﬂ: «·Õ”«»«  Ê«·Õ—ﬂ«  «·»‰ﬂÌ… Ê«· ”ÊÌ… «·»‰ﬂÌ…', '«·Œ“Ì‰…', 67)") Then GrantNewPermission "BANKS", "1,2"
    If SeedRow("[PermissionKey] = 'CHEQUES'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('CHEQUES', '«·‘Ìﬂ«  «·Ê«—œ… Ê«·’«œ—…: «· ”ÃÌ· Ê«· Õ’Ì· Ê«·«— œ«œ', '«·Œ“Ì‰…', 68)") Then GrantNewPermission "CHEQUES", "1,2"
    If SeedRow("[PermissionKey] = 'FIXED_ASSETS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('FIXED_ASSETS', '«·√’Ê· «·À«» … Ê«·≈Â·«ﬂ', '«·Õ”«»« ', 79)") Then GrantNewPermission "FIXED_ASSETS", "1,2"
    If SeedRow("[PermissionKey] = 'PAYROLL'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('PAYROLL', '„”Ì— «·—Ê« »: «·≈⁄œ«œ Ê«· —ÕÌ· Ê«·’—›', '«·Õ”«»« ', 80)") Then GrantNewPermission "PAYROLL", "1,2"
    If SeedRow("[PermissionKey] = 'BUDGET'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('BUDGET', '«·„Ê«“‰… «· ﬁœÌ—Ì…: «·≈⁄œ«œ Ê«·„ﬁ«—‰… »«·›⁄·Ì', '«·Õ”«»« ', 81)") Then GrantNewPermission "BUDGET", "1,2"
    If SeedRow("[PermissionKey] = 'HR'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('HR', '«·„Ê«—œ «·»‘—Ì…: ÊÀ«∆ﬁ «·„ÊŸ›Ì‰ Ê⁄ﬁÊœÂ„ Ê«·Õ÷Ê— Ê«·«‰’—«›', '«·Õ”«»« ', 82)") Then GrantNewPermission "HR", "1,2"
    If SeedRow("[PermissionKey] = 'CURRENCIES'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('CURRENCIES', '«·⁄„·«  Ê√”⁄«—Â«', '«·Õ”«»« ', 84)") Then GrantNewPermission "CURRENCIES", "1,2"
    If SeedRow("[PermissionKey] = 'OPENING_BALANCES'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('OPENING_BALANCES', '√—’œ… »œ«Ì… «· ‘€Ì·:  «—ÌŒÂ« Ê√—’œ… «·Õ”«»«  Ê«·⁄„·«¡ Ê«·„Ê—œÌ‰ Ê«·’‰«œÌﬁ Ê«·»‰Êﬂ Ê«·„Œ“Ê‰', '«·Õ”«»« ', 85)") Then GrantNewPermission "OPENING_BALANCES", "1,2"
    If SeedRow("[PermissionKey] = 'SALES_REPS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('SALES_REPS', '«·„‰œÊ»Ì‰: «·»Ì«‰«  Ê«·√Âœ«› Ê«·⁄„Ê·«  Ê ﬁ«—Ì—Â„', '«·„»Ì⁄« ', 15)") Then GrantNewPermission "SALES_REPS", "1,2"
    If SeedRow("[PermissionKey] = 'REPORTS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('REPORTS', '«· ﬁ«—Ì— «· ‘€Ì·Ì…', '«· ﬁ«—Ì—', 70)") Then GrantNewPermission "REPORTS", "1,2"
    If SeedRow("[PermissionKey] = 'REPORTS_PROFIT'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('REPORTS_PROFIT', ' ﬁ«—Ì— «·√—»«Õ Ê«·÷—Ì»…', '«· ﬁ«—Ì—', 71)") Then GrantNewPermission "REPORTS_PROFIT", "1,2"
    If SeedRow("[PermissionKey] = 'DASHBOARD_FINANCIAL'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('DASHBOARD_FINANCIAL', '«·√—ﬁ«„ «·„«·Ì… ›Ì ·ÊÕ… «· Õﬂ„', '«· ﬁ«—Ì—', 72)") Then GrantNewPermission "DASHBOARD_FINANCIAL", "1,2"
    If SeedRow("[PermissionKey] = 'SETTINGS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('SETTINGS', '≈⁄œ«œ«  «·„Õ·', '«·‰Ÿ«„', 80)") Then GrantNewPermission "SETTINGS", "1"
    If SeedRow("[PermissionKey] = 'USERS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('USERS', '«·„” Œœ„Ê‰ Ê«·’·«ÕÌ« ', '«·‰Ÿ«„', 81)") Then GrantNewPermission "USERS", "1"
    If SeedRow("[PermissionKey] = 'BACKUP'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('BACKUP', '«·‰”Œ «·«Õ Ì«ÿÌ', '«·‰Ÿ«„', 82)") Then GrantNewPermission "BACKUP", "1"
    If SeedRow("[PermissionKey] = 'APPROVALS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('APPROVALS', '”Ì— «·«⁄ „«œ: „” ÊÌ«  «·«⁄ „«œ Ê„ «»⁄… ﬂ· «·ÿ·»« ', '«·‰Ÿ«„', 86)") Then GrantNewPermission "APPROVALS", "1"
    If SeedRow("[PermissionKey] = 'ATTACHMENTS'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('ATTACHMENTS', '«·„—›ﬁ« : ≈—›«ﬁ «·„·›«  »«·„” ‰œ«  Ê› ÕÂ« ÊÕ–›Â«', '«·‰Ÿ«„', 87)") Then GrantNewPermission "ATTACHMENTS", "1,2"
    If SeedRow("[PermissionKey] = 'MESSAGES'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('MESSAGES', '«·—”«∆·: ≈—”«· «·›Ê« Ì— Ê«· –ﬂÌ— »«·”œ«œ ÊÃ«Â“Ì… «·ÿ·»Ì«  »—”«·… ‰’Ì… √Ê Ê« ”«»', '«·„»Ì⁄« ', 88)") Then GrantNewPermission "MESSAGES", "1,2"
    If SeedRow("[PermissionKey] = 'SQL_SERVER'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('SQL_SERVER', 'ﬁ«⁄œ… SQL Server: «·« ’«· Ê‰ﬁ· «·»Ì«‰«  Ê ‘€Ì· «·»—‰«„Ã ⁄·Ï «·Œ«œ„', '«·‰Ÿ«„', 84)") Then GrantNewPermission "SQL_SERVER", "1"
    If SeedRow("[PermissionKey] = 'OFFICE_SYNC'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('OFFICE_SYNC', '„Â«„ «·„ﬂ »:  ÕœÌÀ «·ﬁÌÊœ Ê≈—”«· «·›Ê« Ì— «·≈·ﬂ —Ê‰Ì… ·„” ‰œ«  «·ÊÌ» Ê‰ﬁ«ÿ «·»Ì⁄', '«·‰Ÿ«„', 85)") Then GrantNewPermission "OFFICE_SYNC", "1"
    If SeedRow("[PermissionKey] = 'AUDIT_LOG'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('AUDIT_LOG', '”Ã· «· œﬁÌﬁ: „‰ √÷«› √Ê ⁄œ¯· √Ê Õ–›° Ê«·ﬁÌ„ ﬁ»· Ê»⁄œ', '«·‰Ÿ«„', 83)") Then GrantNewPermission "AUDIT_LOG", "1"
    If SeedRow("[PermissionKey] = 'EINVOICE'", "INSERT INTO [Permissions] ([PermissionKey], [PermissionName], [ModuleName], [SortOrder]) VALUES ('EINVOICE', '«·›« Ê—… «·≈·ﬂ —Ê‰Ì…: «·„ «»⁄… Ê≈⁄«œ… «·≈—”«·', '«·„»Ì⁄« ', 16)") Then GrantNewPermission "EINVOICE", "1,2"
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
    ExecSeed "INSERT INTO [Employees] ([EmployeeID], [EmployeeName], [JobTitle], [Username], [RoleID], [MaxDiscountPercent], [MustChangePassword], [IsActive]) VALUES (1, '„œÌ— «·‰Ÿ«„', '„œÌ— «·‰Ÿ«„', 'admin', 1, 1, True, True)"
    EndSeed "Employees", 1
End Sub

Private Sub Seed_Screens()
    If Not BeginSeed("Screens", True) Then Exit Sub
    SeedRow "[ScreenName] = 'frmPOS'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmPOS', '‰ﬁÿ… «·»Ì⁄ («·„Õ·« )', '«·„»Ì⁄« ', 10, 'SALES_POS', True, False, False)"
    SeedRow "[ScreenName] = 'frmTouchPOS'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmTouchPOS', '‰ﬁÿ… «·»Ì⁄ («·„ÿ«⁄„)', '«·„»Ì⁄« ', 20, 'SALES_POS', True, False, False)"
    SeedRow "[ScreenName] = 'frmCafePOS'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCafePOS', '‰ﬁÿ… «·»Ì⁄ («·ﬂ«›ÌÂ« )', '«·„»Ì⁄« ', 30, 'SALES_POS', True, False, False)"
    SeedRow "[ScreenName] = 'frmSalesInvoice'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSalesInvoice', '⁄—÷ «·›Ê« Ì— Ê≈⁄«œ… ÿ»«⁄ Â«', '«·„»Ì⁄« ', 40, 'SALES_VIEW', False, False, False)"
    SeedRow "[ScreenName] = 'frmSalesReturn'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSalesReturn', '„— Ã⁄«  «·„»Ì⁄« ', '«·„»Ì⁄« ', 50, 'SALES_RETURN', True, False, False)"
    SeedRow "[ScreenName] = 'frmCustomers'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCustomers', '«·⁄„·«¡', '«·⁄„·«¡', 60, 'CUSTOMERS', True, True, True)"
    SeedRow "[ScreenName] = 'frmCustomerPayment'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCustomerPayment', '”‰œ«  «·ﬁ»÷ „‰ «·⁄„·«¡', '«·⁄„·«¡', 70, 'CUSTOMER_PAYMENTS', True, False, False)"
    SeedRow "[ScreenName] = 'frmPurchaseInvoice'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmPurchaseInvoice', '›Ê« Ì— «·„‘ —Ì« ', '«·„‘ —Ì« ', 80, 'PURCHASES', True, False, False)"
    SeedRow "[ScreenName] = 'frmPurchaseView'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmPurchaseView', '⁄—÷ ›Ê« Ì— «·„‘ —Ì« ', '«·„‘ —Ì« ', 90, 'PURCHASES', False, False, False)"
    SeedRow "[ScreenName] = 'frmPurchaseReturn'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmPurchaseReturn', '„— Ã⁄«  «·„‘ —Ì« ', '«·„‘ —Ì« ', 100, 'PURCHASE_RETURN', True, False, False)"
    SeedRow "[ScreenName] = 'frmSuppliers'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSuppliers', '«·„Ê—œÊ‰', '«·„Ê—œÊ‰', 110, 'SUPPLIERS', True, True, True)"
    SeedRow "[ScreenName] = 'frmSupplierPayment'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSupplierPayment', '”‰œ«  «·’—› ··„Ê—œÌ‰', '«·„Ê—œÊ‰', 120, 'SUPPLIER_PAYMENTS', True, False, False)"
    SeedRow "[ScreenName] = 'frmProducts'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmProducts', '«·„‰ Ã«  Ê«·√”⁄«—', '«·„Œ“Ê‰', 130, 'PRODUCTS', True, True, True)"
    SeedRow "[ScreenName] = 'frmCategories'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCategories', '«· ’‰Ì›« ', '«·„Œ“Ê‰', 140, 'PRODUCTS', True, True, True)"
    SeedRow "[ScreenName] = 'frmUnits'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmUnits', '«·ÊÕœ« ', '«·„Œ“Ê‰', 150, 'PRODUCTS', True, True, True)"
    SeedRow "[ScreenName] = 'frmProductUnits'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmProductUnits', 'ÊÕœ«  «·√’‰«›', '«·„Œ“Ê‰', 160, 'PRODUCTS', True, True, True)"
    SeedRow "[ScreenName] = 'frmPriceLists'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmPriceLists', 'ﬁÊ«∆„ «·√”⁄«—', '«·„»Ì⁄« ', 170, 'PRODUCTS', True, True, True)"
    SeedRow "[ScreenName] = 'frmPriceListItems'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmPriceListItems', '√”⁄«— ﬁÊ«∆„ «·√”⁄«—', '«·„»Ì⁄« ', 180, 'PRODUCTS', True, True, True)"
    SeedRow "[ScreenName] = 'frmPromotions'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmPromotions', '«·⁄—Ê÷ Ê«·Œ’Ê„« ', '«·„»Ì⁄« ', 190, 'PRODUCTS', True, True, True)"
    SeedRow "[ScreenName] = 'frmCoupons'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCoupons', 'ﬂÊ»Ê‰«  «·Œ’„', '«·„»Ì⁄« ', 200, 'PRODUCTS', True, True, True)"
    SeedRow "[ScreenName] = 'frmInventory'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmInventory', '«·„Œ“Ê‰ Ê«·Õ—ﬂ«  «·ÌœÊÌ…', '«·„Œ“Ê‰', 210, 'PRODUCTS', True, False, False)"
    SeedRow "[ScreenName] = 'frmStockCount'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmStockCount', '«·Ã—œ', '«·„Œ“Ê‰', 220, 'STOCK_COUNT', True, False, False)"
    SeedRow "[ScreenName] = 'frmBarcodeLabels'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmBarcodeLabels', '„·’ﬁ«  «·»«—ﬂÊœ', '«·„Œ“Ê‰', 230, 'PRODUCTS', False, False, False)"
    SeedRow "[ScreenName] = 'frmLabelSettings'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmLabelSettings', '≈⁄œ«œ«  «·„·’ﬁ« ', '«·„Œ“Ê‰', 240, 'PRODUCTS', False, True, False)"
    SeedRow "[ScreenName] = 'frmExpenses'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmExpenses', '«·„’—Ê›« ', '«·„’—Ê›« ', 250, 'EXPENSES', True, True, True)"
    SeedRow "[ScreenName] = 'frmExpenseTypes'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmExpenseTypes', '√‰Ê«⁄ «·„’—Ê›« ', '«·„’—Ê›« ', 260, 'EXPENSES', True, True, True)"
    SeedRow "[ScreenName] = 'frmRecurring'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmRecurring', '«·„’—Ê›«  «·„ ﬂ——…', '«·„’—Ê›« ', 270, 'EXPENSES', True, True, True)"
    SeedRow "[ScreenName] = 'frmTreasury'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmTreasury', '«·Œ“Ì‰…', '«·Œ“Ì‰…', 280, 'CASH_CLOSING', False, False, False)"
    SeedRow "[ScreenName] = 'frmCashVoucher'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCashVoucher', '”‰œ«  «·‰ﬁœÌ… Ê«· ÕÊÌ·', '«·Œ“Ì‰…', 290, 'CASH_BOX', True, False, False)"
    SeedRow "[ScreenName] = 'frmCashClosing'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCashClosing', ' ’›Ì… ÌÊ„Ì… «·ﬂ«‘Ì—', '«·Œ“Ì‰…', 300, 'CASH_CLOSING', True, False, False)"
    SeedRow "[ScreenName] = 'frmCashBoxes'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCashBoxes', '«·’‰«œÌﬁ', '«·Œ“Ì‰…', 310, 'CASH_BOX', True, True, True)"
    SeedRow "[ScreenName] = 'frmWarehouses'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmWarehouses', '«·„Œ«“‰', '«·„Œ“Ê‰', 320, 'PRODUCTS', True, True, True)"
    SeedRow "[ScreenName] = 'frmStockTransfer'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmStockTransfer', '«· ÕÊÌ· »Ì‰ «·„Œ«“‰', '«·„Œ“Ê‰', 330, 'STOCK_TRANSFER', True, True, True)"
    SeedRow "[ScreenName] = 'frmStockParties'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmStockParties', 'ÃÂ«  «·’—› Ê«·«” ·«„ «·„Œ“‰Ì', '«·„Œ“Ê‰', 340, 'STOCK_DOCS', True, True, True)"
    SeedRow "[ScreenName] = 'frmStockDocument'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmStockDocument', '”‰œ«  «·’—› Ê«·«” ·«„ «·„Œ“‰Ì', '«·„Œ“Ê‰', 350, 'STOCK_DOCS', True, True, True)"
    SeedRow "[ScreenName] = 'frmStockNote'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmStockNote', '√–Ê‰«  «· ”·Ì„ Ê«·«” ·«„', '«·„Œ“Ê‰', 360, 'STOCK_NOTES', True, True, True)"
    SeedRow "[ScreenName] = 'frmSalesOrder'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSalesOrder', 'ÿ·»Ì«  «·⁄„·«¡', '«·„»Ì⁄« ', 370, 'SALES_ORDERS', True, True, True)"
    SeedRow "[ScreenName] = 'frmPurchaseOrder'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmPurchaseOrder', '√Ê«„— «·‘—«¡', '«·„‘ —Ì« ', 380, 'PURCHASE_ORDERS', True, True, True)"
    SeedRow "[ScreenName] = 'frmQuotation'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmQuotation', '⁄—Ê÷ «·√”⁄«— ··⁄„·«¡', '«·„»Ì⁄« ', 390, 'QUOTATIONS', True, True, True)"
    SeedRow "[ScreenName] = 'frmRepDay'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmRepDay', 'ÌÊ„ «·„‰œÊ» Ê«·»Ì⁄ „‰ «·”Ì«—…', '«·„»Ì⁄« ', 400, 'REP_DAYS', True, True, True)"
    SeedRow "[ScreenName] = 'frmRepVisits'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmRepVisits', '“Ì«—«  «·„‰œÊ»Ì‰ ÊŒÿ… «·ÌÊ„', '«·„»Ì⁄« ', 410, 'REP_ROUTES', True, True, True)"
    SeedRow "[ScreenName] = 'frmRouteStops'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmRouteStops', 'Œÿ ”Ì— «·„‰œÊ»Ì‰', '«·„»Ì⁄« ', 420, 'REP_ROUTES', True, True, True)"
    SeedRow "[ScreenName] = 'frmRepPrices'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmRepPrices', '√”⁄«— «·„‰œÊ»Ì‰', '«·„»Ì⁄« ', 430, 'REP_ROUTES', True, True, True)"
    SeedRow "[ScreenName] = 'frmCashBoxUsers'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCashBoxUsers', '√„‰«¡ «·’‰«œÌﬁ', '«·Œ“Ì‰…', 440, 'CASH_ALL_BOXES', True, True, True)"
    SeedRow "[ScreenName] = 'frmCashTransfers'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCashTransfers', '«” ·«„ «· ÕÊÌ·«  »Ì‰ «·’‰«œÌﬁ', '«·Œ“Ì‰…', 450, 'CASH_CLOSING', False, True, True)"
    SeedRow "[ScreenName] = 'frmAccounting'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmAccounting', '«·„Õ«”»… Ê«·„«·Ì…', '«·Õ”«»« ', 460, Null, False, False, False)"
    SeedRow "[ScreenName] = 'frmJournal'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmJournal', 'ﬁÌÊœ «·ÌÊ„Ì…', '«·Õ”«»« ', 470, 'JOURNAL', False, False, False)"
    SeedRow "[ScreenName] = 'frmAccounts'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmAccounts', 'œ·Ì· «·Õ”«»« ', '«·Õ”«»« ', 480, 'JOURNAL', True, True, True)"
    SeedRow "[ScreenName] = 'frmManualEntry'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmManualEntry', '«·ﬁÌÊœ «·ÌœÊÌ…', '«·Õ”«»« ', 490, 'MANUAL_ENTRY', True, True, True)"
    SeedRow "[ScreenName] = 'frmLedger'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmLedger', 'ﬂ‘› Õ”«» Êœ› — «·√” «–', '«·Õ”«»« ', 500, 'JOURNAL', False, False, False)"
    SeedRow "[ScreenName] = 'frmFinancials'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmFinancials', '«·ﬁÊ«∆„ «·„«·Ì…', '«·Õ”«»« ', 510, 'REPORTS_PROFIT', False, False, False)"
    SeedRow "[ScreenName] = 'frmPeriodClosing'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmPeriodClosing', '≈ﬁ›«· «·› —«  Ê«·”‰… «·„«·Ì…', '«·Õ”«»« ', 520, 'PERIOD_CLOSE', False, False, False)"
    SeedRow "[ScreenName] = 'frmFiscalPeriods'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmFiscalPeriods', '«·› —«  «·„«·Ì…', '«·Õ”«»« ', 530, 'PERIOD_CLOSE', True, False, True)"
    SeedRow "[ScreenName] = 'frmVatReturn'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmVatReturn', '≈ﬁ—«— ÷—Ì»… «·ﬁÌ„… «·„÷«›…', '«·Õ”«»« ', 540, 'VAT_RETURN', True, True, True)"
    SeedRow "[ScreenName] = 'frmOpeningBalances'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmOpeningBalances', '√—’œ… »œ«Ì… «· ‘€Ì·', '«·Õ”«»« ', 550, 'OPENING_BALANCES', True, True, True)"
    SeedRow "[ScreenName] = 'frmAging'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmAging', '√⁄„«— «·œÌÊ‰ («·⁄„·«¡ Ê«·„Ê—œÊ‰)', '«· ﬁ«—Ì—', 560, 'REPORTS', False, False, False)"
    SeedRow "[ScreenName] = 'frmBanks'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmBanks', '«·»‰Êﬂ', '«·Œ“Ì‰…', 570, 'BANKS', True, True, True)"
    SeedRow "[ScreenName] = 'frmBankTx'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmBankTx', '«·Õ—ﬂ«  «·»‰ﬂÌ…', '«·Œ“Ì‰…', 580, 'BANKS', True, False, True)"
    SeedRow "[ScreenName] = 'frmBankRecon'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmBankRecon', '«· ”ÊÌ… «·»‰ﬂÌ…', '«·Œ“Ì‰…', 590, 'BANKS', True, True, False)"
    SeedRow "[ScreenName] = 'frmCheques'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCheques', '«·‘Ìﬂ«  «·Ê«—œ… Ê«·’«œ—…', '«·Œ“Ì‰…', 600, 'CHEQUES', True, True, True)"
    SeedRow "[ScreenName] = 'frmAssets'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmAssets', '«·√’Ê· «·À«» …', '«·Õ”«»« ', 610, 'FIXED_ASSETS', True, True, True)"
    SeedRow "[ScreenName] = 'frmDepreciation'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmDepreciation', '«·≈Â·«ﬂ «·‘Â—Ì', '«·Õ”«»« ', 620, 'FIXED_ASSETS', True, False, True)"
    SeedRow "[ScreenName] = 'frmAssetChanges'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmAssetChanges', '≈⁄«œ…  ﬁÌÌ„ «·√’Ê· Ê‰ﬁ·Â«', '«·Õ”«»« ', 630, 'FIXED_ASSETS', True, False, True)"
    SeedRow "[ScreenName] = 'frmPayroll'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmPayroll', '„”Ì— «·—Ê« »', '«·Õ”«»« ', 640, 'PAYROLL', True, True, True)"
    SeedRow "[ScreenName] = 'frmSalaryTaxBrackets'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSalaryTaxBrackets', '‘—«∆Õ ÷—Ì»… ﬂ”» «·⁄„·', '«·Õ”«»« ', 650, 'PAYROLL', True, True, True)"
    SeedRow "[ScreenName] = 'frmCostCenters'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCostCenters', '„—«ﬂ“ «· ﬂ·›… Ê«·›—Ê⁄', '«·Õ”«»« ', 660, 'JOURNAL', True, True, True)"
    SeedRow "[ScreenName] = 'frmBudget'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmBudget', '«·„Ê«“‰… «· ﬁœÌ—Ì…', '«·Õ”«»« ', 670, 'BUDGET', True, True, True)"
    SeedRow "[ScreenName] = 'frmCurrencies'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCurrencies', '«·⁄„·« ', '«·Õ”«»« ', 680, 'CURRENCIES', True, True, True)"
    SeedRow "[ScreenName] = 'frmSalesReps'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSalesReps', '«·„‰œÊ»Ì‰', '«·„»Ì⁄« ', 690, 'SALES_REPS', True, True, True)"
    SeedRow "[ScreenName] = 'frmRepTargets'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmRepTargets', '√Âœ«› «·„‰œÊ»Ì‰', '«·„»Ì⁄« ', 700, 'SALES_REPS', True, True, True)"
    SeedRow "[ScreenName] = 'frmCommissions'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCommissions', '⁄„Ê·«  «·„‰œÊ»Ì‰', '«·„»Ì⁄« ', 710, 'SALES_REPS', True, True, True)"
    SeedRow "[ScreenName] = 'frmCurrencyRates'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmCurrencyRates', '√”⁄«— «·⁄„·« ', '«·Õ”«»« ', 720, 'CURRENCIES', True, True, True)"
    SeedRow "[ScreenName] = 'frmAllocation'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmAllocation', '—»ÿ «·”œ«œ »«·›Ê« Ì—', '«·⁄„·«¡', 730, 'CUSTOMER_PAYMENTS', True, False, True)"
    SeedRow "[ScreenName] = 'frmReportCenter'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmReportCenter', '«· ﬁ«—Ì—', '«· ﬁ«—Ì—', 740, 'REPORTS', False, False, False)"
    SeedRow "[ScreenName] = 'frmSearch'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSearch', '«·»ÕÀ', '«·‰Ÿ«„', 750, Null, False, False, False)"
    SeedRow "[ScreenName] = 'frmSettings'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSettings', '≈⁄œ«œ«  «·„Õ·', '«·‰Ÿ«„', 760, 'SETTINGS', False, True, False)"
    SeedRow "[ScreenName] = 'frmUsers'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmUsers', '«·„” Œœ„Ê‰', '«·‰Ÿ«„', 770, 'USERS', True, True, False)"
    SeedRow "[ScreenName] = 'frmRoles'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmRoles', '«·√œÊ«— Ê«·’·«ÕÌ« ', '«·‰Ÿ«„', 780, 'USERS', False, True, False)"
    SeedRow "[ScreenName] = 'frmUserScreens'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmUserScreens', '’·«ÕÌ«  «·‘«‘«  ··„” Œœ„Ì‰', '«·‰Ÿ«„', 790, 'USERS', False, True, False)"
    SeedRow "[ScreenName] = 'frmAuditLog'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmAuditLog', '”Ã· «· œﬁÌﬁ', '«·‰Ÿ«„', 800, 'AUDIT_LOG', False, False, False)"
    SeedRow "[ScreenName] = 'frmBackup'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmBackup', '«·‰”Œ «·«Õ Ì«ÿÌ', '«·‰Ÿ«„', 810, 'BACKUP', False, False, False)"
    SeedRow "[ScreenName] = 'frmSqlServer'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSqlServer', 'ﬁ«⁄œ… «·»Ì«‰«  ⁄·Ï SQL Server', '«·‰Ÿ«„', 820, 'SQL_SERVER', False, False, False)"
    SeedRow "[ScreenName] = 'frmOfficeSync'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmOfficeSync', '„Â«„ «·„ﬂ »', '«·‰Ÿ«„', 830, 'OFFICE_SYNC', False, False, False)"
    SeedRow "[ScreenName] = 'frmEnglishNames'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmEnglishNames', '«·√”„«¡ «·≈‰Ã·Ì“Ì…', '«·‰Ÿ«„', 840, 'SETTINGS', False, True, False)"
    SeedRow "[ScreenName] = 'frmEInvoices'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmEInvoices', '«·›« Ê—… «·≈·ﬂ —Ê‰Ì…', '«·„»Ì⁄« ', 850, 'EINVOICE', False, True, False)"
    SeedRow "[ScreenName] = 'frmZatcaSetup'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmZatcaSetup', '≈⁄œ«œ —»ÿ „‰’… ›« Ê—…', '«·‰Ÿ«„', 860, 'SETTINGS', False, True, False)"
    SeedRow "[ScreenName] = 'frmEtaSetup'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmEtaSetup', '≈⁄œ«œ —»ÿ „‰ŸÊ„… «·≈Ì’«· «·≈·ﬂ —Ê‰Ì', '«·‰Ÿ«„', 870, 'SETTINGS', False, True, False)"
    SeedRow "[ScreenName] = 'frmInstallments'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmInstallments', '«·»Ì⁄ »«· ﬁ”Ìÿ', '«·⁄„·«¡', 880, 'INSTALLMENTS', True, False, True)"
    SeedRow "[ScreenName] = 'frmLoyalty'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmLoyalty', '‰ﬁ«ÿ «·Ê·«¡ Ê»ÿ«ﬁ«  «·Âœ«Ì«', '«·⁄„·«¡', 890, 'LOYALTY', True, True, True)"
    SeedRow "[ScreenName] = 'frmSerials'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmSerials', '«·√—ﬁ«„ «· ”·”·Ì… Ê«·÷„«‰', '«·„Œ“Ê‰', 900, 'SERIALS', True, True, True)"
    SeedRow "[ScreenName] = 'frmBatches'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmBatches', '«· ‘€Ì·«  Ê Ê«—ÌŒ «·«‰ Â«¡', '«·„Œ“Ê‰', 910, 'BATCHES', True, True, True)"
    SeedRow "[ScreenName] = 'frmLandedCosts'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmLandedCosts', ' ﬂ«·Ì› «·«” Ì—«œ', '«·„‘ —Ì« ', 920, 'LANDED_COSTS', True, True, True)"
    SeedRow "[ScreenName] = 'frmAssembly'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmAssembly', '«· Ã„Ì⁄ Ê«· ’‰Ì⁄', '«·„Œ“Ê‰', 930, 'ASSEMBLY', True, True, True)"
    SeedRow "[ScreenName] = 'frmHR'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmHR', '«·„Ê«—œ «·»‘—Ì…: «·ÊÀ«∆ﬁ Ê«·⁄ﬁÊœ', '«·Õ”«»« ', 940, 'HR', True, True, True)"
    SeedRow "[ScreenName] = 'frmAttendance'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmAttendance', '«·Õ÷Ê— Ê«·«‰’—«›', '«·Õ”«»« ', 950, 'HR', True, True, True)"
    SeedRow "[ScreenName] = 'frmProductVariants'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmProductVariants', '«·„ﬁ«”«  Ê«·√·Ê«‰', '«·„Œ“Ê‰', 960, 'PRODUCTS', True, True, False)"
    SeedRow "[ScreenName] = 'frmAttachments'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmAttachments', '«·„—›ﬁ« ', '«·‰Ÿ«„', 970, 'ATTACHMENTS', True, False, True)"
    SeedRow "[ScreenName] = 'frmMessages'", "INSERT INTO [Screens] ([ScreenName], [ScreenTitle], [ModuleName], [SortOrder], [PermissionKey], [HasAdd], [HasEdit], [HasDelete]) VALUES ('frmMessages', '«·—”«∆· SMS ÊÊ« ”«»', '«·„»Ì⁄« ', 980, 'MESSAGES', True, False, False)"
    EndSeed "Screens", 98
End Sub

Private Sub Seed_Categories()
    If Not BeginSeed("Categories", False) Then Exit Sub
    ExecSeed "INSERT INTO [Categories] ([CategoryID], [CategoryName], [Description]) VALUES (1, '⁄«„', ' ’‰Ì› «› —«÷Ì')"
    EndSeed "Categories", 1
End Sub

Private Sub Seed_Units()
    If Not BeginSeed("Units", False) Then Exit Sub
    ExecSeed "INSERT INTO [Units] ([UnitID], [UnitName], [ZatcaUnitCode]) VALUES (1, 'Õ»…', 'PCE')"
    ExecSeed "INSERT INTO [Units] ([UnitID], [UnitName], [ZatcaUnitCode]) VALUES (2, '⁄·»…', 'BX')"
    ExecSeed "INSERT INTO [Units] ([UnitID], [UnitName], [ZatcaUnitCode]) VALUES (3, 'ﬂ— Ê‰', 'CT')"
    ExecSeed "INSERT INTO [Units] ([UnitID], [UnitName], [ZatcaUnitCode]) VALUES (4, '»«ﬂÌ ', 'PK')"
    ExecSeed "INSERT INTO [Units] ([UnitID], [UnitName], [ZatcaUnitCode]) VALUES (5, 'ﬂÌ·Ê', 'KGM')"
    ExecSeed "INSERT INTO [Units] ([UnitID], [UnitName], [ZatcaUnitCode]) VALUES (6, '· —', 'LTR')"
    ExecSeed "INSERT INTO [Units] ([UnitID], [UnitName], [ZatcaUnitCode]) VALUES (7, '„ —', 'MTR')"
    ExecSeed "INSERT INTO [Units] ([UnitID], [UnitName], [ZatcaUnitCode]) VALUES (8, 'ÿﬁ„', 'SET')"
    EndSeed "Units", 8
End Sub

Private Sub Seed_PaymentMethods()
    If Not BeginSeed("PaymentMethods", False) Then Exit Sub
    ExecSeed "INSERT INTO [PaymentMethods] ([PaymentMethodID], [MethodName], [ZatcaCode], [SortOrder]) VALUES (1, '‰ﬁœÌ', '10', 1)"
    ExecSeed "INSERT INTO [PaymentMethods] ([PaymentMethodID], [MethodName], [ZatcaCode], [SortOrder]) VALUES (2, '„œÏ / »ÿ«ﬁ…', '48', 2)"
    ExecSeed "INSERT INTO [PaymentMethods] ([PaymentMethodID], [MethodName], [ZatcaCode], [SortOrder]) VALUES (3, ' ÕÊÌ· »‰ﬂÌ', '42', 3)"
    ExecSeed "INSERT INTO [PaymentMethods] ([PaymentMethodID], [MethodName], [ZatcaCode], [SortOrder]) VALUES (4, '„Õ›Ÿ… ≈·ﬂ —Ê‰Ì…', '1', 4)"
    EndSeed "PaymentMethods", 4
End Sub

Private Sub Seed_Currencies()
    If Not BeginSeed("Currencies", True) Then Exit Sub
    SeedRow "[CurrencyCode] = 'SAR'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('SAR', '—Ì«· ”⁄ÊœÌ', 'Saudi Riyal', '—.”', 2, 1)"
    SeedRow "[CurrencyCode] = 'USD'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('USD', 'œÊ·«— √„—ÌﬂÌ', 'US Dollar', '$', 2, 2)"
    SeedRow "[CurrencyCode] = 'EUR'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('EUR', 'ÌÊ—Ê', 'Euro', 'Ä', 2, 3)"
    SeedRow "[CurrencyCode] = 'AED'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('AED', 'œ—Â„ ≈„«—« Ì', 'UAE Dirham', 'œ.≈', 2, 4)"
    SeedRow "[CurrencyCode] = 'KWD'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('KWD', 'œÌ‰«— ﬂÊÌ Ì', 'Kuwaiti Dinar', 'œ.ﬂ', 3, 5)"
    SeedRow "[CurrencyCode] = 'BHD'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('BHD', 'œÌ‰«— »Õ—Ì‰Ì', 'Bahraini Dinar', 'œ.»', 3, 6)"
    SeedRow "[CurrencyCode] = 'QAR'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('QAR', '—Ì«· ﬁÿ—Ì', 'Qatari Riyal', '—.ﬁ', 2, 7)"
    SeedRow "[CurrencyCode] = 'OMR'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('OMR', '—Ì«· ⁄„«‰Ì', 'Omani Rial', '—.⁄', 3, 8)"
    SeedRow "[CurrencyCode] = 'EGP'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('EGP', 'Ã‰ÌÂ „’—Ì', 'Egyptian Pound', 'Ã.„', 2, 9)"
    SeedRow "[CurrencyCode] = 'GBP'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('GBP', 'Ã‰ÌÂ ≈” —·Ì‰Ì', 'Pound Sterling', '£', 2, 10)"
    SeedRow "[CurrencyCode] = 'CNY'", "INSERT INTO [Currencies] ([CurrencyCode], [CurrencyName], [CurrencyNameEn], [Symbol], [DecimalPlaces], [SortOrder]) VALUES ('CNY', 'ÌÊ«‰ ’Ì‰Ì', 'Chinese Yuan', '•', 2, 11)"
    EndSeed "Currencies", 11
End Sub

Private Sub Seed_CurrencyRates()
    If Not BeginSeed("CurrencyRates", True) Then Exit Sub
    SeedRow "[CurrencyRateID] = 1", "INSERT INTO [CurrencyRates] ([CurrencyRateID], [CurrencyCode], [RateDate], [Rate], [Notes]) VALUES (1, 'USD', '2000-01-01', 3.75, '”⁄— «·—»ÿ «·—”„Ì')"
    SeedRow "[CurrencyRateID] = 2", "INSERT INTO [CurrencyRates] ([CurrencyRateID], [CurrencyCode], [RateDate], [Rate], [Notes]) VALUES (2, 'AED', '2000-01-01', 1.0211, '„— »ÿ »«·œÊ·«—')"
    SeedRow "[CurrencyRateID] = 3", "INSERT INTO [CurrencyRates] ([CurrencyRateID], [CurrencyCode], [RateDate], [Rate], [Notes]) VALUES (3, 'BHD', '2000-01-01', 9.9734, '„— »ÿ »«·œÊ·«—')"
    SeedRow "[CurrencyRateID] = 4", "INSERT INTO [CurrencyRates] ([CurrencyRateID], [CurrencyCode], [RateDate], [Rate], [Notes]) VALUES (4, 'QAR', '2000-01-01', 1.0302, '„— »ÿ »«·œÊ·«—')"
    SeedRow "[CurrencyRateID] = 5", "INSERT INTO [CurrencyRates] ([CurrencyRateID], [CurrencyCode], [RateDate], [Rate], [Notes]) VALUES (5, 'OMR', '2000-01-01', 9.7529, '„— »ÿ »«·œÊ·«—')"
    EndSeed "CurrencyRates", 5
End Sub

Private Sub Seed_CashBoxes()
    If Not BeginSeed("CashBoxes", False) Then Exit Sub
    ExecSeed "INSERT INTO [CashBoxes] ([CashBoxID], [BoxName], [BoxType]) VALUES (1, '«·Œ“Ì‰… «·—∆Ì”Ì…', 'MAIN')"
    ExecSeed "INSERT INTO [CashBoxes] ([CashBoxID], [BoxName], [BoxType]) VALUES (2, '’‰œÊﬁ «·ﬂ«‘Ì—', 'CASHIER')"
    EndSeed "CashBoxes", 2
End Sub

Private Sub Seed_Warehouses()
    If Not BeginSeed("Warehouses", False) Then Exit Sub
    ExecSeed "INSERT INTO [Warehouses] ([WarehouseID], [WarehouseCode], [WarehouseName], [WarehouseType]) VALUES (1, 'WH-1', '«·„Œ“‰ «·—∆Ì”Ì', 'MAIN')"
    EndSeed "Warehouses", 1
End Sub

Private Sub Seed_Customers()
    If Not BeginSeed("Customers", False) Then Exit Sub
    ExecSeed "INSERT INTO [Customers] ([CustomerID], [CustomerName], [AllowCredit], [IsSystem]) VALUES (1, '⁄„Ì· ‰ﬁœÌ', False, True)"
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
    ExecSeed "INSERT INTO [MessageTemplates] ([MessageKind], [TemplateText]) VALUES ('INVOICE', '⁄“Ì“‰« {CUSTOMER}° ‘ﬂ—« · ⁄«„·ﬂ„ „⁄ {STORE}. ›« Ê— ﬂ„ —ﬁ„ {NUMBER} » «—ÌŒ {DATE} »„»·€ {AMOUNT} {CURRENCY}.')"
    ExecSeed "INSERT INTO [MessageTemplates] ([MessageKind], [TemplateText]) VALUES ('REMINDER', '⁄“Ì“‰« {CUSTOMER}° ‰–ﬂ¯—ﬂ„ »√‰ «·—’Ìœ «·„” Õﬁ ⁄·Ìﬂ„ ·œÏ {STORE} ÂÊ {BALANCE} {CURRENCY}. ‰—ÃÊ «·”œ«œ° Ê‘ﬂ—«.')"
    ExecSeed "INSERT INTO [MessageTemplates] ([MessageKind], [TemplateText]) VALUES ('ORDER_READY', '⁄“Ì“‰« {CUSTOMER}° ÿ·»Ì ﬂ„ —ﬁ„ {NUMBER} ·œÏ {STORE} Ã«Â“… ··«” ·«„.')"
    EndSeed "MessageTemplates", 3
End Sub

Private Sub Seed_ExpenseTypes()
    If Not BeginSeed("ExpenseTypes", False) Then Exit Sub
    ExecSeed "INSERT INTO [ExpenseTypes] ([ExpenseTypeID], [ExpenseTypeName]) VALUES (1, '«·≈ÌÃ«—')"
    ExecSeed "INSERT INTO [ExpenseTypes] ([ExpenseTypeID], [ExpenseTypeName]) VALUES (2, '«·ﬂÂ—»«¡')"
    ExecSeed "INSERT INTO [ExpenseTypes] ([ExpenseTypeID], [ExpenseTypeName]) VALUES (3, '«·„Ì«Â')"
    ExecSeed "INSERT INTO [ExpenseTypes] ([ExpenseTypeID], [ExpenseTypeName]) VALUES (4, '«·≈‰ —‰  Ê«·« ’«·« ')"
    ExecSeed "INSERT INTO [ExpenseTypes] ([ExpenseTypeID], [ExpenseTypeName]) VALUES (5, '«·‰ﬁ·')"
    ExecSeed "INSERT INTO [ExpenseTypes] ([ExpenseTypeID], [ExpenseTypeName]) VALUES (6, '«·’Ì«‰…')"
    ExecSeed "INSERT INTO [ExpenseTypes] ([ExpenseTypeID], [ExpenseTypeName]) VALUES (7, '«·—Ê« »')"
    ExecSeed "INSERT INTO [ExpenseTypes] ([ExpenseTypeID], [ExpenseTypeName]) VALUES (8, '«·„” ·“„« ')"
    ExecSeed "INSERT INTO [ExpenseTypes] ([ExpenseTypeID], [ExpenseTypeName]) VALUES (9, '„’—Ê›«  √Œ—Ï')"
    EndSeed "ExpenseTypes", 9
End Sub

Private Sub Seed_Accounts()
    If Not BeginSeed("Accounts", True) Then Exit Sub
    SeedRow "[AccountCode] = 1", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1, '«·√’Ê·', 'ASSET', Null, False, True)"
    SeedRow "[AccountCode] = 11", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (11, '«·√’Ê· «·„ œ«Ê·…', 'ASSET', 1, False, True)"
    SeedRow "[AccountCode] = 1100", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1100, '«·‰ﬁœÌ… »«·Œ“Ì‰… Ê«·’‰«œÌﬁ', 'ASSET', 11, False, True)"
    SeedRow "[AccountCode] = 110001", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (110001, '«·Œ“Ì‰… «·—∆Ì”Ì…', 'ASSET', 1100, True, True)"
    SeedRow "[AccountCode] = 110002", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (110002, '’‰œÊﬁ «·ﬂ«‘Ì—', 'ASSET', 1100, True, True)"
    SeedRow "[AccountCode] = 1190", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1190, '‰ﬁœÌ… €Ì— „Ê“⁄… ⁄·Ï ’‰œÊﬁ', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1195", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1195, '‰ﬁœÌ… »«·ÿ—Ìﬁ »Ì‰ «·’‰«œÌﬁ', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1200", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1200, '„œÏ Ê«·„Õ«›Ÿ  Õ  «· ”ÊÌ… («·»‰ﬂ Ê«·‘»ﬂ…)', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1210", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1210, '«·Õ”«»«  «·»‰ﬂÌ…', 'ASSET', 11, False, True)"
    SeedRow "[AccountCode] = 1250", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1250, '‘Ìﬂ«   Õ  «· Õ’Ì·', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1300", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1300, '–„„ «·⁄„·«¡', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1310", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1310, '√Ê—«ﬁ «·ﬁ»÷', 'ASSET', 11, True, False)"
    SeedRow "[AccountCode] = 1350", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1350, '„Œ’’ «·œÌÊ‰ «·„‘ﬂÊﬂ ›Ì  Õ’Ì·Â«', 'ASSET', 11, True, False)"
    SeedRow "[AccountCode] = 1400", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1400, '«·„Œ“Ê‰', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1410", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1410, '»÷«⁄… »«·ÿ—Ìﬁ »Ì‰ «·„Œ«“‰', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1420", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1420, '≈‰ «Ã  Õ  «· ‘€Ì·', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1430", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1430, '»÷«⁄… „”·¯„… ··⁄„·«¡ ·„  ı›Ê —', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1500", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1500, '÷—Ì»… «·ﬁÌ„… «·„÷«›… - „œŒ·« ', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1600", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1600, '”·› «·„ÊŸ›Ì‰', 'ASSET', 11, True, True)"
    SeedRow "[AccountCode] = 1610", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1610, '«·⁄Âœ «·‰ﬁœÌ…', 'ASSET', 11, True, False)"
    SeedRow "[AccountCode] = 1650", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1650, '„’—Ê›«  „œ›Ê⁄… „ﬁœ„«', 'ASSET', 11, True, False)"
    SeedRow "[AccountCode] = 1660", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1660, '≈Ì—«œ«  „” Õﬁ…', 'ASSET', 11, True, False)"
    SeedRow "[AccountCode] = 1690", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1690, ' √„Ì‰«  ·œÏ «·€Ì—', 'ASSET', 11, True, False)"
    SeedRow "[AccountCode] = 12", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (12, '«·√’Ê· €Ì— «·„ œ«Ê·…', 'ASSET', 1, False, True)"
    SeedRow "[AccountCode] = 1710", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1710, '«·√À«À Ê«· ÃÂÌ“« ', 'ASSET', 12, True, False)"
    SeedRow "[AccountCode] = 1720", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1720, '«·√ÃÂ“… Ê«·Õ«”»«  Ê√‰Ÿ„… ‰ﬁ«ÿ «·»Ì⁄', 'ASSET', 12, True, False)"
    SeedRow "[AccountCode] = 1730", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1730, '«·”Ì«—«  ÊÊ”«∆· «·‰ﬁ·', 'ASSET', 12, True, False)"
    SeedRow "[AccountCode] = 1740", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1740, '«·œÌﬂÊ—«  Ê Õ”Ì‰«  «·„Õ·', 'ASSET', 12, True, False)"
    SeedRow "[AccountCode] = 1790", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1790, '„Ã„⁄ ≈Â·«ﬂ «·√’Ê· «·À«» …', 'ASSET', 12, True, True)"
    SeedRow "[AccountCode] = 1800", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (1800, '«·»—«„Ã Ê«· —«ŒÌ’', 'ASSET', 12, True, False)"
    SeedRow "[AccountCode] = 2", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2, '«·Œ’Ê„', 'LIABILITY', Null, False, True)"
    SeedRow "[AccountCode] = 21", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (21, '«·Œ’Ê„ «·„ œ«Ê·…', 'LIABILITY', 2, False, True)"
    SeedRow "[AccountCode] = 2100", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2100, '–„„ «·„Ê—œÌ‰', 'LIABILITY', 21, True, True)"
    SeedRow "[AccountCode] = 2110", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2110, '√Ê—«ﬁ «·œ›⁄ (‘Ìﬂ«  ’«œ—…)', 'LIABILITY', 21, True, True)"
    SeedRow "[AccountCode] = 2150", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2150, '»÷«⁄… „” ·„… „‰ «·„Ê—œÌ‰ ·„  ı›Ê —', 'LIABILITY', 21, True, True)"
    SeedRow "[AccountCode] = 2200", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2200, '÷—Ì»… «·ﬁÌ„… «·„÷«›… - „Œ—Ã« ', 'LIABILITY', 21, True, True)"
    SeedRow "[AccountCode] = 2250", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2250, '÷—Ì»… «·ﬁÌ„… «·„÷«›… - «· ”ÊÌ… Ê«·”œ«œ', 'LIABILITY', 21, True, True)"
    SeedRow "[AccountCode] = 2300", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2300, '„’—Ê›«  „” Õﬁ…', 'LIABILITY', 21, True, False)"
    SeedRow "[AccountCode] = 2310", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2310, '—Ê« » Ê√ÃÊ— „” Õﬁ…', 'LIABILITY', 21, True, True)"
    SeedRow "[AccountCode] = 2320", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2320, '«· √„Ì‰«  «·«Ã „«⁄Ì… «·„” Õﬁ…', 'LIABILITY', 21, True, True)"
    SeedRow "[AccountCode] = 2330", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2330, '⁄„Ê·«  „” Õﬁ… ··„‰œÊ»Ì‰', 'LIABILITY', 21, True, True)"
    SeedRow "[AccountCode] = 2340", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2340, '÷—Ì»… ﬂ”» «·⁄„· «·„” Õﬁ…', 'LIABILITY', 21, True, True)"
    SeedRow "[AccountCode] = 2400", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2400, 'œ›⁄«  „ﬁœ„… „‰ «·⁄„·«¡', 'LIABILITY', 21, True, False)"
    SeedRow "[AccountCode] = 2500", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2500, 'ﬁ—Ê÷ ﬁ’Ì—… «·√Ã·', 'LIABILITY', 21, True, False)"
    SeedRow "[AccountCode] = 2600", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2600, '«·“ﬂ«… «·„” Õﬁ…', 'LIABILITY', 21, True, False)"
    SeedRow "[AccountCode] = 22", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (22, '«·Œ’Ê„ €Ì— «·„ œ«Ê·…', 'LIABILITY', 2, False, True)"
    SeedRow "[AccountCode] = 2700", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2700, 'ﬁ—Ê÷ ÿÊÌ·… «·√Ã·', 'LIABILITY', 22, True, False)"
    SeedRow "[AccountCode] = 2800", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (2800, '„Œ’’ „ﬂ«›√… ‰Â«Ì… «·Œœ„…', 'LIABILITY', 22, True, False)"
    SeedRow "[AccountCode] = 3", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (3, 'ÕﬁÊﬁ «·„·ﬂÌ…', 'EQUITY', Null, False, True)"
    SeedRow "[AccountCode] = 31", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (31, '—√” «·„«· ÊÃ«—Ì «·„«·ﬂ', 'EQUITY', 3, False, True)"
    SeedRow "[AccountCode] = 3200", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (3200, '—√” «·„«·', 'EQUITY', 31, True, False)"
    SeedRow "[AccountCode] = 3100", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (3100, 'Ã«—Ì «·„«·ﬂ', 'EQUITY', 31, True, True)"
    SeedRow "[AccountCode] = 3900", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (3900, '≈Ã„«·Ì «·√—’œ… «·«›  «ÕÌ…', 'EQUITY', 31, True, True)"
    SeedRow "[AccountCode] = 32", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (32, '«·√—»«Õ «·„Õ Ã“… Ê‰ «∆Ã «·√⁄„«·', 'EQUITY', 3, False, True)"
    SeedRow "[AccountCode] = 3300", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (3300, '«·√—»«Õ «·„Õ Ã“…', 'EQUITY', 32, True, True)"
    SeedRow "[AccountCode] = 3400", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (3400, '’«›Ì —»Õ (Œ”«—…) «·⁄«„', 'EQUITY', 32, True, False)"
    SeedRow "[AccountCode] = 3500", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (3500, '›«∆÷ ≈⁄«œ…  ﬁÌÌ„ «·√’Ê· «·À«» …', 'EQUITY', 32, True, True)"
    SeedRow "[AccountCode] = 4", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (4, '«·≈Ì—«œ« ', 'REVENUE', Null, False, True)"
    SeedRow "[AccountCode] = 41", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (41, '≈Ì—«œ«  «·‰‘«ÿ', 'REVENUE', 4, False, True)"
    SeedRow "[AccountCode] = 4100", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (4100, '«·„»Ì⁄« ', 'REVENUE', 41, True, True)"
    SeedRow "[AccountCode] = 4110", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (4110, '„—œÊœ«  «·„»Ì⁄« ', 'REVENUE', 41, True, True)"
    SeedRow "[AccountCode] = 4120", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (4120, '«·Œ’„ «·„”„ÊÕ »Â', 'REVENUE', 41, True, False)"
    SeedRow "[AccountCode] = 42", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (42, '≈Ì—«œ«  √Œ—Ï', 'REVENUE', 4, False, True)"
    SeedRow "[AccountCode] = 4200", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (4200, '≈Ì—«œ«  „ ‰Ê⁄…', 'REVENUE', 42, True, True)"
    SeedRow "[AccountCode] = 4300", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (4300, '“Ì«œ… «·’‰«œÌﬁ', 'REVENUE', 42, True, True)"
    SeedRow "[AccountCode] = 4400", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (4400, '«·Œ’„ «·„ﬂ ”»', 'REVENUE', 42, True, False)"
    SeedRow "[AccountCode] = 4500", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (4500, '√—»«Õ »Ì⁄ «·√’Ê· «·À«» …', 'REVENUE', 42, True, True)"
    SeedRow "[AccountCode] = 5", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5, '«·„’—Ê›« ', 'EXPENSE', Null, False, True)"
    SeedRow "[AccountCode] = 51", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (51, ' ﬂ·›… «·„»Ì⁄« ', 'EXPENSE', 5, False, True)"
    SeedRow "[AccountCode] = 5100", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5100, ' ﬂ·›… «·»÷«⁄… «·„»«⁄…', 'EXPENSE', 51, True, True)"
    SeedRow "[AccountCode] = 5200", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5200, '›—Êﬁ«  Ê ”ÊÌ«  «·„Œ“Ê‰', 'EXPENSE', 51, True, True)"
    SeedRow "[AccountCode] = 5250", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5250, 'Â«·ﬂ «·„Œ“Ê‰', 'EXPENSE', 51, True, True)"
    SeedRow "[AccountCode] = 52", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (52, '«·„’—Ê›«  «· ‘€Ì·Ì… Ê«·≈œ«—Ì…', 'EXPENSE', 5, False, True)"
    SeedRow "[AccountCode] = 5300", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5300, '«·„’—Ê›«  Õ”» «·‰Ê⁄', 'EXPENSE', 52, False, True)"
    SeedRow "[AccountCode] = 5500", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5500, '«·—Ê« » Ê«·√ÃÊ—', 'EXPENSE', 52, True, True)"
    SeedRow "[AccountCode] = 5510", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5510, '«·»œ·«  Ê«·ÕÊ«›“', 'EXPENSE', 52, True, True)"
    SeedRow "[AccountCode] = 5520", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5520, '«· √„Ì‰«  «·«Ã „«⁄Ì…', 'EXPENSE', 52, True, True)"
    SeedRow "[AccountCode] = 5530", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5530, '⁄„Ê·«  «·„‰œÊ»Ì‰', 'EXPENSE', 52, True, True)"
    SeedRow "[AccountCode] = 5600", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5600, '≈Â·«ﬂ «·√’Ê· «·À«» …', 'EXPENSE', 52, True, True)"
    SeedRow "[AccountCode] = 5610", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5610, '⁄„Ê·«  «·»‰Êﬂ Ê‰ﬁ«ÿ «·»Ì⁄', 'EXPENSE', 52, True, True)"
    SeedRow "[AccountCode] = 5620", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5620, '«·—”Ê„ «·ÕﬂÊ„Ì… Ê«· —«ŒÌ’', 'EXPENSE', 52, True, False)"
    SeedRow "[AccountCode] = 5630", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5630, '«·œ⁄«Ì… Ê«·≈⁄·«‰', 'EXPENSE', 52, True, False)"
    SeedRow "[AccountCode] = 5640", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5640, '„” ·“„«  „’—Ê›… „‰ «·„Œ“Ê‰ ··√ﬁ”«„', 'EXPENSE', 52, True, True)"
    SeedRow "[AccountCode] = 53", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (53, '„’—Ê›«  √Œ—Ï', 'EXPENSE', 5, False, True)"
    SeedRow "[AccountCode] = 5400", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5400, '⁄Ã“ «·’‰«œÌﬁ', 'EXPENSE', 53, True, True)"
    SeedRow "[AccountCode] = 5650", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5650, 'Œ”«∆— »Ì⁄ Ê«” »⁄«œ «·√’Ê· «·À«» …', 'EXPENSE', 53, True, True)"
    SeedRow "[AccountCode] = 5660", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5660, 'Œ”«∆— «‰Œ›«÷ ﬁÌ„… «·√’Ê· «·À«» …', 'EXPENSE', 53, True, True)"
    SeedRow "[AccountCode] = 5700", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5700, '«·œÌÊ‰ «·„⁄œÊ„…', 'EXPENSE', 53, True, False)"
    SeedRow "[AccountCode] = 5800", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5800, '«·“ﬂ«…', 'EXPENSE', 53, True, False)"
    SeedRow "[AccountCode] = 5900", "INSERT INTO [Accounts] ([AccountCode], [AccountName], [AccountType], [ParentCode], [IsPosting], [IsSystem]) VALUES (5900, '„’—Ê›«  „ ‰Ê⁄…', 'EXPENSE', 53, True, True)"
    EndSeed "Accounts", 90
End Sub

Private Sub Seed_JournalSourceTypes()
    If Not BeginSeed("JournalSourceTypes", True) Then Exit Sub
    SeedRow "[SourceType] = 'SALE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('SALE', '›« Ê—… »Ì⁄', 1)"
    SeedRow "[SourceType] = 'SALES_RETURN'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('SALES_RETURN', '„— Ã⁄ »Ì⁄', 2)"
    SeedRow "[SourceType] = 'PURCHASE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('PURCHASE', '›« Ê—… ‘—«¡', 3)"
    SeedRow "[SourceType] = 'PURCHASE_RETURN'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('PURCHASE_RETURN', '„— Ã⁄ ‘—«¡', 4)"
    SeedRow "[SourceType] = 'CUSTOMER_PAYMENT'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('CUSTOMER_PAYMENT', '”‰œ ﬁ»÷ „‰ ⁄„Ì·', 5)"
    SeedRow "[SourceType] = 'SUPPLIER_PAYMENT'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('SUPPLIER_PAYMENT', '”‰œ ’—› ·„Ê—œ', 6)"
    SeedRow "[SourceType] = 'EXPENSE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('EXPENSE', '„’—Ê›', 7)"
    SeedRow "[SourceType] = 'CASH_VOUCHER'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('CASH_VOUCHER', '”‰œ ‰ﬁœÌ…', 8)"
    SeedRow "[SourceType] = 'STOCK_MOVE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('STOCK_MOVE', 'Õ—ﬂ… „Œ“Ê‰ ÌœÊÌ…', 9)"
    SeedRow "[SourceType] = 'STOCK_COUNT'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('STOCK_COUNT', ' ”ÊÌ… Ã—œ', 10)"
    SeedRow "[SourceType] = 'BOX_OPENING'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('BOX_OPENING', '—’Ìœ «›  «ÕÌ ·’‰œÊﬁ', 11)"
    SeedRow "[SourceType] = 'CUSTOMER_OPENING'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('CUSTOMER_OPENING', '—’Ìœ «›  «ÕÌ ·⁄„Ì·', 12)"
    SeedRow "[SourceType] = 'SUPPLIER_OPENING'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('SUPPLIER_OPENING', '—’Ìœ «›  «ÕÌ ·„Ê—œ', 13)"
    SeedRow "[SourceType] = 'MANUAL'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('MANUAL', 'ﬁÌœ ÌœÊÌ', 14)"
    SeedRow "[SourceType] = 'YEAR_CLOSE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('YEAR_CLOSE', 'ﬁÌœ ≈ﬁ›«· «·”‰…', 15)"
    SeedRow "[SourceType] = 'VAT_RETURN'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('VAT_RETURN', ' ”ÊÌ… ≈ﬁ—«— ÷—Ì»… «·ﬁÌ„… «·„÷«›…', 16)"
    SeedRow "[SourceType] = 'VAT_PAYMENT'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('VAT_PAYMENT', '”œ«œ ÷—Ì»… «·ﬁÌ„… «·„÷«›…', 17)"
    SeedRow "[SourceType] = 'BANK_OPENING'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('BANK_OPENING', '—’Ìœ «›  «ÕÌ ·»‰ﬂ', 18)"
    SeedRow "[SourceType] = 'BANK_TX'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('BANK_TX', 'Õ—ﬂ… »‰ﬂÌ…', 19)"
    SeedRow "[SourceType] = 'CHEQUE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('CHEQUE', '‘Ìﬂ Ê«—œ √Ê ’«œ—', 20)"
    SeedRow "[SourceType] = 'CHEQUE_STATUS'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('CHEQUE_STATUS', ' Õ’Ì· √Ê «— œ«œ ‘Ìﬂ', 21)"
    SeedRow "[SourceType] = 'ASSET'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('ASSET', '«ﬁ ‰«¡ √’· À«» ', 22)"
    SeedRow "[SourceType] = 'ASSET_DISPOSAL'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('ASSET_DISPOSAL', '»Ì⁄ √Ê «” »⁄«œ √’· À«» ', 23)"
    SeedRow "[SourceType] = 'DEPRECIATION'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('DEPRECIATION', 'ﬁÌœ «·≈Â·«ﬂ «·‘Â—Ì', 24)"
    SeedRow "[SourceType] = 'PAYROLL'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('PAYROLL', 'ﬁÌœ „”Ì— «·—Ê« »', 25)"
    SeedRow "[SourceType] = 'PAYROLL_PAYMENT'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('PAYROLL_PAYMENT', '’—› «·—Ê« »', 26)"
    SeedRow "[SourceType] = 'COMMISSION'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('COMMISSION', 'ﬁÌœ ⁄„Ê·«  «·„‰œÊ»Ì‰', 27)"
    SeedRow "[SourceType] = 'ACCOUNT_OPENING'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('ACCOUNT_OPENING', '—’Ìœ «›  «ÕÌ ·Õ”«»', 28)"
    SeedRow "[SourceType] = 'CASH_RECEIVE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('CASH_RECEIVE', '«” ·«„  ÕÊÌ· ‰ﬁœÌ…', 29)"
    SeedRow "[SourceType] = 'STOCK_TRANSFER'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('STOCK_TRANSFER', ' ÕÊÌ· »Ì‰ «·„Œ«“‰', 30)"
    SeedRow "[SourceType] = 'STOCK_RECEIVE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('STOCK_RECEIVE', '«” ·«„  ÕÊÌ· „Œ“‰Ì', 31)"
    SeedRow "[SourceType] = 'STOCK_ISSUE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('STOCK_ISSUE', '’—› „Œ“‰Ì ·ÃÂ…', 32)"
    SeedRow "[SourceType] = 'STOCK_RECEIPT'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('STOCK_RECEIPT', '«” ·«„ „Œ“‰Ì „‰ ÃÂ…', 33)"
    SeedRow "[SourceType] = 'DELIVERY_NOTE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('DELIVERY_NOTE', '≈–‰  ”·Ì„ ·⁄„Ì·', 34)"
    SeedRow "[SourceType] = 'RECEIPT_NOTE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('RECEIPT_NOTE', '≈–‰ «” ·«„ „‰ „Ê—œ', 35)"
    SeedRow "[SourceType] = 'ASSET_REVAL'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('ASSET_REVAL', '≈⁄«œ…  ﬁÌÌ„ √’· À«» ', 36)"
    SeedRow "[SourceType] = 'ASSET_TRANSFER'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('ASSET_TRANSFER', '‰ﬁ· √’· À«»  »Ì‰ „—«ﬂ“ «· ﬂ·›…', 37)"
    SeedRow "[SourceType] = 'REP_SHORTAGE'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('REP_SHORTAGE', '⁄Ã“ »÷«⁄… «·„‰œÊ» ”·›… ⁄·ÌÂ', 38)"
    SeedRow "[SourceType] = 'LANDED_COST'", "INSERT INTO [JournalSourceTypes] ([SourceType], [TypeName], [SortOrder]) VALUES ('LANDED_COST', ' ﬂ«·Ì› «” Ì—«œ ⁄·Ï ›« Ê—… ‘—«¡', 39)"
    EndSeed "JournalSourceTypes", 39
End Sub

Private Sub Seed_TransactionTypes()
    If Not BeginSeed("TransactionTypes", True) Then Exit Sub
    SeedRow "[TransactionTypeID] = 1", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (1, 'PURCHASE', '‘—«¡', 1, False)"
    SeedRow "[TransactionTypeID] = 2", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (2, 'SALE', '»Ì⁄', -1, False)"
    SeedRow "[TransactionTypeID] = 3", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (3, 'PURCHASE_RETURN', '„— Ã⁄ ‘—«¡', -1, False)"
    SeedRow "[TransactionTypeID] = 4", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (4, 'SALES_RETURN', '„— Ã⁄ »Ì⁄', 1, False)"
    SeedRow "[TransactionTypeID] = 5", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (5, 'STOCK_IN', '≈÷«›… „Œ“Ê‰', 1, True)"
    SeedRow "[TransactionTypeID] = 6", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (6, 'STOCK_OUT', 'Œ’„ „Œ“Ê‰', -1, True)"
    SeedRow "[TransactionTypeID] = 7", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (7, 'ADJUSTMENT', ' ”ÊÌ… Ã—œ', 0, False)"
    SeedRow "[TransactionTypeID] = 8", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (8, 'OPENING', '—’Ìœ «›  «ÕÌ', 1, True)"
    SeedRow "[TransactionTypeID] = 9", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (9, 'TRANSFER_OUT', ' ÕÊÌ· ’«œ— ·„Œ“‰ ¬Œ—', -1, False)"
    SeedRow "[TransactionTypeID] = 10", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (10, 'TRANSFER_IN', ' ÕÊÌ· Ê«—œ „‰ „Œ“‰ ¬Œ—', 1, False)"
    SeedRow "[TransactionTypeID] = 11", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (11, 'PARTY_ISSUE', '’—› ·ÃÂ… (”‰œ ’—›)', -1, False)"
    SeedRow "[TransactionTypeID] = 12", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (12, 'PARTY_RECEIPT', '«” ·«„ „‰ ÃÂ… (”‰œ «” ·«„)', 1, False)"
    SeedRow "[TransactionTypeID] = 13", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (13, 'DELIVERY_NOTE', ' ”·Ì„ ·⁄„Ì· (≈–‰  ”·Ì„)', -1, False)"
    SeedRow "[TransactionTypeID] = 14", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (14, 'RECEIPT_NOTE', '«” ·«„ „‰ „Ê—œ (≈–‰ «” ·«„)', 1, False)"
    SeedRow "[TransactionTypeID] = 15", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (15, 'LANDED_COST', ' Õ„Ì·  ﬂ«·Ì› «” Ì—«œ ⁄·Ï «· ﬂ·›…', 0, False)"
    SeedRow "[TransactionTypeID] = 16", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (16, 'ASSEMBLY_ISSUE', '’—› „ﬂÊ‰«  ·√„—  Ã„Ì⁄', -1, False)"
    SeedRow "[TransactionTypeID] = 17", "INSERT INTO [TransactionTypes] ([TransactionTypeID], [TypeCode], [TypeName], [Direction], [IsManual]) VALUES (17, 'ASSEMBLY_RECEIPT', '«” ·«„ ’‰› „Ã„Û¯⁄ (√„—  Ã„Ì⁄)', 1, False)"
    EndSeed "TransactionTypes", 17
End Sub

Private Sub Seed_StockParties()
    If Not BeginSeed("StockParties", False) Then Exit Sub
    ExecSeed "INSERT INTO [StockParties] ([StockPartyID], [PartyCode], [PartyName], [PartyType]) VALUES (1, 'SP-1', '«·Â«·ﬂ Ê«· «·›', 'WASTE')"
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
    m_db.Execute "UPDATE [Accounts] SET [AccountName] = '≈Ã„«·Ì «·√—’œ… «·«›  «ÕÌ…' WHERE [AccountCode] = 3900 AND [AccountName] = '√—’œ… «›  «ÕÌ…'", dbFailOnError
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
    m_db.Execute "UPDATE [Permissions] SET [ModuleNameEn] = 'Sales' WHERE [ModuleName] = '«·„»Ì⁄« ' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [ModuleNameEn] = 'Customers' WHERE [ModuleName] = '«·⁄„·«¡' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [ModuleNameEn] = 'Purchases' WHERE [ModuleName] = '«·„‘ —Ì« ' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [ModuleNameEn] = 'Suppliers' WHERE [ModuleName] = '«·„Ê—œÊ‰' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [ModuleNameEn] = 'Inventory' WHERE [ModuleName] = '«·„Œ“Ê‰' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [ModuleNameEn] = 'Expenses' WHERE [ModuleName] = '«·„’—Ê›« ' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [ModuleNameEn] = 'Treasury' WHERE [ModuleName] = '«·Œ“Ì‰…' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [ModuleNameEn] = 'Accounting' WHERE [ModuleName] = '«·Õ”«»« ' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [ModuleNameEn] = 'Reports' WHERE [ModuleName] = '«· ﬁ«—Ì—' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Permissions] SET [ModuleNameEn] = 'System' WHERE [ModuleName] = '«·‰Ÿ«„' AND [ModuleNameEn] Is Null", dbFailOnError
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
    m_db.Execute "UPDATE [Screens] SET [ModuleNameEn] = 'Sales' WHERE [ModuleName] = '«·„»Ì⁄« ' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ModuleNameEn] = 'Customers' WHERE [ModuleName] = '«·⁄„·«¡' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ModuleNameEn] = 'Purchases' WHERE [ModuleName] = '«·„‘ —Ì« ' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ModuleNameEn] = 'Suppliers' WHERE [ModuleName] = '«·„Ê—œÊ‰' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ModuleNameEn] = 'Inventory' WHERE [ModuleName] = '«·„Œ“Ê‰' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ModuleNameEn] = 'Expenses' WHERE [ModuleName] = '«·„’—Ê›« ' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ModuleNameEn] = 'Treasury' WHERE [ModuleName] = '«·Œ“Ì‰…' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ModuleNameEn] = 'Accounting' WHERE [ModuleName] = '«·Õ”«»« ' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ModuleNameEn] = 'Reports' WHERE [ModuleName] = '«· ﬁ«—Ì—' AND [ModuleNameEn] Is Null", dbFailOnError
    m_db.Execute "UPDATE [Screens] SET [ModuleNameEn] = 'System' WHERE [ModuleName] = '«·‰Ÿ«„' AND [ModuleNameEn] Is Null", dbFailOnError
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
    SetFieldRule "CashBoxes", "BoxType", "In (""MAIN"",""CASHIER"",""CUSTODY"")", "MAIN = Œ“Ì‰… —∆Ì”Ì…° CASHIER = ’‰œÊﬁ ﬂ«‘Ì—° CUSTODY = ⁄Âœ… „‰œÊ»"
    SetFieldRule "Settings", "CountryCode", "In (""SA"",""EG"")", "SA = «·”⁄ÊœÌ…° EG = „’—"
    SetFieldRule "Settings", "VATNumber", "Is Null Or Like ""3#############3"" Or Like ""#########""", "«·—ﬁ„ «·÷—Ì»Ì: 15 —ﬁ„« Ì»œ√ ÊÌ‰ ÂÌ »«·—ﬁ„ 3 («·”⁄ÊœÌ…)° √Ê 9 √—ﬁ«„ („’—)"
    SetFieldRule "Customers", "VATNumber", "Is Null Or Like ""3#############3"" Or Like ""#########""", "«·—ﬁ„ «·÷—Ì»Ì: 15 —ﬁ„« Ì»œ√ ÊÌ‰ ÂÌ »«·—ﬁ„ 3 («·”⁄ÊœÌ…)° √Ê 9 √—ﬁ«„ („’—)"
    SetFieldRule "Suppliers", "VATNumber", "Is Null Or Like ""3#############3"" Or Like ""#########""", "«·—ﬁ„ «·÷—Ì»Ì: 15 —ﬁ„« Ì»œ√ ÊÌ‰ ÂÌ »«·—ﬁ„ 3 («·”⁄ÊœÌ…)° √Ê 9 √—ﬁ«„ („’—)"
    SetFieldRule "SalesInvoices", "ZatcaStatus", "In (""NOT_SENT"",""PENDING"",""REPORTED"",""CLEARED"",""WARNING"",""REJECTED"",""SUBMITTED"",""VALID"",""INVALID"",""CANCELLED"")", "Õ«·… €Ì— „⁄—Ê›…"
    SetFieldRule "SalesReturns", "ZatcaStatus", "In (""NOT_SENT"",""PENDING"",""REPORTED"",""CLEARED"",""WARNING"",""REJECTED"",""SUBMITTED"",""VALID"",""INVALID"",""CANCELLED"")", "Õ«·… €Ì— „⁄—Ê›…"
End Sub

Private Sub UpgradeIndexes()
    DropOldIndex "OpeningStock", "UX_ProductID"
End Sub
