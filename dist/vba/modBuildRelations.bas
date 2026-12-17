Attribute VB_Name = "modBuildRelations"
'==============================================================================
' modBuildRelations  -  Retail Store Management System (Phase 3: Relationships)
'
' GENERATED FILE - do not edit by hand.
' Source of truth: tools/schema.py (fk) + tools/relations.py
'                  ->  python3 tools/generate.py
'
' Public procedures (run from the Immediate window, Ctrl+G):
'   BuildRelationships     creates every missing relationship in the back-end
'                          with Enforce Referential Integrity.
'   TestRelationships      checks every relationship and proves that orphan
'                          records are rejected (all test data is rolled back).
'   DropRelationships      DEVELOPMENT ONLY: removes the system relationships.
'
' Run BuildSchema (modBuildSchema) first. Close every table/form before running.
'==============================================================================
Option Compare Database
Option Explicit

Private Const BE_FILE_NAME As String = "RetailStore_BE.accdb"
Private Const MSG_RTL As Long = &H180000           ' vbMsgBoxRight + vbMsgBoxRtlReading
Private Const REL_CASCADE_UPDATE As Long = 256     ' dbRelationUpdateCascade
Private Const REL_CASCADE_DELETE As Long = 4096    ' dbRelationDeleteCascade
Private Const REL_DONT_ENFORCE As Long = 2         ' dbRelationDontEnforce
Private Const ERR_HAS_RELATED_RECORDS As Long = 3200
Private Const ERR_RELATED_RECORD_REQUIRED As Long = 3201
Private Const EXPECTED_RELATION_COUNT As Long = 264

Private m_db As DAO.Database
Private m_created As Long
Private m_skipped As Long
Private m_failed As Long
Private m_passed As Long
Private m_report As String

'------------------------------------------------------------------------------
' Public entry points
'------------------------------------------------------------------------------
Public Function BuildRelationships(Optional ByVal BackEndPath As String = "") As Boolean
    Dim spec As Variant
    On Error GoTo EH
    If Len(BackEndPath) = 0 Then BackEndPath = DefaultBackEndPath()
    If Len(Dir$(BackEndPath)) = 0 Then
        MsgBox "„·› «·»Ì«‰«  €Ì— „ÊÃÊœ: " & BackEndPath & vbCrLf & "‘€¯· BuildSchema √Ê·«.", _
               vbCritical + MSG_RTL, "BuildRelationships"
        Exit Function
    End If

    m_created = 0: m_skipped = 0: m_failed = 0: m_report = ""
    Debug.Print "=== BuildRelationships  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="
    Set m_db = DBEngine.OpenDatabase(BackEndPath)

    ' relationships an older version created and this one no longer enforces: they would
    ' hold index slots (Access allows 32 per table, a relationship takes one on each side)
    For Each spec In RetiredRelations()
        If RelationExistsIn(m_db, spec) Then
            m_db.Relations.Delete spec
            Debug.Print "  - √ı“Ì· : " & spec
        End If
    Next

    For Each spec In RelationSpecs()
        AddRelation spec(0), spec(1), spec(2), spec(3), spec(4), spec(5)
    Next

    m_db.Close
    Set m_db = Nothing
    Debug.Print "--- ÃœÌœ…: " & m_created & " | „ÊÃÊœ…: " & m_skipped & " | ›‘· : " & m_failed

    If m_failed = 0 Then
        MsgBox " „ ≈‰‘«¡ «·⁄·«ﬁ«  »‰Ã«Õ." & vbCrLf & vbCrLf & _
               "⁄·«ﬁ«  ÃœÌœ…: " & m_created & vbCrLf & _
               "⁄·«ﬁ«  „ÊÃÊœ… „”»ﬁ«: " & m_skipped & vbCrLf & vbCrLf & _
               "«·ŒÿÊ… «· «·Ì…: ‘€¯· TestRelationships", vbInformation + MSG_RTL, "BuildRelationships"
        BuildRelationships = True
    Else
        MsgBox "·„ Ì „ ≈‰‘«¡ " & m_failed & " ⁄·«ﬁ…:" & vbCrLf & vbCrLf & Left$(m_report, 900) & _
               vbCrLf & "«· ›«’Ì· ›Ì ‰«›–… Immediate (Ctrl+G).", vbExclamation + MSG_RTL, _
               "BuildRelationships"
    End If
    Exit Function

EH:
    Dim errText As String
    errText = "Œÿ√ " & Err.Number & ": " & Err.Description
    Debug.Print errText
    On Error Resume Next
    If Not m_db Is Nothing Then m_db.Close
    Set m_db = Nothing
    MsgBox errText, vbCritical + MSG_RTL, "BuildRelationships"
End Function

Public Function TestRelationships(Optional ByVal BackEndPath As String = "") As Boolean
    Dim ws As DAO.Workspace, db As DAO.Database
    Dim inTrans As Boolean, productID As Long, invoiceID As Long, lineNo As Long

    On Error GoTo EH
    If Len(BackEndPath) = 0 Then BackEndPath = DefaultBackEndPath()
    m_passed = 0: m_failed = 0: m_report = ""
    Debug.Print "=== TestRelationships  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="

    Set ws = DBEngine.Workspaces(0)
    Set db = ws.OpenDatabase(BackEndPath)

    ' 1) every relationship exists, is enforced and has the right cascade options
    CheckRelationsExist db

    ws.BeginTrans
    inTrans = True

    ' 2) records pointing to something that does not exist are rejected
    ExpectRejected db, "INSERT INTO [SalesInvoices] ([InvoiceNumber], [CustomerID], [EmployeeID]) VALUES ('TEST-RI-1', 999999, 1)", _
                   "›« Ê—… »Ì⁄ ·⁄„Ì· €Ì— „ÊÃÊœ"
    ExpectRejected db, "INSERT INTO [SalesInvoices] ([InvoiceNumber], [CustomerID], [EmployeeID]) VALUES ('TEST-RI-2', 1, 999999)", _
                   "›« Ê—… »Ì⁄ »„ÊŸ› €Ì— „ÊÃÊœ"
    ExpectRejected db, "INSERT INTO [SalesInvoiceDetails] ([SalesInvoiceID], [LineNumber], [ProductID], [Quantity], [UnitPrice]) VALUES (999999, 1, 999999, 1, 1)", _
                   "”ÿ— »Ì⁄ ·›« Ê—… €Ì— „ÊÃÊœ…"
    ExpectRejected db, "INSERT INTO [PurchaseInvoices] ([InvoiceNumber], [SupplierID], [EmployeeID]) VALUES ('TEST-RI-3', 999999, 1)", _
                   "›« Ê—… ‘—«¡ ·„Ê—œ €Ì— „ÊÃÊœ"
    ExpectRejected db, "INSERT INTO [Products] ([ProductCode], [ProductName], [CategoryID]) VALUES ('TEST-RI-X', 'x', 999999)", _
                   "„‰ Ã » ’‰Ì› €Ì— „ÊÃÊœ"
    ExpectRejected db, "INSERT INTO [Products] ([ProductCode], [ProductName], [SupplierID]) VALUES ('TEST-RI-Y', 'y', 999999)", _
                   "„‰ Ã »„Ê—œ €Ì— „ÊÃÊœ"
    ExpectRejected db, "INSERT INTO [InventoryTransactions] ([ProductID], [TransactionTypeID], [Quantity]) VALUES (999999, 1, 1)", _
                   "Õ—ﬂ… „Œ“Ê‰ ·„‰ Ã €Ì— „ÊÃÊœ"
    ExpectRejected db, "INSERT INTO [CustomerPayments] ([PaymentNumber], [CustomerID], [Amount], [EmployeeID]) VALUES ('TEST-RI-4', 999999, 10, 1)", _
                   "”‰œ ﬁ»÷ ·⁄„Ì· €Ì— „ÊÃÊœ"
    ExpectRejected db, "INSERT INTO [SupplierPayments] ([PaymentNumber], [SupplierID], [Amount], [EmployeeID]) VALUES ('TEST-RI-5', 999999, 10, 1)", _
                   "”‰œ ’—› ·„Ê—œ €Ì— „ÊÃÊœ"
    ExpectRejected db, "INSERT INTO [Expenses] ([ExpenseNumber], [ExpenseTypeID], [Amount], [TotalAmount], [EmployeeID]) VALUES ('TEST-RI-6', 999999, 10, 10, 1)", _
                   "„’—Ê› »‰Ê⁄ €Ì— „ÊÃÊœ"
    ExpectRejected db, "INSERT INTO [Employees] ([EmployeeName], [Username], [RoleID]) VALUES ('x', 'test_ri_user', 999999)", _
                   "„” Œœ„ »œÊ— €Ì— „ÊÃÊœ"
    ExpectRejected db, "INSERT INTO [RolePermissions] ([RoleID], [PermissionKey]) VALUES (3, 'NO_SUCH_KEY')", _
                   "’·«ÕÌ… €Ì— „⁄—¯›… ·œÊ—"

    ' 3) cascade scenario: a product and an invoice with two lines
    db.Execute "INSERT INTO [Products] ([ProductCode], [ProductName]) VALUES ('TEST-RI-P', 'TEST')", dbFailOnError
    productID = LastID(db)
    db.Execute "INSERT INTO [SalesInvoices] ([InvoiceNumber], [CustomerID], [EmployeeID]) VALUES ('TEST-RI-INV', 1, 1)", dbFailOnError
    invoiceID = LastID(db)
    For lineNo = 1 To 2
        db.Execute "INSERT INTO [SalesInvoiceDetails] ([SalesInvoiceID], [LineNumber], [ProductID], [Quantity], [UnitPrice]) VALUES (" & invoiceID & ", " & lineNo & ", " & productID & ", 2, 10)", dbFailOnError
    Next

    ' 4) master records that are in use cannot be deleted
    ExpectRejected db, "DELETE FROM [Roles] WHERE [RoleID] = 1", "Õ–› œÊ— „— »ÿ »„” Œœ„Ì‰"
    ExpectRejected db, "DELETE FROM [Customers] WHERE [CustomerID] = 1", "Õ–› «·⁄„Ì· «·‰ﬁœÌ („— »ÿ »«·≈⁄œ«œ« )"
    ExpectRejected db, "DELETE FROM [Categories] WHERE [CategoryID] = 1", "Õ–›  ’‰Ì›  ” Œœ„Â „‰ Ã« "
    ExpectRejected db, "DELETE FROM [Employees] WHERE [EmployeeID] = 1", "Õ–› «·„” Œœ„ admin Ê·Â ⁄„·Ì« "
    ExpectRejected db, "DELETE FROM [Products] WHERE [ProductID] = " & productID, "Õ–› „‰ Ã ·Â „»Ì⁄« "

    ' 5) deleting an invoice removes its lines automatically (cascade delete)
    db.Execute "DELETE FROM [SalesInvoices] WHERE [SalesInvoiceID] = " & invoiceID, dbFailOnError
    Call Record(ScalarLong(db, "SELECT COUNT(*) FROM [SalesInvoiceDetails] WHERE [SalesInvoiceID] = " & invoiceID) = 0, _
                "Õ–› «·›« Ê—… ÌÕ–› √”ÿ—Â«  ·ﬁ«∆Ì«")

    ' 6) renaming a permission key updates the roles that use it (cascade update)
    db.Execute "UPDATE [Permissions] SET [PermissionKey] = 'SALES_POS_TEST' WHERE [PermissionKey] = 'SALES_POS'", dbFailOnError
    Call Record(ScalarLong(db, "SELECT COUNT(*) FROM [RolePermissions] WHERE [PermissionKey] = 'SALES_POS_TEST'") > 0 And _
                ScalarLong(db, "SELECT COUNT(*) FROM [RolePermissions] WHERE [PermissionKey] = 'SALES_POS'") = 0, _
                " €ÌÌ— —„“ ’·«ÕÌ… Ì‰⁄ﬂ” ⁄·Ï ’·«ÕÌ«  «·√œÊ«—")

    ws.Rollback
    inTrans = False
    db.Close

    Debug.Print "--- ‰ÃÕ: " & m_passed & " | ›‘·: " & m_failed & " ( „ «· —«Ã⁄ ⁄‰ ﬂ· »Ì«‰«  «·«Œ »«—)"
    If m_failed = 0 Then
        Call ResultBox("Ã„Ì⁄ «Œ »«—«  «·⁄·«ﬁ«  ‰«ÃÕ… (" & m_passed & " «Œ »«—«)." & vbCrLf & _
               "·« Ì„ﬂ‰ ≈œŒ«· ”Ã·«  Ì Ì„…° Ê·« Õ–› »Ì«‰«  „” Œœ„…." & vbCrLf & _
               "·„  ı —ﬂ √Ì »Ì«‰«  «Œ »«— ›Ì «·ﬁ«⁄œ….", vbInformation + MSG_RTL, "TestRelationships")
        TestRelationships = True
    Else
        Call ResultBox("‰ÃÕ " & m_passed & " Ê›‘· " & m_failed & ":" & vbCrLf & vbCrLf & _
               Left$(m_report, 900), vbExclamation + MSG_RTL, "TestRelationships")
    End If
    Exit Function

EH:
    Dim errText As String
    errText = "Œÿ√ €Ì— „ Êﬁ⁄ " & Err.Number & ": " & Err.Description
    Debug.Print errText
    On Error Resume Next
    If inTrans Then ws.Rollback
    db.Close
    Call ResultBox(errText & vbCrLf & " „ «· —«Ã⁄ ⁄‰ »Ì«‰«  «·«Œ »«—.", vbCritical + MSG_RTL, _
           "TestRelationships")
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

Public Sub DropRelationships(Optional ByVal BackEndPath As String = "")
    ' DEVELOPMENT ONLY - removes the relationships created by BuildRelationships.
    Dim db As DAO.Database, spec As Variant, removed As Long

    If InputBox("”Ì „ Õ–› ⁄·«ﬁ«  «·‰Ÿ«„ («·»Ì«‰«  ·«  ıÕ–›)." & vbCrLf & _
                "·· √ﬂÌœ «ﬂ » DELETE", "DropRelationships") <> "DELETE" Then Exit Sub
    If Len(BackEndPath) = 0 Then BackEndPath = DefaultBackEndPath()
    Set db = DBEngine.OpenDatabase(BackEndPath)
    For Each spec In RelationSpecs()
        If RelationExistsIn(db, spec(0)) Then
            db.Relations.Delete spec(0)
            removed = removed + 1
        End If
    Next
    db.Close
    MsgBox " „ Õ–› " & removed & " ⁄·«ﬁ….", vbInformation + MSG_RTL
End Sub

'------------------------------------------------------------------------------
' Building
'------------------------------------------------------------------------------
Private Sub AddRelation(ByVal RelName As String, ByVal ParentTable As String, _
                        ByVal ParentField As String, ByVal ChildTable As String, _
                        ByVal ChildField As String, ByVal Attributes As Long)
    Dim rel As DAO.Relation, existing As String, orphans As Long
    On Error GoTo EH

    If RelationExistsIn(m_db, RelName) Then
        m_skipped = m_skipped + 1
        Debug.Print "  = „ÊÃÊœ… „”»ﬁ«: " & RelName
        Exit Sub
    End If
    existing = SameLinkName(m_db, ParentTable, ParentField, ChildTable, ChildField)
    If Len(existing) > 0 Then
        m_skipped = m_skipped + 1
        Debug.Print "  = „ÊÃÊœ… »«”„ ¬Œ— (" & existing & "): " & RelName
        Exit Sub
    End If

    orphans = CountOrphans(m_db, ParentTable, ParentField, ChildTable, ChildField)
    If orphans > 0 Then
        Fail RelName & ": ÌÊÃœ " & orphans & " ”Ã· ›Ì " & ChildTable & "." & ChildField & _
             " Ì‘Ì— ≈·Ï ”Ã· €Ì— „ÊÃÊœ ›Ì " & ParentTable & ". √’·ÕÂ« À„ √⁄œ «· ‘€Ì·."
        Exit Sub
    End If

    Set rel = m_db.CreateRelation(RelName, ParentTable, ChildTable, Attributes)
    rel.Fields.Append rel.CreateField(ParentField)
    rel.Fields(ParentField).ForeignName = ChildField
    m_db.Relations.Append rel
    m_created = m_created + 1
    Debug.Print "  + " & RelName
    Exit Sub

EH:
    Fail RelName & ": Œÿ√ " & Err.Number & " - " & Err.Description
End Sub

Private Function CountOrphans(ByVal db As DAO.Database, ByVal ParentTable As String, _
                              ByVal ParentField As String, ByVal ChildTable As String, _
                              ByVal ChildField As String) As Long
    CountOrphans = ScalarLong(db, _
        "SELECT COUNT(*) FROM [" & ChildTable & "] AS c LEFT JOIN [" & ParentTable & "] AS p " & _
        "ON c.[" & ChildField & "] = p.[" & ParentField & "] " & _
        "WHERE c.[" & ChildField & "] Is Not Null AND p.[" & ParentField & "] Is Null")
End Function

'------------------------------------------------------------------------------
' Testing
'------------------------------------------------------------------------------
Private Sub CheckRelationsExist(ByVal db As DAO.Database)
    Dim spec As Variant, rel As DAO.Relation, checked As Long, problem As String

    For Each spec In RelationSpecs()
        checked = checked + 1
        problem = ""
        If Not RelationExistsIn(db, spec(0)) Then
            problem = "€Ì— „ÊÃÊœ…"
        Else
            Set rel = db.Relations(spec(0))
            If StrComp(rel.Table, spec(1), vbTextCompare) <> 0 _
               Or StrComp(rel.ForeignTable, spec(3), vbTextCompare) <> 0 Then
                problem = " —»ÿ Ãœ«Ê· „Œ ·›…"
            ElseIf StrComp(rel.Fields(0).Name, spec(2), vbTextCompare) <> 0 _
                   Or StrComp(rel.Fields(0).ForeignName, spec(4), vbTextCompare) <> 0 Then
                problem = " —»ÿ ÕﬁÊ·« „Œ ·›…"
            ElseIf (rel.Attributes And REL_DONT_ENFORCE) <> 0 Then
                problem = "·«  ›—÷ «· ﬂ«„· «·„—Ã⁄Ì"
            ElseIf (rel.Attributes And (REL_CASCADE_DELETE Or REL_CASCADE_UPDATE)) <> spec(5) Then
                problem = "ŒÌ«—«  «·Õ–›/«· ÕœÌÀ «·„  «·Ì €Ì— ’ÕÌÕ…"
            End If
        End If
        If Len(problem) = 0 Then
            m_passed = m_passed + 1
        Else
            Fail "«·⁄·«ﬁ… " & spec(0) & ": " & problem
        End If
    Next
    Call Record(checked = EXPECTED_RELATION_COUNT, "⁄œœ «·⁄·«ﬁ«  «·„⁄—¯›… = " & EXPECTED_RELATION_COUNT)
    Debug.Print "›ıÕ’  " & checked & " ⁄·«ﬁ…"
End Sub

Private Sub ExpectRejected(ByVal db As DAO.Database, ByVal Sql As String, ByVal Label As String)
    Dim errNo As Long, errText As String
    On Error Resume Next
    db.Execute Sql, dbFailOnError
    errNo = Err.Number
    errText = Err.Description
    On Error GoTo 0

    If errNo = ERR_RELATED_RECORD_REQUIRED Or errNo = ERR_HAS_RELATED_RECORDS Then
        Record True, "„—›Ê÷ ﬂ„« ÂÊ „ Êﬁ⁄: " & Label
    ElseIf errNo = 0 Then
        Record False, " „ ﬁ»Ê· ⁄„·Ì… ÌÃ» —›÷Â«: " & Label
    Else
        Record False, Label & ": —ı›÷  ·”»» ¬Œ— (" & errNo & " " & errText & ")"
    End If
End Sub

Private Sub Record(ByVal Passed As Boolean, ByVal Label As String)
    If Passed Then
        m_passed = m_passed + 1
        Debug.Print "[OK] " & Label
    Else
        Fail Label
    End If
End Sub

Private Sub Fail(ByVal Msg As String)
    m_failed = m_failed + 1
    m_report = m_report & "- " & Msg & vbCrLf
    Debug.Print "[X] " & Msg
End Sub

'------------------------------------------------------------------------------
' Helpers
'------------------------------------------------------------------------------
Private Function DefaultBackEndPath() As String
    DefaultBackEndPath = CurrentProject.Path & "\" & BE_FILE_NAME
End Function

Private Function RelationExistsIn(ByVal db As DAO.Database, ByVal RelName As String) As Boolean
    Dim rel As DAO.Relation
    For Each rel In db.Relations
        If StrComp(rel.Name, RelName, vbTextCompare) = 0 Then
            RelationExistsIn = True
            Exit Function
        End If
    Next
End Function

Private Function SameLinkName(ByVal db As DAO.Database, ByVal ParentTable As String, _
                              ByVal ParentField As String, ByVal ChildTable As String, _
                              ByVal ChildField As String) As String
    ' Name of a relationship (e.g. drawn by hand) that already links the same fields.
    Dim rel As DAO.Relation
    For Each rel In db.Relations
        If StrComp(rel.Table, ParentTable, vbTextCompare) = 0 _
           And StrComp(rel.ForeignTable, ChildTable, vbTextCompare) = 0 Then
            If rel.Fields.Count = 1 Then
                If StrComp(rel.Fields(0).Name, ParentField, vbTextCompare) = 0 _
                   And StrComp(rel.Fields(0).ForeignName, ChildField, vbTextCompare) = 0 Then
                    SameLinkName = rel.Name
                    Exit Function
                End If
            End If
        End If
    Next
End Function

Private Function ScalarLong(ByVal db As DAO.Database, ByVal Sql As String) As Long
    Dim rs As DAO.Recordset
    Set rs = db.OpenRecordset(Sql, dbOpenSnapshot)
    ScalarLong = Nz(rs(0), 0)
    rs.Close
End Function

Private Function LastID(ByVal db As DAO.Database) As Long
    LastID = ScalarLong(db, "SELECT @@IDENTITY")
End Function

'------------------------------------------------------------------------------
' Generated: relationship list
' Array(Name, ParentTable, ParentField, ChildTable, ChildField, Attributes)
'------------------------------------------------------------------------------
Private Function RelationSpecs() As Collection
    Dim c As New Collection
    c.Add Array("FK_Settings_DefaultCustomerID", "Customers", "CustomerID", "Settings", "DefaultCustomerID", 0&)
    c.Add Array("FK_Settings_DefaultBankID", "Banks", "BankID", "Settings", "DefaultBankID", 0&)
    c.Add Array("FK_RolePermissions_RoleID", "Roles", "RoleID", "RolePermissions", "RoleID", 4096&)
    c.Add Array("FK_RolePermissions_PermissionKey", "Permissions", "PermissionKey", "RolePermissions", "PermissionKey", 4352&)
    c.Add Array("FK_Employees_RoleID", "Roles", "RoleID", "Employees", "RoleID", 0&)
    c.Add Array("FK_Employees_CashBoxID", "CashBoxes", "CashBoxID", "Employees", "CashBoxID", 0&)
    c.Add Array("FK_Employees_CostCenterID", "CostCenters", "CostCenterID", "Employees", "CostCenterID", 0&)
    c.Add Array("FK_Employees_WarehouseID", "Warehouses", "WarehouseID", "Employees", "WarehouseID", 0&)
    c.Add Array("FK_UserScreens_EmployeeID", "Employees", "EmployeeID", "UserScreens", "EmployeeID", 0&)
    c.Add Array("FK_UserScreens_ScreenName", "Screens", "ScreenName", "UserScreens", "ScreenName", 256&)
    c.Add Array("FK_Activations_EmployeeID", "Employees", "EmployeeID", "Activations", "EmployeeID", 0&)
    c.Add Array("FK_CurrencyRates_CurrencyCode", "Currencies", "CurrencyCode", "CurrencyRates", "CurrencyCode", 256&)
    c.Add Array("FK_CashBoxes_SalesRepID", "SalesReps", "SalesRepID", "CashBoxes", "SalesRepID", 0&)
    c.Add Array("FK_CashBoxUsers_CashBoxID", "CashBoxes", "CashBoxID", "CashBoxUsers", "CashBoxID", 0&)
    c.Add Array("FK_CashBoxUsers_EmployeeID", "Employees", "EmployeeID", "CashBoxUsers", "EmployeeID", 0&)
    c.Add Array("FK_Warehouses_CostCenterID", "CostCenters", "CostCenterID", "Warehouses", "CostCenterID", 0&)
    c.Add Array("FK_Warehouses_SalesRepID", "SalesReps", "SalesRepID", "Warehouses", "SalesRepID", 0&)
    c.Add Array("FK_Suppliers_CurrencyCode", "Currencies", "CurrencyCode", "Suppliers", "CurrencyCode", 256&)
    c.Add Array("FK_Customers_SalesRepID", "SalesReps", "SalesRepID", "Customers", "SalesRepID", 0&)
    c.Add Array("FK_Customers_PriceListID", "PriceLists", "PriceListID", "Customers", "PriceListID", 0&)
    c.Add Array("FK_Products_CategoryID", "Categories", "CategoryID", "Products", "CategoryID", 0&)
    c.Add Array("FK_Products_UnitID", "Units", "UnitID", "Products", "UnitID", 0&)
    c.Add Array("FK_Products_SupplierID", "Suppliers", "SupplierID", "Products", "SupplierID", 0&)
    c.Add Array("FK_ProductUnits_ProductID", "Products", "ProductID", "ProductUnits", "ProductID", 0&)
    c.Add Array("FK_ProductUnits_UnitID", "Units", "UnitID", "ProductUnits", "UnitID", 0&)
    c.Add Array("FK_PriceListItems_PriceListID", "PriceLists", "PriceListID", "PriceListItems", "PriceListID", 4096&)
    c.Add Array("FK_PriceListItems_ProductID", "Products", "ProductID", "PriceListItems", "ProductID", 0&)
    c.Add Array("FK_PriceListItems_UnitID", "Units", "UnitID", "PriceListItems", "UnitID", 0&)
    c.Add Array("FK_Promotions_ProductID", "Products", "ProductID", "Promotions", "ProductID", 0&)
    c.Add Array("FK_Promotions_CategoryID", "Categories", "CategoryID", "Promotions", "CategoryID", 0&)
    c.Add Array("FK_Promotions_GetProductID", "Products", "ProductID", "Promotions", "GetProductID", 0&)
    c.Add Array("FK_SalesInvoices_CustomerID", "Customers", "CustomerID", "SalesInvoices", "CustomerID", 0&)
    c.Add Array("FK_SalesInvoices_EmployeeID", "Employees", "EmployeeID", "SalesInvoices", "EmployeeID", 0&)
    c.Add Array("FK_SalesInvoices_PaymentMethodID", "PaymentMethods", "PaymentMethodID", "SalesInvoices", "PaymentMethodID", 0&)
    c.Add Array("FK_SalesInvoices_CashBoxID", "CashBoxes", "CashBoxID", "SalesInvoices", "CashBoxID", 0&)
    c.Add Array("FK_SalesInvoices_BankID", "Banks", "BankID", "SalesInvoices", "BankID", 0&)
    c.Add Array("FK_SalesInvoices_CostCenterID", "CostCenters", "CostCenterID", "SalesInvoices", "CostCenterID", 0&)
    c.Add Array("FK_SalesInvoices_SalesRepID", "SalesReps", "SalesRepID", "SalesInvoices", "SalesRepID", 0&)
    c.Add Array("FK_SalesInvoices_WarehouseID", "Warehouses", "WarehouseID", "SalesInvoices", "WarehouseID", 0&)
    c.Add Array("FK_SalesInvoices_CouponID", "Coupons", "CouponID", "SalesInvoices", "CouponID", 0&)
    c.Add Array("FK_SalesInvoiceDetails_SalesInvoiceID", "SalesInvoices", "SalesInvoiceID", "SalesInvoiceDetails", "SalesInvoiceID", 4096&)
    c.Add Array("FK_SalesInvoiceDetails_ProductID", "Products", "ProductID", "SalesInvoiceDetails", "ProductID", 0&)
    c.Add Array("FK_SalesInvoiceDetails_UnitID", "Units", "UnitID", "SalesInvoiceDetails", "UnitID", 0&)
    c.Add Array("FK_SalesInvoiceDetails_PromotionID", "Promotions", "PromotionID", "SalesInvoiceDetails", "PromotionID", 0&)
    c.Add Array("FK_SalesReturns_SalesInvoiceID", "SalesInvoices", "SalesInvoiceID", "SalesReturns", "SalesInvoiceID", 0&)
    c.Add Array("FK_SalesReturns_CustomerID", "Customers", "CustomerID", "SalesReturns", "CustomerID", 0&)
    c.Add Array("FK_SalesReturns_EmployeeID", "Employees", "EmployeeID", "SalesReturns", "EmployeeID", 0&)
    c.Add Array("FK_SalesReturns_PaymentMethodID", "PaymentMethods", "PaymentMethodID", "SalesReturns", "PaymentMethodID", 0&)
    c.Add Array("FK_SalesReturns_CashBoxID", "CashBoxes", "CashBoxID", "SalesReturns", "CashBoxID", 0&)
    c.Add Array("FK_SalesReturns_BankID", "Banks", "BankID", "SalesReturns", "BankID", 0&)
    c.Add Array("FK_SalesReturns_CostCenterID", "CostCenters", "CostCenterID", "SalesReturns", "CostCenterID", 0&)
    c.Add Array("FK_SalesReturns_SalesRepID", "SalesReps", "SalesRepID", "SalesReturns", "SalesRepID", 0&)
    c.Add Array("FK_SalesReturns_WarehouseID", "Warehouses", "WarehouseID", "SalesReturns", "WarehouseID", 0&)
    c.Add Array("FK_SalesReturnDetails_SalesReturnID", "SalesReturns", "SalesReturnID", "SalesReturnDetails", "SalesReturnID", 4096&)
    c.Add Array("FK_SalesReturnDetails_SalesDetailID", "SalesInvoiceDetails", "SalesDetailID", "SalesReturnDetails", "SalesDetailID", 0&)
    c.Add Array("FK_SalesReturnDetails_ProductID", "Products", "ProductID", "SalesReturnDetails", "ProductID", 0&)
    c.Add Array("FK_SalesReturnDetails_UnitID", "Units", "UnitID", "SalesReturnDetails", "UnitID", 0&)
    c.Add Array("FK_PurchaseInvoices_SupplierID", "Suppliers", "SupplierID", "PurchaseInvoices", "SupplierID", 0&)
    c.Add Array("FK_PurchaseInvoices_EmployeeID", "Employees", "EmployeeID", "PurchaseInvoices", "EmployeeID", 0&)
    c.Add Array("FK_PurchaseInvoices_PaymentMethodID", "PaymentMethods", "PaymentMethodID", "PurchaseInvoices", "PaymentMethodID", 0&)
    c.Add Array("FK_PurchaseInvoices_CashBoxID", "CashBoxes", "CashBoxID", "PurchaseInvoices", "CashBoxID", 0&)
    c.Add Array("FK_PurchaseInvoices_BankID", "Banks", "BankID", "PurchaseInvoices", "BankID", 0&)
    c.Add Array("FK_PurchaseInvoices_CurrencyCode", "Currencies", "CurrencyCode", "PurchaseInvoices", "CurrencyCode", 256&)
    c.Add Array("FK_PurchaseInvoices_WarehouseID", "Warehouses", "WarehouseID", "PurchaseInvoices", "WarehouseID", 0&)
    c.Add Array("FK_PurchaseInvoiceDetails_PurchaseInvoiceID", "PurchaseInvoices", "PurchaseInvoiceID", "PurchaseInvoiceDetails", "PurchaseInvoiceID", 4096&)
    c.Add Array("FK_PurchaseInvoiceDetails_ProductID", "Products", "ProductID", "PurchaseInvoiceDetails", "ProductID", 0&)
    c.Add Array("FK_PurchaseInvoiceDetails_UnitID", "Units", "UnitID", "PurchaseInvoiceDetails", "UnitID", 0&)
    c.Add Array("FK_PurchaseReturns_PurchaseInvoiceID", "PurchaseInvoices", "PurchaseInvoiceID", "PurchaseReturns", "PurchaseInvoiceID", 0&)
    c.Add Array("FK_PurchaseReturns_SupplierID", "Suppliers", "SupplierID", "PurchaseReturns", "SupplierID", 0&)
    c.Add Array("FK_PurchaseReturns_EmployeeID", "Employees", "EmployeeID", "PurchaseReturns", "EmployeeID", 0&)
    c.Add Array("FK_PurchaseReturns_PaymentMethodID", "PaymentMethods", "PaymentMethodID", "PurchaseReturns", "PaymentMethodID", 0&)
    c.Add Array("FK_PurchaseReturns_CashBoxID", "CashBoxes", "CashBoxID", "PurchaseReturns", "CashBoxID", 0&)
    c.Add Array("FK_PurchaseReturns_BankID", "Banks", "BankID", "PurchaseReturns", "BankID", 0&)
    c.Add Array("FK_PurchaseReturns_CurrencyCode", "Currencies", "CurrencyCode", "PurchaseReturns", "CurrencyCode", 256&)
    c.Add Array("FK_PurchaseReturns_WarehouseID", "Warehouses", "WarehouseID", "PurchaseReturns", "WarehouseID", 0&)
    c.Add Array("FK_PurchaseReturnDetails_PurchaseReturnID", "PurchaseReturns", "PurchaseReturnID", "PurchaseReturnDetails", "PurchaseReturnID", 4096&)
    c.Add Array("FK_PurchaseReturnDetails_PurchaseDetailID", "PurchaseInvoiceDetails", "PurchaseDetailID", "PurchaseReturnDetails", "PurchaseDetailID", 0&)
    c.Add Array("FK_PurchaseReturnDetails_ProductID", "Products", "ProductID", "PurchaseReturnDetails", "ProductID", 0&)
    c.Add Array("FK_PurchaseReturnDetails_UnitID", "Units", "UnitID", "PurchaseReturnDetails", "UnitID", 0&)
    c.Add Array("FK_CustomerPayments_CustomerID", "Customers", "CustomerID", "CustomerPayments", "CustomerID", 0&)
    c.Add Array("FK_CustomerPayments_PaymentMethodID", "PaymentMethods", "PaymentMethodID", "CustomerPayments", "PaymentMethodID", 0&)
    c.Add Array("FK_CustomerPayments_SalesInvoiceID", "SalesInvoices", "SalesInvoiceID", "CustomerPayments", "SalesInvoiceID", 0&)
    c.Add Array("FK_CustomerPayments_EmployeeID", "Employees", "EmployeeID", "CustomerPayments", "EmployeeID", 0&)
    c.Add Array("FK_CustomerPayments_CashBoxID", "CashBoxes", "CashBoxID", "CustomerPayments", "CashBoxID", 0&)
    c.Add Array("FK_CustomerPayments_BankID", "Banks", "BankID", "CustomerPayments", "BankID", 0&)
    c.Add Array("FK_CustomerPayments_CurrencyCode", "Currencies", "CurrencyCode", "CustomerPayments", "CurrencyCode", 256&)
    c.Add Array("FK_CustomerPayments_SalesRepID", "SalesReps", "SalesRepID", "CustomerPayments", "SalesRepID", 0&)
    c.Add Array("FK_SupplierPayments_SupplierID", "Suppliers", "SupplierID", "SupplierPayments", "SupplierID", 0&)
    c.Add Array("FK_SupplierPayments_PaymentMethodID", "PaymentMethods", "PaymentMethodID", "SupplierPayments", "PaymentMethodID", 0&)
    c.Add Array("FK_SupplierPayments_PurchaseInvoiceID", "PurchaseInvoices", "PurchaseInvoiceID", "SupplierPayments", "PurchaseInvoiceID", 0&)
    c.Add Array("FK_SupplierPayments_EmployeeID", "Employees", "EmployeeID", "SupplierPayments", "EmployeeID", 0&)
    c.Add Array("FK_SupplierPayments_CashBoxID", "CashBoxes", "CashBoxID", "SupplierPayments", "CashBoxID", 0&)
    c.Add Array("FK_SupplierPayments_BankID", "Banks", "BankID", "SupplierPayments", "BankID", 0&)
    c.Add Array("FK_SupplierPayments_CurrencyCode", "Currencies", "CurrencyCode", "SupplierPayments", "CurrencyCode", 256&)
    c.Add Array("FK_BankTransactions_BankID", "Banks", "BankID", "BankTransactions", "BankID", 0&)
    c.Add Array("FK_BankTransactions_ToBankID", "Banks", "BankID", "BankTransactions", "ToBankID", 0&)
    c.Add Array("FK_BankTransactions_CashBoxID", "CashBoxes", "CashBoxID", "BankTransactions", "CashBoxID", 0&)
    c.Add Array("FK_BankTransactions_CounterAccount", "Accounts", "AccountCode", "BankTransactions", "CounterAccount", 0&)
    c.Add Array("FK_BankTransactions_EmployeeID", "Employees", "EmployeeID", "BankTransactions", "EmployeeID", 0&)
    c.Add Array("FK_Cheques_CustomerID", "Customers", "CustomerID", "Cheques", "CustomerID", 0&)
    c.Add Array("FK_Cheques_SupplierID", "Suppliers", "SupplierID", "Cheques", "SupplierID", 0&)
    c.Add Array("FK_Cheques_BankID", "Banks", "BankID", "Cheques", "BankID", 0&)
    c.Add Array("FK_Cheques_EmployeeID", "Employees", "EmployeeID", "Cheques", "EmployeeID", 0&)
    c.Add Array("FK_FixedAssets_AssetAccount", "Accounts", "AccountCode", "FixedAssets", "AssetAccount", 0&)
    c.Add Array("FK_FixedAssets_CostCenterID", "CostCenters", "CostCenterID", "FixedAssets", "CostCenterID", 0&)
    c.Add Array("FK_FixedAssets_BankID", "Banks", "BankID", "FixedAssets", "BankID", 0&)
    c.Add Array("FK_FixedAssets_CashBoxID", "CashBoxes", "CashBoxID", "FixedAssets", "CashBoxID", 0&)
    c.Add Array("FK_FixedAssets_CounterAccount", "Accounts", "AccountCode", "FixedAssets", "CounterAccount", 0&)
    c.Add Array("FK_FixedAssets_DisposalBankID", "Banks", "BankID", "FixedAssets", "DisposalBankID", 0&)
    c.Add Array("FK_FixedAssets_DisposalCashBoxID", "CashBoxes", "CashBoxID", "FixedAssets", "DisposalCashBoxID", 0&)
    c.Add Array("FK_FixedAssets_EmployeeID", "Employees", "EmployeeID", "FixedAssets", "EmployeeID", 0&)
    c.Add Array("FK_AssetDepreciations_RunID", "DepreciationRuns", "RunID", "AssetDepreciations", "RunID", 4096&)
    c.Add Array("FK_AssetDepreciations_AssetID", "FixedAssets", "AssetID", "AssetDepreciations", "AssetID", 0&)
    c.Add Array("FK_AssetRevaluations_AssetID", "FixedAssets", "AssetID", "AssetRevaluations", "AssetID", 0&)
    c.Add Array("FK_AssetTransfers_AssetID", "FixedAssets", "AssetID", "AssetTransfers", "AssetID", 0&)
    c.Add Array("FK_AssetTransfers_FromCenterID", "CostCenters", "CostCenterID", "AssetTransfers", "FromCenterID", 0&)
    c.Add Array("FK_AssetTransfers_ToCenterID", "CostCenters", "CostCenterID", "AssetTransfers", "ToCenterID", 0&)
    c.Add Array("FK_SalesReps_EmployeeID", "Employees", "EmployeeID", "SalesReps", "EmployeeID", 0&)
    c.Add Array("FK_SalesReps_CostCenterID", "CostCenters", "CostCenterID", "SalesReps", "CostCenterID", 0&)
    c.Add Array("FK_SalesRepTargets_SalesRepID", "SalesReps", "SalesRepID", "SalesRepTargets", "SalesRepID", 4096&)
    c.Add Array("FK_CommissionLines_CommissionRunID", "CommissionRuns", "CommissionRunID", "CommissionLines", "CommissionRunID", 4096&)
    c.Add Array("FK_CommissionLines_SalesRepID", "SalesReps", "SalesRepID", "CommissionLines", "SalesRepID", 0&)
    c.Add Array("FK_CommissionLines_CostCenterID", "CostCenters", "CostCenterID", "CommissionLines", "CostCenterID", 0&)
    c.Add Array("FK_BudgetLines_BudgetID", "Budgets", "BudgetID", "BudgetLines", "BudgetID", 4096&)
    c.Add Array("FK_BudgetLines_AccountCode", "Accounts", "AccountCode", "BudgetLines", "AccountCode", 0&)
    c.Add Array("FK_BudgetLines_CostCenterID", "CostCenters", "CostCenterID", "BudgetLines", "CostCenterID", 0&)
    c.Add Array("FK_PayrollRuns_BankID", "Banks", "BankID", "PayrollRuns", "BankID", 0&)
    c.Add Array("FK_PayrollRuns_CashBoxID", "CashBoxes", "CashBoxID", "PayrollRuns", "CashBoxID", 0&)
    c.Add Array("FK_PayrollRuns_EmployeeID", "Employees", "EmployeeID", "PayrollRuns", "EmployeeID", 0&)
    c.Add Array("FK_PayrollLines_PayrollRunID", "PayrollRuns", "PayrollRunID", "PayrollLines", "PayrollRunID", 4096&)
    c.Add Array("FK_PayrollLines_EmployeeID", "Employees", "EmployeeID", "PayrollLines", "EmployeeID", 0&)
    c.Add Array("FK_PayrollLines_CostCenterID", "CostCenters", "CostCenterID", "PayrollLines", "CostCenterID", 0&)
    c.Add Array("FK_BankReconciliations_BankID", "Banks", "BankID", "BankReconciliations", "BankID", 0&)
    c.Add Array("FK_BankClearings_ReconciliationID", "BankReconciliations", "ReconciliationID", "BankClearings", "ReconciliationID", 4096&)
    c.Add Array("FK_BankClearings_BankID", "Banks", "BankID", "BankClearings", "BankID", 0&)
    c.Add Array("FK_CustomerAllocations_PaymentID", "CustomerPayments", "PaymentID", "CustomerAllocations", "PaymentID", 4096&)
    c.Add Array("FK_CustomerAllocations_SalesInvoiceID", "SalesInvoices", "SalesInvoiceID", "CustomerAllocations", "SalesInvoiceID", 0&)
    c.Add Array("FK_InstallmentPlans_SalesInvoiceID", "SalesInvoices", "SalesInvoiceID", "InstallmentPlans", "SalesInvoiceID", 0&)
    c.Add Array("FK_InstallmentPlans_CustomerID", "Customers", "CustomerID", "InstallmentPlans", "CustomerID", 0&)
    c.Add Array("FK_InstallmentLines_PlanID", "InstallmentPlans", "PlanID", "InstallmentLines", "PlanID", 4096&)
    c.Add Array("FK_LoyaltyMoves_CustomerID", "Customers", "CustomerID", "LoyaltyMoves", "CustomerID", 0&)
    c.Add Array("FK_LoyaltyMoves_SalesInvoiceID", "SalesInvoices", "SalesInvoiceID", "LoyaltyMoves", "SalesInvoiceID", 0&)
    c.Add Array("FK_LoyaltyMoves_CouponID", "Coupons", "CouponID", "LoyaltyMoves", "CouponID", 0&)
    c.Add Array("FK_ProductSerials_ProductID", "Products", "ProductID", "ProductSerials", "ProductID", 0&)
    c.Add Array("FK_ProductSerials_PurchaseInvoiceID", "PurchaseInvoices", "PurchaseInvoiceID", "ProductSerials", "PurchaseInvoiceID", 0&)
    c.Add Array("FK_ProductSerials_SalesInvoiceID", "SalesInvoices", "SalesInvoiceID", "ProductSerials", "SalesInvoiceID", 0&)
    c.Add Array("FK_ProductSerials_CustomerID", "Customers", "CustomerID", "ProductSerials", "CustomerID", 0&)
    c.Add Array("FK_ProductBatches_ProductID", "Products", "ProductID", "ProductBatches", "ProductID", 0&)
    c.Add Array("FK_ProductBatches_WarehouseID", "Warehouses", "WarehouseID", "ProductBatches", "WarehouseID", 0&)
    c.Add Array("FK_ProductBatches_PurchaseInvoiceID", "PurchaseInvoices", "PurchaseInvoiceID", "ProductBatches", "PurchaseInvoiceID", 0&)
    c.Add Array("FK_BatchMoves_BatchID", "ProductBatches", "BatchID", "BatchMoves", "BatchID", 4096&)
    c.Add Array("FK_LandedCosts_PurchaseInvoiceID", "PurchaseInvoices", "PurchaseInvoiceID", "LandedCosts", "PurchaseInvoiceID", 0&)
    c.Add Array("FK_LandedCosts_SupplierID", "Suppliers", "SupplierID", "LandedCosts", "SupplierID", 0&)
    c.Add Array("FK_LandedCosts_CurrencyCode", "Currencies", "CurrencyCode", "LandedCosts", "CurrencyCode", 256&)
    c.Add Array("FK_LandedCostCharges_LandedCostID", "LandedCosts", "LandedCostID", "LandedCostCharges", "LandedCostID", 4096&)
    c.Add Array("FK_LandedCostLines_LandedCostID", "LandedCosts", "LandedCostID", "LandedCostLines", "LandedCostID", 4096&)
    c.Add Array("FK_AssemblyOrders_WarehouseID", "Warehouses", "WarehouseID", "AssemblyOrders", "WarehouseID", 0&)
    c.Add Array("FK_AssemblyLines_AssemblyID", "AssemblyOrders", "AssemblyID", "AssemblyLines", "AssemblyID", 4096&)
    c.Add Array("FK_ApprovalRules_RoleID", "Roles", "RoleID", "ApprovalRules", "RoleID", 0&)
    c.Add Array("FK_ApprovalSteps_RequestID", "ApprovalRequests", "RequestID", "ApprovalSteps", "RequestID", 4096&)
    c.Add Array("FK_ApprovalSteps_RoleID", "Roles", "RoleID", "ApprovalSteps", "RoleID", 0&)
    c.Add Array("FK_Messages_CustomerID", "Customers", "CustomerID", "Messages", "CustomerID", 0&)
    c.Add Array("FK_SerialRepairs_SerialID", "ProductSerials", "SerialID", "SerialRepairs", "SerialID", 0&)
    c.Add Array("FK_GiftCards_CustomerID", "Customers", "CustomerID", "GiftCards", "CustomerID", 0&)
    c.Add Array("FK_GiftCards_PaymentID", "CustomerPayments", "PaymentID", "GiftCards", "PaymentID", 0&)
    c.Add Array("FK_SupplierAllocations_PaymentID", "SupplierPayments", "PaymentID", "SupplierAllocations", "PaymentID", 4096&)
    c.Add Array("FK_SupplierAllocations_PurchaseInvoiceID", "PurchaseInvoices", "PurchaseInvoiceID", "SupplierAllocations", "PurchaseInvoiceID", 0&)
    c.Add Array("FK_Expenses_ExpenseTypeID", "ExpenseTypes", "ExpenseTypeID", "Expenses", "ExpenseTypeID", 0&)
    c.Add Array("FK_Expenses_PaymentMethodID", "PaymentMethods", "PaymentMethodID", "Expenses", "PaymentMethodID", 0&)
    c.Add Array("FK_Expenses_EmployeeID", "Employees", "EmployeeID", "Expenses", "EmployeeID", 0&)
    c.Add Array("FK_Expenses_CashBoxID", "CashBoxes", "CashBoxID", "Expenses", "CashBoxID", 0&)
    c.Add Array("FK_Expenses_BankID", "Banks", "BankID", "Expenses", "BankID", 0&)
    c.Add Array("FK_Expenses_CostCenterID", "CostCenters", "CostCenterID", "Expenses", "CostCenterID", 0&)
    c.Add Array("FK_Expenses_RecurringID", "RecurringExpenses", "RecurringID", "Expenses", "RecurringID", 0&)
    c.Add Array("FK_Expenses_CurrencyCode", "Currencies", "CurrencyCode", "Expenses", "CurrencyCode", 256&)
    c.Add Array("FK_RecurringExpenses_ExpenseTypeID", "ExpenseTypes", "ExpenseTypeID", "RecurringExpenses", "ExpenseTypeID", 0&)
    c.Add Array("FK_RecurringExpenses_PaymentMethodID", "PaymentMethods", "PaymentMethodID", "RecurringExpenses", "PaymentMethodID", 0&)
    c.Add Array("FK_RecurringExpenses_CashBoxID", "CashBoxes", "CashBoxID", "RecurringExpenses", "CashBoxID", 0&)
    c.Add Array("FK_RecurringExpenses_BankID", "Banks", "BankID", "RecurringExpenses", "BankID", 0&)
    c.Add Array("FK_RecurringExpenses_CostCenterID", "CostCenters", "CostCenterID", "RecurringExpenses", "CostCenterID", 0&)
    c.Add Array("FK_CashVouchers_CashBoxID", "CashBoxes", "CashBoxID", "CashVouchers", "CashBoxID", 0&)
    c.Add Array("FK_CashVouchers_ToCashBoxID", "CashBoxes", "CashBoxID", "CashVouchers", "ToCashBoxID", 0&)
    c.Add Array("FK_CashVouchers_ExpenseID", "Expenses", "ExpenseID", "CashVouchers", "ExpenseID", 0&)
    c.Add Array("FK_CashVouchers_ClosingID", "CashClosings", "ClosingID", "CashVouchers", "ClosingID", 0&)
    c.Add Array("FK_CashVouchers_AdvanceEmployeeID", "Employees", "EmployeeID", "CashVouchers", "AdvanceEmployeeID", 0&)
    c.Add Array("FK_CashVouchers_CostCenterID", "CostCenters", "CostCenterID", "CashVouchers", "CostCenterID", 0&)
    c.Add Array("FK_CashVouchers_EmployeeID", "Employees", "EmployeeID", "CashVouchers", "EmployeeID", 0&)
    c.Add Array("FK_CashVouchers_SalesRepID", "SalesReps", "SalesRepID", "CashVouchers", "SalesRepID", 0&)
    c.Add Array("FK_CashClosings_CashBoxID", "CashBoxes", "CashBoxID", "CashClosings", "CashBoxID", 0&)
    c.Add Array("FK_CashClosings_EmployeeID", "Employees", "EmployeeID", "CashClosings", "EmployeeID", 0&)
    c.Add Array("FK_CashClosings_ToCashBoxID", "CashBoxes", "CashBoxID", "CashClosings", "ToCashBoxID", 0&)
    c.Add Array("FK_JournalEntries_SourceType", "JournalSourceTypes", "SourceType", "JournalEntries", "SourceType", 256&)
    c.Add Array("FK_JournalEntries_CurrencyCode", "Currencies", "CurrencyCode", "JournalEntries", "CurrencyCode", 256&)
    c.Add Array("FK_JournalLines_EntryID", "JournalEntries", "EntryID", "JournalLines", "EntryID", 4096&)
    c.Add Array("FK_JournalLines_AccountCode", "Accounts", "AccountCode", "JournalLines", "AccountCode", 0&)
    c.Add Array("FK_JournalLines_CostCenterID", "CostCenters", "CostCenterID", "JournalLines", "CostCenterID", 0&)
    c.Add Array("FK_FiscalYearClosingLines_YearClosingID", "FiscalYearClosings", "YearClosingID", "FiscalYearClosingLines", "YearClosingID", 4096&)
    c.Add Array("FK_FiscalYearClosingLines_AccountCode", "Accounts", "AccountCode", "FiscalYearClosingLines", "AccountCode", 0&)
    c.Add Array("FK_VatReturns_PaidAccount", "Accounts", "AccountCode", "VatReturns", "PaidAccount", 0&)
    c.Add Array("FK_ManualEntries_EmployeeID", "Employees", "EmployeeID", "ManualEntries", "EmployeeID", 0&)
    c.Add Array("FK_ManualEntries_CurrencyCode", "Currencies", "CurrencyCode", "ManualEntries", "CurrencyCode", 256&)
    c.Add Array("FK_ManualEntryLines_ManualEntryID", "ManualEntries", "ManualEntryID", "ManualEntryLines", "ManualEntryID", 4096&)
    c.Add Array("FK_ManualEntryLines_AccountCode", "Accounts", "AccountCode", "ManualEntryLines", "AccountCode", 0&)
    c.Add Array("FK_ManualEntryLines_CostCenterID", "CostCenters", "CostCenterID", "ManualEntryLines", "CostCenterID", 0&)
    c.Add Array("FK_OpeningBalances_AccountCode", "Accounts", "AccountCode", "OpeningBalances", "AccountCode", 0&)
    c.Add Array("FK_OpeningStock_ProductID", "Products", "ProductID", "OpeningStock", "ProductID", 0&)
    c.Add Array("FK_OpeningStock_WarehouseID", "Warehouses", "WarehouseID", "OpeningStock", "WarehouseID", 0&)
    c.Add Array("FK_InventoryTransactions_ProductID", "Products", "ProductID", "InventoryTransactions", "ProductID", 0&)
    c.Add Array("FK_InventoryTransactions_TransactionTypeID", "TransactionTypes", "TransactionTypeID", "InventoryTransactions", "TransactionTypeID", 0&)
    c.Add Array("FK_InventoryTransactions_EmployeeID", "Employees", "EmployeeID", "InventoryTransactions", "EmployeeID", 0&)
    c.Add Array("FK_InventoryTransactions_WarehouseID", "Warehouses", "WarehouseID", "InventoryTransactions", "WarehouseID", 0&)
    c.Add Array("FK_StockTransfers_FromWarehouseID", "Warehouses", "WarehouseID", "StockTransfers", "FromWarehouseID", 0&)
    c.Add Array("FK_StockTransfers_ToWarehouseID", "Warehouses", "WarehouseID", "StockTransfers", "ToWarehouseID", 0&)
    c.Add Array("FK_StockTransferLines_StockTransferID", "StockTransfers", "StockTransferID", "StockTransferLines", "StockTransferID", 4096&)
    c.Add Array("FK_StockTransferLines_ProductID", "Products", "ProductID", "StockTransferLines", "ProductID", 0&)
    c.Add Array("FK_StockParties_AccountCode", "Accounts", "AccountCode", "StockParties", "AccountCode", 0&)
    c.Add Array("FK_StockParties_CostCenterID", "CostCenters", "CostCenterID", "StockParties", "CostCenterID", 0&)
    c.Add Array("FK_StockDocuments_WarehouseID", "Warehouses", "WarehouseID", "StockDocuments", "WarehouseID", 0&)
    c.Add Array("FK_StockDocuments_StockPartyID", "StockParties", "StockPartyID", "StockDocuments", "StockPartyID", 0&)
    c.Add Array("FK_StockDocumentLines_StockDocumentID", "StockDocuments", "StockDocumentID", "StockDocumentLines", "StockDocumentID", 4096&)
    c.Add Array("FK_StockDocumentLines_ProductID", "Products", "ProductID", "StockDocumentLines", "ProductID", 0&)
    c.Add Array("FK_StockNotes_WarehouseID", "Warehouses", "WarehouseID", "StockNotes", "WarehouseID", 0&)
    c.Add Array("FK_StockNotes_CustomerID", "Customers", "CustomerID", "StockNotes", "CustomerID", 0&)
    c.Add Array("FK_StockNotes_SupplierID", "Suppliers", "SupplierID", "StockNotes", "SupplierID", 0&)
    c.Add Array("FK_StockNotes_SalesOrderID", "SalesOrders", "SalesOrderID", "StockNotes", "SalesOrderID", 0&)
    c.Add Array("FK_StockNotes_PurchaseOrderID", "PurchaseOrders", "PurchaseOrderID", "StockNotes", "PurchaseOrderID", 0&)
    c.Add Array("FK_StockNotes_SalesInvoiceID", "SalesInvoices", "SalesInvoiceID", "StockNotes", "SalesInvoiceID", 0&)
    c.Add Array("FK_StockNotes_PurchaseInvoiceID", "PurchaseInvoices", "PurchaseInvoiceID", "StockNotes", "PurchaseInvoiceID", 0&)
    c.Add Array("FK_StockNoteLines_StockNoteID", "StockNotes", "StockNoteID", "StockNoteLines", "StockNoteID", 4096&)
    c.Add Array("FK_StockNoteLines_ProductID", "Products", "ProductID", "StockNoteLines", "ProductID", 0&)
    c.Add Array("FK_StockNoteLines_SalesOrderLineID", "SalesOrderLines", "SalesOrderLineID", "StockNoteLines", "SalesOrderLineID", 0&)
    c.Add Array("FK_StockNoteLines_PurchaseOrderLineID", "PurchaseOrderLines", "PurchaseOrderLineID", "StockNoteLines", "PurchaseOrderLineID", 0&)
    c.Add Array("FK_SalesOrders_CustomerID", "Customers", "CustomerID", "SalesOrders", "CustomerID", 0&)
    c.Add Array("FK_SalesOrders_WarehouseID", "Warehouses", "WarehouseID", "SalesOrders", "WarehouseID", 0&)
    c.Add Array("FK_SalesOrders_SalesRepID", "SalesReps", "SalesRepID", "SalesOrders", "SalesRepID", 0&)
    c.Add Array("FK_Quotations_CustomerID", "Customers", "CustomerID", "Quotations", "CustomerID", 0&)
    c.Add Array("FK_Quotations_SalesOrderID", "SalesOrders", "SalesOrderID", "Quotations", "SalesOrderID", 0&)
    c.Add Array("FK_Quotations_SalesInvoiceID", "SalesInvoices", "SalesInvoiceID", "Quotations", "SalesInvoiceID", 0&)
    c.Add Array("FK_QuotationLines_QuotationID", "Quotations", "QuotationID", "QuotationLines", "QuotationID", 4096&)
    c.Add Array("FK_QuotationLines_ProductID", "Products", "ProductID", "QuotationLines", "ProductID", 0&)
    c.Add Array("FK_PurchaseOrders_SupplierID", "Suppliers", "SupplierID", "PurchaseOrders", "SupplierID", 0&)
    c.Add Array("FK_PurchaseOrders_WarehouseID", "Warehouses", "WarehouseID", "PurchaseOrders", "WarehouseID", 0&)
    c.Add Array("FK_PurchaseOrderLines_PurchaseOrderID", "PurchaseOrders", "PurchaseOrderID", "PurchaseOrderLines", "PurchaseOrderID", 4096&)
    c.Add Array("FK_PurchaseOrderLines_ProductID", "Products", "ProductID", "PurchaseOrderLines", "ProductID", 0&)
    c.Add Array("FK_RepDays_SalesRepID", "SalesReps", "SalesRepID", "RepDays", "SalesRepID", 0&)
    c.Add Array("FK_RepDays_WarehouseID", "Warehouses", "WarehouseID", "RepDays", "WarehouseID", 0&)
    c.Add Array("FK_RepDays_CashBoxID", "CashBoxes", "CashBoxID", "RepDays", "CashBoxID", 0&)
    c.Add Array("FK_RepDays_StoreID", "Warehouses", "WarehouseID", "RepDays", "StoreID", 0&)
    c.Add Array("FK_RepDays_StockCountID", "StockCounts", "StockCountID", "RepDays", "StockCountID", 0&)
    c.Add Array("FK_RepDays_ClosingID", "CashClosings", "ClosingID", "RepDays", "ClosingID", 0&)
    c.Add Array("FK_RouteStops_SalesRepID", "SalesReps", "SalesRepID", "RouteStops", "SalesRepID", 4096&)
    c.Add Array("FK_RouteStops_CustomerID", "Customers", "CustomerID", "RouteStops", "CustomerID", 0&)
    c.Add Array("FK_RepVisits_SalesRepID", "SalesReps", "SalesRepID", "RepVisits", "SalesRepID", 0&)
    c.Add Array("FK_RepVisits_CustomerID", "Customers", "CustomerID", "RepVisits", "CustomerID", 0&)
    c.Add Array("FK_RepPrices_SalesRepID", "SalesReps", "SalesRepID", "RepPrices", "SalesRepID", 4096&)
    c.Add Array("FK_RepPrices_ProductID", "Products", "ProductID", "RepPrices", "ProductID", 0&)
    c.Add Array("FK_SalesOrderLines_SalesOrderID", "SalesOrders", "SalesOrderID", "SalesOrderLines", "SalesOrderID", 4096&)
    c.Add Array("FK_SalesOrderLines_ProductID", "Products", "ProductID", "SalesOrderLines", "ProductID", 0&)
    c.Add Array("FK_StockCounts_CategoryID", "Categories", "CategoryID", "StockCounts", "CategoryID", 0&)
    c.Add Array("FK_StockCounts_EmployeeID", "Employees", "EmployeeID", "StockCounts", "EmployeeID", 0&)
    c.Add Array("FK_StockCounts_WarehouseID", "Warehouses", "WarehouseID", "StockCounts", "WarehouseID", 0&)
    c.Add Array("FK_StockCountDetails_StockCountID", "StockCounts", "StockCountID", "StockCountDetails", "StockCountID", 4096&)
    c.Add Array("FK_StockCountDetails_ProductID", "Products", "ProductID", "StockCountDetails", "ProductID", 0&)
    c.Add Array("FK_AuditChanges_LogID", "AuditLog", "LogID", "AuditChanges", "LogID", 4096&)
    Set RelationSpecs = c
End Function

Private Function RetiredRelations() As Variant
    RetiredRelations = Array("FK_AssetRevaluations_EmployeeID", "FK_AssetTransfers_EmployeeID", "FK_AuditLog_EmployeeID", _
                             "FK_BankReconciliations_EmployeeID", "FK_Budgets_EmployeeID", "FK_CashVouchers_ReceivedByID", _
                             "FK_CommissionRuns_EmployeeID", "FK_CustomerAllocations_EmployeeID", "FK_DepreciationRuns_EmployeeID", _
                             "FK_FiscalYearClosings_EmployeeID", "FK_InstallmentPlans_EmployeeID", "FK_PeriodClosings_EmployeeID", _
                             "FK_PurchaseOrders_EmployeeID", "FK_Quotations_EmployeeID", "FK_RepDays_AdvanceEmployeeID", _
                             "FK_RepDays_EmployeeID", "FK_RepVisits_EmployeeID", "FK_SalesOrders_EmployeeID", _
                             "FK_StockCounts_PostedByID", "FK_StockDocuments_EmployeeID", "FK_StockNotes_EmployeeID", _
                             "FK_StockTransfers_EmployeeID", "FK_StockTransfers_ReceivedByID", "FK_SupplierAllocations_EmployeeID", _
                             "FK_VatReturns_EmployeeID", "FK_Warehouses_KeeperID")
End Function
