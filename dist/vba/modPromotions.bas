Attribute VB_Name = "modPromotions"
'==============================================================================
' modPromotions  -  Retail Store Management System
'
' Promotions and coupons (docs/114, module 8 of docs/69). The same rules live in Python
' (tools/promotion_reference.py) and C# (RetailStore.Domain/Sales/PromotionEngine.cs).
'   Promotions  PERCENT  a rate off a line (after its own discount): a product, a category or every product;
'                        MinQty > 0 = only a line with at least that many pieces
'               BUY_GET  buy BuyQty pieces of ProductID, get GetQty pieces of GetProductID (Null = the same)
'                        at GetPercent off (1 = free). The same product: sets = pieces \ (BuyQty + GetQty);
'                        another product: sets = pieces \ BuyQty; the free pieces go over the lines of the
'                        product to get, in their order
'               Valid on the day of the sale (IsActive, ValidFrom..ValidTo, Null = open). Each line takes one
'               promotion: the biggest discount (a tie: the smaller id), never more than what is left of it.
'   Coupons     a code typed at the POS: a rate or an amount off the invoice after the line and promotion
'               discounts, MinInvoice, MaxUses (0 = no limit, counted on SalesInvoices.CouponID), dates.
' The POS keeps the promotion of each cart line in tmpPOSLines.PromoDiscount / PromotionID (RecalcPOS);
' PostSaleFromCart works them out again, adds them to the line discount, writes SalesInvoiceDetails.PromotionID
' and SalesInvoices.CouponID, and leaves both out of the user's discount limit (CheckDiscountAllowed).
'==============================================================================
Option Compare Database
Option Explicit

'------------------------------------------------------------------------------
' The engine
'------------------------------------------------------------------------------
Public Function PromoLineRoom(ByVal Qty As Currency, ByVal Price As Currency, ByVal OwnDiscount As Currency) As Currency
    ' What a promotion may still take off a line: its value less its own discount.
    PromoLineRoom = RoundMoney(CDec(Qty) * CDec(Price)) - OwnDiscount
    If PromoLineRoom < 0 Then PromoLineRoom = 0
End Function

Public Function PromotionValidSql(ByVal OnDate As Date) As String
    ' The WHERE of the promotions and coupons valid on a day.
    PromotionValidSql = "IsActive <> 0 AND (ValidFrom Is Null OR ValidFrom <= " & SqlDate(DateValue(OnDate)) & _
                        ") AND (ValidTo Is Null OR ValidTo >= " & SqlDate(DateValue(OnDate)) & ")"
End Function

Public Sub PromotionDiscounts(ByVal LineCount As Long, ByRef Products() As Long, ByRef Cats() As Long, _
                              ByRef Qtys() As Currency, ByRef Factors() As Currency, ByRef Prices() As Currency, _
                              ByRef OwnDiscounts() As Currency, ByVal OnDate As Date, ByRef PromoIDs() As Long, _
                              ByRef PromoDisc() As Currency)
    ' For each line (0 .. LineCount - 1): the id of its promotion (0 = none) and its discount.
    Dim rs As DAO.Recordset, i As Long, cur() As Currency, room As Currency, pieces As Variant, sets As Variant
    Dim free As Variant, take As Variant, getProduct As Long, buyProduct As Long, disc As Currency
    If LineCount <= 0 Then Exit Sub
    ReDim PromoIDs(0 To LineCount - 1)
    ReDim PromoDisc(0 To LineCount - 1)
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM Promotions WHERE " & PromotionValidSql(OnDate) & _
                                     " ORDER BY PromotionID", dbOpenSnapshot)
    Do Until rs.EOF
        ReDim cur(0 To LineCount - 1)
        If rs!PromoType = "PERCENT" Then
            For i = 0 To LineCount - 1
                If PercentPromoFits(rs, Products(i), Cats(i), CDec(Qtys(i)) * CDec(Factors(i))) Then
                    room = PromoLineRoom(Qtys(i), Prices(i), OwnDiscounts(i))
                    disc = RoundMoney(CDec(room) * CDec(rs!DiscountPercent))
                    If disc > room Then disc = room
                    cur(i) = disc
                End If
            Next
        ElseIf rs!PromoType = "BUY_GET" And Nz(rs!ProductID, 0) <> 0 And Nz(rs!BuyQty, 0) > 0 And Nz(rs!GetQty, 0) > 0 Then
            buyProduct = rs!ProductID
            getProduct = Nz(rs!GetProductID, buyProduct)
            pieces = CDec(0)
            For i = 0 To LineCount - 1
                If Products(i) = buyProduct Then pieces = pieces + CDec(Qtys(i)) * CDec(Factors(i))
            Next
            If getProduct = buyProduct Then
                sets = Int(pieces / (CDec(rs!BuyQty) + CDec(rs!GetQty)))
            Else
                sets = Int(pieces / CDec(rs!BuyQty))
            End If
            free = sets * CDec(rs!GetQty)
            For i = 0 To LineCount - 1
                If free <= 0 Then Exit For
                If Products(i) = getProduct And Factors(i) > 0 Then
                    take = CDec(Qtys(i)) * CDec(Factors(i))
                    If take > free Then take = free
                    free = free - take
                    room = PromoLineRoom(Qtys(i), Prices(i), OwnDiscounts(i))
                    disc = RoundMoney(take * CDec(Prices(i)) / CDec(Factors(i)) * CDec(rs!GetPercent))
                    If disc > room Then disc = room
                    cur(i) = disc
                End If
            Next
        End If
        For i = 0 To LineCount - 1
            If cur(i) > PromoDisc(i) Then
                PromoDisc(i) = cur(i)
                PromoIDs(i) = rs!PromotionID
            End If
        Next
        rs.MoveNext
    Loop
    rs.Close
End Sub

Public Function PercentPromoFits(ByVal rs As DAO.Recordset, ByVal ProductID As Long, ByVal CategoryID As Long, _
                                 ByVal Pieces As Variant) As Boolean
    ' A PERCENT promotion touches a line: its product (or none), its category (or none), at least MinQty pieces.
    If Nz(rs!ProductID, 0) <> 0 Then
        If rs!ProductID <> ProductID Then Exit Function
    End If
    If Nz(rs!CategoryID, 0) <> 0 Then
        If rs!CategoryID <> CategoryID Then Exit Function
    End If
    If Nz(rs!MinQty, 0) > 0 Then
        If Pieces < CDec(rs!MinQty) Then Exit Function
    End If
    PercentPromoFits = True
End Function

'------------------------------------------------------------------------------
' The cart of the POS (tmpPOSLines)
'------------------------------------------------------------------------------
Public Function CartPromotions(ByRef PromoIDs() As Long, ByRef PromoDisc() As Currency, ByVal OnDate As Date) As Long
    ' The promotions of the cart lines in their order (LineNo); returns the number of lines.
    Dim rs As DAO.Recordset, n As Long
    Dim prods() As Long, cats() As Long, qtys() As Currency, factors() As Currency, prices() As Currency, discs() As Currency
    Set rs = CurrentDb.OpenRecordset("SELECT t.ProductID, t.Quantity, t.UnitPrice, t.LineDiscount, t.UnitFactor, " & _
                                     "p.CategoryID FROM tmpPOSLines AS t LEFT JOIN Products AS p ON t.ProductID = p.ProductID " & _
                                     "ORDER BY t.LineNo", dbOpenSnapshot)
    Do Until rs.EOF
        ReDim Preserve prods(0 To n)
        ReDim Preserve cats(0 To n)
        ReDim Preserve qtys(0 To n)
        ReDim Preserve factors(0 To n)
        ReDim Preserve prices(0 To n)
        ReDim Preserve discs(0 To n)
        prods(n) = Nz(rs!ProductID, 0)
        cats(n) = Nz(rs!CategoryID, 0)
        qtys(n) = Nz(rs!Quantity, 0)
        factors(n) = Nz(rs!UnitFactor, 1)
        If factors(n) <= 0 Then factors(n) = 1
        prices(n) = Nz(rs!UnitPrice, 0)
        discs(n) = Nz(rs!LineDiscount, 0)
        n = n + 1
        rs.MoveNext
    Loop
    rs.Close
    If n > 0 Then PromotionDiscounts n, prods, cats, qtys, factors, prices, discs, OnDate, PromoIDs, PromoDisc
    CartPromotions = n
End Function

Public Sub ApplyCartPromotions()
    ' RecalcPOS: the promotion of each cart line today, shown in its own column.
    Dim rs As DAO.Recordset, ids() As Long, disc() As Currency, n As Long, i As Long
    n = CartPromotions(ids, disc, Date)
    If n = 0 Then Exit Sub
    Set rs = CurrentDb.OpenRecordset("SELECT LineNo, PromoDiscount, PromotionID FROM tmpPOSLines ORDER BY LineNo", _
                                     dbOpenDynaset, dbSeeChanges)
    For i = 0 To n - 1
        If rs.EOF Then Exit For
        If Nz(rs!PromoDiscount, 0) <> disc(i) Or Nz(rs!PromotionID, 0) <> ids(i) Then
            rs.Edit
            rs!PromoDiscount = disc(i)
            If ids(i) > 0 Then
                rs!PromotionID = ids(i)
            Else
                rs!PromotionID = Null
            End If
            rs.Update
        End If
        rs.MoveNext
    Next
    rs.Close
End Sub

'------------------------------------------------------------------------------
' Coupons
'------------------------------------------------------------------------------
Public Function CouponUses(ByVal CouponID As Long) As Long
    CouponUses = Nz(DbValue("SELECT Count(*) FROM SalesInvoices WHERE CouponID = " & CouponID), 0)
End Function

Public Function CouponProblem(ByVal Code As String, ByVal BaseAmount As Currency, ByVal OnDate As Date, _
                              ByRef CouponID As Long, ByRef Discount As Currency) As String
    ' "" when the coupon can be used on an invoice of BaseAmount (after the line and promotion discounts); then its id
    ' and its discount.
    Dim rs As DAO.Recordset, ok As Boolean, uses As Long
    CouponID = 0
    Discount = 0
    Code = Trim$(Code)
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM Coupons WHERE CouponCode = " & SqlText(Code), dbOpenSnapshot)
    If rs.EOF Then
        CouponProblem = "«·ﬂÊ»Ê‰ ´" & Code & "ª €Ì— „ÊÃÊœ."
        rs.Close
        Exit Function
    End If
    ok = rs!IsActive
    If Not IsNull(rs!ValidFrom) Then
        If rs!ValidFrom > DateValue(OnDate) Then ok = False
    End If
    If Not IsNull(rs!ValidTo) Then
        If rs!ValidTo < DateValue(OnDate) Then ok = False
    End If
    If Not ok Then
        CouponProblem = "«·ﬂÊ»Ê‰ ´" & Code & "ª €Ì— ”«—Ì «·ÌÊ„."
        rs.Close
        Exit Function
    End If
    If Nz(rs!MaxUses, 0) > 0 Then
        uses = CouponUses(rs!CouponID)
        If uses >= rs!MaxUses Then
            CouponProblem = "«·ﬂÊ»Ê‰ ´" & Code & "ª «” ı⁄„· «·⁄œœ «·„”„ÊÕ »Â."
            rs.Close
            Exit Function
        End If
    End If
    If BaseAmount < Nz(rs!MinInvoice, 0) Then
        CouponProblem = "«·ﬂÊ»Ê‰ ´" & Code & "ª ÌÕ «Ã ›« Ê—… ·«  ﬁ· ⁄‰ " & Format$(rs!MinInvoice, "#,##0.00") & "."
        rs.Close
        Exit Function
    End If
    If BaseAmount < 0 Then BaseAmount = 0
    If Nz(rs!DiscountPercent, 0) > 0 Then
        Discount = RoundMoney(CDec(BaseAmount) * CDec(rs!DiscountPercent))
    Else
        Discount = RoundMoney(Nz(rs!DiscountAmount, 0))
    End If
    If Discount > BaseAmount Then Discount = BaseAmount
    CouponID = rs!CouponID
    rs.Close
End Function

'------------------------------------------------------------------------------
' The screens (modForms.FormBeforeUpdate)
'------------------------------------------------------------------------------
Public Function PromotionProblem(ByVal PromoType As Variant, ByVal ProductID As Variant, ByVal CategoryID As Variant, _
                                 ByVal DiscountPercent As Variant, ByVal BuyQty As Variant, ByVal GetQty As Variant, _
                                 ByVal GetPercent As Variant, ByVal ValidFrom As Variant, ByVal ValidTo As Variant) As String
    If Nz(PromoType, "") <> "PERCENT" And Nz(PromoType, "") <> "BUY_GET" Then
        PromotionProblem = "«Œ — ‰Ê⁄ «·⁄—÷."
        Exit Function
    End If
    If Not IsNull(ValidFrom) And Not IsNull(ValidTo) Then
        If ValidTo < ValidFrom Then
            PromotionProblem = " «—ÌŒ ‰Â«Ì… «·⁄—÷ ﬁ»· »œ«Ì Â."
            Exit Function
        End If
    End If
    If PromoType = "PERCENT" Then
        If Nz(DiscountPercent, 0) <= 0 Then
            PromotionProblem = "«ﬂ » ‰”»… Œ’„ «·⁄—÷."
        ElseIf Not IsNull(ProductID) And Not IsNull(CategoryID) Then
            PromotionProblem = "«Œ — «·’‰› √Ê «· ’‰Ì›° ·« «·«À‰Ì‰."
        End If
        Exit Function
    End If
    If IsNull(ProductID) Then
        PromotionProblem = "«Œ — «·’‰› «·–Ì Ìı‘ —Ï ›Ì «·⁄—÷."
    ElseIf Nz(BuyQty, 0) <= 0 Or Nz(GetQty, 0) <= 0 Then
        PromotionProblem = "«ﬂ » ﬂ„Ì… «·‘—«¡ Êﬂ„Ì… «·ÂœÌ…."
    ElseIf Nz(GetPercent, 0) <= 0 Then
        PromotionProblem = "«ﬂ » ‰”»… Œ’„ «·ÂœÌ… (100% = „Ã«‰«)."
    End If
End Function

Public Function CouponSetupProblem(ByVal DiscountPercent As Variant, ByVal DiscountAmount As Variant, _
                                   ByVal ValidFrom As Variant, ByVal ValidTo As Variant) As String
    If Not IsNull(ValidFrom) And Not IsNull(ValidTo) Then
        If ValidTo < ValidFrom Then
            CouponSetupProblem = " «—ÌŒ ‰Â«Ì… «·ﬂÊ»Ê‰ ﬁ»· »œ«Ì Â."
            Exit Function
        End If
    End If
    If (Nz(DiscountPercent, 0) > 0) = (Nz(DiscountAmount, 0) > 0) Then
        CouponSetupProblem = "«ﬂ » ‰”»… «·Œ’„ √Ê „»·€Â° Ê«Õœ« „‰Â„«."
    End If
End Function

Public Function ValidatePromotion(ByVal frm As Access.Form) As Boolean
    Dim msg As String
    msg = PromotionProblem(frm!PromoType.Value, frm!ProductID.Value, frm!CategoryID.Value, frm!DiscountPercent.Value, _
                           frm!BuyQty.Value, frm!GetQty.Value, frm!GetPercent.Value, frm!ValidFrom.Value, frm!ValidTo.Value)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Function
    End If
    ValidatePromotion = True
End Function

Public Function ValidateCoupon(ByVal frm As Access.Form) As Boolean
    Dim msg As String
    If Not IsNull(frm!CouponCode.Value) Then frm!CouponCode.Value = Trim$(frm!CouponCode.Value)
    msg = CouponSetupProblem(frm!DiscountPercent.Value, frm!DiscountAmount.Value, frm!ValidFrom.Value, frm!ValidTo.Value)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Function
    End If
    ValidateCoupon = True
End Function

'------------------------------------------------------------------------------
' In-Access test (Immediate window: TestPromotions). Works inside a transaction that is rolled back.
'------------------------------------------------------------------------------
Private Sub CheckPr(ByVal ok As Boolean, ByVal Title As String, ByRef passed As Long, ByRef failed As Long, _
                    ByRef Report As String)
    If ok Then
        passed = passed + 1
        Debug.Print "  OK    " & Title
    Else
        failed = failed + 1
        Debug.Print "  FAIL  " & Title
        Report = Report & "- " & Title & vbCrLf
    End If
End Sub

Private Sub AddTestCartLine(ByVal ProductID As Long, ByVal Qty As Currency, ByVal Price As Currency, _
                            ByVal Discount As Currency)
    CurrentDb.Execute "INSERT INTO tmpPOSLines (ProductID, ProductCode, ProductName, Quantity, UnitPrice, LineDiscount, " & _
                      "LineTotal, Available, UnitID, UnitFactor, ListPrice, PromoDiscount) VALUES (" & ProductID & _
                      ", 'TEST-PR', 'x', " & Str$(Qty) & ", " & Str$(Price) & ", " & Str$(Discount) & ", 0, 0, Null, 1, " & _
                      Str$(Price) & ", 0)", dbFailOnError + dbSeeChanges
End Sub

Public Function TestPromotions() As Boolean
    Dim ws As DAO.Workspace, inTrans As Boolean, pa As Long, pb As Long, cat As Long, promoA As Long
    Dim passed As Long, failed As Long, Report As String, msg As String, saleID As Long, ids() As Long
    Dim disc() As Currency, n As Long, couponID As Long, couponDisc As Currency
    Calendar = vbCalGreg
    EnsureTestUser
    g_SilentMode = True
    Debug.Print "=== TestPromotions  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="
    On Error GoTo EH
    EnsureLocalTables
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    CurrentDb.Execute "DELETE FROM tmpPOSLines", dbFailOnError + dbSeeChanges
    CurrentDb.Execute "UPDATE Promotions SET IsActive = False", dbFailOnError + dbSeeChanges
    CurrentDb.Execute "INSERT INTO Categories (CategoryName, IsActive) VALUES ('TEST  ’‰Ì› «·⁄—Ê÷', True)", _
                      dbFailOnError + dbSeeChanges
    cat = DbValue("SELECT CategoryID FROM Categories WHERE CategoryName = 'TEST  ’‰Ì› «·⁄—Ê÷'")
    CurrentDb.Execute "INSERT INTO Products (ProductCode, ProductName, CategoryID, UnitID, SellingPrice, PurchasePrice, " & _
                      "CurrentQuantity, AverageCost, TrackStock) VALUES ('TEST-PR-A', 'TEST ’‰› «·⁄—÷ √', " & cat & ", " & _
                      Nz(DbValue("SELECT Min(UnitID) FROM Units"), 1) & ", 10, 5, 0, 5, False)", dbFailOnError + dbSeeChanges
    pa = DbValue("SELECT ProductID FROM Products WHERE ProductCode = 'TEST-PR-A'")
    CurrentDb.Execute "INSERT INTO Products (ProductCode, ProductName, CategoryID, UnitID, SellingPrice, PurchasePrice, " & _
                      "CurrentQuantity, AverageCost, TrackStock) VALUES ('TEST-PR-B', 'TEST ’‰› «·⁄—÷ »', " & _
                      Nz(DbValue("SELECT Min(CategoryID) FROM Categories WHERE CategoryID <> " & cat), 1) & ", " & _
                      Nz(DbValue("SELECT Min(UnitID) FROM Units"), 1) & ", 4, 2, 0, 2, False)", dbFailOnError + dbSeeChanges
    pb = DbValue("SELECT ProductID FROM Products WHERE ProductCode = 'TEST-PR-B'")

    ' the checks of the screens
    CheckPr Len(PromotionProblem("PERCENT", Null, Null, 0, 0, 0, 1, Null, Null)) > 0, "‰”»… ’›— „—›Ê÷…", passed, failed, Report
    CheckPr Len(PromotionProblem("PERCENT", pa, cat, 0.1, 0, 0, 1, Null, Null)) > 0, "«·’‰› Ê«· ’‰Ì› „⁄« „—›Ê÷«‰", _
            passed, failed, Report
    CheckPr Len(PromotionProblem("BUY_GET", pa, Null, 0, 2, 0, 1, Null, Null)) > 0, "«‘ —ˆ Ê«Õ’· »·« ﬂ„Ì… ÂœÌ… „—›Ê÷", _
            passed, failed, Report
    CheckPr Len(CouponSetupProblem(0.1, 5, Null, Null)) > 0 And Len(CouponSetupProblem(0, 5, Null, Null)) = 0, _
            "«·ﬂÊ»Ê‰: ‰”»… √Ê „»·€", passed, failed, Report

    ' 10 % on the category, buy 2 get 1 of A, buy A get B free
    CurrentDb.Execute "INSERT INTO Promotions (PromoName, PromoType, CategoryID, DiscountPercent, IsActive) VALUES " & _
                      "('TEST ⁄—÷ «· ’‰Ì›', 'PERCENT', " & cat & ", 0.1, True)", dbFailOnError + dbSeeChanges
    CurrentDb.Execute "INSERT INTO Promotions (PromoName, PromoType, ProductID, BuyQty, GetQty, GetPercent, IsActive) VALUES " & _
                      "('TEST «‘ — 2 Ê«Õ’· ⁄·Ï 1', 'BUY_GET', " & pa & ", 2, 1, 1, True)", dbFailOnError + dbSeeChanges
    promoA = DbValue("SELECT PromotionID FROM Promotions WHERE PromoName = 'TEST «‘ — 2 Ê«Õ’· ⁄·Ï 1'")
    CurrentDb.Execute "INSERT INTO Promotions (PromoName, PromoType, ProductID, BuyQty, GetProductID, GetQty, GetPercent, " & _
                      "IsActive, ValidTo) VALUES ('TEST ÂœÌ… »', 'BUY_GET', " & pa & ", 1, " & pb & ", 1, 1, True, " & _
                      SqlDate(Date) & ")", dbFailOnError + dbSeeChanges
    AddTestCartLine pa, 3, 10, 0
    AddTestCartLine pb, 2, 4, 0
    n = CartPromotions(ids, disc, Date)
    CheckPr n = 2 And ids(0) = promoA And disc(0) = 10, "«‘ —ˆ 2 Ê«Õ’· ⁄·Ï 1: «·À«·À… „Ã«‰« (√ﬂ»— „‰ 10%)", _
            passed, failed, Report
    CheckPr disc(1) = 8, "ÂœÌ… » ·ﬂ· Õ»… „‰ √: Õ» « » „Ã«‰«", passed, failed, Report
    n = CartPromotions(ids, disc, Date + 1)
    CheckPr disc(1) = 0, "«·⁄—÷ «·„‰ ÂÌ ·« Ìıÿ»¯ﬁ", passed, failed, Report
    ApplyCartPromotions
    CheckPr Nz(DbValue("SELECT Sum(PromoDiscount) FROM tmpPOSLines"), 0) = 18, "Œ’„ «·⁄—Ê÷ ›Ì ”·… ‰ﬁÿ… «·»Ì⁄", _
            passed, failed, Report

    ' a coupon of 5 on an invoice of at least 1
    CurrentDb.Execute "INSERT INTO Coupons (CouponCode, DiscountAmount, MinInvoice, MaxUses, IsActive) VALUES " & _
                      "('TESTPR5', 5, 1, 1, True)", dbFailOnError + dbSeeChanges
    CheckPr Len(CouponProblem("TESTPR-NO", 100, Date, couponID, couponDisc)) > 0, "ﬂÊ»Ê‰ €Ì— „ÊÃÊœ", passed, failed, Report
    CheckPr Len(CouponProblem("TESTPR5", 0, Date, couponID, couponDisc)) > 0, "ﬂÊ»Ê‰  Õ  «·Õœ «·√œ‰Ï", passed, failed, Report
    msg = CouponProblem("TESTPR5", 12, Date, couponID, couponDisc)
    CheckPr Len(msg) = 0 And couponDisc = 5 And couponID > 0, "ﬂÊ»Ê‰ »Œ„”… " & msg, passed, failed, Report

    ' the sale: 30 + 8 less the promotions 18 = 20, less the coupon 5 = 15; a user without any discount limit
    CurrentDb.Execute "UPDATE Employees SET MaxDiscountPercent = 0 WHERE EmployeeID = " & CurrentUserID(), _
                      dbFailOnError + dbSeeChanges
    msg = PostSaleFromCart(1, "CASH", 1, 0, Null, "TEST", saleID, CouponCode:="TESTPR5")
    CheckPr Len(msg) = 0 And Nz(DbValue("SELECT TotalAmount FROM SalesInvoices WHERE SalesInvoiceID = " & saleID), 0) = 15, _
            "»Ì⁄ »«·⁄—Ê÷ Ê«·ﬂÊ»Ê‰ Œ«—Ã Õœ «·Œ’„ " & msg, passed, failed, Report
    CheckPr Nz(DbValue("SELECT CouponID FROM SalesInvoices WHERE SalesInvoiceID = " & saleID), 0) = couponID And _
            Nz(DbValue("SELECT PromotionID FROM SalesInvoiceDetails WHERE SalesInvoiceID = " & saleID & _
                       " AND LineNumber = 1"), 0) = promoA, "«·›« Ê—…  Õ›Ÿ «·⁄—÷ Ê«·ﬂÊ»Ê‰", passed, failed, Report
    CheckPr CouponUses(couponID) = 1 And Len(CouponProblem("TESTPR5", 100, Date, couponID, couponDisc)) > 0, _
            "«·ﬂÊ»Ê‰ ·« Ìı” ⁄„· √ﬂÀ— „‰ «·„”„ÊÕ", passed, failed, Report
    ws.Rollback
    inTrans = False
    GoTo Done
EH:
    CheckPr False, "Œÿ√: " & Err.Description, passed, failed, Report
    If inTrans Then ws.Rollback
Done:
    g_SilentMode = False
    Debug.Print "--- ‰ÃÕ: " & passed & " | ›‘·: " & failed
    If failed = 0 Then
        TestMsg "Ã„Ì⁄ «Œ »«—«  «·⁄—Ê÷ Ê«·ﬂÊ»Ê‰«  ‰«ÃÕ… (" & passed & " «Œ »«—«).", vbInformation + MSG_RTL, "TestPromotions"
        TestPromotions = True
    Else
        TestMsg "‰ÃÕ " & passed & " Ê›‘· " & failed & ":" & vbCrLf & vbCrLf & Report, vbExclamation + MSG_RTL, _
                "TestPromotions"
    End If
End Function
