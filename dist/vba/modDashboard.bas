Attribute VB_Name = "modDashboard"
'==============================================================================
' modDashboard  -  Retail Store Management System (Phase 9)
'
' The dashboard of frmMain:
'   4 cards    today / month sales, month net profit, low-stock products
'   12 tiles   coloured shortcuts to the screens (disabled without permission)
'   4 cards    customer debts, supplier dues, stock value, month expenses
'   4 cards    financial indicators: gross margin, stock turnover, collection period,
'              current ratio (modIndicators, from the journal, kept 10 minutes)
'   2 charts   the sales of the last 30 days (DailySalesQuery) and of the last 12 months
'              (MonthlySalesQuery), drawn with rectangles (docs/113); shown with the report
'              centre (as the web dashboard), the heights set again after every window resize
' Figures come from DashboardQuery (own parameters
' DashDay / DashMonth / DashEnd, so the report-centre period is never changed);
' the month profit comes from ProfitQuery with the report period saved and restored.
'
' Without the DASHBOARD_FINANCIAL permission (e.g. a cashier) the amounts are
' hidden; counts stay visible and the invoice list shows the user's own invoices.
' Refresh: on opening, on returning to the main screen (at most every 20 s),
' every 5 minutes (form timer) and with the Refresh button.
'==============================================================================
Option Compare Database
Option Explicit

Private Const HIDDEN_AMOUNT As String = "ïïïï"
Private m_lastRefresh As Date
Private m_dayValues(1 To 30) As Double           ' the sales chart: oldest first
Private m_monthValues(1 To 12) As Double
Private m_chartShown As Boolean
Private Const PROP_DASH_VIEW As String = "DashboardView"   ' front-end property: CHART / TILES

Public Sub DashboardRefresh(ByVal frm As Access.Form, Optional ByVal Force As Boolean = False)
    ' Force (the Refresh button): the financial indicators are recomputed at once.
    Dim rs As DAO.Recordset, financial As Boolean, lowCount As Long
    On Error GoTo EH
    Calendar = vbCalGreg
    SetDashboardParams Date
    financial = HasPermission("DASHBOARD_FINANCIAL")
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM DashboardQuery", dbOpenSnapshot)
    If rs.EOF Then
        rs.Close
        Exit Sub
    End If
    lowCount = Nz(rs!LowStockCount, 0)
    SetTile frm, 1, Money(rs!TodaySales, financial), rs!TodayInvoices & " ›« Ê—… «·ÌÊ„"
    SetTile frm, 2, Money(rs!MonthSales, financial), _
            IIf(financial, "„‰Â« ÷—Ì»… " & Format$(Nz(rs!MonthVAT, 0), "#,##0.00"), rs!MonthInvoices & " ›« Ê—…")
    If financial Then
        SetTile frm, 3, Money(MonthNetProfit(), True), "»⁄œ «·„’—Ê›«  Ê›—Êﬁ«  «·„Œ“Ê‰"
    Else
        SetTile frm, 3, HIDDEN_AMOUNT, "Ì ÿ·» ’·«ÕÌ… «·√—ﬁ«„ «·„«·Ì…"
    End If
    SetTile frm, 4, CStr(lowCount), IIf(lowCount > 0, "«÷€ÿ ·⁄—÷ «· ﬁ—Ì—", "·«  ÊÃœ ‰Ê«ﬁ’")
    frm!lblTileValue4.ForeColor = IIf(lowCount > 0, CLR_DANGER, CLR_SUCCESS)
    SetTile frm, 5, Money(rs!CustomerDebt, financial), rs!DebtorCount & " ⁄„Ì· ⁄·ÌÂ —’Ìœ"
    SetTile frm, 6, Money(rs!SupplierDue, financial), "„” Õﬁ ··„Ê—œÌ‰"
    SetTile frm, 7, Money(rs!StockValue, financial), "»„ Ê”ÿ «· ﬂ·›…"
    SetTile frm, 8, Money(rs!MonthExpenses, financial), "»œÊ‰ «·÷—Ì»…"
    rs.Close
    ShowIndicators frm, financial, Force
    SalesChartRefresh frm, Date
    frm!lblUpdated.Caption = Tr("¬Œ—  ÕœÌÀ: " & Format$(Now, "hh:nn"))
    m_lastRefresh = Now
    RefreshIntegrityStatus frm
    OfficeSyncTick                                    ' modOfficeSync: the office computer runs its tasks (docs/84)
    Exit Sub
EH:
    frm!lblUpdated.Caption = Tr(" ⁄–—  ÕœÌÀ «·„ƒ‘—« : " & Err.Description)
End Sub

Private Sub ShowIndicators(ByVal frm As Access.Form, ByVal financial As Boolean, ByVal Force As Boolean)
    ' Cards 9-12: the financial indicators (modIndicators), hidden without the financial figures.
    Dim ind As Variant, i As Integer
    If Not financial Then
        For i = 9 To 12
            SetTile frm, i, HIDDEN_AMOUNT, "Ì ÿ·» ’·«ÕÌ… «·√—ﬁ«„ «·„«·Ì…"
        Next
        Exit Sub
    End If
    On Error GoTo Failed
    ind = FinancialIndicators(Date, Force)
    SetTile frm, 9, CStr(ind(0)(0)), CStr(ind(0)(1))
    SetTile frm, 10, CStr(ind(1)(0)), CStr(ind(1)(1))
    SetTile frm, 11, CStr(ind(2)(0)), CStr(ind(2)(1))
    SetTile frm, 12, CStr(ind(3)(0)), CStr(ind(3)(1))
    For i = 0 To 3
        frm.Controls("lblTileValue" & (i + 9)).ForeColor = ind(i)(2)
    Next
    Exit Sub
Failed:
    For i = 9 To 12
        SetTile frm, i, "-", " ⁄–— «·Õ”«»: " & Err.Description
    Next
End Sub

Public Sub DashboardActivate(ByVal frm As Access.Form)
    ' Returning from another screen (a sale, a purchase...) shows fresh figures.
    If DateDiff("s", m_lastRefresh, Now) >= 20 Then DashboardRefresh frm
End Sub

Public Sub DashboardTileClick(ByVal TileKey As String)
    ' Each tile opens the report behind its figure.
    Dim firstDay As Date, where As String
    Calendar = vbCalGreg
    firstDay = DateSerial(Year(Date), Month(Date), 1)
    If TileKey <> "LOW" And Not HasPermission("REPORTS") Then
        ShowWarning "·«  „·ﬂ ’·«ÕÌ… «· ﬁ«—Ì—."
        Exit Sub
    End If
    Select Case TileKey
        Case "TODAY", "MONTH"
            If TileKey = "TODAY" Then firstDay = Date
            where = "[SaleDate] >= " & SqlDate(firstDay) & " AND [SaleDate] < " & SqlDate(Date + 1)
            OpenReportOrQuery "rptDailySales", "DailySalesQuery", where, PeriodText(firstDay, Date)
        Case "PROFIT", "EXPENSES"
            If Not HasPermission("REPORTS_PROFIT") And TileKey = "PROFIT" Then
                ShowWarning "·«  „·ﬂ ’·«ÕÌ…  ﬁ«—Ì— «·√—»«Õ."
                Exit Sub
            End If
            SetPeriod firstDay, Date
            If TileKey = "PROFIT" Then
                OpenReportOrQuery "rptProfit", "ProfitQuery", "", PeriodText(firstDay, Date)
            Else
                OpenReportOrQuery "rptExpenses", "ExpensesQuery", "", PeriodText(firstDay, Date)
            End If
        Case "LOW":   OpenReportOrQuery "rptLowStock", "LowStockQuery", ""
        Case "DEBT":  OpenReportOrQuery "rptCustomerBalances", "CustomerBalanceQuery", "[Balance] > 0"
        Case "DUE":   OpenReportOrQuery "rptSupplierBalances", "SupplierBalanceQuery", "[Balance] > 0"
        Case "STOCK": OpenReportOrQuery "rptStockBalance", "StockBalanceQuery", "[IsActive] <> 0"
        Case "MARGIN", "LIQUIDITY": OpenScreen "frmFinancials", 0        ' income statement / balance sheet
        Case "TURNOVER": OpenReportOrQuery "rptStockBalance", "StockBalanceQuery", "[IsActive] <> 0"
        Case "COLLECTION": OpenScreen "frmAging", 0, "C"
        Case "DAYS"                                                       ' the sales chart: the last 30 days
            firstDay = Date - 29
            where = "[SaleDate] >= " & SqlDate(firstDay) & " AND [SaleDate] < " & SqlDate(Date + 1)
            OpenReportOrQuery "rptDailySales", "DailySalesQuery", where, PeriodText(firstDay, Date)
        Case "MONTHS"                                                     ' the last 12 months
            firstDay = DateAdd("m", -11, DateSerial(Year(Date), Month(Date), 1))
            where = "[SalesYear] * 100 + [SalesMonth] >= " & (Year(firstDay) * 100 + Month(firstDay))
            OpenReportOrQuery "rptMonthlySales", "MonthlySalesQuery", where, PeriodText(firstDay, Date)
    End Select
End Sub

Public Function LowStockAlert() As Boolean
    ' Once per session, after the application opens: offers the low-stock report.
    Dim n As Long
    On Error Resume Next
    If TempVars("LowStockAlertShown") = True Then Exit Function
    TempVars.Add "LowStockAlertShown", True
    n = Nz(DCount("*", "LowStockQuery"), 0)
    On Error GoTo 0
    If n = 0 Then Exit Function
    LowStockAlert = True
    If AskYesNo(" ‰»ÌÂ «·„Œ“Ê‰: ÌÊÃœ " & n & " „‰ Ã Ê’·  ﬂ„Ì Â ≈·Ï Õœ ≈⁄«œ… «·ÿ·» √Ê √ﬁ·." & vbCrLf & _
                "Â·  —Ìœ ⁄—÷  ﬁ—Ì— «·„‰ Ã«  „‰Œ›÷… «·„Œ“Ê‰ø") Then
        OpenReportOrQuery "rptLowStock", "LowStockQuery", ""
    End If
End Function

'------------------------------------------------------------------------------
' Helpers
'------------------------------------------------------------------------------
Public Sub SetDashboardParams(ByVal Today As Date)
    SetQueryParams "DashDay", DateValue(Today), "DashMonth", DateSerial(Year(Today), Month(Today), 1), _
                   "DashEnd", DateValue(Today) + 1
End Sub

Private Function MonthNetProfit() As Currency
    ' ProfitQuery reads the report period: use this month, then put the user's period back.
    Dim savedStart As Variant, savedEnd As Variant
    savedStart = TempVars("PeriodStart")
    savedEnd = TempVars("PeriodEnd")
    SetPeriod DateSerial(Year(Date), Month(Date), 1), Date
    MonthNetProfit = Nz(DbValue("SELECT NetProfit FROM ProfitQuery"), 0)
    If IsNull(savedStart) Then
        RemoveQueryParams Array("PeriodStart", "PeriodEnd")
    Else
        SetQueryParams "PeriodStart", savedStart, "PeriodEnd", savedEnd
    End If
End Function

Private Sub SetTile(ByVal frm As Access.Form, ByVal Index As Integer, ByVal ValueText As String, _
                    ByVal SubText As String)
    frm.Controls("lblTileValue" & Index).Caption = Tr(ValueText)
    frm.Controls("lblTileSub" & Index).Caption = Tr(IIf(Len(SubText) = 0, " ", SubText))
End Sub

Private Function Money(ByVal Value As Variant, ByVal Visible As Boolean) As String
    If Visible Then Money = Format$(Nz(Value, 0), "#,##0.00") Else Money = HIDDEN_AMOUNT
End Function

'------------------------------------------------------------------------------
' The sales chart (docs/113): two panels of bars under the cards, the same figures as the
' chart of the web dashboard (DAILY_SALES / MONTHLY_SALES, net sales VAT included).
'------------------------------------------------------------------------------
Public Sub SalesChartRefresh(ByVal frm As Access.Form, ByVal Today As Date)
    ' Reads the figures of the last 30 days and 12 months, writes the titles and draws the bars.
    Dim rs As DAO.Recordset, firstDay As Date, firstMonth As Date, i As Long, k As Long
    Dim dayTotal As Double, monthTotal As Double, sql As String
    On Error GoTo Failed
    Calendar = vbCalGreg
    m_chartShown = ApplyDashboardView(frm)
    If Not m_chartShown Then Exit Sub
    firstDay = DateValue(Today) - 29
    firstMonth = DateAdd("m", -11, DateSerial(Year(Today), Month(Today), 1))
    For i = 1 To 30
        m_dayValues(i) = 0
    Next
    For i = 1 To 12
        m_monthValues(i) = 0
    Next
    sql = "SELECT SaleDate, NetSalesTotal FROM DailySalesQuery WHERE SaleDate >= " & SqlDate(firstDay) & _
          " AND SaleDate < " & SqlDate(DateValue(Today) + 1)
    Set rs = CurrentDb.OpenRecordset(sql, dbOpenSnapshot)
    Do While Not rs.EOF
        k = SalesChartDayIndex(rs!SaleDate, firstDay)
        If k >= 1 And k <= 30 Then m_dayValues(k) = m_dayValues(k) + CDbl(Nz(rs!NetSalesTotal, 0))
        rs.MoveNext
    Loop
    rs.Close
    sql = "SELECT SalesYear, SalesMonth, NetSalesTotal FROM MonthlySalesQuery WHERE SalesYear * 100 + SalesMonth >= " & _
          (Year(firstMonth) * 100 + Month(firstMonth))
    Set rs = CurrentDb.OpenRecordset(sql, dbOpenSnapshot)
    Do While Not rs.EOF
        k = SalesChartMonthIndex(rs!SalesYear, rs!SalesMonth, firstMonth)
        If k >= 1 And k <= 12 Then m_monthValues(k) = m_monthValues(k) + CDbl(Nz(rs!NetSalesTotal, 0))
        rs.MoveNext
    Loop
    rs.Close
    For i = 1 To 30
        dayTotal = dayTotal + m_dayValues(i)
    Next
    For i = 1 To 12
        monthTotal = monthTotal + m_monthValues(i)
    Next
    frm!lblChartDayTotal.Caption = Tr("«·≈Ã„«·Ì " & Format$(dayTotal, "#,##0") & "   √⁄·Ï ÌÊ„ " & _
                                      Format$(SalesChartMax(m_dayValues), "#,##0"))
    frm!lblChartMonthTotal.Caption = Tr("«·≈Ã„«·Ì " & Format$(monthTotal, "#,##0") & "   √⁄·Ï ‘Â— " & _
                                        Format$(SalesChartMax(m_monthValues), "#,##0"))
    frm!lblChartDayFirst.Caption = GDate(firstDay)
    frm!lblChartDayLast.Caption = GDate(DateValue(Today))
    frm!lblChartMonthFirst.Caption = Format$(Year(firstMonth), "0000") & "/" & Format$(Month(firstMonth), "00")
    frm!lblChartMonthLast.Caption = Format$(Year(Today), "0000") & "/" & Format$(Month(Today), "00")
    SalesChartLayout frm
    Exit Sub
Failed:
    frm!lblChartDayTotal.Caption = Tr(" ⁄–— —”„ «·„»Ì⁄« : " & Err.Description)
End Sub

Public Sub SalesChartLayout(ByVal frm As Access.Form)
    ' The heights of the bars from the figures kept, on the panels where the window put them
    ' (Form_Resize calls it after FitControls, which gives every bar its design height back).
    On Error Resume Next                         ' resizing must never interrupt the user
    If Not m_chartShown Then Exit Sub
    DrawChartBars frm, "Day", m_dayValues
    DrawChartBars frm, "Month", m_monthValues
End Sub

Private Sub DrawChartBars(ByVal frm As Access.Form, ByVal PanelKey As String, ByRef Values() As Double)
    Dim i As Long, room As Long, baseline As Long, barH As Long, maxValue As Double, bar As Access.Control
    baseline = frm.Controls("boxChart" & PanelKey & "Axis").Top
    room = baseline - (frm.Controls("lblChart" & PanelKey & "Total").Top + frm.Controls("lblChart" & PanelKey & "Total").Height) - 60
    maxValue = SalesChartMax(Values)
    For i = LBound(Values) To UBound(Values)
        Set bar = frm.Controls("box" & PanelKey & "Bar" & i)
        barH = SalesChartBarHeight(Values(i), maxValue, room)
        If barH = 0 Then
            bar.Visible = False
        Else
            bar.Height = barH
            bar.Top = baseline - barH
            bar.Visible = True
        End If
    Next
End Sub

Public Sub DashboardToggleView(ByVal frm As Access.Form)
    ' The button of the header: the sales chart or the screen tiles in the same place, kept on this computer.
    Dim prp As DAO.Property, view As String
    Calendar = vbCalGreg
    If DashboardView() = "TILES" Then view = "CHART" Else view = "TILES"
    On Error Resume Next
    Set prp = CurrentDb.Properties(PROP_DASH_VIEW)
    On Error GoTo 0
    If prp Is Nothing Then
        CurrentDb.Properties.Append CurrentDb.CreateProperty(PROP_DASH_VIEW, dbText, view)
    Else
        prp.Value = view
    End If
    SalesChartRefresh frm, Date
End Sub

Public Function DashboardView() As String
    ' CHART (the default) or TILES: what the dashboard shows under the four cards.
    On Error Resume Next
    DashboardView = "CHART"
    DashboardView = CStr(CurrentDb.Properties(PROP_DASH_VIEW).Value)
    If DashboardView <> "TILES" Then DashboardView = "CHART"
End Function

Private Function ApplyDashboardView(ByVal frm As Access.Form) As Boolean
    ' Shows the chart (with the report centre, as the web dashboard) or the screen tiles; True = the chart.
    Dim ctl As Access.Control, allowed As Boolean, showChart As Boolean, nm As String
    allowed = CanOpenScreen("frmReportCenter", True)
    showChart = allowed And DashboardView() = "CHART"
    On Error Resume Next                         ' a hidden control may not keep the focus
    frm!btnRefresh.SetFocus
    For Each ctl In frm.Controls
        nm = ctl.Name
        If nm Like "boxChart*" Or nm Like "lblChart*" Then
            ctl.Visible = showChart
        ElseIf nm Like "boxDayBar*" Or nm Like "boxMonthBar*" Then
            If Not showChart Then ctl.Visible = False      ' SalesChartLayout shows the bars that have a figure
        ElseIf nm Like "boxNav*" Or nm Like "icoTile*" Or nm Like "btnTile*" Then
            ctl.Visible = Not showChart
        ElseIf nm Like "lblTile*" And Not (nm Like "lblTileTitle*" Or nm Like "lblTileValue*" Or nm Like "lblTileSub*") Then
            ctl.Visible = Not showChart
        End If
    Next
    frm!btnSalesChart.Visible = allowed
    If showChart Then
        frm!btnSalesChart.Caption = Tr("«·‘«‘« ")
    Else
        frm!btnSalesChart.Caption = Tr("—”„ «·„»Ì⁄« ")
    End If
    ApplyDashboardView = showChart
End Function

Public Function SalesChartDayIndex(ByVal SaleDate As Variant, ByVal FirstDay As Date) As Long
    ' The bar of a day: 1 = the first of the 30 days, 0 when it is not a date.
    If IsDate(SaleDate) Then SalesChartDayIndex = DateDiff("d", FirstDay, DateValue(SaleDate)) + 1
End Function

Public Function SalesChartMonthIndex(ByVal SalesYear As Long, ByVal SalesMonth As Long, ByVal FirstMonth As Date) As Long
    ' The bar of a month: 1 = the first of the 12 months.
    SalesChartMonthIndex = (SalesYear - Year(FirstMonth)) * 12 + (SalesMonth - Month(FirstMonth)) + 1
End Function

Public Function SalesChartMax(ByRef Values() As Double) As Double
    ' The highest figure of the chart (0 when no figure is positive): the full height of a bar.
    Dim i As Long
    For i = LBound(Values) To UBound(Values)
        If Values(i) > SalesChartMax Then SalesChartMax = Values(i)
    Next
End Function

Public Function SalesChartBarHeight(ByVal Value As Double, ByVal MaxValue As Double, ByVal Room As Long) As Long
    ' The height of a bar in twips: in proportion to the highest figure, at least 30 twips when the
    ' figure is positive; 0 (no bar) for a day or month with no sale or with more returns than sales.
    Dim h As Long
    If Value <= 0 Or MaxValue <= 0 Or Room <= 0 Then Exit Function
    h = CLng(Room * (Value / MaxValue))
    If h < 30 Then h = 30
    If h > Room Then h = Room
    SalesChartBarHeight = h
End Function

'------------------------------------------------------------------------------
' In-Access test (Immediate window: TestDashboard). Reads only; changes nothing.
'------------------------------------------------------------------------------
Public Function TestDashboard() As Boolean
    Dim frm As Access.Form, opened As Boolean, i As Integer, passed As Long, failed As Long
    Dim report As String, cap As String, ok As Boolean, savedStart As Variant, savedEnd As Variant
    On Error GoTo EH
    Calendar = vbCalGreg
    EnsureTestUser
    g_SilentMode = True
    savedStart = TempVars("PeriodStart")
    savedEnd = TempVars("PeriodEnd")
    SetPeriod DateSerial(2020, 1, 1), DateSerial(2020, 1, 31)
    If IsFormOpen("frmMain") Then
        Set frm = Forms("frmMain")
        DashboardRefresh frm
    Else
        DoCmd.OpenForm "frmMain", acNormal, , , , acHidden
        opened = True
        Set frm = Forms("frmMain")
    End If
    For i = 1 To 8
        cap = Replace(frm.Controls("lblTileValue" & i).Caption, ",", "")
        ok = IsNumeric(cap) Or cap = HIDDEN_AMOUNT
        CheckResult ok, "«·»ÿ«ﬁ… " & i & "  ⁄—÷ —ﬁ„« (" & cap & ")", passed, failed, report
    Next
    CheckResult CLng(frm!lblTileValue4.Caption) = DCount("*", "LowStockQuery"), _
                "⁄œœ «·„‰ Ã«  „‰Œ›÷… «·„Œ“Ê‰ =  ﬁ—Ì— «·‰Ê«ﬁ’", passed, failed, report
    CheckResult Left$(frm!lblUpdated.Caption, 9) = "¬Œ—  ÕœÌÀ", "Êﬁ  ¬Œ—  ÕœÌÀ", passed, failed, report
    CheckResult DbValue("SELECT TodayInvoices FROM DashboardQuery") = _
                DCount("*", "SalesInvoices", "InvoiceDate >= " & SqlDate(Date)), _
                "⁄œœ ›Ê« Ì— «·ÌÊ„", passed, failed, report
    CheckResult TempVars("PeriodStart") = DateSerial(2020, 1, 1) And TempVars("PeriodEnd") = DateSerial(2020, 2, 1), _
                "·ÊÕ… «· Õﬂ„ ·«  €Ì¯— › —… „—ﬂ“ «· ﬁ«—Ì—", passed, failed, report
    CheckResult frm!btnTileSales.Transparent And frm!btnTileSales.Tag = "frmPOS", _
                "„—»⁄«  «·‘«‘«  «·„·Ê‰…  ⁄„· ﬂ√“—«—", passed, failed, report
    CheckResult frm!boxChartDay.Visible = (CanOpenScreen("frmReportCenter", True) And DashboardView() = "CHART") _
                And frm!btnTileSales.Visible <> frm!boxChartDay.Visible, _
                "—”„ «·„»Ì⁄«  √Ê „—»⁄«  «·‘«‘«  ›Ì „ﬂ«‰Â«", passed, failed, report
    If frm!boxChartDay.Visible Then
        CheckResult frm!lblChartDayLast.Caption = GDate(Date), "—”„ «·„»Ì⁄« : ¬Œ— ÌÊ„ ÂÊ «·ÌÊ„", passed, failed, report
    End If
    CheckResult SalesChartDayIndex(Date, Date - 29) = 30 And SalesChartDayIndex(Date - 29, Date - 29) = 1 _
                And SalesChartMonthIndex(2026, 1, DateSerial(2025, 2, 1)) = 12, "—”„ «·„»Ì⁄« :  — Ì» «·√Ì«„ Ê«·‘ÂÊ—", _
                passed, failed, report
    CheckResult SalesChartBarHeight(50, 100, 1000) = 500 And SalesChartBarHeight(-5, 100, 1000) = 0 _
                And SalesChartBarHeight(0.01, 100, 1000) = 30, "—”„ «·„»Ì⁄« : «— ›«⁄ «·⁄„Êœ", passed, failed, report
    If opened Then DoCmd.Close acForm, "frmMain", acSaveNo
    GoSub Restore
    g_SilentMode = False
    If failed = 0 Then
        TestMsg "Ã„Ì⁄ «Œ »«—«  ·ÊÕ… «· Õﬂ„ ‰«ÃÕ… (" & passed & " «Œ »«—«).", vbInformation + MSG_RTL, "TestDashboard"
        TestDashboard = True
    Else
        TestMsg "‰ÃÕ " & passed & " Ê›‘· " & failed & ":" & vbCrLf & report, vbExclamation + MSG_RTL, "TestDashboard"
    End If
    Exit Function
Restore:
    If IsNull(savedStart) Then
        RemoveQueryParams Array("PeriodStart", "PeriodEnd")
    Else
        SetQueryParams "PeriodStart", savedStart, "PeriodEnd", savedEnd
    End If
    Return
EH:
    g_SilentMode = False
    TestMsg "Œÿ√ " & Err.Number & ": " & Err.Description, vbCritical + MSG_RTL, "TestDashboard"
End Function

Private Sub CheckResult(ByVal Passed As Boolean, ByVal Label As String, ByRef PassedCount As Long, _
                        ByRef FailedCount As Long, ByRef Report As String)
    If Passed Then
        PassedCount = PassedCount + 1
        Debug.Print "[OK] " & Label
    Else
        FailedCount = FailedCount + 1
        Report = Report & "- " & Label & vbCrLf
        Debug.Print "[X] " & Label
    End If
End Sub
