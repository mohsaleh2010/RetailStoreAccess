Attribute VB_Name = "modMessages"
'==============================================================================
' modMessages  -  Retail Store Management System
'
' Messages to customers by SMS or WhatsApp (docs/127, module 16 of docs/69). The same rules live in Python
' (tools/message_reference.py) and C# (RetailStore.Data/Services/MessageService.cs).
'   A message - a sales invoice (INVOICE), a reminder of the balance (REMINDER), an order ready (ORDER_READY) or a free text
'   (CUSTOM) - is added to Messages waiting to be sent (PENDING) with its final text (the template of its kind in
'   MessageTemplates with {CUSTOMER} {STORE} {NUMBER} {DATE} {AMOUNT} {BALANCE} {CURRENCY}) and the international number of
'   the customer's mobile (MsgPhone). It is then sent: SMS through the gateway of the settings (MsgSmsUrl / MsgSmsBody /
'   MsgSmsToken / MsgSmsSender), WhatsApp through its gateway (MsgWaMode API) or by the chat link wa.me opened by the user
'   (MsgWaMode LINK, the message counted sent when the chat opens). A gateway answering 2xx = SENT, else FAILED with the
'   error, sent again later; PENDING or FAILED can be cancelled. The keys are secret (modAudit.IsSecretField).
'   The checks (MessageQueueProblem, in order): MESSAGES, the kind, the channel, the document (an invoice; an order from its
'   approval until fully delivered) or the customer, a balance for a reminder, the free text, the mobile, the same message
'   already waiting. No journal source.
' Screens frmMessages (accounting hub; OpenArgs "KIND|ID" from the invoice view and the customer orders: OpenMessages) and
' frmMessageSettings (the gateways and the templates, saved with SETTINGS); report MESSAGES.
'==============================================================================
Option Compare Database
Option Explicit

Private Const MSG_KINDS As String = ";INVOICE;REMINDER;ORDER_READY;CUSTOM;"
Private Const MSG_TEMPLATE_KINDS As String = ";INVOICE;REMINDER;ORDER_READY;"
Private Const MSG_CHANNELS As String = ";SMS;WHATSAPP;"
Private Const MSG_READY_STATUSES As String = ";APPROVED;PREPARING;PARTIAL;"
Private Const MSG_MAX_CUSTOM As Long = 500
Private Const MSG_MAX_TEMPLATE As Long = 255

'------------------------------------------------------------------------------
' The kinds, channels and statuses
'------------------------------------------------------------------------------
Public Function MsgKindOk(ByVal Kind As Variant) As Boolean
    If IsNull(Kind) Then Exit Function
    MsgKindOk = (Len(CStr(Kind)) > 0 And InStr(MSG_KINDS, ";" & CStr(Kind) & ";") > 0)
End Function

Public Function MsgChannelOk(ByVal Channel As Variant) As Boolean
    If IsNull(Channel) Then Exit Function
    MsgChannelOk = (Len(CStr(Channel)) > 0 And InStr(MSG_CHANNELS, ";" & CStr(Channel) & ";") > 0)
End Function

Public Function MsgIsDocKind(ByVal Kind As String) As Boolean
    MsgIsDocKind = (Kind = "INVOICE" Or Kind = "ORDER_READY")
End Function

Public Function MsgCountryCode() As String
    If AppCountry() = "EG" Then
        MsgCountryCode = "20"
    Else
        MsgCountryCode = "966"
    End If
End Function

'------------------------------------------------------------------------------
' The phone and the text
'------------------------------------------------------------------------------
Public Function MsgPhone(ByVal Raw As Variant, ByVal CountryCode As String) As String
    ' The international number of a mobile: digits only (Arabic-Indic digits read); + or 00 = international, else the
    ' country code instead of a leading 0; 9 to 15 digits, else "".
    Dim s As String, digits As String, i As Long, code As Long
    s = Trim$(Nz(Raw, ""))
    For i = 1 To Len(s)
        code = AscW(Mid$(s, i, 1))
        If code >= 48 And code <= 57 Then
            digits = digits & ChrW(code)
        ElseIf code >= &H660 And code <= &H669 Then
            digits = digits & ChrW(code - &H660 + 48)
        ElseIf code >= &H6F0 And code <= &H6F9 Then
            digits = digits & ChrW(code - &H6F0 + 48)
        End If
    Next
    If Left$(s, 1) = "+" Then
        ' already international
    ElseIf Left$(digits, 2) = "00" Then
        digits = Mid$(digits, 3)
    ElseIf Left$(digits, Len(CountryCode)) = CountryCode Then
        ' already with the country code
    ElseIf Left$(digits, 1) = "0" Then
        digits = CountryCode & Mid$(digits, 2)
    ElseIf Len(digits) > 0 Then
        digits = CountryCode & digits
    End If
    If Len(digits) < 9 Or Len(digits) > 15 Then Exit Function
    MsgPhone = digits
End Function

Public Function MsgCustomerPhone(ByVal CustomerID As Long) As String
    ' The mobile of the customer, else his phone.
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset("SELECT Mobile, Phone FROM Customers WHERE CustomerID = " & CustomerID, dbOpenSnapshot, dbSeeChanges)
    If Not rs.EOF Then
        MsgCustomerPhone = MsgPhone(rs!Mobile, MsgCountryCode())
        If Len(MsgCustomerPhone) = 0 Then MsgCustomerPhone = MsgPhone(rs!Phone, MsgCountryCode())
    End If
    rs.Close
End Function

Public Function MsgCurrencyWord() As String
    ' The currency after an amount in a message, in the language of the templates.
    Select Case BaseCurrency()
        Case "EGP": MsgCurrencyWord = "Ã‰ÌÂ"
        Case "SAR": MsgCurrencyWord = "—Ì«·"
        Case Else: MsgCurrencyWord = BaseCurrency()
    End Select
End Function

Public Function MsgDateText(ByVal d As Date) As String
    ' yyyy/mm/dd with the Gregorian calendar and "/" whatever the Windows locale.
    MsgDateText = Format$(Year(d), "0000") & "/" & Format$(Month(d), "00") & "/" & Format$(Day(d), "00")
End Function

Public Function MsgRender(ByVal Template As String, ByVal CustomerName As String, ByVal Store As String, ByVal DocNumber As String, _
                          ByVal DateText As String, ByVal AmountText As String, ByVal BalanceValue As String, _
                          ByVal CurrencyText As String) As String
    Dim s As String
    s = Template
    s = Replace(s, "{CUSTOMER}", CustomerName)
    s = Replace(s, "{STORE}", Store)
    s = Replace(s, "{NUMBER}", DocNumber)
    s = Replace(s, "{DATE}", DateText)
    s = Replace(s, "{AMOUNT}", AmountText)
    s = Replace(s, "{BALANCE}", BalanceValue)
    s = Replace(s, "{CURRENCY}", CurrencyText)
    MsgRender = Trim$(s)
End Function

Public Function MsgDocCustomer(ByVal Kind As String, ByVal DocID As Long) As Variant
    ' The customer of an invoice or an order; Null when the document is not there.
    MsgDocCustomer = Null
    If Kind = "INVOICE" Then
        MsgDocCustomer = DbValue("SELECT CustomerID FROM SalesInvoices WHERE SalesInvoiceID = " & DocID)
    ElseIf Kind = "ORDER_READY" Then
        MsgDocCustomer = DbValue("SELECT CustomerID FROM SalesOrders WHERE SalesOrderID = " & DocID)
    End If
End Function

Public Function MessageTextFor(ByVal Kind As String, ByVal DocID As Long, ByVal CustomerID As Long, ByVal FreeText As Variant) As String
    ' The final text of a message, from the template of its kind.
    Dim rs As DAO.Recordset, tpl As String, num As String, dt As String, amt As String, bal As Currency, nm As String
    nm = Nz(DbValue(Tr("SELECT c.CustomerName FROM [@Customers] AS c WHERE c.CustomerID = ") & CustomerID), "")
    bal = Nz(DbValue("SELECT CurrentBalance FROM Customers WHERE CustomerID = " & CustomerID), 0)
    If Kind = "CUSTOM" Then
        tpl = Trim$(Nz(FreeText, ""))
    Else
        tpl = Nz(DbValue("SELECT TemplateText FROM MessageTemplates WHERE MessageKind = " & SqlText(Kind)), "")
    End If
    If Kind = "INVOICE" Then
        Set rs = CurrentDb.OpenRecordset("SELECT InvoiceNumber, InvoiceDate, TotalAmount FROM SalesInvoices WHERE SalesInvoiceID = " & DocID, _
                                         dbOpenSnapshot, dbSeeChanges)
        If Not rs.EOF Then
            num = Nz(rs!InvoiceNumber, "")
            dt = MsgDateText(rs!InvoiceDate)
            amt = ZatcaAmount(Nz(rs!TotalAmount, 0))
        End If
        rs.Close
    ElseIf Kind = "ORDER_READY" Then
        Set rs = CurrentDb.OpenRecordset("SELECT OrderNumber, OrderDate FROM SalesOrders WHERE SalesOrderID = " & DocID, _
                                         dbOpenSnapshot, dbSeeChanges)
        If Not rs.EOF Then
            num = Nz(rs!OrderNumber, "")
            dt = MsgDateText(rs!OrderDate)
        End If
        rs.Close
    End If
    MessageTextFor = MsgRender(tpl, nm, Nz(SettingValue("StoreName"), ""), num, dt, amt, ZatcaAmount(bal), MsgCurrencyWord())
End Function

'------------------------------------------------------------------------------
' The checks
'------------------------------------------------------------------------------
Public Function MessageQueueProblem(ByVal Kind As Variant, ByVal Channel As Variant, ByVal DocID As Long, ByVal CustomerID As Long, _
                                    ByVal FreeText As Variant) As String
    ' For an invoice or an order the customer is the document's (CustomerID is ignored).
    Dim cust As Variant, st As String, n As Long
    If Not HasPermission("MESSAGES") Then
        MessageQueueProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ… «·—”«∆·."
        Exit Function
    End If
    If Not MsgKindOk(Kind) Then
        MessageQueueProblem = "«Œ — ‰Ê⁄ «·—”«·…."
        Exit Function
    End If
    If Not MsgChannelOk(Channel) Then
        MessageQueueProblem = "«Œ — ﬁ‰«… «·≈—”«·: —”«·… ‰’Ì… √Ê Ê« ”«»."
        Exit Function
    End If
    If MsgIsDocKind(CStr(Kind)) Then
        If DocID <= 0 Then
            MessageQueueProblem = "«Œ — «·„” ‰œ."
            Exit Function
        End If
        cust = MsgDocCustomer(CStr(Kind), DocID)
        If IsNull(cust) Then
            MessageQueueProblem = "«·„” ‰œ €Ì— „ÊÃÊœ."
            Exit Function
        End If
        If Kind = "ORDER_READY" Then
            st = Nz(DbValue("SELECT Status FROM SalesOrders WHERE SalesOrderID = " & DocID), "")
            If InStr(MSG_READY_STATUSES, ";" & st & ";") = 0 Then
                MessageQueueProblem = "«·ÿ·»Ì… ·Ì”  Ã«Â“…: Ìı—”· «·≈‘⁄«— »⁄œ «⁄ „«œÂ« Êﬁ»·  ”·Ì„Â« ﬂ«„·…."
                Exit Function
            End If
        End If
        CustomerID = CLng(cust)
    Else
        If CustomerID <= 0 Then
            MessageQueueProblem = "«Œ — «·⁄„Ì·."
            Exit Function
        End If
        If Nz(DbValue("SELECT COUNT(*) FROM Customers WHERE CustomerID = " & CustomerID), 0) = 0 Then
            MessageQueueProblem = "«·⁄„Ì· €Ì— „ÊÃÊœ."
            Exit Function
        End If
    End If
    If Kind = "REMINDER" Then
        If Nz(DbValue("SELECT CurrentBalance FROM Customers WHERE CustomerID = " & CustomerID), 0) <= 0 Then
            MessageQueueProblem = "·« ÌÊÃœ —’Ìœ „” Õﬁ ⁄·Ï «·⁄„Ì·."
            Exit Function
        End If
    End If
    If Kind = "CUSTOM" Then
        If Len(Trim$(Nz(FreeText, ""))) = 0 Then
            MessageQueueProblem = "«ﬂ » ‰’ «·—”«·…."
            Exit Function
        End If
        If Len(Trim$(Nz(FreeText, ""))) > MSG_MAX_CUSTOM Then
            MessageQueueProblem = "‰’ «·—”«·… √ÿÊ· „‰ 500 Õ—›."
            Exit Function
        End If
    End If
    If Len(MsgCustomerPhone(CustomerID)) = 0 Then
        MessageQueueProblem = "—ﬁ„ ÃÊ«· «·⁄„Ì· €Ì— ’ÕÌÕ √Ê ›«—€."
        Exit Function
    End If
    If Kind <> "CUSTOM" Then
        n = Nz(DbValue("SELECT COUNT(*) FROM Messages WHERE Status = 'PENDING' AND MessageKind = " & SqlText(Kind) & _
                       " AND Channel = " & SqlText(Channel) & " AND CustomerID = " & CustomerID & " AND Nz(DocID, 0) = " & DocID), 0)
        If n > 0 Then MessageQueueProblem = " ÊÃœ —”«·… „À·Â« ··⁄„Ì· ‰›”Â »«‰ Ÿ«— «·≈—”«·."
    End If
End Function

Public Function MessageSendProblem(ByVal MessageID As Long) As String
    Dim rs As DAO.Recordset, st As String, ch As String
    If Not HasPermission("MESSAGES") Then
        MessageSendProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ… «·—”«∆·."
        Exit Function
    End If
    Set rs = CurrentDb.OpenRecordset("SELECT Status, Channel FROM Messages WHERE MessageID = " & MessageID, dbOpenSnapshot, dbSeeChanges)
    If rs.EOF Then
        rs.Close
        MessageSendProblem = "«·—”«·… €Ì— „ÊÃÊœ…."
        Exit Function
    End If
    st = rs!Status
    ch = rs!Channel
    rs.Close
    If st <> "PENDING" And st <> "FAILED" Then
        MessageSendProblem = "√ı—”·  Â–Â «·—”«·… √Ê √ı·€Ì ."
    ElseIf ch = "SMS" And Len(Trim$(Nz(SettingValue("MsgSmsUrl"), ""))) = 0 Then
        MessageSendProblem = "·„  ı÷»ÿ »Ê«»… «·—”«∆· «·‰’Ì…: „‰ ≈⁄œ«œ«  «·—”«∆·."
    ElseIf ch = "WHATSAPP" And Nz(SettingValue("MsgWaMode"), "LINK") = "API" And Len(Trim$(Nz(SettingValue("MsgWaUrl"), ""))) = 0 Then
        MessageSendProblem = "·„  ı÷»ÿ »Ê«»… Ê« ”«»: „‰ ≈⁄œ«œ«  «·—”«∆·."
    End If
End Function

Public Function MessageCancelProblem(ByVal MessageID As Long) As String
    Dim st As Variant
    If Not HasPermission("MESSAGES") Then
        MessageCancelProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ… «·—”«∆·."
        Exit Function
    End If
    st = DbValue("SELECT Status FROM Messages WHERE MessageID = " & MessageID)
    If IsNull(st) Then
        MessageCancelProblem = "«·—”«·… €Ì— „ÊÃÊœ…."
    ElseIf st <> "PENDING" And st <> "FAILED" Then
        MessageCancelProblem = " ı·€Ï «·—”«·… ﬁ»· ≈—”«·Â« ›ﬁÿ."
    End If
End Function

Public Function MessageSettingsProblem(ByVal WaMode As Variant, ByVal SmsUrl As Variant, ByVal WaUrl As Variant) As String
    If Not HasPermission("SETTINGS") Then
        MessageSettingsProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ… «·≈⁄œ«œ« ."
    ElseIf Nz(WaMode, "") <> "LINK" And Nz(WaMode, "") <> "API" Then
        MessageSettingsProblem = "«Œ — ÿ—Ìﬁ… Ê« ”«»: —«»ÿ «·„Õ«œÀ… √Ê »Ê«»…."
    ElseIf Not MsgHttpsOk(SmsUrl) Or Not MsgHttpsOk(WaUrl) Then
        MessageSettingsProblem = "⁄‰Ê«‰ «·»Ê«»… Ì»œ√ »‹ https://"
    End If
End Function

Public Function MsgHttpsOk(ByVal Url As Variant) As Boolean
    ' Empty, or an https:// address.
    Dim u As String
    u = Trim$(Nz(Url, ""))
    MsgHttpsOk = (Len(u) = 0 Or LCase$(Left$(u, 8)) = "https://")
End Function

Public Function MessageTemplateProblem(ByVal Kind As Variant, ByVal TemplateText As Variant) As String
    If Not HasPermission("SETTINGS") Then
        MessageTemplateProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ… «·≈⁄œ«œ« ."
    ElseIf InStr(MSG_TEMPLATE_KINDS, ";" & Nz(Kind, "-") & ";") = 0 Then
        MessageTemplateProblem = "«Œ — ‰Ê⁄ «·—”«·…."
    ElseIf Len(Trim$(Nz(TemplateText, ""))) = 0 Then
        MessageTemplateProblem = "«ﬂ » ‰’ «·—”«·…."
    ElseIf Len(Trim$(Nz(TemplateText, ""))) > MSG_MAX_TEMPLATE Then
        MessageTemplateProblem = "‰’ «·ﬁ«·» √ÿÊ· „‰ 255 Õ—›«."
    End If
End Function

'------------------------------------------------------------------------------
' Adding, sending and cancelling
'------------------------------------------------------------------------------
Public Function QueueMessage(ByVal Kind As String, ByVal Channel As String, ByVal DocID As Long, ByVal CustomerID As Long, _
                             ByVal FreeText As Variant, ByRef NewID As Long) As String
    ' A message waiting to be sent, with its final text and number. "" = added.
    Dim rs As DAO.Recordset, msg As String, cust As Long, body As String, num As String
    NewID = 0
    msg = MessageQueueProblem(Kind, Channel, DocID, CustomerID, FreeText)
    If Len(msg) > 0 Then
        QueueMessage = msg
        Exit Function
    End If
    If MsgIsDocKind(Kind) Then
        cust = CLng(MsgDocCustomer(Kind, DocID))
        If Kind = "INVOICE" Then
            num = Nz(DbValue("SELECT InvoiceNumber FROM SalesInvoices WHERE SalesInvoiceID = " & DocID), "")
        Else
            num = Nz(DbValue("SELECT OrderNumber FROM SalesOrders WHERE SalesOrderID = " & DocID), "")
        End If
    Else
        cust = CustomerID
    End If
    body = MessageTextFor(Kind, DocID, cust, FreeText)
    Set rs = CurrentDb.OpenRecordset("Messages", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
    rs.AddNew
    rs!MessageKind = Kind
    rs!Channel = Channel
    rs!CustomerID = cust
    If MsgIsDocKind(Kind) Then rs!DocID = DocID
    If Len(num) > 0 Then rs!DocNumber = Left$(num, 30)
    rs!Phone = MsgCustomerPhone(cust)
    rs!MessageText = body
    rs!Status = "PENDING"
    rs!Attempts = 0
    rs!CreatedBy = CurrentUserID()
    rs!CreatedAt = Now
    rs.Update
    rs.Bookmark = rs.LastModified
    NewID = rs!MessageID
    rs.Close
    LogAction "MESSAGE_QUEUE", "Messages", CStr(NewID), Kind & " " & Channel & " " & cust
End Function

Public Function QueueReminders(ByVal Channel As String, ByVal MinBalance As Variant, ByRef Queued As Long, ByRef Skipped As Long) As String
    ' A reminder to every active customer who owes at least MinBalance (0 = anything), the largest balance first;
    ' a customer without a mobile or with a reminder waiting is skipped.
    Dim rs As DAO.Recordset, ids() As Long, n As Long, i As Long, id As Long, least As Currency
    Queued = 0
    Skipped = 0
    If Not HasPermission("MESSAGES") Then
        QueueReminders = "·Ì”  ·œÌﬂ ’·«ÕÌ… «·—”«∆·."
        Exit Function
    End If
    If Not MsgChannelOk(Channel) Then
        QueueReminders = "«Œ — ﬁ‰«… «·≈—”«·: —”«·… ‰’Ì… √Ê Ê« ”«»."
        Exit Function
    End If
    least = 0.01
    If IsNumeric(Nz(MinBalance, "")) Then
        If CCur(MinBalance) > least Then least = CCur(MinBalance)
    End If
    Set rs = CurrentDb.OpenRecordset("SELECT CustomerID FROM Customers WHERE IsActive <> 0 AND IsSystem = 0 AND CurrentBalance >= " & _
                                     Str$(least) & " ORDER BY CurrentBalance DESC, CustomerID", dbOpenSnapshot, dbSeeChanges)
    Do While Not rs.EOF
        ReDim Preserve ids(n)
        ids(n) = rs!CustomerID
        n = n + 1
        rs.MoveNext
    Loop
    rs.Close
    For i = 0 To n - 1
        If Len(QueueMessage("REMINDER", Channel, 0, ids(i), Null, id)) = 0 Then
            Queued = Queued + 1
        Else
            Skipped = Skipped + 1
        End If
    Next
End Function

Public Function MsgFill(ByVal Template As String, ByVal PhoneNo As String, ByVal Body As String, ByVal Sender As String, _
                        ByVal AsJson As Boolean) As String
    ' The values of a gateway request: URL-encoded, or JSON-escaped inside a JSON body.
    Dim s As String
    s = Template
    If AsJson Then
        s = Replace(s, "{PHONE}", JsonEscape(PhoneNo))
        s = Replace(s, "{TEXT}", JsonEscape(Body))
        s = Replace(s, "{SENDER}", JsonEscape(Sender))
    Else
        s = Replace(s, "{PHONE}", EtaUrlEncode(PhoneNo))
        s = Replace(s, "{TEXT}", EtaUrlEncode(Body))
        s = Replace(s, "{SENDER}", EtaUrlEncode(Sender))
    End If
    MsgFill = s
End Function

Public Sub MsgGatewayRequest(ByVal Url As String, ByVal BodyTemplate As String, ByVal Token As String, ByVal Sender As String, _
                             ByVal PhoneNo As String, ByVal Body As String, ByRef Method As String, ByRef FullUrl As String, _
                             ByRef Headers As String, ByRef RequestBody As String)
    ' The request of a gateway: GET without a body; a body starting with { is JSON, else a form; the key in Authorization
    ' (Bearer, or as written when it holds a space, such as "Basic ...").
    Dim tok As String, bt As String
    FullUrl = MsgFill(Trim$(Url), PhoneNo, Body, Sender, False)
    Headers = ""
    tok = Trim$(Token)
    If Len(tok) > 0 Then
        If InStr(tok, " ") > 0 Then
            Headers = "Authorization: " & tok
        Else
            Headers = "Authorization: Bearer " & tok
        End If
    End If
    bt = Trim$(BodyTemplate)
    If Len(bt) = 0 Then
        Method = "GET"
        RequestBody = ""
        Exit Sub
    End If
    Method = "POST"
    If Len(Headers) > 0 Then Headers = Headers & vbLf
    If Left$(bt, 1) = "{" Then
        Headers = Headers & "Content-Type: application/json; charset=utf-8"
        RequestBody = MsgFill(bt, PhoneNo, Body, Sender, True)
    Else
        Headers = Headers & "Content-Type: application/x-www-form-urlencoded"
        RequestBody = MsgFill(bt, PhoneNo, Body, Sender, False)
    End If
End Sub

Public Function MsgWhatsAppLink(ByVal PhoneNo As String, ByVal Body As String) As String
    MsgWhatsAppLink = "https://wa.me/" & PhoneNo & "?text=" & EtaUrlEncode(Body)
End Function

Public Function MsgFailureText(ByVal HttpStatus As Long, ByVal Reply As String, ByVal Network As String) As String
    If Len(Network) > 0 Then
        MsgFailureText = Left$(Network, 255)
    Else
        MsgFailureText = Left$("HTTP " & HttpStatus & ": " & Trim$(Reply), 255)
    End If
End Function

Private Sub MarkMessage(ByVal MessageID As Long, ByVal Sent As Boolean, ByVal ErrorText As String)
    If Sent Then
        CurrentDb.Execute "UPDATE Messages SET Status = 'SENT', Attempts = Attempts + 1, LastError = Null, SentAt = " & SqlNow() & _
                          ", SentBy = " & CurrentUserID() & " WHERE MessageID = " & MessageID, dbFailOnError + dbSeeChanges
        LogAction "MESSAGE_SEND", "Messages", CStr(MessageID), ""
    Else
        CurrentDb.Execute "UPDATE Messages SET Status = 'FAILED', Attempts = Attempts + 1, LastError = " & SqlText(ErrorText) & _
                          " WHERE MessageID = " & MessageID, dbFailOnError + dbSeeChanges
        LogAction "MESSAGE_FAIL", "Messages", CStr(MessageID), Left$(ErrorText, 200)
    End If
End Sub

Public Function SendMessage(ByVal MessageID As Long, ByRef ChatLink As String) As String
    ' Sends one message. WhatsApp by link: ChatLink = the chat to open, the message counted sent. "" = sent; else the
    ' refusal, or the failure (the message is FAILED and can be sent again).
    Dim rs As DAO.Recordset, msg As String, ch As String, ph As String, body As String, prefix As String
    Dim method As String, fullUrl As String, hdr As String, reqBody As String, status As Long, reply As String, net As String
    ChatLink = ""
    msg = MessageSendProblem(MessageID)
    If Len(msg) > 0 Then
        SendMessage = msg
        Exit Function
    End If
    Set rs = CurrentDb.OpenRecordset("SELECT Channel, Phone, MessageText FROM Messages WHERE MessageID = " & MessageID, dbOpenSnapshot, dbSeeChanges)
    ch = rs!Channel
    ph = rs!Phone
    body = Nz(rs!MessageText, "")
    rs.Close
    If ch = "WHATSAPP" And Nz(SettingValue("MsgWaMode"), "LINK") = "LINK" Then
        ChatLink = MsgWhatsAppLink(ph, body)
        MarkMessage MessageID, True, ""
        Exit Function
    End If
    If ch = "SMS" Then
        prefix = "MsgSms"
    Else
        prefix = "MsgWa"
    End If
    MsgGatewayRequest Nz(SettingValue(prefix & "Url"), ""), Nz(SettingValue(prefix & "Body"), ""), Nz(SettingValue(prefix & "Token"), ""), _
                      Nz(SettingValue("MsgSmsSender"), ""), ph, body, method, fullUrl, hdr, reqBody
    net = HttpSend(method, fullUrl, hdr, reqBody, status, reply)
    If Len(net) = 0 And status >= 200 And status <= 299 Then
        MarkMessage MessageID, True, ""
    Else
        msg = MsgFailureText(status, reply, net)
        MarkMessage MessageID, False, msg
        SendMessage = "›‘· «·≈—”«·:" & " " & msg
    End If
End Function

Public Function SendPendingMessages(ByRef Sent As Long, ByRef Failed As Long, ByRef Waiting As Long) As String
    ' Every message waiting through a gateway, the oldest first; WhatsApp by link waits for the user (Waiting).
    Dim rs As DAO.Recordset, ids() As Long, n As Long, i As Long, link As String, waLink As Boolean
    Sent = 0
    Failed = 0
    Waiting = 0
    If Not HasPermission("MESSAGES") Then
        SendPendingMessages = "·Ì”  ·œÌﬂ ’·«ÕÌ… «·—”«∆·."
        Exit Function
    End If
    waLink = (Nz(SettingValue("MsgWaMode"), "LINK") = "LINK")
    Set rs = CurrentDb.OpenRecordset("SELECT MessageID, Channel FROM Messages WHERE Status = 'PENDING' ORDER BY MessageID", _
                                     dbOpenSnapshot, dbSeeChanges)
    Do While Not rs.EOF
        If rs!Channel = "WHATSAPP" And waLink Then
            Waiting = Waiting + 1
        Else
            ReDim Preserve ids(n)
            ids(n) = rs!MessageID
            n = n + 1
        End If
        rs.MoveNext
    Loop
    rs.Close
    For i = 0 To n - 1
        If Len(MessageSendProblem(ids(i))) > 0 Then
            Waiting = Waiting + 1
        ElseIf Len(SendMessage(ids(i), link)) = 0 Then
            Sent = Sent + 1
        Else
            Failed = Failed + 1
        End If
    Next
End Function

Public Function CancelMessage(ByVal MessageID As Long) As String
    CancelMessage = MessageCancelProblem(MessageID)
    If Len(CancelMessage) > 0 Then Exit Function
    CurrentDb.Execute "UPDATE Messages SET Status = 'CANCELLED' WHERE MessageID = " & MessageID, dbFailOnError + dbSeeChanges
    LogAction "MESSAGE_CANCEL", "Messages", CStr(MessageID), ""
End Function

Public Function SaveMessageSettings(ByVal SmsUrl As Variant, ByVal SmsBody As Variant, ByVal SmsToken As Variant, ByVal SmsSender As Variant, _
                                    ByVal WaMode As Variant, ByVal WaUrl As Variant, ByVal WaBody As Variant, ByVal WaToken As Variant) As String
    Dim before As Collection
    SaveMessageSettings = MessageSettingsProblem(WaMode, SmsUrl, WaUrl)
    If Len(SaveMessageSettings) > 0 Then Exit Function
    Set before = AuditSnapshot("Settings", "SettingID", 1)
    CurrentDb.Execute "UPDATE Settings SET MsgSmsUrl = " & MsgSqlText(SmsUrl, 255) & ", MsgSmsBody = " & MsgSqlText(SmsBody, 255) & _
                      ", MsgSmsToken = " & MsgSqlText(SmsToken, 255) & ", MsgSmsSender = " & MsgSqlText(SmsSender, 30) & _
                      ", MsgWaMode = " & SqlText(WaMode) & ", MsgWaUrl = " & MsgSqlText(WaUrl, 255) & ", MsgWaBody = " & MsgSqlText(WaBody, 255) & _
                      ", MsgWaToken = " & MsgSqlText(WaToken, 255) & " WHERE SettingID = 1", dbFailOnError + dbSeeChanges
    AuditEdited "MESSAGE_SETTINGS", "Settings", "SettingID", 1, before
End Function

Private Function MsgSqlText(ByVal Value As Variant, ByVal MaxLen As Long) As String
    ' A trimmed text cut to its field, or Null when empty.
    Dim s As String
    s = Trim$(Nz(Value, ""))
    If Len(s) = 0 Then
        MsgSqlText = "Null"
    Else
        MsgSqlText = SqlText(Left$(s, MaxLen))
    End If
End Function

Public Function SaveMessageTemplate(ByVal Kind As String, ByVal TemplateText As Variant) As String
    Dim old As String
    SaveMessageTemplate = MessageTemplateProblem(Kind, TemplateText)
    If Len(SaveMessageTemplate) > 0 Then Exit Function
    old = Nz(DbValue("SELECT TemplateText FROM MessageTemplates WHERE MessageKind = " & SqlText(Kind)), "")
    If old = Trim$(TemplateText) Then Exit Function
    CurrentDb.Execute "UPDATE MessageTemplates SET TemplateText = " & SqlText(Trim$(TemplateText)) & " WHERE MessageKind = " & SqlText(Kind), _
                      dbFailOnError + dbSeeChanges
    LogAction "MESSAGE_TEMPLATE", "MessageTemplates", Kind, Left$(Trim$(TemplateText), 200)
End Function

'------------------------------------------------------------------------------
' Screen frmMessages
'------------------------------------------------------------------------------
Public Sub OpenMessages(ByVal Kind As String, ByVal DocID As Variant)
    ' From the invoice view or the customer orders: a message of this document (OpenArgs "KIND|ID").
    If Nz(DocID, 0) = 0 Then
        ShowWarning "«Œ — «·„” ‰œ."
        Exit Sub
    End If
    OpenScreen "frmMessages", 0, Kind & "|" & CLng(DocID)
End Sub

Public Function MessageRecordRows(ByVal Kind As String) As String
    ' cboRecord: the invoices (newest first), the ready orders, or the customers (owing ones for a reminder).
    Select Case Kind
        Case "INVOICE"
            MessageRecordRows = Tr("SELECT i.SalesInvoiceID, i.InvoiceNumber, c.CustomerName FROM SalesInvoices AS i INNER JOIN " & _
                "[@Customers] AS c ON i.CustomerID = c.CustomerID WHERE c.IsSystem = 0 ORDER BY i.SalesInvoiceID DESC")
        Case "ORDER_READY"
            MessageRecordRows = Tr("SELECT o.SalesOrderID, o.OrderNumber, c.CustomerName FROM SalesOrders AS o INNER JOIN " & _
                "[@Customers] AS c ON o.CustomerID = c.CustomerID WHERE o.Status IN ('APPROVED', 'PREPARING', 'PARTIAL') " & _
                "ORDER BY o.SalesOrderID DESC")
        Case "REMINDER"
            MessageRecordRows = Tr("SELECT c.CustomerID, c.CustomerName, Format(c.CurrentBalance, '#,##0.00') FROM [@Customers] AS c " & _
                "WHERE c.IsActive <> 0 AND c.IsSystem = 0 AND c.CurrentBalance > 0 ORDER BY c.CurrentBalance DESC")
        Case Else
            MessageRecordRows = Tr("SELECT c.CustomerID, c.CustomerName, c.Mobile FROM [@Customers] AS c " & _
                "WHERE c.IsActive <> 0 AND c.IsSystem = 0 ORDER BY c.CustomerName")
    End Select
End Function

Public Sub MessagesLoad(ByVal frm As Access.Form)
    Dim args As String, p As Long
    Calendar = vbCalGreg
    frm!cboChannel.Value = "SMS"
    frm!cboStatus.Value = "PENDING"
    frm!txtMinBalance.Value = 0
    args = Nz(frm.OpenArgs, "")
    p = InStr(args, "|")
    frm!cboKind.Value = "INVOICE"
    If p > 0 Then
        If MsgKindOk(Left$(args, p - 1)) Then frm!cboKind.Value = Left$(args, p - 1)
    End If
    frm!cboRecord.RowSource = MessageRecordRows(frm!cboKind.Value)
    If p > 0 Then frm!cboRecord.Value = Val(Mid$(args, p + 1))
    frm!txtText.Enabled = (frm!cboKind.Value = "CUSTOM")
    MessagePreview frm
    MessagesRefresh frm
End Sub

Public Sub MessagesKindChanged(ByVal frm As Access.Form)
    frm!cboRecord.Value = Null
    frm!cboRecord.RowSource = MessageRecordRows(Nz(frm!cboKind.Value, ""))
    frm!txtText.Enabled = (Nz(frm!cboKind.Value, "") = "CUSTOM")
    MessagePreview frm
End Sub

Public Sub MessagePreview(ByVal frm As Access.Form)
    ' The text the customer will read, or why it cannot be added.
    Dim kind As String, id As Long, cust As Long, msg As String
    kind = Nz(frm!cboKind.Value, "")
    id = Nz(frm!cboRecord.Value, 0)
    If MsgIsDocKind(kind) Then
        cust = 0
    Else
        cust = id
        id = 0
    End If
    msg = MessageQueueProblem(kind, frm!cboChannel.Value, id, cust, frm!txtText.Value)
    If Len(msg) > 0 Then
        frm!lblPreview.Caption = Tr(msg)
        frm!lblPreview.ForeColor = CLR_DANGER
    Else
        If MsgIsDocKind(kind) Then cust = CLng(MsgDocCustomer(kind, id))
        frm!lblPreview.Caption = MsgCustomerPhone(cust) & ":  " & MessageTextFor(kind, id, cust, frm!txtText.Value)
        frm!lblPreview.ForeColor = CLR_TEXT
    End If
End Sub

Public Sub MessagesRefresh(ByVal frm As Access.Form)
    Dim st As String
    st = Nz(frm!cboStatus.Value, "")
    frm!lstMessages.RowSource = Tr("SELECT MessageID, Format(CreatedAt, 'yyyy/mm/dd hh:nn') AS [«·Êﬁ ], KindName AS [«·‰Ê⁄], " & _
        "ChannelName AS [«·ﬁ‰«…], CustomerName AS [«·⁄„Ì·], Phone AS [«·ÃÊ«·], DocNumber AS [«·„” ‰œ], StatusName AS [«·Õ«·…], " & _
        "MessageText AS [‰’ «·—”«·…] FROM MessageListQuery") & _
        IIf(Len(st) > 0, " WHERE Status = " & SqlText(st), "") & " ORDER BY MessageID DESC"
    frm!lstMessages.Value = Null
    frm!lblTotal.Caption = Tr("»«‰ Ÿ«— «·≈—”«·: " & Nz(DbValue("SELECT COUNT(*) FROM Messages WHERE Status = 'PENDING'"), 0) & _
        "   ›‘· «·≈—”«·: " & Nz(DbValue("SELECT COUNT(*) FROM Messages WHERE Status = 'FAILED'"), 0))
End Sub

Public Sub MessageQueueClick(ByVal frm As Access.Form)
    Dim kind As String, id As Long, cust As Long, msg As String, newId As Long
    If Not CanScreenAction(frm.Name, "ADD") Then Exit Sub
    kind = Nz(frm!cboKind.Value, "")
    id = Nz(frm!cboRecord.Value, 0)
    If Not MsgIsDocKind(kind) Then
        cust = id
        id = 0
    End If
    msg = QueueMessage(kind, Nz(frm!cboChannel.Value, ""), id, cust, frm!txtText.Value, newId)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    frm!txtText.Value = Null
    frm!cboStatus.Value = "PENDING"
    MessagePreview frm
    MessagesRefresh frm
End Sub

Public Sub MessageSendClick(ByVal frm As Access.Form)
    Dim msg As String, link As String
    If IsNull(frm!lstMessages.Value) Then
        ShowWarning "«Œ — «·—”«·…."
        Exit Sub
    End If
    DoCmd.Hourglass True
    msg = SendMessage(frm!lstMessages.Value, link)
    DoCmd.Hourglass False
    If Len(link) > 0 Then Application.FollowHyperlink link
    If Len(msg) > 0 Then ShowWarning msg
    MessagesRefresh frm
End Sub

Public Sub MessageSendAllClick(ByVal frm As Access.Form)
    Dim msg As String, sent As Long, failed As Long, waiting As Long
    DoCmd.Hourglass True
    msg = SendPendingMessages(sent, failed, waiting)
    DoCmd.Hourglass False
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ShowInfo Tr("√ı—”· : " & sent & "   ›‘· : " & failed & "    ‰ Ÿ—: " & waiting)
    MessagesRefresh frm
End Sub

Public Sub MessageCancelClick(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstMessages.Value) Then
        ShowWarning "«Œ — «·—”«·…."
        Exit Sub
    End If
    If Not AskYesNo("≈·€«¡ «·—”«·… «·„Œ «—…ø") Then Exit Sub
    msg = CancelMessage(frm!lstMessages.Value)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    MessagesRefresh frm
End Sub

Public Sub MessageRemindAllClick(ByVal frm As Access.Form)
    Dim msg As String, queued As Long, skipped As Long
    If Not CanScreenAction(frm.Name, "ADD") Then Exit Sub
    If Not AskYesNo("≈÷«›…  –ﬂÌ— »«·”œ«œ ·ﬂ· ⁄„Ì· ⁄·ÌÂ —’Ìœ „” Õﬁø") Then Exit Sub
    msg = QueueReminders(Nz(frm!cboChannel.Value, ""), frm!txtMinBalance.Value, queued, skipped)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ShowInfo Tr("√ı÷Ì›  —”«∆· «· –ﬂÌ—: " & queued & "    ı—ﬂ : " & skipped)
    frm!cboStatus.Value = "PENDING"
    MessagesRefresh frm
End Sub

'------------------------------------------------------------------------------
' Screen frmMessageSettings
'------------------------------------------------------------------------------
Public Sub MessageSettingsLoad(ByVal frm As Access.Form)
    Dim can As Boolean, ctl As Variant
    frm!txtSmsUrl.Value = SettingValue("MsgSmsUrl")
    frm!txtSmsBody.Value = SettingValue("MsgSmsBody")
    frm!txtSmsToken.Value = SettingValue("MsgSmsToken")
    frm!txtSmsSender.Value = SettingValue("MsgSmsSender")
    frm!cboWaMode.Value = Nz(SettingValue("MsgWaMode"), "LINK")
    frm!txtWaUrl.Value = SettingValue("MsgWaUrl")
    frm!txtWaBody.Value = SettingValue("MsgWaBody")
    frm!txtWaToken.Value = SettingValue("MsgWaToken")
    frm!txtTplInvoice.Value = DbValue("SELECT TemplateText FROM MessageTemplates WHERE MessageKind = 'INVOICE'")
    frm!txtTplReminder.Value = DbValue("SELECT TemplateText FROM MessageTemplates WHERE MessageKind = 'REMINDER'")
    frm!txtTplOrder.Value = DbValue("SELECT TemplateText FROM MessageTemplates WHERE MessageKind = 'ORDER_READY'")
    can = HasPermission("SETTINGS")
    For Each ctl In Array("txtSmsUrl", "txtSmsBody", "txtSmsToken", "txtSmsSender", "cboWaMode", "txtWaUrl", "txtWaBody", "txtWaToken", _
                          "txtTplInvoice", "txtTplReminder", "txtTplOrder")
        frm.Controls(ctl).Locked = Not can
    Next
    frm!btnSave.Enabled = can
End Sub

Public Sub MessageSettingsSave(ByVal frm As Access.Form)
    Dim msg As String
    msg = SaveMessageSettings(frm!txtSmsUrl.Value, frm!txtSmsBody.Value, frm!txtSmsToken.Value, frm!txtSmsSender.Value, _
                              frm!cboWaMode.Value, frm!txtWaUrl.Value, frm!txtWaBody.Value, frm!txtWaToken.Value)
    If Len(msg) = 0 Then msg = SaveMessageTemplate("INVOICE", frm!txtTplInvoice.Value)
    If Len(msg) = 0 Then msg = SaveMessageTemplate("REMINDER", frm!txtTplReminder.Value)
    If Len(msg) = 0 Then msg = SaveMessageTemplate("ORDER_READY", frm!txtTplOrder.Value)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ShowInfo "Õı›Ÿ  ≈⁄œ«œ«  «·—”«∆·."
End Sub

'------------------------------------------------------------------------------
' In-Access test (RunAllTests): inside a transaction that is rolled back
'------------------------------------------------------------------------------
Private Sub CheckMsg(ByVal ok As Boolean, ByVal Title As String, ByRef passed As Long, ByRef failed As Long, _
                     ByRef Report As String)
    If ok Then
        passed = passed + 1
        Debug.Print "[OK] " & Title
    Else
        failed = failed + 1
        Report = Report & "- " & Title & vbCrLf
        Debug.Print "[X]  " & Title
    End If
End Sub

Public Function TestMessages() As Boolean
    Dim ws As DAO.Workspace, inTrans As Boolean, passed As Long, failed As Long, Report As String, msg As String
    Dim selfID As Long, cust As Long, inv As Long, id As Long, id2 As Long, link As String, q As Long, sk As Long
    Dim method As String, fullUrl As String, hdr As String, reqBody As String
    Calendar = vbCalGreg
    EnsureTestUser
    selfID = CurrentUserID()
    g_SilentMode = True
    Debug.Print "=== TestMessages  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="
    On Error GoTo EH
    CheckMsg MsgPhone("0501234567", "966") = "966501234567" And MsgPhone("+20 100 123 4567", "20") = "201001234567" And _
             MsgPhone("00971501234567", "966") = "971501234567" And MsgPhone("501234567", "966") = "966501234567" And _
             MsgPhone("12", "966") = "" And MsgPhone(Null, "966") = "" And _
             MsgPhone(ChrW(&H660) & ChrW(&H665) & "01234567", "966") = "966501234567", "—ﬁ„ «·ÃÊ«· «·œÊ·Ì", passed, failed, Report
    CheckMsg MsgRender("{CUSTOMER} {NUMBER} {AMOUNT} {X}", "√Õ„œ", "", "INV-1", "", "10.50", "", "") = "√Õ„œ INV-1 10.50 {X}", _
             "ﬁ«·» «·—”«·…", passed, failed, Report
    CheckMsg EtaUrlEncode("„—Õ»« 1") = "%D9%85%D8%B1%D8%AD%D8%A8%D8%A7%201", " —„Ì“ «·—«»ÿ", passed, failed, Report
    MsgGatewayRequest "https://sms.example/send?to={PHONE}&msg={TEXT}", "", "abc", "", "966500000000", "a b", method, fullUrl, hdr, reqBody
    CheckMsg method = "GET" And fullUrl = "https://sms.example/send?to=966500000000&msg=a%20b" And hdr = "Authorization: Bearer abc", _
             "ÿ·» «·»Ê«»… GET", passed, failed, Report
    MsgGatewayRequest "https://wa.example/m", "{""to"":""{PHONE}"",""text"":""{TEXT}""}", "Basic eHl6", "", "20100", "x""y", _
                      method, fullUrl, hdr, reqBody
    CheckMsg method = "POST" And reqBody = "{""to"":""20100"",""text"":""x\""y""}" And _
             hdr = "Authorization: Basic eHl6" & vbLf & "Content-Type: application/json; charset=utf-8", "ÿ·» «·»Ê«»… JSON", passed, failed, Report

    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    cust = Nz(DbValue("SELECT Min(CustomerID) FROM Customers WHERE IsSystem = 0"), 0)
    If cust = 0 Then
        CurrentDb.Execute "INSERT INTO Customers (CustomerName) VALUES ('TEST ⁄„Ì· «·—”«∆·')", dbFailOnError + dbSeeChanges
        cust = DbValue("SELECT Max(CustomerID) FROM Customers")
    End If
    CurrentDb.Execute "UPDATE Customers SET Mobile = '0501234567', Phone = Null, CurrentBalance = 0 WHERE CustomerID = " & cust, _
                      dbFailOnError + dbSeeChanges
    CurrentDb.Execute "UPDATE Settings SET CountryCode = 'SA', MsgSmsUrl = Null, MsgWaMode = 'LINK' WHERE SettingID = 1", dbFailOnError + dbSeeChanges
    CheckMsg MessageQueueProblem("EMAIL", "SMS", 0, cust, Null) = "«Œ — ‰Ê⁄ «·—”«·….", "«·‰Ê⁄", passed, failed, Report
    CheckMsg MessageQueueProblem("REMINDER", "FAX", 0, cust, Null) = "«Œ — ﬁ‰«… «·≈—”«·: —”«·… ‰’Ì… √Ê Ê« ”«».", "«·ﬁ‰«…", passed, failed, Report
    CheckMsg MessageQueueProblem("INVOICE", "SMS", 0, cust, Null) = "«Œ — «·„” ‰œ." And _
             MessageQueueProblem("INVOICE", "SMS", 999999, cust, Null) = "«·„” ‰œ €Ì— „ÊÃÊœ.", "«·„” ‰œ", passed, failed, Report
    CheckMsg MessageQueueProblem("REMINDER", "SMS", 0, cust, Null) = "·« ÌÊÃœ —’Ìœ „” Õﬁ ⁄·Ï «·⁄„Ì·.", "«· –ﬂÌ— »·« —’Ìœ", _
             passed, failed, Report
    CheckMsg MessageQueueProblem("CUSTOM", "SMS", 0, cust, " ") = "«ﬂ » ‰’ «·—”«·….", "«·‰’ «·Õ—", passed, failed, Report
    CurrentDb.Execute "UPDATE Customers SET Mobile = '12', CurrentBalance = 150.5 WHERE CustomerID = " & cust, dbFailOnError + dbSeeChanges
    CheckMsg MessageQueueProblem("REMINDER", "SMS", 0, cust, Null) = "—ﬁ„ ÃÊ«· «·⁄„Ì· €Ì— ’ÕÌÕ √Ê ›«—€.", "«·ÃÊ«·", passed, failed, Report
    CurrentDb.Execute "UPDATE Customers SET Mobile = '0501234567' WHERE CustomerID = " & cust, dbFailOnError + dbSeeChanges
    msg = QueueMessage("REMINDER", "SMS", 0, cust, Null, id)
    CheckMsg Len(msg) = 0 And id > 0, "≈÷«›…  –ﬂÌ— " & msg, passed, failed, Report
    CheckMsg DbValue("SELECT Phone FROM Messages WHERE MessageID = " & id) = "966501234567" And _
             InStr(DbValue("SELECT MessageText FROM Messages WHERE MessageID = " & id), "150.50") > 0 And _
             DbValue("SELECT Status FROM Messages WHERE MessageID = " & id) = "PENDING", "‰’ «· –ﬂÌ— Ê—ﬁ„Â", passed, failed, Report
    CheckMsg MessageQueueProblem("REMINDER", "SMS", 0, cust, Null) = " ÊÃœ —”«·… „À·Â« ··⁄„Ì· ‰›”Â »«‰ Ÿ«— «·≈—”«·.", "«· ﬂ—«—", _
             passed, failed, Report
    CheckMsg SendMessage(id, link) = "·„  ı÷»ÿ »Ê«»… «·—”«∆· «·‰’Ì…: „‰ ≈⁄œ«œ«  «·—”«∆·.", "»·« »Ê«»…", passed, failed, Report
    msg = QueueMessage("CUSTOM", "WHATSAPP", 0, cust, "TEST „—Õ»«", id2)
    CheckMsg Len(msg) = 0 And id2 > id, "—”«·… Õ—… " & msg, passed, failed, Report
    msg = SendMessage(id2, link)
    CheckMsg Len(msg) = 0 And Left$(link, 27) = "https://wa.me/966501234567?" And _
             DbValue("SELECT Status FROM Messages WHERE MessageID = " & id2) = "SENT", "Ê« ”«» »—«»ÿ «·„Õ«œÀ… " & msg, passed, failed, Report
    CheckMsg SendMessage(id2, link) = "√ı—”·  Â–Â «·—”«·… √Ê √ı·€Ì ." And CancelMessage(id2) = " ı·€Ï «·—”«·… ﬁ»· ≈—”«·Â« ›ﬁÿ.", _
             "«·„—”·… ·«  ı—”· Ê·«  ı·€Ï", passed, failed, Report
    msg = CancelMessage(id)
    CheckMsg Len(msg) = 0 And DbValue("SELECT Status FROM Messages WHERE MessageID = " & id) = "CANCELLED", "≈·€«¡ «·—”«·… " & msg, _
             passed, failed, Report
    msg = QueueReminders("SMS", 100, q, sk)
    CheckMsg Len(msg) = 0 And q >= 1, " –ﬂÌ— ﬂ· «·„œÌ‰Ì‰ " & msg, passed, failed, Report
    inv = Nz(DbValue("SELECT Max(SalesInvoiceID) FROM SalesInvoices WHERE CustomerID = " & cust), 0)
    If inv > 0 Then
        CheckMsg InStr(MessageTextFor("INVOICE", inv, cust, Null), DbValue("SELECT InvoiceNumber FROM SalesInvoices WHERE SalesInvoiceID = " & inv)) > 0, _
                 "‰’ «·›« Ê—… »—ﬁ„Â«", passed, failed, Report
    End If
    CheckMsg Len(SaveMessageSettings("https://x", Null, Null, Null, "LINK", "http://y", Null, Null)) > 0 And _
             SaveMessageSettings(Null, Null, Null, Null, "FAX", Null, Null, Null) = "«Œ — ÿ—Ìﬁ… Ê« ”«»: —«»ÿ «·„Õ«œÀ… √Ê »Ê«»….", _
             "≈⁄œ«œ«  «·»Ê«»…", passed, failed, Report
    CheckMsg SaveMessageTemplate("CUSTOM", "x") = "«Œ — ‰Ê⁄ «·—”«·…." And SaveMessageTemplate("INVOICE", String(256, "x")) = "‰’ «·ﬁ«·» √ÿÊ· „‰ 255 Õ—›«.", _
             "«·ﬁÊ«·»", passed, failed, Report
    ws.Rollback
    inTrans = False
    GoTo Done
EH:
    CheckMsg False, "Œÿ√: " & Err.Description, passed, failed, Report
    If inTrans Then ws.Rollback
Done:
    TempVars.Add "UserID", selfID
    g_SilentMode = False
    Debug.Print "--- ‰ÃÕ: " & passed & " | ›‘·: " & failed
    If failed = 0 Then
        TestMsg "Ã„Ì⁄ «Œ »«—«  «·—”«∆· ‰«ÃÕ… (" & passed & " «Œ »«—«).", vbInformation + MSG_RTL, "TestMessages"
        TestMessages = True
    Else
        TestMsg "‰ÃÕ " & passed & " Ê›‘· " & failed & ":" & vbCrLf & vbCrLf & Report, vbExclamation + MSG_RTL, "TestMessages"
    End If
End Function
