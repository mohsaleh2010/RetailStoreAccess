using System.Net;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>modMessages (module 16 of docs/69, docs/127): the case of TestMessages - the international number, the text of a
/// template, the gateway request (GET / JSON / form, the key), the checks in their order with the messages of Access, a message
/// added, sent through a gateway (2xx = SENT, else FAILED with its error and sent again), WhatsApp by link, a cancel, the reminders
/// of every customer who owes, and the settings whose keys never come back nor reach the audit.</summary>
public class MessageTests
{
    private sealed class Gateway : HttpMessageHandler
    {
        public HttpStatusCode Answer = HttpStatusCode.OK;
        public List<(string Method, string Url, string? Auth, string Body)> Calls = [];

        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            string body = request.Content is null ? "" : await request.Content.ReadAsStringAsync(cancellationToken);
            Calls.Add((request.Method.Method, request.RequestUri!.AbsoluteUri, request.Headers.Authorization?.ToString(), body));
            return new HttpResponseMessage(Answer) { Content = new StringContent(Answer == HttpStatusCode.OK ? "ok" : "bad number") };
        }
    }

    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public Gateway Gateway { get; } = new();
        public MessageService Messages => new(Db, Db.Permissions, new HttpClient(Gateway));
        public ActingUser Cashier = TestDb.Admin;
        public int Customer, NoPhone, Invoice, Order;

        public Store()
        {
            using var db = Db.CreateDbContext();
            var cashier = new Employees { EmployeeName = "TEST كاشير الرسائل", Username = "test_msg_cash", RoleID = 3, IsActive = true };
            var c = new Customers { CustomerName = "TEST عميل الرسائل", Mobile = "0501234567", CurrentBalance = 150.5m, IsActive = true };
            var n = new Customers { CustomerName = "TEST بلا جوال", Mobile = "12", CurrentBalance = 20m, IsActive = true };
            db.AddRange(cashier, c, n);
            db.SaveChanges();
            var i = new SalesInvoices { InvoiceNumber = "INV-TEST-1", InvoiceDate = new DateTime(2026, 12, 1), CustomerID = c.CustomerID, EmployeeID = 1,
                                        PaymentType = "CREDIT", TotalAmount = 1250.5m };
            var o = new SalesOrders { OrderNumber = "SO-TEST-1", OrderDate = new DateTime(2026, 12, 2), CustomerID = c.CustomerID, EmployeeID = 1,
                                      Status = "DRAFT" };
            db.AddRange(i, o);
            var s = db.Settings.First(x => x.SettingID == 1);
            s.CountryCode = "SA";
            s.StoreName = "متجر الاختبار";
            db.SaveChanges();
            Cashier = new ActingUser(cashier.EmployeeID, "TEST");
            (Customer, NoPhone, Invoice, Order) = (c.CustomerID, n.CustomerID, i.SalesInvoiceID, o.SalesOrderID);
        }

        public void Dispose() => Db.Dispose();
    }

    [Fact]
    public void The_rules_are_those_of_the_python_mirror()
    {
        Assert.Equal("966501234567", MessageService.Phone("0501234567", "966"));
        Assert.Equal("201001234567", MessageService.Phone("+20 100 123 4567", "20"));
        Assert.Equal("971501234567", MessageService.Phone("00971501234567", "966"));
        Assert.Equal("966501234567", MessageService.Phone("501234567", "966"));
        Assert.Equal("966501234567", MessageService.Phone("٠٥٠١٢٣٤٥٦٧", "966"));
        Assert.Equal("", MessageService.Phone("12", "966"));
        Assert.Equal("", MessageService.Phone(null, "966"));
        Assert.Equal("966501234567", MessageService.CustomerPhone("x", "0501234567", "966"));
        Assert.Equal("أحمد INV-1 10.50 {X}", MessageService.Render("{CUSTOMER} {NUMBER} {AMOUNT} {X}", "أحمد", "", "INV-1", "", "10.50", "", ""));
        Assert.Equal("%D9%85%D8%B1%D8%AD%D8%A8%D8%A7%201", MessageService.UrlEncode("مرحبا 1"));
        Assert.Equal("1250.50", MessageService.Amount(1250.5m));
        var get = MessageService.Request("https://sms.example/send?to={PHONE}&msg={TEXT}", "", "abc", "", "966500000000", "a b");
        Assert.Equal(("GET", "https://sms.example/send?to=966500000000&msg=a%20b", ""), (get.Method, get.Url, get.Body));
        Assert.Equal([("Authorization", "Bearer abc")], get.Headers);
        var json = MessageService.Request("https://wa.example/m", "{\"to\":\"{PHONE}\",\"text\":\"{TEXT}\"}", "Basic eHl6", "", "20100", "x\"y");
        Assert.Equal(("POST", "{\"to\":\"20100\",\"text\":\"x\\\"y\"}"), (json.Method, json.Body));
        Assert.Equal([("Authorization", "Basic eHl6"), ("Content-Type", "application/json; charset=utf-8")], json.Headers);
        var form = MessageService.Request("https://sms.example", "to={PHONE}&from={SENDER}", "", "Shop", "1", "x");
        Assert.Equal("to=1&from=Shop", form.Body);
        Assert.Equal("https://wa.me/966500000000?text=a%20b", MessageService.WhatsAppLink("966500000000", "a b"));
        Assert.Equal("HTTP 400: bad", MessageService.FailureText(400, " bad ", ""));
    }

    [Fact]
    public async Task A_message_is_checked_added_sent_and_cancelled_like_access()
    {
        using var s = new Store();
        var svc = s.Messages;
        int admin = TestDb.Admin.EmployeeID;
        Assert.Equal("ليست لديك صلاحية الرسائل.", await svc.QueueProblemAsync(s.Cashier.EmployeeID, "REMINDER", "SMS", 0, s.Customer, null));
        Assert.Equal("اختر نوع الرسالة.", await svc.QueueProblemAsync(admin, "EMAIL", "SMS", 0, s.Customer, null));
        Assert.Equal("اختر قناة الإرسال: رسالة نصية أو واتساب.", await svc.QueueProblemAsync(admin, "REMINDER", "FAX", 0, s.Customer, null));
        Assert.Equal("اختر المستند.", await svc.QueueProblemAsync(admin, "INVOICE", "SMS", 0, s.Customer, null));
        Assert.Equal("المستند غير موجود.", await svc.QueueProblemAsync(admin, "INVOICE", "SMS", 999999, 0, null));
        Assert.Equal("الطلبية ليست جاهزة: يُرسل الإشعار بعد اعتمادها وقبل تسليمها كاملة.",
                     await svc.QueueProblemAsync(admin, "ORDER_READY", "SMS", s.Order, 0, null));
        Assert.Equal("اختر العميل.", await svc.QueueProblemAsync(admin, "CUSTOM", "SMS", 0, 0, "x"));
        Assert.Equal("العميل غير موجود.", await svc.QueueProblemAsync(admin, "CUSTOM", "SMS", 0, 999999, "x"));
        Assert.Equal("اكتب نص الرسالة.", await svc.QueueProblemAsync(admin, "CUSTOM", "SMS", 0, s.Customer, " "));
        Assert.Equal("نص الرسالة أطول من 500 حرف.", await svc.QueueProblemAsync(admin, "CUSTOM", "SMS", 0, s.Customer, new string('x', 501)));
        Assert.Equal("رقم جوال العميل غير صحيح أو فارغ.", await svc.QueueProblemAsync(admin, "REMINDER", "SMS", 0, s.NoPhone, null));

        // an invoice: the customer of the invoice, the text of its template
        var r = await svc.QueueAsync(TestDb.Admin, "INVOICE", "SMS", s.Invoice, 0, null);
        Assert.Equal(SaveStatus.Saved, r.Status);
        await using (var db = s.Db.CreateDbContext())
        {
            var m = await db.Messages.AsNoTracking().FirstAsync(x => x.MessageID == r.Id);
            Assert.Equal((s.Customer, "INV-TEST-1", "966501234567", "PENDING"), (m.CustomerID, m.DocNumber, m.Phone, m.Status));
            Assert.Equal("عزيزنا TEST عميل الرسائل، شكرًا لتعاملكم مع متجر الاختبار. فاتورتكم رقم INV-TEST-1 بتاريخ 2026/12/01 بمبلغ 1250.50 ريال.",
                         m.MessageText);
            Assert.True(await db.AuditLog.AnyAsync(l => l.ActionType == "MESSAGE_QUEUE" && l.RecordID == r.Id.ToString()));
        }
        Assert.Equal("توجد رسالة مثلها للعميل نفسه بانتظار الإرسال.", await svc.QueueProblemAsync(admin, "INVOICE", "SMS", s.Invoice, 0, null));
        Assert.Equal("", await svc.QueueProblemAsync(admin, "INVOICE", "WHATSAPP", s.Invoice, 0, null));

        // no gateway, then a gateway that refuses, then one that answers
        Assert.Equal("لم تُضبط بوابة الرسائل النصية: من إعدادات الرسائل.", (await svc.SendAsync(TestDb.Admin, r.Id)).Message);
        Assert.Equal("عنوان البوابة يبدأ بـ https://",
                     (await svc.SaveSettingsAsync(TestDb.Admin, new MessageSettingsInput("http://x", null, null, null, "LINK", null, null, null))).Message);
        Assert.Equal("اختر طريقة واتساب: رابط المحادثة أو بوابة.",
                     (await svc.SaveSettingsAsync(TestDb.Admin, new MessageSettingsInput(null, null, null, null, "FAX", null, null, null))).Message);
        Assert.Equal("ليست لديك صلاحية الإعدادات.",
                     (await svc.SaveSettingsAsync(s.Cashier, new MessageSettingsInput(null, null, null, null, "LINK", null, null, null))).Message);
        Assert.Equal(SaveStatus.Saved, (await svc.SaveSettingsAsync(TestDb.Admin,
            new MessageSettingsInput("https://sms.example/send?to={PHONE}&msg={TEXT}", null, "SECRET-1", "Shop", "LINK", null, null, null))).Status);
        s.Gateway.Answer = HttpStatusCode.BadRequest;
        Assert.Equal("فشل الإرسال: HTTP 400: bad number", (await svc.SendAsync(TestDb.Admin, r.Id)).Message);
        s.Gateway.Answer = HttpStatusCode.OK;
        Assert.Equal(SaveStatus.Saved, (await svc.SendAsync(TestDb.Admin, r.Id)).Status);
        Assert.Equal(2, s.Gateway.Calls.Count);
        Assert.Equal("Bearer SECRET-1", s.Gateway.Calls[1].Auth);
        Assert.StartsWith("https://sms.example/send?to=966501234567&msg=%D8%B9", s.Gateway.Calls[1].Url);
        await using (var db = s.Db.CreateDbContext())
        {
            var m = await db.Messages.AsNoTracking().FirstAsync(x => x.MessageID == r.Id);
            Assert.Equal(("SENT", 2, (string?)null), (m.Status, (int)m.Attempts, m.LastError));
        }
        Assert.Equal("أُرسلت هذه الرسالة أو أُلغيت.", (await svc.SendAsync(TestDb.Admin, r.Id)).Message);
        Assert.Equal("تُلغى الرسالة قبل إرسالها فقط.", (await svc.CancelAsync(TestDb.Admin, r.Id)).Message);

        // WhatsApp by link: the chat to open, counted sent
        var free = await svc.QueueAsync(TestDb.Admin, "CUSTOM", "WHATSAPP", 0, s.Customer, "مرحبا");
        var link = await svc.SendAsync(TestDb.Admin, free.Id);
        Assert.Equal("https://wa.me/966501234567?text=%D9%85%D8%B1%D8%AD%D8%A8%D8%A7", link.ChatLink);

        // the reminders of every customer who owes; a cancel; the batch through the gateway
        var batch = await svc.QueueRemindersAsync(TestDb.Admin, "SMS", 100);
        Assert.Equal(("", 1, 0), (batch.Message, batch.Done, batch.Left));
        var all = await svc.QueueRemindersAsync(TestDb.Admin, "SMS", 0);
        Assert.Equal(0, all.Done);                                                  // one waiting already, the other without a mobile
        var waiting = (await svc.ListAsync("PENDING", false)).Single();
        Assert.Equal(("REMINDER", "تذكير بالسداد"), (waiting.MessageKind, waiting.KindName));
        Assert.Contains("150.50", waiting.MessageText);
        var sent = await svc.SendPendingAsync(TestDb.Admin);
        Assert.Equal((1, 0, 0), (sent.Done, sent.Failed, sent.Left));
        var again = await svc.QueueAsync(TestDb.Admin, "REMINDER", "SMS", 0, s.Customer, null);
        Assert.Equal(SaveStatus.Saved, (await svc.CancelAsync(TestDb.Admin, again.Id)).Status);
        Assert.Equal("الرسالة غير موجودة.", (await svc.CancelAsync(TestDb.Admin, 999999)).Message);

        // the settings never give the keys back, an empty key keeps it, the audit never holds it
        Assert.Equal(SaveStatus.Saved, (await svc.SaveSettingsAsync(TestDb.Admin,
            new MessageSettingsInput("https://sms.example/x", null, "", "Shop", "API", "https://wa.example", "{\"t\":\"{TEXT}\"}", null))).Status);
        var view = await svc.SettingsAsync();
        Assert.True(view.HasSmsToken);
        Assert.False(view.HasWaToken);
        Assert.Equal(3, view.Templates.Count);
        await using (var db = s.Db.CreateDbContext())
        {
            Assert.Equal("SECRET-1", (await db.Settings.AsNoTracking().FirstAsync()).MsgSmsToken);
            Assert.False(await db.AuditChanges.AnyAsync(c => c.OldValue!.Contains("SECRET") || c.NewValue!.Contains("SECRET")));
        }
        Assert.Equal("اختر نوع الرسالة.", (await svc.SaveTemplateAsync(TestDb.Admin, "CUSTOM", "x")).Message);
        Assert.Equal("نص القالب أطول من 255 حرفًا.", (await svc.SaveTemplateAsync(TestDb.Admin, "INVOICE", new string('x', 256))).Message);
        Assert.Equal(SaveStatus.Saved, (await svc.SaveTemplateAsync(TestDb.Admin, "REMINDER", "رصيدك {BALANCE}")).Status);
        Assert.Equal("رصيدك 150.50", await svc.TextForAsync("REMINDER", 0, s.Customer, null));
    }
}
