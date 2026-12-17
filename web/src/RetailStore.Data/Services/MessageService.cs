using System.Globalization;
using System.Text;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Domain.Common;

namespace RetailStore.Data.Services;

/// <summary>A row of MessageListQuery.</summary>
public sealed record MessageRow(int MessageID, string MessageKind, string Channel, int CustomerID, string CustomerName, int? DocID,
                                string? DocNumber, string Phone, string MessageText, string Status, int Attempts, string? LastError,
                                string CreatorName, DateTime CreatedAt, DateTime? SentAt)
{
    public string KindName => MessageService.NameOf(MessageService.Kinds, MessageKind);
    public string ChannelName => MessageService.NameOf(MessageService.Channels, Channel);
    public string StatusName => MessageService.NameOf(MessageService.Statuses, Status);
}

/// <summary>A document or a customer a message can be about (cboRecord of frmMessages): its id, its number or name, a detail.</summary>
public sealed record MessageChoice(int Id, string Text, string Detail);

/// <summary>The settings of the messages as the page sees them: the keys never leave the server (HasSmsToken / HasWaToken).</summary>
public sealed record MessageSettingsView(string? SmsUrl, string? SmsBody, string? SmsSender, bool HasSmsToken, string WaMode, string? WaUrl,
                                         string? WaBody, bool HasWaToken, Dictionary<string, string> Templates);

/// <summary>New settings: an empty key keeps the saved one (as the ETA setup).</summary>
public sealed record MessageSettingsInput(string? SmsUrl, string? SmsBody, string? SmsToken, string? SmsSender, string? WaMode, string? WaUrl,
                                          string? WaBody, string? WaToken);

/// <summary>The answer of a sending: the result, and the WhatsApp chat to open (by link).</summary>
public sealed record MessageSendResult(SaveStatus Status, string Message, string ChatLink = "");

/// <summary>The counts of a batch: reminders added and skipped, or messages sent, failed and left waiting.</summary>
public sealed record MessageBatchResult(string Message, int Done, int Failed, int Left);

/// <summary>A gateway request: the method, the address, the headers and the body.</summary>
public sealed record GatewayRequest(string Method, string Url, List<(string Name, string Value)> Headers, string Body);

/// <summary>Messages to customers by SMS or WhatsApp (modMessages, docs/127, module 16 of docs/69) on the web: the same checks,
/// their order and their Arabic messages, the same rows. A message (a sales invoice, a reminder of the balance, an order ready, a
/// free text) is added PENDING with its final text (MessageTemplates) and the international number of the customer's mobile
/// (Phone), then sent through the gateway of the settings (2xx = SENT, else FAILED with the error) or, WhatsApp by link, counted
/// sent when the chat link is given to the user. Everything needs MESSAGES; the settings and templates need SETTINGS; the keys
/// never leave the server and never reach the audit (Audit.SecretFields).</summary>
public sealed class MessageService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions, HttpClient? http = null)
{
    public const string Form = "frmMessages";
    public const int MaxCustom = 500, MaxTemplate = 255;

    private static readonly HttpClient SharedHttp = new(new SocketsHttpHandler { PooledConnectionLifetime = TimeSpan.FromMinutes(10) })
    {
        Timeout = TimeSpan.FromSeconds(30),
    };

    private HttpClient Http => http ?? SharedHttp;

    /// <summary>The kinds, channels and statuses, as message_reference.</summary>
    public static readonly (string Code, string Caption)[] Kinds =
        [("INVOICE", "فاتورة بيع"), ("REMINDER", "تذكير بالسداد"), ("ORDER_READY", "جاهزية الطلبية"), ("CUSTOM", "رسالة حرة")];
    public static readonly (string Code, string Caption)[] Channels = [("SMS", "رسالة نصية"), ("WHATSAPP", "واتساب")];
    public static readonly (string Code, string Caption)[] Statuses =
        [("PENDING", "بانتظار الإرسال"), ("SENT", "أُرسلت"), ("FAILED", "فشل الإرسال"), ("CANCELLED", "ملغاة")];
    public static readonly string[] TemplateKinds = ["INVOICE", "REMINDER", "ORDER_READY"];
    public static readonly string[] ReadyStatuses = ["APPROVED", "PREPARING", "PARTIAL"];

    private const string NoPermission = "ليست لديك صلاحية الرسائل.";
    private const string NotFound = "الرسالة غير موجودة.";
    private const string NoSettings = "ليست لديك صلاحية الإعدادات.";

    public static string NameOf((string Code, string Caption)[] pairs, string code) =>
        pairs.FirstOrDefault(p => p.Code == code).Caption ?? code;

    public static bool KindOk(string? kind) => Kinds.Any(k => k.Code == kind);

    public static bool ChannelOk(string? channel) => Channels.Any(c => c.Code == channel);

    public static bool IsDocKind(string? kind) => kind is "INVOICE" or "ORDER_READY";

    public Task<string> OpenProblemAsync(int employeeId) => permissions.OpenProblemAsync(employeeId, Form);

    public Task<bool> CanSettingsAsync(int employeeId) => permissions.HasPermissionAsync(employeeId, "SETTINGS");

    // ------------------------------------------------------------------ the rules

    /// <summary>MsgCountryCode: SA 966, EG 20.</summary>
    public static string CountryCode(string? country) => CountryRules.Normalize(country) == "EG" ? "20" : "966";

    /// <summary>MsgPhone: the international number of a mobile, digits only, or "".</summary>
    public static string Phone(string? raw, string countryCode)
    {
        string s = (raw ?? "").Trim();
        var digits = new StringBuilder();
        foreach (char ch in s)
        {
            if (ch is >= '0' and <= '9')
            {
                digits.Append(ch);
            }
            else if (ch is >= '\u0660' and <= '\u0669')
            {
                digits.Append((char)(ch - '\u0660' + '0'));
            }
            else if (ch is >= '\u06F0' and <= '\u06F9')
            {
                digits.Append((char)(ch - '\u06F0' + '0'));
            }
        }
        string d = digits.ToString();
        if (s.StartsWith('+'))
        {
            // already international
        }
        else if (d.StartsWith("00", StringComparison.Ordinal))
        {
            d = d[2..];
        }
        else if (d.StartsWith(countryCode, StringComparison.Ordinal))
        {
            // already with the country code
        }
        else if (d.StartsWith('0'))
        {
            d = countryCode + d[1..];
        }
        else if (d.Length > 0)
        {
            d = countryCode + d;
        }
        return d.Length is < 9 or > 15 ? "" : d;
    }

    /// <summary>MsgCustomerPhone: the mobile, else the phone.</summary>
    public static string CustomerPhone(string? mobile, string? phone, string countryCode) =>
        Phone(mobile, countryCode) is { Length: > 0 } m ? m : Phone(phone, countryCode);

    /// <summary>MsgRender.</summary>
    public static string Render(string template, string customer, string store, string number, string date, string amount, string balance,
                                string currency) =>
        template.Replace("{CUSTOMER}", customer).Replace("{STORE}", store).Replace("{NUMBER}", number).Replace("{DATE}", date)
                .Replace("{AMOUNT}", amount).Replace("{BALANCE}", balance).Replace("{CURRENCY}", currency).Trim();

    /// <summary>ZatcaAmount: two decimals with a point.</summary>
    public static string Amount(decimal x) => Math.Round(x, 2, MidpointRounding.AwayFromZero).ToString("0.00", CultureInfo.InvariantCulture);

    public static string DateText(DateTime d) => d.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture);

    /// <summary>MsgCurrencyWord.</summary>
    public static string CurrencyWord(string? code) => code switch
    {
        "EGP" => "جنيه",
        "SAR" => "ريال",
        _ => code ?? "",
    };

    /// <summary>modEtaReceipt.EtaUrlEncode: UTF-8, the unreserved characters kept, the rest %XX.</summary>
    public static string UrlEncode(string? value)
    {
        var sb = new StringBuilder();
        foreach (byte b in Encoding.UTF8.GetBytes(value ?? ""))
        {
            char c = (char)b;
            if (c is (>= '0' and <= '9') or (>= 'A' and <= 'Z') or (>= 'a' and <= 'z') or '-' or '.' or '_' or '~')
            {
                sb.Append(c);
            }
            else
            {
                sb.Append('%').Append(b.ToString("X2", CultureInfo.InvariantCulture));
            }
        }
        return sb.ToString();
    }

    /// <summary>modHttp.JsonEscape.</summary>
    public static string JsonEscape(string? text)
    {
        var sb = new StringBuilder();
        foreach (char ch in text ?? "")
        {
            switch (ch)
            {
                case '"': sb.Append("\\\""); break;
                case '\\': sb.Append("\\\\"); break;
                case '\n': sb.Append("\\n"); break;
                case '\r': sb.Append("\\r"); break;
                case '\t': sb.Append("\\t"); break;
                default:
                    if (ch < ' ')
                    {
                        sb.Append("\\u").Append(((int)ch).ToString("x4", CultureInfo.InvariantCulture));
                    }
                    else
                    {
                        sb.Append(ch);
                    }
                    break;
            }
        }
        return sb.ToString();
    }

    private static string Fill(string template, string phone, string text, string sender, bool json)
    {
        Func<string, string> esc = json ? JsonEscape : UrlEncode;
        return template.Replace("{PHONE}", esc(phone)).Replace("{TEXT}", esc(text)).Replace("{SENDER}", esc(sender));
    }

    /// <summary>MsgGatewayRequest: GET without a body; a body starting with { is JSON, else a form; the key in Authorization (Bearer,
    /// or as written when it holds a space).</summary>
    public static GatewayRequest Request(string? url, string? body, string? token, string? sender, string phone, string text)
    {
        string fullUrl = Fill((url ?? "").Trim(), phone, text, sender ?? "", false);
        var headers = new List<(string, string)>();
        string tok = (token ?? "").Trim();
        if (tok.Length > 0)
        {
            headers.Add(("Authorization", tok.Contains(' ') ? tok : "Bearer " + tok));
        }
        string bt = (body ?? "").Trim();
        if (bt.Length == 0)
        {
            return new GatewayRequest("GET", fullUrl, headers, "");
        }
        if (bt.StartsWith('{'))
        {
            headers.Add(("Content-Type", "application/json; charset=utf-8"));
            return new GatewayRequest("POST", fullUrl, headers, Fill(bt, phone, text, sender ?? "", true));
        }
        headers.Add(("Content-Type", "application/x-www-form-urlencoded"));
        return new GatewayRequest("POST", fullUrl, headers, Fill(bt, phone, text, sender ?? "", false));
    }

    public static string WhatsAppLink(string phone, string text) => "https://wa.me/" + phone + "?text=" + UrlEncode(text);

    /// <summary>MsgFailureText.</summary>
    public static string FailureText(int status, string? reply, string network)
    {
        string s = network.Length > 0 ? network : "HTTP " + status.ToString(CultureInfo.InvariantCulture) + ": " + (reply ?? "").Trim();
        return s.Length > 255 ? s[..255] : s;
    }

    private static bool HttpsOk(string? url)
    {
        string u = (url ?? "").Trim();
        return u.Length == 0 || u.StartsWith("https://", StringComparison.OrdinalIgnoreCase);
    }

    // ------------------------------------------------------------------ the checks

    private static async Task<int?> DocCustomerAsync(RetailDbContext db, string kind, int docId) => kind switch
    {
        "INVOICE" => await db.SalesInvoices.Where(x => x.SalesInvoiceID == docId).Select(x => (int?)x.CustomerID).FirstOrDefaultAsync(),
        "ORDER_READY" => await db.SalesOrders.Where(x => x.SalesOrderID == docId).Select(x => (int?)x.CustomerID).FirstOrDefaultAsync(),
        _ => null,
    };

    private static async Task<string> PhoneOfAsync(RetailDbContext db, int customerId)
    {
        var c = await db.Customers.AsNoTracking().Where(x => x.CustomerID == customerId).Select(x => new { x.Mobile, x.Phone }).FirstOrDefaultAsync();
        return c is null ? "" : CustomerPhone(c.Mobile, c.Phone, CountryCode(await SettingsReader.CountryAsync(db)));
    }

    /// <summary>modMessages.MessageQueueProblem, in its order. For an invoice or an order the customer is the document's.</summary>
    public async Task<string> QueueProblemAsync(int employeeId, string? kind, string? channel, int docId, int customerId, string? text)
    {
        if (!await permissions.HasPermissionAsync(employeeId, "MESSAGES"))
        {
            return NoPermission;
        }
        if (!KindOk(kind))
        {
            return "اختر نوع الرسالة.";
        }
        if (!ChannelOk(channel))
        {
            return "اختر قناة الإرسال: رسالة نصية أو واتساب.";
        }
        await using var db = await factory.CreateDbContextAsync();
        if (IsDocKind(kind))
        {
            if (docId <= 0)
            {
                return "اختر المستند.";
            }
            int? cust = await DocCustomerAsync(db, kind!, docId);
            if (cust is null)
            {
                return "المستند غير موجود.";
            }
            if (kind == "ORDER_READY")
            {
                string st = await db.SalesOrders.Where(x => x.SalesOrderID == docId).Select(x => x.Status).FirstOrDefaultAsync() ?? "";
                if (!ReadyStatuses.Contains(st))
                {
                    return "الطلبية ليست جاهزة: يُرسل الإشعار بعد اعتمادها وقبل تسليمها كاملة.";
                }
            }
            customerId = cust.Value;
        }
        else
        {
            if (customerId <= 0)
            {
                return "اختر العميل.";
            }
            if (!await db.Customers.AnyAsync(x => x.CustomerID == customerId))
            {
                return "العميل غير موجود.";
            }
        }
        if (kind == "REMINDER" && await db.Customers.Where(x => x.CustomerID == customerId).Select(x => x.CurrentBalance).FirstAsync() <= 0)
        {
            return "لا يوجد رصيد مستحق على العميل.";
        }
        if (kind == "CUSTOM")
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                return "اكتب نص الرسالة.";
            }
            if (text.Trim().Length > MaxCustom)
            {
                return "نص الرسالة أطول من 500 حرف.";
            }
        }
        if ((await PhoneOfAsync(db, customerId)).Length == 0)
        {
            return "رقم جوال العميل غير صحيح أو فارغ.";
        }
        if (kind != "CUSTOM")
        {
            int doc = IsDocKind(kind) ? docId : 0;
            if (await db.Messages.AnyAsync(m => m.Status == "PENDING" && m.MessageKind == kind && m.Channel == channel &&
                                                m.CustomerID == customerId && (m.DocID ?? 0) == doc))
            {
                return "توجد رسالة مثلها للعميل نفسه بانتظار الإرسال.";
            }
        }
        return "";
    }

    /// <summary>modMessages.MessageSendProblem, in its order.</summary>
    public async Task<string> SendProblemAsync(int employeeId, int messageId)
    {
        if (!await permissions.HasPermissionAsync(employeeId, "MESSAGES"))
        {
            return NoPermission;
        }
        await using var db = await factory.CreateDbContextAsync();
        var m = await db.Messages.AsNoTracking().Where(x => x.MessageID == messageId).Select(x => new { x.Status, x.Channel }).FirstOrDefaultAsync();
        if (m is null)
        {
            return NotFound;
        }
        var s = await SettingsReader.ReadAsync(db);
        if (m.Status != "PENDING" && m.Status != "FAILED")
        {
            return "أُرسلت هذه الرسالة أو أُلغيت.";
        }
        if (m.Channel == "SMS" && string.IsNullOrWhiteSpace(s.MsgSmsUrl))
        {
            return "لم تُضبط بوابة الرسائل النصية: من إعدادات الرسائل.";
        }
        if (m.Channel == "WHATSAPP" && s.MsgWaMode == "API" && string.IsNullOrWhiteSpace(s.MsgWaUrl))
        {
            return "لم تُضبط بوابة واتساب: من إعدادات الرسائل.";
        }
        return "";
    }

    /// <summary>modMessages.MessageCancelProblem, in its order.</summary>
    public async Task<string> CancelProblemAsync(int employeeId, int messageId)
    {
        if (!await permissions.HasPermissionAsync(employeeId, "MESSAGES"))
        {
            return NoPermission;
        }
        await using var db = await factory.CreateDbContextAsync();
        string? st = await db.Messages.Where(x => x.MessageID == messageId).Select(x => x.Status).FirstOrDefaultAsync();
        if (st is null)
        {
            return NotFound;
        }
        if (st != "PENDING" && st != "FAILED")
        {
            return "تُلغى الرسالة قبل إرسالها فقط.";
        }
        return "";
    }

    /// <summary>modMessages.MessageSettingsProblem, in its order.</summary>
    public async Task<string> SettingsProblemAsync(int employeeId, string? waMode, string? smsUrl, string? waUrl)
    {
        if (!await permissions.HasPermissionAsync(employeeId, "SETTINGS"))
        {
            return NoSettings;
        }
        if (waMode is not ("LINK" or "API"))
        {
            return "اختر طريقة واتساب: رابط المحادثة أو بوابة.";
        }
        if (!HttpsOk(smsUrl) || !HttpsOk(waUrl))
        {
            return "عنوان البوابة يبدأ بـ https://";
        }
        return "";
    }

    /// <summary>modMessages.MessageTemplateProblem, in its order.</summary>
    public async Task<string> TemplateProblemAsync(int employeeId, string? kind, string? text)
    {
        if (!await permissions.HasPermissionAsync(employeeId, "SETTINGS"))
        {
            return NoSettings;
        }
        if (kind is null || !TemplateKinds.Contains(kind))
        {
            return "اختر نوع الرسالة.";
        }
        if (string.IsNullOrWhiteSpace(text))
        {
            return "اكتب نص الرسالة.";
        }
        if (text.Trim().Length > MaxTemplate)
        {
            return "نص القالب أطول من 255 حرفًا.";
        }
        return "";
    }

    // ------------------------------------------------------------------ what the screen reads

    /// <summary>MessageRecordRows: the invoices (newest first), the ready orders, or the customers (owing ones for a reminder).</summary>
    public async Task<List<MessageChoice>> RecordsAsync(string kind, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var customers = (await db.Customers.AsNoTracking()
                .Select(x => new { x.CustomerID, x.CustomerName, x.CustomerNameEn, x.IsSystem, x.IsActive, x.CurrentBalance, x.Mobile })
                .ToListAsync())
            .ToDictionary(x => x.CustomerID);
        string NameOfCustomer(int id) => customers.TryGetValue(id, out var c) ? SalesService.Name(c.CustomerName, c.CustomerNameEn, english) : "";
        switch (kind)
        {
            case "INVOICE":
                var invoices = await db.SalesInvoices.AsNoTracking().OrderByDescending(x => x.SalesInvoiceID)
                    .Select(x => new { x.SalesInvoiceID, x.InvoiceNumber, x.CustomerID }).ToListAsync();
                return invoices.Where(i => customers.TryGetValue(i.CustomerID, out var c) && !c.IsSystem)
                    .Select(i => new MessageChoice(i.SalesInvoiceID, i.InvoiceNumber, NameOfCustomer(i.CustomerID))).ToList();
            case "ORDER_READY":
                var orders = await db.SalesOrders.AsNoTracking().Where(x => ReadyStatuses.Contains(x.Status)).OrderByDescending(x => x.SalesOrderID)
                    .Select(x => new { x.SalesOrderID, x.OrderNumber, x.CustomerID }).ToListAsync();
                return orders.Select(o => new MessageChoice(o.SalesOrderID, o.OrderNumber, NameOfCustomer(o.CustomerID))).ToList();
            case "REMINDER":
                return customers.Values.Where(c => c.IsActive && !c.IsSystem && c.CurrentBalance > 0).OrderByDescending(c => c.CurrentBalance)
                    .Select(c => new MessageChoice(c.CustomerID, NameOfCustomer(c.CustomerID), Amount(c.CurrentBalance))).ToList();
            default:
                return customers.Values.Where(c => c.IsActive && !c.IsSystem)
                    .Select(c => new MessageChoice(c.CustomerID, NameOfCustomer(c.CustomerID), c.Mobile ?? "")).OrderBy(c => c.Text).ToList();
        }
    }

    /// <summary>MessageListQuery, the newest first, of one status or all.</summary>
    public async Task<List<MessageRow>> ListAsync(string? status, bool english, int take = 1000)
    {
        await using var db = await factory.CreateDbContextAsync();
        var q = db.Messages.AsNoTracking();
        if (!string.IsNullOrEmpty(status))
        {
            q = q.Where(m => m.Status == status);
        }
        var rows = await (from m in q
                          join c in db.Customers on m.CustomerID equals c.CustomerID
                          join e in db.Employees on m.CreatedBy equals e.EmployeeID
                          orderby m.MessageID descending
                          select new { m, c.CustomerName, c.CustomerNameEn, e.EmployeeName }).Take(take).ToListAsync();
        return rows.Select(r => new MessageRow(r.m.MessageID, r.m.MessageKind, r.m.Channel, r.m.CustomerID,
                                               SalesService.Name(r.CustomerName, r.CustomerNameEn, english), r.m.DocID, r.m.DocNumber, r.m.Phone,
                                               r.m.MessageText ?? "", r.m.Status, r.m.Attempts, r.m.LastError, r.EmployeeName, r.m.CreatedAt,
                                               r.m.SentAt)).ToList();
    }

    /// <summary>The counts by status (lblTotal).</summary>
    public async Task<Dictionary<string, int>> CountsAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        return await db.Messages.AsNoTracking().GroupBy(m => m.Status).Select(g => new { g.Key, N = g.Count() }).ToDictionaryAsync(x => x.Key, x => x.N);
    }

    /// <summary>MessageTextFor: the final text of a message from the template of its kind.</summary>
    public async Task<string> TextForAsync(string kind, int docId, int customerId, string? text)
    {
        await using var db = await factory.CreateDbContextAsync();
        return await TextForAsync(db, kind, docId, customerId, text);
    }

    private static async Task<string> TextForAsync(RetailDbContext db, string kind, int docId, int customerId, string? text)
    {
        var s = await SettingsReader.ReadAsync(db);
        var c = await db.Customers.AsNoTracking().Where(x => x.CustomerID == customerId).Select(x => new { x.CustomerName, x.CurrentBalance })
            .FirstOrDefaultAsync();
        string tpl = kind == "CUSTOM"
            ? (text ?? "").Trim()
            : await db.MessageTemplates.Where(t => t.MessageKind == kind).Select(t => t.TemplateText).FirstOrDefaultAsync() ?? "";
        string num = "", date = "", amount = "";
        if (kind == "INVOICE")
        {
            var i = await db.SalesInvoices.AsNoTracking().Where(x => x.SalesInvoiceID == docId)
                .Select(x => new { x.InvoiceNumber, x.InvoiceDate, x.TotalAmount }).FirstOrDefaultAsync();
            if (i is not null)
            {
                (num, date, amount) = (i.InvoiceNumber, DateText(i.InvoiceDate), Amount(i.TotalAmount));
            }
        }
        else if (kind == "ORDER_READY")
        {
            var o = await db.SalesOrders.AsNoTracking().Where(x => x.SalesOrderID == docId).Select(x => new { x.OrderNumber, x.OrderDate })
                .FirstOrDefaultAsync();
            if (o is not null)
            {
                (num, date) = (o.OrderNumber, DateText(o.OrderDate));
            }
        }
        return Render(tpl, c?.CustomerName ?? "", s.StoreName ?? "", num, date, amount, Amount(c?.CurrentBalance ?? 0), CurrencyWord(s.CurrencyCode));
    }

    /// <summary>What the page shows before adding: the number and the text, or why it cannot be added.</summary>
    public async Task<(string Problem, string Phone, string Text)> PreviewAsync(int employeeId, string? kind, string? channel, int docId,
                                                                                int customerId, string? text)
    {
        string problem = await QueueProblemAsync(employeeId, kind, channel, docId, customerId, text);
        if (problem.Length > 0)
        {
            return (problem, "", "");
        }
        await using var db = await factory.CreateDbContextAsync();
        int cust = IsDocKind(kind) ? (await DocCustomerAsync(db, kind!, docId))!.Value : customerId;
        return ("", await PhoneOfAsync(db, cust), await TextForAsync(db, kind!, IsDocKind(kind) ? docId : 0, cust, text));
    }

    /// <summary>The settings without the keys, and the three templates.</summary>
    public async Task<MessageSettingsView> SettingsAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        var s = await SettingsReader.ReadAsync(db);
        var templates = await db.MessageTemplates.AsNoTracking().ToDictionaryAsync(t => t.MessageKind, t => t.TemplateText);
        return new MessageSettingsView(s.MsgSmsUrl, s.MsgSmsBody, s.MsgSmsSender, !string.IsNullOrEmpty(s.MsgSmsToken), s.MsgWaMode, s.MsgWaUrl,
                                       s.MsgWaBody, !string.IsNullOrEmpty(s.MsgWaToken), templates);
    }

    // ------------------------------------------------------------------ the work

    private static string? Cut(string? value, int max)
    {
        string v = (value ?? "").Trim();
        return v.Length == 0 ? null : v.Length > max ? v[..max] : v;
    }

    /// <summary>modMessages.QueueMessage: the checks, then the row with its final text and number; MESSAGE_QUEUE in the log.</summary>
    public async Task<StockResult> QueueAsync(ActingUser user, string? kind, string? channel, int docId, int customerId, string? text)
    {
        string msg = await QueueProblemAsync(user.EmployeeID, kind, channel, docId, customerId, text);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        int cust = customerId;
        string? number = null;
        if (IsDocKind(kind))
        {
            cust = (await DocCustomerAsync(db, kind!, docId))!.Value;
            number = kind == "INVOICE"
                ? await db.SalesInvoices.Where(x => x.SalesInvoiceID == docId).Select(x => x.InvoiceNumber).FirstOrDefaultAsync()
                : await db.SalesOrders.Where(x => x.SalesOrderID == docId).Select(x => x.OrderNumber).FirstOrDefaultAsync();
        }
        var m = new Messages
        {
            MessageKind = kind!, Channel = channel!, CustomerID = cust, DocID = IsDocKind(kind) ? docId : null, DocNumber = Cut(number, 30),
            Phone = await PhoneOfAsync(db, cust), MessageText = await TextForAsync(db, kind!, IsDocKind(kind) ? docId : 0, cust, text),
            Status = "PENDING", Attempts = 0, CreatedBy = user.EmployeeID, CreatedAt = DateTime.Now,
        };
        db.Messages.Add(m);
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "MESSAGE_QUEUE", "Messages", m.MessageID.ToString(CultureInfo.InvariantCulture),
                        kind + " " + channel + " " + cust.ToString(CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", m.MessageID);
    }

    /// <summary>modMessages.QueueReminders: a reminder to every active customer owing at least minBalance, the largest first.</summary>
    public async Task<MessageBatchResult> QueueRemindersAsync(ActingUser user, string? channel, decimal? minBalance)
    {
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "MESSAGES"))
        {
            return new MessageBatchResult(NoPermission, 0, 0, 0);
        }
        if (!ChannelOk(channel))
        {
            return new MessageBatchResult("اختر قناة الإرسال: رسالة نصية أو واتساب.", 0, 0, 0);
        }
        decimal least = Math.Max(0.01m, minBalance ?? 0);
        List<int> ids;
        await using (var db = await factory.CreateDbContextAsync())
        {
            ids = await db.Customers.AsNoTracking().Where(c => c.IsActive && !c.IsSystem && c.CurrentBalance >= least)
                .OrderByDescending(c => c.CurrentBalance).ThenBy(c => c.CustomerID).Select(c => c.CustomerID).ToListAsync();
        }
        int queued = 0, skipped = 0;
        foreach (int id in ids)
        {
            if ((await QueueAsync(user, "REMINDER", channel, 0, id, null)).Status == SaveStatus.Saved)
            {
                queued++;
            }
            else
            {
                skipped++;
            }
        }
        return new MessageBatchResult("", queued, 0, skipped);
    }

    private async Task MarkAsync(ActingUser user, int messageId, bool sent, string error)
    {
        await using var db = await factory.CreateDbContextAsync();
        var m = await db.Messages.FirstAsync(x => x.MessageID == messageId);
        m.Attempts++;
        if (sent)
        {
            (m.Status, m.LastError, m.SentAt, m.SentBy) = ("SENT", null, DateTime.Now, user.EmployeeID);
        }
        else
        {
            (m.Status, m.LastError) = ("FAILED", error);
        }
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, sent ? "MESSAGE_SEND" : "MESSAGE_FAIL", "Messages", messageId.ToString(CultureInfo.InvariantCulture),
                        sent ? "" : error.Length > 200 ? error[..200] : error);
        await db.SaveChangesAsync();
    }

    /// <summary>modMessages.SendMessage: WhatsApp by link gives the chat to open and counts it sent; a gateway answering 2xx = SENT,
    /// else FAILED with the error ("فشل الإرسال: ..."), sent again later.</summary>
    public async Task<MessageSendResult> SendAsync(ActingUser user, int messageId)
    {
        string msg = await SendProblemAsync(user.EmployeeID, messageId);
        if (msg.Length > 0)
        {
            return new MessageSendResult(SaveStatus.Refused, msg);
        }
        Settings s;
        Messages m;
        await using (var db = await factory.CreateDbContextAsync())
        {
            s = await SettingsReader.ReadAsync(db);
            m = await db.Messages.AsNoTracking().FirstAsync(x => x.MessageID == messageId);
        }
        string text = m.MessageText ?? "";
        if (m.Channel == "WHATSAPP" && s.MsgWaMode != "API")
        {
            await MarkAsync(user, messageId, true, "");
            return new MessageSendResult(SaveStatus.Saved, "", WhatsAppLink(m.Phone, text));
        }
        bool sms = m.Channel == "SMS";
        var req = Request(sms ? s.MsgSmsUrl : s.MsgWaUrl, sms ? s.MsgSmsBody : s.MsgWaBody, sms ? s.MsgSmsToken : s.MsgWaToken, s.MsgSmsSender,
                          m.Phone, text);
        int status = 0;
        string reply = "", network = "";
        try
        {
            using var request = new HttpRequestMessage(new HttpMethod(req.Method), req.Url);
            string contentType = "";
            foreach (var (name, value) in req.Headers)
            {
                if (name == "Content-Type")
                {
                    contentType = value;
                }
                else
                {
                    request.Headers.TryAddWithoutValidation(name, value);
                }
            }
            if (req.Method == "POST")
            {
                request.Content = new StringContent(req.Body, Encoding.UTF8);
                request.Content.Headers.Remove("Content-Type");
                request.Content.Headers.TryAddWithoutValidation("Content-Type", contentType);
            }
            using var response = await Http.SendAsync(request);
            status = (int)response.StatusCode;
            reply = await response.Content.ReadAsStringAsync();
        }
        catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException or InvalidOperationException or UriFormatException)
        {
            network = "تعذّر الاتصال بالمنظومة: " + ex.Message;
        }
        if (network.Length == 0 && status is >= 200 and <= 299)
        {
            await MarkAsync(user, messageId, true, "");
            return new MessageSendResult(SaveStatus.Saved, "");
        }
        string error = FailureText(status, reply, network);
        await MarkAsync(user, messageId, false, error);
        return new MessageSendResult(SaveStatus.Refused, "فشل الإرسال:" + " " + error);
    }

    /// <summary>modMessages.SendPendingMessages: every message waiting through a gateway, the oldest first; WhatsApp by link waits.</summary>
    public async Task<MessageBatchResult> SendPendingAsync(ActingUser user)
    {
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "MESSAGES"))
        {
            return new MessageBatchResult(NoPermission, 0, 0, 0);
        }
        List<(int Id, string Channel)> rows;
        bool waLink;
        await using (var db = await factory.CreateDbContextAsync())
        {
            waLink = (await SettingsReader.ReadAsync(db)).MsgWaMode != "API";
            rows = (await db.Messages.AsNoTracking().Where(m => m.Status == "PENDING").OrderBy(m => m.MessageID)
                .Select(m => new { m.MessageID, m.Channel }).ToListAsync()).Select(m => (m.MessageID, m.Channel)).ToList();
        }
        int sent = 0, failed = 0, waiting = 0;
        foreach (var (id, channel) in rows)
        {
            if (channel == "WHATSAPP" && waLink)
            {
                waiting++;
            }
            else if ((await SendProblemAsync(user.EmployeeID, id)).Length > 0)
            {
                waiting++;
            }
            else if ((await SendAsync(user, id)).Status == SaveStatus.Saved)
            {
                sent++;
            }
            else
            {
                failed++;
            }
        }
        return new MessageBatchResult("", sent, failed, waiting);
    }

    /// <summary>modMessages.CancelMessage: MESSAGE_CANCEL in the log.</summary>
    public async Task<StockResult> CancelAsync(ActingUser user, int messageId)
    {
        string msg = await CancelProblemAsync(user.EmployeeID, messageId);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var m = await db.Messages.FirstAsync(x => x.MessageID == messageId);
        m.Status = "CANCELLED";
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "MESSAGE_CANCEL", "Messages", messageId.ToString(CultureInfo.InvariantCulture), "");
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", messageId);
    }

    /// <summary>modMessages.SaveMessageSettings: MESSAGE_SETTINGS in the audit trail (the keys only as changed). An empty key keeps the
    /// saved one.</summary>
    public async Task<StockResult> SaveSettingsAsync(ActingUser user, MessageSettingsInput input)
    {
        string msg = await SettingsProblemAsync(user.EmployeeID, input.WaMode, input.SmsUrl, input.WaUrl);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var s = await db.Settings.FirstAsync(x => x.SettingID == 1);
        var before = Audit.Snapshot("Settings", s);
        string? oldSms = s.MsgSmsToken, oldWa = s.MsgWaToken;
        await using var tx = await db.Database.BeginTransactionAsync();
        s.MsgSmsUrl = Cut(input.SmsUrl, 255);
        s.MsgSmsBody = Cut(input.SmsBody, 255);
        s.MsgSmsSender = Cut(input.SmsSender, 30);
        s.MsgWaMode = input.WaMode!;
        s.MsgWaUrl = Cut(input.WaUrl, 255);
        s.MsgWaBody = Cut(input.WaBody, 255);
        if (Cut(input.SmsToken, 255) is { } smsToken)
        {
            s.MsgSmsToken = smsToken;
        }
        if (Cut(input.WaToken, 255) is { } waToken)
        {
            s.MsgWaToken = waToken;
        }
        await db.SaveChangesAsync();
        var after = Audit.Snapshot("Settings", s);
        var changes = before.Zip(after).Where(x => !Audit.SameValue(x.First.Value, x.Second.Value))
            .Select(x => new AuditChange(x.First.Field, x.First.Caption, Audit.ValueText(x.First.Value), Audit.ValueText(x.Second.Value)))
            .ToList();
        if (s.MsgSmsToken != oldSms)
        {
            changes.Add(new AuditChange("MsgSmsToken", "مفتاح بوابة الرسائل النصية", "", "(تغيّرت)"));
        }
        if (s.MsgWaToken != oldWa)
        {
            changes.Add(new AuditChange("MsgWaToken", "مفتاح بوابة واتساب", "", "(تغيّرت)"));
        }
        await Audit.WriteAsync(db, user, "MESSAGE_SETTINGS", "Settings", "1", Audit.Label(after.Select(a => (a.Field, a.Value))), changes);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", 1);
    }

    /// <summary>modMessages.SaveMessageTemplate: MESSAGE_TEMPLATE in the log when the text changed.</summary>
    public async Task<StockResult> SaveTemplateAsync(ActingUser user, string? kind, string? text)
    {
        string msg = await TemplateProblemAsync(user.EmployeeID, kind, text);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var t = await db.MessageTemplates.FirstOrDefaultAsync(x => x.MessageKind == kind);
        string value = text!.Trim();
        if (t is null)
        {
            t = new MessageTemplates { MessageKind = kind!, TemplateText = value };
            db.MessageTemplates.Add(t);
        }
        else if (t.TemplateText == value)
        {
            return new StockResult(SaveStatus.Saved, "");
        }
        t.TemplateText = value;
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "MESSAGE_TEMPLATE", "MessageTemplates", kind!, value.Length > 200 ? value[..200] : value);
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "");
    }
}
