using System.Globalization;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;

namespace RetailStore.Data.Services;

/// <summary>A row of AttachmentListQuery, without the content of the file.</summary>
public sealed record AttachmentRow(int AttachmentID, string DocType, int DocID, string? DocLabel, string FileName, string FileExt,
                                   int FileSize, string? Description, int CreatedBy, string CreatorName, DateTime CreatedAt)
{
    public decimal SizeKB => Math.Round(FileSize / 1024m, 1, MidpointRounding.AwayFromZero);
}

/// <summary>A record a file can be attached to (cboRecord of frmAttachments): its id and its number or name.</summary>
public sealed record AttachRecordChoice(int Id, string Text);

/// <summary>The content of an attachment, to download or open.</summary>
public sealed record AttachmentFile(string FileName, string ContentType, byte[] Content);

/// <summary>The attachments of one record: its files, their count and total size, and the largest file allowed.</summary>
public sealed record AttachmentSummary(int Count, long TotalBytes, int MaxKB);

/// <summary>Attachments (modAttachments, docs/126, module 17 of docs/69) on the web: the same checks, their order and their Arabic
/// messages, the same rows. A file - the picture of a supplier invoice, a contract, a cheque - is kept inside the database
/// (Attachments.FileData, the bytes in Base64 without line breaks) for one record of a kind (Kinds); DocNumber keeps the number of
/// the document on the day. Adding, opening and deleting need ATTACHMENTS; a file of another user is deleted with SETTINGS; the
/// largest file (Settings.AttachMaxKB) is changed with SETTINGS. The audit never copies the content (Audit.SkippedFields).</summary>
public sealed class AttachmentService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions)
{
    public const string Form = "frmAttachments";
    public const int MinKB = 10, MaxKB = 10240;

    /// <summary>The kinds, as attachment_reference.KINDS: code, caption, table, key, number field (null = a party by name).</summary>
    public static readonly (string Code, string Caption, string Table, string Key, string? Number)[] Kinds =
    [
        ("PURCHASE", "فاتورة شراء", "PurchaseInvoices", "PurchaseInvoiceID", "InvoiceNumber"),
        ("SALE", "فاتورة بيع", "SalesInvoices", "SalesInvoiceID", "InvoiceNumber"),
        ("PURCHASE_ORDER", "أمر شراء", "PurchaseOrders", "PurchaseOrderID", "OrderNumber"),
        ("EXPENSE", "مصروف", "Expenses", "ExpenseID", "ExpenseNumber"),
        ("CASH_VOUCHER", "سند نقدية", "CashVouchers", "CashVoucherID", "VoucherNumber"),
        ("CHEQUE", "شيك", "Cheques", "ChequeID", "ChequeRef"),
        ("MANUAL_ENTRY", "قيد يدوي", "ManualEntries", "ManualEntryID", "EntryNumber"),
        ("ASSET", "أصل ثابت", "FixedAssets", "AssetID", "AssetCode"),
        ("CONTRACT", "عقد موظف", "EmployeeContracts", "ContractID", "ContractNumber"),
        ("EMPLOYEE", "موظف", "Employees", "EmployeeID", null),
        ("CUSTOMER", "عميل", "Customers", "CustomerID", null),
        ("SUPPLIER", "مورد", "Suppliers", "SupplierID", null),
    ];

    public static readonly string[] Extensions =
        ["pdf", "jpg", "jpeg", "png", "gif", "bmp", "tif", "tiff", "webp", "heic", "doc", "docx", "xls", "xlsx", "csv", "txt", "rtf", "odt", "ods"];

    private static readonly Dictionary<string, string> ContentTypes = new()
    {
        ["pdf"] = "application/pdf", ["jpg"] = "image/jpeg", ["jpeg"] = "image/jpeg", ["png"] = "image/png", ["gif"] = "image/gif",
        ["bmp"] = "image/bmp", ["tif"] = "image/tiff", ["tiff"] = "image/tiff", ["webp"] = "image/webp", ["heic"] = "image/heic",
        ["doc"] = "application/msword",
        ["docx"] = "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        ["xls"] = "application/vnd.ms-excel",
        ["xlsx"] = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        ["csv"] = "text/csv", ["txt"] = "text/plain", ["rtf"] = "application/rtf",
        ["odt"] = "application/vnd.oasis.opendocument.text", ["ods"] = "application/vnd.oasis.opendocument.spreadsheet",
    };

    private const string NoPermission = "ليست لديك صلاحية المرفقات.";
    private const string NotFound = "المرفق غير موجود.";

    public Task<string> OpenProblemAsync(int employeeId) => permissions.OpenProblemAsync(employeeId, Form);

    public Task<bool> CanSettingsAsync(int employeeId) => permissions.HasPermissionAsync(employeeId, "SETTINGS");

    // ------------------------------------------------------------------ the rules

    public static bool KindOk(string? kind) => Kinds.Any(k => k.Code == kind);

    public static string KindName(string kind) => Kinds.FirstOrDefault(k => k.Code == kind).Caption ?? kind;

    /// <summary>AttachFileName: the name without its folder, at most 255 characters with its extension kept.</summary>
    public static string FileNameOf(string? path)
    {
        string name = (path ?? "").Trim();
        int p = name.Replace('/', '\\').LastIndexOf('\\');
        if (p >= 0)
        {
            name = name[(p + 1)..].Trim();
        }
        if (name.Length > 255)
        {
            string ext = Extension(name);
            name = ext.Length > 0 ? name[..(255 - ext.Length - 1)] + "." + ext : name[..255];
        }
        return name;
    }

    /// <summary>AttachExtension: the extension in lower case without its dot; "" when none.</summary>
    public static string Extension(string name)
    {
        int dot = name.LastIndexOf('.');
        return dot <= 0 || dot == name.Length - 1 ? "" : name[(dot + 1)..].ToLowerInvariant();
    }

    public static bool ExtensionOk(string name) => Extensions.Contains(Extension(name));

    public static string ContentTypeOf(string name) => ContentTypes.GetValueOrDefault(Extension(name), "application/octet-stream");

    public static string SizeMessage(int maxKb) =>
        "حجم الملف أكبر من الحد المسموح:" + " " + maxKb.ToString(CultureInfo.InvariantCulture) + " " + "كيلوبايت.";

    private static async Task<bool> RecordExistsAsync(RetailDbContext db, string kind, int id) => kind switch
    {
        "PURCHASE" => await db.PurchaseInvoices.AnyAsync(x => x.PurchaseInvoiceID == id),
        "SALE" => await db.SalesInvoices.AnyAsync(x => x.SalesInvoiceID == id),
        "PURCHASE_ORDER" => await db.PurchaseOrders.AnyAsync(x => x.PurchaseOrderID == id),
        "EXPENSE" => await db.Expenses.AnyAsync(x => x.ExpenseID == id),
        "CASH_VOUCHER" => await db.CashVouchers.AnyAsync(x => x.CashVoucherID == id),
        "CHEQUE" => await db.Cheques.AnyAsync(x => x.ChequeID == id),
        "MANUAL_ENTRY" => await db.ManualEntries.AnyAsync(x => x.ManualEntryID == id),
        "ASSET" => await db.FixedAssets.AnyAsync(x => x.AssetID == id),
        "CONTRACT" => await db.EmployeeContracts.AnyAsync(x => x.ContractID == id),
        "EMPLOYEE" => await db.Employees.AnyAsync(x => x.EmployeeID == id),
        "CUSTOMER" => await db.Customers.AnyAsync(x => x.CustomerID == id),
        "SUPPLIER" => await db.Suppliers.AnyAsync(x => x.SupplierID == id),
        _ => false,
    };

    private static async Task<string?> NumberOfAsync(RetailDbContext db, string kind, int id) => kind switch
    {
        "PURCHASE" => await db.PurchaseInvoices.Where(x => x.PurchaseInvoiceID == id).Select(x => x.InvoiceNumber).FirstOrDefaultAsync(),
        "SALE" => await db.SalesInvoices.Where(x => x.SalesInvoiceID == id).Select(x => x.InvoiceNumber).FirstOrDefaultAsync(),
        "PURCHASE_ORDER" => await db.PurchaseOrders.Where(x => x.PurchaseOrderID == id).Select(x => x.OrderNumber).FirstOrDefaultAsync(),
        "EXPENSE" => await db.Expenses.Where(x => x.ExpenseID == id).Select(x => x.ExpenseNumber).FirstOrDefaultAsync(),
        "CASH_VOUCHER" => await db.CashVouchers.Where(x => x.CashVoucherID == id).Select(x => x.VoucherNumber).FirstOrDefaultAsync(),
        "CHEQUE" => await db.Cheques.Where(x => x.ChequeID == id).Select(x => x.ChequeRef).FirstOrDefaultAsync(),
        "MANUAL_ENTRY" => await db.ManualEntries.Where(x => x.ManualEntryID == id).Select(x => x.EntryNumber).FirstOrDefaultAsync(),
        "ASSET" => await db.FixedAssets.Where(x => x.AssetID == id).Select(x => x.AssetCode).FirstOrDefaultAsync(),
        "CONTRACT" => await db.EmployeeContracts.Where(x => x.ContractID == id).Select(x => x.ContractNumber).FirstOrDefaultAsync(),
        _ => null,
    };

    /// <summary>modAttachments.AttachmentProblem, in its order.</summary>
    public async Task<string> AttachProblemAsync(int employeeId, string? kind, int docId, string? fileName, long size)
    {
        if (!await permissions.HasPermissionAsync(employeeId, "ATTACHMENTS"))
        {
            return NoPermission;
        }
        if (!KindOk(kind))
        {
            return "اختر نوع المستند.";
        }
        if (docId <= 0)
        {
            return "اختر المستند أو السجل.";
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await RecordExistsAsync(db, kind!, docId))
        {
            return "المستند أو السجل غير موجود.";
        }
        string name = FileNameOf(fileName);
        if (name.Length == 0)
        {
            return "اختر الملف.";
        }
        if (!ExtensionOk(name))
        {
            return "نوع الملف غير مسموح: صور وPDF ومستندات Word وExcel والنصوص فقط.";
        }
        if (size <= 0)
        {
            return "الملف فارغ.";
        }
        int maxKb = (await SettingsReader.ReadAsync(db)).AttachMaxKB;
        return size > maxKb * 1024L ? SizeMessage(maxKb) : "";
    }

    /// <summary>modAttachments.AttachDeleteProblem, in its order.</summary>
    public async Task<string> DeleteProblemAsync(int employeeId, int attachmentId)
    {
        if (!await permissions.HasPermissionAsync(employeeId, "ATTACHMENTS"))
        {
            return NoPermission;
        }
        await using var db = await factory.CreateDbContextAsync();
        int? owner = await db.Attachments.Where(a => a.AttachmentID == attachmentId).Select(a => (int?)a.CreatedBy).FirstOrDefaultAsync();
        if (owner is null)
        {
            return NotFound;
        }
        if (owner != employeeId && !await permissions.HasPermissionAsync(employeeId, "SETTINGS"))
        {
            return "يحذف المرفق من أضافه أو من يملك صلاحية الإعدادات.";
        }
        return "";
    }

    /// <summary>modAttachments.AttachLimitProblem, in its order.</summary>
    public async Task<string> LimitProblemAsync(int employeeId, decimal? maxKb)
    {
        if (!await permissions.HasPermissionAsync(employeeId, "SETTINGS"))
        {
            return "ليست لديك صلاحية الإعدادات.";
        }
        if (maxKb is null || maxKb != decimal.Truncate(maxKb.Value) || maxKb < MinKB || maxKb > MaxKB)
        {
            return "الحد الأقصى للمرفق من 10 إلى 10240 كيلوبايت.";
        }
        return "";
    }

    // ------------------------------------------------------------------ what the screen reads

    /// <summary>AttachRecordRows: the records of a kind, the newest documents first, the parties by name.</summary>
    public async Task<List<AttachRecordChoice>> RecordsAsync(string kind, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        return kind switch
        {
            "PURCHASE" => await db.PurchaseInvoices.AsNoTracking().OrderByDescending(x => x.PurchaseInvoiceID)
                .Select(x => new AttachRecordChoice(x.PurchaseInvoiceID, x.InvoiceNumber)).ToListAsync(),
            "SALE" => await db.SalesInvoices.AsNoTracking().OrderByDescending(x => x.SalesInvoiceID)
                .Select(x => new AttachRecordChoice(x.SalesInvoiceID, x.InvoiceNumber)).ToListAsync(),
            "PURCHASE_ORDER" => await db.PurchaseOrders.AsNoTracking().OrderByDescending(x => x.PurchaseOrderID)
                .Select(x => new AttachRecordChoice(x.PurchaseOrderID, x.OrderNumber)).ToListAsync(),
            "EXPENSE" => await db.Expenses.AsNoTracking().OrderByDescending(x => x.ExpenseID)
                .Select(x => new AttachRecordChoice(x.ExpenseID, x.ExpenseNumber)).ToListAsync(),
            "CASH_VOUCHER" => await db.CashVouchers.AsNoTracking().OrderByDescending(x => x.CashVoucherID)
                .Select(x => new AttachRecordChoice(x.CashVoucherID, x.VoucherNumber)).ToListAsync(),
            "CHEQUE" => await db.Cheques.AsNoTracking().OrderByDescending(x => x.ChequeID)
                .Select(x => new AttachRecordChoice(x.ChequeID, x.ChequeRef)).ToListAsync(),
            "MANUAL_ENTRY" => await db.ManualEntries.AsNoTracking().OrderByDescending(x => x.ManualEntryID)
                .Select(x => new AttachRecordChoice(x.ManualEntryID, x.EntryNumber)).ToListAsync(),
            "ASSET" => await db.FixedAssets.AsNoTracking().OrderByDescending(x => x.AssetID)
                .Select(x => new AttachRecordChoice(x.AssetID, x.AssetCode)).ToListAsync(),
            "CONTRACT" => await db.EmployeeContracts.AsNoTracking().OrderByDescending(x => x.ContractID)
                .Select(x => new AttachRecordChoice(x.ContractID, x.ContractNumber)).ToListAsync(),
            "EMPLOYEE" => await db.Employees.AsNoTracking().Where(x => !x.IsDeveloper).OrderBy(x => x.EmployeeName)
                .Select(x => new AttachRecordChoice(x.EmployeeID, x.EmployeeName)).ToListAsync(),
            "CUSTOMER" => (await db.Customers.AsNoTracking().Select(x => new { x.CustomerID, x.CustomerName, x.CustomerNameEn }).ToListAsync())
                .Select(x => new AttachRecordChoice(x.CustomerID, SalesService.Name(x.CustomerName, x.CustomerNameEn, english)))
                .OrderBy(x => x.Text).ToList(),
            "SUPPLIER" => (await db.Suppliers.AsNoTracking().Select(x => new { x.SupplierID, x.SupplierName, x.SupplierNameEn }).ToListAsync())
                .Select(x => new AttachRecordChoice(x.SupplierID, SalesService.Name(x.SupplierName, x.SupplierNameEn, english)))
                .OrderBy(x => x.Text).ToList(),
            _ => [],
        };
    }

    /// <summary>AttachmentListQuery of one record (kind and id), or every attachment when kind is empty; the newest first.</summary>
    public async Task<List<AttachmentRow>> ListAsync(string? kind, int docId, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var q = db.Attachments.AsNoTracking();
        if (!string.IsNullOrEmpty(kind))
        {
            q = q.Where(a => a.DocType == kind && a.DocID == docId);
        }
        var rows = await (from a in q
                          join e in db.Employees on a.CreatedBy equals e.EmployeeID
                          orderby a.AttachmentID descending
                          select new
                          {
                              a.AttachmentID, a.DocType, a.DocID, a.DocNumber, a.FileName, a.FileExt, a.FileSize, a.Description, a.CreatedBy,
                              e.EmployeeName, a.CreatedAt,
                          }).ToListAsync();
        var customers = rows.Any(r => r.DocType == "CUSTOMER")
            ? (await db.Customers.AsNoTracking().Select(x => new { x.CustomerID, x.CustomerName, x.CustomerNameEn }).ToListAsync())
              .ToDictionary(x => x.CustomerID, x => SalesService.Name(x.CustomerName, x.CustomerNameEn, english))
            : [];
        var suppliers = rows.Any(r => r.DocType == "SUPPLIER")
            ? (await db.Suppliers.AsNoTracking().Select(x => new { x.SupplierID, x.SupplierName, x.SupplierNameEn }).ToListAsync())
              .ToDictionary(x => x.SupplierID, x => SalesService.Name(x.SupplierName, x.SupplierNameEn, english))
            : [];
        var employees = rows.Any(r => r.DocType == "EMPLOYEE")
            ? await db.Employees.AsNoTracking().ToDictionaryAsync(x => x.EmployeeID, x => x.EmployeeName)
            : [];
        return rows.Select(r => new AttachmentRow(
            r.AttachmentID, r.DocType, r.DocID,
            r.DocType switch
            {
                "CUSTOMER" => customers.GetValueOrDefault(r.DocID),
                "SUPPLIER" => suppliers.GetValueOrDefault(r.DocID),
                "EMPLOYEE" => employees.GetValueOrDefault(r.DocID),
                _ => r.DocNumber,
            },
            r.FileName, r.FileExt, r.FileSize, r.Description, r.CreatedBy, r.EmployeeName, r.CreatedAt)).ToList();
    }

    /// <summary>The count and total size of the attachments of one record, and the largest file allowed.</summary>
    public async Task<AttachmentSummary> SummaryAsync(string kind, int docId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var sizes = await db.Attachments.AsNoTracking().Where(a => a.DocType == kind && a.DocID == docId).Select(a => a.FileSize).ToListAsync();
        return new AttachmentSummary(sizes.Count, sizes.Sum(s => (long)s), (await SettingsReader.ReadAsync(db)).AttachMaxKB);
    }

    /// <summary>The content of an attachment (ATTACHMENTS), or null when it is not there.</summary>
    public async Task<AttachmentFile?> FileAsync(int employeeId, int attachmentId)
    {
        if (!await permissions.HasPermissionAsync(employeeId, "ATTACHMENTS"))
        {
            return null;
        }
        await using var db = await factory.CreateDbContextAsync();
        var a = await db.Attachments.AsNoTracking().Where(x => x.AttachmentID == attachmentId)
            .Select(x => new { x.FileName, x.FileData }).FirstOrDefaultAsync();
        if (a is null)
        {
            return null;
        }
        byte[] content;
        try
        {
            content = Convert.FromBase64String(a.FileData ?? "");
        }
        catch (FormatException)
        {
            return null;
        }
        return new AttachmentFile(a.FileName, ContentTypeOf(a.FileName), content);
    }

    // ------------------------------------------------------------------ the work

    /// <summary>modAttachments.SaveAttachmentData: the checks, then the row with the content in Base64 and the number of the document
    /// of the day; ATTACHMENT_ADD in the audit log.</summary>
    public async Task<StockResult> AddAsync(ActingUser user, string? kind, int docId, string? fileName, byte[]? content, string? description)
    {
        string name = FileNameOf(fileName);
        string msg = await AttachProblemAsync(user.EmployeeID, kind, docId, name, content?.LongLength ?? 0);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        string? number = await NumberOfAsync(db, kind!, docId);
        var a = new Attachments
        {
            DocType = kind!, DocID = docId, DocNumber = string.IsNullOrEmpty(number) ? null : SalesService.Clip(number, 30), FileName = name,
            FileExt = Extension(name) is { Length: > 10 } longExt ? longExt[..10] : Extension(name), FileSize = content!.Length, FileData = Convert.ToBase64String(content),
            Description = string.IsNullOrWhiteSpace(description) ? null : SalesService.Clip(description.Trim(), 255),
            CreatedBy = user.EmployeeID, CreatedAt = DateTime.Now,
        };
        db.Attachments.Add(a);
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "ATTACHMENT_ADD", "Attachments", a.AttachmentID.ToString(CultureInfo.InvariantCulture),
                        kind + " " + docId.ToString(CultureInfo.InvariantCulture) + " " + name + " (" +
                        content.Length.ToString(CultureInfo.InvariantCulture) + ")");
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", a.AttachmentID);
    }

    /// <summary>modAttachments.DeleteAttachment: ATTACHMENT_DELETE with the record as it was (without its content).</summary>
    public async Task<StockResult> DeleteAsync(ActingUser user, int attachmentId)
    {
        string msg = await DeleteProblemAsync(user.EmployeeID, attachmentId);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var a = await db.Attachments.FirstOrDefaultAsync(x => x.AttachmentID == attachmentId);
        if (a is null)
        {
            return StockResult.Refused(NotFound);
        }
        var snapshot = Audit.Snapshot("Attachments", a);
        await using var tx = await db.Database.BeginTransactionAsync();
        db.Attachments.Remove(a);
        await db.SaveChangesAsync();
        var changes = snapshot.Where(s => !Audit.IsEmpty(s.Value))
                              .Select(s => new AuditChange(s.Field, s.Caption, Audit.ValueText(s.Value), "")).ToList();
        await Audit.WriteAsync(db, user, "ATTACHMENT_DELETE", "Attachments", attachmentId.ToString(CultureInfo.InvariantCulture),
                               Audit.Label(snapshot.Select(s => (s.Field, s.Value))), changes);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", attachmentId);
    }

    /// <summary>modAttachments.SaveAttachLimit: ATTACH_SETTINGS in the audit trail.</summary>
    public async Task<StockResult> SaveLimitAsync(ActingUser user, decimal? maxKb)
    {
        string msg = await LimitProblemAsync(user.EmployeeID, maxKb);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var s = await db.Settings.FirstAsync(x => x.SettingID == 1);
        var before = Audit.Snapshot("Settings", s);
        await using var tx = await db.Database.BeginTransactionAsync();
        s.AttachMaxKB = (int)maxKb!.Value;
        await db.SaveChangesAsync();
        var after = Audit.Snapshot("Settings", s);
        var changes = before.Zip(after).Where(x => !Audit.SameValue(x.First.Value, x.Second.Value))
            .Select(x => new AuditChange(x.First.Field, x.First.Caption, Audit.ValueText(x.First.Value), Audit.ValueText(x.Second.Value)))
            .ToList();
        await Audit.WriteAsync(db, user, "ATTACH_SETTINGS", "Settings", "1", Audit.Label(after.Select(a => (a.Field, a.Value))), changes);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", 1);
    }
}
