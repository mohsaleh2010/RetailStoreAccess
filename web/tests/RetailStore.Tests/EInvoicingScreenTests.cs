using Microsoft.EntityFrameworkCore;
using RetailStore.Data.DataScreens;
using RetailStore.Data.Journal;
using RetailStore.Data.Services;
using RetailStore.Domain.Common;

namespace RetailStore.Tests;

/// <summary>E-invoicing, the office tasks and the English names on the web (plan 8, batch 8J-1, docs/107): the rules and messages of
/// modEInvoice (frmEInvoices), modOfficeSync (frmOfficeSync) and modEnglishNames (frmEnglishNames).</summary>
public class EInvoicingScreenTests
{
    private static readonly DateTime T0 = new(2026, 11, 17, 10, 0, 0);

    /// <summary>A manager: the managers' role has EINVOICE but never SETTINGS (schema.manager_excluded).</summary>
    private static async Task<ActingUser> ManagerAsync(TestDb t)
    {
        var e = await t.Screens.NewAsync(ScreenSpecs.Users);
        (e.EmployeeName, e.Username, e.RoleID, e.IsActive) = ("TEST manager", "test_manager", 2, true);
        var r = await t.Screens.SaveAsync(ScreenSpecs.Users, e, true, TestDb.Admin);
        Assert.True(r.Status == SaveStatus.Saved, r.Message);
        return new ActingUser(r.Key, "TEST");
    }

    [Fact]
    public void Transliterate_gives_what_the_python_mirror_gives()
    {
        foreach (var (arabic, english) in Vectors.Transliterations)
        {
            Assert.Equal(english, Transliteration.Suggest(arabic));
        }
        Assert.Equal("Establishment Al-Nor Trading", Transliteration.Suggest("مؤسسة النور للتجارة"));
        Assert.Equal(13, Transliteration.Tables.Count);
        Assert.Equal(("Accounts", "AccountCode"), (Transliteration.Tables[10].Table, Transliteration.Tables[10].KeyField));
    }

    [Fact]
    public async Task English_names_are_listed_suggested_and_saved_as_in_modEnglishNames()
    {
        using var t = new TestDb();
        int id;
        await using (var db = t.CreateDbContext())
        {
            var c = new Data.Entities.Customers { CustomerName = "مؤسسة النور للتجارة" };
            db.Customers.Add(c);
            db.SaveChanges();
            id = c.CustomerID;
        }
        var names = new EnglishNamesService(t, t.Permissions);
        var rows = await names.ListAsync("Customers", true);
        var row = rows.Single(r => r.Key == id);
        Assert.Equal(("العملاء", 150, null), (row.TableTitle, row.MaxLen, row.EnglishName));
        Assert.All(rows, r => Assert.Null(r.OldEnglish));

        Assert.True(EnglishNamesService.Suggest(rows) >= 1);
        Assert.Equal("Establishment Al-Nor Trading", row.EnglishName);
        Assert.True(row.Changed);

        // a name longer than its field: nothing is written
        var (problem, saved) = await names.SaveAsync(TestDb.Admin,
            [new EnglishNameChange("Customers", id, "Al Nour"), new EnglishNameChange("Units", 1, new string('x', 31))]);
        Assert.Equal(("الاسم الإنجليزي أطول من 30 حرفًا: " + new string('x', 31), 0), (problem, saved));
        await using (var db = t.CreateDbContext())
        {
            Assert.Null((await db.Customers.SingleAsync(c => c.CustomerID == id)).CustomerNameEn);
        }

        (problem, saved) = await names.SaveAsync(TestDb.Admin, [new EnglishNameChange("Customers", id, "  " + row.EnglishName + " ")]);
        Assert.Equal(("", 1), (problem, saved));
        Assert.Equal("تم حفظ الأسماء الإنجليزية: 1", EnglishNamesService.SavedMessage(saved));
        await using (var db = t.CreateDbContext())
        {
            Assert.Equal("Establishment Al-Nor Trading", (await db.Customers.SingleAsync(c => c.CustomerID == id)).CustomerNameEn);
            var log = await db.AuditLog.OrderBy(l => l.LogID).LastAsync();
            Assert.Equal(("EDIT", "Customers", id.ToString()), (log.ActionType, log.ObjectName, log.RecordID));
            Assert.Contains(await db.AuditChanges.Where(c => c.LogID == log.LogID).ToListAsync(), c => c.FieldName == "CustomerNameEn");
        }
        Assert.DoesNotContain(await names.ListAsync("Customers", true), r => r.Key == id);     // it has one now
        Assert.Contains(await names.ListAsync("Customers", false), r => r.Key == id && r.OldEnglish == "Establishment Al-Nor Trading");

        // the same name again: nothing changes; an empty name removes it
        Assert.Equal(("", 0), await names.SaveAsync(TestDb.Admin, [new EnglishNameChange("Customers", id, "Establishment Al-Nor Trading")]));
        Assert.Equal(("", 1), await names.SaveAsync(TestDb.Admin, [new EnglishNameChange("Customers", id, " ")]));
        await using (var db = t.CreateDbContext())
        {
            Assert.Null((await db.Customers.SingleAsync(c => c.CustomerID == id)).CustomerNameEn);
        }

        // an account is keyed by its code; every table of the screen can be read
        var all = await names.ListAsync(EnglishNamesService.AllTables, false);
        Assert.Contains(all, r => r.Table == "Accounts" && r.Key == 1300);
        Assert.Equal(("السجل غير موجود.", 0), await names.SaveAsync(TestDb.Admin, [new EnglishNameChange("Nothing", 1, "x")]));
    }

    [Fact]
    public async Task The_e_invoice_screen_follows_modEInvoice()
    {
        using var s = new EInvoiceServiceTests.Store("SA");
        int first = await s.SellAsync(s.Cash, new CartLine(s.Rice, 1, 23));
        int second = await s.SellAsync(s.Firm, new CartLine(s.Rice, 2, 23));
        await using (var db = s.Db.CreateDbContext())
        {
            (await db.SalesInvoices.SingleAsync(h => h.SalesInvoiceID == first)).InvoiceDate = T0.AddHours(-21);   // overdue
            (await db.SalesInvoices.SingleAsync(h => h.SalesInvoiceID == second)).InvoiceDate = T0.AddHours(-1);
            db.SaveChanges();
        }
        var platform = new FakePlatform((req, _) => (200, req.RequestUri!.AbsolutePath.EndsWith("/clearance/single")
                                                              ? "{\"clearanceStatus\":\"CLEARED\"}" : "{\"reportingStatus\":\"REPORTED\"}"));
        var screen = new EInvoiceScreenService(s.Db, s.Db.Permissions, u => new EInvoiceService(s.Db, new HttpClient(platform), null, () => T0) { User = u });

        var state = await screen.StateAsync(T0);
        Assert.Equal((true, "TEST", "SA", 1, ""), (state.Enabled, state.Environment, state.Country, state.Overdue, state.ReadyProblem));
        Assert.Equal(("منصة فاتورة (هيئة الزكاة والضريبة والجمارك)", "البيئة التجريبية"), (state.PlatformName, state.EnvironmentName));

        var docs = await screen.DocsAsync(T0.AddDays(-2), T0, "ATTENTION");
        Assert.Equal([second, first], docs.Select(d => d.DocID));                        // the latest first
        Assert.Equal(("PENDING", "بانتظار الإرسال", "فاتورة بيع", "شركة الأمل"), (docs[0].EStatus, docs[0].StatusName, docs[0].DocKindName, docs[0].CustomerName));
        Assert.Empty(await screen.DocsAsync(T0.AddDays(-2), T0, "SENT"));

        // the settings need the store settings permission
        var manager = await ManagerAsync(s.Db);
        Assert.Equal("تغيير إعدادات الفاتورة الإلكترونية يحتاج صلاحية إعدادات المحل.", await screen.SaveSettingsAsync(manager, "PRODUCTION", true));
        Assert.Equal("", await screen.SaveSettingsAsync(TestDb.Admin, "SIMULATION", true));
        await using (var db = s.Db.CreateDbContext())
        {
            Assert.Equal("SIMULATION", (await db.Settings.SingleAsync()).EInvoiceEnvironment);
            Assert.Equal("EDIT", (await db.AuditLog.OrderBy(l => l.LogID).LastAsync()).ActionType);
        }
        Assert.Equal("", await screen.SaveSettingsAsync(TestDb.Admin, "TEST", true));

        // send the chosen one, then every pending one
        var note = await screen.SendPickedAsync(TestDb.Admin, "SALE", first);
        Assert.Equal(ScreenNote.Info("تم الإرسال."), note);
        Assert.Equal(ScreenNote.Warn("اختر مستندًا من القائمة."), await screen.SendPickedAsync(TestDb.Admin, "SALE", 999));
        var log = await screen.LogAsync("SALE", first);
        Assert.Equal(("REPORT", "OK", 200), (log[0].Action, log[0].Result, log[0].HttpStatus));
        Assert.Equal(ScreenNote.Info("أُرسل 1 مستند."), await screen.SendAllAsync(TestDb.Admin));
        Assert.Equal(2, (await screen.DocsAsync(T0.AddDays(-2), T0, "SENT")).Count);
        await using (var db = s.Db.CreateDbContext())
        {
            Assert.Equal(TestDb.Admin.EmployeeID, (await db.EInvoiceLog.OrderBy(l => l.LogID).LastAsync()).EmployeeID);   // the user of the screen
        }

        // Saudi Arabia: nothing to follow, nothing to cancel
        Assert.Equal(ScreenNote.Info("منصة فاتورة ترد عند الإرسال، فلا حاجة لتحديث الحالة."), await screen.RefreshAsync(TestDb.Admin));
        Assert.Equal(ScreenNote.Info("في السعودية يُصحَّح المستند بإشعار دائن، ولا يُلغى."), await screen.CancelPickedAsync(TestDb.Admin, "SALE", first, "x"));

        // switched off: the send-all button refuses, a document answers why
        Assert.Equal("", await screen.SaveSettingsAsync(TestDb.Admin, "TEST", false));
        Assert.Equal(ScreenNote.Warn("الفاتورة الإلكترونية غير مفعّلة في الإعدادات."), await screen.SendAllAsync(TestDb.Admin));
        Assert.Equal(ScreenNote.Warn("لم يُقبل المستند: الفاتورة الإلكترونية غير مفعّلة في الإعدادات."), await screen.SendPickedAsync(TestDb.Admin, "SALE", first));

        // switching on again needs a platform that is set up
        await using (var db = s.Db.CreateDbContext())
        {
            (await db.Settings.SingleAsync()).ZatcaOnboardStage = null;
            db.SaveChanges();
        }
        Assert.Equal("لا يمكن تفعيل الفاتورة الإلكترونية الآن:" + "\n" + "الجهاز لم يُسجَّل بعد لدى الهيئة (إعداد الربط: الخطوات 1 و2 و3).",
                     await screen.SaveSettingsAsync(TestDb.Admin, "TEST", true));
    }

    [Fact]
    public async Task The_office_tasks_screen_follows_modOfficeSync()
    {
        using var t = new TestDb();
        var office = new OfficeSyncScreenService(t, new JournalService(t, new ServerViewJournalReader()));
        var state = await office.StateAsync(T0);
        Assert.Equal(("", 15, (DateTime?)null, "(التشغيل التلقائي متوقف)", true), (state.Computer, state.Minutes, state.LastAt, state.AutoNote, state.Danger));
        Assert.StartsWith("WEB-", state.ThisComputer);

        foreach (var bad in new[] { "", "x", "-1", "1.5", "1441" })
        {
            Assert.Equal("اكتب عدد الدقائق من 0 إلى 1440.", await office.SaveAsync(TestDb.Admin, "OFFICE-PC", bad));
        }
        Assert.Equal("", await office.SaveAsync(TestDb.Admin, " OFFICE-PC ", "30"));
        await using (var db = t.CreateDbContext())
        {
            var st = await db.Settings.SingleAsync();
            Assert.Equal(("OFFICE-PC", (short?)30), (st.OfficeSyncComputer, st.OfficeSyncMinutes));
            Assert.Equal("OFFICE_SYNC_SETTINGS", (await db.AuditLog.OrderBy(l => l.LogID).LastAsync()).ActionType);
        }
        state = await office.StateAsync(T0);
        Assert.Equal(("OFFICE-PC", 30, "(تعمل تلقائيًا على جهاز آخر)"), (state.Computer, state.Minutes, state.AutoNote));

        var (run, note) = await office.RunNowAsync(TestDb.Admin);
        Assert.Equal("", run.Problem);
        Assert.False(note.Warning);
        Assert.StartsWith("القيود: ", note.Message);
        var log = await office.LogAsync();
        Assert.Equal(("MANUAL", OfficeSyncScreenService.WebComputerName(), ""), (log[0].RunKind, log[0].ComputerName, log[0].Problem));
        state = await office.StateAsync(DateTime.Now);
        Assert.Equal((false, ""), (state.Danger, state.LastResult));
        Assert.NotNull(state.LastAt);

        Assert.Equal("", await office.SaveAsync(TestDb.Admin, "", "0"));
        await using (var db = t.CreateDbContext())
        {
            Assert.Null((await db.Settings.SingleAsync()).OfficeSyncComputer);
        }
    }
}
