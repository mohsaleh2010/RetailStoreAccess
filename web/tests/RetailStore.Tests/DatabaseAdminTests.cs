using System.IO.Compression;
using Microsoft.Data.Sqlite;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.DataScreens;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>The backup, the database and the activations on the web (plan 8, batch 8K, docs/109): the rules and messages of modBackup /
/// modSecurityScreens (frmBackup), modSqlServer / modServerQueries (frmSqlServer) and modActivation (frmActivation).</summary>
public class DatabaseAdminTests
{
    /// <summary>A manager: the managers' role has neither BACKUP nor SQL_SERVER (schema.manager_excluded).</summary>
    private static async Task<ActingUser> ManagerAsync(TestDb t)
    {
        var e = await t.Screens.NewAsync(ScreenSpecs.Users);
        (e.EmployeeName, e.Username, e.RoleID, e.IsActive) = ("TEST manager", "test_manager", 2, true);
        var r = await t.Screens.SaveAsync(ScreenSpecs.Users, e, true, TestDb.Admin);
        Assert.True(r.Status == SaveStatus.Saved, r.Message);
        return new ActingUser(r.Key, "TEST");
    }

    private static string NewFolder() => Path.Combine(Path.GetTempPath(), "rs-backup-" + Guid.NewGuid().ToString("N"));

    [Fact]
    public void The_sql_and_the_names_are_those_of_modSqlServer_and_modBackup()
    {
        // the checks of modSqlServer.TestSqlServer
        Assert.Equal("BACKUP DATABASE [RetailStore] TO DISK = N'D:\\B\\x.bak' WITH COPY_ONLY, INIT, CHECKSUM, NAME = N'RetailStore';",
                     BackupService.BackupDatabaseSql("RetailStore", "D:\\B\\x.bak"));
        string restore = BackupService.RestoreDatabaseSql("RetailStore", "x.bak");
        Assert.Contains("SET SINGLE_USER WITH ROLLBACK IMMEDIATE", restore);
        Assert.EndsWith("END CATCH;\nALTER DATABASE [RetailStore] SET MULTI_USER;", restore);
        Assert.Equal("RESTORE VERIFYONLY FROM DISK = N'O''Neil.bak' WITH CHECKSUM;", BackupService.VerifyBackupSql("O'Neil.bak"));
        Assert.Equal("[a]]b]", BackupService.SqlName("a]b"));
        // modBackup.BackupFileName / OldBackups (tools/security_reference.py)
        Assert.Equal("RetailStore_BE_2026-01-05_090703.accdb", BackupService.BackupFileName("RetailStore_BE", new DateTime(2026, 1, 5, 9, 7, 3), ".accdb"));
        Assert.Equal(["a_2026-01-01_000000.bak", "a_2026-01-02_000000.bak"],
                     BackupService.OldBackups(["a_2026-01-03_000000.bak", "a_2026-01-01_000000.bak", "a_2026-01-04_000000.bak", "a_2026-01-02_000000.bak"], 2));
        Assert.Equal(2, BackupService.OldBackups(["x1", "x2", "x3"], 0).Count);      // keep at least one
        Assert.Empty(BackupService.OldBackups([], 5));
        Assert.Equal("D:\\Backups", BackupService.ServerBackupFolder(" D:\\Backups\\ "));
    }

    [Fact]
    public async Task A_data_copy_holds_every_table_with_its_rows_and_is_listed_and_downloadable()
    {
        using var t = new TestDb();
        string folder = NewFolder();
        try
        {
            var backups = new BackupService(t, t.Permissions, new BackupOptions(folder));
            var manager = await ManagerAsync(t);
            Assert.Equal("لا تملك صلاحية النسخ الاحتياطي.", (await backups.BackupAsync(manager)).Problem);
            Assert.Null((await backups.StateAsync(TestDb.Admin)).LastBackup);

            var r = await backups.BackupAsync(TestDb.Admin);
            Assert.True(r.Ok, r.Problem);
            Assert.True(r.DataCopy);
            Assert.Matches(@"^RetailStore_Data_\d{4}-\d{2}-\d{2}_\d{6}\.zip$", r.File);
            Assert.StartsWith("تمت نسخة البيانات وتم التحقق من عدد صفوف كل جدول", BackupService.DoneMessage(r));

            // the copy: a SQLite file of the same tables with the same rows
            string path = backups.CopyPath(r.File)!;
            Assert.NotNull(path);
            string db = Path.Combine(folder, "check.db");
            using (var zip = ZipFile.OpenRead(path))
            {
                Assert.Single(zip.Entries);
                zip.Entries[0].ExtractToFile(db);
            }
            await using (var copy = new SqliteConnection("Data Source=" + db + ";Pooling=False"))
            {
                await copy.OpenAsync();
                await using var source = t.CreateDbContext();
                foreach (var (table, count) in new[] { ("Settings", source.Settings.Count()), ("Products", source.Products.Count()),
                                                      ("Accounts", source.Accounts.Count()), ("Employees", source.Employees.Count()) })
                {
                    await using var cmd = copy.CreateCommand();
                    cmd.CommandText = "SELECT COUNT(*) FROM \"" + table + "\"";
                    Assert.Equal(count, Convert.ToInt32(await cmd.ExecuteScalarAsync()));
                }
                await using var name = copy.CreateCommand();
                name.CommandText = "SELECT StoreName FROM Settings WHERE SettingID = 1";
                Assert.Equal(source.Settings.Single().StoreName, await name.ExecuteScalarAsync());
            }

            await using (var check = t.CreateDbContext())
            {
                var log = await check.AuditLog.OrderBy(l => l.LogID).LastAsync();
                Assert.Equal(("BACKUP", "Backup", r.File), (log.ActionType, log.ObjectName, log.Details));
            }
            Assert.NotNull((await backups.StateAsync(TestDb.Admin)).LastBackup);
            var (rows, problem) = await backups.ListAsync();
            Assert.Equal("", problem);
            Assert.Contains(rows, x => x.File == r.File && x.DataCopy);
            Assert.Null(backups.CopyPath("../" + r.File));
            Assert.Null(backups.CopyPath("x.zip"));

            // the copies beyond BackupKeepCount are deleted (as BackupNow)
            await using (var s = t.CreateDbContext())
            {
                (await s.Settings.SingleAsync()).BackupKeepCount = 1;
                await s.SaveChangesAsync();
            }
            await Task.Delay(1100);
            var second = await backups.BackupAsync(TestDb.Admin);
            Assert.True(second.Ok, second.Problem);
            Assert.Equal([second.File], (await backups.ListAsync()).Rows.Select(x => x.File));
        }
        finally
        {
            Directory.Delete(folder, true);
        }
    }

    [Fact]
    public async Task The_folder_and_the_restore_follow_the_backup_screen()
    {
        using var t = new TestDb();
        var backups = new BackupService(t, t.Permissions, new BackupOptions(NewFolder(), AllowRestore: true));
        var state = await backups.StateAsync(TestDb.Admin);
        Assert.False(state.SqlServer);
        Assert.False(state.CanRestore);                       // SQLite: nothing to restore from the web
        Assert.Equal(30, state.KeepCount);
        Assert.StartsWith("SQLite: ", state.Location);

        Assert.Equal("اختر النسخة من القائمة أولًا.", await backups.RestoreAsync(TestDb.Admin, " "));
        Assert.Equal("الاستعادة من الويب معطّلة على هذا الخادم: استعد النسخة من Access أو من إدارة SQL Server.",
                     await backups.RestoreAsync(TestDb.Admin, "x.bak"));

        var manager = await ManagerAsync(t);
        Assert.Equal("لا تملك صلاحية النسخ الاحتياطي.", await backups.SaveFolderAsync(manager, "D:\\B"));
        Assert.Equal("", await backups.SaveFolderAsync(TestDb.Admin, " D:\\Backups\\ "));
        await using var db = t.CreateDbContext();
        Assert.Equal("D:\\Backups\\", (await db.Settings.SingleAsync()).BackupFolder);
        var log = await db.AuditLog.OrderBy(l => l.LogID).LastAsync();
        Assert.Equal(("BACKUP_FOLDER", "Settings", "1"), (log.ActionType, log.ObjectName, log.RecordID));
        Assert.Equal("ستُستبدل كل البيانات الحالية بالنسخة:\nx.bak\n\n" +
                     "كل ما سُجّل بعد تاريخ هذه النسخة سيُفقد (تُحفظ نسخة وقائية من البيانات الحالية أولًا).\n" +
                     "يجب أن يكون البرنامج مغلقًا على كل الأجهزة الأخرى. هل تريد المتابعة؟", BackupService.RestoreQuestion("x.bak"));
    }

    [Fact]
    public async Task The_database_page_shows_the_state_and_runs_the_scripts_only_on_sql_server()
    {
        Assert.Equal(["SELECT 1;\n", "  SELECT 2\n"], DatabaseStatusService.SplitBatches("SELECT 1;\r\nGO\n\n go \n  SELECT 2\nGO\n"));
        string version = DatabaseStatusService.ProgramQueriesVersion();
        Assert.Matches("^[0-9a-f]{12}$", version);
        Assert.True(DatabaseStatusService.SplitBatches(DatabaseStatusService.ScriptText(DatabaseStatusService.SchemaScript)).Count >= 5);
        Assert.Equal("قاعدة الخادم ليس فيها استعلامات البرنامج: شغّل «تجهيز القاعدة» أولًا (ملف RetailStore_Queries.sql).",
                     DatabaseStatusService.QueriesProblem(null, version));
        Assert.Equal("استعلامات قاعدة الخادم من نسخة أخرى من البرنامج: شغّل «تجهيز القاعدة» بسكربت هذه النسخة.",
                     DatabaseStatusService.QueriesProblem("000000000000", version));
        Assert.Equal("", DatabaseStatusService.QueriesProblem(version, version));
        Assert.Equal("تم تجهيز القاعدة (12 جزءًا من السكربت).", DatabaseStatusService.DoneMessage(12));

        using var t = new TestDb();
        var database = new DatabaseStatusService(t, t.Permissions);
        var state = await database.StateAsync();
        Assert.False(state.SqlServer);
        Assert.Equal((0, ""), (state.TablesMissing, state.QueriesProblem));
        Assert.True(state.Tables > 90);
        Assert.Null(state.ServerLiveSince);
        var tables = await database.TablesAsync();
        Assert.Equal(state.Tables, tables.Count);
        Assert.Contains(tables, x => x.Table == "Settings" && x.Exists && x.Rows == 1);

        var manager = await ManagerAsync(t);
        Assert.Equal("لا تملك صلاحية قاعدة SQL Server.", (await database.RunScriptsAsync(manager)).Problem);
        Assert.Equal("الموقع يعمل على قاعدة تجربة SQLite: سكربتات SQL Server تعمل على قاعدة SQL Server فقط.",
                     (await database.RunScriptsAsync(TestDb.Admin)).Problem);
    }

    [Fact]
    public async Task Only_an_administrator_removes_an_activation()
    {
        using var t = new TestDb();
        await using (var db = t.CreateDbContext())
        {
            db.Activations.Add(new Data.Entities.Activations
            {
                MachineID = "ABCD-EF01-2345-6789", ActivationCode = "X", ComputerName = "SHOP-PC", ActivatedAt = new DateTime(2026, 12, 1), EmployeeID = 1,
            });
            await db.SaveChangesAsync();
        }
        var activations = new ActivationService(t, t.Permissions);
        var row = Assert.Single(await activations.ListAsync());
        Assert.Equal(("ABCD-EF01-2345-6789", "SHOP-PC"), (row.MachineID, row.ComputerName));
        Assert.NotEqual("", row.ActivatedBy);

        var manager = await ManagerAsync(t);
        Assert.Equal("إلغاء التفعيل لمدير النظام فقط.", await activations.RemoveAsync(manager, row.ActivationID));
        Assert.Equal("اختر الجهاز من القائمة.", await activations.RemoveAsync(TestDb.Admin, null));
        Assert.Equal("اختر الجهاز من القائمة.", await activations.RemoveAsync(TestDb.Admin, row.ActivationID + 99));
        Assert.Equal("", await activations.RemoveAsync(TestDb.Admin, row.ActivationID));
        Assert.Empty(await activations.ListAsync());
        await using var check = t.CreateDbContext();
        var log = await check.AuditLog.OrderBy(l => l.LogID).LastAsync();
        Assert.Equal(("DEACTIVATE", "Activations", "ABCD-EF01-2345-6789"), (log.ActionType, log.ObjectName, log.RecordID));
    }
}
