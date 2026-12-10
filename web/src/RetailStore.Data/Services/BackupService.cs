using System.Data;
using System.Data.Common;
using System.Globalization;
using System.IO.Compression;
using System.Text.RegularExpressions;
using Microsoft.Data.Sqlite;
using Microsoft.EntityFrameworkCore;

namespace RetailStore.Data.Services;

/// <summary>Where the web keeps its data copies (App_Data/Backups, Backup:Folder) and whether an administrator may restore a server
/// backup from the web (Backup:AllowRestore, false by default: a shared host refuses RESTORE, docs/89 decision 2).</summary>
public sealed record BackupOptions(string CopyFolder, bool AllowRestore = false);

/// <summary>What frmBackup shows (BackupLoad / BackupRefreshList): where the data is (DataLocation), the last backup
/// (LastBackupDate), how many are kept, the folder of the server, and what this user may do.</summary>
public sealed record BackupState(bool SqlServer, string Location, DateTime? LastBackup, int KeepCount, string ServerFolder,
                                 bool CanSetFolder, bool CanRestore);

/// <summary>A backup of the server (ServerBackupRows: the history of msdb) or a data copy of the web: its file, date and size.</summary>
public sealed record BackupFileRow(string File, DateTime? At, decimal SizeMb, bool DataCopy);

/// <summary>A backup made: the file, whether it is a data copy, and why the server refused BACKUP DATABASE ("" = it did not).</summary>
public sealed record BackupResult(string Problem, string File, bool DataCopy, string ServerProblem)
{
    public bool Ok => Problem.Length == 0;
}

/// <summary>The backup screen of Access on the web (plan 8, batch 8K, docs/109): frmBackup and modBackup on SQL Server
/// (ServerBackupNow = BACKUP DATABASE ... COPY_ONLY then RESTORE VERIFYONLY, ServerBackupRows = the history of msdb, ServerRestore
/// from master after a safety backup) with the same checks and messages. Where the server refuses BACKUP DATABASE (a shared host)
/// a data copy is made instead, as ServerDataCopy: every table of the program copied into a SQLite file (zipped in the folder of
/// the site, to be downloaded), then the rows of each table counted in both. The restore from the web is for an administrator,
/// only when Backup:AllowRestore is on (a server the customer owns).</summary>
public sealed class BackupService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions, BackupOptions options)
{
    public const string Form = "frmBackup";

    /// <summary>modSqlServer.SqlName.</summary>
    public static string SqlName(string name) => "[" + name.Replace("]", "]]") + "]";

    /// <summary>modSqlServer.SqlLiteral of a text.</summary>
    public static string SqlText(string text) => "N'" + text.Replace("'", "''") + "'";

    /// <summary>modSqlServer.BackupDatabaseSql: COPY_ONLY, a backup of the program never disturbs the backup chain an administrator
    /// may keep.</summary>
    public static string BackupDatabaseSql(string database, string backupFile) =>
        "BACKUP DATABASE " + SqlName(database) + " TO DISK = " + SqlText(backupFile) + " WITH COPY_ONLY, INIT, CHECKSUM, NAME = N'RetailStore';";

    /// <summary>modSqlServer.VerifyBackupSql.</summary>
    public static string VerifyBackupSql(string backupFile) => "RESTORE VERIFYONLY FROM DISK = " + SqlText(backupFile) + " WITH CHECKSUM;";

    /// <summary>modSqlServer.RestoreDatabaseSql: run on master; every other connection is closed, the database replaced, then opened
    /// to all again (also when the restore fails).</summary>
    public static string RestoreDatabaseSql(string database, string backupFile)
    {
        string d = SqlName(database);
        return "ALTER DATABASE " + d + " SET SINGLE_USER WITH ROLLBACK IMMEDIATE;\n" +
               "BEGIN TRY\n" +
               "    RESTORE DATABASE " + d + " FROM DISK = " + SqlText(backupFile) + " WITH REPLACE;\n" +
               "END TRY\n" +
               "BEGIN CATCH\n" +
               "    ALTER DATABASE " + d + " SET MULTI_USER;\n" +
               "    THROW;\n" +
               "END CATCH;\n" +
               "ALTER DATABASE " + d + " SET MULTI_USER;";
    }

    /// <summary>modSqlServer.ServerBackupHistorySql: the program's backups of this database the server remembers, newest first.</summary>
    public const string ServerBackupHistorySql =
        "SELECT TOP 100 f.physical_device_name, CONVERT(VARCHAR(19), s.backup_finish_date, 120), " +
        "CAST(s.backup_size / 1048576.0 AS DECIMAL(12, 1)) FROM msdb.dbo.backupset AS s " +
        "INNER JOIN msdb.dbo.backupmediafamily AS f ON f.media_set_id = s.media_set_id " +
        "WHERE s.database_name = DB_NAME() AND s.type = 'D' AND s.name = N'RetailStore' ORDER BY s.backup_finish_date DESC;";

    /// <summary>modBackup.BackupFileName: name_yyyy-mm-dd_hhnnss + the extension (Gregorian).</summary>
    public static string BackupFileName(string baseName, DateTime when, string extension) =>
        baseName + "_" + when.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) + "_" +
        when.ToString("HHmmss", CultureInfo.InvariantCulture) + extension;

    /// <summary>modBackup.OldBackups: every name but the newest KeepCount (the time stamp in the name sorts them).</summary>
    public static List<string> OldBackups(IEnumerable<string> names, int keepCount)
    {
        var sorted = names.OrderBy(n => n, StringComparer.Ordinal).ToList();
        int keep = Math.Max(keepCount, 1);
        return sorted.Take(Math.Max(sorted.Count - keep, 0)).ToList();
    }

    /// <summary>The name of a data copy of the web: [name]_Data_yyyy-mm-dd_hhnnss.zip (never a path).</summary>
    private static readonly Regex CopyName = new(@"^[\w.-]+_Data_\d{4}-\d{2}-\d{2}_\d{6}\.zip$", RegexOptions.CultureInvariant);

    public static bool IsSqlServer(RetailDbContext db) => db.Database.ProviderName == "Microsoft.EntityFrameworkCore.SqlServer";

    /// <summary>The name of the database (SQL Server) or of the SQLite file, without its folder.</summary>
    public static string DatabaseName(RetailDbContext db)
    {
        var c = db.Database.GetDbConnection();
        if (IsSqlServer(db))
        {
            return c.Database;
        }
        string file = Path.GetFileNameWithoutExtension(c.DataSource ?? "");
        return file.Length > 0 && file != ":memory:" ? file : "RetailStore";
    }

    /// <summary>modBackup.DataLocation: the server and the database, or the data file.</summary>
    public static string DataLocation(RetailDbContext db)
    {
        var c = db.Database.GetDbConnection();
        return IsSqlServer(db) ? "SQL Server: " + c.DataSource + " / " + c.Database : "SQLite: " + Path.GetFileName(c.DataSource ?? "");
    }

    /// <summary>modBackup.ServerBackupFolder: Settings.BackupFolder as the server sees it, without its last "\" ("" = its default).</summary>
    public static string ServerBackupFolder(string? folder)
    {
        string f = (folder ?? "").Trim();
        return f.EndsWith('\\') ? f[..^1] : f;
    }

    /// <summary>modBackup.LastBackupDate: DMax of LogDate over the BACKUP rows of the audit trail.</summary>
    public static async Task<DateTime?> LastBackupDateAsync(RetailDbContext db) =>
        await db.AuditLog.Where(l => l.ActionType == "BACKUP").MaxAsync(l => (DateTime?)l.LogDate);

    /// <summary>BackupLoad / BackupRefreshList.</summary>
    public async Task<BackupState> StateAsync(ActingUser user)
    {
        await using var db = await factory.CreateDbContextAsync();
        var s = await db.Settings.AsNoTracking().SingleAsync(x => x.SettingID == 1);
        bool sql = IsSqlServer(db);
        bool canFolder = sql && (await permissions.HasPermissionAsync(user.EmployeeID, "SETTINGS") ||
                                 await permissions.HasPermissionAsync(user.EmployeeID, "BACKUP"));
        bool canRestore = sql && options.AllowRestore && await permissions.IsAdministratorAsync(user.EmployeeID);
        return new BackupState(sql, DataLocation(db), await LastBackupDateAsync(db), s.BackupKeepCount, ServerBackupFolder(s.BackupFolder),
                               canFolder, canRestore);
    }

    /// <summary>The list of the screen: the backups the server remembers (ServerBackupRows), then the data copies of the site, newest
    /// first. Problem = why the server history could not be read (a shared host may hide msdb).</summary>
    public async Task<(List<BackupFileRow> Rows, string Problem)> ListAsync()
    {
        var rows = new List<BackupFileRow>();
        string problem = "";
        await using (var db = await factory.CreateDbContextAsync())
        {
            if (IsSqlServer(db))
            {
                try
                {
                    rows.AddRange(await ServerHistoryAsync(db));
                }
                catch (DbException ex)
                {
                    problem = "تعذرت قراءة قائمة النسخ من الخادم: " + ex.Message;
                }
            }
        }
        if (Directory.Exists(options.CopyFolder))
        {
            rows.AddRange(new DirectoryInfo(options.CopyFolder).GetFiles("*_Data_*.zip")
                .Where(f => CopyName.IsMatch(f.Name)).OrderByDescending(f => f.Name, StringComparer.Ordinal)
                .Select(f => new BackupFileRow(f.Name, f.LastWriteTime, Math.Round(f.Length / 1048576m, 1), true)));
        }
        return (rows, problem);
    }

    private static async Task<List<BackupFileRow>> ServerHistoryAsync(RetailDbContext db)
    {
        var list = new List<BackupFileRow>();
        await db.Database.OpenConnectionAsync();
        await using var cmd = db.Database.GetDbConnection().CreateCommand();
        cmd.CommandText = ServerBackupHistorySql;
        await using var r = await cmd.ExecuteReaderAsync();
        while (await r.ReadAsync())
        {
            DateTime? at = DateTime.TryParse(r.IsDBNull(1) ? "" : r.GetString(1), CultureInfo.InvariantCulture, DateTimeStyles.None, out var d)
                ? d : null;
            list.Add(new BackupFileRow(r.IsDBNull(0) ? "" : r.GetString(0), at, r.IsDBNull(2) ? 0 : r.GetDecimal(2), false));
        }
        return list;
    }

    /// <summary>The full path of a data copy of the site to download, or null (a name that is not one of them).</summary>
    public string? CopyPath(string name)
    {
        if (!CopyName.IsMatch(name ?? ""))
        {
            return null;
        }
        string path = Path.Combine(options.CopyFolder, name!);
        return File.Exists(path) ? path : null;
    }

    /// <summary>BackupRun = modBackup.BackupNow on the server: BACKUP DATABASE (ServerBackupNow); when the server refuses it, a data
    /// copy (ServerDataCopy), as RemoveDemoData does on a shared host. On SQLite (development) the data copy.</summary>
    public async Task<BackupResult> BackupAsync(ActingUser user)
    {
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "BACKUP"))
        {
            return new BackupResult("لا تملك صلاحية النسخ الاحتياطي.", "", false, "");
        }
        bool sql;
        await using (var db = await factory.CreateDbContextAsync())
        {
            sql = IsSqlServer(db);
        }
        string serverProblem = "";
        if (sql)
        {
            var (problem, file) = await ServerBackupNowAsync(user);
            if (problem.Length == 0)
            {
                return new BackupResult("", file, false, "");
            }
            serverProblem = problem;
        }
        var (copyProblem, copy) = await DataCopyAsync(user);
        return copyProblem.Length == 0
            ? new BackupResult("", copy, true, serverProblem)
            : new BackupResult(serverProblem.Length > 0 ? serverProblem + "\n\n" + copyProblem : copyProblem, "", true, serverProblem);
    }

    /// <summary>The message of BackupRun after a backup.</summary>
    public static string DoneMessage(BackupResult r) =>
        r.DataCopy
            ? (r.ServerProblem.Length > 0 ? r.ServerProblem + "\n\n" : "") +
              "تمت نسخة البيانات وتم التحقق من عدد صفوف كل جدول، ونزّلها من القائمة:\n" + r.File
            : "تمت النسخة الاحتياطية بنجاح وتم التحقق منها:\n" + r.File;

    /// <summary>modBackup.ServerBackupNow: BACKUP DATABASE to [folder]\[database]_yyyy-mm-dd_hhnnss.bak, then RESTORE VERIFYONLY.</summary>
    public async Task<(string Problem, string File)> ServerBackupNowAsync(ActingUser user, string suffix = "")
    {
        await using var db = await factory.CreateDbContextAsync();
        var s = await db.Settings.AsNoTracking().SingleAsync(x => x.SettingID == 1);
        string dbName = DatabaseName(db);
        string folder = ServerBackupFolder(s.BackupFolder);
        string fileName = BackupFileName(dbName + suffix, DateTime.Now, ".bak");
        string backupFile = folder.Length > 0 ? folder + "\\" + fileName : fileName;
        try
        {
            await ExecAsync(db, BackupDatabaseSql(dbName, backupFile));
        }
        catch (DbException ex)
        {
            return ("تعذر عمل النسخة الاحتياطية على الخادم:\n" + ex.Message + "\n\n" +
                    "المجلد يجب أن يكون على جهاز الخادم أو مجلدًا مشتركًا يكتب فيه SQL Server.", backupFile);
        }
        if (folder.Length == 0)                                 // the server's default folder: its full path
        {
            try
            {
                var history = await ServerHistoryAsync(db);
                if (history.Count > 0)
                {
                    backupFile = history[0].File;
                }
            }
            catch (DbException)
            {
                // the history may be hidden: the name alone
            }
        }
        try
        {
            await ExecAsync(db, VerifyBackupSql(backupFile));
        }
        catch (DbException)
        {
            return ("تمت النسخة على الخادم لكن فحصها فشل (RESTORE VERIFYONLY): " + backupFile, backupFile);
        }
        if (suffix.Length == 0 && folder.Length > 0 && Directory.Exists(folder))   // old copies, when the site sees the folder too
        {
            DeleteOld(folder, dbName, ".bak", s.BackupKeepCount);
        }
        Audit.LogAction(db, user, "BACKUP", "Backup", "", backupFile);
        await db.SaveChangesAsync();
        return ("", backupFile);
    }

    private static void DeleteOld(string folder, string baseName, string extension, int keep)
    {
        try
        {
            var names = Directory.GetFiles(folder, baseName + "_????-??-??_??????" + extension).Select(Path.GetFileName).OfType<string>();
            foreach (var old in OldBackups(names, keep))
            {
                File.Delete(Path.Combine(folder, old));
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // as On Error Resume Next: the backup is made, an old copy stays
        }
    }

    private static async Task ExecAsync(RetailDbContext db, string sql)
    {
        await db.Database.OpenConnectionAsync();
        await using var cmd = db.Database.GetDbConnection().CreateCommand();
        cmd.CommandText = sql;
        cmd.CommandTimeout = 0;
        await cmd.ExecuteNonQueryAsync();
    }

    /// <summary>The tables of the program (modBuildSchema.SchemaTableList): every table of the model, in its order.</summary>
    public static List<string> TableList(RetailDbContext db) =>
        db.Model.GetEntityTypes().Where(e => e.GetViewName() is null && e.GetTableName() is not null && !e.IsOwned())
            .Select(e => e.GetTableName()!).Distinct().ToList();

    /// <summary>modBackup.ServerDataCopy on the web: every table copied into a new SQLite file of the same model in the folder of the
    /// site, then the rows of each table counted in both, then the file zipped ([database][suffix]_Data_yyyy-mm-dd_hhnnss.zip) and
    /// the old copies beyond BackupKeepCount deleted. "" on success, with the name of the copy.</summary>
    public async Task<(string Problem, string File)> DataCopyAsync(ActingUser user, string suffix = "")
    {
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "BACKUP"))
        {
            return ("لا تملك صلاحية النسخ الاحتياطي.", "");
        }
        await using var db = await factory.CreateDbContextAsync();
        string stem = BackupFileName(DatabaseName(db) + suffix + "_Data", DateTime.Now, "");
        string dbFile = Path.Combine(options.CopyFolder, stem + ".db");
        string zip = Path.Combine(options.CopyFolder, stem + ".zip");
        string stage = stem + ".zip";
        try
        {
            Directory.CreateDirectory(options.CopyFolder);
            var tables = TableList(db);
            await using (var target = new SqliteConnection("Data Source=" + dbFile + ";Foreign Keys=False;Pooling=False"))
            {
                await target.OpenAsync();
                await using (var model = new RetailDbContext(new DbContextOptionsBuilder<RetailDbContext>().UseSqlite(target).Options))
                {
                    await model.Database.EnsureCreatedAsync();
                }
                await db.Database.OpenConnectionAsync();
                var source = db.Database.GetDbConnection();
                foreach (var t in tables)
                {
                    stage = t;
                    await CopyTableAsync(source, target, t);
                }
                foreach (var t in tables)
                {
                    stage = t;
                    long n = await CountAsync(source, t);
                    long m = await CountAsync(target, t);
                    if (n != m)
                    {
                        return ("نسخة البيانات ناقصة في الجدول " + t + ": " + m + " من " + n + " صف.", "");
                    }
                }
            }
            stage = stem + ".zip";
            using (var archive = ZipFile.Open(zip, ZipArchiveMode.Create))
            {
                archive.CreateEntryFromFile(dbFile, stem + ".db", CompressionLevel.Optimal);
            }
            File.Delete(dbFile);
            DeleteOld(options.CopyFolder, DatabaseName(db) + suffix + "_Data", ".zip", (await db.Settings.AsNoTracking()
                .SingleAsync(x => x.SettingID == 1)).BackupKeepCount);
            Audit.LogAction(db, user, "BACKUP", "Backup", "", stem + ".zip");
            await db.SaveChangesAsync();
            return ("", stem + ".zip");
        }
        catch (Exception ex) when (ex is DbException or IOException or UnauthorizedAccessException or InvalidOperationException)
        {
            return ("تعذرت نسخة البيانات (" + stage + "): " + ex.Message, "");
        }
        finally
        {
            if (File.Exists(dbFile))
            {
                try
                {
                    File.Delete(dbFile);
                }
                catch (IOException)
                {
                    // the zip is what counts
                }
            }
        }
    }

    private static async Task CopyTableAsync(DbConnection source, SqliteConnection target, string table)
    {
        var columns = new List<string>();
        await using (var info = target.CreateCommand())
        {
            info.CommandText = "PRAGMA table_info(\"" + table.Replace("\"", "\"\"") + "\")";
            await using var r = await info.ExecuteReaderAsync();
            while (await r.ReadAsync())
            {
                columns.Add(r.GetString(1));
            }
        }
        await using var read = source.CreateCommand();
        read.CommandText = "SELECT * FROM " + SqlName(table);
        read.CommandTimeout = 0;
        await using var reader = await read.ExecuteReaderAsync();
        var map = new List<(int Ordinal, string Name)>();
        for (int i = 0; i < reader.FieldCount; i++)
        {
            string name = reader.GetName(i);
            if (columns.Contains(name, StringComparer.OrdinalIgnoreCase))
            {
                map.Add((i, name));
            }
        }
        await using var tx = (SqliteTransaction)await target.BeginTransactionAsync();
        await using var insert = target.CreateCommand();
        insert.Transaction = tx;
        insert.CommandText = "INSERT INTO \"" + table + "\" (" + string.Join(", ", map.Select(c => "\"" + c.Name + "\"")) + ") VALUES (" +
                             string.Join(", ", map.Select((_, i) => "$p" + i)) + ")";
        var parameters = map.Select((_, i) => insert.Parameters.Add("$p" + i, SqliteType.Text)).ToList();
        while (await reader.ReadAsync())
        {
            for (int i = 0; i < map.Count; i++)
            {
                object v = reader.GetValue(map[i].Ordinal);
                parameters[i].SqliteType = v switch
                {
                    bool or byte or short or int or long => SqliteType.Integer,
                    double or float => SqliteType.Real,
                    byte[] => SqliteType.Blob,
                    _ => SqliteType.Text,
                };
                parameters[i].Value = v switch
                {
                    DateTime d => d.ToString("yyyy-MM-dd HH:mm:ss.FFFFFFF", CultureInfo.InvariantCulture),
                    decimal m => m.ToString(CultureInfo.InvariantCulture),
                    bool b => b ? 1 : 0,
                    _ => v,
                };
            }
            await insert.ExecuteNonQueryAsync();
        }
        await tx.CommitAsync();
    }

    private static async Task<long> CountAsync(DbConnection c, string table)
    {
        await using var cmd = c.CreateCommand();
        cmd.CommandText = "SELECT COUNT(*) FROM " + SqlName(table);
        cmd.CommandTimeout = 0;
        return Convert.ToInt64(await cmd.ExecuteScalarAsync(), CultureInfo.InvariantCulture);
    }

    /// <summary>BackupChooseFolder: the folder the server writes its backups to (as the server sees it). SETTINGS or BACKUP.</summary>
    public async Task<string> SaveFolderAsync(ActingUser user, string? folder)
    {
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "SETTINGS") && !await permissions.HasPermissionAsync(user.EmployeeID, "BACKUP"))
        {
            return "لا تملك صلاحية النسخ الاحتياطي.";
        }
        await using var db = await factory.CreateDbContextAsync();
        var s = await db.Settings.SingleAsync(x => x.SettingID == 1);
        string f = (folder ?? "").Trim();
        s.BackupFolder = f.Length == 0 ? null : f.Length <= 255 ? f : f[..255];
        Audit.LogAction(db, user, "BACKUP_FOLDER", "Settings", "1", f);
        await db.SaveChangesAsync();
        return "";
    }

    /// <summary>BackupRestoreSelected + modBackup.ServerRestore: an administrator, on a server that allows it, after a safety backup
    /// (_BeforeRestore); run from master, then every connection of the site is dropped. "" when done.</summary>
    public async Task<string> RestoreAsync(ActingUser user, string? backupFile)
    {
        string file = (backupFile ?? "").Trim();
        if (file.Length == 0)
        {
            return "اختر النسخة من القائمة أولًا.";
        }
        string connection;
        string dbName;
        await using (var db = await factory.CreateDbContextAsync())
        {
            if (!IsSqlServer(db) || !options.AllowRestore)
            {
                return "الاستعادة من الويب معطّلة على هذا الخادم: استعد النسخة من Access أو من إدارة SQL Server.";
            }
            if (!await permissions.IsAdministratorAsync(user.EmployeeID))
            {
                return "الاستعادة لمدير النظام فقط.";
            }
            connection = db.Database.GetConnectionString() ?? "";
            dbName = DatabaseName(db);
        }
        var (safetyProblem, safety) = await ServerBackupNowAsync(user, "_BeforeRestore");
        if (safetyProblem.Length > 0)
        {
            return "تعذرت النسخة الوقائية قبل الاستعادة، فلم تتم الاستعادة: " + safetyProblem;
        }
        await using (var db = await factory.CreateDbContextAsync())
        {
            Audit.LogAction(db, user, "RESTORE", "Backup", "", file);
            await db.SaveChangesAsync();
        }
        try
        {
            var b = new Microsoft.Data.SqlClient.SqlConnectionStringBuilder(connection) { InitialCatalog = "master", Pooling = false };
            await using var master = new Microsoft.Data.SqlClient.SqlConnection(b.ConnectionString);
            await master.OpenAsync();
            await using var cmd = master.CreateCommand();
            cmd.CommandText = RestoreDatabaseSql(dbName, file);
            cmd.CommandTimeout = 0;
            await cmd.ExecuteNonQueryAsync();
        }
        catch (DbException ex)
        {
            return "تعذرت الاستعادة على الخادم:\n" + ex.Message + "\n" +
                   "الاستعادة تحتاج صلاحية dbcreator أو sysadmin على الخادم.\n" +
                   "بياناتك الحالية لم تتغير، ونسختها الوقائية: " + safety;
        }
        Microsoft.Data.SqlClient.SqlConnection.ClearAllPools();
        return "";
    }

    /// <summary>The questions of BackupRestoreSelected, before the restore.</summary>
    public static string RestoreQuestion(string file) =>
        "ستُستبدل كل البيانات الحالية بالنسخة:\n" + file + "\n\n" +
        "كل ما سُجّل بعد تاريخ هذه النسخة سيُفقد (تُحفظ نسخة وقائية من البيانات الحالية أولًا).\n" +
        "يجب أن يكون البرنامج مغلقًا على كل الأجهزة الأخرى. هل تريد المتابعة؟";

    /// <summary>The message of BackupRestoreSelected after the restore.</summary>
    public const string RestoredMessage = "تمت الاستعادة. سيُغلق البرنامج الآن، افتحه من جديد.";

    public static string RestoreLastQuestion(string file) => "تأكيد أخير: استعادة النسخة " + file + "؟";
}
