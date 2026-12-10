using System.Data.Common;
using System.Globalization;
using System.Reflection;
using System.Text.RegularExpressions;
using Microsoft.EntityFrameworkCore;

namespace RetailStore.Data.Services;

/// <summary>A table of the program on the database: whether it is there and how many rows it holds (null = not there).</summary>
public sealed record DatabaseTableRow(string Table, bool Exists, long? Rows);

/// <summary>What the database page shows (SqlServerShowState + ServerQueriesProblem + ServerTablesMissing + ServerLiveSince):
/// the server and the database (never the password), the version of the saved-query views on the server and the one of this
/// program, why they do not match ("" = they do), the tables missing and since when the real data is on the server.</summary>
public sealed record DatabaseState(bool SqlServer, string Location, string Server, string Database, string? ServerQueriesVersion,
                                   string ProgramQueriesVersion, string QueriesProblem, int TablesMissing, int Tables,
                                   DateTime? ServerLiveSince);

/// <summary>A run of the upgrade scripts: how many parts ran, of how many, and the message.</summary>
public sealed record ScriptRun(string Problem, int Done, int Total)
{
    public bool Ok => Problem.Length == 0;
}

/// <summary>The database screen of Access on the web (plan 8, batch 8K, docs/109; docs/89 decision 3): frmSqlServer and
/// modSqlServer / modServerQueries as the site needs them. The site already works on its server, so moving the data from an Access
/// file stays in Access (frmSqlServer) and in tools/deploy_web.py; the page shows the state (ServerQueriesProblem, ServerTablesMissing,
/// ServerLiveSince), the rows of each table, and runs the two scripts of this version (dist/sql/RetailStore_Schema.sql, then
/// RetailStore_Queries.sql, carried inside the program) part by part, as SqlServerSchema / RunSchemaScript.</summary>
public sealed class DatabaseStatusService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions)
{
    public const string Form = "frmSqlServer";
    public const string SchemaScript = "RetailStore_Schema.sql";
    public const string QueriesScript = "RetailStore_Queries.sql";

    /// <summary>The question of SqlServerSchema before the scripts run.</summary>
    public const string RunQuestion = "تجهيز قاعدة الخادم من السكربت؟\n";
    public const string RunQuestionNote = "قاعدة جديدة تُنشأ جداولها، وقاعدة موجودة تُرقّى ولا تُحذف بياناتها.";

    /// <summary>The text of a script carried by the program (an embedded copy of dist/sql of this version).</summary>
    public static string ScriptText(string name)
    {
        using var stream = typeof(DatabaseStatusService).Assembly.GetManifestResourceStream(name)
                           ?? throw new InvalidOperationException("The script " + name + " is not in the program.");
        using var reader = new StreamReader(stream, System.Text.Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
        string text = reader.ReadToEnd();
        return text.Length > 0 && text[0] == '﻿' ? text[1..] : text;
    }

    /// <summary>modSqlServer.SplitSqlBatches: the text between the lines that hold only GO (as SSMS and sqlcmd do).</summary>
    public static List<string> SplitBatches(string script)
    {
        var batches = new List<string>();
        var current = new System.Text.StringBuilder();
        foreach (var line in script.Replace("\r\n", "\n").Split('\n'))
        {
            if (line.Trim().Equals("GO", StringComparison.OrdinalIgnoreCase))
            {
                if (current.ToString().Replace("\n", "").Trim().Length > 0)
                {
                    batches.Add(current.ToString());
                }
                current.Clear();
            }
            else
            {
                current.Append(line).Append('\n');
            }
        }
        if (current.ToString().Replace("\n", "").Trim().Length > 0)
        {
            batches.Add(current.ToString());
        }
        return batches;
    }

    /// <summary>The version of the views this program needs (modServerQueryData.SERVER_QUERIES_VERSION): the one its queries script
    /// writes in the view QueriesVersion.</summary>
    public static string ProgramQueriesVersion()
    {
        var m = Regex.Match(ScriptText(QueriesScript), @"SELECT N'([0-9a-f]{12})' AS Version;");
        return m.Success ? m.Groups[1].Value : "";
    }

    /// <summary>modServerQueries.ServerQueriesProblem: "" when the server has the views of this program, else what to do.</summary>
    public static string QueriesProblem(string? serverVersion, string programVersion) =>
        serverVersion is null
            ? "قاعدة الخادم ليس فيها استعلامات البرنامج: شغّل «تجهيز القاعدة» أولًا (ملف RetailStore_Queries.sql)."
            : serverVersion != programVersion
                ? "استعلامات قاعدة الخادم من نسخة أخرى من البرنامج: شغّل «تجهيز القاعدة» بسكربت هذه النسخة."
                : "";

    /// <summary>SqlServerShowState and the checks of the screen.</summary>
    public async Task<DatabaseState> StateAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        bool sql = BackupService.IsSqlServer(db);
        var c = db.Database.GetDbConnection();
        var tables = BackupService.TableList(db);
        var present = await PresentTablesAsync(db);
        int missing = tables.Count(t => !present.Contains(t));
        string? serverVersion = null;
        string programVersion = ProgramQueriesVersion();
        string problem = "";
        if (sql)
        {
            serverVersion = await ScalarTextAsync(db, "SELECT Version FROM [dbo].[QueriesVersion]");
            problem = QueriesProblem(serverVersion, programVersion);
        }
        DateTime? live = present.Contains("Settings")
            ? await db.Settings.AsNoTracking().Where(s => s.SettingID == 1).Select(s => s.ServerLiveSince).FirstOrDefaultAsync()
            : null;
        return new DatabaseState(sql, BackupService.DataLocation(db), sql ? c.DataSource : "",
                                 sql ? c.Database : Path.GetFileName(c.DataSource ?? ""), serverVersion, programVersion, problem, missing,
                                 tables.Count, live);
    }

    /// <summary>The tables of the program with their rows (the comparison of the screen: a table missing is one the script did not
    /// make yet, as ServerTablesMissing).</summary>
    public async Task<List<DatabaseTableRow>> TablesAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        var present = await PresentTablesAsync(db);
        var rows = new List<DatabaseTableRow>();
        await db.Database.OpenConnectionAsync();
        foreach (var t in BackupService.TableList(db))
        {
            long? n = null;
            if (present.Contains(t))
            {
                await using var cmd = db.Database.GetDbConnection().CreateCommand();
                cmd.CommandText = "SELECT COUNT(*) FROM " + BackupService.SqlName(t);
                cmd.CommandTimeout = 0;
                n = Convert.ToInt64(await cmd.ExecuteScalarAsync(), CultureInfo.InvariantCulture);
            }
            rows.Add(new DatabaseTableRow(t, present.Contains(t), n));
        }
        return rows;
    }

    private static async Task<HashSet<string>> PresentTablesAsync(RetailDbContext db)
    {
        var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        await db.Database.OpenConnectionAsync();
        await using var cmd = db.Database.GetDbConnection().CreateCommand();
        cmd.CommandText = BackupService.IsSqlServer(db)
            ? "SELECT name FROM sys.tables WHERE schema_id = SCHEMA_ID(N'dbo')"
            : "SELECT name FROM sqlite_master WHERE type = 'table'";
        await using var r = await cmd.ExecuteReaderAsync();
        while (await r.ReadAsync())
        {
            set.Add(r.GetString(0));
        }
        return set;
    }

    private static async Task<string?> ScalarTextAsync(RetailDbContext db, string sql)
    {
        try
        {
            await db.Database.OpenConnectionAsync();
            await using var cmd = db.Database.GetDbConnection().CreateCommand();
            cmd.CommandText = sql;
            cmd.CommandTimeout = 30;
            return await cmd.ExecuteScalarAsync() is { } v and not DBNull ? Convert.ToString(v, CultureInfo.InvariantCulture) : null;
        }
        catch (DbException)
        {
            return null;
        }
    }

    /// <summary>SqlServerSchema: RunSchemaScript of the database script, then of the queries script (the views of docs/71), part by part
    /// in autocommit; the first part that fails stops it with its number. Progress gets (parts done, parts in all).</summary>
    public async Task<ScriptRun> RunScriptsAsync(ActingUser user, IProgress<(int Done, int Total)>? progress = null,
                                                 CancellationToken ct = default)
    {
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "SQL_SERVER"))
        {
            return new ScriptRun("لا تملك صلاحية قاعدة SQL Server.", 0, 0);
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!BackupService.IsSqlServer(db))
        {
            return new ScriptRun("الموقع يعمل على قاعدة تجربة SQLite: سكربتات SQL Server تعمل على قاعدة SQL Server فقط.", 0, 0);
        }
        var schema = SplitBatches(ScriptText(SchemaScript));
        var queries = SplitBatches(ScriptText(QueriesScript));
        int total = schema.Count + queries.Count;
        int done = 0;
        await db.Database.OpenConnectionAsync(ct);
        var connection = db.Database.GetDbConnection();
        foreach (var (batches, offset) in new[] { (schema, 0), (queries, schema.Count) })
        {
            for (int i = 0; i < batches.Count; i++)
            {
                try
                {
                    await using var cmd = connection.CreateCommand();
                    cmd.CommandText = batches[i];
                    cmd.CommandTimeout = 0;
                    await cmd.ExecuteNonQueryAsync(ct);
                }
                catch (DbException ex)
                {
                    return new ScriptRun("توقف السكربت في الجزء " + (offset + i + 1) + " من " + total + ":\n" + ex.Message, done, total);
                }
                done++;
                progress?.Report((done, total));
            }
        }
        Audit.LogAction(db, user, "SQL_SCHEMA", "SqlServer", connection.Database, done.ToString(CultureInfo.InvariantCulture));
        await db.SaveChangesAsync(ct);
        return new ScriptRun("", done, total);
    }

    /// <summary>The message of SqlServerSchema after the scripts ran.</summary>
    public static string DoneMessage(int parts) => "تم تجهيز القاعدة (" + parts + " جزءًا من السكربت).";
}
