"""Plan 8, batch 8K (docs/109-Web-Backup-Database-Activation.md): the backup, the database and the activations on the web.
  * BackupService answers with the messages of modBackup / modSecurityScreens (frmBackup) and builds the T-SQL of modSqlServer
    (BackupDatabaseSql, VerifyBackupSql, RestoreDatabaseSql, ServerBackupHistorySql); ServerBackupNow keeps its order;
  * DatabaseStatusService answers with the messages of modSqlServer / modServerQueries (frmSqlServer) and carries the two scripts of
    dist/sql of this version; their version is SERVER_QUERIES_VERSION;
  * ActivationService follows RemoveActivation, and nothing of the web makes or checks an activation code (docs/89 decision 1);
  * the pages start with PageHeader and check the Access form; the API names every operation with its permission and leaves the
    restore and the scripts to the pages (decision 7).
The behaviour itself is tested in xUnit (web/tests/RetailStore.Tests/DatabaseAdminTests.cs), run by tests/test_web.py."""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

from test_currency import proc  # noqa: E402
from test_web_cheques import method  # noqa: E402
from test_web_completion import arabic_literals, in_order, read  # noqa: E402

SERVICES = "web/src/RetailStore.Data/Services/"
BACKUP = SERVICES + "BackupService.cs"
DATABASE = SERVICES + "DatabaseStatusService.cs"
ACTIVATION = SERVICES + "ActivationService.cs"
PAGES = "web/src/RetailStore.UI/Pages/Admin/"

# the answers only the web gives (its data copy is a SQLite file to download, a restore needs Backup:AllowRestore and an
# administrator, the scripts need SQL Server, the history of msdb may be hidden on a shared host)
WEB_ONLY = {
    "تعذرت قراءة قائمة النسخ من الخادم: ",
    "تمت نسخة البيانات وتم التحقق من عدد صفوف كل جدول، ونزّلها من القائمة:",
    "الاستعادة من الويب معطّلة على هذا الخادم: استعد النسخة من Access أو من إدارة SQL Server.",
    "الاستعادة لمدير النظام فقط.",
    "الموقع يعمل على قاعدة تجربة SQLite: سكربتات SQL Server تعمل على قاعدة SQL Server فقط.",
    "تفعيل البرنامج لمدير النظام فقط.",          # SaveActivation's own words, the page of an administrator
}


class MessagesTests(unittest.TestCase):
    def test_every_message_is_one_of_the_modules(self):
        for path, sources, at_least in (
                (BACKUP, ["src/vba/modBackup.bas", "src/vba/modSecurityScreens.bas"], 10),
                (DATABASE, ["src/vba/modSqlServer.bas", "src/vba/modServerQueries.bas"], 5),
                (ACTIVATION, ["src/vba/modActivation.bas"], 3)):
            code = "".join(read(s) for s in sources).replace('" & vbCrLf & _\n', "\\n").replace("\" & vbCrLf & \"", "\\n")
            messages = arabic_literals(read(path))
            self.assertGreaterEqual(len(messages), at_least, path)
            for m in messages:
                if m in WEB_ONLY:
                    continue
                with self.subTest(path=path, m=m):
                    parts = [p for p in m.split("\\n") if p.strip()]
                    for p in parts:
                        self.assertIn(p, code)
        self.assertIn("تفعيل البرنامج لمدير النظام فقط.", read("src/vba/modActivation.bas"))

    def test_the_sql_is_that_of_modSqlServer(self):
        code = read(BACKUP)
        vba = read("src/vba/modSqlServer.bas")
        self.assertIn(' WITH COPY_ONLY, INIT, CHECKSUM, NAME = N\'RetailStore\';"', code)
        self.assertIn(" WITH COPY_ONLY, INIT, CHECKSUM, NAME = N'RetailStore';\"", vba)
        for fragment in ("RESTORE VERIFYONLY FROM DISK = ", " WITH CHECKSUM;", " SET SINGLE_USER WITH ROLLBACK IMMEDIATE;",
                         "    RESTORE DATABASE ", " WITH REPLACE;", "    THROW;", " SET MULTI_USER;",
                         "SELECT TOP 100 f.physical_device_name, CONVERT(VARCHAR(19), s.backup_finish_date, 120), ",
                         "CAST(s.backup_size / 1048576.0 AS DECIMAL(12, 1)) FROM msdb.dbo.backupset AS s ",
                         "INNER JOIN msdb.dbo.backupmediafamily AS f ON f.media_set_id = s.media_set_id ",
                         "WHERE s.database_name = DB_NAME() AND s.type = 'D' AND s.name = N'RetailStore' ORDER BY s.backup_finish_date DESC;"):
            with self.subTest(fragment):
                self.assertIn(fragment, code)
                self.assertIn(fragment, vba)

    def test_the_server_backup_keeps_the_order_of_access(self):
        code = read(BACKUP)
        in_order(self, method(code, "public async Task<(string Problem, string File)> ServerBackupNowAsync"),
                 ["BackupFileName(dbName + suffix", "BackupDatabaseSql(dbName, backupFile)", "تعذر عمل النسخة الاحتياطية على الخادم:",
                  "ServerHistoryAsync", "VerifyBackupSql(backupFile)", "تمت النسخة على الخادم لكن فحصها فشل (RESTORE VERIFYONLY): ",
                  "DeleteOld(", '"BACKUP", "Backup"'])
        in_order(self, proc(read("src/vba/modBackup.bas"), "ServerBackupNow"),
                 ["BackupFileName(dbName & Suffix", "BackupDatabaseSql(dbName, BackupFile)", "تعذر عمل النسخة الاحتياطية على الخادم:",
                  "ServerBackupHistorySql", "BackupIsReadable(BackupFile)", "تمت النسخة على الخادم لكن فحصها فشل (RESTORE VERIFYONLY): ",
                  "OldBackups(", '"BACKUP", "Backup"'])
        in_order(self, method(code, "public async Task<string> RestoreAsync"),
                 ["اختر النسخة من القائمة أولًا.", "IsAdministratorAsync", '"_BeforeRestore"',
                  "تعذرت النسخة الوقائية قبل الاستعادة، فلم تتم الاستعادة: ", '"RESTORE", "Backup"', 'InitialCatalog = "master"',
                  "RestoreDatabaseSql(dbName, file)", "تعذرت الاستعادة على الخادم:"])
        in_order(self, proc(read("src/vba/modBackup.bas"), "ServerRestore"),
                 ['"_BeforeRestore"', "تعذرت النسخة الوقائية قبل الاستعادة، فلم تتم الاستعادة: ", '"RESTORE", "Backup"', '"master"',
                  "RestoreDatabaseSql(dbName, BackupFile)", "تعذرت الاستعادة على الخادم:"])
        # the data copy = ServerDataCopy: the permission, every table, then the rows counted in both
        in_order(self, method(code, "public async Task<(string Problem, string File)> DataCopyAsync"),
                 ['"BACKUP"', "لا تملك صلاحية النسخ الاحتياطي.", "CopyTableAsync", "CountAsync(source, t)", "نسخة البيانات ناقصة في الجدول ",
                  '"BACKUP", "Backup"', "تعذرت نسخة البيانات ("])
        in_order(self, proc(read("src/vba/modBackup.bas"), "ServerDataCopy"),
                 ['"BACKUP"', "لا تملك صلاحية النسخ الاحتياطي.", "SELECT * INTO", "SELECT COUNT(*)", "نسخة البيانات ناقصة في الجدول ",
                  '"BACKUP", "Backup"', "تعذرت نسخة البيانات ("])
        in_order(self, method(code, "public async Task<BackupResult> BackupAsync"),
                 ['"BACKUP"', "لا تملك صلاحية النسخ الاحتياطي.", "ServerBackupNowAsync", "DataCopyAsync"])

    def test_the_database_page_runs_the_scripts_of_this_version(self):
        code = read(DATABASE)
        in_order(self, method(code, "public async Task<ScriptRun> RunScriptsAsync"),
                 ['"SQL_SERVER"', "لا تملك صلاحية قاعدة SQL Server.", "SchemaScript", "QueriesScript", "توقف السكربت في الجزء ",
                  '"SQL_SCHEMA", "SqlServer"'])
        in_order(self, proc(read("src/vba/modSqlServer.bas"), "RunSchemaScript"),
                 ['"SQL_SERVER"', "لا تملك صلاحية قاعدة SQL Server.", "SplitSqlBatches", "توقف السكربت في الجزء ",
                  '"SQL_SCHEMA", "SqlServer"'])
        self.assertIn("تجهيز قاعدة الخادم من السكربت؟", proc(read("src/vba/modSqlServer.bas"), "SqlServerSchema"))
        csproj = read("web/src/RetailStore.Data/RetailStore.Data.csproj")
        for script in ("RetailStore_Schema.sql", "RetailStore_Queries.sql"):
            self.assertIn('<EmbeddedResource Include="..\\..\\..\\dist\\sql\\' + script + '" LogicalName="' + script + '"', csproj)
        # the version the web reads from its script is the one Access needs
        import gen_sql_views
        version = re.search(r'SERVER_QUERIES_VERSION As String = "(\w+)"', read("src/vba/modServerQueryData.bas")).group(1)
        self.assertEqual(version, gen_sql_views.views_version())
        self.assertIn(f"SELECT N'{version}' AS Version;", read("dist/sql/RetailStore_Queries.sql"))
        self.assertIn(r"SELECT N'([0-9a-f]{12})' AS Version;", code)

    def test_the_web_makes_no_activation_code(self):
        for path in (ACTIVATION, PAGES + "ActivationPage.razor", "web/src/RetailStore.Web/Api/DatabaseApi.cs"):
            text = read(path)
            for word in ("LICENSE_SECRET", "ActivationCode(", "IsValidCode", "MachineID()"):
                self.assertNotIn(word, text, path)
        in_order(self, method(read(ACTIVATION), "public async Task<string> RemoveAsync"),
                 ["IsAdministratorAsync", "إلغاء التفعيل لمدير النظام فقط.", "اختر الجهاز من القائمة.", '"DEACTIVATE", "Activations"'])
        in_order(self, proc(read("src/vba/modActivation.bas"), "RemoveActivation"),
                 ["IsAdministrator()", "إلغاء التفعيل لمدير النظام فقط.", "اختر الجهاز من القائمة.", '"DEACTIVATE", "Activations"'])


class PagesTests(unittest.TestCase):
    def test_pages_and_api(self):
        nav = read("web/src/RetailStore.UI/Layout/NavGroups.cs")
        work = read("web/src/RetailStore.UI/Services/WorkPages.cs")
        for route, form in (("backup", "frmBackup"), ("database", "frmSqlServer"), ("activation", "frmActivation")):
            self.assertIn('("' + route + '", Icons.Material.Outlined.', nav)
            self.assertIn('new("' + route + '", "' + form + '"', work)
        for page, route, calls in (
                ("BackupPage.razor", "/backup", ("StateAsync", "ListAsync", "BackupAsync", "SaveFolderAsync", "RestoreAsync")),
                ("DatabasePage.razor", "/database", ("StateAsync", "TablesAsync", "RunScriptsAsync")),
                ("ActivationPage.razor", "/activation", ("ListAsync", "RemoveAsync", "IsAdministratorAsync"))):
            with self.subTest(page):
                text = read(PAGES + page)
                self.assertIn('@page "' + route + '"', text)
                self.assertIn("@attribute [Authorize]", text)
                self.assertIn("OpenProblemAsync(", text)
                self.assertIn("<PageHeader", text)
                self.assertNotIn("style=", text)
                self.assertNotIn("AutoFocus", text)
                self.assertIsNone(re.search(r"#[0-9a-fA-F]{3,6}\b", text))
                for call in calls:
                    self.assertIn(call + "(", text)
        backup = read(PAGES + "BackupPage.razor")
        in_order(self, backup, ["RestoreQuestion(row.File)", "RestoreLastQuestion(row.File)", "RestoreAsync("])   # two questions
        self.assertIn('Route = "/backup-files"', read("web/src/RetailStore.Web/BackupDownload.cs"))
        self.assertIn('BackupDownloadRoute = "/backup-files"', backup)
        api = read("web/src/RetailStore.Web/Api/DatabaseApi.cs")
        self.assertEqual(len(re.findall(r"\.Needs\(", api)), 8)
        self.assertEqual(len(re.findall(r"\.WithSummary\(", api)), 8)
        for dangerous in ("RestoreAsync", "RunScriptsAsync", "SaveFolderAsync"):
            self.assertNotIn(dangerous, api)
        self.assertIn("DatabaseApi.Map(secured)", read("web/src/RetailStore.Web/Api/ApiEndpoints.cs"))
        services = read("web/src/RetailStore.UI/ServiceCollectionExtensions.cs")
        for s in ("BackupService", "DatabaseStatusService", "ActivationService"):
            self.assertIn("services.AddScoped<" + s + ">()", services)
        program = read("web/src/RetailStore.Web/Program.cs")
        self.assertIn('builder.Configuration.GetValue("Backup:AllowRestore", false)', program)
        self.assertIn('"App_Data", "Backups"', program)
        self.assertIn("app.MapBackupDownload();", program)


if __name__ == "__main__":
    unittest.main()
