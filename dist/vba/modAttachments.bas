Attribute VB_Name = "modAttachments"
'==============================================================================
' modAttachments  -  Retail Store Management System
'
' Attachments (docs/126, module 17 of docs/69). The same rules live in Python (tools/attachment_reference.py) and C#
' (RetailStore.Data/Services/AttachmentService.cs).
'   A file - the picture of a supplier invoice, a contract, a cheque - is kept inside the database (Attachments.FileData,
'   its bytes in Base64 text without line breaks), so Access, the web and SQL Server see the same file. It belongs to one
'   record of a kind (AttachKindTable): a purchase or sales invoice, a purchase order, an expense, a cash voucher, a cheque,
'   a manual entry, a fixed asset, an employee contract, an employee, a customer, a supplier; DocNumber keeps the number
'   of the document on the day (an attachment stays after its document is deleted).
'   The checks (AttachmentProblem, in order): the permission ATTACHMENTS, the kind, the record chosen and found, the file
'   name, its extension (ATTACH_EXTENSIONS: pictures, PDF, Word / Excel / text; never a program), an empty file, the
'   largest size (Settings.AttachMaxKB, 10 to 10240 KB, changed with SETTINGS). A delete: ATTACHMENTS, then its owner or
'   SETTINGS. The audit never copies the content (modAudit.SkippedField "FileData").
' Screen frmAttachments (accounting hub; OpenArgs "KIND|ID" from the purchase view, the cheques, the human resources
' screen: OpenAttachments), report ATTACHMENTS.
'==============================================================================
Option Compare Database
Option Explicit

Private Const ATTACH_KINDS As String = ";PURCHASE;SALE;PURCHASE_ORDER;EXPENSE;CASH_VOUCHER;CHEQUE;MANUAL_ENTRY;ASSET;CONTRACT;EMPLOYEE;CUSTOMER;SUPPLIER;"
Private Const ATTACH_EXTENSIONS As String = ";pdf;jpg;jpeg;png;gif;bmp;tif;tiff;webp;heic;doc;docx;xls;xlsx;csv;txt;rtf;odt;ods;"
Private Const ATTACH_MIN_KB As Long = 10
Private Const ATTACH_MAX_KB As Long = 10240

'------------------------------------------------------------------------------
' The kinds
'------------------------------------------------------------------------------
Public Function AttachKindOk(ByVal DocType As Variant) As Boolean
    If IsNull(DocType) Then Exit Function
    AttachKindOk = (Len(CStr(DocType)) > 0 And InStr(ATTACH_KINDS, ";" & CStr(DocType) & ";") > 0)
End Function

Public Function AttachKindTable(ByVal DocType As String) As String
    Select Case DocType
        Case "PURCHASE": AttachKindTable = "PurchaseInvoices"
        Case "SALE": AttachKindTable = "SalesInvoices"
        Case "PURCHASE_ORDER": AttachKindTable = "PurchaseOrders"
        Case "EXPENSE": AttachKindTable = "Expenses"
        Case "CASH_VOUCHER": AttachKindTable = "CashVouchers"
        Case "CHEQUE": AttachKindTable = "Cheques"
        Case "MANUAL_ENTRY": AttachKindTable = "ManualEntries"
        Case "ASSET": AttachKindTable = "FixedAssets"
        Case "CONTRACT": AttachKindTable = "EmployeeContracts"
        Case "EMPLOYEE": AttachKindTable = "Employees"
        Case "CUSTOMER": AttachKindTable = "Customers"
        Case "SUPPLIER": AttachKindTable = "Suppliers"
    End Select
End Function

Public Function AttachKindKey(ByVal DocType As String) As String
    Select Case DocType
        Case "PURCHASE": AttachKindKey = "PurchaseInvoiceID"
        Case "SALE": AttachKindKey = "SalesInvoiceID"
        Case "PURCHASE_ORDER": AttachKindKey = "PurchaseOrderID"
        Case "EXPENSE": AttachKindKey = "ExpenseID"
        Case "CASH_VOUCHER": AttachKindKey = "CashVoucherID"
        Case "CHEQUE": AttachKindKey = "ChequeID"
        Case "MANUAL_ENTRY": AttachKindKey = "ManualEntryID"
        Case "ASSET": AttachKindKey = "AssetID"
        Case "CONTRACT": AttachKindKey = "ContractID"
        Case "EMPLOYEE": AttachKindKey = "EmployeeID"
        Case "CUSTOMER": AttachKindKey = "CustomerID"
        Case "SUPPLIER": AttachKindKey = "SupplierID"
    End Select
End Function

Public Function AttachKindNumber(ByVal DocType As String) As String
    ' The field of the number of the document; "" = a party shown by its name.
    Select Case DocType
        Case "PURCHASE", "SALE": AttachKindNumber = "InvoiceNumber"
        Case "PURCHASE_ORDER": AttachKindNumber = "OrderNumber"
        Case "EXPENSE": AttachKindNumber = "ExpenseNumber"
        Case "CASH_VOUCHER": AttachKindNumber = "VoucherNumber"
        Case "CHEQUE": AttachKindNumber = "ChequeRef"
        Case "MANUAL_ENTRY": AttachKindNumber = "EntryNumber"
        Case "ASSET": AttachKindNumber = "AssetCode"
        Case "CONTRACT": AttachKindNumber = "ContractNumber"
    End Select
End Function

Public Function AttachRecordExists(ByVal DocType As String, ByVal DocID As Long) As Boolean
    If Not AttachKindOk(DocType) Then Exit Function
    AttachRecordExists = (Nz(DbValue("SELECT COUNT(*) FROM [" & AttachKindTable(DocType) & "] WHERE [" & AttachKindKey(DocType) & _
                                     "] = " & DocID), 0) > 0)
End Function

Public Function AttachRecordRows(ByVal DocType As String) As String
    ' The records of a kind for cboRecord: the newest documents first, the parties by name (through Tr).
    Dim num As String
    num = AttachKindNumber(DocType)
    Select Case DocType
        Case "CUSTOMER"
            AttachRecordRows = Tr("SELECT CustomerID, CustomerName FROM [@Customers] ORDER BY CustomerName")
        Case "SUPPLIER"
            AttachRecordRows = Tr("SELECT SupplierID, SupplierName FROM [@Suppliers] ORDER BY SupplierName")
        Case "EMPLOYEE"
            AttachRecordRows = "SELECT EmployeeID, EmployeeName FROM Employees WHERE IsDeveloper = 0 ORDER BY EmployeeName"
        Case Else
            If Len(num) > 0 Then
                AttachRecordRows = "SELECT [" & AttachKindKey(DocType) & "], [" & num & "] FROM [" & AttachKindTable(DocType) & _
                                   "] ORDER BY [" & AttachKindKey(DocType) & "] DESC"
            End If
    End Select
End Function

'------------------------------------------------------------------------------
' The rules
'------------------------------------------------------------------------------
Public Function AttachFileName(ByVal Path As String) As String
    ' The name of the file without its folder, at most 255 characters with its extension kept.
    Dim nm As String, ext As String, p As Long
    nm = Trim$(Path)
    p = InStrRev(Replace(nm, "/", "\"), "\")
    If p > 0 Then nm = Trim$(Mid$(nm, p + 1))
    If Len(nm) > 255 Then
        ext = AttachExtension(nm)
        If Len(ext) > 0 Then
            nm = Left$(nm, 255 - Len(ext) - 1) & "." & ext
        Else
            nm = Left$(nm, 255)
        End If
    End If
    AttachFileName = nm
End Function

Public Function AttachExtension(ByVal FileName As String) As String
    ' The extension in lower case without its dot; "" when none.
    Dim p As Long
    p = InStrRev(FileName, ".")
    If p <= 1 Or p = Len(FileName) Then Exit Function
    AttachExtension = LCase$(Mid$(FileName, p + 1))
End Function

Public Function AttachExtensionOk(ByVal FileName As String) As Boolean
    Dim ext As String
    ext = AttachExtension(FileName)
    If Len(ext) = 0 Or InStr(ext, ";") > 0 Then Exit Function
    AttachExtensionOk = (InStr(ATTACH_EXTENSIONS, ";" & ext & ";") > 0)
End Function

Public Function AttachMaxKB() As Long
    AttachMaxKB = Nz(SettingValue("AttachMaxKB"), 2048)
End Function

Public Function AttachSizeMessage(ByVal MaxKB As Long) As String
    AttachSizeMessage = "ÕÃ„ «·„·› √ﬂ»— „‰ «·Õœ «·„”„ÊÕ:" & " " & MaxKB & " " & "ﬂÌ·Ê»«Ì ."
End Function

Public Function AttachmentProblem(ByVal DocType As Variant, ByVal DocID As Long, ByVal FileName As String, _
                                  ByVal SizeBytes As Double) As String
    Dim maxKb As Long
    If Not HasPermission("ATTACHMENTS") Then
        AttachmentProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ… «·„—›ﬁ« ."
    ElseIf Not AttachKindOk(DocType) Then
        AttachmentProblem = "«Œ — ‰Ê⁄ «·„” ‰œ."
    ElseIf DocID <= 0 Then
        AttachmentProblem = "«Œ — «·„” ‰œ √Ê «·”Ã·."
    ElseIf Not AttachRecordExists(CStr(DocType), DocID) Then
        AttachmentProblem = "«·„” ‰œ √Ê «·”Ã· €Ì— „ÊÃÊœ."
    ElseIf Len(AttachFileName(FileName)) = 0 Then
        AttachmentProblem = "«Œ — «·„·›."
    ElseIf Not AttachExtensionOk(AttachFileName(FileName)) Then
        AttachmentProblem = "‰Ê⁄ «·„·› €Ì— „”„ÊÕ: ’Ê— ÊPDF Ê„” ‰œ«  Word ÊExcel Ê«·‰’Ê’ ›ﬁÿ."
    ElseIf SizeBytes <= 0 Then
        AttachmentProblem = "«·„·› ›«—€."
    Else
        maxKb = AttachMaxKB()
        If SizeBytes > CDbl(maxKb) * 1024 Then AttachmentProblem = AttachSizeMessage(maxKb)
    End If
End Function

Public Function AttachDeleteProblem(ByVal AttachmentID As Long) As String
    Dim owner As Variant
    If Not HasPermission("ATTACHMENTS") Then
        AttachDeleteProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ… «·„—›ﬁ« ."
        Exit Function
    End If
    owner = DbValue("SELECT CreatedBy FROM Attachments WHERE AttachmentID = " & AttachmentID)
    If IsNull(owner) Then
        AttachDeleteProblem = "«·„—›ﬁ €Ì— „ÊÃÊœ."
    ElseIf CLng(owner) <> CurrentUserID() And Not HasPermission("SETTINGS") Then
        AttachDeleteProblem = "ÌÕ–› «·„—›ﬁ „‰ √÷«›Â √Ê „‰ Ì„·ﬂ ’·«ÕÌ… «·≈⁄œ«œ« ."
    End If
End Function

Public Function AttachLimitProblem(ByVal MaxKB As Variant) As String
    If Not HasPermission("SETTINGS") Then
        AttachLimitProblem = "·Ì”  ·œÌﬂ ’·«ÕÌ… «·≈⁄œ«œ« ."
    ElseIf Not IsNumeric(Nz(MaxKB, "")) Then
        AttachLimitProblem = "«·Õœ «·√ﬁ’Ï ··„—›ﬁ „‰ 10 ≈·Ï 10240 ﬂÌ·Ê»«Ì ."
    ElseIf CDbl(MaxKB) <> Int(CDbl(MaxKB)) Or CDbl(MaxKB) < ATTACH_MIN_KB Or CDbl(MaxKB) > ATTACH_MAX_KB Then
        AttachLimitProblem = "«·Õœ «·√ﬁ’Ï ··„—›ﬁ „‰ 10 ≈·Ï 10240 ﬂÌ·Ê»«Ì ."
    End If
End Function

'------------------------------------------------------------------------------
' The file <-> its Base64 text (ADODB.Stream for the bytes, MSXML for the Base64: fast for a big file)
'------------------------------------------------------------------------------
Public Function AttachFileToBase64(ByVal Path As String) As String
    Dim st As Object, doc As Object, el As Object, data() As Byte
    If FileLen(Path) = 0 Then Exit Function
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1                                                ' binary
    st.Open
    st.LoadFromFile Path
    data = st.Read
    st.Close
    Set doc = CreateObject("MSXML2.DOMDocument")
    Set el = doc.createElement("b64")
    el.DataType = "bin.base64"
    el.nodeTypedValue = data
    AttachFileToBase64 = Replace(Replace(el.Text, vbLf, ""), vbCr, "")
End Function

Public Sub AttachBase64ToFile(ByVal Text As String, ByVal Path As String)
    Dim st As Object, doc As Object, el As Object
    Set doc = CreateObject("MSXML2.DOMDocument")
    Set el = doc.createElement("b64")
    el.DataType = "bin.base64"
    el.Text = Text
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1
    st.Open
    st.Write el.nodeTypedValue
    st.SaveToFile Path, 2                                      ' adSaveCreateOverWrite
    st.Close
End Sub

Private Function AttachSafeName(ByVal FileName As String) As String
    ' A name Windows accepts for the copy written to open the file.
    Dim i As Long, ch As String, out As String
    For i = 1 To Len(FileName)
        ch = Mid$(FileName, i, 1)
        If InStr("\/:*?""<>|", ch) > 0 Or AscW(ch) < 32 Then
            out = out & "_"
        Else
            out = out & ch
        End If
    Next
    AttachSafeName = out
End Function

'------------------------------------------------------------------------------
' Saving and deleting
'------------------------------------------------------------------------------
Public Function SaveAttachmentData(ByVal DocType As String, ByVal DocID As Long, ByVal FileName As String, _
                                   ByVal SizeBytes As Long, ByVal Data As String, ByVal Description As Variant, _
                                   ByRef NewID As Long) As String
    ' The row of an attachment whose content is already read (Base64). Checked first.
    Dim rs As DAO.Recordset, msg As String, nm As String, num As String
    NewID = 0
    nm = AttachFileName(FileName)
    msg = AttachmentProblem(DocType, DocID, nm, SizeBytes)
    If Len(msg) > 0 Then
        SaveAttachmentData = msg
        Exit Function
    End If
    If Len(AttachKindNumber(DocType)) > 0 Then
        num = Nz(DbValue("SELECT [" & AttachKindNumber(DocType) & "] FROM [" & AttachKindTable(DocType) & "] WHERE [" & _
                         AttachKindKey(DocType) & "] = " & DocID), "")
    End If
    Set rs = CurrentDb.OpenRecordset("Attachments", dbOpenDynaset, dbAppendOnly + dbSeeChanges)
    rs.AddNew
    rs!DocType = DocType
    rs!DocID = DocID
    If Len(num) > 0 Then rs!DocNumber = Left$(num, 30)
    rs!FileName = nm
    rs!FileExt = Left$(AttachExtension(nm), 10)
    rs!FileSize = SizeBytes
    rs!FileData = Data
    If Len(Trim$(Nz(Description, ""))) > 0 Then rs!Description = Left$(Trim$(Description), 255)
    rs!CreatedBy = CurrentUserID()
    rs!CreatedAt = Now
    rs.Update
    rs.Bookmark = rs.LastModified
    NewID = rs!AttachmentID
    rs.Close
    LogAction "ATTACHMENT_ADD", "Attachments", CStr(NewID), DocType & " " & DocID & " " & nm & " (" & SizeBytes & ")"
End Function

Public Function SaveAttachment(ByVal DocType As String, ByVal DocID As Long, ByVal Path As String, _
                               ByVal Description As Variant, ByRef NewID As Long) As String
    ' A file of this computer: checked by its name and size before it is read.
    Dim msg As String, size As Double
    NewID = 0
    If Len(Path) > 0 Then
        If Len(Dir$(Path)) > 0 Then size = FileLen(Path)
    End If
    msg = AttachmentProblem(DocType, DocID, Path, size)
    If Len(msg) > 0 Then
        SaveAttachment = msg
        Exit Function
    End If
    SaveAttachment = SaveAttachmentData(DocType, DocID, Path, CLng(size), AttachFileToBase64(Path), Description, NewID)
End Function

Public Function DeleteAttachment(ByVal AttachmentID As Long) As String
    Dim auditBefore As Collection, msg As String
    msg = AttachDeleteProblem(AttachmentID)
    If Len(msg) > 0 Then
        DeleteAttachment = msg
        Exit Function
    End If
    Set auditBefore = AuditSnapshot("Attachments", "AttachmentID", AttachmentID)
    CurrentDb.Execute "DELETE FROM Attachments WHERE AttachmentID = " & AttachmentID, dbFailOnError + dbSeeChanges
    AuditDeleted "ATTACHMENT_DELETE", "Attachments", AttachmentID, auditBefore
End Function

Public Function SaveAttachLimit(ByVal MaxKB As Variant) As String
    Dim before As Collection
    SaveAttachLimit = AttachLimitProblem(MaxKB)
    If Len(SaveAttachLimit) > 0 Then Exit Function
    Set before = AuditSnapshot("Settings", "SettingID", 1)
    CurrentDb.Execute "UPDATE Settings SET AttachMaxKB = " & CLng(MaxKB) & " WHERE SettingID = 1", dbFailOnError + dbSeeChanges
    AuditEdited "ATTACH_SETTINGS", "Settings", "SettingID", 1, before
End Function

Public Function AttachmentCount(ByVal DocType As String, ByVal DocID As Long) As Long
    AttachmentCount = Nz(DbValue("SELECT COUNT(*) FROM Attachments WHERE DocType = " & SqlText(DocType) & " AND DocID = " & DocID), 0)
End Function

Public Function AttachmentTempPath(ByVal AttachmentID As Long) As String
    ' The file written in the temporary folder of the user, to open it.
    Dim folder As String
    folder = Environ$("TEMP") & "\RetailStoreFiles"
    If Len(Dir$(folder, vbDirectory)) = 0 Then MkDir folder
    AttachmentTempPath = folder & "\" & AttachmentID & "_" & _
                         AttachSafeName(Nz(DbValue("SELECT FileName FROM Attachments WHERE AttachmentID = " & AttachmentID), "file"))
End Function

Public Function WriteAttachment(ByVal AttachmentID As Long, ByVal Path As String) As String
    ' The content of an attachment written to a file. "" = done.
    Dim data As Variant
    If Not HasPermission("ATTACHMENTS") Then
        WriteAttachment = "·Ì”  ·œÌﬂ ’·«ÕÌ… «·„—›ﬁ« ."
        Exit Function
    End If
    data = DbValue("SELECT FileData FROM Attachments WHERE AttachmentID = " & AttachmentID)
    If IsNull(data) Then
        WriteAttachment = "«·„—›ﬁ €Ì— „ÊÃÊœ."
        Exit Function
    End If
    AttachBase64ToFile CStr(data), Path
End Function

'------------------------------------------------------------------------------
' Screen frmAttachments
'------------------------------------------------------------------------------
Public Sub OpenAttachments(ByVal DocType As String, ByVal DocID As Variant)
    ' From a document screen: its attachments (OpenArgs "KIND|ID").
    If Nz(DocID, 0) = 0 Then
        ShowWarning "«Œ — «·„” ‰œ √Ê «·”Ã·."
        Exit Sub
    End If
    OpenScreen "frmAttachments", 0, DocType & "|" & CLng(DocID)
End Sub

Public Sub AttachmentsLoad(ByVal frm As Access.Form)
    Dim args As String, p As Long
    Calendar = vbCalGreg
    frm!txtMaxKB.Value = AttachMaxKB()
    frm!txtMaxKB.Locked = Not HasPermission("SETTINGS")
    frm!btnSaveLimit.Enabled = HasPermission("SETTINGS")
    args = Nz(frm.OpenArgs, "")
    p = InStr(args, "|")
    If p > 0 Then
        If AttachKindOk(Left$(args, p - 1)) Then
            frm!cboKind.Value = Left$(args, p - 1)
            frm!cboRecord.RowSource = AttachRecordRows(frm!cboKind.Value)
            frm!cboRecord.Value = Val(Mid$(args, p + 1))
        End If
    Else
        frm!cboKind.Value = "PURCHASE"
        frm!cboRecord.RowSource = AttachRecordRows("PURCHASE")
    End If
    AttachmentsRefresh frm
End Sub

Public Sub AttachmentsKindChanged(ByVal frm As Access.Form)
    frm!cboRecord.Value = Null
    frm!cboRecord.RowSource = AttachRecordRows(Nz(frm!cboKind.Value, ""))
    AttachmentsRefresh frm
End Sub

Public Sub AttachmentsRefresh(ByVal frm As Access.Form)
    Dim kind As String, id As Long, n As Long, total As Double
    kind = Nz(frm!cboKind.Value, "")
    id = Nz(frm!cboRecord.Value, 0)
    frm!lstFiles.RowSource = Tr("SELECT AttachmentID, FileName AS [«”„ «·„·›], FileExt AS [«·‰Ê⁄], " & _
        "Format(SizeKB, '#,##0.0') AS [ﬂÌ·Ê»«Ì ], Description AS [Ê’› «·„·›], CreatorName AS [√÷«›Â], " & _
        "Format(CreatedAt, 'yyyy/mm/dd hh:nn') AS [Êﬁ  «·≈—›«ﬁ] FROM AttachmentListQuery") & _
        " WHERE DocType = " & SqlText(kind) & " AND DocID = " & id & " ORDER BY AttachmentID DESC"
    frm!lstFiles.Value = Null
    If id > 0 Then
        n = AttachmentCount(kind, id)
        total = Nz(DbValue("SELECT Sum(FileSize) FROM Attachments WHERE DocType = " & SqlText(kind) & " AND DocID = " & id), 0)
        frm!lblInfo.Caption = Tr("«·„—›ﬁ« : " & n & "   " & Format$(total / 1024, "#,##0.0") & " ﬂÌ·Ê»«Ì ")
    Else
        frm!lblInfo.Caption = " "
    End If
    frm!lblTotal.Caption = Tr("ﬂ· «·„—›ﬁ« : " & Nz(DbValue("SELECT COUNT(*) FROM Attachments"), 0) & "   " & _
        Format$(Nz(DbValue("SELECT Sum(FileSize) FROM Attachments"), 0) / 1048576, "#,##0.0") & " „ÌÃ«»«Ì ")
End Sub

Public Sub AttachmentAdd(ByVal frm As Access.Form)
    Dim path As String, msg As String, id As Long
    If Not CanScreenAction(frm.Name, "ADD") Then Exit Sub
    msg = AttachmentProblem(frm!cboKind.Value, Nz(frm!cboRecord.Value, 0), "x.pdf", 1)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    With Application.FileDialog(3)          ' msoFileDialogFilePicker
        .Title = Tr("«Œ — «·„·›")
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add Tr("«·’Ê— ÊPDF Ê«·„” ‰œ« "), "*.pdf;*.jpg;*.jpeg;*.png;*.gif;*.bmp;*.tif;*.tiff;*.webp;*.heic;*.doc;*.docx;*.xls;*.xlsx;*.csv;*.txt;*.rtf;*.odt;*.ods"
        If .Show Then path = .SelectedItems(1)
    End With
    If Len(path) = 0 Then Exit Sub
    DoCmd.Hourglass True
    msg = SaveAttachment(frm!cboKind.Value, frm!cboRecord.Value, path, frm!txtDescription.Value, id)
    DoCmd.Hourglass False
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    frm!txtDescription.Value = Null
    AttachmentsRefresh frm
End Sub

Public Sub AttachmentOpen(ByVal frm As Access.Form)
    Dim path As String, msg As String
    If IsNull(frm!lstFiles.Value) Then
        ShowWarning "«Œ — «·„—›ﬁ."
        Exit Sub
    End If
    path = AttachmentTempPath(frm!lstFiles.Value)
    msg = WriteAttachment(frm!lstFiles.Value, path)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    CreateObject("Shell.Application").ShellExecute path
End Sub

Public Sub AttachmentSaveAs(ByVal frm As Access.Form)
    Dim folder As String, msg As String, path As String
    If IsNull(frm!lstFiles.Value) Then
        ShowWarning "«Œ — «·„—›ﬁ."
        Exit Sub
    End If
    With Application.FileDialog(4)          ' msoFileDialogFolderPicker
        .Title = Tr("«Œ — «·„Ã·œ")
        If .Show Then folder = .SelectedItems(1)
    End With
    If Len(folder) = 0 Then Exit Sub
    path = folder & "\" & AttachSafeName(Nz(DbValue("SELECT FileName FROM Attachments WHERE AttachmentID = " & frm!lstFiles.Value), "file"))
    msg = WriteAttachment(frm!lstFiles.Value, path)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ShowInfo Tr("Õı›Ÿ  ‰”Œ… „‰ «·„·› ›Ì:") & vbCrLf & path
End Sub

Public Sub AttachmentDelete(ByVal frm As Access.Form)
    Dim msg As String
    If IsNull(frm!lstFiles.Value) Then
        ShowWarning "«Œ — «·„—›ﬁ."
        Exit Sub
    End If
    If Not CanScreenAction(frm.Name, "DELETE") Then Exit Sub
    If Not AskYesNo("Õ–› «·„—›ﬁ «·„Œ «— ‰Â«∆Ì«ø") Then Exit Sub
    msg = DeleteAttachment(frm!lstFiles.Value)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    AttachmentsRefresh frm
End Sub

Public Sub AttachmentSaveLimit(ByVal frm As Access.Form)
    Dim msg As String
    msg = SaveAttachLimit(frm!txtMaxKB.Value)
    If Len(msg) > 0 Then
        ShowWarning msg
        Exit Sub
    End If
    ShowInfo "Õı›Ÿ «·Õœ «·√ﬁ’Ï ·ÕÃ„ «·„—›ﬁ."
End Sub

'------------------------------------------------------------------------------
' In-Access test (RunAllTests): inside a transaction that is rolled back
'------------------------------------------------------------------------------
Private Sub CheckAttach(ByVal ok As Boolean, ByVal Title As String, ByRef passed As Long, ByRef failed As Long, _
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

Public Function TestAttachments() As Boolean
    Dim ws As DAO.Workspace, inTrans As Boolean, passed As Long, failed As Long, Report As String, msg As String
    Dim selfID As Long, other As Long, sup As Long, id As Long, id2 As Long, path As String, back As String, fh As Integer
    Calendar = vbCalGreg
    EnsureTestUser
    selfID = CurrentUserID()
    g_SilentMode = True
    Debug.Print "=== TestAttachments  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " ==="
    On Error GoTo EH
    CheckAttach AttachExtension("Scan.Invoice.PDF") = "pdf" And AttachExtension("README") = "" And AttachExtension(".env") = "" And _
                AttachExtensionOk("a.JPG") And Not AttachExtensionOk("setup.exe") And Not AttachExtensionOk("a.pdf;exe"), _
                "«„ œ«œ «·„·› «·„”„ÊÕ", passed, failed, Report
    CheckAttach AttachFileName("C:\docs\x\›« Ê—… 15.pdf") = "›« Ê—… 15.pdf" And AttachFileName("a/b/c.png") = "c.png", _
                "«”„ «·„·› »·« «·„Ã·œ", passed, failed, Report
    ' the content: a small file written, read back as Base64 and written again
    path = Environ$("TEMP") & "\retail_attach_test.txt"
    fh = FreeFile
    Open path For Output As #fh
    Print #fh, "RetailStore";
    Close #fh
    CheckAttach AttachFileToBase64(path) = "UmV0YWlsU3RvcmU=", " —„Ì“ Base64 ··„·›", passed, failed, Report
    back = path & ".copy"
    AttachBase64ToFile "UmV0YWlsU3RvcmU=", back
    CheckAttach FileLen(back) = 11, "ﬂ «»… «·„·› „‰ Base64", passed, failed, Report
    Kill back

    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTrans = True
    sup = Nz(DbValue("SELECT Min(SupplierID) FROM Suppliers"), 0)
    CheckAttach AttachmentProblem("INVOICE", 1, "a.pdf", 10) = "«Œ — ‰Ê⁄ «·„” ‰œ.", "«·‰Ê⁄", passed, failed, Report
    CheckAttach AttachmentProblem("SUPPLIER", 0, "a.pdf", 10) = "«Œ — «·„” ‰œ √Ê «·”Ã·.", "«·”Ã·", passed, failed, Report
    CheckAttach AttachmentProblem("SUPPLIER", 999999, "a.pdf", 10) = "«·„” ‰œ √Ê «·”Ã· €Ì— „ÊÃÊœ.", "«·”Ã· €Ì— „ÊÃÊœ", _
                passed, failed, Report
    CheckAttach AttachmentProblem("SUPPLIER", sup, "run.exe", 10) = "‰Ê⁄ «·„·› €Ì— „”„ÊÕ: ’Ê— ÊPDF Ê„” ‰œ«  Word ÊExcel Ê«·‰’Ê’ ›ﬁÿ.", _
                "«·»—«„Ã „„‰Ê⁄…", passed, failed, Report
    CheckAttach AttachmentProblem("SUPPLIER", sup, "a.pdf", 0) = "«·„·› ›«—€.", "«·„·› «·›«—€", passed, failed, Report
    CurrentDb.Execute "UPDATE Settings SET AttachMaxKB = 10 WHERE SettingID = 1", dbFailOnError + dbSeeChanges
    CheckAttach AttachmentProblem("SUPPLIER", sup, "a.pdf", 10241) = AttachSizeMessage(10) And _
                AttachmentProblem("SUPPLIER", sup, "a.pdf", 10240) = "", "«·Õœ «·√ﬁ’Ï ··ÕÃ„", passed, failed, Report
    msg = SaveAttachment("SUPPLIER", sup, path, "TEST ⁄ﬁœ «· Ê—Ìœ", id)
    CheckAttach Len(msg) = 0 And id > 0, "≈—›«ﬁ „·› " & msg, passed, failed, Report
    CheckAttach DbValue("SELECT FileData FROM Attachments WHERE AttachmentID = " & id) = "UmV0YWlsU3RvcmU=" And _
                DbValue("SELECT FileSize FROM Attachments WHERE AttachmentID = " & id) = 11 And _
                DbValue("SELECT FileExt FROM Attachments WHERE AttachmentID = " & id) = "txt" And AttachmentCount("SUPPLIER", sup) >= 1, _
                "„Õ ÊÏ «·„—›ﬁ ÊÕÃ„Â", passed, failed, Report
    CheckAttach Nz(DbValue("SELECT DocLabel FROM AttachmentListQuery WHERE AttachmentID = " & id), "") = _
                Nz(DbValue(Tr("SELECT s.SupplierName FROM [@Suppliers] AS s WHERE s.SupplierID = ") & sup), "-"), "«”„ «·„Ê—œ ›Ì «·ﬁ«∆„…", _
                passed, failed, Report
    msg = SaveAttachmentData("SUPPLIER", sup, "b.png", 3, "AAAA", Null, id2)
    CheckAttach Len(msg) = 0 And id2 > id, "„—›ﬁ À«‰ " & msg, passed, failed, Report
    CheckAttach Len(SaveAttachLimit(5)) > 0 And Len(SaveAttachLimit(1.5)) > 0, "ÕœÊœ «·Õœ «·√ﬁ’Ï", passed, failed, Report
    other = Nz(DbValue("SELECT Min(EmployeeID) FROM Employees WHERE EmployeeID <> " & selfID), 0)
    If other > 0 Then
        CurrentDb.Execute "UPDATE Attachments SET CreatedBy = " & other & " WHERE AttachmentID = " & id2, dbFailOnError + dbSeeChanges
    End If
    msg = DeleteAttachment(id)
    CheckAttach Len(msg) = 0 And Nz(DbValue("SELECT COUNT(*) FROM Attachments WHERE AttachmentID = " & id), 0) = 0, _
                "Õ–› «·„—›ﬁ " & msg, passed, failed, Report
    CheckAttach DeleteAttachment(id) = "«·„—›ﬁ €Ì— „ÊÃÊœ.", "«·„—›ﬁ «·„Õ–Ê›", passed, failed, Report
    If other > 0 Then
        msg = DeleteAttachment(id2)
        CheckAttach Len(msg) = 0, "„‰ Ì„·ﬂ ’·«ÕÌ… «·≈⁄œ«œ«  ÌÕ–› „—›ﬁ €Ì—Â " & msg, passed, failed, Report
    End If
    ws.Rollback
    inTrans = False
    Kill path
    GoTo Done
EH:
    CheckAttach False, "Œÿ√: " & Err.Description, passed, failed, Report
    If inTrans Then ws.Rollback
Done:
    TempVars.Add "UserID", selfID
    g_SilentMode = False
    Debug.Print "--- ‰ÃÕ: " & passed & " | ›‘·: " & failed
    If failed = 0 Then
        TestMsg "Ã„Ì⁄ «Œ »«—«  «·„—›ﬁ«  ‰«ÃÕ… (" & passed & " «Œ »«—«).", vbInformation + MSG_RTL, "TestAttachments"
        TestAttachments = True
    Else
        TestMsg "‰ÃÕ " & passed & " Ê›‘· " & failed & ":" & vbCrLf & vbCrLf & Report, vbExclamation + MSG_RTL, "TestAttachments"
    End If
End Function
