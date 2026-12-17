"""Attachments (docs/126, module 17 of docs/69): the Python mirror of the rules of modAttachments (VBA) and
AttachmentService (C#). A file - the picture of a supplier invoice, a contract, a cheque - is kept inside the database
(Attachments.FileData, the bytes in Base64 text without line breaks), so Access on the office computers, the web on its host
and SQL Server see the same file; it is attached to one record of a kind (KINDS) by its id.

  * the kinds: the table, its key and the field of its number (None: a customer, supplier or employee shown by name);
  * the checks of an attachment, in their order: the permission, the kind, the record chosen and found, the file name, its
    extension (ALLOWED_EXTENSIONS: pictures, PDF, Word / Excel / text documents; never a program), an empty file, the size
    limit of the settings (Settings.AttachMaxKB, 10 to 10240);
  * a delete: the permission, the attachment found, its owner or a user with SETTINGS;
  * the limit: changed only with SETTINGS;
  * the file name without its folder, the content type of an extension, the size shown in KB.
"""
import base64
import re

# code, caption, table, key field, number field (None = the name of the party)
KINDS = [
    ("PURCHASE", "فاتورة شراء", "PurchaseInvoices", "PurchaseInvoiceID", "InvoiceNumber"),
    ("SALE", "فاتورة بيع", "SalesInvoices", "SalesInvoiceID", "InvoiceNumber"),
    ("PURCHASE_ORDER", "أمر شراء", "PurchaseOrders", "PurchaseOrderID", "OrderNumber"),
    ("EXPENSE", "مصروف", "Expenses", "ExpenseID", "ExpenseNumber"),
    ("CASH_VOUCHER", "سند نقدية", "CashVouchers", "CashVoucherID", "VoucherNumber"),
    ("CHEQUE", "شيك", "Cheques", "ChequeID", "ChequeRef"),
    ("MANUAL_ENTRY", "قيد يدوي", "ManualEntries", "ManualEntryID", "EntryNumber"),
    ("ASSET", "أصل ثابت", "FixedAssets", "AssetID", "AssetCode"),
    ("CONTRACT", "عقد موظف", "EmployeeContracts", "ContractID", "ContractNumber"),
    ("EMPLOYEE", "موظف", "Employees", "EmployeeID", None),
    ("CUSTOMER", "عميل", "Customers", "CustomerID", None),
    ("SUPPLIER", "مورد", "Suppliers", "SupplierID", None),
]
KIND_CODES = [k[0] for k in KINDS]

ALLOWED_EXTENSIONS = ["pdf", "jpg", "jpeg", "png", "gif", "bmp", "tif", "tiff", "webp", "heic",
                      "doc", "docx", "xls", "xlsx", "csv", "txt", "rtf", "odt", "ods"]

CONTENT_TYPES = {
    "pdf": "application/pdf", "jpg": "image/jpeg", "jpeg": "image/jpeg", "png": "image/png", "gif": "image/gif",
    "bmp": "image/bmp", "tif": "image/tiff", "tiff": "image/tiff", "webp": "image/webp", "heic": "image/heic",
    "doc": "application/msword",
    "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "xls": "application/vnd.ms-excel",
    "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "csv": "text/csv", "txt": "text/plain", "rtf": "application/rtf",
    "odt": "application/vnd.oasis.opendocument.text", "ods": "application/vnd.oasis.opendocument.spreadsheet",
}

MIN_KB, MAX_KB, DEFAULT_KB = 10, 10240, 2048

MSG_PERMISSION = "ليست لديك صلاحية المرفقات."
MSG_KIND = "اختر نوع المستند."
MSG_RECORD = "اختر المستند أو السجل."
MSG_NOT_FOUND = "المستند أو السجل غير موجود."
MSG_FILE = "اختر الملف."
MSG_EXTENSION = "نوع الملف غير مسموح: صور وPDF ومستندات Word وExcel والنصوص فقط."
MSG_EMPTY = "الملف فارغ."
MSG_SIZE_A = "حجم الملف أكبر من الحد المسموح:"
MSG_SIZE_B = "كيلوبايت."
ATTACH_MESSAGES = [MSG_PERMISSION, MSG_KIND, MSG_RECORD, MSG_NOT_FOUND, MSG_FILE, MSG_EXTENSION, MSG_EMPTY, MSG_SIZE_A]

MSG_NO_ATTACHMENT = "المرفق غير موجود."
MSG_DELETE_OWNER = "يحذف المرفق من أضافه أو من يملك صلاحية الإعدادات."
DELETE_MESSAGES = [MSG_PERMISSION, MSG_NO_ATTACHMENT, MSG_DELETE_OWNER]

MSG_SETTINGS = "ليست لديك صلاحية الإعدادات."
MSG_LIMIT = "الحد الأقصى للمرفق من 10 إلى 10240 كيلوبايت."
LIMIT_MESSAGES = [MSG_SETTINGS, MSG_LIMIT]


def kind(code):
    for k in KINDS:
        if k[0] == code:
            return k
    return None


def file_name(path):
    """The name of the file without its folder (both slashes), trimmed, at most 255 characters (the extension kept)."""
    name = re.split(r"[\\/]", (path or "").strip())[-1].strip()
    if len(name) > 255:
        ext = extension(name)
        keep = 255 - (len(ext) + 1 if ext else 0)
        name = name[:keep] + ("." + ext if ext else "")
    return name


def extension(name):
    """The extension in lower case, without its dot; '' when none."""
    name = name or ""
    dot = name.rfind(".")
    if dot <= 0 or dot == len(name) - 1:
        return ""
    return name[dot + 1:].lower()


def extension_ok(name):
    return extension(name) in ALLOWED_EXTENSIONS


def content_type(name):
    return CONTENT_TYPES.get(extension(name), "application/octet-stream")


def size_message(max_kb):
    return MSG_SIZE_A + " " + str(max_kb) + " " + MSG_SIZE_B


def attach_problem(can, kind_code, doc_id, found, name, size, max_kb):
    """modAttachments.AttachmentProblem, in its order."""
    if not can:
        return MSG_PERMISSION
    if kind(kind_code) is None:
        return MSG_KIND
    if not doc_id or doc_id <= 0:
        return MSG_RECORD
    if not found:
        return MSG_NOT_FOUND
    if not file_name(name):
        return MSG_FILE
    if not extension_ok(file_name(name)):
        return MSG_EXTENSION
    if size <= 0:
        return MSG_EMPTY
    if size > max_kb * 1024:
        return size_message(max_kb)
    return ""


def delete_problem(can, found, owner_id, user_id, can_settings):
    if not can:
        return MSG_PERMISSION
    if not found:
        return MSG_NO_ATTACHMENT
    if owner_id != user_id and not can_settings:
        return MSG_DELETE_OWNER
    return ""


def limit_problem(can_settings, kb):
    if not can_settings:
        return MSG_SETTINGS
    if kb is None or kb != int(kb) or not MIN_KB <= kb <= MAX_KB:
        return MSG_LIMIT
    return ""


def size_kb(size):
    """The size shown in KB with one decimal, half away from zero (VBA Format "#,##0.0")."""
    tenths = int(size * 10 / 1024 + 0.5)
    return tenths / 10


def encode(data: bytes) -> str:
    """The text kept in FileData: Base64 without line breaks."""
    return base64.b64encode(data).decode("ascii")


def decode(text: str) -> bytes:
    return base64.b64decode(re.sub(r"\s", "", text or ""))
