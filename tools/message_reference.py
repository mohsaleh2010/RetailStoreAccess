"""Messages (docs/127, module 16 of docs/69): the Python mirror of the rules of modMessages (VBA) and MessageService (C#).
A message to a customer - his sales invoice, a reminder of what he owes, his order ready, or a free text - is added to
Messages waiting to be sent (PENDING) with its final text and the international number of his mobile, then sent by an SMS
gateway or WhatsApp (a gateway, or the chat link wa.me opened by the user), or it fails (FAILED, sent again) or is cancelled.

  * the kinds, the channels, the statuses and their names;
  * the phone: digits only (Arabic-Indic digits read), + or 00 = an international number, else the country code
    (SA 966, EG 20) instead of a leading 0; 9 to 15 digits, else none;
  * the text: the template of the kind (MessageTemplates) with {CUSTOMER} {STORE} {NUMBER} {DATE} {AMOUNT} {BALANCE}
    {CURRENCY}; a free text up to 500 characters;
  * the checks of a new message, of a sending, of a cancel, of the settings and of a template, in their order;
  * the request to a gateway: the URL with its values URL-encoded, a body (empty = GET; starting with { = JSON, else a
    form), the key in Authorization (Bearer, or as written when it holds a space); 2xx = sent;
  * the WhatsApp chat link.
"""

KINDS = [("INVOICE", "فاتورة بيع"), ("REMINDER", "تذكير بالسداد"), ("ORDER_READY", "جاهزية الطلبية"), ("CUSTOM", "رسالة حرة")]
KIND_CODES = [k for k, _ in KINDS]
TEMPLATE_KINDS = ["INVOICE", "REMINDER", "ORDER_READY"]
DOC_KINDS = ["INVOICE", "ORDER_READY"]
CHANNELS = [("SMS", "رسالة نصية"), ("WHATSAPP", "واتساب")]
CHANNEL_CODES = [c for c, _ in CHANNELS]
STATUSES = [("PENDING", "بانتظار الإرسال"), ("SENT", "أُرسلت"), ("FAILED", "فشل الإرسال"), ("CANCELLED", "ملغاة")]
WA_MODES = ["LINK", "API"]
READY_STATUSES = ["APPROVED", "PREPARING", "PARTIAL"]          # an order is ready from its approval until fully delivered
COUNTRY_CODES = {"SA": "966", "EG": "20"}
MAX_CUSTOM = 500
MAX_TEMPLATE = 255
PLACEHOLDERS = ["CUSTOMER", "STORE", "NUMBER", "DATE", "AMOUNT", "BALANCE", "CURRENCY"]

MSG_PERMISSION = "ليست لديك صلاحية الرسائل."
MSG_KIND = "اختر نوع الرسالة."
MSG_CHANNEL = "اختر قناة الإرسال: رسالة نصية أو واتساب."
MSG_DOC = "اختر المستند."
MSG_DOC_NOT_FOUND = "المستند غير موجود."
MSG_NOT_READY = "الطلبية ليست جاهزة: يُرسل الإشعار بعد اعتمادها وقبل تسليمها كاملة."
MSG_CUSTOMER = "اختر العميل."
MSG_CUSTOMER_NOT_FOUND = "العميل غير موجود."
MSG_NO_BALANCE = "لا يوجد رصيد مستحق على العميل."
MSG_TEXT = "اكتب نص الرسالة."
MSG_TEXT_LONG = "نص الرسالة أطول من 500 حرف."
MSG_PHONE = "رقم جوال العميل غير صحيح أو فارغ."
MSG_PENDING = "توجد رسالة مثلها للعميل نفسه بانتظار الإرسال."
QUEUE_MESSAGES = [MSG_PERMISSION, MSG_KIND, MSG_CHANNEL, MSG_DOC, MSG_DOC_NOT_FOUND, MSG_NOT_READY, MSG_CUSTOMER,
                  MSG_CUSTOMER_NOT_FOUND, MSG_NO_BALANCE, MSG_TEXT,
                  MSG_TEXT_LONG, MSG_PHONE, MSG_PENDING]

MSG_NOT_FOUND = "الرسالة غير موجودة."
MSG_DONE = "أُرسلت هذه الرسالة أو أُلغيت."
MSG_NO_SMS = "لم تُضبط بوابة الرسائل النصية: من إعدادات الرسائل."
MSG_NO_WA = "لم تُضبط بوابة واتساب: من إعدادات الرسائل."
SEND_MESSAGES = [MSG_PERMISSION, MSG_NOT_FOUND, MSG_DONE, MSG_NO_SMS, MSG_NO_WA]

MSG_CANCEL_SENT = "تُلغى الرسالة قبل إرسالها فقط."
CANCEL_MESSAGES = [MSG_PERMISSION, MSG_NOT_FOUND, MSG_CANCEL_SENT]

MSG_SETTINGS = "ليست لديك صلاحية الإعدادات."
MSG_WA_MODE = "اختر طريقة واتساب: رابط المحادثة أو بوابة."
MSG_HTTPS = "عنوان البوابة يبدأ بـ https://"
SETTINGS_MESSAGES = [MSG_SETTINGS, MSG_WA_MODE, MSG_HTTPS]

MSG_TEMPLATE_LONG = "نص القالب أطول من 255 حرفًا."
TEMPLATE_MESSAGES = [MSG_SETTINGS, MSG_KIND, MSG_TEXT, MSG_TEMPLATE_LONG]


def name_of(pairs, code):
    return dict(pairs).get(code, code)


def phone(raw, country="SA"):
    """The international number of a mobile: digits only, or '' when it is not one."""
    s = (raw or "").strip()
    digits = ""
    for ch in s:
        code = ord(ch)
        if 0x30 <= code <= 0x39:
            digits += ch
        elif 0x660 <= code <= 0x669:
            digits += chr(code - 0x660 + 0x30)
        elif 0x6F0 <= code <= 0x6F9:
            digits += chr(code - 0x6F0 + 0x30)
    cc = COUNTRY_CODES.get(country, "966")
    if s.startswith("+"):
        pass
    elif digits.startswith("00"):
        digits = digits[2:]
    elif digits.startswith(cc):
        pass
    elif digits.startswith("0"):
        digits = cc + digits[1:]
    elif digits:
        digits = cc + digits
    if not 9 <= len(digits) <= 15:
        return ""
    return digits


def render(template, values):
    out = template or ""
    for key in PLACEHOLDERS:
        out = out.replace("{" + key + "}", values.get(key, ""))
    return out.strip()


def amount(x):
    """An amount in a message: two decimals with a point, no thousands separator."""
    from decimal import Decimal, ROUND_HALF_UP
    return str(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def queue_problem(can, kind, channel, doc_id=0, doc_found=False, order_status="", customer_id=0, customer_found=False,
                  balance=0, text="", phone_number="", pending=False):
    """modMessages.MessageQueueProblem, in its order. For an invoice or an order the customer is the document's."""
    if not can:
        return MSG_PERMISSION
    if kind not in KIND_CODES:
        return MSG_KIND
    if channel not in CHANNEL_CODES:
        return MSG_CHANNEL
    if kind in DOC_KINDS:
        if not doc_id or doc_id <= 0:
            return MSG_DOC
        if not doc_found:
            return MSG_DOC_NOT_FOUND
        if kind == "ORDER_READY" and order_status not in READY_STATUSES:
            return MSG_NOT_READY
    else:
        if not customer_id or customer_id <= 0:
            return MSG_CUSTOMER
        if not customer_found:
            return MSG_CUSTOMER_NOT_FOUND
    if kind == "REMINDER" and balance <= 0:
        return MSG_NO_BALANCE
    if kind == "CUSTOM":
        if not (text or "").strip():
            return MSG_TEXT
        if len((text or "").strip()) > MAX_CUSTOM:
            return MSG_TEXT_LONG
    if not phone_number:
        return MSG_PHONE
    if pending and kind != "CUSTOM":
        return MSG_PENDING
    return ""


def send_problem(can, found, status, channel, sms_url, wa_mode, wa_url):
    if not can:
        return MSG_PERMISSION
    if not found:
        return MSG_NOT_FOUND
    if status not in ("PENDING", "FAILED"):
        return MSG_DONE
    if channel == "SMS" and not (sms_url or "").strip():
        return MSG_NO_SMS
    if channel == "WHATSAPP" and wa_mode == "API" and not (wa_url or "").strip():
        return MSG_NO_WA
    return ""


def cancel_problem(can, found, status):
    if not can:
        return MSG_PERMISSION
    if not found:
        return MSG_NOT_FOUND
    if status not in ("PENDING", "FAILED"):
        return MSG_CANCEL_SENT
    return ""


def settings_problem(can_settings, wa_mode, sms_url, wa_url):
    if not can_settings:
        return MSG_SETTINGS
    if wa_mode not in WA_MODES:
        return MSG_WA_MODE
    for url in (sms_url, wa_url):
        u = (url or "").strip()
        if u and not u.lower().startswith("https://"):
            return MSG_HTTPS
    return ""


def template_problem(can_settings, kind, text):
    if not can_settings:
        return MSG_SETTINGS
    if kind not in TEMPLATE_KINDS:
        return MSG_KIND
    if not (text or "").strip():
        return MSG_TEXT
    if len(text.strip()) > MAX_TEMPLATE:
        return MSG_TEMPLATE_LONG
    return ""


def url_encode(value):
    """UTF-8, the unreserved characters kept, the rest %XX (modEtaReceipt.EtaUrlEncode)."""
    out = []
    for b in (value or "").encode("utf-8"):
        c = chr(b)
        if c.isascii() and (c.isalnum() or c in "-._~"):
            out.append(c)
        else:
            out.append("%%%02X" % b)
    return "".join(out)


def json_escape(text):
    """modHttp.JsonEscape."""
    out = []
    for ch in text or "":
        code = ord(ch)
        if code == 34:
            out.append('\\"')
        elif code == 92:
            out.append("\\\\")
        elif code == 10:
            out.append("\\n")
        elif code == 13:
            out.append("\\r")
        elif code == 9:
            out.append("\\t")
        elif code < 32:
            out.append("\\u%04x" % code)
        else:
            out.append(ch)
    return "".join(out)


def fill(template, values, escape):
    out = template or ""
    for key in ("PHONE", "TEXT", "SENDER"):
        out = out.replace("{" + key + "}", escape(values.get(key, "")))
    return out


def gateway_request(url, body, token, sender, phone_number, text):
    """(method, url, headers, body) of a message sent through a gateway; headers = 'Name: value' lines."""
    values = {"PHONE": phone_number, "TEXT": text, "SENDER": sender or ""}
    full_url = fill(url.strip(), values, url_encode)
    headers = []
    token = (token or "").strip()
    if token:
        headers.append("Authorization: " + (token if " " in token else "Bearer " + token))
    body = (body or "").strip()
    if not body:
        return "GET", full_url, headers, ""
    if body.startswith("{"):
        headers.append("Content-Type: application/json; charset=utf-8")
        return "POST", full_url, headers, fill(body, values, json_escape)
    headers.append("Content-Type: application/x-www-form-urlencoded")
    return "POST", full_url, headers, fill(body, values, url_encode)


def sent_ok(status):
    return 200 <= status <= 299


def failure_text(status, reply, network=""):
    """LastError of a failed sending: the network problem, else the HTTP status and the start of the reply."""
    if network:
        return network[:255]
    return ("HTTP " + str(status) + ": " + (reply or "").strip())[:255]


def whatsapp_link(phone_number, text):
    return "https://wa.me/" + phone_number + "?text=" + url_encode(text)
