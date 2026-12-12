"""The multi-level approval workflow (docs/125, module 18 of docs/69): the Python mirror of modApprovals (VBA) and
ApprovalService (C#), the same checks, their order and their messages.

  * ApprovalRules: the levels of each kind (PURCHASE_ORDER, DISCOUNT, EXPENSE). A level is needed by a request whose
    amount is not below its MinAmount, and is decided by a user of its role; the needed levels are decided in the order
    of their number. No level needed = no approval.
  * ApprovalRequests + ApprovalSteps: a request is made by the program when a document needs an approval (the gate):
    PENDING -> each level APPROVED in turn -> APPROVED, or REJECTED by one level, or CANCELLED by its owner; an approved
    request is used once by the document it was asked for (USED).
  * The gates: approving a purchase order (its total), a sale whose discount is above the user's limit (the discount
    value and rate, the customer), a cash expense voucher (its amount and expense type).
"""

from typing import List, Optional, Sequence, Tuple

DOC_TYPES = ("PURCHASE_ORDER", "DISCOUNT", "EXPENSE")
TOLERANCE = 0.005           # money compared to the halala
RATE_TOLERANCE = 0.00005

MSG_PERMISSION = "ليست لديك صلاحية سير الاعتماد."
MSG_DOC_TYPE = "اختر نوع الطلب (أمر شراء، خصم، مصروف)."
MSG_LEVEL = "المستوى من 1 إلى 9."
MSG_MIN_AMOUNT = "حد المبلغ لا يكون سالبًا."
MSG_ROLE = "اختر دور المعتمِد."
MSG_LEVEL_DUP = "هذا المستوى معرّف لهذا النوع من قبل."
RULE_MESSAGES = [MSG_PERMISSION, MSG_DOC_TYPE, MSG_LEVEL, MSG_MIN_AMOUNT, MSG_ROLE, MSG_LEVEL_DUP]

MSG_NOT_PENDING = "الطلب ليس بانتظار الاعتماد."
MSG_OWN = "لا يعتمد صاحب الطلب طلبه."
MSG_OTHER_ROLE = "القرار في هذا المستوى لدور آخر."
MSG_REASON = "اكتب سبب الرفض."
DECIDE_MESSAGES = [MSG_NOT_PENDING, MSG_OWN, MSG_OTHER_ROLE, MSG_REASON]

MSG_CANCEL_STATE = "يُلغى الطلب المعلّق، أو المعتمد قبل استعماله."
MSG_CANCEL_OWNER = "يلغي الطلب صاحبه أو من يملك صلاحية سير الاعتماد."
CANCEL_MESSAGES = [MSG_CANCEL_STATE, MSG_CANCEL_OWNER]

# the gates: "<A> APR-000001<B>"
MSG_SENT_A = "يحتاج هذا اعتمادًا: أُرسل طلب الاعتماد"
MSG_SENT_B = "؛ أعد المحاولة بعد اعتماده."
MSG_WAIT_A = "طلب الاعتماد"
MSG_WAIT_B = " بانتظار القرار؛ أعد المحاولة بعد اعتماده."


def sent_message(number: str) -> str:
    return MSG_SENT_A + " " + number + MSG_SENT_B


def wait_message(number: str) -> str:
    return MSG_WAIT_A + " " + number + MSG_WAIT_B


def levels_for(rules: Sequence[dict], doc_type: str, amount: float) -> List[Tuple[int, int]]:
    """The levels a request needs: (LevelNo, RoleID) of the active rules of its kind whose MinAmount <= amount, in order."""
    out = [(r["LevelNo"], r["RoleID"]) for r in rules
           if r["DocType"] == doc_type and r.get("IsActive", True) and r["MinAmount"] <= amount + TOLERANCE]
    return sorted(out)


def rule_problem(allowed: bool, doc_type: Optional[str], level, min_amount, role_id, duplicate: bool) -> str:
    if not allowed:
        return MSG_PERMISSION
    if doc_type not in DOC_TYPES:
        return MSG_DOC_TYPE
    if level is None or int(level) != level or not 1 <= level <= 9:
        return MSG_LEVEL
    if min_amount is not None and min_amount < 0:
        return MSG_MIN_AMOUNT
    if not role_id:
        return MSG_ROLE
    if duplicate:
        return MSG_LEVEL_DUP
    return ""


def decide_problem(status: str, requested_by: int, user: int, user_role: int, step_role: int, approve: bool,
                   comment: Optional[str]) -> str:
    if status != "PENDING":
        return MSG_NOT_PENDING
    if requested_by == user:
        return MSG_OWN
    if user_role != step_role:
        return MSG_OTHER_ROLE
    if not approve and not (comment or "").strip():
        return MSG_REASON
    return ""


def after_decision(levels: Sequence[int], current: int, approve: bool) -> Tuple[str, int]:
    """The status and the current level after the decision of the level `current` (levels = the LevelNo of the steps)."""
    if not approve:
        return "REJECTED", 0
    later = sorted(n for n in levels if n > current)
    if later:
        return "PENDING", later[0]
    return "APPROVED", 0


def cancel_problem(status: str, requested_by: int, user: int, has_permission: bool) -> str:
    if status not in ("PENDING", "APPROVED"):
        return MSG_CANCEL_STATE
    if requested_by != user and not has_permission:
        return MSG_CANCEL_OWNER
    return ""


def matches(req: dict, doc_type: str, user: int, amount: float, pct: float = 0, customer: Optional[int] = None,
            expense_type: Optional[int] = None, doc_id: Optional[int] = None) -> bool:
    """Whether a request (approved or pending) covers this document: a purchase order by its id and total; a discount of the
    same user, rate and value not above it, for its customer or any; an expense of the same user and type, not above it."""
    if req["DocType"] != doc_type or req["Amount"] < amount - TOLERANCE:
        return False
    if doc_type == "PURCHASE_ORDER":
        return req["DocID"] == doc_id
    if req["RequestedBy"] != user:
        return False
    if doc_type == "DISCOUNT":
        return req["DiscountPercent"] >= pct - RATE_TOLERANCE and req.get("CustomerID") in (None, customer)
    return req.get("ExpenseTypeID") == expense_type


def gate(rules, requests, doc_type, user, amount, pct=0, customer=None, expense_type=None, doc_id=None):
    """What the document does: ("", None) = no approval needed; ("", request) = an approved request to use;
    ("WAIT", request) = a pending one covers it; ("SEND", levels) = a new request is made."""
    levels = levels_for(rules, doc_type, amount)
    if not levels:
        return "", None
    found = [r for r in sorted(requests, key=lambda r: r["RequestID"])
             if matches(r, doc_type, user, amount, pct, customer, expense_type, doc_id)]
    for r in found:
        if r["Status"] == "APPROVED":
            return "", r
    for r in found:
        if r["Status"] == "PENDING":
            return "WAIT", r
    return "SEND", levels
