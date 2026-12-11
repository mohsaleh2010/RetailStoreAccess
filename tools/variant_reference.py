"""Sizes and colours (docs/120): Python mirror of modVariants and of VariantService (C#).

A product may be a model with variants: the sizes and the colours typed (separated by a comma, an Arabic comma or a line)
make one product per size x colour (or per size, or per colour, when only one list is typed), each a product of its own
(its own code, barcode, stock, price) named «model - size - colour» and keeping ParentProductID / VariantSize /
VariantColor. The model becomes HasVariants and inactive, so it is never sold; a product without variants is untouched."""

MSG_MODEL = "اختر الصنف."
MSG_IS_VARIANT = "هذا الصنف مقاس أو لون لموديل آخر: اختر الموديل نفسه."
MSG_NO_LISTS = "اكتب المقاسات أو الألوان: مفصولة بفاصلة أو سطر لكل منها."
MSG_SIZE_LONG = "المقاس أطول من 20 حرفًا: "
MSG_COLOR_LONG = "اللون أطول من 30 حرفًا: "
MSG_HAS_STOCK = "للصنف رصيد في المخزون: تُعمل المقاسات والألوان لصنف بلا رصيد، فالموديل لا يُباع."
MSG_ALL_EXIST = "كل هذه المقاسات والألوان موجودة للموديل."
MSG_NO_VARIANTS = "الصنف ليس له مقاسات وألوان."
MSG_PRICE = "اكتب سعر البيع."

GENERATE_MESSAGES = [MSG_MODEL, MSG_IS_VARIANT, MSG_NO_LISTS, MSG_SIZE_LONG, MSG_COLOR_LONG, MSG_HAS_STOCK, MSG_ALL_EXIST]


def value_list(text: str):
    """The sizes or colours typed: split on a comma, an Arabic comma or a line; trimmed; a repeat (without case) dropped."""
    text = (text or "").replace("\r", "\n").replace("،", ",").replace("\n", ",")
    out = []
    for v in text.split(","):
        v = v.strip()
        if v and v.casefold() not in {o.casefold() for o in out}:
            out.append(v)
    return out


def combos(sizes, colors):
    """Every size x colour, sizes first; one list alone gives its values with the other part empty."""
    if sizes and colors:
        return [(s, c) for s in sizes for c in colors]
    if sizes:
        return [(s, "") for s in sizes]
    return [("", c) for c in colors]


def variant_name(name: str, size: str, color: str) -> str:
    parts = [name] + [p for p in (size, color) if p]
    return " - ".join(parts)[:150]


def variant_code(code: str, n: int) -> str:
    suffix = f"-{n:02d}"
    return code[:30 - len(suffix)] + suffix


def next_codes(code: str, count: int, taken):
    """The codes of the new variants: the model code + -01, -02 ... skipping the codes already taken."""
    taken = {t.casefold() for t in taken}
    out, n = [], 0
    while len(out) < count:
        n += 1
        c = variant_code(code, n)
        if c.casefold() not in taken:
            out.append(c)
            taken.add(c.casefold())
    return out


def generate_problem(model_id, is_variant, sizes, colors, has_variants, quantity, existing) -> str:
    """modVariants.GenerateVariantsProblem after the permission: existing = the (size, colour) pairs of the model."""
    if model_id <= 0:
        return MSG_MODEL
    if is_variant:
        return MSG_IS_VARIANT
    if not sizes and not colors:
        return MSG_NO_LISTS
    for s in sizes:
        if len(s) > 20:
            return MSG_SIZE_LONG + s
    for c in colors:
        if len(c) > 30:
            return MSG_COLOR_LONG + c
    if not has_variants and quantity != 0:
        return MSG_HAS_STOCK
    have = {(a.casefold(), b.casefold()) for a, b in existing}
    if all((s.casefold(), c.casefold()) in have for s, c in combos(sizes, colors)):
        return MSG_ALL_EXIST
    return ""


# The sizes and colours typed -> the pairs made (checked against VariantService.Pairs / Values by xUnit, Vectors.Variants).
CASES = [
    ("S, M, L", "أحمر\nأزرق"),
    ("38،39, 40\r\n41", ""),
    ("", "أسود, أبيض, أسود"),
    (" XL ,xl, XXL ", "Red"),
    ("", ""),
]


def case_pairs(sizes_text, colors_text):
    sizes, colors = value_list(sizes_text), value_list(colors_text)
    if not sizes and not colors:
        return []
    return combos(sizes, colors)
