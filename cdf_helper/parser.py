"""Parse spare-parts source Excel files into a normalized list of parts.

A Part is a dataclass with:
    name      - part name (名称 / 物资名称 / Particulars)
    qty       - quantity (数量)
    unit      - unit (单位)
    type      - model / spec (规格 / Type / 物资规格/品牌)
    weight    - weight in KG (重量), optional
    price     - unit price in RMB (单价), optional

Supported source layouts:
1. 中文签收单/物料清单：表头含 名称 与 数量（自动识别）。
2. 英文 Receipt/Packing List（如远通海事 Yuantong）：表头含 Item/Quantity(Unit)/Particulars，
   数量形如 "N PCE"，以 "** End of Listing **" 结尾；多 sheet 各自为一张装箱单。
Both .xlsx (openpyxl) and legacy .xls (xlrd) files are supported.
"""

import re
import unicodedata
from collections import OrderedDict
from contextlib import contextmanager, nullcontext
from dataclasses import dataclass
from pathlib import Path
from typing import Optional, Protocol, runtime_checkable

from openpyxl import load_workbook

try:
    import xlrd
except ImportError:
    xlrd = None


@dataclass
class Part:
    name: str
    qty: float = 1.0
    unit: str = "个"
    type: Optional[str] = None
    weight: Optional[float] = None
    price: Optional[float] = None


HEADER_ALIASES = {
    "name": ("备件名称", "名称", "备件", "品名", "物料名称", "物资名称", "名称及规格", "名称/规格", "part name", "name", "description", "description of goods", "des", "particulars", "particular"),
    "type": ("型号", "规格", "型号规格", "规格型号", "物资规格", "物资规格/品牌", "规格/品牌", "type", "spec", "model", "品牌", "part no", "part no.", "parts no", "parts no."),
    "qty": ("数量", "件数", "发货量", "qty", "quantity", "数量/套", "数量  ", "q'ty", "qtt"),
    "unit": ("单位", "unit", "计量单位", "单位  "),
    "weight": ("重量", "重量(kg)", "weight", "单重", "毛重"),
    "price": ("单价", "单价/rmb", "unit price", "price", "价格"),
}

_CONTAINS_RULES = (
    # (needle, field) checked in order; a header cell that contains any needle maps to the field
    ("名称及规格", "name"),
    ("名称", "name"),
    ("品名", "name"),
    ("description", "name"),
    ("des", "name"),
    ("规格", "type"),
    ("型号", "type"),
    ("品牌", "type"),
    ("part no", "type"),
    ("数量", "qty"),
    ("发货量", "qty"),
    ("件数", "qty"),
    ("q'ty", "qty"),
    ("qty", "qty"),
    ("单位", "unit"),
    ("重量", "weight"),
    ("单价", "price"),
    ("价格", "price"),
)

class _QtyUnitMatcher:
    """Single source of truth for "what counts as a quantity/unit".

    A `parse_source` caller previously reached into two module-level globals —
    `_QTY_RE` (a compiled regex) and `_UNIT_WORDS` (a frozenset) — that were
    mutated together by commit `6eddf7b` to add Chinese units. The two globals
    are *not* the same concern: `_QTY_RE` extracts a qty+unit from text, while
    `_UNIT_WORDS` is also used to *strip* unit tokens out of names. Sharing one
    representation means a change to serve one role (recognise "2 只" as qty)
    silently alters the other (refuse to strip "只" from names) and, worse,
    leaks into the two boolean callers `_find_end_of_listing` /
    `_parse_packing_headerless` (a footer "End of Listing 3 个" is then
    misread as qty-bearing data).

    This Module concentrates all three roles behind an Interface small enough
    to be the test surface: ``find_qty`` (extract), ``has_qty`` (boolean),
    ``is_unit_word`` (membership). The deletion test now deletes the matcher,
    not the globals: complexity of regex-shape + unit-set + tokenisation
    collapses to one place instead of spreading across four call sites.
    """

    _ENGLISH_UNITS = (
        "PCE", "PCS", "PC", "SETS", "SET", "SHEET", "PKT", "MTR", "PAIR",
        "CASE", "CAN", "EA", "BAG", "ROLL", "BIL",
    )
    # Chinese units are single characters; ``(?!\w)`` keeps them from matching
    # inside CJK runs because CJK chars are not ``\w``.
    _CHINESE_UNITS = ("只", "个", "件", "套", "台", "支", "根", "张",
                      "块", "盒", "米", "片")

    def __init__(self) -> None:
        alts = "|".join([*self._ENGLISH_UNITS, *self._CHINESE_UNITS])
        self._qty_re = re.compile(
            r"(?<!\d)(\d+(?:\.\d+)?)\s*(" + alts + r")(?!\w)",
            re.IGNORECASE,
        )
        self._unit_words = frozenset(
            w.upper() for w in [*self._ENGLISH_UNITS, *self._CHINESE_UNITS]
        )

    def find_qty(self, text):
        """Return (qty, unit, match_obj) for the first qty+unit in *text*, else (None, None, None).

        Callers that slice around the match (e.g. removing it from a name) use
        ``match_obj``; boolean callers use :meth:`has_qty`.
        """
        if not text:
            return None, None, None
        m = self._qty_re.search(text)
        if not m:
            return None, None, None
        return float(m.group(1)), m.group(2), m

    def has_qty(self, text) -> bool:
        """True if *text* contains a qty+unit token (footer/end-of-listing check)."""
        return bool(text and self.find_qty(text)[2])

    def is_unit_word(self, text) -> bool:
        """True if *text* is a bare unit word to strip from names."""
        if not text:
            return False
        return text.upper() in self._unit_words


_QM = _QtyUnitMatcher()


# ---- packing-list (English Receipt/Packing List) patterns -------------
_END_RE = re.compile(r"end\s*of\s*listing", re.IGNORECASE)

# Detects a line starting with a sequence number or checkbox+number (multi-part format)
_SEQ_PREFIX_RE = re.compile(r"^[✓✗☐☑\u2713\u2717\u2714\u2716\u2718\u2610\u2611\u2612工\s]*\d+(?:\.\d+)?\s")

_IRRELEVANT_RE = re.compile(
    r"^\s*(?:"
    r"\*\*|\(\d+\)|（\d+）|Equipment|Item|Quantity|Particulars|Part\s*No|Serial\s*No|"
    r"Cus\s*Ref|Status|Gross\s*Weight|Order\s*No|Order\s*Date|Msg\s*No|Vessel|Owner\s*Ref|"
    r"Department|Delivery|Package|Coordinator|Email|Tel|Date|Signature|Issued|Page|"
    r"RI#|Shipment#|http"
    r")",
    re.IGNORECASE,
)


_FOOTER_KEYWORDS = (
    "signature",
    "盖章", "蓋章", "蓝章", "藍章",
    "签收", "簽收", "簸收",
    "issued by",
    "date 日期",
    "htt",
    "end of listing",
)


def _trim_footer(text: str) -> str:
    """Cut trailing footer fragments (signatures, URLs) glued onto a name."""
    low = text.lower()
    idx = len(text)
    for kw in _FOOTER_KEYWORDS:
        i = low.find(kw)
        if i != -1:
            idx = min(idx, i)
    if idx < len(text):
        text = text[:idx]
    # drop trailing punctuation/whitespace that survives the keyword cut
    # (e.g. the '** ' markers around 'End of Listing')
    text = text.rstrip(" *※★\t-–—").rstrip()
    return text


# Leading document-field labels (Serial No, Cus Ref no, ...) that may appear at
# the start of a merged-cell name blob before the real part name. Used by the
# merged-cell-blob recovery path in _row_parts. Matched as whole multi-word
# phrases so "Serial No" consumes both tokens (not just "Serial").
_LEADING_FIELD_LABELS = (
    re.compile(r"^(?:暂无|暂)\s*", re.IGNORECASE),
    re.compile(r"^Serial\s*No\s*", re.IGNORECASE),
    re.compile(r"^Cus\s*Ref\s*(?:no)?\s*:?\s*", re.IGNORECASE),
    re.compile(r"^Msg\s*No\s*", re.IGNORECASE),
    re.compile(r"^Order\s*Date\s*", re.IGNORECASE),
    re.compile(r"^Issue\s*Date\s*", re.IGNORECASE),
    re.compile(r"^Shipment\s*#\s*", re.IGNORECASE),
    re.compile(r"^Date\s*", re.IGNORECASE),
    re.compile(r"^Issued\s*By\s*", re.IGNORECASE),
    re.compile(r"^Machine\s*Dept\s*", re.IGNORECASE),
    re.compile(r"^Receipt\s*/\s*Packing\s*List\s*", re.IGNORECASE),
    re.compile(r"^Page\s*of\s*\d+\s*", re.IGNORECASE),
)


def _strip_leading_field_labels(text: str) -> str:
    """Drop a leading run of recognized document-field labels from a name blob
    (used by the merged-cell-blob recovery path in _row_parts). Stops at the
    first token that is not a known leading label — the real part name begins
    there. Only strips known document-field phrases (Serial No, Cus Ref no, ...);
    ordinary part words like 'BALL' are never touched."""
    out = text.strip()
    prev = None
    while prev != out:
        prev = out
        for pat in _LEADING_FIELD_LABELS:
            new = pat.sub("", out, count=1).strip(" -–—")
            if new != out:
                out = new
                break
        else:
            break
    return out


_WHITESPACE_RE = re.compile(r"\s+")


def _norm(s: str) -> str:
    # Collapse ALL whitespace (incl. newlines from wrapped labels like
    # "订\n订单数\n量\n(NUM)") so keyword contains-matches are not broken by
    # a '\n' sitting between two characters of the same word.
    return _WHITESPACE_RE.sub("", str(s)).lower()


# Pre-computed normalized-alias → field lookup (O(1) instead of O(aliases) per cell)
_ALIAS_TO_FIELD = {
    _norm(alias): field
    for field, aliases in HEADER_ALIASES.items()
    for alias in aliases
}


def _clean(value) -> str:
    """Collapse whitespace/newlines of a cell value into a single line."""
    if value is None:
        return ""
    text = str(value).replace("\r", " ").replace("\n", " ")
    return " ".join(text.split())


def _clean_name(text: str) -> str:
    """Drop pure-number / stray-unit / separator tokens from a name fragment."""
    tokens = []
    for t in text.split():
        t = t.strip(":：")
        if re.fullmatch(r"[\d.,\-]+", t):
            continue
        if re.fullmatch(r"[=\-*]+", t):
            continue
        if _QM.is_unit_word(t):
            continue
        tokens.append(t)
    return " ".join(tokens).strip(" -–—")


def _split_type(text: str):
    """Return (text_without_type, type_part). Splits a "Type:xxx" tail out of a cell."""
    m = re.search(r"Type\s*[:：]", text, re.IGNORECASE)
    if not m:
        return text, None
    before = text[: m.start()].strip(" -–—")
    after = text[m.end():].strip()
    return before, after or None


def _is_irrelevant(text: str) -> bool:
    if text.startswith(":") or text.endswith(":"):
        return True
    if re.match(r"dwg\.?", text, re.IGNORECASE):
        return True
    if re.fullmatch(r"[\d.,\-()（）\s]+", text):
        return True
    return bool(_IRRELEVANT_RE.match(text))


_CHECKBOX_CHARS = "✓✗☐☑\u2713\u2717\u2714\u2716\u2718\u2610\u2611\u2612工"


def _strip_seq(text: str) -> str:
    """Strip leading sequence number / checkbox char and trailing sequence number
    from padded part names (e.g. Sheet10 '工  INTERMEDIATE RELAY   1' → 'INTERMEDIATE RELAY')."""
    text = text.strip()
    # Strip leading checkbox character followed by whitespace
    m = re.match(f'^[{_CHECKBOX_CHARS}\\s]+', text)
    text = text[m.end():] if m else text
    # Strip leading number + 2+ spaces (sequence number prefix)
    m = re.match(r"^\d+(?:\.\d+)?[\s\u3000]{2,}", text)
    text = text[m.end():] if m else text
    # Strip trailing spaces + number (sequence number suffix)
    m = re.search(r"[\s\u3000]{2,}\d+(?:\.\d+)?\s*$", text)
    text = text[: m.start()] if m else text
    return text.strip()


class Cell:
    """A single cell: its raw ``value`` plus 1-based ``column`` and ``row`` indices."""

    __slots__ = ("value", "column", "row")

    def __init__(self, value, column, row):
        self.value = value
        self.column = column
        self.row = row


@runtime_checkable
class SpreadsheetSheet(Protocol):
    """Backend-agnostic view of one worksheet.

    The interface is deliberately minimal and 1-based (matching both openpyxl
    and xlrd) so that callers never branch on the I/O backend &mdash; the leak
    that the old ``_Sheet.kind == 'xls'`` dispatch suffered from.
    """

    @property
    def name(self) -> str: ...

    @property
    def last_row(self) -> int: ...

    def iter_rows(self) -> list: ...

    def cell(self, row: int, column: int) -> Cell: ...


class _OpenpyxlSpreadsheetSheet:
    """Adapter over an openpyxl worksheet.

    Construction is pure: it does not mutate the openpyxl runtime. The lenient
    number-cast behavior lives in :class:`WorkbookCache` (the Adapter that owns
    workbook loading), not here, so that a cache can be constructed without
    side-effecting the entire openpyxl module.
    """

    def __init__(self, ws):
        self._ws = ws

    @property
    def name(self) -> str:
        return str(self._ws.title)

    @property
    def last_row(self) -> int:
        return int(self._ws.max_row)

    def iter_rows(self) -> list:
        return [
            [Cell(c.value, c.column, c.row) for c in row]
            for row in self._ws.iter_rows()
        ]

    def cell(self, row: int, column: int) -> Cell:
        c = self._ws.cell(row, column)
        return Cell(c.value, c.column, c.row)


class _XlrdSpreadsheetSheet:
    """Adapter over an xlrd sheet."""

    def __init__(self, sh):
        self._sh = sh

    @property
    def name(self) -> str:
        return str(self._sh.name)

    @property
    def last_row(self) -> int:
        return int(self._sh.nrows)

    def iter_rows(self) -> list:
        return [
            [Cell(self._sh.cell_value(r, c), c + 1, r + 1) for c in range(self._sh.ncols)]
            for r in range(self._sh.nrows)
        ]

    def cell(self, row: int, column: int) -> Cell:
        return Cell(self._sh.cell_value(row - 1, column - 1), column, row)


class Workbook:
    """A parsed workbook: its sheets, parsed once and cached.

    Holding the sheet list (not the raw openpyxl/xlrd book) mirrors the old
    behaviour but lets callers iterate sheets repeatedly without reopening.
    """

    __slots__ = ("sheets",)

    def __init__(self, sheets: list):
        self.sheets = sheets


@contextmanager
def _lenient_openpyxl_cast():
    """Context manager that makes openpyxl degrade a non-numeric value in a
    number-typed cell (e.g. a stray '.') to a string instead of raising
    ``ValueError: could not convert string to float`` during load, which
    aborts the whole workbook.

    This is a *scoped* patch of openpyxl's private ``_cast_number``: the
    original is restored on exit, so it never leaks to unrelated openpyxl
    usage outside the context. It is invoked only from
    :meth:`WorkbookCache._load` — the Adapter that owns workbook loading —
    not from sheet construction, so a cache can be built without mutating
    the openpyxl module globally. A caller wanting strict behavior can opt
    out via ``WorkbookCache(lenient=False)``.
    """
    import openpyxl.worksheet._reader as _reader

    original = getattr(_reader, "_cast_number", None)

    def _cast_number(value: str) -> object:
        try:
            return float(value)
        except (ValueError, TypeError):
            return value

    try:
        if hasattr(_reader, "_cast_number"):
            _reader._cast_number = _cast_number
        yield
    finally:
        if original is not None:
            _reader._cast_number = original


class WorkbookCache:
    """Bounded LRU cache of parsed workbooks, keyed by resolved path.

    Injectable and context-managed so callers never touch module-global state.
    ``max_entries=8`` matches the typical per-request footprint (vessel-name
    lookup + a handful of source files); a long-running Flask server never
    hoards stale workbooks, and tests can inject an empty cache for hermetic
    behaviour.

    ``lenient`` controls the openpyxl-only adapter: when True (the default),
    non-numeric values in number-typed cells degrade to strings instead of
    aborting the whole workbook load. Set to False to get a strict adapter
    for tests that assert on load failures.
    """

    def __init__(self, max_entries: int = 8, lenient: bool = True):
        self.max_entries = max_entries
        self.lenient = lenient
        self._order: "OrderedDict[str, Workbook]" = OrderedDict()

    def open(self, path) -> Workbook:
        path = Path(path)
        key = str(path.resolve())
        if key in self._order:
            self._order.move_to_end(key)
            return self._order[key]
        wb = self._load(path)
        self._order[key] = wb
        self._order.move_to_end(key)
        while len(self._order) > self.max_entries:
            self._order.popitem(last=False)
        return wb

    def _load(self, path: Path) -> Workbook:
        if path.suffix.lower() == ".xls":
            if xlrd is None:
                raise RuntimeError("需要 xlrd 库来读取 .xls 文件：pip install xlrd")
            book = xlrd.open_workbook(str(path))
            sheets = [_XlrdSpreadsheetSheet(s) for s in book.sheets()]
        else:
            # The lenient-cast patch is scoped to this load only, so it can't
            # leak to unrelated openpyxl usage (unlike the old process-global
            # patch). Skip it when a strict adapter was requested.
            cm = _lenient_openpyxl_cast() if self.lenient else nullcontext()
            with cm:
                book = load_workbook(path, data_only=True)
                sheets = [_OpenpyxlSpreadsheetSheet(ws) for ws in book.worksheets]
        return Workbook(sheets=sheets)

    def clear(self) -> None:
        self._order.clear()

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self.clear()
        return False


@contextmanager
def _cache_scope(cache):
    """Use ``cache`` if given, else create+clear a fresh one for the call.

    Lets public functions default to hermetic behavior (``cache=None``) while
    still allowing a caller to thread a shared cache across several calls.
    """
    owns = cache is None
    if owns:
        cache = WorkbookCache()
    try:
        yield cache
    finally:
        if owns:
            cache.clear()


# ---- standard (Chinese header) parsing --------------------------------

def _find_header_row(sheet):
    """Return (header_row_idx, {field: col_idx}) for the first row that looks like a parts header."""
    for cells in sheet.iter_rows():
        mapping = {}
        for cell in cells:
            if cell.value is None:
                continue
            text = _norm(cell.value)
            if not text:
                continue
            field = _ALIAS_TO_FIELD.get(text)
            if field is not None:
                # exact alias wins; don't also contains-match this cell
                if field not in mapping:
                    mapping[field] = cell.column
                continue
            for needle, field in _CONTAINS_RULES:
                if field in mapping:
                    continue
                if needle in text:
                    mapping[field] = cell.column
        if "name" in mapping and "qty" in mapping:
            return cells[0].row, mapping
    return None, None


_SIGNATURE_KEYWORDS = (
    "签字", "签收", "盖章", "供船", "签收日期", "交货地址", "请核对", "核对",
    "日 期", "signed", "signature", "received", "place of supply",
    "date of supply", "please check",
    "目的地", "供货单位", "收货人", "经办人", "邮箱", "日期", "单号",
)


def _is_signature(text: str) -> bool:
    low = " ".join(str(text).lower().split())
    return any(k in low for k in _SIGNATURE_KEYWORDS)


def _split_lines(val) -> list:
    """Split a cell value by newlines, returning a list of stripped strings."""
    if val is None:
        return []
    return [s.strip() for s in str(val).split("\n")]


def _find_unit_column(cells, name_col, qty_col, unit_col, type_col):
    """When unit_col is missing or equals qty_col, search data cells for a
    column holding multi-line non-numeric values (units like PC, SET, MTR)."""
    if unit_col and unit_col != qty_col:
        return unit_col
    for cell in cells:
        if cell.column in (name_col, qty_col, type_col):
            continue
        val = _to_text(cell.value)
        if not val or "\n" not in val:
            continue
        lines = [s.strip() for s in val.split("\n")]
        lines = [l for l in lines if l]
        if lines and all(not _to_number(l) and len(l) <= 12 for l in lines):
            return cell.column
    return unit_col


def _resolve_cols(mapping):
    """Resolve column numbers from a header *mapping* dict.

    Returns ``(name_col, qty_col, type_col, unit_col, weight_col, price_col)``.
    *type_col* is forced to ``None`` when it overlaps *name_col*, since a single
    column cannot hold both the part name and its spec/model.
    """
    name_col = mapping["name"]
    qty_col = mapping["qty"]
    type_col = mapping.get("type")
    if type_col == name_col:
        type_col = None
    return (
        name_col,
        qty_col,
        type_col,
        mapping.get("unit"),
        mapping.get("weight"),
        mapping.get("price"),
    )


def _cell_value(cells, col):
    """Return the value of the cell at 1-based column *col*, or ``None``.

    Returns ``None`` when *col* is falsy (missing column), so callers can write
    ``_cell_value(cells, col)`` instead of the verbose
    ``cells[col - 1].value if col else None``.
    """
    if not col:
        return None
    return cells[col - 1].value


def _expand_lines(lines, count):
    """Broadcast a single-element *lines* list to *count* entries.

    A scalar column (one value) that applies to every part in a multi-line cell
    is replicated so each part gets its own value; lists that already match or
    exceed *count* are returned unchanged.
    """
    if len(lines) == 1 and count > 1:
        return lines * count
    return lines


def _split_and_expand(cells, col, count):
    """Retrieve, split (by newline) and expand a cell's lines to *count* entries."""
    return _expand_lines(_split_lines(_cell_value(cells, col)), count)


def _parse_multiline_row(cells, mapping, path, warn) -> list:
    """Parse a row where the name column has multiple newline-separated parts
    (each line prefixed with a sequence number)."""
    name_col, qty_col, type_col, unit_col, weight_col, price_col = _resolve_cols(mapping)

    name_lines = [l for l in _split_lines(_cell_value(cells, name_col)) if l]
    if not name_lines:
        return []

    n = len(name_lines)
    qty_lines = _split_and_expand(cells, qty_col, n)
    actual_unit_col = _find_unit_column(cells, name_col, qty_col, unit_col, type_col)
    unit_lines = _split_and_expand(cells, actual_unit_col, n)
    type_lines = _split_and_expand(cells, type_col, n)

    # weight & price are constant across all lines in this row — compute once
    row_num = cells[0].row
    weight = _to_number(_cell_value(cells, weight_col)) if weight_col else None
    price = _to_number(_cell_value(cells, price_col)) if price_col else None

    parts = []
    for idx, line in enumerate(name_lines):
        name = _clean(_strip_seq(line))
        if not name or _is_signature(name):
            continue
        qty = _to_number(qty_lines[idx]) if idx < len(qty_lines) else None
        if qty is None:
            if warn:
                warn(f"{path.name} 第 {row_num} 行第 {idx+1} 个备件缺少数量，按 1 处理: {name}")
            qty = 1.0
        unit = unit_lines[idx].strip() if idx < len(unit_lines) else None
        part_type = type_lines[idx].strip() if idx < len(type_lines) else None
        parts.append(
            Part(
                name=name,
                qty=qty,
                unit=unit or "个",
                type=part_type,
                weight=weight,
                price=price,
            )
        )
    return parts


def _header_multiline_data(sheet, mapping, header_row) -> bool:
    """True when the *header* row's name cell holds the actual data.

    In this variant (榆林湾26038；26041；26035；26032签单.xlsx Sheet1) the header
    label sits on the first line of the name cell and one part name follows on
    each subsequent line; the 数量/编号/单位 for those parts live one-per-row in
    the rows that follow the header row. `_parse_standard` would read an empty
    name column in every data row and yield 0 parts, so we detect the shape here
    and route to `_parse_standard_multiline_header`.
    """
    lines = [l.strip() for l in _split_lines(sheet.cell(header_row, mapping["name"]).value) if l.strip()]
    if len(lines) < 2:
        return False
    # Standard parsing needs at least one data row carrying a name value; if
    # every data row's name column is empty, the names must live in the header.
    for cells in sheet.iter_rows():
        if cells[0].row <= header_row:
            continue
        if cells[mapping["name"] - 1].value is not None:
            return False
    return True


def _parse_standard_multiline_header(sheet, mapping, header_row, path, warn) -> list:
    """Parse the 'header cell holds data' variant of a standard Chinese sheet.

    The header row's name (and optional type) cells hold their header label on
    line 1 and one value per part on the following lines; each subsequent row
    carries that part's 数量/单位/编号 columns (in order).
    """
    name_col, qty_col, type_col, unit_col, weight_col, price_col = _resolve_cols(mapping)

    def _data_lines(col):
        lines = _split_lines(sheet.cell(header_row, col).value)
        return [l.strip() for l in lines[1:] if l.strip()]

    name_lines = _data_lines(name_col)
    if not name_lines:
        return []
    type_lines = _data_lines(type_col) if type_col and type_col != name_col else []

    data_rows = [cells for cells in sheet.iter_rows() if cells[0].row > header_row]

    parts = []
    for idx, name in enumerate(name_lines):
        cells = data_rows[idx] if idx < len(data_rows) else None
        qty = _to_number(_cell_value(cells, qty_col)) if cells else None
        if qty is None:
            if warn:
                warn(f"{path.name} 第 {header_row} 行第 {idx+1} 个备件缺少数量，按 1 处理: {name}")
            qty = 1.0
        unit = _to_text(_cell_value(cells, unit_col)) if cells and unit_col else None
        part_type = type_lines[idx].strip() if idx < len(type_lines) else None
        parts.append(
            Part(
                name=_clean(name),
                qty=qty,
                unit=unit or "个",
                type=part_type or None,
                weight=_to_number(_cell_value(cells, weight_col)) if cells and weight_col else None,
                price=_to_number(_cell_value(cells, price_col)) if cells and price_col else None,
            )
        )
    return parts


def _parse_standard(sheet, mapping, header_row, path, warn) -> list:
    name_col, qty_col, type_col, unit_col, weight_col, price_col = _resolve_cols(mapping)

    def make_part(cells, name, qty, unit):
        return Part(
            name=name,
            qty=qty,
            unit=unit or "个",
            type=_clean(_cell_value(cells, type_col)) if type_col else None,
            weight=_to_number(_cell_value(cells, weight_col)) if weight_col else None,
            price=_to_number(_cell_value(cells, price_col)) if price_col else None,
        )

    parts = []
    for cells in sheet.iter_rows():
        if cells[0].row <= header_row:
            continue
        raw_name = _cell_value(cells, name_col)
        # Tolerate a header/data column offset: some Yuantong receipts (e.g.
        # 丰和海-天津 Sheet3 'ITEMS QUANTITY DESCRIPTION ITEM ID') label a
        # column one position right of where the value lands, leaving the
        # header column empty in the data row while the value sits at col-1
        # (e.g. DESCRIPTION header col 6, name value col 5). If the mapped name
        # column is empty AND the previous column is *unlabeled* in the header
        # row (no header token there -> it is a genuine data column shifted left,
        # not the seq/total column which always bears a label), pull the value
        # from col-1. Guarded to never fire when the name column already aligns.
        if raw_name is None and name_col and name_col - 1 >= 1:
            can_col = name_col - 1
            header_cells = sheet.cell(header_row, can_col)
            if header_cells.value is None and can_col not in mapping.values():
                cand = _cell_value(cells, can_col)
                if cand is not None:
                    cand_clean = _clean(cand)
                    if (
                        cand_clean
                        and not _QM.has_qty(cand_clean)
                        and not _STACK_QTY_LINE_RE.match(cand_clean.strip())
                        and not _is_signature(cand_clean)
                        and not _is_irrelevant(cand_clean)
                        and len(cand_clean) >= 2
                        and re.search(r"[A-Za-z\u4e00-\u9fff]", cand_clean)
                    ):
                        raw_name = cand
        if raw_name is None:
            continue

        # Multi-line cell: check if it's a multi-part format (lines start with seq numbers)
        if "\n" in str(raw_name):
            raw_lines = str(raw_name).split("\n")
            seq_count = sum(1 for l in raw_lines if _SEQ_PREFIX_RE.match(l.strip()))
            if seq_count >= 2:
                parts.extend(_parse_multiline_row(cells, mapping, path, warn))
                continue
            # Single part with multi-line name — fall through; _clean collapses newlines
        name = _clean(_strip_seq(str(raw_name)))

        if not name:
            continue
        if _is_signature(name):
            continue  # signature / footer rows must not become parts

        qty = _to_number(_cell_value(cells, qty_col))
        if qty is None:
            if warn:
                warn(f"{path.name} 第 {cells[0].row} 行缺少数量，按 1 处理: {name}")
            qty = 1.0
        unit = _to_text(_cell_value(cells, unit_col)) if unit_col else None
        parts.append(make_part(cells, name, qty, unit))
    return parts


# ---- packed single-column format parsing --------------------------------

_PACKED_QTY_RE = re.compile(r'^[\d.]+$')
# A line that is a bare quantity with no unit (the unit sits in the next column).
# Used to recognise vertical-merge qty columns (e.g. '10\n10\n10\n10') and to
# discriminate them from descriptive single-cell blobs whose lines aren't numeric.
_STACK_QTY_LINE_RE = re.compile(r'^-?\d+(?:\.\d+)?$')
_CODE_PATTERN = re.compile(r'[\u00d7/]|dwg|code|drg', re.IGNORECASE)


def _is_packed_format(mapping) -> bool:
    """True when all mapped fields point to the same column (space-separated packed format)."""
    cols = set(v for v in mapping.values() if v is not None)
    return len(cols) == 1


def _collect_packed_lines(sheet, header_row, packed_col):
    """Collect data lines from the header cell (may contain header + data) and subsequent rows."""
    lines = []

    # 1) Check if the header cell itself contains data lines after the header line
    header_cell = sheet.cell(header_row, packed_col)
    if header_cell.value is not None:
        cell_lines = _split_lines(header_cell.value)
        header_line_idx = None
        for i, line in enumerate(cell_lines):
            norm = _norm(line)
            if any(n in norm for n in ("序号", "名称", "name", "品名", "qty", "quantity")):
                header_line_idx = i
                break
        if header_line_idx is not None:
            for line in cell_lines[header_line_idx + 1:]:
                line = line.strip()
                if line and not _is_signature(line):
                    lines.append(line)

    # 2) Process subsequent rows
    for row_idx in range(header_row + 1, sheet.last_row + 1):
        cell = sheet.cell(row_idx, packed_col)
        if cell.value is None:
            continue
        for line in _split_lines(cell.value):
            line = line.strip()
            if line and not _is_signature(line):
                lines.append(line)

    return lines


def _parse_packed_line(line, path, warn):
    """Parse a single packed data line into a Part.

    Format: 序号  设备  名称  编号  单位  数量  备注
    Values are separated by 2+ spaces. Some fields may be missing.
    """
    values = re.split(r'\s{2,}', line)
    values = [v.strip() for v in values if v.strip()]

    if not values:
        return None

    # Remove seq number (first value if it's a simple number)
    if values and _PACKED_QTY_RE.match(values[0]):
        values = values[1:]

    if not values:
        return None

    # Extract qty (last value if it's a simple number)
    qty = 1.0
    if values and _PACKED_QTY_RE.match(values[-1]):
        qty = float(values[-1])
        values = values[:-1]

    if not values:
        if warn:
            warn(f"{path.name}: 无法从行解析名称: {line!r}")
        return None

    # Identify code/type values
    type_parts = []
    remaining = []
    for v in values:
        if _CODE_PATTERN.search(v):
            type_parts.append(v)
        else:
            remaining.append(v)

    type_str = ' '.join(type_parts) if type_parts else None

    # Remaining values: first is equipment (if Chinese), rest is name
    name_parts = []
    for v in remaining:
        name_parts.append(v)

    name = ' '.join(name_parts)
    if not name:
        return None

    return Part(
        name=_clean(_strip_seq(name)),
        qty=qty,
        unit='个',
        type=_clean(type_str) if type_str else None,
    )


def _parse_packed_sheet(sheet, mapping, header_row, path, warn) -> list:
    """Parse sheets where all header fields are in a single cell (packed format).

    Data rows have fields separated by 2+ spaces within a single cell.
    Handles both multi-line cell format (header and data in same cell)
    and multi-row format (header and data in separate rows).
    """
    cols = [v for v in mapping.values() if v is not None]
    if not cols:
        return []
    packed_col = cols[0]

    data_lines = _collect_packed_lines(sheet, header_row, packed_col)

    parts = []
    for line in data_lines:
        part = _parse_packed_line(line, path, warn)
        if part:
            parts.append(part)

    return parts


# ---- packing-list (English Receipt/Packing List) parsing --------------

_PACKING_TOKENS_ITEM = ("item",)


def _tokens(text: str):
    """Alphabetic, lowercased tokens of a cell/row text (punctuation & digits dropped)."""
    return [t for t in re.findall(r"[A-Za-z]+", text.lower()) if t]


def _close_enough(token: str, keywords, max_dist=2) -> bool:
    """True if `token` is within `max_dist` (Levenshtein) of any keyword — OCR-tolerant."""
    for kw in keywords:
        if _dist(token, kw) <= max_dist:
            return True
    return False


def _dist(a: str, b: str) -> int:
    """Levenshtein edit distance between two lowercased strings."""
    a, b = a.lower(), b.lower()
    if a == b:
        return 0
    if not a:
        return len(b)
    if not b:
        return len(a)
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cost = 0 if ca == cb else 1
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + cost))
        prev = cur
    return prev[-1]


def _find_packing_header(sheet):
    """Return (header_row, exclude_cols).

    A packing header is a row containing both an *Item*-like label and a
    *Quantity*-like label (the particulars/description label may be missing or
    named "Description"). Columns labelled Part No / Serial No / Dwg.* are
    metadata and excluded from name extraction.

    Header recognition is OCR-tolerant: in addition to the usual exact
    substrings, common OCR corruptions are accepted, e.g. "ftem"/"tem" for
    Item, "Quanty" for Quantity, "DescriPtion" typos, and "Num" for a count
    column. This is safe because a genuine footer/data row never carries both an
    item-like and a quantity-like token.
    """
    for cells in sheet.iter_rows():
        texts = [_clean(c.value) for c in cells if c.value is not None]
        joined = " ".join(texts).lower()
        tokens = _tokens(joined)
        qty_found = (
            "quantity" in joined
            or "qty" in joined
            or "q'ty" in joined
            or "qtt" in joined
            or "quant" in joined          # covers "Quantity(Uni)", OCR "Quanty"
            or "num" in joined            # covers a count column labelled "Num"
            # OCR can corrupt "Quantity" into near-misses like "Qantily"; the
            # edit distance to "quantity" is 2, so accept close alphabetic tokens.
            # Require len>=3 so 2-char tokens (e.g. "rt" in a RI# like RT26…,
            # "by" in "Order By") can't false-match "qty" at distance 2.
            or any(len(t) >= 3 and _close_enough(t, ("quantity", "qty")) for t in tokens)
        )
        # A packing header carries a Quantity-like label with an Item-like
        # label. Yuantong receipts like 德胜海.xlsx label columns
        # 'Quantity(Unit) Particulars Part No' with NO Item column, so a
        # Particulars/Part No/Description label is accepted in place of Item.
        # Delivery notes (时代20-青岛26-9-20.xlsx) may use "COMMODITY" or
        # "SPECIFICATION" instead.
        label_found = (
            "item" in joined
            or any(_close_enough(t, _PACKING_TOKENS_ITEM) for t in tokens)
            or "particulars" in joined
            or "part no" in joined
            or "description" in joined
            or "commodity" in joined
            or "specification" in joined
        )
        if not label_found or not qty_found:
            continue
        exclude = set()
        for c in cells:
            t = _clean(c.value).lower()
            if not t:
                continue
            if any(k in t for k in ("item", "quantity", "particulars", "description")):
                continue  # merged main header cell; not a metadata column
            if "part no" in t or "serial no" in t or "dwg" in t or "specification" in t:
                exclude.add(c.column)
        exclude = _expand_excluded_columns(sheet, cells[0].row, exclude)
        return cells[0].row, exclude
    return None, set()


def _expand_excluded_columns(sheet, header_row, seed):
    """Add metadata columns one position left of a labelled metadata column.

    A merged column-header layout (a header cell holding e.g.
    "Item Quantity(Unit) Particulars" in a single column) shifts the
    "Part No"/"Serial No" label one column past the real data column: the
    label's column is empty in the header row while the part-number data
    sits at col-1 (e.g. 中远海运康乃馨-南沏26-9-24: "Part No" label at col 7,
    data at col 6).

    For every seed column whose col-1 is empty in the header row *and* holds
    data in some later row, also return col-1 so part numbers aren't absorbed
    into name_parts. Single pass over the sheet after header (O(rows)) instead
    of an O(seed_cols x rows²) re-scan per excluded column.
    """
    cols = sorted(seed)
    if not cols:
        return seed
    targets = []
    for col in cols:
        prev = col - 1
        if prev < 1 or prev in seed:
            continue
        if sheet.cell(header_row, prev).value is not None:
            continue
        targets.append(prev)
    if not targets:
        return seed
    targets = set(targets)
    found = set()
    for row_cells in sheet.iter_rows():
        if row_cells[0].row <= header_row:
            continue
        if any(row_cells[prev - 1].value is not None for prev in targets):
            found.add(prev)
        targets -= found
        if not targets:
            break
    return seed | found


@dataclass
class RowParts:
    """Interpreted fields of one worksheet row for packing-list parsing.

    Returned by `interpret_row`. All per-CELL cleanup (quantity detection,
    Type: splitting via _split_type, _clean_name, _strip_leading_field_labels,
    _is_irrelevant filtering) is done inside interpret_row so the messy
    recovery rules live in ONE place (locality): callers never re-implement
    qty-from-adjacent-cell or "drop leading field labels" logic.

    The joined name/type strings are NOT assembled here — `_collect_packing_items`
    has row-merge policies (seq-only spill vs. kit-label vs. Type-blob recovery
    vs. continuation-merge) that need to extend/override tokens, so the policy
    calls `.assembled()` once it has decided. `assembled()` is the seam that
    dedupes + joins + trims the (already-cleaned) tokens.
    """
    qty: Optional[float]
    unit: Optional[str]
    name_tokens: list
    type_tokens: list

    def assembled(self):
        """Dedupe/join/trim the cleaned tokens into final (name, type) strings.
        Returns (name_or_None, type_or_None)."""
        name = _clean_name(" ".join(_dedupe(self.name_tokens))).strip(" -–—") if self.name_tokens else None
        type_str = _clean_name(" ".join(_dedupe(self.type_tokens))).strip(" -–—") if self.type_tokens else None
        name = _trim_footer(name) if name else None
        type_str = _trim_footer(type_str) if type_str else None
        return name, type_str


def interpret_row(cells, exclude_cols=()):
    """Read ONE worksheet row into a RowParts value (pure row reader).

    Detects qty (incl. the adjacent-cell qty+unit split used by some
    delivery-note layouts), splits each cell on "Type:" via _split_type, and
    cleans name/type tokens via _clean_name/_strip_leading_field_labels/
    _is_irrelevant. Returns cleaned token LISTS (not a joined string) so the
    caller's row-merge policies can extend/override — assembly happens later
    via RowParts.assembled().

    NO qty-less recovery is done here — a row with no qty returns
    RowParts(qty=None, name_tokens=[], type_tokens=[...]) for the caller's
    policy (`_recover_qtyless`, `_seq_only_row`, `_KIT_LABEL_RE`) to handle.
    """
    qty, unit = None, None
    name_parts, type_parts = [], []
    skip_cols = set()

    # Some delivery-note layouts (e.g. 中远海运康乃馨-南沙26-9-24.xlsx) split the
    # quantity and the unit word across *adjacent* cells (qty in one column,
    # unit word in the next), unlike the typical Yuantong "2  PCE" single cell.
    # Pre-scan: a pure-numeric cell whose next non-empty/non-excluded cell is a
    # unit word is treated as the quantity; both cells are then skipped below so
    # they never leak into name_parts. A numeric Item-seq column (1,2,3...) is
    # never mistaken for qty because its following cell is not a unit word.
    for i, cell in enumerate(cells):
        if cell.column in exclude_cols or cell.value is None:
            continue
        val = _clean(cell.value)
        if not val or not re.fullmatch(r"-?\d+(?:\.\d+)?", val):
            continue
        nxt = None
        for c2 in cells[i + 1:]:
            if c2.column in exclude_cols or c2.value is None:
                continue
            nxt = c2
            break
        if nxt is not None:
            nxt_text = _clean(nxt.value)
            if nxt_text and _QM.is_unit_word(nxt_text):
                if qty is None:
                    qty = float(val)
                    unit = nxt_text
                    skip_cols.add(cell.column)
                    skip_cols.add(nxt.column)
    for cell in cells:
        if cell.column in exclude_cols or cell.column in skip_cols:
            continue
        text = _clean(cell.value)
        if not text:
            continue
        base, type_part = _split_type(text)
        if type_part:
            type_parts.append(type_part)
        if not base:
            continue
        m = _QM.find_qty(base)
        if m[2]:  # match object present
            if qty is None:
                qty = m[0]
                unit = m[1]
            rest = base[: m[2].start()] + base[m[2].end():]
            rest = _clean_name(rest)
            if rest and not _is_irrelevant(rest):
                name_parts.append(rest)
            continue
        if _is_irrelevant(base):
            continue
        name_parts.append(_clean_name(base))

    return RowParts(qty=qty, unit=unit, name_tokens=name_parts,
                    type_tokens=type_parts)


def _recover_qtyless(rp: RowParts) -> RowParts:
    """Per-row policy: a qty-less row whose type_tokens hide a qty+name blob
    (merged-cell artifact, e.g. 新洣和洛杉矶-外高桥26-9-29.xlsx row 12:
    "Type:暂无 ... 1 3 PCE BALL BEARING ... Type:392-0063") becomes a real part.

    Returns a new RowParts whose qty/unit/name_tokens are filled from the most
    recent type_token; pure & stateless on sibling rows (operates on
    rp.type_tokens[-1] only). If no qty is recoverable the input is returned
    unchanged so _collect_packing_items can apply its other qty-less policies
    (seq-only spill, SPARE KIT label).
    """
    if rp.qty is not None or not rp.type_tokens:
        return rp
    mt = _QM.find_qty(rp.type_tokens[-1])
    if not mt[2]:
        return rp
    qty, unit = mt[0], mt[1]
    after_qty = rp.type_tokens[-1][mt[2].end():]
    before, tail = _split_type(after_qty)
    name_seg = _trim_footer(before) if before else _trim_footer(after_qty)
    name_seg = _clean_name(_strip_leading_field_labels(_clean(name_seg)))
    new_name_tokens = [name_seg] if name_seg and not _is_irrelevant(name_seg) else []

    new_type_tokens = list(rp.type_tokens)
    if tail:
        new_type_tokens[-1] = _trim_footer(tail)
    else:
        # nothing meaningful after the qty: keep the blob's pre-qty label tokens
        # (Serial No value etc.) as type metadata
        new_type_tokens[-1] = _trim_footer(rp.type_tokens[-1][: mt[2].start()])
    return RowParts(qty=qty, unit=unit, name_tokens=new_name_tokens,
                    type_tokens=new_type_tokens)


def _dedupe(seq):
    return dict.fromkeys(seq)

# Kept as a thin wrapper for any external/legacy caller of _row_parts.
def _row_parts(cells, exclude_cols=()):
    """Back-compat: interpret one row then return the (qty, unit, name_parts,
    type_parts) 4-tuple shape expected by older callers."""
    rp = interpret_row(cells, exclude_cols)
    return rp.qty, rp.unit, list(rp.name_tokens), list(rp.type_tokens)


def _row_text(cells) -> str:
    """Join all non-None cell values in a row into a single cleaned string."""
    return " ".join(_clean(c.value) for c in cells if c.value is not None)


def _expand_multiline_rows(rows, header_idx, end_idx, exclude_cols):
    """Normalize vertical-merge (stacked) packing rows into one-Row-per-item.

    Some Yuantong/DELM receipt workbooks (e.g. 中远高雄-天津26-10-13.xlsx) write
    several data rows into a *single* cell per column, newline-separated:
    col1='1\\n2\\n3\\n4' (Item#), col2='10\\n10\\n10\\n10' (Qty),
    col3='PCE\\nPCE\\nPCE\\nPCE' (Unit), col4='YRING\\nO-RING\\nORING'.

    The downstream _row_parts/_collect_packing_items assume one logical row
    per worksheet row and silently drop these (find_qty sees '10 10 10 10'.
    not '10 PCE'), yielding 0 parts with no warning. Splitting each
    newline-bearing cell into parallel logical rows restores the row-per-item
    shape every other path already handles.

    Only rows strictly between the header and the End-of-Listing footer that
    carry a newline in *any* data cell are expanded; plain rows pass through
    untouched. Returns a new list.

    Discriminator from the single-cell 'Type:' blob layout (e.g.
    新洣和洛杉矶-外高桥, whose whole receipt body is one cell): that cell's lines
    are NOT individually numeric, so it is left for the Type-blob recovery path
    in _row_parts. Here we only expand rows whose multi-line cells are
    individually qty-bearing (e.g. col '10\\n10\\n10\\n10') — the vertical-merge
    signature.
    """
    expanded = []
    for idx in range(1, len(rows) + 1):
        cells = rows[idx - 1]
        # find data cells whose lines are *individually* numeric (qty column
        # of a vertical-merge stack). Blob/merge cells hold descriptive text
        # whose lines are not numeric, so they are skipped here.
        qty_like_cols = {}
        any_multiline = False
        for c in cells:
            if c.column in exclude_cols or c.value is None:
                continue
            val = str(c.value)
            lines = val.split("\n")
            if len(lines) > 1:
                any_multiline = True
                numeric_lines = [
                    ln for ln in lines
                    if ln.strip()
                    and _STACK_QTY_LINE_RE.fullmatch(ln.strip())
                ]
                if len(numeric_lines) > 1:
                    qty_like_cols[c.column] = [ln for ln in (l.strip() for l in lines) if ln]
        # expand only when a column is a genuine vertical-merge qty column
        # (≥2 standalone-numeric lines) — this is the stack signature and
        # excludes the descriptive single-cell blob.
        if qty_like_cols and any_multiline and header_idx < idx <= end_idx:
            split_cols = dict(qty_like_cols)
            # pull non-numeric multi-line cells (unit/name columns) to align
            for c in cells:
                if c.column in exclude_cols or c.column in split_cols or c.value is None:
                    continue
                lines = str(c.value).split("\n")
                if len(lines) > 1:
                    split_cols[c.column] = [ln.strip() for ln in lines if ln.strip() != ""] or [""]
            # anchor the row count on the qty-like (numeric) column: it is the
            # reliable per-item spine, so a name column with an extra comment
            # line (e.g. the Chinese '烦请确认...' note) overflows and is merged
            # into the preceding item by _collect_packing_items' continuation
            # logic instead of fabricating a phantom qty-less row.
            ncols = max(len(v) for v in qty_like_cols.values())
            all_cols = {c.column: c for c in cells}
            for r in range(ncols):
                new_cells = []
                for col in sorted(all_cols):
                    orig = all_cols[col]
                    if col in split_cols and r < len(split_cols[col]):
                        new_cells.append(Cell(split_cols[col][r], col, orig.row))
                    else:
                        new_cells.append(Cell(None, col, orig.row))
                expanded.append(new_cells)
        else:
            expanded.append(cells)
    return expanded


def _find_end_of_listing(rows, start_idx, last_row) -> int:
    """Find the '**End of Listing**' footer row (1-based).

    A row carrying both an End-of-Listing marker AND a quantity is treated as
    data (the marker is embedded in a cell), not the footer.
    Returns ``last_row + 1`` if no genuine footer is found.
    """
    # `last_row` (the sheet's reported last row) can exceed len(rows) when the
    # worksheet has a phantom dimension (cells written then cleared, or a stray
    # format beyond the data) — clamp to the actual number of rows so the loop
    # can't index rows[idx-1] out of range.
    last_row = min(last_row, len(rows))
    for idx in range(start_idx, last_row + 1):
        text = _row_text(rows[idx - 1])
        if _END_RE.search(text):
            if _QM.has_qty(text):
                continue
            return idx
    return last_row + 1


_KIT_LABEL_RE = re.compile(r"^spare\s*kits?|spare\s*kit\s*\d+|^kit\s*\d+", re.IGNORECASE)


def _seq_only_row(cells) -> bool:
    """True when a row's first data cell is a bare sequence number (1.0, 2, 3.2...)
    and the row carries NO quantity — i.e. a standalone line-item row that the
    English packing scanner saw no qty on (qty lives on a sibling row, or the
    row has only seq+code). Used by _collect_packing_items to stop merging
    continuation lines into the previous item and instead emit this row as its
    own part (qty defaults to 1)."""
    for c in cells:
        if c.value is None:
            continue
        v = _clean(c.value).strip()
        if _STACK_QTY_LINE_RE.match(v):
            return True
        # first non-empty cell is the seq position; bail if it's not a bare number
        return False
    return False


def _seq_row_code(cells, exclude_cols) -> str:
    """Best-effort part-number/code for a seq-only line-item row.

    Seq-only rows (col1 = '2.0', no qty) typically carry their identity in a
    far column (e.g. col 14 '97005-2=97005'). _row_parts drops numeric/dash
    codes via _is_irrelevant (tuned for the name column), so we read that code
    directly. Returns the cleaned code, or the seq number itself if no code.
    """
    for c in cells:
        if c.column in exclude_cols or c.value is None:
            continue
        v = _clean(c.value).strip()
        # a code like '97005-2=97005', '97070-2.→97070', '97081.='
        if re.search(r"[\d]", v) and len(v) >= 2 and not _stack_qty_only(v):
            return v
    # fallback: the seq number itself
    for c in cells:
        if c.value is None:
            continue
        v = _clean(c.value).strip()
        if _STACK_QTY_LINE_RE.match(v):
            return v
    return ""


def _stack_qty_only(v: str) -> bool:
    """True if a cell value is a bare numeric qty (e.g. '1 3' or '10 10' from a
    stacked/vertical-merge qty column) and thus should not be treated as a part
    code by _seq_row_code."""
    return bool(_STACK_QTY_LINE_RE.fullmatch(v.strip()))


def _collect_packing_items(rows, start, end, exclude_cols, path, sheet_name, warn) -> list:
    items = []
    i = start
    while i < end:
        cells = rows[i - 1]
        rp = interpret_row(cells, exclude_cols)
        if rp.qty is None:
            # A qty-less row: apply the qty-less-as-new-item policies in order.
            # (1) merged-cell Type: blob that hides a qty+name — pure per-row
            # recovery (e.g. 新洣和洛杉矶-外高桥 row 12); (2) seq-only spill row
            # (col1 bare number, identity in a far code column — e.g. the 6
            # Repair-Kit codes in 丰和海-烟台 Sheet2); (3) standalone kit/spare
            # label ('SPARE KIT 4', 丰和海-烟台 Sheet1).
            rp = _recover_qtyless(rp)
            if rp.qty is None:
                joined_name = rp.assembled()[0] or ""
                if joined_name and not _is_signature(joined_name) and _KIT_LABEL_RE.match(joined_name):
                    items.append(Part(name=_trim_footer(joined_name), qty=1.0, unit="个", type=None))
                    i += 1
                    continue
                if i > start and _seq_only_row(cells) and joined_name and not _is_irrelevant(joined_name):
                    code = _seq_row_code(cells, exclude_cols) or joined_name
                    items.append(Part(name=_trim_footer(code.strip(" -–—")), qty=1.0, unit="个", type=None))
                    i += 1
                    continue
                # qty-less and not a recoverable kit/seq row -> skip (was a
                # continuation line or header/footer). Advance without emitting.
                i += 1
                continue

        j = i + 1
        name_tokens = list(rp.name_tokens)
        type_tokens = list(rp.type_tokens)
        while j < end:
            nxt_cells = rows[j - 1]
            nrp = interpret_row(nxt_cells, exclude_cols)
            if nrp.qty is not None:
                break
            # Stop merging continuation lines when we hit a standalone
            # seq-number row — it is a NEW line item, not a Type/spec note for
            # the current part (丰和海-烟台 Sheet2 rows 17-24 are seq-only codes
            # that belong to separate parts, not continuations of row 16).
            if _seq_only_row(nxt_cells):
                break
            # Type: blob recovery also applies to continuation rows (a qty-less
            # following line may itself hold the qty+name inline).
            nrp = _recover_qtyless(nrp)
            if nrp.qty is not None:
                break
            if _END_RE.search(_row_text(nxt_cells)):
                break
            name_tokens.extend(nrp.name_tokens)
            type_tokens.extend(nrp.type_tokens)
            rp_recovered = _recover_qtyless(RowParts(qty=None, unit=None, name_tokens=name_tokens, type_tokens=type_tokens))
            # if the merged tokens revealed a qty, adopt it and stop
            if rp_recovered.qty is not None:
                rp = rp_recovered
                qty, unit = rp.qty, rp.unit
                break
            rp = RowParts(qty=rp.qty, unit=rp.unit, name_tokens=name_tokens, type_tokens=type_tokens)
            j += 1
        qty, unit = rp.qty, rp.unit

        name = " ".join(dict.fromkeys(p for p in name_tokens if p)).strip(" -–—")
        type_str = "; ".join(dict.fromkeys(t for t in type_tokens if t)).strip(" -–—")
        name = _trim_footer(name)
        type_str = _trim_footer(type_str)
        if not name and type_str and len(type_str) <= 60:
            name, type_str = type_str, ""
        if not name:
            if warn:
                warn(f"{path.name}/{sheet_name} 第 {i} 行备件缺少名称（数量 {qty:g} {unit or '个'}）")
            name = "(未填写名称)"
        items.append(Part(name=name, qty=qty, unit=unit or "个", type=type_str or None))
        i = j if j > i else i + 1
    return items


def _parse_packing_headerless(sheet, path, warn) -> list:
    """Fallback for a Yuantong receipt whose 'Item/Quantity/Particulars' label
    row is missing entirely (e.g. 德胜海.xlsx Sheet4): an '**End of Listing**'
    footer and qty-bearing data rows are still present, so infer the table from
    the first qty row up to the End-of-Listing marker.

    Only fires when an End-of-Listing footer exists -- that footer is the
    reliable signal of a packing list, so Chinese 签收单 / delivery-note forms
    (which lack it) are deliberately left to the normal 'skipped' path."""
    rows = list(sheet.iter_rows())
    last = sheet.last_row
    end = _find_end_of_listing(rows, 1, last)
    if end > last:
        return []

    start = None
    for idx in range(1, end):
        if _QM.has_qty(_row_text(rows[idx - 1])):
            start = idx
            break
    if start is None:
        return []

    # Group each qty row with its following continuation (Type/spec) lines,
    # reusing _collect_packing_items with no exclude_cols (no header => no
    # separate Part-No column; pure-numeric codes are already dropped by
    # _is_irrelevant) and bounded by start/end instead of a header.
    return _collect_packing_items(rows, start, end, set(), path, sheet.name, warn)


def _parse_packing_sheet(sheet, path, warn) -> list:
    header_row, exclude_cols = _find_packing_header(sheet)
    if header_row is None:
        if warn:
            warn(f"{path.name}/{sheet.name}: 未找到 Item/Quantity 表头，跳过该表")
        return []

    rows = list(sheet.iter_rows())
    end = _find_end_of_listing(rows, header_row, sheet.last_row)
    # Some packing lists stack several data rows into one cell per column
    # (newline-separated, e.g. 中远高雄-天津26-10-13.xlsx); normalize those into
    # one logical row per item, then recompute the End-of-Listing bound against
    # the expanded row list so footer indexing stays correct.
    expanded = _expand_multiline_rows(rows, header_row, end, exclude_cols)
    end = _find_end_of_listing(expanded, header_row, len(expanded)) if len(expanded) != len(rows) else end
    return _collect_packing_items(expanded, header_row, end, exclude_cols, path, sheet.name, warn)


# ---- number / text helpers --------------------------------------------

def _to_number(value) -> Optional[float]:
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", "").replace("，", "")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        pass
    m = re.search(r"-?\d+(?:\.\d+)?", text)
    if m:
        try:
            return float(m.group(0))
        except ValueError:
            return None
    return None


def _to_text(value) -> Optional[str]:
    if value is None:
        return None
    text = str(value).strip()
    return text or None


# ---- public API -------------------------------------------------------

class SheetLayout(Protocol):
    """A worksheet layout: how to recognise a sheet and parse it into parts.

    The protocol is the seam that keeps :func:`parse_source` from carrying a
    4-way inline dispatch. Each layout owns one schema: it pairs its header
    recogniser with the row interpreter that consumes that schema's columns.
    """

    def recognizes(self, sheet: SpreadsheetSheet) -> bool: ...

    def parse_sheet(self, sheet: SpreadsheetSheet, path, warn) -> list: ...


class ChineseHeaderLayout:
    """Chinese receipt / material list: a header row carrying 名称 + 数量.

    Claims packed single-column sheets, "header cell holds stacked data"
    sheets, and standard multi-column sheets — discriminated by
    :func:`_dispatch_chinese_schema`, which is the single seam owning that
    3-way choice (so editing one shape = editing one place, not re-branching
    in parse_sheet).
    """

    def recognizes(self, sheet: SpreadsheetSheet) -> bool:
        # Fast early-exit: a genuine Chinese header sits on row 2-ish, so the
        # common case returns without a full-sheet scan.
        return _find_header_row(sheet)[0] is not None

    def parse_sheet(self, sheet: SpreadsheetSheet, path, warn) -> list:
        header_row, mapping = _find_header_row(sheet)
        return _dispatch_chinese_schema(sheet, mapping, header_row, path, warn)


def _dispatch_chinese_schema(sheet, mapping, header_row, path, warn) -> list:
    """Route a recognized Chinese-header sheet to the right row interpreter.

    This is the *one* place that decides packed vs. multiline-header-data vs.
    standard for Chinese sheets — the seam Candidate 6 identifies as the
    real dispatch surface (the deletion test: inling this into parse_source
    would not reduce complexity; collapsing it to one named function lets
    each branch be tested directly).
    """
    if _is_packed_format(mapping):
        return _parse_packed_sheet(sheet, mapping, header_row, path, warn)
    if _header_multiline_data(sheet, mapping, header_row):
        return _parse_standard_multiline_header(sheet, mapping, header_row, path, warn)
    return _parse_standard(sheet, mapping, header_row, path, warn)


class EnglishPackingLayout:
    """English Receipt/Packing List (e.g. 德胜海/远棠湾): Item/Quantity(Unit)/Particulars.

    This is the *fallback* layout: it claims every sheet the Chinese layout did
    not, in LAYOUTS priority order. That preserves the historical ``else`` branch
    &mdash; it lets non-packing junk sheets (e.g. test_synthetic ``NoHeader``)
    reach ``parse_sheet`` so they warn-and-skip (``_parse_packing_sheet`` emits
    "未找到 Item/Quantity 表头，跳过该表"), and lets header-less Yuantong receipts
    fall through to ``_parse_packing_headerless``.
    """

    def recognizes(self, sheet: SpreadsheetSheet) -> bool:
        # Catch-all: LAYOUTS orders Chinese first, so we only ever see sheets
        # that aren't a Chinese-header sheet. Returning True without a second
        # ``_find_header_row`` scan is both cheaper and behaviour-identical.
        return True

    def parse_sheet(self, sheet: SpreadsheetSheet, path, warn) -> list:
        parts = _parse_packing_sheet(sheet, path, warn)
        if not parts:
            # Header-less Yuantong packing list (e.g. 德胜海.xlsx Sheet4): the
            # Item/Quantity/Particulars label row is missing, but an End-of-
            # Listing footer and qty-bearing rows remain -> recover them.
            parts = _parse_packing_headerless(sheet, path, warn)
        return parts


#: Ordered, partition-style list of layouts. The first whose ``recognizes``
#: returns True claims a sheet. Chinese first; English is the catch-all fallback.
LAYOUTS: list = [ChineseHeaderLayout(), EnglishPackingLayout()]


def parse_source(path, warn=None, cache=None) -> list:
    """Parse a source Excel file (all sheets) into a list of Part objects.

    Optional callable warn(msg) receives messages about skipped/unparseable rows.
    Optional ``cache``: a :class:`WorkbookCache`. When ``None`` (the default) a
    fresh cache is created and cleared for the call &mdash; hermetic by default.
    Pass a shared cache from a request to dedupe workbook opens across
    :func:`detect_vessel_pair` / :func:`load_vessel_names` / :func:`parse_sources`.
    """
    path = Path(path)
    parts = []
    with _cache_scope(cache) as co:
        for sheet in co.open(path).sheets:
            for layout in LAYOUTS:
                if layout.recognizes(sheet):
                    parts.extend(layout.parse_sheet(sheet, path, warn))
                    break

    if not parts:
        raise ValueError(f"在 {path.name} 中没有解析到备件数据")
    return parts


def merge_parts(parts) -> list:
    """Collapse parts sharing the same 名称 (``name``) into a single row.

    The 报关清单 wants one row per distinct part; identical names must be
    combined. Quantities are summed; the per-unit ``weight``/``price`` are
    aggregated as a quantity-weighted average so the generated per-row totals
    (``per-unit x qty``) and the sheet's total row stay correct:

        merged.weight = sum(weight_i * qty_i) / sum(qty_i)

    ``type`` (spec/model) and ``unit`` keep the first non-empty value. A None
    weight/price on every member stays None (blank cell, not zero).

    Merging is keyed on ``name`` alone — per the operator's requirement. Use a
    name+type key here if different specs should stay separate rows.
    """
    grouped = OrderedDict()
    for p in parts:
        key = p.name
        acc = grouped.get(key)
        if acc is None:
            grouped[key] = [p.qty, p.weight * p.qty if p.weight is not None else None,
                            p.price * p.qty if p.price is not None else None,
                            p.type, p.unit]
            continue
        acc[0] += p.qty  # sum qty
        # accumulate qty-weighted totals so we can divide for the weighted average
        if p.weight is not None and acc[1] is not None:
            acc[1] += p.weight * p.qty
        elif p.weight is not None and acc[1] is None:
            acc[1] = p.weight * p.qty
        if p.price is not None and acc[2] is not None:
            acc[2] += p.price * p.qty
        elif p.price is not None and acc[2] is None:
            acc[2] = p.price * p.qty
        if acc[3] is None and p.type is not None:
            acc[3] = p.type
        if acc[4] is None and p.unit is not None:
            acc[4] = p.unit

    merged = []
    for key, (qty, wsum, psum, typ, unit) in grouped.items():
        if wsum is not None and qty:
            wsum /= qty
        if psum is not None and qty:
            psum /= qty
        merged.append(Part(name=key, qty=qty, weight=wsum, price=psum, type=typ, unit=unit))
    return merged


def parse_sources(paths, warn=None, cache=None) -> list:
    """Parse one or more source files, merging all parts in order."""
    all_parts = []
    with _cache_scope(cache) as co:
        for p in paths:
            all_parts.extend(parse_source(p, warn=warn, cache=co))
    return merge_parts(all_parts)


def detect_vessel(paths, cache=None) -> Optional[str]:
    """Try to guess the vessel name from the source files (船名 / 船名/单位 / Vessel Name).

    Delegates to :func:`detect_vessel_pair` and returns the Chinese name if
    found, falling back to the English name &mdash; the same traversal logic is no
    longer duplicated here.
    """
    chinese, english = detect_vessel_pair(paths, cache=cache)
    return chinese or english  # type: ignore[no-any-return]


# ---- bilingual vessel name (中英文船名对照表) ----------------------------

_CJK = re.compile(r"[\u4e00-\u9fff]+")

# traditional -> simplified characters commonly found in ship/port/city names
_T2S = {
    "遠": "远", "偉": "伟", "衛": "卫", "萬": "万", "東": "东", "蘭": "兰",
    "灣": "湾", "馬": "马", "學": "学", "華": "华", "電": "电", "機": "机",
    "艦": "舰", "號": "号", "長": "长", "陽": "阳", "亞": "亚", "歐": "欧",
    "廣": "广", "國": "国", "紐": "纽", "約": "约", "倫": "伦", "漢": "汉",
    "羅": "罗", "維": "维", "爾": "尔", "澤": "泽", "內": "内", "園": "园",
    "豐": "丰", "匯": "汇", "駿": "骏", "鵬": "鹏", "龍": "龙", "麗": "丽",
    "書": "书", "畫": "画", "廠": "厂", "場": "场", "館": "馆", "樓": "楼",
    "標": "标", "樣": "样", "權": "权", "歡": "欢", "橋": "桥", "蘇": "苏",
    "薩": "萨", "賓": "宾", "賽": "赛", "貝": "贝", "貨": "货", "車": "车",
    "輪": "轮", "軸": "轴", "銅": "铜", "鋼": "钢", "鐵": "铁", "鈴": "铃",
    "銀": "银", "鏈": "链", "鐘": "钟", "燈": "灯", "點": "点", "熱": "热",
    "愛": "爱", "樂": "乐", "興": "兴", "舊": "旧", "與": "与", "從": "从",
    "後": "后", "來": "来", "見": "见", "現": "现", "視": "视", "親": "亲",
    "覺": "觉", "觀": "观", "規": "规", "則": "则", "製": "制", "複": "复",
    "烏": "乌", "聖": "圣", "塞": "塞", "納": "纳", "島": "岛", "嶼": "屿",
    "鎮": "镇", "瀋": "沈", "連": "连", "臺": "台", "廈": "厦", "門": "门",
    "煙": "烟", "瓊": "琼", "濱": "滨", "寧": "宁", "溫": "温", "營": "营",
    "蘆": "芦", "錦": "锦", "雲": "云", "黃": "黄", "鹽": "盐", "鏟": "铲",
    "蓮": "莲", "綠": "绿", "極": "极", "紅": "红", "裏": "里", "幾": "几",
    "遜": "逊", "萊": "莱", "雙": "双", "蠍": "蝎", "獅": "狮", "寶": "宝",
    "魚": "鱼", "鵑": "鹃", "楊": "杨", "櫻": "樱", "櫚": "榈", "膠": "胶",
    "楓": "枫", "樺": "桦", "腦": "脑", "樸": "朴", "檸": "柠", "蘋": "苹",
    "藍": "蓝", "無": "无", "欖": "榄", "霧": "雾", "菠": "菠",
    "蘿": "萝", "絲": "丝", "蔥": "葱", "薑": "姜", "歸": "归", "參": "参",
    "棗": "枣", "翹": "翘", "葉": "叶", "蟲": "虫", "靈": "灵", "窩": "窝",
    "鮑": "鲍", "蝦": "虾", "裝": "装", "紙": "纸", "織": "织", "滌": "涤",
    "綸": "纶", "襪": "袜", "褲": "裤", "襯": "衬", "夾": "夹", "傘": "伞",
    "櫃": "柜", "鋪": "铺", "蓋": "盖", "單": "单", "簾": "帘", "發": "发",
    "櫥": "橱", "凍": "冻", "飯": "饭", "壺": "壶", "盤": "盘", "鉗": "钳",
    "錘": "锤", "鑿": "凿", "鋸": "锯", "鉋": "刨", "銼": "锉", "鋁": "铝",
    "鉛": "铅", "鋅": "锌", "錫": "锡", "鎳": "镍", "鉻": "铬", "鈦": "钛",
    "鎂": "镁", "鎢": "钨", "鉬": "钼", "釩": "钒", "錳": "锰", "鈷": "钴",
    "鉑": "铂", "氫": "氢", "氬": "氩", "鈉": "钠", "鉀": "钾", "鈣": "钙",
    "鋰": "锂", "鈹": "铍", "釔": "钇", "鋯": "锆", "鈮": "铌", "鍀": "锝",
    "釕": "钌", "銠": "铑", "鈀": "钯", "鎘": "镉", "銦": "铟", "銻": "锑",
    "鍶": "锶", "銣": "铷", "銫": "铯", "鋇": "钡", "鑭": "镧", "鈰": "铈",
    "鐠": "镨", "釹": "钕", "釤": "钐", "銪": "铕", "鋱": "铽", "鏑": "镝",
    "鉺": "铒", "銩": "铥", "鐿": "镱", "鑥": "镥", "鉿": "铪", "鉭": "钽",
    "錸": "铼", "鋨": "锇", "銥": "铱", "鉍": "铋", "釙": "钋", "鈁": "钫",
    "鐳": "镭", "錒": "锕", "釷": "钍", "鏷": "镤", "鈾": "铀", "鎿": "镎",
    "鈽": "钚", "鋂": "镅", "鋦": "锔", "鉳": "锫", "鉲": "锎", "鎄": "锿",
    "鐨": "镄", "鍆": "钔", "鍩": "锘", "鐒": "铹", "鑪": "𬬻", "𨧀": "𬭊",
    "𨭎": "𬭳", "𨨏": "𬭛", "𨭆": "𬭶", "錀": "𬬭", "鎶": "鿔", "鉨": "鿭",
    "鈇": "𫓧", "鏌": "镆", "鉝": "𫟷",
}


def _zh_key(s: str) -> str:
    """Normalize a Chinese name: fullwidth->halfwidth, strip spaces, trad->simplified."""
    s = unicodedata.normalize("NFKC", str(s)).replace(" ", "").replace("\u3000", "")
    return "".join(_T2S.get(ch, ch) for ch in s)


def _en_key(s: str) -> str:
    """Normalize an English/romanized name: uppercase, keep letters/digits only."""
    return re.sub(r"[^A-Z0-9]", "", str(s).upper())


def _split_zh_en(val: str):
    """Split a vessel value like 'COSMERRY LAKE(遠怡湖)' or '远怡湖COSMERRY LAKE' into (chinese, english)."""
    val = str(val).strip().lstrip(":")
    m = re.search(r"[（(]([^）)]*)[)）]", val)
    zh = None
    if m and re.search(r"[\u4e00-\u9fff]", m.group(1)):
        zh = m.group(1).strip()
        val = (val[: m.start()] + val[m.end():]).strip()
    else:
        m = re.search(_CJK, val)
        if m:
            zh = m.group(0).strip()
            val = (val[: m.start()] + val[m.end():]).strip()
    en = val.strip().strip(": ")
    en = re.sub(r"[^A-Za-z0-9\u4e00-\u9fff]+$", "", en)  # strip trailing punctuation
    if zh is None and not en:
        return None, None
    return zh, en or None


def detect_vessel_pair(paths, cache=None):
    """Return (chinese, english) vessel names found in the sources, or (None, None)."""
    with _cache_scope(cache) as co:
        for p in paths:
            p = Path(p)
            try:
                sheets = co.open(p).sheets
            except Exception:
                continue
            for sheet in sheets:
                for row in sheet.iter_rows():
                    texts = [str(c.value).strip() for c in row if c.value is not None]
                    joined = " ".join(texts)

                    m = re.search(r"船名\s*[:：]\s*(\S+)", joined)
                    if m:
                        zh, en = _split_zh_en(m.group(1))
                        if zh or en:
                            return zh, en

                    for i, t in enumerate(texts):
                        if "船名/单位" in t or "船名／单位" in t:
                            for other in texts[i + 1:]:
                                if other:
                                    return _split_zh_en(other)
                            break

                    for i, t in enumerate(texts):
                        if "vessel name" not in t.lower():
                            continue
                        m = re.search(r"[Vv]essel\s+[Nn]ame\s*[:：]?\s*(.*)", t)
                        val = (m.group(1) if m else "").strip()
                        if not val:
                            for other in texts[i + 1:]:
                                if not other.lstrip(":"):
                                    continue
                                res = _split_zh_en(other.lstrip(":"))
                                if res[0] or res[1]:
                                    return res
                            continue
                        res = _split_zh_en(val)
                        if res[0] or res[1]:
                            return res
    return None, None


def load_vessel_names(path, cache=None):
    """Load the 中英文船名 lookup workbook -> (zh2en, en2zh) name mappings."""
    path = Path(path)
    zh2en, en2zh = {}, {}
    with _cache_scope(cache) as co:
        for sheet in co.open(path).sheets:
            rows = list(sheet.iter_rows())
            if not rows:
                continue
            header = rows[0]
            pair_cols = []
            for c in header:
                h = _clean(c.value)
                if not h or ("中文" not in h and h != "船名"):
                    continue
                for c2 in header:
                    if c2.column <= c.column:
                        continue
                    h2 = _clean(c2.value)
                    if not h2:
                        continue
                    if "英文" in h2 or "拼音" in h2:
                        pair_cols.append((c.column, c2.column))
                        break
            for r in rows[1:]:
                row_map = {c.column: _clean(c.value) for c in r}
                for cn_col, en_col in pair_cols:
                    cn = row_map.get(cn_col)
                    en = row_map.get(en_col)
                    if cn and en:
                        zh2en.setdefault(_zh_key(cn), _clean(en))
                        en2zh.setdefault(_en_key(en), _zh_key(cn))
    return zh2en, en2zh


def bilingual_vessel(vessel, zh2en, en2zh, english=None, chinese=None):
    """Return a '中文 英文' string when the vessel can be resolved via the lookup table.

    If an English name was read from the source it is matched against the lookup
    first (handles traditional/simplified Chinese differences). Otherwise the
    Chinese name is matched (with a light traditional->simplified conversion).
    Unresolvable names are returned unchanged.
    """
    if english:
        en_key = _en_key(english)
        if en_key in en2zh:
            zh = en2zh[en_key]
            en = zh2en.get(zh, _clean(english))
            return f"{zh} {en}"
        zh = _clean(chinese or vessel or "")
        return f"{zh} {_clean(english)}".strip()
    zh = _clean(chinese or vessel or "")
    key = _zh_key(zh)
    if key in zh2en:
        return f"{key} {zh2en[key]}"
    return zh.strip()