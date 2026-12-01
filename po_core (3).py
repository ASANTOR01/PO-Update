"""
po_core.py  (v4 - supports two buyer PO layouts + their variants)
=================================================================
v3: size header may show any run of sizes (e.g. XS S M L only for women's POs);
    one PDF may contain several POs (TOTALs are added up, Dispatch No./ETD per PO).
v4: sample / pre-production POs (e.g. "Pre_FS_Epyllion"):
    - order numbers like TRS0015692
    - the header prints ONLY the sizes that have a quantity, packed from the left
      ("Order No. M L ..."), even a single size ("Order No. S ...")
    - quantity unit "piece(s)" instead of "PCS"
    - empty Dispatch No. -> File column = file name + Lot (e.g. "Pre_FS_Epyllion - Zalando")
    Sizes that are not printed on a PO are written as 0.
Core logic for the PO extractor: PDF parsing + Excel export.
Free of any UI code so it can be tested / reused from a script.

Two PDF layouts are supported and auto-detected per file:

  LEGACY  ("WBDCSBC......" POs)
      Customer Order No. | Style No. | Color | XS..XXL | Total | Unit Price | ETD | Ship Mode
      Style heading : "L/S Chase T-Shirt Loose - 36N7.Q16"
      Numbers       : 1,234  /  5.39          (comma thousands, dot decimal)
      ETD           : per row ("15 Oct 26")
      Sub total     : one per page

  BF  ("BF27E....." POs, new format)
      Order No. | Style No. | Color | XS..XXL | Quanity (PCS) | Unit Price (USD)
      Style heading : "Harper Polo, Cotton Jersey, 340 g/m2"  -> Sty + Fabrication
      Numbers       : 1.045  /  16,93         (dot thousands, comma decimal)
      ETD           : once per page header ("Requested ETD 15.02.2027")
      Subtotal      : after every style block; a block may continue on the next page

Why word coordinates instead of plain text?
    Blank size cells (e.g. no XS, or women's styles that stop at L) simply vanish
    from extracted text, so "205 375 305 115" cannot be mapped to sizes by order.
    We therefore read word positions and assign every number to the nearest
    size-header column.
"""

from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from datetime import datetime
from typing import BinaryIO, Optional

import pandas as pd
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------- #
# Constants
# --------------------------------------------------------------------------- #
SIZES = ["XS", "S", "M", "L", "XL", "XXL"]

# Output columns, matching the latest template ("PO_Summary" dummy sheet).
COLUMNS_FULL = [
    "File", "Sty", "Fabrication", "PO", "Color Code", "Color",
    "XS", "S", "M", "L", "XL", "XXL", "Pc", "Price", "ETD",
]
COLUMNS_NO_FABRICATION = [c for c in COLUMNS_FULL if c != "Fabrication"]

# The template's right-hand block is a set of XLOOKUPs into an external
# workbook. They cannot be derived from a PDF, so only the headers are
# reproduced (cells left empty) so the layout is identical.
LOOKUP_HEADERS = ["Color Code", "Color", "XS", "S", "M", "L", "XL", "XXL", "Pc", "Price", "ETD"]

# Legacy template joins style name and style code with 3 spaces:
#   "L/S Chase T-Shirt Loose   - 36N7.Q16"
STYLE_JOINER = "   "

LAYOUT_LEGACY = "legacy"
LAYOUT_BF = "bf"

# Distance between two size columns (pt) on the BF layout. Only needed when a
# page header prints a single size, so the spacing can't be measured.
DEFAULT_SIZE_PITCH = 21.3

# Header words that start the right-hand block of the BF page header
# ("Delivery Address", "VAT Registration No.", ...). Values of the left-hand
# fields (Dispatch No., Lot) always sit left of this block.
_RIGHT_BLOCK_WORDS = {"Delivery", "VAT", "Phone", "Fax", "Bank", "Account"}

# Row-level regexes (layout independent)
# Order No.: letters + digits, e.g. 26TRHK02215 / 26TR007256 / TRS0015692.
# (Safe to keep broad: an item row also needs a Style No. like I036893.3IT.GD.03 next to it.)
RE_ORDER = re.compile(r"^(?=[A-Z0-9]*\d)(?=[A-Z0-9]*[A-Z])[A-Z0-9]{6,}$")
RE_STYLE_NO = re.compile(r"^[A-Z0-9]+(?:\.[A-Z0-9]+){2,}$")             # I036893.3IT.GD.03
RE_LEGACY_STYLE_HEADER = re.compile(r"^(?P<name>.+?)\s+-\s+(?P<code>\S+)$")
RE_LEGACY_ETD = re.compile(r"(\d{1,2})\s+([A-Za-z]{3})\s+(\d{2,4})")    # 15 Oct 26
RE_BF_ETD = re.compile(r"Requested\s+ETD\s+(\d{1,2})\.(\d{1,2})\.(\d{4})")


# --------------------------------------------------------------------------- #
# Number formats (the two layouts use opposite separators)
# --------------------------------------------------------------------------- #
@dataclass(frozen=True)
class NumFmt:
    thousands: str
    decimal: str

    @property
    def re_int(self) -> re.Pattern:
        t = re.escape(self.thousands)
        return re.compile(rf"^\d{{1,3}}(?:{t}\d{{3}})+$|^\d+$")

    @property
    def re_dec(self) -> re.Pattern:
        t, d = re.escape(self.thousands), re.escape(self.decimal)
        return re.compile(rf"^\d{{1,3}}(?:{t}\d{{3}})*{d}\d+$|^\d+{d}\d+$")

    def to_int(self, s: str) -> int:
        return int(s.replace(self.thousands, ""))

    def to_float(self, s: str) -> float:
        return float(s.replace(self.thousands, "").replace(self.decimal, "."))


FMT_LEGACY = NumFmt(",", ".")
FMT_BF = NumFmt(".", ",")


# --------------------------------------------------------------------------- #
# Data containers
# --------------------------------------------------------------------------- #
@dataclass
class ParseResult:
    """Result of parsing one PDF."""
    file_label: str
    layout: str = ""
    rows: list[dict] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    printed_total_pcs: Optional[int] = None      # "TOTAL" line on the PO
    printed_total_amount: Optional[float] = None


# --------------------------------------------------------------------------- #
# Generic helpers
# --------------------------------------------------------------------------- #
def file_label_from_name(filename: str) -> str:
    """
    Convert an uploaded filename into the label used in column A.

        WBDCSBC271740_20_.pdf   -> WBDCSBC271740[20]
        WBDCSBC271740 (20).pdf  -> WBDCSBC271740[20]
        WBDCSBC271840.pdf       -> WBDCSBC271840
    """
    stem = re.sub(r"\.pdf$", "", filename.strip(), flags=re.I)
    m = re.match(r"^(.*?)_(\d+)_$", stem) or re.match(r"^(.*?)\s*\((\d+)\)$", stem)
    return f"{m.group(1)}[{m.group(2)}]" if m else stem


def _bf_label(dispatch_no: Optional[str], filename: str, lot: Optional[str] = None) -> str:
    """
    Label for new-format POs: Dispatch No. + the trailing download counter of the
    file name, e.g. 'BF27E02001_LOT_1_UW0287_28__53_.pdf' -> 'BF27E02001[53]'.
    POs without a Dispatch No. (sample orders) use the file name + Lot, e.g.
    'Pre_FS_Epyllion.pdf', Lot 'Zalando' -> 'Pre_FS_Epyllion - Zalando'.
    (Edit here if you prefer a different File-column convention.)
    """
    if not dispatch_no:
        base = file_label_from_name(filename)
        return f"{base} - {lot}" if lot else base
    stem = re.sub(r"\.pdf$", "", filename.strip(), flags=re.I)
    m = re.search(r"[_\s(](\d+)[_)]*$", stem)
    return f"{dispatch_no}[{m.group(1)}]" if m else dispatch_no


def _group_lines(words: list[dict], tol: float = 3.5) -> list[list[dict]]:
    """Group pdfplumber words into visual lines (by vertical position)."""
    lines: list[list[dict]] = []
    for w in sorted(words, key=lambda w: (w["top"], w["x0"])):
        if lines and abs(lines[-1][0]["top"] - w["top"]) <= tol:
            lines[-1].append(w)
        else:
            lines.append([w])
    return [sorted(l, key=lambda w: w["x0"]) for l in lines]


def _split_merged_numbers(words: list[dict]) -> list[dict]:
    """
    Undo pdfplumber gluing neighbouring numbers together.

    Size columns are only ~21pt apart, so two 4-digit quantities such as
    "1.460" and "1.231" end up ~2pt apart - closer than pdfplumber's default
    3pt word gap - and come out as ONE word "1.4601.231", which is not a valid
    number and was silently skipped. Characters inside one number touch
    (gap ~0), so we split any word containing digits wherever two consecutive
    characters are separated by a visible gap.
    """
    out: list[dict] = []
    for w in words:
        chars = w.pop("chars", None)
        if not chars or not any(ch.isdigit() for ch in w["text"]):
            out.append(w)
            continue
        groups = [[chars[0]]]
        for prev, ch in zip(chars, chars[1:]):
            gap_limit = max(0.5, 0.06 * float(ch.get("size") or 8))   # ~0.5pt at 8pt text
            if ch["x0"] - prev["x1"] > gap_limit:
                groups.append([ch])
            else:
                groups[-1].append(ch)
        if len(groups) == 1:
            out.append(w)
            continue
        for g in groups:
            out.append({**w, "text": "".join(c["text"] for c in g),
                        "x0": g[0]["x0"], "x1": g[-1]["x1"]})
    return out


def _center(w: dict) -> float:
    return (w["x0"] + w["x1"]) / 2


def _line_text(line: list[dict]) -> str:
    return " ".join(w["text"] for w in line)


def _is_size_header(line: list[dict]) -> bool:
    """
    Table header line = a line carrying the size labels.

    The printed size run varies: XS..XXL, XS..L, or - on sample POs - only the
    sizes that have a quantity, down to a single one ("Order No. M Quanity ...").
    So accept 3+ distinct size labels, or 1+ when the line also carries the
    'Order No.' column title.
    """
    texts = [w["text"] for w in line]
    found = {t for t in texts if t in SIZES}
    return len(found) >= 3 or (len(found) >= 1 and "Order" in texts and "No." in texts)


def _size_header_centers(line: list[dict]) -> Optional[tuple[dict, Optional[float]]]:
    """
    ({size: x_center}, column_pitch) for the sizes actually printed in a header
    line (any subset of SIZES, in order), else None.

    The PDF packs the printed size columns next to each other (a header "S L"
    has L in the 2nd column), so the pitch is the average distance between
    consecutive printed labels. With a single label the pitch is None and the
    caller falls back to the last known / default pitch.
    """
    centers: dict[str, float] = {}
    for w in line:
        if w["text"] in SIZES and w["text"] not in centers:
            centers[w["text"]] = _center(w)
    present = [s for s in SIZES if s in centers]
    if not present:
        return None
    xs = [centers[s] for s in present]
    if any(b <= a for a, b in zip(xs, xs[1:])):      # labels must run left -> right
        return None
    pitch = (xs[-1] - xs[0]) / (len(xs) - 1) if len(xs) > 1 else None
    return {s: centers[s] for s in present}, pitch


def _left_field_value(line: list[dict], label_words: int, right_x: float) -> Optional[str]:
    """
    Value of a left-hand page-header field such as 'Dispatch No. BF27E02002' or
    'Lot Zalando': the words after the label that sit left of the right-hand
    block. Returns None when the field is empty (e.g. 'Dispatch No.' followed
    only by the delivery address 'Musterlager' on the far right).
    """
    vals = [w["text"] for w in line[label_words:] if w["x0"] < right_x]
    return " ".join(vals).strip() or None


def detect_layout(pages_text: list[str]) -> str:
    """Decide which layout a PDF uses from its text."""
    blob = "\n".join(pages_text)
    if "Requested ETD" in blob or "Dispatch No." in blob:
        return LAYOUT_BF
    return LAYOUT_LEGACY


# --------------------------------------------------------------------------- #
# Public entry point
# --------------------------------------------------------------------------- #
def parse_po_pdf(source: BinaryIO | str, filename: str) -> ParseResult:
    """
    Parse one PO PDF (either layout) into item rows.

    `source` may be a path or a binary file-like object (Streamlit upload).
    Only genuine item rows are returned: header blocks, style headings,
    Sub total / TOTAL lines, remarks and signature areas are all ignored.
    """
    with pdfplumber.open(source) as pdf:
        pages = []
        for page in pdf.pages:
            words = page.extract_words(keep_blank_chars=False, use_text_flow=False,
                                       return_chars=True)
            pages.append(_group_lines(_split_merged_numbers(words)))

    first = detect_layout([" ".join(_line_text(l) for l in lines) for lines in pages])
    other = LAYOUT_BF if first == LAYOUT_LEGACY else LAYOUT_LEGACY

    result = _parse_pages(pages, first, filename)
    if not result.rows:                       # detection wrong? try the other layout
        alt = _parse_pages(pages, other, filename)
        if alt.rows:
            result = alt
    if not result.rows:
        result.warnings.insert(0, "No item rows found - is this a supported PO layout?")
    return result


# --------------------------------------------------------------------------- #
# Layout-aware page parser
# --------------------------------------------------------------------------- #
def _parse_pages(pages: list[list[list[dict]]], layout: str, filename: str) -> ParseResult:
    is_bf = layout == LAYOUT_BF
    fmt = FMT_BF if is_bf else FMT_LEGACY
    result = ParseResult(file_label=file_label_from_name(filename), layout=layout)

    # State carried across pages: a style block can span a page break. The size
    # header is re-printed on every table page and can differ between POs
    # (XS..XXL vs XS..L), so it is re-read every time a header line appears.
    # One PDF may also hold several POs back to back (e.g. "Lot 2" + "Lot HKDC"),
    # each with its own Dispatch No. / Requested ETD / TOTAL.
    style = fabrication = ""
    header = None
    etd: Optional[datetime] = None
    block_pcs, block_amt = 0, 0.0           # running totals since last Subtotal
    dispatch_no = lot = None
    pitch = DEFAULT_SIZE_PITCH              # last measured size-column spacing
    total_pcs, total_amt, totals_seen = 0, 0.0, 0

    for page_no, lines in enumerate(pages, start=1):
        # ---- page-level fields (BF layout only) ---------------------------
        if is_bf:
            right_xs = [w["x0"] for l in lines for w in l
                        if w["text"] in _RIGHT_BLOCK_WORDS and w["x0"] > 250]
            right_x = min(right_xs) if right_xs else 450.0
            for line in lines:
                text = _line_text(line)
                m = RE_BF_ETD.search(text)
                if m:
                    d, mo, y = map(int, m.groups())
                    try:
                        etd = datetime(y, mo, d)
                    except ValueError:
                        result.warnings.append(f"Page {page_no}: invalid Requested ETD '{m.group(0)}'.")
                if line[0]["text"] == "Dispatch" and len(line) > 1 and line[1]["text"] == "No.":
                    dispatch_no = _left_field_value(line, 2, right_x)   # None if empty
                if line[0]["text"] == "Lot":
                    lot = _left_field_value(line, 1, right_x)

        in_table = False
        for line in lines:
            text = _line_text(line)
            first = line[0]["text"]

            # ---- table boundaries ----------------------------------------
            if _is_size_header(line):
                parsed = _size_header_centers(line)
                if parsed:
                    centers, measured = parsed
                    if measured:                # single size -> keep last known spacing
                        pitch = measured
                    header = (centers, pitch)
                    in_table = True
                else:
                    result.warnings.append(f"Page {page_no}: could not read the size header '{text}'.")
                continue
            if not in_table or header is None:
                continue

            # ---- Sub total / TOTAL (used for reconciliation only) ---------
            if first.lower() in ("sub", "subtotal") or first.upper() == "TOTAL":
                nums = _read_totals(line, fmt)
                if first.upper() == "TOTAL":
                    if nums:                    # add up when the PDF holds several POs
                        total_pcs += nums[0]
                        total_amt += nums[1]
                        totals_seen += 1
                    block_pcs, block_amt = 0, 0.0
                    in_table = False            # nothing after TOTAL is table data
                elif nums:
                    if block_pcs != nums[0] or abs(block_amt - nums[1]) > 1.0:
                        result.warnings.append(
                            f"Page {page_no}: subtotal mismatch - parsed {block_pcs:,} pcs / "
                            f"{block_amt:,.2f} vs printed {nums[0]:,} pcs / {nums[1]:,.2f}.")
                    block_pcs, block_amt = 0, 0.0
                continue
            if first.startswith("Remarks"):
                break

            # ---- item row --------------------------------------------------
            if RE_ORDER.match(first) and len(line) > 1 and RE_STYLE_NO.match(line[1]["text"]):
                row = _parse_item_line(line, fmt, is_bf, header, etd, result, page_no)
                if row:
                    row["Sty"], row["Fabrication"] = style, fabrication
                    row["File"] = result.file_label
                    row["_dispatch"], row["_lot"] = dispatch_no, lot
                    result.rows.append(row)
                    block_pcs += row["Pc"]
                    block_amt += row["Pc"] * row["Price"]
                continue

            # ---- style heading --------------------------------------------
            if is_bf:
                # "Harper Polo, Cotton Jersey, 340 g/m2" -> style / fabrication
                name, _, fab = text.partition(",")
                style, fabrication = name.strip(), fab.strip()
            else:
                m = RE_LEGACY_STYLE_HEADER.match(text)
                if m and not any(fmt.re_int.match(w["text"]) for w in line):
                    style = f"{m.group('name')}{STYLE_JOINER}- {m.group('code')}"
                    fabrication = ""

    if totals_seen:
        result.printed_total_pcs = total_pcs
        result.printed_total_amount = round(total_amt, 2)

    if is_bf:
        labels = []
        for r in result.rows:
            r["File"] = _bf_label(r["_dispatch"], filename, r["_lot"])
            labels.append(r["File"])
        if labels:
            result.file_label = ", ".join(dict.fromkeys(labels))   # unique, in order
        else:
            result.file_label = _bf_label(dispatch_no, filename, lot)
    for r in result.rows:
        r.pop("_dispatch", None)
        r.pop("_lot", None)

    _reconcile(result)
    return result


def _read_totals(line: list[dict], fmt: NumFmt) -> Optional[tuple[int, float]]:
    """Pull (pieces, amount) out of a 'Sub total' / 'TOTAL' line (either layout)."""
    toks = [w["text"] for w in line]
    pcs = next((fmt.to_int(t) for t in toks if fmt.re_int.match(t)), None)
    amt = next((fmt.to_float(t) for t in toks if fmt.re_dec.match(t)), None)
    return (pcs, amt) if pcs is not None and amt is not None else None


def _parse_item_line(line, fmt: NumFmt, is_bf: bool, header, etd_page,
                     result: ParseResult, page_no: int) -> Optional[dict]:
    """Turn one visual line of the table into a row dict."""
    order_no, style_no, rest = line[0]["text"], line[1]["text"], line[2:]

    # Size zone = from the left edge of the first printed size column to the
    # right edge of the last one (XS..XXL, or e.g. XS..L for women's POs).
    centers, pitch = header
    present = list(centers)                        # already in SIZES order
    color_zone_end = centers[present[0]] - pitch / 2
    size_zone_end = centers[present[-1]] + pitch / 2

    # Colour = everything left of the first size column (digits in a colour name are safe).
    color = " ".join(w["text"] for w in rest if _center(w) < color_zone_end).strip()

    # Sizes: numbers inside the size zone -> nearest printed header column.
    # Sizes not printed on this PO (e.g. XL/XXL) stay 0.
    sizes = {s: 0 for s in SIZES}
    collision = False
    for w in rest:
        if not (color_zone_end <= _center(w) < size_zone_end):
            continue
        if fmt.re_int.match(w["text"]):
            nearest = min(present, key=lambda s: abs(centers[s] - _center(w)))
            collision |= bool(sizes[nearest])
            sizes[nearest] = fmt.to_int(w["text"])
        elif any(ch.isdigit() for ch in w["text"]):
            # Never drop a quantity silently.
            result.warnings.append(
                f"{order_no}: could not read size value '{w['text']}' (page {page_no}).")
    if collision:
        result.warnings.append(f"{order_no}: two numbers mapped to the same size column (page {page_no}).")

    # Tail columns right of XXL.
    tail = [w["text"] for w in rest if _center(w) >= size_zone_end]
    if is_bf:
        # ["1.000", "PCS", "16,93", "USD"]  or  ["1", "piece(s)", "15,88", "USD"]
        # Keep only the numbers, whatever the unit / currency words are.
        nums = [t for t in tail if fmt.re_int.match(t) or fmt.re_dec.match(t)]
        if len(nums) < 2 or not fmt.re_int.match(nums[0]) or not fmt.re_dec.match(nums[1]):
            result.warnings.append(f"{order_no}: could not read Quantity/Unit Price (page {page_no}): {tail}")
            return None
        total, price, etd = fmt.to_int(nums[0]), fmt.to_float(nums[1]), etd_page
        if etd is None:
            result.warnings.append(f"{order_no}: no 'Requested ETD' found on page {page_no}.")
    else:
        # ["377", "5.39", "15", "Oct", "26", "SEA"]
        if len(tail) < 2 or not fmt.re_int.match(tail[0]) or not fmt.re_dec.match(tail[1]):
            result.warnings.append(f"{order_no}: could not read Total/Price columns (page {page_no}): {tail}")
            return None
        total, price = fmt.to_int(tail[0]), fmt.to_float(tail[1])
        etd = _parse_legacy_etd(" ".join(tail[2:5]))
        if etd is None:
            result.warnings.append(f"{order_no}: ETD not recognised in {tail[2:5]}.")

    if sum(sizes.values()) != total:
        result.warnings.append(
            f"{order_no}: size breakdown sums to {sum(sizes.values())} but quantity is {total}.")

    return {"PO": order_no, "Color Code": style_no, "Color": color, **sizes,
            "Pc": total, "Price": price, "ETD": etd}


def _parse_legacy_etd(text: str) -> Optional[datetime]:
    m = RE_LEGACY_ETD.search(text)
    if not m:
        return None
    day, mon, year = m.groups()
    try:
        return datetime.strptime(f"{day} {mon.title()} {year}", "%d %b %y" if len(year) == 2 else "%d %b %Y")
    except ValueError:
        return None


def _reconcile(result: ParseResult) -> None:
    """Compare parsed rows with the TOTAL line printed on the PO."""
    if result.printed_total_pcs is None:
        result.warnings.append("Could not find the TOTAL line to reconcile against.")
        return
    pcs = sum(r["Pc"] for r in result.rows)
    amount = round(sum(r["Pc"] * r["Price"] for r in result.rows), 2)
    if pcs != result.printed_total_pcs:
        result.warnings.append(
            f"Piece count mismatch: parsed {pcs:,} vs printed TOTAL {result.printed_total_pcs:,}.")
    if abs(amount - (result.printed_total_amount or 0)) > 1.0:
        result.warnings.append(
            f"Amount mismatch: parsed {amount:,.2f} vs printed TOTAL {result.printed_total_amount:,.2f}.")


# --------------------------------------------------------------------------- #
# DataFrame + Excel export
# --------------------------------------------------------------------------- #
def build_dataframe(results: list[ParseResult], blank_sizes_as_zero: bool = True,
                    include_fabrication: bool = True, strip_dashes: bool = False) -> pd.DataFrame:
    """
    Combine results into a DataFrame mirroring the template columns.

    blank_sizes_as_zero : False leaves blank PDF size cells empty.
    include_fabrication : False drops the 'Fabrication' column (original 14-col layout).
    strip_dashes        : remove the '---' placeholder the BF layout prints after colours.
    """
    cols = COLUMNS_FULL if include_fabrication else COLUMNS_NO_FABRICATION
    rows = [{c: r.get(c) for c in cols} for res in results for r in res.rows]
    df = pd.DataFrame(rows, columns=cols)
    df = df.replace({"Fabrication": {"": None}})
    # ETD as a plain date (no "00:00:00" time part) in the app preview and in Excel.
    df["ETD"] = [d.date() if isinstance(d, datetime) else None for d in df["ETD"]]
    if strip_dashes:
        df["Color"] = df["Color"].str.replace(r"\s*---\s*$", "", regex=True).str.strip()
    if not blank_sizes_as_zero:
        for s in SIZES:
            df[s] = df[s].astype("object").where(df[s] != 0, None)
    return df


# Styling copied from the template: (font name, size, bold) per header name.
_HEADER_FONT = {"File": ("Aptos Narrow", 11, False),
                "Sty": ("Arial", 10, True), "Fabrication": ("Arial", 10, True),
                "PO": ("Arial", 10, False),
                "Color Code": ("Arial", 10, True), "Color": ("Arial", 10, True)}
_WIDTHS = {"File": 20.1, "Sty": 38.6, "Fabrication": 28.0, "PO": 12.6, "Color Code": 17.6,
           "Color": 34.6, "XS": 5.9, "S": 5.4, "XL": 6.5, "XXL": 6.9, "Pc": 8.0,
           "Price": 7.4, "ETD": 13.0}
_LOOKUP_WIDTHS = {"Color Code": 17.7, "Color": 35.0, "Pc": 8.0, "ETD": 10.6}


def to_excel_bytes(df: pd.DataFrame, include_lookup_headers: bool = True,
                   pc_as_formula: bool = True) -> bytes:
    """
    Write the DataFrame to an .xlsx reproducing the template: header row, Arial 10
    left-aligned data, bold style column, 'd-mmm-yy' ETD (real dates), '#,##0' piece
    counts, autofilter and column widths.

    pc_as_formula : write Pc as =SUM(XS:XXL) like the template (Excel calculates
                    it on open); False writes the PDF's quantity as a plain number.
    """
    cols = list(df.columns)
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    left = Alignment(horizontal="left")

    # Header row: data block, then the (empty) lookup block.
    headers = cols + (LOOKUP_HEADERS if include_lookup_headers else [])
    for i, h in enumerate(headers, start=1):
        in_lookup = i > len(cols)
        name, size, bold = (("Arial", 10, True) if in_lookup and h in ("Color Code", "Color")
                            else ("Arial", 9, False) if in_lookup
                            else _HEADER_FONT.get(h, ("Arial", 9, False)))
        c = ws.cell(row=1, column=i, value=h)
        c.font = Font(name=name, size=size, bold=bold)
        c.alignment = left

    xs_col = get_column_letter(cols.index("XS") + 1)
    xxl_col = get_column_letter(cols.index("XXL") + 1)

    for r_idx, rec in enumerate(df.itertuples(index=False), start=2):
        for c_idx, value in enumerate(rec, start=1):
            header = cols[c_idx - 1]
            if isinstance(value, pd.Timestamp):
                value = value.to_pydatetime()
            elif not isinstance(value, str) and pd.isna(value):
                value = None                              # NaN/None -> truly empty cell
            if header == "Pc" and pc_as_formula:
                value = f"=SUM({xs_col}{r_idx}:{xxl_col}{r_idx})"
            c = ws.cell(row=r_idx, column=c_idx, value=value)
            c.font = Font(name="Arial", size=10, bold=(header == "Sty"))
            c.alignment = left
            if header == "ETD":
                c.number_format = "d-mmm-yy"
            elif header == "Pc":
                c.number_format = "#,##0"

    for i, h in enumerate(cols, start=1):
        if h in _WIDTHS:
            ws.column_dimensions[get_column_letter(i)].width = _WIDTHS[h]
    if include_lookup_headers:
        for j, h in enumerate(LOOKUP_HEADERS, start=len(cols) + 1):
            if h in _LOOKUP_WIDTHS:
                ws.column_dimensions[get_column_letter(j)].width = _LOOKUP_WIDTHS[h]
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(ws.max_row, 2)}"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
