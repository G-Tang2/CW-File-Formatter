"""CW File Formatter

The home page offers five tasks:

Generate PLU file
  Reads an .xlsx or .csv file, or cells pasted from Excel, and writes a
  two-column CSV (PLU, QTY) with no header row. The PLU column can be chosen in
  the window; every other column is ignored and every QTY is the QTY entered in
  the window (default 1). Rows without a PLU are left out. Values can be changed and
  rows deleted in the preview; the input file itself is never changed.

  - No header row: the first column is assumed to be the PLU.
  - Header row (assumed if a cell says 'PLU'): the column headed 'PLU' is assumed,
    and rows up to the header row are left out.

Process B&W Flight
  Reads a B&W flight workbook (.xlsx or .csv) and lists its sections, e.g.
  "HEALTHY BREAK 24A BANANA BOAT", so the user can pick which to process (all
  are selected to begin with).
  A section starts at the text rows above its items: the last one that isn't
  a note ('*WA stores need to ...') is the section title, notes are kept, and a
  short heading before it ('GONDOLA ENDS') is the category for it and the
  sections after it; a
  row of column headings, in any order and starting in any column (e.g.
  'MYCHEM ID | PLU | ...' or 'PAGE NO | PLU | ...'), gives the column headers
  (a section without its own header row reuses the previous one); rows with a
  number in the PLU (or MYCHEM ID) column are the section's items.

  The next page takes a stock report (.xlsx/.csv file or pasted cells) with PLU
  and SOH columns plus a planogram column the user picks. Items are matched on
  PLU and written to a two-column CSV (PLU, QTY), no header row, when
      QTY = MIN QTY 770MM + Planogram - SOH - On Order  is at least the threshold
  (On Order only if the stock report has that column; blank counts as 0).
  A review page lists the items, where they can be left out and their quantities
  changed. Each selected section gets its own CSV, named after the section.

Remove PLUs
  Takes two .xlsx/.csv files, each with a PLU column (with or without a header
  row; the column can be chosen as on the PLU page), and writes the rows of the
  first file whose PLU is not in the second file, all columns kept (and the
  header row, if any). PLUs match ignoring leading zeros. The output is a CSV
  (default) or an .xlsx file, saved next to the first file as <name>_removed.csv.

Catalogue tickets
  Takes a catalogue file (header row with PLU and ACTION, optionally DESCRIPTION)
  and an exported stock file (header row with PLU, SOH and Active Plano Facings HZ,
  anywhere in the file; line breaks in headings are ignored). Items are matched on
  PLU, and those whose SOH is not '?' are written to two CSVs next to the catalogue
  file:
    <name>_tickets.csv  PLU, Active Plano Facings HZ  (action is a price update or
                        additional line)
    <name>_remove.csv   PLU, Description, SOH          (action is a removal)
  A header row in both files is optional. Items not in the exported file, or with
  another action, are left out; the page lists every item and where it goes.

Order from export
  Takes an exported order (.xlsx/.csv) with a header row holding PLU, SOH, On Order,
  Multiple Lock, Active Plano Facings HZ and EXP (anywhere in the file; line breaks in
  headings are ignored) and lists every row with a PLU under all the file's columns,
  sized to fit the window. Days On Hand is worked out as
      (Order Quantity + SOH + On Order) / (EXP / 28), rounded up to a whole number;
  rows where it can't be (SOH is '?' or EXP is 0) are left out, and so are rows
  already on order (On Order isn't 0; blank counts as 0). On loading, each Order
  Quantity is set to the whole number above 0 that brings Days On Hand closest to 28,
  in whole Multiple Locks (the file's own quantities are replaced). Only Order Quantity
  can be changed (Days On Hand follows as you type); the list can be sorted by any
  column, searched, filtered by Supplier (if the file has that column), and rows
  removed with Del. Deleted rows can be shown, greyed out, with the rows loading left
  out (already on order, or no Days On Hand; resting the mouse on one says which):
  changing one's quantity, or Restore on the right-click menu, puts it in the order.
  A quantity that isn't the exported file's shows the file's beside it ("file 6").
  Closing the window with changes not saved asks to save them first. Unit Cost is
  shown in $ to 2 decimal places, with an alert icon above $30. A Multiple Lock of 1 shows as '-'.
  Active Plano Facings HZ 1 to 10 each have their own shade of blue, palest at 1. The
  Days On Hand formula and its colours show when the mouse rests on its heading. A
  typed quantity must be a whole number and is rounded up to a multiple of the
  Multiple Lock: 1 with a lock of 3 becomes 3; the − and + buttons in each Order
  Quantity cell (or the - and + keys) step it by one lock, never down to 0. Order
  Quantity and Days On Hand columns are added if the file has none. The items that
  pass the search and supplier filter, aren't deleted and have an order quantity
  above 0 are written to a two-column CSV (PLU, QTY), no header row, saved next to
  the export as <name>_ORDER.csv. An export from My Retail Manager names its order above
  the headings ('Order: 5079 A5 Draft'); the order's name is then used in place of the
  file's on the page and in the order file's name (5079 A5 Draft_ORDER.csv). If a needed
  column is missing, the message names it and says how to add it in My Retail Manager.
  Real Cost, which My Retail Manager's Import Order can also take, is left out.
  With a Supplier column, one supplier is shown at a time, since My Retail Manager
  sends each order to one supplier: SI (Sigma) to begin with, then WH (Warehouse), then
  Direct (every other supplier together), and under it each direct supplier on its own.
  Saving Direct writes a file for each of its suppliers: <name>_LO_ORDER.csv,
  <name>_PL_ORDER.csv ... A supplier code ending in dots counts as the same supplier
  without them ('VH..' is VH), for now. Closing with changes not saved to a supplier not shown asks
  whether to close anyway.
  More than one exported file can be open: Browse… picks one or more, Add… (or
  dropping files on the window) opens more beside those open, keeping the changes.
  All their rows are listed together, under every column any of them has, with a
  File column naming each row's file. Under the filters, a button for each file
  (with its row count) shows only that file's rows in one click (clicked again, all
  files'); the tick box at its left end (or Ctrl+click) adds or takes away that file, and
  All files shows them all.
  The order file is named
  after the files it orders from, beside the first: <name 1>+<name 2>_ORDER.csv. A PLU in more than one row (e.g. in two of the files)
  is written once, with the quantities added up.

Usage:
  - Double-click the exe and pick a task on the home page (files can be dropped
    onto the window if tkinterdnd2 is installed), or
  - Drag a file onto the exe (its assumed PLU column becomes a PLU file with a QTY
    of 1; output is written next to the input as <name>_PLU.csv).
"""

import copy
import csv
import datetime
import functools
import json
import math
import os
import re
import sys
import time
from dataclasses import dataclass, field

TARGET_HEADER = "PLU"
APP_NAME = "CW File Formatter"
APP_VERSION = "2026.12.13"
ICON_FILE = "icon.ico"


# ---------------------------------------------------------------- settings
# Choices remembered between runs (folders, planogram column, category rules ...), kept
# in the user's profile so they survive new versions of the exe.
def _settings_path():
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(base, APP_NAME, "settings.json")


_settings = None


def _load_settings():
    global _settings
    if _settings is None:
        try:
            with open(_settings_path(), encoding="utf-8") as f:
                _settings = json.load(f)
            if not isinstance(_settings, dict):
                _settings = {}
        except (OSError, ValueError):
            _settings = {}
    return _settings


def get_setting(key, default=None):
    return copy.deepcopy(_load_settings().get(key, default))


def set_setting(key, value):
    """Remember a value. Saving is best effort: a read-only profile just forgets it."""
    settings = _load_settings()
    if settings.get(key) == value:
        return
    settings[key] = copy.deepcopy(value)
    try:
        path = _settings_path()
        os.makedirs(os.path.dirname(path), exist_ok=True)
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(settings, f, indent=2)
        os.replace(tmp, path)
    except OSError:
        pass


def remembered_dir(key):
    """A folder remembered under key, if it still exists (for file dialogs)."""
    path = get_setting(key)
    return path if isinstance(path, str) and os.path.isdir(path) else None


class ExtractError(Exception):
    pass


class MissingColumnsError(ExtractError):
    """A header row was found, but without some of the columns needed (missing)."""

    def __init__(self, message, missing):
        super().__init__(message)
        self.missing = missing


def _cell_to_str(value):
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value).upper()
    if isinstance(value, float) and value.is_integer():
        # Excel stores numeric PLUs as floats; avoid "12345.0"
        return str(int(value))
    if isinstance(value, (datetime.datetime, datetime.date)):
        return value.isoformat()
    return str(value)


def _read_csv(path):
    raw = open(path, "rb").read()
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    lines = text.splitlines(keepends=True)
    sample = "".join(lines[:50])
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel
    return [list(row) for row in csv.reader(lines, dialect)]


def _bind_merged_values_only(reader):
    """Stand-in for openpyxl's WorksheetReader.bind_merged_cells that empties the cells
    covered by a merge, as openpyxl does, but skips redrawing their borders. That redraw
    is most of the load time of a sheet with many merged cells, and only values are used."""
    from openpyxl.cell.cell import MergedCell
    from openpyxl.utils import range_boundaries

    if not reader.parser.merged_cells:
        return
    cells = reader.ws._cells
    for merged in reader.parser.merged_cells.mergeCell:
        min_col, min_row, max_col, max_row = range_boundaries(merged.ref)
        for row in range(min_row, max_row + 1):
            for col in range(min_col, max_col + 1):
                if (row, col) != (min_row, min_col):
                    cells[row, col] = MergedCell(reader.ws, row, col)


def _load_values_workbook(path):
    import openpyxl

    try:
        from openpyxl.worksheet._reader import WorksheetReader

        original = WorksheetReader.bind_merged_cells
    except (ImportError, AttributeError):  # openpyxl changed: load the slow way
        return openpyxl.load_workbook(path, data_only=True)
    WorksheetReader.bind_merged_cells = _bind_merged_values_only
    try:
        return openpyxl.load_workbook(path, data_only=True)
    finally:
        WorksheetReader.bind_merged_cells = original


def _read_xlsx(path):
    # Not read_only: read-only mode doesn't expose which rows are hidden.
    wb = _load_values_workbook(path)
    try:
        ws = wb.active
        rows = []
        for i, row in enumerate(ws.iter_rows(values_only=True), start=ws.min_row):
            # Skip rows hidden by an active filter (or manually hidden/collapsed)
            dim = ws.row_dimensions.get(i)
            if dim is not None and dim.hidden:
                continue
            rows.append([_cell_to_str(v) for v in row])
        return rows
    finally:
        wb.close()


def read_rows(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        return _read_csv(path)
    if ext in (".xlsx", ".xlsm"):
        return _read_xlsx(path)
    if ext == ".xls":
        raise ExtractError("Old .xls files aren't supported.\nOpen it in Excel and save it as .xlsx.")
    raise ExtractError(f"Unsupported file type '{ext}'. Please use .xlsx or .csv.")


def _cell(row, i):
    return str(row[i]).strip() if i < len(row) else ""


def parse_pasted(text):
    """Cells copied from Excel arrive as tab-separated lines (filtered-out rows excluded)."""
    import io

    return [list(row) for row in csv.reader(io.StringIO(text), delimiter="\t")]


def has_plu_header(rows):
    """Whether any cell is a 'PLU' heading."""
    return any(str(c).strip().lower() == TARGET_HEADER.lower() for r in rows for c in r)


def plu_table(rows, has_header=False):
    """Split rows into ([(column index, label)], body, index of the assumed PLU column).

    body is [(index into rows, row)]. Rows and columns with nothing in them are left out. With a header row (the first row
    holding a 'PLU' cell, else the first row) the assumed PLU column is the one headed
    'PLU', or None if there isn't one. Without, it is the first column.
    """
    # Drop rows that are entirely empty (e.g. formatted-but-blank Excel rows)
    body = [(i, r) for i, r in enumerate(rows) if any(str(c).strip() for c in r)]
    header, default = [], None
    if has_header and body:
        # The header may not be in the first row (e.g. title/notes rows above it)
        start = 0
        for n, (_, row) in enumerate(body):
            names = [str(c).strip().lower() for c in row]
            if TARGET_HEADER.lower() in names:
                start, default = n, names.index(TARGET_HEADER.lower())
                break
        header, body = body[start][1], body[start + 1:]

    columns, used = [], set()
    for i in range(max((len(r) for r in [header, *(r for _, r in body)]), default=0)):
        label = re.sub(r"\s+", " ", _cell(header, i))
        if not label and not any(_cell(r, i) for _, r in body):
            continue
        if not label:
            label = f"Column {i + 1}"
        elif label in used:
            label = f"{label} (column {i + 1})"
        used.add(label)
        columns.append((i, label))
    if not has_header and columns:
        default = columns[0][0]
    return columns, body, default


def extract(path, out_path, qty="1"):
    """Convert an .xlsx/.csv file using the assumed PLU column. See extract_rows."""
    rows = read_rows(path)
    return extract_rows(rows, out_path, has_plu_header(rows), qty, source="file")


def extract_rows(rows, out_path, has_header=False, qty="1", plu_col=None, source="input"):
    """Write (PLU, QTY) rows to out_path, with the same QTY on every row.

    plu_col is a column index; None uses the assumed PLU column (see plu_table).
    Returns (rows written, rows left out because they have no PLU).
    """
    columns, body, default = plu_table(rows, has_header)
    if not columns:
        raise ExtractError(f"The {source} is empty.")
    if plu_col is None:
        plu_col = default
    if plu_col is None:
        raise ExtractError(f"No '{TARGET_HEADER}' column header found anywhere in the {source}.")
    plus = [plu for plu in (_cell(r, plu_col) for _, r in body) if plu]
    if not plus:
        raise ExtractError(f"The PLU column has nothing in it in the {source}.")
    with open(out_path, "w", newline="", encoding="utf-8") as f:
        csv.writer(f).writerows((plu, qty) for plu in plus)
    return len(plus), len(body) - len(plus)


def default_output_path(path):
    base, _ = os.path.splitext(path)
    return base + "_PLU.csv"


# ---------------------------------------------------------------- remove PLUs
def remove_plu_rows(rows, plu_col, has_header, remove_rows, remove_col, remove_has_header):
    """Rows of a file without those whose PLU is in another file.

    rows/remove_rows are all the rows of each file, plu_col/remove_col the index of
    its PLU column. PLUs match ignoring leading zeros ('0654051' = '654051').
    The header row (if any) is kept; rows above it and empty rows are left out.
    Returns (rows to write, rows kept, rows removed).
    """
    columns, body, _ = plu_table(rows, has_header)
    if not columns:
        raise ExtractError("The first file is empty.")
    r_columns, r_body, _ = plu_table(remove_rows, remove_has_header)
    if not r_columns:
        raise ExtractError("The second file is empty.")
    remove = {_plu_key(p) for p in (_cell(r, remove_col) for _, r in r_body) if p}
    if not remove:
        raise ExtractError("The PLU column of the second file has nothing in it.")
    kept = [r for _, r in body if not (_cell(r, plu_col) and _plu_key(_cell(r, plu_col)) in remove)]
    out = kept
    if has_header:  # the same header row plu_table picks
        filled = [r for r in rows if any(str(c).strip() for c in r)]
        header = next(
            (r for r in filled if TARGET_HEADER.lower() in [str(c).strip().lower() for c in r]),
            filled[0],
        )
        out = [header, *kept]
    return out, len(kept), len(body) - len(kept)


def _xlsx_value(text):
    """A cell value for Excel: whole numbers as numbers unless that would lose leading zeros."""
    text = str(text)
    if re.fullmatch(r"-?(0|[1-9]\d{0,14})", text.strip()):
        return int(text)
    return text


def write_rows(rows, out_path):
    """Write rows to a .csv or .xlsx file (by its extension), without trailing empty columns."""
    width = max((i + 1 for r in rows for i, c in enumerate(r) if str(c).strip()), default=0)
    rows = [list(r[:width]) + [""] * (width - len(r[:width])) for r in rows]
    if os.path.splitext(out_path)[1].lower() == ".xlsx":
        import openpyxl

        wb = openpyxl.Workbook()
        ws = wb.active
        for r in rows:
            ws.append([_xlsx_value(c) if str(c) != "" else None for c in r])
        wb.save(out_path)
    else:
        with open(out_path, "w", newline="", encoding="utf-8") as f:
            csv.writer(f).writerows(rows)


def default_removed_path(path, ext=".csv"):
    base, _ = os.path.splitext(path)
    return base + "_removed" + ext


# ---------------------------------------------------------------- catalogue tickets
ACTION_HEADER = "ACTION"
DESCRIPTION_HEADER = "DESCRIPTION"
FACINGS_HEADER = "Active Plano Facings HZ"
UNKNOWN_SOH = "?"  # SOH shown for items the store doesn't stock
# What happens to an item of the catalogue file
TICKET, REMOVE, NOT_RANGED, NOT_EXPORTED, OTHER_ACTION = (
    "ticket", "remove", "SOH is ?", "not in the exported file", "other action",
)


def _header_key(text):
    """'Active\\nPlano\\nFacings\\nHZ' -> 'ACTIVEPLANOFACINGSHZ': headings compared loosely."""
    return re.sub(r"[^A-Z0-9]", "", _norm_header(text))


def find_header_row(rows, wanted, optional=(), source="file"):
    """The first row holding every heading in wanted: (row index, {heading: column index}).

    Headings match ignoring case, spaces, line breaks and punctuation. Headings in
    optional are added when the header row has them.
    """
    keys = {name: _header_key(name) for name in (*wanted, *optional)}
    best = []  # the wanted headings the closest row has, if it has two or more
    for ri, row in enumerate(rows):
        cells = [_header_key(c) for c in row]
        if all(keys[name] in cells for name in wanted):
            return ri, {name: cells.index(key) for name, key in keys.items() if key in cells}
        has = [name for name in wanted if keys[name] in cells]
        if len(has) >= 2 and len(has) > len(best):
            best = has
    if best:  # a header row, but some columns aren't in it
        missing = [name for name in wanted if name not in best]
        names = " or ".join(f"'{n}'" for n in missing)
        raise MissingColumnsError(
            f"The header row in the {source} has no {names} "
            f"column{'s' if len(missing) > 1 else ''}.", missing
        )
    names = ", ".join(f"'{n}'" for n in wanted)
    raise ExtractError(f"No header row with the columns {names} was found in the {source}.")


def ticket_action(text):
    """TICKET for a price update or additional line, REMOVE for a removal, else OTHER_ACTION."""
    text = _one_line(text).upper()
    if "PRICE UPDATE" in text or "ADDITIONAL LINE" in text:
        return TICKET
    if "REMOVE" in text:
        return REMOVE
    return OTHER_ACTION


@dataclass
class TicketItem:
    plu: str
    description: str
    action: str  # as written in the catalogue file
    soh: str = ""
    facings: str = ""
    result: str = OTHER_ACTION  # TICKET, REMOVE or why it is left out


def catalogue_tickets(input_rows, exported_rows):
    """Match the catalogue file (PLU, ACTION) with the exported file (PLU, SOH, facings).

    Items whose SOH is not '?' go to the ticket list when their action is a price
    update or additional line, and to the remove list when it is a removal. PLUs
    match ignoring leading zeros; a PLU listed twice in the catalogue file is used once.
    The description comes from the catalogue file, else the exported file.
    Returns [TicketItem], one per catalogue row with a PLU.
    """
    ri, cols = find_header_row(
        input_rows, (TARGET_HEADER, ACTION_HEADER), (DESCRIPTION_HEADER,), "catalogue file"
    )
    ei, ecols = find_header_row(
        exported_rows, (TARGET_HEADER, SOH_HEADER, FACINGS_HEADER), (DESCRIPTION_HEADER,),
        "exported file",
    )
    exported = {}
    for row in exported_rows[ei + 1:]:
        key = _plu_key(_cell(row, ecols[TARGET_HEADER]))
        if key and key != TARGET_HEADER:
            exported.setdefault(key, row)

    items, seen = [], set()
    for row in input_rows[ri + 1:]:
        plu = _cell(row, cols[TARGET_HEADER])
        key = _plu_key(plu)
        if not key or key == TARGET_HEADER or key in seen:
            continue
        seen.add(key)
        item = TicketItem(
            key if _is_number(plu) else plu,
            _one_line(_cell(row, cols[DESCRIPTION_HEADER])) if DESCRIPTION_HEADER in cols else "",
            _one_line(_cell(row, cols[ACTION_HEADER])),
        )
        found = exported.get(key)
        if found is not None:
            item.soh = _cell(found, ecols[SOH_HEADER])
            item.facings = _cell(found, ecols[FACINGS_HEADER])
            if not item.description and DESCRIPTION_HEADER in ecols:
                item.description = _one_line(_cell(found, ecols[DESCRIPTION_HEADER]))
        action = ticket_action(item.action)
        if action == OTHER_ACTION:
            item.result = OTHER_ACTION
        elif found is None:
            item.result = NOT_EXPORTED
        elif item.soh == UNKNOWN_SOH:
            item.result = NOT_RANGED
        else:
            item.result = action
        items.append(item)
    if not items:
        raise ExtractError(f"No items were found under the '{TARGET_HEADER}' header in the catalogue file.")
    return items


def ticket_rows(items, header=True):
    """Rows of the ticket file: PLU, Active Plano Facings HZ."""
    rows = [(i.plu, i.facings) for i in items if i.result == TICKET]
    return [(TARGET_HEADER, FACINGS_HEADER), *rows] if header else rows


def remove_rows(items, header=True):
    """Rows of the remove file: PLU, Description, SOH."""
    rows = [(i.plu, i.description, i.soh) for i in items if i.result == REMOVE]
    return [(TARGET_HEADER, "Description", SOH_HEADER), *rows] if header else rows


def default_ticket_paths(path):
    base, _ = os.path.splitext(path)
    return base + "_tickets.csv", base + "_remove.csv"


# ---------------------------------------------------------------- B&W flight
BW_ID_HEADER = "MYCHEM ID"
# Used when items appear before any 'MYCHEM ID' header row in the file.
BW_DEFAULT_HEADERS = [
    "MYCHEM ID", "PLU", "DESCRIPTION", "SUPPLIER", "RE-ORDER",
    "STORE TO PLACE ORDER", "MIN QTY 600MM", "MIN QTY 770MM",
]


@dataclass
class BWSection:
    title: str
    items: list = field(default_factory=list)  # one {header: value} dict per item row
    notes: list = field(default_factory=list)  # note rows above the items, e.g. '*WA stores ...'
    category: str = ""  # heading the section is under, e.g. 'GONDOLA ENDS'


# Other spellings of headers, by their normalised form. DESCRIPTION is what the
# review page shows as the item name.
BW_HEADER_ALIASES = {
    "MYCHEMID": BW_ID_HEADER, "MY CHEM ID": BW_ID_HEADER,
    "PRODUCT DESCRIPTION": "DESCRIPTION", "ITEM DESCRIPTION": "DESCRIPTION",
    "PRODUCT NAME": "DESCRIPTION", "ITEM NAME": "DESCRIPTION",
}
# Words that make a cell look like a column heading rather than a title or a value
BW_HEADER_WORDS = re.compile(
    r"\b(PLU|MY ?CHEM ?ID|SKU|APN|BARCODE|DESCRIPTION|PRODUCT|ITEM|NAME|BRAND|SUPPLIER|"
    r"SUPPLIED|VENDOR|RE-?ORDER|ORDERS?|QTY|QUANTITY|MIN|MAX|PAGE|NO|CODE|PRICE|RRP|"
    r"COST|SAVING|COMMENTS?|NOTES?|SOH|STOCK|PLANOGRAM|CATEGORY|SIZE)\b"
)


def _norm_header(text):
    """'PLU:' -> 'PLU', ' mychem id ' -> 'MYCHEM ID', 'Product Description' -> 'DESCRIPTION'."""
    name = re.sub(r"\s+", " ", str(text)).strip().rstrip(":").strip().upper()
    return BW_HEADER_ALIASES.get(name, name)


def _looks_like_header(name):
    """Whether a normalised cell reads like a column heading: short, no figures."""
    return (
        len(name) <= 40 and not re.search(r"\d{3,}|\$\s*\d", name)
        and BW_HEADER_WORDS.search(name) is not None
    )


def _bw_headers(cells, next_cells=None):
    """[(column index, header name)] if the row is a header row, else None.

    The headings can be in any order and start in any column. A row counts if
      - two or more of its cells read like headings (PLU, SUPPLIER, MIN QTY ...), or
      - it has a PLU or MYCHEM ID heading and another cell, or
      - it has three or more text cells and the next row (next_cells) has a
        number in one of those columns, so it reads like headings over items.
    """
    headers = [(i, _norm_header(c)) for i, c in enumerate(cells) if c]
    if len(headers) < 2 or any(_is_number(c) for _, c in headers):
        return None
    names = {name for _, name in headers}
    if names & {TARGET_HEADER, BW_ID_HEADER}:
        return headers
    if sum(_looks_like_header(name) for _, name in headers) >= 2:
        return headers
    if len(headers) >= 3 and next_cells and any(
        _is_number(_cell(next_cells, i)) for i, _ in headers
    ):
        return headers
    return None


def _bw_key_columns(headers):
    """Columns that hold a number on every item row: PLU and MYCHEM ID."""
    return [i for i, name in headers or () if name in (TARGET_HEADER, BW_ID_HEADER)]


def _is_number(text):
    return re.fullmatch(r"\d+(\.0+)?", text) is not None


# Text rows that are notes to the reader, not section titles
BW_NOTE_START = re.compile(r"^\s*(\*|N\.?B\b|NOTE\b|PLEASE\b|IMPORTANT\b)", re.IGNORECASE)
BW_NOTE_WORDS = re.compile(r"\b(NEEDS? TO|MUST|SHOULD|PLEASE)\b", re.IGNORECASE)


def _is_bw_note(text):
    """Whether a text row reads like a note ('*WA and SA stores need to order ...')
    rather than a section title ('#1 P&G: ORAL B & VOOST END')."""
    text = text.strip()
    return bool(
        BW_NOTE_START.search(text) or BW_NOTE_WORDS.search(text) or text.endswith((".", "!"))
    )


# Category headings in B&W flight files and which of their sections are ticked when a
# file is opened. The user can change these in the app (Category rules...); these are
# the defaults. tick: "all", "none" or "grades" (only the grades listed); except: section
# numbers never ticked ('#5 ...'). Other headings that read like categories are grouped
# under BW_OTHER_CATEGORIES and not ticked.
DEFAULT_BW_RULES = {
    "categories": [
        {"name": "GONDOLA ENDS", "tick": "all", "grades": "", "except": ""},
        {"name": "MESH ENDS", "tick": "all", "grades": "", "except": ""},
        {"name": "TILL MESH", "tick": "all", "grades": "", "except": "5"},
        {"name": "SCRIPTS MESH", "tick": "all", "grades": "", "except": ""},
        {"name": "FLOOR STANDS", "tick": "none", "grades": "", "except": ""},
        {"name": "MEZZANINE", "tick": "none", "grades": "", "except": ""},
        {"name": "FRAGRANCE PODIUM", "tick": "all", "grades": "", "except": ""},
        {"name": "WOITW", "tick": "grades", "grades": "D", "except": ""},
        {"name": "P&G SCRIPTS IN PODS 1-12", "tick": "none", "grades": "", "except": ""},
        {"name": "OPELLA SCRIPTS OUT PODS 1-12", "tick": "none", "grades": "", "except": ""},
    ],
    # Sections whose title starts with one of these are never ticked
    "skip_titles": ["SELECTED STORES"],
}
BW_OTHER_CATEGORIES = "Other categories"
BW_TICK_LABELS = {"all": "All sections", "none": "None", "grades": "Only these grades"}


def _clean_rules(rules):
    """Rules as saved, checked and filled in; the defaults if they can't be used."""
    try:
        cats = []
        for c in rules["categories"]:
            name = re.sub(r"\s+", " ", str(c.get("name", ""))).strip()
            if name:
                tick = c.get("tick") if c.get("tick") in BW_TICK_LABELS else "none"
                cats.append({
                    "name": name, "tick": tick,
                    "grades": str(c.get("grades", "")), "except": str(c.get("except", "")),
                })
        skip = [str(t).strip() for t in rules.get("skip_titles", []) if str(t).strip()]
        return {"categories": cats, "skip_titles": skip}
    except (KeyError, TypeError, AttributeError):
        return copy.deepcopy(DEFAULT_BW_RULES)


def bw_rules():
    """The category rules in use: the user's, or the defaults."""
    saved = get_setting("bw_rules")
    return _clean_rules(saved) if saved else copy.deepcopy(DEFAULT_BW_RULES)


def _category_key(text):
    """'Gondola  Ends:' -> 'GONDOLA ENDS', for comparing headings with the categories."""
    return re.sub(r"\s+", " ", re.sub(r"[:.\s]+$", "", str(text))).strip().upper()


def _category_rule(text, rules=None):
    """The rule for the category a heading names, or None."""
    key = _category_key(text)
    if not key:
        return None
    for rule in (rules or bw_rules())["categories"]:
        if _category_key(rule["name"]) == key:
            return rule
    return None


def _known_category(text, rules=None):
    """The category name (as in the rules) a heading is, or None."""
    rule = _category_rule(text, rules)
    return rule["name"] if rule else None


def bw_group(section, rules=None):
    """The category a section is listed under: one from the rules, or BW_OTHER_CATEGORIES."""
    return _known_category(section.category, rules) or BW_OTHER_CATEGORIES


def _section_number_grade(title):
    """('48', 'D') for '#48D CWH: WAGNER ...', (None, None) if it has no '#' number."""
    found = re.match(r"\s*#\s*(\d+)([A-Z])?(?![A-Z])", title, re.IGNORECASE)
    if not found:
        return None, None
    return found.group(1), (found.group(2) or "").upper() or None


def bw_default_selected(section, rules=None):
    """Whether a section is ticked when the file is opened (see DEFAULT_BW_RULES)."""
    rules = rules or bw_rules()
    title = section.title.strip().upper()
    if any(title.startswith(t.upper()) for t in rules["skip_titles"]):
        return False
    rule = _category_rule(section.category, rules)
    if rule is None or rule["tick"] == "none":
        return False
    number, grade = _section_number_grade(section.title)
    if number and int(number) in {int(n) for n in re.findall(r"\d+", rule["except"])}:
        return False
    if rule["tick"] == "grades":
        return grade is not None and grade in re.findall(r"[A-Z]", rule["grades"].upper())
    return True


_MONTHS = {
    m.upper(): m[:3] for m in (
        "January", "February", "March", "April", "May", "June", "July", "August",
        "September", "October", "November", "December",
    )
}


def split_section_title(title):
    """('#1 P&G: ORAL B END', '30 Nov – 13 Dec') for
    '#1 P&G: ORAL B END to be displayed 30TH NOVEMBER - 13TH DECEMBER'.
    The dates are '' if the title has no 'to be displayed' part."""
    found = re.search(r"\s*\bto be displayed\b\s*", title, re.IGNORECASE)
    if not found or not title[: found.start()].strip():
        return title.strip(), ""
    dates = title[found.end():].strip()
    dates = re.sub(r"(\d+)(ST|ND|RD|TH)\b", r"\1", dates, flags=re.IGNORECASE)
    dates = re.sub(
        r"[A-Za-z]+", lambda m: _MONTHS.get(m.group(0).upper(), m.group(0)), dates
    )
    dates = re.sub(r"\s*-\s*", " – ", dates)
    return title[: found.start()].strip(), re.sub(r"\s+", " ", dates).strip()


def _is_bw_category(text):
    """Whether a text row reads like a category heading ('GONDOLA ENDS', 'MESH ENDS'):
    a few words with no figures, unlike section titles ('#1 P&G: ORAL B END ...')."""
    return (
        not _is_bw_note(text) and not re.search(r"[\d#]", text)
        and len(text.split()) <= 5 and len(text) <= 40
    )


def _pick_bw_title(texts, rules=None):
    """(title, notes, category) from the text rows above a section's items, given as
    (text, above a header row).

    The title is the last row that isn't a note; if every row reads like a note, the
    last row is used. The category is the last category-like row before the title
    ('' if none). A heading from the category rules wins over other category-like rows and
    counts even above a header row ('WOITW'); other rows above a header row are
    banners ('COMPLIANCE ENDS DECEMBER CATALOGUE'), not categories.
    """
    plain = [t for t, _ in texts if not _is_bw_note(t)]
    title = (plain or [t for t, _ in texts])[-1]
    at = next(i for i in reversed(range(len(texts))) if texts[i][0] is title)
    notes = [t for t, _ in texts if t is not title and _is_bw_note(t)]
    if _known_category(title, rules):
        return title, notes, _known_category(title, rules)  # a category with no section title
    # Headings from the category rules count wherever they are; other category-like rows
    # only if they are not banners
    known = [_known_category(t, rules) for t, _ in texts[:at] if _known_category(t, rules)]
    if known:
        return title, notes, known[-1]
    others = [t for t, banner in texts[:at] if not banner and _is_bw_category(t)]
    return title, notes, others[-1] if others else ""


def parse_bw_sections(rows):
    """Split B&W flight rows into sections. Sections with no items are left out.

    Item rows are told apart from text rows by a number in the PLU or MYCHEM ID
    column, or, before any header row is known (or if it has neither), by a number in
    the first filled cell. The text rows just above a section's items give its title,
    notes and category (see _pick_bw_title); a category carries on to the sections
    after it until the next one.
    """
    sections = []
    current = None
    category = ""
    rules = bw_rules()
    headers = None  # [(column index, header name)] from the latest header row
    texts = []  # (text, above a header row) for the text rows since the last item
    rows = [[str(c).strip() for c in row] for row in rows]
    rows = [r for r in rows if any(r)]  # leave out blank (or colour-only) rows

    for n, cells in enumerate(rows):
        first = next(i for i, c in enumerate(cells) if c)
        lead = cells[first]
        keys = _bw_key_columns(headers)
        if keys:
            is_item = any(_is_number(_cell(cells, i)) for i in keys)
        else:
            is_item = _is_number(lead)

        if not is_item:
            row_headers = _bw_headers(cells, rows[n + 1] if n + 1 < len(rows) else None)
            if row_headers:
                headers = row_headers
                texts = [(t, True) for t, _ in texts]
            else:
                texts.append((re.sub(r"\s+", " ", lead).strip(), False))
            continue

        if texts:
            title, notes, new_category = _pick_bw_title(texts, rules)
            category = new_category or category
            current = BWSection(title, notes=notes, category=category)
            sections.append(current)
            texts = []
        if current is None:
            continue  # items before any section title: nothing to file them under
        cols = headers or list(enumerate(BW_DEFAULT_HEADERS, start=first))
        current.items.append({name: _cell(cells, i) for i, name in cols})

    return sections


def load_bw_sections(path):
    sections = parse_bw_sections(read_rows(path))
    if not sections:
        raise ExtractError(
            "No sections found in this file.\n\nExpected section title rows (e.g. "
            "'HEALTHY BREAK 24A BANANA BOAT') followed by rows starting with a MYCHEM ID "
            "or PLU."
        )
    return sections


def section_suppliers(section):
    """The different suppliers of the section's items, in the order they first appear."""
    names = {}
    for item in section.items:
        name = re.sub(r"\s+", " ", item.get("SUPPLIER", "")).strip()
        if name:
            names.setdefault(name.upper(), name)
    return list(names.values())


def section_supplier(section):
    """The section's suppliers as one line, e.g. 'DIRECT, SIGMA'."""
    return ", ".join(section_suppliers(section))


# ---------------------------------------------------------------- B&W order
SOH_HEADER = "SOH"
ON_ORDER_HEADER = "ON ORDER"  # optional stock report column
MIN_QTY_PREFIX = "MIN QTY 770"  # matches 'MIN QTY 770M' and 'MIN QTY 770MM'


def _plu_key(text):
    """PLU in the form used for matching: '0654051' and '654051.0' -> '654051'."""
    text = str(text).strip()
    if _is_number(text):
        return text.split(".")[0].lstrip("0") or "0"
    return text.upper()


def _to_number(text):
    """Number in a cell; blank counts as 0. None if it isn't a number."""
    text = str(text).strip().replace(",", "")
    if not text:
        return 0
    try:
        value = float(text)
    except ValueError:
        return None
    return value if math.isfinite(value) else None


def _format_qty(value):
    return str(int(value)) if value == int(value) else str(value)


@dataclass
class StockTable:
    plu_col: int
    soh_col: int
    columns: dict  # {label: column index}, the columns that could be the planogram
    rows: dict  # {PLU key: row}
    conflicts: set = field(default_factory=set)  # PLU keys on several rows that differ
    body: list = field(default_factory=list)  # [(index into the rows parsed, row)], every item row
    on_order_col: int = None  # the On Order column, if the report has one


def parse_stock_rows(rows, source="file"):
    """Find the header row (it holds both PLU and SOH) and index the rows below by PLU."""
    rows = [[str(c).strip() for c in r] for r in rows]
    if not any(any(r) for r in rows):
        raise ExtractError(f"The {source} is empty.")

    for ri, row in enumerate(rows):
        names = [_norm_header(c) for c in row]
        if TARGET_HEADER in names and SOH_HEADER in names:
            break
    else:
        raise ExtractError(
            f"No header row with both '{TARGET_HEADER}' and '{SOH_HEADER}' columns "
            f"was found in the {source}."
        )

    plu_col, soh_col = names.index(TARGET_HEADER), names.index(SOH_HEADER)
    # 'On Order', 'ON-ORDER', 'OnOrder' ...
    on_order = [i for i, n in enumerate(names) if re.sub(r"[\s\-_]", "", n) == "ONORDER"]
    on_order_col = on_order[0] if on_order else None
    columns = {}
    for ci, cell in enumerate(row):
        label = re.sub(r"\s+", " ", cell)
        if not label or ci in (plu_col, soh_col, on_order_col):
            continue
        if label in columns:
            label = f"{label} (column {ci + 1})"
        columns[label] = ci

    table = StockTable(plu_col, soh_col, columns, {}, on_order_col=on_order_col)
    for i, row in enumerate(rows[ri + 1:], start=ri + 1):
        key = _plu_key(_cell(row, plu_col))
        if not key or key == TARGET_HEADER:
            continue  # footer, or the header row repeated
        table.body.append((i, row))
        first = table.rows.setdefault(key, row)
        if first != row:
            table.conflicts.add(key)
    if not table.rows:
        raise ExtractError(f"No items were found under the '{TARGET_HEADER}' header in the {source}.")
    return table


# What calculate_order decided about an item
ORDER, NOT_NEEDED, FAILED = "order", "not needed", "failed"


@dataclass
class OrderItem:
    section: int  # index into the list of sections
    key: str  # PLU used for matching, "" if the flight file has none
    plu: str
    description: str
    min_qty: str = ""  # these three are display text
    planogram: str = ""
    soh: str = ""
    on_order: str = ""
    supplier: str = ""  # from the flight file
    status: str = FAILED
    calculated: float = None  # MIN QTY 770MM + planogram - SOH - on order
    qty: float = None  # starts as calculated; the user may change it
    include: bool = False  # goes into the order file
    notes: list = field(default_factory=list)

    @property
    def changed(self):
        return self.qty != self.calculated or self.include != (self.status == ORDER)


def calculate_order(section, table, planogram_col, threshold, index=0):
    """OrderItems for a section: QTY = MIN QTY 770MM + planogram - SOH - on order,
    ordered when QTY >= threshold. On order counts as 0 when the stock report has no
    On Order column or the cell is blank.

    A PLU listed more than once in the section is ordered once: its MIN QTYs are
    added together so that the planogram and SOH are only counted once.
    """
    items = []
    wanted = {}  # PLU key -> [OrderItem, total MIN QTY, times listed]
    for row in section.items:
        plu = row.get("PLU", "").strip()
        key = _plu_key(plu)
        item = OrderItem(
            index, key, key if _is_number(plu) else plu or "(blank)", row.get("DESCRIPTION", ""),
            supplier=re.sub(r"\s+", " ", row.get("SUPPLIER", "")).strip(),
        )
        min_header = next((h for h in row if h.startswith(MIN_QTY_PREFIX)), None)
        min_qty = _to_number(row[min_header]) if min_header else None
        if min_header:
            item.min_qty = row[min_header]
        if not key:
            item.notes.append("no PLU in the flight file")
        elif min_header is None:
            item.notes.append(f"section has no {MIN_QTY_PREFIX}MM column")
        elif min_qty is None:
            item.notes.append(f"{min_header} is not a number")
        elif key not in table.rows:
            item.notes.append("PLU not found in the stock report")
        elif key in wanted:
            wanted[key][1] += min_qty
            wanted[key][2] += 1
            continue
        else:
            wanted[key] = [item, min_qty, 1]
        items.append(item)

    for key, (item, min_qty, times) in wanted.items():
        row = table.rows[key]
        item.min_qty = _format_qty(min_qty)
        item.soh, item.planogram = _cell(row, table.soh_col), _cell(row, planogram_col)
        if table.on_order_col is not None:
            item.on_order = _cell(row, table.on_order_col)
        soh, planogram = _to_number(item.soh), _to_number(item.planogram)
        on_order = _to_number(item.on_order)  # blank is 0
        bad = [n for n, v in (("SOH", soh), ("planogram", planogram), ("On Order", on_order))
               if v is None]
        if bad:
            item.notes.append(f"{' and '.join(bad)} {'is' if len(bad) == 1 else 'are'} not a number")
            continue
        if times > 1:
            item.notes.append(f"listed {times} times in the section; MIN QTYs added together")
        if key in table.conflicts:
            item.notes.append("on several differing stock report rows; the first was used")
        # Rounding hides float noise such as 0.30000000000000004
        item.calculated = item.qty = round(min_qty + planogram - soh - on_order, 6)
        item.status = ORDER if item.qty >= threshold else NOT_NEEDED
        item.include = item.status == ORDER
    return items


def calculate_orders(sections, table, planogram_col, threshold):
    """OrderItems for all sections, each section calculated on its own."""
    items = []
    for i, section in enumerate(sections):
        items += calculate_order(section, table, planogram_col, threshold, i)
    # The same planogram, SOH and on order are used for every section a PLU is in:
    # point that out.
    found_in = {}  # PLU key -> its items in the different sections
    for item in items:
        if item.status != FAILED:
            found_in.setdefault(item.key, []).append(item)
    for same in found_in.values():
        for item in same:
            others = ", ".join(
                split_section_title(sections[o.section].title)[0] for o in same if o is not item
            )
            if others:
                item.notes.append(f"also in: {others}")
    return items


NO_SUPPLIER_NAME = "NO SUPPLIER"


def supplier_key(name):
    """'Sigma ' -> 'SIGMA'; blank -> NO_SUPPLIER_NAME. For grouping items by supplier."""
    return re.sub(r"\s+", " ", name).strip().upper() or NO_SUPPLIER_NAME


def order_lines(items, index, supplier=None):
    """The (PLU, QTY) rows to write for a section, or for one supplier's items in it."""
    return [
        (i.plu, _format_qty(i.qty)) for i in items
        if i.section == index and i.include
        and (supplier is None or supplier_key(i.supplier) == supplier)
    ]


def section_file_names(sections):
    """A distinct CSV file name for each section, e.g. 'HEALTHY BREAK 24A BANANA BOAT.csv'."""
    names, used = [], set()
    for section in sections:
        # Characters Windows doesn't allow in file names
        base = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "-", section.title)[:100].strip(" .") or "Section"
        name, n = base, 1
        while name.casefold() in used:
            n += 1
            name = f"{base} ({n})"
        used.add(name.casefold())
        names.append(name + ".csv")
    return names


def write_order(lines, out_path):
    with open(out_path, "w", newline="", encoding="utf-8") as f:
        csv.writer(f).writerows(lines)


def default_order_folder(flight_path):
    return os.path.splitext(flight_path)[0] + "_ORDER"


# ---------------------------------------------------------------- order from export
ON_ORDER_LABEL = "On Order"
MULTIPLE_LOCK_HEADER = "Multiple Lock"
EXP_HEADER = "EXP"
ORDER_QTY_HEADER = "Order Quantity"
DAYS_ON_HAND_HEADER = "Days On Hand"
EXPORT_SUPPLIER_HEADER = "Supplier"  # optional: lets the list be filtered by supplier
UNIT_COST_HEADER = "Unit Cost"  # optional: shown to 2 decimal places
EXPORT_HEADERS = (
    TARGET_HEADER, SOH_HEADER, ON_ORDER_LABEL, MULTIPLE_LOCK_HEADER, FACINGS_HEADER, EXP_HEADER,
)
DAYS_PER_EXP = 28  # EXP is the expected sales over 28 days
# The columns of an exported order that are shown, in this order; the rest are left out.
# Those the file doesn't have are left out too, except Order Quantity and Days On Hand.
EXPORT_COLUMNS = (
    TARGET_HEADER, "Description", EXPORT_SUPPLIER_HEADER, ORDER_QTY_HEADER, MULTIPLE_LOCK_HEADER,
    DAYS_ON_HAND_HEADER, SOH_HEADER, FACINGS_HEADER, ON_ORDER_LABEL, EXP_HEADER,
    UNIT_COST_HEADER, "Active Catalogue",
)


def days_on_hand(qty, soh, on_order, exp):
    """(Order Quantity + SOH + On Order) / (EXP / 28): how many days the stock lasts once
    the order arrives, rounded up to a whole number of days.

    Blank values count as 0. None when a value isn't a number (e.g. SOH '?') or EXP
    isn't above 0, since then the stock never runs out at that rate.
    """
    values = [_to_number(v) for v in (qty or "", soh, on_order)]
    exp = _to_number(exp)
    if None in values or exp is None or exp <= 0:
        return None
    # Rounding first hides float noise such as 14.000000000000002
    return math.ceil(round(sum(values) / (exp / DAYS_PER_EXP), 6))


def round_to_lock(qty, lock):
    """qty raised to the next multiple of the Multiple Lock: 1 with a lock of 3 -> 3, 4 -> 6.

    Unchanged when qty is blank or 0, or there is no lock (blank, not a number, 0 or less).
    """
    if not qty or not lock or lock <= 0:
        return qty
    return round(math.ceil(round(qty / lock, 6)) * lock, 6)


TARGET_DAYS = 28  # the Days On Hand the suggested order quantities aim for


def lock_step(lock):
    """The smallest whole number that is a multiple of the Multiple Lock (1 if none)."""
    if not lock or lock <= 0:
        return 1
    for k in range(1, 1001):
        step = round(k * lock, 6)
        if step == int(step):
            return int(step)
    return 1


def suggest_qty(soh, on_order, exp, lock=None, target=TARGET_DAYS):
    """The order quantity that brings Days On Hand closest to target: a whole number above
    0 and a multiple of the Multiple Lock. Ties go to the smaller quantity. None when
    Days On Hand can't be worked out.

    Days On Hand is exactly the target when Order Quantity = target / 28 x EXP - SOH -
    On Order, and grows with the quantity, so the multiples either side of that are the
    only ones to compare.
    """
    if days_on_hand("", soh, on_order, exp) is None:
        return None
    step = lock_step(lock)
    ideal = target / DAYS_PER_EXP * _to_number(exp) - _to_number(soh) - _to_number(on_order)
    low = max(math.floor(round(ideal / step, 6)), 1) * step
    return min(
        (low, low + step),
        key=lambda q: (abs(days_on_hand(str(q), soh, on_order, exp) - target), q),
    )


@dataclass
class ExportItem:
    cells: list  # display text of each column of the ExportTable
    qty: float = None  # Order Quantity; the user may change it
    original: float = None  # Order Quantity suggested on loading
    days: float = None  # Days On Hand, worked out
    lock: float = None  # Multiple Lock, if it is a number above 0
    read: float = None  # Order Quantity as written in the file
    loaded: list = field(default_factory=list)  # cells after loading, to tell what changed
    deleted: bool = False  # off the list: by the user, or left out on loading
    # Why loading left it out (it starts deleted): ON_ORDER or NO_DAYS; "" if it didn't
    left_out: str = ""
    source: int = 0  # which of the open files it is from

    ON_ORDER, NO_DAYS = "on order", "no days"

    @property
    def changed(self):
        return (self.deleted != bool(self.left_out) or self.qty != self.original
                or self.cells != self.loaded)


@dataclass
class ExportTable:
    headers: list  # one label per column shown
    items: list  # [ExportItem], in file order
    plu: int  # indexes into headers
    qty: int
    days: int
    soh: int
    on_order: int
    exp: int
    lock: int = None  # the Multiple Lock column
    facings: int = None  # the Active Plano Facings HZ column
    numeric: list = field(default_factory=list)  # per column: every filled cell is a number
    added: list = field(default_factory=list)  # headers the file didn't have
    removed: int = 0  # rows left out because Days On Hand can't be worked out
    supplier: int = None  # the Supplier column, if the file has one
    cost: int = None  # the Unit Cost column, if the file has one
    on_order_out: int = 0  # rows left out because On Order isn't 0
    names: list = field(default_factory=list)  # per column: its EXPORT_COLUMNS name or FILE_HEADER
    order: str = ""  # the order exported ('5079 A5 Draft'), from 'Order: ...' above the headers

    @property
    def inputs(self):
        """The columns Days On Hand is worked out from, which the user may change."""
        return (self.soh, self.on_order, self.exp)

    def update_days(self, item):
        """Work out an item's Days On Hand again from its cells."""
        qty = "" if item.qty is None else str(item.qty)
        item.days = days_on_hand(qty, *(item.cells[c] for c in self.inputs))
        item.cells[self.days] = "" if item.days is None else str(item.days)


def export_order_name(rows):
    """The order an export is of, from the 'Order: 5079 A5 Draft' line My Retail Manager
    puts above the headings: '5079 A5 Draft'. "" if there is none."""
    for row in rows:
        for cell in row:
            match = re.match(r"\s*Order\s*:\s*(\S.*)", str(cell), re.I | re.S)
            if match:
                return _one_line(match.group(1))
    return ""


def export_file_labels(paths, orders):
    """What each open export is called on the page: its order's name (see
    export_order_name), else its file name without the extension. An order open from
    more than one file gets the file name added: '5079 A5 Draft (ExportView (1))'."""
    stems = [os.path.splitext(os.path.basename(p))[0] for p in paths]
    labels = [order or stem for order, stem in zip(orders, stems)]
    return [f"{label} ({stem})" if order and labels.count(label) > 1 else label
            for label, order, stem in zip(labels, orders, stems)]


def parse_export_rows(rows, source="file"):
    """Read an exported order: a header row with PLU, SOH, On Order, Multiple Lock, Active
    Plano Facings HZ and EXP (in any order and anywhere in the file; line breaks in the
    headings are ignored), and an item for each row below it with a PLU.

    Order Quantity and Days On Hand columns are added when the file has none. Days On
    Hand is always worked out again, see days_on_hand; rows where it can't be (SOH '?',
    EXP 0 ...) are left out, and so are rows already on order (On Order isn't 0): they
    are kept as items that start deleted (see ExportItem.left_out), so they can be
    shown and put back. Only the columns in EXPORT_COLUMNS are kept, in that order.
    """
    if not any(any(str(c).strip() for c in r) for r in rows):
        raise ExtractError(f"The {source} is empty.")
    try:
        ri, found = find_header_row(
            rows, EXPORT_HEADERS, (ORDER_QTY_HEADER, DAYS_ON_HAND_HEADER), source
        )
    except MissingColumnsError as e:
        # The order grid exported only the columns showing in My Retail Manager
        them = "it" if len(e.missing) == 1 else "them"
        raise MissingColumnsError(
            f"{e}\n\nIn My Retail Manager, add {' and '.join(e.missing)} to the order's "
            f"columns, then use Save Column Settings so every export has {them}. "
            f"Export the order again and open the new file.", e.missing,
        ) from None
    header = rows[ri]
    order = export_order_name(rows[:ri])
    body = [
        r for r in rows[ri + 1:]
        if _plu_key(_cell(r, found[TARGET_HEADER])) not in ("", TARGET_HEADER)
    ]  # leaves out totals rows and the header row repeated
    if not body:
        raise ExtractError(f"No items were found under the '{TARGET_HEADER}' header in the {source}.")

    columns, used = [], set()  # [(column index in the file or None, label)]
    for ci in range(max(len(r) for r in [header, *body])):
        label = _one_line(_cell(header, ci))
        if not label and not any(_cell(r, ci) for r in body):
            continue
        label = label or f"Column {ci + 1}"
        if label.casefold() in used:
            label = f"{label} (column {ci + 1})"
        used.add(label.casefold())
        columns.append((ci, label))
    added = []
    for name in (ORDER_QTY_HEADER, DAYS_ON_HAND_HEADER):
        if name not in found:
            columns.append((None, name))
            added.append(name)

    def column(name):
        if name in found:
            return next((c for c in columns if c[0] == found[name]), None)
        return next((c for c in columns if _header_key(c[1]) == _header_key(name)), None)

    kept = [(name, column(name)) for name in EXPORT_COLUMNS]
    kept = [(name, c) for name, c in kept if c]
    columns = [c for _, c in kept]
    position = {ci: n for n, (ci, _) in enumerate(columns) if ci is not None}

    def at(name):
        return position[found[name]] if name in found else [c[1] for c in columns].index(name)

    plu, qty, days = at(TARGET_HEADER), at(ORDER_QTY_HEADER), at(DAYS_ON_HAND_HEADER)
    soh, on_order, exp, lock = (
        at(n) for n in (SOH_HEADER, ON_ORDER_LABEL, EXP_HEADER, MULTIPLE_LOCK_HEADER)
    )
    headers = [c[1] for c in columns]
    keys = [_header_key(h) for h in headers]

    def optional(name):
        key = _header_key(name)
        return keys.index(key) if key in keys else None

    table = ExportTable(headers, [], plu, qty, days, soh, on_order, exp, added=added,
                        order=order)
    table.names = [name for name, _ in kept]
    table.lock, table.facings = lock, at(FACINGS_HEADER)
    table.supplier = optional(EXPORT_SUPPLIER_HEADER)
    cost = table.cost = optional(UNIT_COST_HEADER)
    for row in body:
        cells = [_one_line(_cell(row, ci)) if ci is not None else "" for ci, _ in columns]
        if _is_number(cells[plu]):
            cells[plu] = _plu_key(cells[plu])
        if cost is not None and _to_number(cells[cost]) is not None:
            cells[cost] = f"{_to_number(cells[cost]):.2f}"  # to the cent
        item = ExportItem(cells)
        value = _to_number(cells[qty]) if cells[qty] else None
        item.read = None if value is None else round(value, 6)
        multiple = _to_number(cells[lock]) if cells[lock] else None
        item.lock = multiple if multiple and multiple > 0 else None
        item.qty = item.original = suggest_qty(
            *(cells[c] for c in table.inputs), item.lock
        )
        if _to_number(cells[on_order]) != 0:  # already on order (blank counts as 0)
            item.left_out = ExportItem.ON_ORDER
            table.on_order_out += 1
        elif item.qty is None:  # Days On Hand can't be worked out
            item.left_out = ExportItem.NO_DAYS
            table.removed += 1
        item.deleted = bool(item.left_out)
        table.update_days(item)
        item.loaded = list(cells)
        table.items.append(item)
    if all(i.left_out for i in table.items):
        raise ExtractError(
            f"Every item in the {source} is already on order ({ON_ORDER_LABEL} isn't 0) or "
            f"Days On Hand can't be worked out for it (SOH is ? or EXP is 0), so there is "
            f"nothing to show."
        )
    table.numeric = [  # of the rows kept: SOH '?' in one left out doesn't count
        all(_to_number(i.cells[c]) is not None for i in table.items
            if i.cells[c] and not i.left_out)
        for c in range(len(columns))
    ]
    return table


FILE_HEADER = "File"  # the column naming each row's file, when more than one is open


def merge_export_tables(tables, files, file_labels=None):
    """One ExportTable of the items of tables (each read by parse_export_rows, or merged
    before), in order, under every column any of them has, in EXPORT_COLUMNS order. A
    cell under a column its own table hasn't got is blank. With more than one file a
    File column at the end names the file each item is from: item.source indexes files,
    and file_labels (see export_file_labels), if given, are what the column says for each.

    The items are the tables' own, their cells rearranged, so changes made to them stay.
    """
    names = [n for n in EXPORT_COLUMNS if any(n in t.names for t in tables)]
    if len(files) > 1:
        names.append(FILE_HEADER)
    labels = {FILE_HEADER: FILE_HEADER}
    for t in tables:
        for name, label in zip(t.names, t.headers):
            labels.setdefault(name, label)
    stems = file_labels or [os.path.splitext(os.path.basename(f))[0] for f in files]
    items = []
    for t in tables:
        where = {name: n for n, name in enumerate(t.names)}
        for item in t.items:
            def remap(cells, source=item.source):
                return [stems[source] if name == FILE_HEADER
                        else cells[where[name]] if name in where else "" for name in names]
            item.cells, item.loaded = remap(item.cells), remap(item.loaded)
            items.append(item)

    def optional(name):
        return names.index(name) if name in names else None

    table = ExportTable(
        [labels[n] for n in names], items, *(names.index(n) for n in (
            TARGET_HEADER, ORDER_QTY_HEADER, DAYS_ON_HAND_HEADER, SOH_HEADER, ON_ORDER_LABEL,
            EXP_HEADER,
        )),
        lock=names.index(MULTIPLE_LOCK_HEADER), facings=names.index(FACINGS_HEADER),
        supplier=optional(EXPORT_SUPPLIER_HEADER), cost=optional(UNIT_COST_HEADER),
        removed=sum(t.removed for t in tables),
        on_order_out=sum(t.on_order_out for t in tables), names=names,
    )
    table.added = [n for n in (ORDER_QTY_HEADER, DAYS_ON_HAND_HEADER)
                   if any(n in t.added for t in tables)]
    table.numeric = [
        name != FILE_HEADER and all(t.numeric[t.names.index(name)] for t in tables
                                    if name in t.names)
        for name in names
    ]
    return table


def export_order_lines(table, indexes=None):
    """The (PLU, QTY) rows of the order: items with an order quantity above 0 that weren't
    deleted; only those at indexes (e.g. the ones the filters show), if given.

    My Retail Manager's Import Order also takes a third column, Real Cost, but it is left
    out on purpose: exports have Unit Costs of 0, which would give the imported order
    items costing $0 (or 'Unable to set real cost' errors). The supplier's costs apply.

    A PLU in more than one row (e.g. in two of the files open; PLUs match ignoring
    leading zeros) is written once, at its first row, with their quantities added up.
    """
    items = table.items if indexes is None else [table.items[n] for n in indexes]
    totals = {}  # PLU key -> [PLU as first written, quantity], in order of first row
    for i in items:
        if not i.deleted and i.qty and i.qty > 0:
            line = totals.setdefault(_plu_key(i.cells[table.plu]), [i.cells[table.plu], 0])
            line[1] += i.qty
    return [(plu, _format_qty(round(qty, 6))) for plu, qty in totals.values()]


# Suppliers on the export page: these first, each on its own, in this order; every other
# supplier is a direct one, under DIRECT_SUPPLIERS
EXPORT_MAIN_SUPPLIERS = (("SI", "Sigma"), ("WH", "Warehouse"))
DIRECT_SUPPLIERS = "Direct"
NO_SUPPLIER_LABEL = "(no supplier)"


def export_supplier_key(name):
    """supplier_key for an export's Supplier column, which treats a code ending in dots
    as the same supplier as without them: 'VH..' -> 'VH'. Not yet confirmed that My
    Retail Manager's 'VH..' is VH (it may be another supplier cut short); kept together
    for now."""
    return supplier_key(name).rstrip(". ") or NO_SUPPLIER_NAME


def supplier_choices(names):
    """The Supplier filter's choices for the supplier names in an export: [(text,
    {names it shows})]. SI (Sigma), then WH (Warehouse), then Direct: every other supplier
    together, followed by each of them on its own, indented. Only suppliers the export
    has are offered; the first choice is the one shown to begin with."""
    names = set(names)
    main = {code for code, _ in EXPORT_MAIN_SUPPLIERS}
    choices = []
    for code, full in EXPORT_MAIN_SUPPLIERS:
        these = {n for n in names if export_supplier_key(n) == code}
        if these:
            choices.append((f"{code} ({full})", these))
    direct = {}  # supplier key -> its names, e.g. 'LO' -> {'LO', 'lo'}
    for n in names:
        if export_supplier_key(n) not in main:
            direct.setdefault(export_supplier_key(n), set()).add(n)
    if direct:
        choices.append((DIRECT_SUPPLIERS, set().union(*direct.values())))
        for key in sorted(direct, key=lambda k: (k == NO_SUPPLIER_NAME, _natural_key(k))):
            label = NO_SUPPLIER_LABEL if key == NO_SUPPLIER_NAME else key
            choices.append((f"      {label}", direct[key]))
    return choices


def supplier_order_paths(out, suppliers):
    """One order file for each supplier, from the name chosen for them together:
    'A5_DIRECT_ORDER.csv' with ['LO', 'PL'] -> ['A5_LO_ORDER.csv', 'A5_PL_ORDER.csv'].
    A name without _DIRECT_ gets the supplier added at its end: 'mine.csv' ->
    'mine_LO.csv'. Suppliers whose names are the same in a file name ('VH' and 'VH..',
    whose dots Windows drops) get -2, -3 ... added, so no file is written over."""
    stem, ext = os.path.splitext(out)
    tag = f"_{supplier_key(DIRECT_SUPPLIERS)}"
    paths, used = [], set()
    for s in suppliers:
        base = _file_name_part(supplier_key(s)) or "-"
        part, n = base, 1
        while part.casefold() in used:
            n += 1
            part = f"{base}-{n}"
        used.add(part.casefold())
        if tag + "_" in os.path.basename(stem) + "_":
            head, _, tail = stem.rpartition(tag)  # tail: '_ORDER', or '' at the end
            paths.append(f"{head}_{part}{tail}{ext}")
        else:
            paths.append(f"{stem}_{part}{ext}")
    return paths


def _file_name_part(text):
    """text with the characters Windows doesn't allow in file names made '-'."""
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "-", text).strip(" .")


def default_export_order_path(path, suppliers=(), others=(), names=None):
    """'Aisle 5.xlsx' -> 'Aisle 5_ORDER.csv'; with suppliers ['SI', 'WH'] ->
    'Aisle 5_SI-WH_ORDER.csv'. With the other files the order is from, others
    ['Aisle 6.xlsx'] -> 'Aisle 5+Aisle 6_ORDER.csv', beside the first; with so many
    that the name gets too long, 'Aisle 5+7 more_ORDER.csv'.

    names, if given, are said in place of the file names of path and others, e.g. the
    orders exported: ['5079 A5 Draft'] -> '5079 A5 Draft_ORDER.csv' beside path."""
    tags = sorted({supplier_key(s) for s in suppliers if s.strip()}, key=_natural_key)
    tag = _file_name_part("-".join(tags))
    stems = [os.path.splitext(os.path.basename(p))[0] for p in (path, *others)]
    stems = [_file_name_part(n) or stem for n, stem in zip(names or stems, stems)]
    joined = "+".join(stems)
    if others and len(joined) > 120:  # Windows paths can't be much longer
        joined = f"{stems[0]}+{len(others)} more"
    stem = os.path.join(os.path.dirname(path), joined)
    return stem + (f"_{tag}" if tag else "") + "_ORDER.csv"


EXPORT_DAYS_LOW, EXPORT_DAYS_HIGH = 21, 42  # Days On Hand in this range is coloured as fine


def days_band(days):
    """'days_low' (yellow), 'days_ok' (green) or 'days_high' (red), None if not known."""
    if days is None:
        return None
    if days < EXPORT_DAYS_LOW:
        return "days_low"
    return "days_ok" if days <= EXPORT_DAYS_HIGH else "days_high"


# Active Plano Facings HZ 1 to 10 on the export page, as (background, text): blue, palest
# at 1 and darker with each facing up to navy at 10, the same in both themes. Blue keeps
# clear of the red, yellow and green of Days On Hand beside it.
FACINGS_COLORS = (
    ("#dce9fb", "#0d2a55"),  # 1
    ("#c0d7f7", "#0d2a55"),  # 2
    ("#a0c1f1", "#0d2a55"),  # 3
    ("#80aaea", "#0d2a55"),  # 4
    ("#6193e0", "#0d2a55"),  # 5
    ("#4a7fd4", "#ffffff"),  # 6
    ("#3569c0", "#ffffff"),  # 7
    ("#2558ad", "#ffffff"),  # 8
    ("#18448f", "#ffffff"),  # 9
    ("#0d306e", "#ffffff"),  # 10
)


def facings_color(text):
    """The (background, text) colours of an Active Plano Facings HZ value; above 10 counts
    as 10. None if it isn't a number of at least 1."""
    value = _to_number(text)
    if value is None or value < 1:
        return None
    return FACINGS_COLORS[min(round(value), len(FACINGS_COLORS)) - 1]


HIGH_UNIT_COST = 30  # a Unit Cost above this, in $, is marked with an alert icon


def format_unit_cost(text):
    """'12.5' -> '$12.50'; text that isn't a number is left as it is."""
    value = _to_number(text)
    return text if value is None else f"${value:,.2f}"


def high_cost(text):
    """Whether a Unit Cost is above HIGH_UNIT_COST."""
    value = _to_number(text)
    return value is not None and value > HIGH_UNIT_COST


@functools.lru_cache(maxsize=None)
def _alert_pixels(size, circle, mark):
    """Rows of RGBA bytes of an alert icon: a circle with an exclamation mark in it,
    size pixels square (colours as "#rrggbb")."""
    def rgb(color):
        return tuple(int(color[i:i + 2], 16) for i in (1, 3, 5))

    circle, mark = rgb(circle), rgb(mark)

    def color(x, y):  # x, y from 0 to 1
        if math.hypot(x - 0.5, y - 0.5) > 0.48:
            return None
        bar = abs(x - 0.5) <= 0.075 and 0.2 <= y <= 0.6  # the stroke, rounded at its ends
        bar = bar or any(math.hypot(x - 0.5, y - cy) <= 0.075 for cy in (0.2, 0.6))
        dot = math.hypot(x - 0.5, y - 0.77) <= 0.085
        return mark if bar or dot else circle

    steps = [(i + 0.5) / 4 for i in range(4)]  # 4 x 4 samples in each pixel, for smooth edges
    rows = []
    for py in range(size):
        data = bytearray()
        for px in range(size):
            hits = [color((px + a) / size, (py + b) / size) for a in steps for b in steps]
            hits = [c for c in hits if c]
            n = len(hits) or 1
            data += bytes(sum(c[i] for c in hits) // n for i in range(3))
            data.append(255 * len(hits) // 16)
        rows.append(bytes(data))
    return tuple(rows)


# ---------------------------------------------------------------- GUI
def enable_high_dpi():
    """Tell Windows we render at native DPI so it doesn't bitmap-stretch (blur) the UI."""
    if sys.platform != "win32":
        return
    import ctypes

    try:
        # System aware (Win 8.1+). Tk can't rescale a window moved to a monitor with another
        # scaling, so leave that to Windows rather than claim to be per-monitor aware.
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:  # noqa: BLE001
        try:
            ctypes.windll.user32.SetProcessDPIAware()  # system aware (Vista+)
        except Exception:  # noqa: BLE001
            pass


def resource_path(name):
    """Path to a bundled file, both when run from source and from the PyInstaller exe."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, name)


def set_window_icon(root):
    try:
        root.iconbitmap(default=resource_path(ICON_FILE))
    except Exception:  # noqa: BLE001 - a missing icon must never stop the app
        pass


BW_STEPS = ("Sections", "Stock report", "Review")
FILE_TYPES = [("Excel or CSV", "*.xlsx *.xlsm *.csv"), ("All files", "*.*")]
# States of the tick boxes in the lists. BLOCKED: there is nothing to tick.
UNCHECKED, CHECKED, PARTLY, BLOCKED = "☐", "☑", "▣", ""
CHECK_WIDTH = 44  # of the column they are in

# Display scaling: 1.0 at 100%, 1.5 at 150%, times UI_ZOOM. Set when the window is made.
_scale = 1.0
UI_ZOOM = 1.25  # how much bigger than the display scaling the whole window is drawn

LIGHT = {
    "field": "#ffffff", "text": "#1c1c1c", "hint": "#5f6368", "ok": "#1a7f37", "warn": "#b3261e",
    "step": "#005fb8", "on": "#e6f0fb", "off": "#80868b", "section": "#e9ebee", "border": "#d9d9d9", "box": "#868686", "mark": "#ffffff",
    "selected": "#b9d7f5", "edit": "#fff6bf", "stripe": "#f6f7f9",
    # (ticked row, heading row) for each group of a list, so neighbouring groups differ:
    # blue, green, amber, purple, teal, rose, orange, olive
    "groups": (
        ("#e6f0fb", "#cfe2f7"), ("#e7f5ea", "#cdebd4"), ("#fdf3dc", "#f8e3b0"),
        ("#f0e9fa", "#ddd0f3"), ("#e0f4f3", "#bfe7e4"), ("#fbe8ee", "#f5ccd9"),
        ("#fdeee2", "#f9d7bd"), ("#eef4dc", "#dbe8b6"),
    ),
    # Buttons: (fill, hovered, pressed, edge, text), darker than the window so they stand
    # out from it; "button_off" is a disabled one. The edge turns "step" with the focus.
    "button": ("#e3e8ef", "#d6dde7", "#c8d1de", "#aab5c4", "#1c1c1c"),
    "button_off": ("#f0f0f0", "#f0f0f0", "#f0f0f0", "#e0e0e0", "#a2a2a2"),
    "heading": ("#f7f7f7", "#ececec", "#e2e2e2"),  # list headings: rest, hovered, pressed
    # Days On Hand on the export page: (background, text) below, within and above the range
    "days_low": ("#ffe98a", "#5c4600"), "days_ok": ("#bfe8cb", "#0f5a2c"),
    "days_high": ("#f8c4cb", "#8f1530"),
    # A Unit Cost above HIGH_UNIT_COST: (background, text, alert icon's circle)
    "cost_high": ("#fde4e1", "#8c1d18", "#d93025"),
    # A filter chip that is on: (fill, hovered, text); its tick box is white
    "chip_on": ("#005fb8", "#0b4c92", "#ffffff"),
}
DARK = {
    "field": "#202020", "text": "#fafafa", "hint": "#a8adb3", "ok": "#6ccb5f", "warn": "#ff99a4",
    "step": "#57c8ff", "on": "#1d3146", "off": "#8b9096", "section": "#343434", "border": "#3a3a3a", "box": "#9a9a9a", "mark": "#000000",
    "selected": "#2b5a88", "edit": "#4a4120", "stripe": "#272727",
    "groups": (
        ("#1d3146", "#27466a"), ("#1d3a26", "#285236"), ("#3d3318", "#594a1f"),
        ("#2f2645", "#43366a"), ("#173a39", "#1f5452"), ("#42222d", "#613243"),
        ("#432a1a", "#633d22"), ("#323a1a", "#485424"),
    ),
    "button": ("#3a3f46", "#464c54", "#31353b", "#565d66", "#fafafa"),
    "button_off": ("#2a2a2a", "#2a2a2a", "#2a2a2a", "#333333", "#5d5d5d"),
    "heading": ("#262626", "#303030", "#383838"),
    "days_low": ("#5c4b12", "#ffe27a"), "days_ok": ("#1f5233", "#a5e8bb"),
    "days_high": ("#64232f", "#ffb3c0"),
    "cost_high": ("#4a2220", "#ffb4ab", "#f2675a"),
    "chip_on": ("#1f62c4", "#2a72dc", "#ffffff"),
}


# The theme's image elements that stretch over a big area: (element, its images as
# (state, sprite) with "" for the default, border (left, top, right, bottom), sticky,
# size of the copy (width, height; None keeps the image's), layouts that use it).
# Copied from sv_ttk's theme files. Only as big as needed: each copy is kept in memory.
_TEXTBOX = (
    ("", "textbox-rest"), ("focus hover !invalid", "textbox-focus"),
    ("invalid", "textbox-error"), ("disabled", "textbox-dis"),
    ("focus !invalid", "textbox-focus"), ("hover", "textbox-hover"),
)
_WIDE_ELEMENTS = (
    ("Entry.field", _TEXTBOX, (5, 5, 5, 5), "nsew", (1600, None), ("TEntry",)),
    ("Spinbox.field", _TEXTBOX[:4] + (("focus", "textbox-focus"),) + _TEXTBOX[4:],
     (5, 5, 5, 5), "nsew", (1600, None), ("TSpinbox",)),
    ("Combobox.field", (
        ("", "textbox-rest"), ("readonly focus", "button-focus"),
        ("readonly disabled", "button-dis"), ("readonly pressed", "button-pressed"),
        ("readonly hover", "button-hover"), ("readonly", "button-rest"),
        ("focus hover !invalid", "textbox-focus"), ("invalid", "textbox-error"),
        ("disabled", "textbox-dis"), ("focus", "textbox-focus"),
        ("focus !invalid", "textbox-focus"), ("hover", "textbox-hover"),
    ), (5, 5, 5, 5), "", (1600, None), ("TCombobox",)),
    ("AccentButton.button", (  # the main button of each page (Next, Save ...)
        ("", "button-accent-rest"), ("selected disabled", "button-accent-dis"),
        ("disabled", "button-accent-dis"), ("selected", "button-accent-rest"),
        ("pressed", "button-accent-pressed"), ("active focus", "button-accent-focus-hover"),
        ("active", "button-accent-hover"), ("focus", "button-accent-focus"),
    ), (4, 4, 4, 4), "nsew", (400, None), ("Accent.TButton",)),
    ("Horizontal.Scrollbar.trough", (("", "scrollbar-trough-hor"),), (6, 0, 6, 0), "ew",
     (2000, None), ("Horizontal.TScrollbar",)),
    ("Horizontal.Scrollbar.thumb", (("", "scrollbar-thumb-hor"),), (3, 0, 3, 0), "ew",
     (2000, None), ("Horizontal.TScrollbar",)),
    ("Vertical.Scrollbar.trough", (("", "scrollbar-trough-vert"),), (0, 6, 0, 6), "ns",
     (None, 1600), ("Vertical.TScrollbar",)),
    ("Vertical.Scrollbar.thumb", (("", "scrollbar-thumb-vert"),), (0, 3, 0, 3), "ns",
     (None, 1600), ("Vertical.TScrollbar",)),
    ("Labelframe.border", (("", "card"),), (5, 5, 5, 5), "nsew", (1600, 300),
     ("TLabelframe",)),
    # Dividing lines (all of them across the page): one solid colour
    ("Separator.separator", (("", "sep"),), (0, 0, 0, 0), "nsew", (3000, None),
     ("TSeparator",)),
)


def _wide_elements(root, dark):
    """Use big copies of the theme's images for text boxes, lists to pick from, scroll
    bars and framed boxes. Tk draws an element bigger than its image by tiling the
    image's middle, and the theme's images are about 20 pixels, so a wide search box
    took thousands of tiles: 0.09 s each time a letter was typed. The copies look the
    same (their middles are made of the same tiles) but take a few."""
    from tkinter import ttk

    tk_ = root.tk
    style = ttk.Style(root)
    theme = "sv_dark" if dark else "sv_light"
    if not hasattr(root, "wide_images"):
        root.wide_images = {}

    def big(sprite, border, target):
        key = (theme, sprite, target)
        if key not in root.wide_images:
            src = tk_.eval(f"set ::ttk::theme::{theme}::I({sprite})")
            w, h = int(tk_.call("image", "width", src)), int(tk_.call("image", "height", src))
            width, height = max(target[0] or w, w), max(target[1] or h, h)
            left, top, right, bottom = border
            dst = tk_.call("image", "create", "photo", "-width", width, "-height", height)
            xs = [(0, left, 0, left), (left, w - right, left, width - right),
                  (w - right, w, width - right, width)]
            ys = [(0, top, 0, top), (top, h - bottom, top, height - bottom),
                  (h - bottom, h, height - bottom, height)]
            for sx1, sx2, dx1, dx2 in xs:
                for sy1, sy2, dy1, dy2 in ys:
                    if sx2 > sx1 and sy2 > sy1:  # copying to a bigger area tiles
                        tk_.call(dst, "copy", src, "-from", sx1, sy1, sx2, sy2,
                                 "-to", dx1, dy1, dx2, dy2)
            root.wide_images[key] = (dst, w, h)
        return root.wide_images[key]

    for element, images, border, sticky, target, layouts in _WIDE_ELEMENTS:
        wide = f"Wide.{element}"
        if wide not in style.element_names():  # each theme has its own elements
            spec, size = [], None
            for state, sprite in images:
                name, w, h = big(sprite, border, target)
                size = size or (w, h)
                spec += [name] if not state else [state, name]
            if element == "Separator.separator":
                size = (1, 1)  # as the theme's: a line one pixel thick
            left, top, right, bottom = border
            options = ["-border", (left, top, right, bottom), "-width", size[0], "-height", size[1]]
            if sticky:
                options += ["-sticky", sticky]
            if element == "Labelframe.border":
                options += ["-padding", 4]  # as the theme's: keeps the label hidden inside
            tk_.call("ttk::style", "element", "create", wide, "image", tuple(spec), *options)
        for layout in layouts:
            if layout == "TLabelframe":
                # Only the border: the theme's layout has a label inside it too, but
                # written so that Tk reads it as a name that draws nothing; rewritten
                # properly it would draw the frame's title a second time
                style.layout(layout, [(wide, {"sticky": "nswe"})])
            else:
                style.layout(layout, _renamed(style.layout(layout), element, wide))


def _renamed(layout, old, new):
    """A ttk layout with element old replaced by new."""
    out = []
    for name, options in layout:
        options = dict(options)
        if "children" in options:
            options["children"] = _renamed(options["children"], old, new)
        out.append((new if name == old else name, options))
    return out


def _button_style(root, colors):
    """Draw ordinary buttons (TButton, and Big.TButton which takes its look) filled with
    colors["button"], so they stand out from the window more than the theme's own do.
    The images are redrawn on each theme change; the main buttons (Accent) keep theirs."""
    from tkinter import PhotoImage, ttk

    style = ttk.Style(root)
    if not hasattr(root, "button_images"):
        root.button_images = {}
    radius, line = _px(4), max(1, _px(1))
    size = 2 * radius + 4
    fill, hover, pressed, edge, text = colors["button"]
    off = colors["button_off"]
    looks = {
        "rest": (fill, edge), "hover": (hover, edge), "pressed": (pressed, edge),
        "focus": (fill, colors["step"]), "focus_hover": (hover, colors["step"]),
        "off": (off[0], off[3]),
    }
    # What shows through a button's rounded corners is the window's colour, so blend the
    # soft edges onto it now: a fully solid image draws much faster than a partly
    # see-through one, and looks the same
    window = "#%02x%02x%02x" % tuple(  # as "#rrggbb", whatever form the theme gives
        v >> 8 for v in root.winfo_rgb(str(style.lookup(".", "background") or colors["field"])))
    for look, (inside, border) in looks.items():
        if look not in root.button_images:
            root.button_images[look] = PhotoImage(master=root)
        root.button_images[look].configure(data=_png(_stretched(_solid(
            _rounded_pixels(size, radius, line, inside, border), window
        ), _px(600), _px(120))))
    images = root.button_images
    if "Filled.Button.button" not in style.element_names():  # each theme has its own
        style.element_create(
            "Filled.Button.button", "image", images["rest"],
            ("disabled", images["off"]), ("pressed", images["pressed"]),
            ("active", "focus", images["focus_hover"]), ("active", images["hover"]),
            ("focus", images["focus"]),
            # The image is big (see _stretched); a button needs only the corners
            border=radius + 1, sticky="nsew", width=size, height=size,
        )
    style.layout("TButton", [("Filled.Button.button", {"sticky": "nswe", "children": [
        ("Button.padding", {"sticky": "nswe", "children": [
            ("Button.label", {"expand": "1", "sticky": "nswe"})]})]})])
    style.configure("TButton", foreground=text)
    style.map("TButton", foreground=[("disabled", off[4])])


def _chip_style(root, colors):
    """Filter chips: Chip.TButton (off: outlined on the field colour) and ChipOn.TButton
    (on: filled dark blue, white text), rounded nearly to a pill. root.chip_check is the
    ticked box for an on chip: white, with a blue tick. The images are redrawn on each
    theme change, like the buttons'."""
    from tkinter import PhotoImage, ttk

    style = ttk.Style(root)
    if not hasattr(root, "chip_images"):
        root.chip_images = {}
    radius, line = _px(13), max(1, _px(1))
    size = 2 * radius + 4
    on, on_hover, on_text = colors["chip_on"]
    looks = {
        "off": (colors["field"], colors["box"]), "off_hover": (colors["button"][0], colors["box"]),
        "on": (on, on), "on_hover": (on_hover, on_hover),
    }
    window = "#%02x%02x%02x" % tuple(  # what shows through the rounded corners
        v >> 8 for v in root.winfo_rgb(str(style.lookup(".", "background") or colors["field"])))
    for look, (inside, border) in looks.items():
        if look not in root.chip_images:
            root.chip_images[look] = PhotoImage(master=root)
        root.chip_images[look].configure(data=_png(_stretched(_solid(
            _rounded_pixels(size, radius, line, inside, border), window
        ), _px(600), _px(60))))
    images = root.chip_images
    if not hasattr(root, "chip_check"):
        root.chip_check = PhotoImage(master=root)
    root.chip_check.configure(data=_check_png(
        CHECKED, _px(17), {**colors, "step": on_text, "mark": on}))
    for name, look, text in (("Chip", "off", colors["text"]), ("ChipOn", "on", on_text)):
        element = f"{name}.Button.button"
        if element not in style.element_names():  # each theme has its own
            style.element_create(
                element, "image", images[look], ("pressed", images[f"{look}_hover"]),
                ("active", images[f"{look}_hover"]),
                # The corners stretch no further than border; padding is the style's
                border=radius + 1, padding=0, sticky="nsew", width=size, height=size,
            )
        style.layout(f"{name}.TButton", [(element, {"sticky": "nswe", "children": [
            ("Button.padding", {"sticky": "nswe", "children": [
                ("Button.label", {"expand": "1", "sticky": "nswe"})]})]})])
        style.configure(f"{name}.TButton", foreground=text, width=0,
                        padding=(_px(10), _px(4), _px(14), _px(4)))
        style.map(f"{name}.TButton", foreground=[("active", text)])


def _group_colors(tree, colors):
    """Tags row0, row1 ... (ticked rows) and head0, head1 ... (heading rows), one colour
    for each group; _group_tag picks a group's."""
    for i, (row, head) in enumerate(colors["groups"]):
        tree.tag_configure(f"row{i}", background=row)
        tree.tag_configure(f"head{i}", background=head, font=("Segoe UI", 10, "bold"))


def _group_tag(kind, group):
    """The tag of group number group: kind is "row" or "head"."""
    return f"{kind}{group % len(LIGHT['groups'])}"


def _px(n):
    """A size in pixels at 100% display scaling, in pixels at the current scaling."""
    return round(n * _scale)


def _check_png(state, size, colors, pad=0):
    """PNG of a tick box, drawn here so that it is sharp at any size and fits the colours.

    pad is the width of the empty space on its left and right.
    """
    used = tuple((k, colors[k]) for k in ("step", "border", "box", "field", "mark"))
    return _png(_check_pixels(state, size, used, _scale), pad)


def _png(pixels, pad=0):
    """PNG of rows of RGBA bytes, with pad empty pixels on the left and right."""
    import struct
    import zlib

    side = bytes(4 * pad)
    data = b"".join(b"\0" + side + row + side for row in pixels)  # 0: PNG filter "none"

    def chunk(kind, body):
        return struct.pack(">I", len(body)) + kind + body + struct.pack(">I", zlib.crc32(kind + body))

    width = len(pixels[0]) // 4 + 2 * pad
    header = struct.pack(">IIBBBBB", width, len(pixels), 8, 6, 0, 0, 0)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", header) + chunk(
        b"IDAT", zlib.compress(data)
    ) + chunk(b"IEND", b"")


@functools.lru_cache(maxsize=None)
def _solid(pixels, background):
    """Rows of RGBA bytes laid over background ("#rrggbb"), so every pixel is opaque."""
    bg = [int(background[i:i + 2], 16) for i in (1, 3, 5)]
    rows = []
    for row in pixels:
        out = bytearray(row)
        for i in range(0, len(out), 4):
            a = out[i + 3]
            if a != 255:
                for c in range(3):
                    out[i + c] = (out[i + c] * a + bg[c] * (255 - a)) // 255
                out[i + 3] = 255
        rows.append(bytes(out))
    return tuple(rows)


def _stretched(pixels, width, height):
    """A rounded square from _rounded_pixels made width x height by repeating its middle
    column and row, which are straight edge. Tk fills a big button by tiling the middle
    of its image, and a tiny middle means thousands of tiles: seconds for one page."""
    size = len(pixels)
    mid = size // 2
    wide = []
    for row in pixels:
        wide.append(row[:mid * 4] + row[mid * 4:mid * 4 + 4] * (width - size + 1) + row[mid * 4 + 4:])
    return tuple(wide[:mid] + [wide[mid]] * (height - size + 1) + wide[mid + 1:])


@functools.lru_cache(maxsize=None)
def _rounded_pixels(size, radius, line, fill, edge):
    """Rows of RGBA bytes of a rounded square: fill inside an edge line wide (all in pixels;
    colours as "#rrggbb"). Stretched from its middle, it makes a button of any size."""
    def rgb(color):
        return tuple(int(color[i:i + 2], 16) for i in (1, 3, 5))

    fill, edge = rgb(fill), rgb(edge)

    def inside(x, y, inset):
        half, r = size / 2 - inset, radius - inset
        dx, dy = abs(x - size / 2) - (half - r), abs(y - size / 2) - (half - r)
        if dx > 0 and dy > 0:
            return math.hypot(dx, dy) <= r
        return max(dx, dy) <= r

    steps = [(i + 0.5) / 4 for i in range(4)]  # 4 x 4 samples in each pixel
    rows = []
    for py in range(size):
        data = bytearray()
        for px in range(size):
            hits = [
                (fill if inside(px + a, py + b, line) else edge)
                for a in steps for b in steps if inside(px + a, py + b, 0)
            ]
            n = len(hits) or 1
            data += bytes(sum(c[i] for c in hits) // n for i in range(3))
            data.append(255 * len(hits) // 16)
        rows.append(bytes(data))
    return tuple(rows)


@functools.lru_cache(maxsize=None)
def _check_pixels(state, size, color_items, scale):
    """Rows of RGBA bytes of a tick box. Drawing them is slow, and switching themes asks
    for the same few again, so they are kept."""
    colors = dict(color_items)

    def rgb(name):
        return tuple(int(colors[name][i:i + 2], 16) for i in (1, 3, 5))

    filled = state in (CHECKED, PARTLY)
    edge = rgb("step") if filled else rgb("border" if state == BLOCKED else "box")
    inside, mark = rgb("step") if filled else rgb("field"), rgb("mark")
    line = 1.25 * scale / size  # width of the border

    def in_box(x, y, inset):
        """Whether a point is in the rounded square, shrunk by inset."""
        half, radius = 0.5 - inset, 0.2 - inset
        dx, dy = abs(x - 0.5) - (half - radius), abs(y - 0.5) - (half - radius)
        if dx > 0 and dy > 0:
            return math.hypot(dx, dy) <= radius
        return max(dx, dy) <= radius

    def near(x, y, x1, y1, x2, y2):
        """Whether a point is on a line drawn with a round pen."""
        t = ((x - x1) * (x2 - x1) + (y - y1) * (y2 - y1)) / ((x2 - x1) ** 2 + (y2 - y1) ** 2)
        t = min(max(t, 0), 1)
        return math.hypot(x - x1 - t * (x2 - x1), y - y1 - t * (y2 - y1)) <= 0.06

    def color(x, y):
        if not in_box(x, y, 0.02):
            return None
        if state == CHECKED and (
            near(x, y, 0.27, 0.52, 0.43, 0.68) or near(x, y, 0.43, 0.68, 0.74, 0.35)
        ):
            return mark
        if state == PARTLY and near(x, y, 0.28, 0.5, 0.72, 0.5):
            return mark
        return inside if in_box(x, y, 0.02 + line) else edge

    steps = [(i + 0.5) / 4 for i in range(4)]  # 4 x 4 samples in each pixel, for smooth edges
    rows = []
    for py in range(size):
        data = bytearray()
        for px in range(size):
            hits = [color((px + a) / size, (py + b) / size) for a in steps for b in steps]
            hits = [c for c in hits if c]
            n = len(hits) or 1
            data += bytes(sum(c[i] for c in hits) // n for i in range(3))
            data.append(255 * len(hits) // 16)
        rows.append(bytes(data))
    return tuple(rows)


def _check_column(tree, root, on_heading):
    """Set up a list's first column (#0) for tick boxes; clicking its heading calls on_heading."""
    tree.configure(show="tree headings", style="Check.Treeview")
    tree.column("#0", width=_px(CHECK_WIDTH), minwidth=_px(CHECK_WIDTH), stretch=False)
    tree.heading("#0", image=root.heading_checks[BLOCKED], anchor="center", command=on_heading)

    def motion(event):
        over = tree.identify_column(event.x) == "#0" and (
            tree.identify_region(event.x, event.y) == "heading" or tree.identify_row(event.y)
        )
        tree.configure(cursor="hand2" if over else "")

    tree.bind("<Motion>", motion, add="+")


def apply_theme(root, dark=False):
    """Colours and fonts. root.themed says whether the modern theme is available.

    Functions in root.on_theme are called with the colours, for what styles don't reach.
    """
    from tkinter import font, ttk

    style = ttk.Style(root)
    try:
        import sv_ttk

        sv_ttk.set_theme("dark" if dark else "light", root)
        root.themed = True
    except Exception:  # noqa: BLE001 - the look is a nicety; fall back to the Windows theme
        root.themed = dark = False
        if "vista" in style.theme_names():
            style.theme_use("vista")
    colors = DARK if dark else LIGHT
    root.colors = colors

    # sv_ttk's fonts are sized in pixels, so they ignore display scaling, and come with
    # Windows 11 only. Sizes in points follow the scaling.
    sizes = {
        "TkDefaultFont": 10, "TkTextFont": 10, "TkHeadingFont": 9,
        "SunValleyCaptionFont": 9, "SunValleyBodyFont": 10, "SunValleyBodyStrongFont": 10,
    }
    existing = set(font.names(root))
    for name, size in sizes.items():
        if name in existing:
            font.nametofont(name, root).configure(family="Segoe UI", size=size)
    root.option_add("*TCombobox*Listbox.font", "TkTextFont")

    for name in ("Ok", "Warn", "Hint"):
        style.configure(f"{name}.TLabel", foreground=colors[name.lower()])
    style.configure("Step.TLabel", font=("Segoe UI", 10, "bold"), foreground=colors["step"])
    # Text that can be clicked
    style.configure("Link.TLabel", foreground=colors["step"])
    style.configure("LinkHover.TLabel", foreground=colors["step"], font=("Segoe UI", 10, "underline"))
    style.configure("WarnLink.TLabel", foreground=colors["warn"])
    style.configure(
        "WarnLinkHover.TLabel", foreground=colors["warn"], font=("Segoe UI", 10, "underline")
    )
    style.configure("Total.TLabel", font=("Segoe UI", 10, "bold"))
    style.configure(  # the text shown in an empty list
        "Empty.TLabel", font=("Segoe UI", 11), foreground=colors["hint"], background=colors["field"]
    )
    style.configure("AppTitle.TLabel", font=("Segoe UI", 18, "bold"))
    style.configure("PageTitle.TLabel", font=("Segoe UI", 13, "bold"))
    style.configure("DialogOk.TLabel", font=("Segoe UI", 13, "bold"), foreground=colors["ok"])
    style.configure("DialogWarn.TLabel", font=("Segoe UI", 13, "bold"), foreground=colors["warn"])
    style.configure("Big.TButton", font=("Segoe UI", 12), padding=(_px(16), _px(10)))
    row_height = font.nametofont("TkDefaultFont", root).metrics("linespace") + _px(8)
    style.configure("Treeview", rowheight=row_height)
    if root.themed:
        if "White.field" not in style.element_names():
            # Plain box: the theme's own is drawn in the window's colour
            style.element_create("White.field", "from", "clam", "Treeview.field")
        style.layout("Treeview", [("White.field", {"sticky": "nswe", "border": 1, "children": [
            ("Treeview.padding", {"sticky": "nswe", "children": [
                ("Treeview.treearea", {"sticky": "nswe"})]})]})])
        style.configure(
            "Treeview", background=colors["field"], fieldbackground=colors["field"],
            bordercolor=colors["border"], lightcolor=colors["field"],
        )
        style.configure("Heading", padding=(_px(4), _px(3)))  # in line with the cells' text
        # Headings drawn as plain boxes: the theme tiles a small image across each one,
        # which makes every redraw of a list (each value typed) take much longer
        if "Plain.Treeheading.cell" not in style.element_names():
            style.element_create("Plain.Treeheading.cell", "from", "clam", "Treeheading.cell")
        style.layout("Heading", [
            ("Plain.Treeheading.cell", {"sticky": "nswe"}),
            ("Treeheading.border", {"sticky": "nswe", "children": [
                ("Treeheading.padding", {"sticky": "nswe", "children": [
                    ("Treeheading.image", {"side": "right", "sticky": ""}),
                    ("Treeheading.text", {"sticky": "we"})]})]}),
        ])
        rest, hovered, pressed = colors["heading"]
        style.configure(  # raised, with only the dark edge drawn: a line between columns
            "Heading", background=rest, bordercolor=colors["border"], lightcolor=rest,
            darkcolor=colors["border"], relief="raised", borderwidth=1,
        )
        style.map("Heading", background=[("pressed", pressed), ("active", hovered)])
        _button_style(root, colors)
        _chip_style(root, colors)
        try:
            _wide_elements(root, dark)
        except Exception:  # noqa: BLE001 - a different sv_ttk: keep its own (slower) look
            pass
        style.map(
            "Treeview", background=[("selected", colors["selected"])],
            foreground=[("selected", colors["text"])],
        )
    # Tick boxes: the same images are redrawn, so the lists using them follow
    if not hasattr(root, "checks"):
        import tkinter

        states = (UNCHECKED, CHECKED, PARTLY, BLOCKED)
        root.checks = {state: tkinter.PhotoImage(master=root) for state in states}
        root.heading_checks = {state: tkinter.PhotoImage(master=root) for state in states}
    size = _px(17)
    # Headings put an image on the right, so fill the heading to line up with the rows
    pad = (_px(CHECK_WIDTH) - 2 * _px(4) - size) // 2
    for state in root.checks:
        root.checks[state].configure(data=_check_png(state, size, colors))
        root.heading_checks[state].configure(data=_check_png(state, size, colors, pad))
    style.layout("Check.Treeview.Item", [("Treeitem.padding", {"sticky": "nswe", "children": [
        ("Treeitem.image", {"sticky": ""})]})])

    # The tree's own cells are too low for the theme's entry box
    style.layout("Cell.TEntry", [("Entry.padding", {"sticky": "nswe", "children": [
        ("Entry.textarea", {"sticky": "nswe"})]})])
    style.configure("Cell.TEntry", padding=(_px(3), 0))

    for update in root.on_theme:
        update(colors)
    _dark_title_bar(root, dark)
    return colors


def _dark_title_bar(window, dark):
    if sys.platform != "win32":
        return
    import ctypes
    from ctypes import wintypes

    try:
        window.update_idletasks()
        user32 = ctypes.windll.user32
        hwnd = wintypes.HWND(user32.GetParent(wintypes.HWND(window.winfo_id())))
        value = ctypes.c_int(int(dark))
        # 20 = DWMWA_USE_IMMERSIVE_DARK_MODE
        ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 20, ctypes.byref(value), 4)
        # Windows 10 only repaints the title bar when it changes between active and
        # inactive, so draw it as the other one and back (0x86 = WM_NCACTIVATE)
        active = int(user32.GetForegroundWindow() == hwnd.value)
        for state in (1 - active, active):
            user32.SendMessageW(hwnd, 0x86, wintypes.WPARAM(state), wintypes.LPARAM(0))
    except Exception:  # noqa: BLE001 - cosmetic only
        pass


@dataclass
class Page:
    frame: object
    action: object = None  # Enter key
    back: object = None  # Esc key
    drop: object = None  # called with the path of a file dropped on the window
    start: object = None  # fills the page before it is shown
    drop_many: bool = False  # drop is called with the list of the files dropped, any number
    # Called when the window is being closed: False keeps it open (e.g. the user chose
    # to stay and save their work)
    closing: object = None


def _plural(n, word):
    return f"{n:,} {word}{'' if n == 1 else 's'}"


def _one_line(text):
    return re.sub(r"\s+", " ", str(text)).strip()


def _two_lines(text):
    """Text of several words split into two lines of about the same length, for a narrow
    heading: 'Active Plano Facings HZ' -> 'Active Plano\\nFacings HZ'."""
    words = _one_line(text).split(" ")
    if len(words) < 2:
        return " ".join(words)
    best = min(
        range(1, len(words)),
        key=lambda n: max(len(" ".join(words[:n])), len(" ".join(words[n:]))),
    )
    return " ".join(words[:best]) + "\n" + " ".join(words[best:])


def _natural_key(text):
    """Sort key where numbers sort by value, so 'BREAK 9' comes before 'BREAK 24A'."""
    return [
        (0, int(part), "") if part.isdecimal() else (1, 0, part)
        for part in re.split(r"(\d+)", str(text).upper()) if part
    ]


def _link(label, command, style="Link"):
    """Make a ttk label clickable: hand cursor, underline on hover, command on click."""
    label.configure(style=f"{style}.TLabel", cursor="hand2")
    label.bind("<Enter>", lambda e: label.configure(style=f"{style}Hover.TLabel"))
    label.bind("<Leave>", lambda e: label.configure(style=f"{style}.TLabel"))
    label.bind("<Button-1>", lambda e: command())
    return label


def _empty_hint(tree, text):
    """Show text in the middle of a list while it has no rows. text() gives the text, or
    "" for none, so it can say why the list is empty."""
    from tkinter import ttk

    # A CanvasList isn't a widget itself: the message goes on its frame
    label = ttk.Label(getattr(tree, "frame", tree), style="Empty.TLabel", justify="center")

    def check():
        if tree.winfo_ismapped():
            message = "" if tree.get_children() else text()
            if message:
                label.configure(text=message)
                label.place(relx=0.5, rely=0.45, anchor="center")
            else:
                label.place_forget()
        tree.after(250, check)

    check()


def _read_busy(widget, read, path):
    """read(path) with the hourglass shown over the window if the file is big enough
    to take a while; showing it makes the window redraw, which a small file doesn't need."""
    try:
        if os.path.getsize(path) < 200_000:
            return read(path)
    except OSError:
        return read(path)
    root = widget.winfo_toplevel()
    try:
        root.tk_busy_hold()
        root.update_idletasks()  # show it now: the read keeps Tk from drawing
    except Exception:  # noqa: BLE001 - only the cursor
        return read(path)
    try:
        return read(path)
    finally:
        root.tk_busy_forget()


def _dark_switch(parent):
    """The dark mode switch. All of them share root.dark_var, so they stay in step.
    None when the modern theme isn't available (the Windows theme has no dark mode)."""
    from tkinter import ttk

    root = parent.winfo_toplevel()
    if not root.themed:
        return None

    def switch():
        root.dark = root.dark_var.get()
        apply_theme(root, root.dark)
        set_setting("dark", root.dark)

    return ttk.Checkbutton(
        parent, text="Dark mode", variable=root.dark_var, command=switch,
        style="Switch.TCheckbutton",
    )


def _page(parent, title, go_home, step=None, go_step=None):
    """A task page: header, body that takes the spare space. Returns (frame, body).

    go_step(i) goes to step i of BW_STEPS; earlier steps can be clicked to go back.
    """
    from tkinter import ttk

    frm = ttk.Frame(parent, padding=_px(16))
    frm.columnconfigure(0, weight=1)
    frm.rowconfigure(1, weight=1)
    bar = ttk.Frame(frm)
    bar.grid(row=0, column=0, sticky="ew", pady=(0, 12))
    ttk.Button(bar, text="⌂ Home", command=go_home).pack(side="left")
    ttk.Label(bar, text=title, style="PageTitle.TLabel").pack(side="left", padx=12)
    # Room for the dark mode switch, which sits over the top right corner of every page
    room = getattr(bar.winfo_toplevel(), "switch_width", 0)
    if room:
        ttk.Frame(bar, width=room).pack(side="right", padx=(24, 0))
    if step is not None:
        for i in reversed(range(len(BW_STEPS))):
            label = ttk.Label(
                bar, text=f"{i + 1}  {BW_STEPS[i]}",
                style="Step.TLabel" if i == step else "Hint.TLabel",
            )
            label.pack(side="right")
            if go_step and i < step:
                _link(label, lambda i=i: go_step(i))
            if i:
                ttk.Label(bar, text="→", style="Hint.TLabel").pack(side="right", padx=8)
    body = ttk.Frame(frm)
    body.grid(row=1, column=0, sticky="nsew")
    return frm, body


def _footer(frm, text, command, go_back=None):
    """Back button, and a main button that can be greyed out with the reason beside it.

    Returns (run, set_reason): run presses the main button if it is enabled and
    set_reason("") enables it.
    """
    from tkinter import ttk

    bar = ttk.Frame(frm)
    bar.grid(row=2, column=0, sticky="ew", pady=(14, 0))
    bar.columnconfigure(1, weight=1)
    if go_back:
        ttk.Button(bar, text="← Back", command=go_back).grid(row=0, column=0)
    reason_lbl = ttk.Label(bar, style="Hint.TLabel")
    reason_lbl.grid(row=0, column=1, sticky="e", padx=10)
    button = ttk.Button(
        bar, text=text, command=command, default="active", width=14, style="Accent.TButton"
    )
    button.grid(row=0, column=2)

    def set_reason(reason):
        reason_lbl.configure(text=reason)
        button.state(["disabled" if reason else "!disabled"])

    def run():
        if not button.instate(["disabled"]):
            command()

    return run, set_reason


def _search_trace(entry, refresh, delay=200):
    """A trace for a search box's variable that calls refresh(). While the user types in
    the box it waits for a pause of delay ms, so a word typed quickly filters the list
    once rather than once per letter (each refilling and redrawing the list), and the
    letters show at once. Changes made elsewhere (a file loaded, the ✕) refresh at once."""
    pending = {"id": None}

    def run():
        pending["id"] = None
        refresh()

    def changed(*_):
        if pending["id"] is not None:
            entry.after_cancel(pending["id"])
            pending["id"] = None
        try:
            typing = entry.focus_get() is entry
        except KeyError:  # focus in a widget Tk doesn't name, e.g. a list's popup
            typing = False
        if typing:
            pending["id"] = entry.after(delay, run)
        else:
            refresh()

    return changed


def _delete_menu(tree, delete):
    """Right-click a row for a menu that deletes it, or all the selected rows if it is
    one of them. delete() deletes the selected rows."""
    import tkinter as tk

    def popup(event):
        iid = tree.identify_row(event.y)
        if not iid or not iid.isdigit():  # not a heading, group or "… more rows" line
            return
        if iid not in tree.selection():
            tree.selection_set(iid)
        tree.focus(iid)
        rows = sum(1 for r in tree.selection() if r.isdigit())
        menu = tk.Menu(tree, tearoff=False)
        menu.add_command(
            label="Delete row" if rows == 1 else f"Delete {rows} rows", command=delete
        )
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()
        return "break"

    tree.bind("<Button-3>", popup, add="+")


def _tip_window(widget, text, x, y):
    """A small box of text at screen position x, y, kept on the screen. Destroy it to hide it."""
    import tkinter as tk

    colors = getattr(widget._root(), "colors", LIGHT)
    tip = tk.Toplevel(widget)
    tip.overrideredirect(True)
    tip.attributes("-topmost", True)
    tk.Label(
        tip, text=text, justify="left", font="TkDefaultFont", background=colors["field"],
        foreground=colors["text"], borderwidth=1, relief="solid", padx=_px(8), pady=_px(5),
    ).pack()
    tip.update_idletasks()
    x = min(x, tip.winfo_screenwidth() - tip.winfo_reqwidth() - _px(4))
    tip.geometry(f"+{max(x, 0)}+{y}")
    return tip


class CanvasList:
    """A list drawn on one Canvas, with the methods of a ttk.Treeview that the Order from
    export page uses, so it can stand in for one. A Treeview redraws slowly, and boxes
    laid over its cells as widgets of their own (coloured cells, buttons) more slowly
    still; on a Canvas all of it is drawn at once, so it scrolls smoothly.

    Only the heading row is a real Treeview, which keeps sorting by clicking a heading
    and resizing columns by dragging. The rows are drawn below it. Positions given and
    taken (bbox, identify_row ...) are in this widget, headings included, as a
    Treeview's are.

    badge_of(iid, column), if set, gives a (background, text) pair for a box over a
    cell, with a third colour for an alert icon after the text, or None. Set stepper to
    a column id with can_step(iid, direction) and on_step(iid, direction) for − and +
    buttons at the two ends of its cells (direction -1 or 1). note_of(iid, column), if
    set, gives a short note drawn small and grey after a cell's value, or None.
    row_button, if set, is a dict for a button at the left of one column's cells, before
    the value, in the rows it is wanted in: column (its id), text, shown(iid) (whether
    the row has one) and press(iid).
    """

    WHEEL_ROWS = 3  # rows scrolled by a notch of the mouse wheel
    INSET = 3  # around the boxes and buttons in a cell, in pixels at 100%

    def __init__(self, parent):
        import tkinter as tk
        from tkinter import ttk

        self.frame = ttk.Frame(parent)
        self.frame.columnconfigure(0, weight=1)
        self.frame.rowconfigure(1, weight=1)
        # The headings: a Treeview without rows
        self.header = ttk.Treeview(
            self.frame, show="headings", height=0, selectmode="none", takefocus=0
        )
        self.header.grid(row=0, column=0, sticky="ew")
        self.canvas = tk.Canvas(
            self.frame, highlightthickness=0, borderwidth=0, takefocus=1,
            xscrollincrement=1, yscrollincrement=1,
        )
        self.canvas.grid(row=1, column=0, sticky="nsew")
        self.canvas.tk.eval(  # draws a list of items in one call: much faster than one call each
            "proc ::canvas_list_draw {c items} {$c delete all; "
            "foreach item $items {$c create {*}$item}}"
        )
        self.order, self.position = [], {}  # iids in order; iid -> place in the list
        self.values, self.tags = {}, {}  # iid -> list of texts; iid -> tags
        self.tag_looks = {}  # tag -> {"background": ..., "foreground": ...}
        self.selected, self.focused, self.anchor = [], "", ""
        self.top = self.left = 0  # scrolled by, in pixels
        self.target = None  # where the mouse wheel is scrolling smoothly to
        self.gliding = None  # the timer of the next frame of that scrolling
        self.glide_at, self.glide_top = 0.0, 0.0  # when the last frame was; where, exactly
        self.scroll_commands = {"y": None, "x": None}
        self.last_view = {}
        self.badge_of = self.note_of = self.row_button = None
        self.note_font = None  # made when first needed
        self.stepper, self.can_step, self.on_step = None, None, None
        self.hover = None  # (iid, direction) of the button under the mouse
        self.icons, self.fits = {}, {}
        self.pending = None

        # Before the bindings the page makes, so a button click doesn't also select
        pre = f"CanvasList{id(self)}"
        self.canvas.bindtags((pre, *self.canvas.bindtags()))
        self.canvas.bind_class(pre, "<Button-1>", self._press)
        self.canvas.bind_class(pre, "<Motion>", self._motion)
        self.canvas.bind_class(pre, "<Leave>", lambda e: self._set_hover(None))
        for key, step in (("Up", -1), ("Down", 1), ("Prior", "page-"), ("Next", "page+"),
                          ("Home", "first"), ("End", "last")):
            self.canvas.bind_class(pre, f"<{key}>", lambda e, s=step: self._key(s, False))
            self.canvas.bind_class(pre, f"<Shift-{key}>", lambda e, s=step: self._key(s, True))
        self.canvas.bind("<MouseWheel>", self._wheel, add="+")
        self.canvas.bind("<Shift-MouseWheel>", lambda e: self._scroll_x(-e.delta // 2), add="+")
        self.header.bind("<MouseWheel>", self._wheel, add="+")
        self.canvas.bind("<Configure>", lambda e: self.redraw(), add="+")
        # Dragging a heading's edge resizes its column
        self.header.bind("<B1-Motion>", lambda e: self.redraw(), add="+")
        self.header.bind("<ButtonRelease-1>", lambda e: self.redraw(), add="+")

    # --- a widget's methods, passed to the frame it is in
    def grid(self, **kw):
        self.frame.grid(**kw)

    @property
    def master(self):
        return self.frame.master

    @property
    def tk(self):  # for Tk variables made with this as their master
        return self.frame.tk

    def __str__(self):
        return str(self.frame)

    def winfo_width(self):
        return self.canvas.winfo_width()

    def winfo_ismapped(self):
        return self.frame.winfo_ismapped()

    def winfo_toplevel(self):
        return self.frame.winfo_toplevel()

    def _root(self):
        return self.frame._root()

    def after(self, *args):
        return self.frame.after(*args)

    def after_idle(self, *args):
        return self.frame.after_idle(*args)

    def after_cancel(self, *args):
        return self.frame.after_cancel(*args)

    def update_idletasks(self):
        self.frame.update_idletasks()

    def focus_set(self):
        self.canvas.focus_set()

    def event_generate(self, *args, **kw):
        self.frame.event_generate(*args, **kw)

    def bind(self, sequence, func, add=None):
        """Changes of size and virtual events are the frame's; mouse and keys go to the
        rows and the headings, with y as if from the top of the headings."""
        if sequence.startswith("<<") or sequence in ("<Configure>", "<Unmap>", "<Map>"):
            return self.frame.bind(sequence, func, add)

        def from_rows(event):
            event.y += self.canvas.winfo_y()
            return func(event)

        self.canvas.bind(sequence, from_rows, add)
        self.header.bind(sequence, func, add)

    # --- the Treeview's own methods
    def heading(self, *args, **kw):
        return self.header.heading(*args, **kw)

    def column(self, column, option=None, **kw):
        result = self.header.column(column, option, **kw)
        if kw:
            self.redraw()
        return result

    def configure(self, **kw):
        for axis in ("y", "x"):
            if f"{axis}scrollcommand" in kw:
                self.scroll_commands[axis] = kw.pop(f"{axis}scrollcommand")
        if kw:
            self.header.configure(**kw)
            self.redraw()

    def cget(self, key):
        return self.header.cget(key)

    def __getitem__(self, key):
        return self.cget(key)

    def tag_configure(self, tag, **kw):
        self.tag_looks.setdefault(tag, {}).update(kw)
        self.redraw()

    def get_children(self, item=""):
        return tuple(self.order)

    def exists(self, iid):
        return iid in self.position

    def insert(self, parent, index, iid, values=(), tags=()):
        self.order.append(iid)
        self.position[iid] = len(self.order) - 1
        self.values[iid], self.tags[iid] = list(values), tuple(tags)
        self.redraw()
        return iid

    def delete(self, *iids):
        if not iids:
            return
        gone = set(iids)
        self.order = [i for i in self.order if i not in gone]
        self.position = {iid: n for n, iid in enumerate(self.order)}
        for iid in gone:
            self.values.pop(iid, None)
            self.tags.pop(iid, None)
        if self.focused in gone:
            self.focused = ""
        if any(i in gone for i in self.selected):
            self.selected = [i for i in self.selected if i not in gone]
            self.event_generate("<<TreeviewSelect>>", when="tail")
        self._clamp()
        self.redraw()

    def item(self, iid, option=None, values=None, tags=None):
        if option == "values":
            return tuple(self.values[iid])
        if option == "tags":
            return self.tags[iid]
        if values is not None:
            self.values[iid] = list(values)
        if tags is not None:
            self.tags[iid] = tuple(tags)
        self.redraw()

    def set(self, iid, column, value=None):
        n = self._column_index(column)
        if value is None:
            row = self.values[iid]
            return row[n] if n < len(row) else ""
        row = self.values[iid]
        row.extend([""] * (n + 1 - len(row)))
        row[n] = value
        self.redraw()

    def selection(self):
        return tuple(self.selected)

    def selection_set(self, items):
        items = [items] if isinstance(items, str) else list(items)
        items = [i for i in items if i in self.position]
        if items != self.selected:
            self.selected = items
            self.event_generate("<<TreeviewSelect>>", when="tail")
            self.redraw()

    def focus(self, iid=None):
        if iid is None:
            return self.focused
        self.focused = iid
        self.anchor = iid
        return None

    def see(self, iid):
        n = self.position.get(iid)
        if n is None:
            return
        self.target = None  # stop the wheel's scrolling
        rh, view = self.row_height(), self.canvas.winfo_height()
        if n * rh < self.top:
            self._scroll_to(n * rh)
        elif (n + 1) * rh > self.top + view:
            self._scroll_to((n + 1) * rh - view)

    def bbox(self, iid, column):
        n = self.position.get(iid)
        if n is None:
            return ""
        rh, view = self.row_height(), self.canvas.winfo_height()
        y = n * rh - self.top
        if y + rh <= 0 or y >= view:
            return ""
        place = self._column_places().get(column)
        if place is None:
            return ""
        x, width = place
        x -= self.left
        if x + width <= 0 or x >= self.canvas.winfo_width():
            return ""
        return x, y + self.canvas.winfo_y(), width, rh

    def identify_region(self, x, y):
        head = self.canvas.winfo_y()
        if y < head:
            return self.header.identify_region(x, y)
        return "cell" if self.identify_row(y) and x < self._total_width() - self.left else "nothing"

    def identify_column(self, x):
        return self.header.identify_column(x)

    def identify_row(self, y):
        y -= self.canvas.winfo_y()
        if y < 0:
            return ""
        n = int((y + self.top) // self.row_height())
        return self.order[n] if 0 <= n < len(self.order) else ""

    def yview(self, *args):
        """As a scrollbar's command, or with none, the part of the list in sight."""
        if not args:
            total = max(len(self.order) * self.row_height(), 1)
            view = self.canvas.winfo_height()
            return (self.top / total, min((self.top + view) / total, 1.0))
        self.target = None
        if args[0] == "moveto":
            self._scroll_to(float(args[1]) * len(self.order) * self.row_height())
        else:
            self.yview_scroll(int(args[1]), args[2])

    def yview_moveto(self, fraction):
        self.yview("moveto", fraction)

    def yview_scroll(self, number, what):
        self.target = None  # stop the wheel's scrolling
        rh = self.row_height()
        page = max(self.canvas.winfo_height() // rh - 1, 1)
        self._scroll_to(self.top + number * rh * (page if what.startswith("page") else 1))

    def xview(self, *args):
        total = max(self._total_width(), 1)
        if not args:
            return (self.left / total, min((self.left + self.canvas.winfo_width()) / total, 1.0))
        if args[0] == "moveto":
            self._scroll_x(float(args[1]) * total - self.left)
        else:
            step = self.canvas.winfo_width() if args[2].startswith("page") else _px(40)
            self._scroll_x(int(args[1]) * step)

    def xview_moveto(self, fraction):
        self.xview("moveto", fraction)

    # --- drawing
    def row_height(self):
        from tkinter import ttk

        return int(ttk.Style(self.frame).lookup("Treeview", "rowheight") or _px(28))

    def stepper_room(self):
        """The width the − and + buttons take from their column."""
        return 2 * self.row_height() + _px(self.INSET)

    def row_button_width(self):
        if self.row_button is None:
            return 0
        return self._measure(self.row_button["text"]) + 2 * _px(8)

    def row_button_room(self):
        """The width the row button takes from its column, the gap after it included."""
        return self.row_button_width() + _px(self.INSET) + _px(6)

    def icon_room(self):
        """The width an alert icon takes beside a value."""
        return self.row_height()

    @staticmethod
    def _column_index(column):
        return int(column[1:])  # the columns are named c0, c1 ...

    def _column_places(self):
        """column id -> (x, width), in the order shown, from the left of the list."""
        places, x = {}, 0
        shown = self.header["displaycolumns"]
        if tuple(shown) == ("#all",):
            shown = self.header["columns"]
        for column in shown:
            width = int(self.header.column(column, "width"))
            places[column] = (x, width)
            x += width
        return places

    def _total_width(self):
        return sum(w for _, w in self._column_places().values())

    def _clamp(self):
        most = max(len(self.order) * self.row_height() - self.canvas.winfo_height(), 0)
        self.top = int(min(max(self.top, 0), most))
        most_x = max(self._total_width() - self.canvas.winfo_width(), 0)
        self.left = int(min(max(self.left, 0), most_x))

    def _scroll_to(self, top):
        before = self.top
        self.top = top
        self._clamp()
        if self.top != before:
            self.draw_now()

    def _scroll_x(self, by):
        before = self.left
        self.left += by
        self._clamp()
        if self.left != before:
            self.header.xview_moveto(self.left / max(self._total_width(), 1))
            self.draw_now()

    GLIDE_TIME = 0.1  # seconds the wheel's scrolling takes to cover most of the way

    def _wheel(self, event):
        """Scroll smoothly to where the wheel points. Each notch moves the end point on,
        so spinning the wheel scrolls at an even speed rather than in bursts."""
        start = self.top if self.target is None else self.target
        target = start - event.delta / 120 * self.WHEEL_ROWS * self.row_height()
        most = max(len(self.order) * self.row_height() - self.canvas.winfo_height(), 0)
        self.target = min(max(target, 0), most)
        if self.target != self.top and self.gliding is None:  # one glide at a time
            self.glide_at, self.glide_top = time.perf_counter(), float(self.top)
            self.gliding = self.frame.after_idle(self._glide)
        return "break"

    def _glide(self):
        """One frame of the wheel's scrolling: the farther from the end point, the faster,
        by the time since the last frame, so it moves evenly however long frames take."""
        self.gliding = None
        if self.target is None:  # scrolled some other way meanwhile
            return
        now = time.perf_counter()
        elapsed, self.glide_at = now - self.glide_at, now
        gap = self.target - self.glide_top
        if abs(gap) < 1:
            self._scroll_to(self.target)
            self.target = None
            return
        self.glide_top += gap * (1 - math.exp(-elapsed / self.GLIDE_TIME))
        before = self.top
        self._scroll_to(round(self.glide_top))
        if self.top == before:  # not a whole pixel on yet: wait a little, don't spin
            self.gliding = self.frame.after(4, self._glide)
            return
        self.canvas.update_idletasks()  # show this frame before working out the next
        # The next frame as soon as the mouse has been seen to: a timer on Windows can
        # wait up to 16 ms more than asked, which shows as a stutter
        self.gliding = self.frame.after_idle(self._glide)

    def redraw(self):
        """Draw the rows again when Tk is next idle, after the changes being made."""
        if self.pending is None:
            self.pending = self.frame.after_idle(self.draw_now)

    def draw_now(self):
        if self.pending is not None:
            self.frame.after_cancel(self.pending)
            self.pending = None
        self._clamp()
        colors = getattr(self.frame._root(), "colors", LIGHT)
        self.canvas.configure(background=colors["field"])
        rh, view, width = self.row_height(), self.canvas.winfo_height(), self.canvas.winfo_width()
        places = [(c, x - self.left, w) for c, (x, w) in self._column_places().items()]
        places = [p for p in places if p[1] + p[2] > 0 and p[1] < width]
        right = self._total_width() - self.left
        anchors = {c: str(self.header.column(c, "anchor")) for c, _, _ in places}
        inset, pad = _px(self.INSET), _px(4)
        selected = set(self.selected)
        items = []
        first = self.top // rh
        for n in range(first, min(len(self.order), (self.top + view) // rh + 1)):
            iid = self.order[n]
            y = n * rh - self.top
            mid = y + rh / 2
            back, fore = None, colors["text"]
            for tag in self.tags.get(iid, ()):
                look = self.tag_looks.get(tag, {})
                back = look.get("background", back)
                fore = look.get("foreground", fore)
            if iid in selected:
                back = colors["selected"]
            if back:
                items.append(("rectangle", 0, y, right, y + rh, "-fill", back, "-width", 0))
            row = self.values[iid]
            for column, x, w in places:
                i = int(column[1:])
                text = row[i] if i < len(row) else ""
                color = fore
                left, room = x + pad, w - 2 * pad
                badge = self.badge_of(iid, column) if self.badge_of else None
                if isinstance(badge, str):  # a name in the theme's colours
                    badge = colors[badge]
                if badge:
                    items.append(("rectangle", x + inset, y + 1, x + w - inset, y + rh - 1,
                                  "-fill", badge[0], "-width", 0))
                    color = badge[1]
                if column == self.stepper and w >= 3 * rh:
                    size = rh - 2 * inset
                    for direction, bx in ((-1, x + inset), (1, x + w - inset - size)):
                        on = self.can_step(iid, direction)
                        fill, hovered, _, _, mark = colors["button" if on else "button_off"]
                        if on and self.hover == (iid, direction):
                            fill = hovered
                        items.append(("rectangle", bx, y + inset, bx + size, y + inset + size,
                                      "-fill", fill, "-width", 0))
                        items.append(("text", bx + size / 2, mid, "-text",
                                      "−" if direction < 0 else "+", "-fill", mark,
                                      "-font", ("Segoe UI", 11, "bold")))
                    left, room = x + rh, w - 2 * rh
                button = self.row_button
                if button and column == button["column"] and button["shown"](iid):
                    bw, bx = self.row_button_width(), x + inset
                    fill, hovered, _, _, mark = colors["button"]
                    if self.hover == (iid, "row"):
                        fill = hovered
                    items.append(("rectangle", bx, y + inset, bx + bw, y + rh - inset,
                                  "-fill", fill, "-width", 0))
                    items.append(("text", bx + bw / 2, mid, "-text", button["text"],
                                  "-fill", mark, "-font", "TkDefaultFont"))
                    left = bx + bw + _px(6)  # the value after it
                    room = x + w - pad - left
                icon = None
                if badge and len(badge) > 2 and text:
                    icon = self._icon(round(rh * 0.6), badge[2], badge[0])
                    room -= icon.width()
                if not text:
                    continue
                note = self.note_of(iid, column) if self.note_of else None
                if note and not icon:  # the value, then the note small and grey
                    width = self.note_room(note)
                    text = self._fit(text, room - width)
                    full = self._measure(text) + width
                    start = left + (room - full) / 2 if anchors.get(column) == "center" else left
                    items.append(("text", start, mid, "-text", text, "-anchor", "w",
                                  "-fill", color, "-font", "TkDefaultFont"))
                    items.append(("text", start + full, mid, "-text", note, "-anchor", "e",
                                  "-fill", colors["hint"], "-font", self._note_font()))
                    continue
                text = self._fit(text, room)
                anchor = anchors.get(column, "w")
                if anchor == "center":
                    tx, where = left + room / 2, "center"
                else:
                    tx, where = left, "w"
                if icon:  # the value and the icon together, centred
                    full = self._measure(text) + icon.width()
                    start = (left + room / 2 + icon.width() / 2 - full / 2) if anchor == "center" else left
                    items.append(("text", start, mid, "-text", text, "-anchor", "w",
                                  "-fill", color, "-font", "TkDefaultFont"))
                    items.append(("image", start + self._measure(text), mid,
                                  "-image", icon, "-anchor", "w"))
                    continue
                items.append(("text", tx, mid, "-text", text, "-anchor", where,
                              "-fill", color, "-font", "TkDefaultFont"))
        self.canvas.tk.call("::canvas_list_draw", self.canvas, tuple(items))
        self._tell_scrollbars()

    def _tell_scrollbars(self):
        for axis, view in (("y", self.yview()), ("x", self.xview())):
            command = self.scroll_commands[axis]
            if command and self.last_view.get(axis) != view:
                self.last_view[axis] = view
                command(*view)

    def _measure(self, text):
        from tkinter import font

        if text not in self.fits:
            self.fits[text] = font.nametofont("TkDefaultFont").measure(text)
        return self.fits[text]

    def _note_font(self):
        from tkinter import font

        if self.note_font is None:
            self.note_font = font.Font(root=self.canvas, family="Segoe UI", size=8)
        return self.note_font

    def note_room(self, text):
        """The width a note takes beside a value, the gap before it included."""
        return self._note_font().measure(text) + _px(6)

    def _fit(self, text, room):
        """text cut short with … to fit in room pixels, as needed."""
        if self._measure(text) <= room:
            return text
        key = (text, room)
        if key not in self.fits:
            low, high = 0, len(text)
            while low < high:  # the most characters that fit with the …
                mid = (low + high + 1) // 2
                if self._measure(text[:mid].rstrip() + "…") <= room:
                    low = mid
                else:
                    high = mid - 1
            self.fits[key] = text[:low].rstrip() + "…" if low else ""
        return self.fits[key]

    def _icon(self, size, circle, background):
        """An alert icon size pixels square, with room on its left to part it from the text."""
        import tkinter as tk

        key = (size, circle, background)
        if key not in self.icons:
            pixels = _solid(_alert_pixels(size, circle, "#ffffff"), background)
            gap = bytes.fromhex(background[1:] + "ff") * _px(6)
            self.icons[key] = tk.PhotoImage(
                master=self.canvas, data=_png(tuple(gap + row for row in pixels))
            )
        return self.icons[key]

    # --- the mouse and keys
    def _button_at(self, x, y):
        """The button at x, y on the canvas: (iid, -1 or 1) for − or +, (iid, "row") for
        the row button; None if there is none."""
        iid = self.identify_row(y + self.canvas.winfo_y())
        button = self.row_button
        if iid and button and button["shown"](iid):
            place = self._column_places().get(button["column"])
            if place is not None:
                bx = place[0] - self.left + _px(self.INSET)
                if bx <= x <= bx + self.row_button_width():
                    return iid, "row"
        if self.stepper is None:
            return None
        place = self._column_places().get(self.stepper)
        if not iid or place is None:
            return None
        left, w = place[0] - self.left, place[1]
        rh = self.row_height()
        if w < 3 * rh:
            return None
        inset = _px(self.INSET)
        size = rh - 2 * inset
        if left + inset <= x <= left + inset + size:
            return iid, -1
        if left + w - inset - size <= x <= left + w - inset:
            return iid, 1
        return None

    def _enabled(self, button):
        return button[1] == "row" or self.can_step(*button)

    def _set_hover(self, button):
        if button != self.hover:
            self.hover = button
            self.canvas.configure(cursor="hand2" if button and self._enabled(button) else "")
            self.redraw()

    def _motion(self, event):
        self._set_hover(self._button_at(event.x, event.y))

    def _press(self, event):
        """Click: press a button (− or +, the row button), or select the row the list's way
        (Ctrl adds or takes away a row, Shift selects from the last row clicked)."""
        self.canvas.focus_set()
        button = self._button_at(event.x, event.y)
        if button:
            if button[1] == "row":
                self.row_button["press"](button[0])
            elif self.can_step(*button):
                self.on_step(*button)
            return "break"
        iid = self.identify_row(event.y + self.canvas.winfo_y())
        if not iid:
            return None
        if event.state & 0x4:  # Ctrl
            chosen = [i for i in self.selected if i != iid]
            self.selection_set(chosen if iid in self.selected else [*self.selected, iid])
            self.focus(iid)
        elif event.state & 0x1 and self.anchor in self.position:  # Shift
            a, b = sorted((self.position[self.anchor], self.position[iid]))
            self.selection_set(self.order[a:b + 1])
            self.focused = iid
        return None

    def _key(self, step, extend):
        if not self.order:
            return "break"
        n = self.position.get(self.focused, -1)
        page = max(self.canvas.winfo_height() // self.row_height() - 1, 1)
        n = {"first": 0, "last": len(self.order) - 1, "page-": n - page, "page+": n + page}.get(
            step, n + step if isinstance(step, int) else n
        )
        iid = self.order[min(max(n, 0), len(self.order) - 1)]
        if extend and self.anchor in self.position:
            a, b = sorted((self.position[self.anchor], self.position[iid]))
            self.selection_set(self.order[a:b + 1])
            self.focused = iid
        else:
            self.selection_set(iid)
            self.focus(iid)
        self.see(iid)
        return "break"


def _scrollbar(widget, orient, row, column, on_scroll=None):
    """Scrollbar beside a widget in its parent's grid, hidden while there is nothing to scroll."""
    from tkinter import ttk

    vertical = orient == "vertical"
    bar = ttk.Scrollbar(
        widget.master, orient=orient, command=widget.yview if vertical else widget.xview
    )
    bar.grid(row=row, column=column, sticky="ns" if vertical else "ew")

    def scrolled(first, last):
        needed = not (float(first) <= 0 and float(last) >= 1)
        if needed != bool(bar.winfo_manager()):  # laying out again on each scroll is slow
            (bar.grid if needed else bar.grid_remove)()
        bar.set(first, last)
        if on_scroll:
            on_scroll()

    widget.configure(**{"yscrollcommand" if vertical else "xscrollcommand": scrolled})


def _show_end(entry):
    """Scroll an entry to the end, so a long path shows its file name."""
    entry.after_idle(entry.xview_moveto, 1.0)


def _path_entry(parent, var):
    """Entry showing a chosen path, which can be copied but not typed over.

    A read-only entry would do, but Windows draws those grey.
    """
    from tkinter import ttk

    entry = ttk.Entry(parent, textvariable=var, width=56, validate="key")
    entry.configure(validatecommand=(entry.register(lambda: False),))
    return entry


def _result_dialog(root, title, message, buttons=(), warn=False):
    """Popup with extra buttons, given as (label, command). Each button closes it."""
    import tkinter as tk
    from tkinter import ttk

    win = tk.Toplevel(root)
    win.withdraw()
    win.title(APP_NAME)
    win.transient(root)
    win.resizable(False, False)
    frm = ttk.Frame(win, padding=_px(20))
    frm.pack(fill="both", expand=True)
    ttk.Label(frm, text=title, style="DialogWarn.TLabel" if warn else "DialogOk.TLabel").pack(anchor="w")
    ttk.Label(frm, text=message, wraplength=_px(520), justify="left").pack(anchor="w", pady=(10, 16))
    bar = ttk.Frame(frm)
    bar.pack(anchor="e")

    def press(command=None):
        win.grab_release()
        win.destroy()
        if command:
            command()

    for label, command in buttons:
        ttk.Button(bar, text=label, command=lambda c=command: press(c)).pack(side="left", padx=(0, 8))
    close = ttk.Button(bar, text="Close", command=press, default="active", style="Accent.TButton")
    close.pack(side="left")

    def on_return(event):
        (event.widget if event.widget.winfo_class() == "TButton" else close).invoke()

    win.bind("<Return>", on_return)
    win.bind("<Escape>", lambda e: press())
    win.protocol("WM_DELETE_WINDOW", press)
    win.update_idletasks()
    x = root.winfo_rootx() + (root.winfo_width() - win.winfo_reqwidth()) // 2
    y = root.winfo_rooty() + (root.winfo_height() - win.winfo_reqheight()) // 3
    win.geometry(f"+{max(x, 0)}+{max(y, 0)}")
    win.deiconify()
    _dark_title_bar(win, root.dark)
    win.grab_set()
    close.focus_set()
    return win


def _section_preview(root, section):
    """Window listing a B&W section's items, read only. Several can be open at once."""
    import tkinter as tk
    from tkinter import font, ttk

    # Columns in the order they first appear, leaving out ones with nothing in them
    names = []
    for item in section.items:
        names += [n for n in item if n not in names]
    names = [n for n in names if any(str(i.get(n, "")).strip() for i in section.items)]

    win = tk.Toplevel(root)
    win.withdraw()
    win.title(f"{section.title} - {APP_NAME}")
    win.transient(root)
    frm = ttk.Frame(win, padding=_px(16))
    frm.pack(fill="both", expand=True)
    frm.columnconfigure(0, weight=1)
    frm.rowconfigure(3, weight=1)
    ttk.Label(frm, text=section.title, style="PageTitle.TLabel").grid(row=0, column=0, sticky="w")
    supplier = section_supplier(section)
    ttk.Label(
        frm, style="Hint.TLabel",
        text=(f"{section.category}  ·  " if section.category else "")
        + _plural(len(section.items), "item") + (f"  ·  Supplier: {supplier}" if supplier else ""),
    ).grid(row=1, column=0, sticky="w", pady=(2, 10))
    if section.notes:
        ttk.Label(
            frm, text="\n".join(section.notes), style="Hint.TLabel", wraplength=_px(700),
            justify="left",
        ).grid(row=2, column=0, sticky="w", pady=(0, 10))

    box = ttk.Frame(frm)
    box.grid(row=3, column=0, sticky="nsew")
    box.columnconfigure(0, weight=1)
    box.rowconfigure(0, weight=1)
    cols = [f"c{i}" for i in range(len(names))]
    tree = ttk.Treeview(box, columns=cols, show="headings", height=14, selectmode="extended")
    tree.grid(row=0, column=0, sticky="nsew")
    _scrollbar(tree, "vertical", 0, 1)
    _scrollbar(tree, "horizontal", 1, 0)
    rows = [[_one_line(item.get(n, "")) for n in names] for item in section.items]
    measure = font.nametofont("TkDefaultFont").measure
    for i, name in enumerate(names):
        widest = max([r[i] for r in rows], key=len, default="")
        width = max(measure(name), measure(widest)) + _px(24)
        numeric = all(_is_number(r[i]) for r in rows if r[i])
        tree.column(
            cols[i], width=min(max(width, _px(50)), _px(360)), minwidth=_px(30),
            stretch=False, anchor="e" if numeric else "w",
        )
        tree.heading(cols[i], text=name, anchor="w")
    for r in rows:
        tree.insert("", "end", values=r)

    close = ttk.Button(frm, text="Close", command=win.destroy, style="Accent.TButton")
    close.grid(row=4, column=0, sticky="e", pady=(12, 0))
    win.bind("<Escape>", lambda e: win.destroy())
    win.bind("<Return>", lambda e: win.destroy())

    win.update_idletasks()
    w = min(max(win.winfo_reqwidth(), _px(480)), round(root.winfo_screenwidth() * 0.9))
    h = min(win.winfo_reqheight(), round(root.winfo_screenheight() * 0.85))
    x = root.winfo_rootx() + (root.winfo_width() - w) // 2
    y = root.winfo_rooty() + (root.winfo_height() - h) // 3
    win.geometry(f"{w}x{h}+{max(x, 0)}+{max(y, 0)}")
    win.minsize(_px(360), _px(240))
    win.deiconify()
    _dark_title_bar(win, root.dark)
    tree.focus_set()
    return win


def _rules_dialog(root, on_saved=None):
    """Window to edit the B&W category rules. on_saved() is called after saving."""
    import tkinter as tk
    from tkinter import messagebox, ttk

    rules = bw_rules()
    data = [dict(c) for c in rules["categories"]]
    win = tk.Toplevel(root)
    win.withdraw()
    win.title(f"Category rules - {APP_NAME}")
    win.transient(root)
    frm = ttk.Frame(win, padding=_px(16))
    frm.pack(fill="both", expand=True)
    frm.columnconfigure(0, weight=1)
    frm.rowconfigure(2, weight=1)
    ttk.Label(frm, text="Category rules", style="PageTitle.TLabel").grid(row=0, column=0, sticky="w")
    ttk.Label(
        frm, style="Hint.TLabel", wraplength=_px(640), justify="left",
        text="Headings in the flight file with these names become categories, listed in "
        "this order. 'Tick by default' says which of their sections are ticked when a file "
        "is opened: click it to change it. Double-click a name, grade or section number to "
        "edit it. A grade is the letter after the section number (#48D is grade D); "
        "'Except sections' are numbers never ticked, e.g. 5.",
    ).grid(row=1, column=0, sticky="w", pady=(2, 10))

    box = ttk.Frame(frm)
    box.grid(row=2, column=0, sticky="nsew")
    box.columnconfigure(0, weight=1)
    box.rowconfigure(0, weight=1)
    cols = (
        ("name", "Category", 280, "w"), ("tick", "Tick by default", 150, "w"),
        ("grades", "Only grades", 100, "center"), ("except", "Except sections", 120, "center"),
    )
    tree = ttk.Treeview(
        box, columns=[c[0] for c in cols], show="headings", height=11, selectmode="browse"
    )
    for name, label, width, anchor in cols:
        tree.heading(name, text=label, anchor=anchor)
        tree.column(name, width=_px(width), anchor=anchor, stretch=name == "name")
    tree.grid(row=0, column=0, sticky="nsew")
    _scrollbar(tree, "vertical", 0, 1)
    TICK_ORDER = ("all", "grades", "none")

    def values(c):
        return (
            c["name"], "▸ " + BW_TICK_LABELS[c["tick"]],
            c["grades"] if c["tick"] == "grades" else "",
            c["except"] if c["tick"] != "none" else "",
        )

    def selected():
        row = tree.focus()
        return int(row) if row and tree.exists(row) else None

    def update_buttons(*_):
        i = selected()
        for button, ok in (
            (remove_btn, i is not None), (up_btn, bool(i)),
            (down_btn, i is not None and i < len(data) - 1),
        ):
            button.state(["!disabled" if ok else "disabled"])

    def redraw(select=None):
        tree.delete(*tree.get_children())
        for i, c in enumerate(data):
            tree.insert("", "end", iid=str(i), values=values(c))
        if select is not None and 0 <= select < len(data):
            tree.selection_set(str(select))
            tree.focus(str(select))
            tree.see(str(select))
        update_buttons()

    def edited(iid, col, text):
        if text is None or not tree.exists(iid):
            return True
        c = data[int(iid)]
        if col == "name":
            text = re.sub(r"\s+", " ", text).strip()
            if not text:
                return True
            if any(
                _category_key(o["name"]) == _category_key(text)
                for j, o in enumerate(data) if j != int(iid)
            ):
                messagebox.showerror(APP_NAME, f"'{text}' is already in the list.", parent=win)
                return True
        elif col == "grades":
            text = ", ".join(dict.fromkeys(re.findall(r"[A-Z]", text.upper())))
        elif col == "except":
            text = ", ".join(dict.fromkeys(str(int(n)) for n in re.findall(r"\d+", text)))
        c[col] = text
        tree.item(iid, values=values(c))
        return True

    editor = CellEditor(tree, edited)

    def column_at(x):
        column = tree.identify_column(x)
        return tree.column(column, "id") if column else None

    def edit(row, col):
        c = data[int(row)]
        if (col == "grades" and c["tick"] != "grades") or (col == "except" and c["tick"] == "none"):
            return
        editor.open(row, col, c[col])

    def on_click(event):
        row = tree.identify_row(event.y)
        if tree.identify_region(event.x, event.y) != "cell" or not row:
            return None
        editor.close()
        tree.selection_set(row)
        tree.focus(row)
        if column_at(event.x) == "tick":
            c = data[int(row)]
            c["tick"] = TICK_ORDER[(TICK_ORDER.index(c["tick"]) + 1) % len(TICK_ORDER)]
            tree.item(row, values=values(c))
            if c["tick"] == "grades" and not c["grades"]:
                edit(row, "grades")
            return "break"
        return None

    def on_double(event):
        row, col = tree.identify_row(event.y), column_at(event.x)
        if row and col and col != "tick":
            edit(row, col)
        return "break"

    tree.bind("<Button-1>", on_click)
    tree.bind("<Double-1>", on_double)
    tree.bind("<F2>", lambda e: selected() is not None and edit(tree.focus(), "name"))
    tree.bind("<<TreeviewSelect>>", update_buttons)

    btns = ttk.Frame(frm)
    btns.grid(row=3, column=0, sticky="w", pady=(6, 0))

    def add():
        editor.close()
        data.append({"name": "NEW CATEGORY", "tick": "all", "grades": "", "except": ""})
        redraw(len(data) - 1)
        edit(str(len(data) - 1), "name")

    def remove():
        i = selected()
        if i is not None:
            editor.close(False)
            del data[i]
            redraw(min(i, len(data) - 1))

    def move(step):
        i = selected()
        if i is None or not 0 <= i + step < len(data):
            return
        editor.close()
        data[i], data[i + step] = data[i + step], data[i]
        redraw(i + step)

    ttk.Button(btns, text="Add", command=add).pack(side="left")
    remove_btn = ttk.Button(btns, text="Remove", command=remove)
    remove_btn.pack(side="left", padx=(6, 0))
    up_btn = ttk.Button(btns, text="Move up", command=lambda: move(-1))
    up_btn.pack(side="left", padx=(6, 0))
    down_btn = ttk.Button(btns, text="Move down", command=lambda: move(1))
    down_btn.pack(side="left", padx=(6, 0))

    skip_row = ttk.Frame(frm)
    skip_row.grid(row=4, column=0, sticky="ew", pady=(14, 0))
    skip_row.columnconfigure(1, weight=1)
    ttk.Label(skip_row, text="Never tick sections whose title starts with:").grid(
        row=0, column=0, sticky="w"
    )
    skip_var = tk.StringVar(value=", ".join(rules["skip_titles"]))
    ttk.Entry(skip_row, textvariable=skip_var).grid(row=0, column=1, sticky="ew", padx=(6, 0))
    ttk.Label(skip_row, text="Separate several with commas.", style="Hint.TLabel").grid(
        row=1, column=1, sticky="w", padx=(6, 0)
    )

    def restore():
        editor.close(False)
        data[:] = copy.deepcopy(DEFAULT_BW_RULES["categories"])
        skip_var.set(", ".join(DEFAULT_BW_RULES["skip_titles"]))
        redraw()

    def close():
        win.grab_release()
        win.destroy()

    def save():
        editor.close()
        missing = [c["name"] for c in data if c["tick"] == "grades" and not c["grades"]]
        if missing:
            messagebox.showerror(
                APP_NAME, "Choose the grades to tick for:\n" + "\n".join(missing), parent=win
            )
            return
        set_setting("bw_rules", _clean_rules({
            "categories": data, "skip_titles": skip_var.get().split(","),
        }))
        close()
        if on_saved:
            on_saved()

    bar = ttk.Frame(frm)
    bar.grid(row=5, column=0, sticky="ew", pady=(16, 0))
    ttk.Button(bar, text="Restore defaults", command=restore).pack(side="left")
    ttk.Button(bar, text="Save", command=save, style="Accent.TButton").pack(side="right")
    ttk.Button(bar, text="Cancel", command=close).pack(side="right", padx=(0, 8))
    ttk.Label(
        bar, text="Saving reloads the open flight file.", style="Hint.TLabel"
    ).pack(side="right", padx=(0, 12))
    win.bind("<Escape>", lambda e: editor.entry is None and close())
    win.protocol("WM_DELETE_WINDOW", close)
    redraw(0 if data else None)
    win.update_idletasks()
    w, h = max(win.winfo_reqwidth(), _px(720)), win.winfo_reqheight()
    x = root.winfo_rootx() + (root.winfo_width() - w) // 2
    y = root.winfo_rooty() + (root.winfo_height() - h) // 3
    win.geometry(f"{w}x{h}+{max(x, 0)}+{max(y, 0)}")
    win.minsize(_px(560), _px(360))
    win.deiconify()
    _dark_title_bar(win, root.dark)
    win.grab_set()
    tree.focus_set()
    return win


class CellEditor:
    """Entry placed over a Treeview cell to change its value.

    on_done(iid, column, text) is called when it closes, with None as the text if the
    user cancelled. With on_move, Enter and Down apply the value and then call
    on_move(iid, column, 1), and Up calls on_move(iid, column, -1), so the caller can
    open the cell below or above; not if on_done returned False. on_type(iid, column,
    text) is called each time the text changes, before it is applied.
    """

    def __init__(self, tree, on_done, justify="left", on_move=None, on_type=None):
        self.tree, self.on_done, self.justify, self.on_move = tree, on_done, justify, on_move
        self.on_type = on_type
        self.entry = self.cell = self.box = None
        # A list made bigger or smaller (a message shown below it ...) leaves the cell
        # where it is: close only if it moved, as when a column is made wider
        tree.bind("<Configure>", lambda e: self._moved(), add="+")
        tree.bind("<Unmap>", lambda e: self.close(), add="+")

    def _moved(self):
        if self.entry is not None and self.tree.bbox(*self.cell) != self.box:
            self.close()

    def _place(self, entry, column, box):
        """Put the entry over a cell's box: between its − and + buttons, if it has them
        (a CanvasList's stepper column), so they can still be pressed while typing."""
        tree = self.tree
        x, y, w, h = box
        if column == getattr(tree, "stepper", None):
            rh = tree.row_height()
            if w >= 3 * rh:  # wide enough that the buttons are drawn
                x, w = x + rh, w - 2 * rh
        left = max(x, 0)
        entry.place(x=left, y=y, width=min(x + w, tree.winfo_width()) - left, height=h)

    def follow(self):
        """After the list scrolls: move the entry with its cell, or close it if the cell
        is out of sight."""
        if self.entry is None:
            return
        tree = self.tree
        box = tree.bbox(*self.cell)
        canvas = getattr(tree, "canvas", None)
        if box and canvas is not None:  # a CanvasList: not over its headings or past its end
            top = canvas.winfo_y()
            if box[1] < top or box[1] + box[3] > top + canvas.winfo_height():
                box = ""
        if not box or canvas is None:  # a Treeview: no telling where it went
            self.close()
            return
        if box != self.box:
            self._place(self.entry, self.cell[1], box)
            self.box = box

    def open(self, iid, column, text):
        import tkinter as tk

        tree = self.tree
        self.close()
        if not tree.exists(iid):
            return
        before = tree.yview()
        tree.see(iid)
        bbox = tree.bbox(iid, column)
        if not bbox or tree.yview() != before:
            # Scrolled to show it: lay the list out first. Not otherwise, as it redraws
            # the list, which makes typing a value and pressing Down feel slow.
            tree.update_idletasks()
            bbox = tree.bbox(iid, column)
        if not bbox:
            return  # scrolled out of sight sideways
        var = tk.StringVar(tree, value=text)
        # A coloured box with a thick accent border, so the cell being changed stands out
        colors = getattr(tree._root(), "colors", LIGHT)
        entry = tk.Entry(
            getattr(tree, "frame", tree), justify=self.justify, textvariable=var, relief="flat",
            borderwidth=0,
            font=("Segoe UI", 10, "bold"), background=colors["edit"],
            foreground=colors["text"], insertbackground=colors["text"],
            selectbackground=colors["selected"], selectforeground=colors["text"],
            highlightthickness=_px(2), highlightcolor=colors["step"],
            highlightbackground=colors["step"],
        )
        entry.var = var  # kept with the entry, which only holds its name
        entry.select_range(0, "end")
        if self.on_type:
            def typed(*_):
                if self.entry is entry:
                    self.on_type(iid, column, var.get().strip())

            var.trace_add("write", typed)
        self._place(entry, column, bbox)
        self.entry, self.cell, self.box = entry, (iid, column), bbox

        def done(apply):
            self.close(apply)
            tree.focus_set()
            return "break"

        def left_entry():
            # Only if the focus really moved to something else in this window
            if self.entry is entry and entry.focus_get() not in (None, entry):
                self.close()

        def move(step):
            cell = self.cell
            ok = self.close()
            tree.focus_set()
            if ok is not False:
                self.on_move(*cell, step)
            return "break"

        if self.on_move:
            entry.bind("<Return>", lambda e: move(1))
            entry.bind("<Down>", lambda e: move(1))
            entry.bind("<Up>", lambda e: move(-1))
        else:
            entry.bind("<Return>", lambda e: done(True))
        entry.bind("<Tab>", lambda e: done(True))
        # The wheel scrolls the list while typing; the entry moves with its cell (follow)
        target = getattr(tree, "canvas", tree)
        entry.bind("<MouseWheel>", lambda e: target.event_generate(
            "<MouseWheel>", delta=e.delta, x=0, y=0
        ) or "break")
        entry.bind("<Escape>", lambda e: done(False))
        entry.bind("<FocusOut>", lambda e: tree.after(50, left_entry))
        entry.focus_set()

    def close(self, apply=True):
        """Close the entry if it is open. Returns what on_done returned, else True."""
        if self.entry is None:
            return True
        entry, cell = self.entry, self.cell
        self.entry = None  # first: destroying the entry fires FocusOut
        text = entry.get().strip()
        entry.destroy()
        return self.on_done(*cell, text if apply else None)


class RowsTable:
    """Table of rows of text, whose values can be changed and rows deleted.

    .rows holds all the rows read; show() displays some of their rows and columns.
    on_change() is called after the user changes .rows, and should call show().
    on_pick(column number) is called when a column heading is clicked.
    Place .frame, and the frame made by buttons().
    """

    MAX_ROWS = 5000

    def __init__(self, parent, height, on_change, on_pick=None):
        from tkinter import font, ttk

        self.frame = ttk.Frame(parent)
        self.frame.columnconfigure(0, weight=1)
        self.frame.rowconfigure(0, weight=1)
        self.tree = ttk.Treeview(self.frame, show="headings", height=height, selectmode="extended")
        self.tree.grid(row=0, column=0, sticky="nsew")
        # An open entry doesn't scroll with the table, so close it
        _scrollbar(self.tree, "vertical", 0, 1, lambda: self.finish())
        _scrollbar(self.tree, "horizontal", 1, 0, lambda: self.finish())
        self.font = font.nametofont("TkDefaultFont")
        self.rows, self.headings, self.col_ids, self.all_ids = [], [], [], []
        self.shown = {}  # {row index: values displayed}
        self.undo_steps = []  # ("edit", row, column, old text) or ("delete", [(row, cells)])
        self.on_change, self.on_pick = on_change, on_pick
        self.delete_btn = self.undo_btn = None
        self.editor = CellEditor(self.tree, self._edited)
        self.tree.bind("<Button-1>", self._clicked, add="+")
        self.tree.bind("<Double-1>", self._double_clicked)
        self.tree.bind("<Delete>", lambda e: self.delete_selected())
        _delete_menu(self.tree, self.delete_selected)
        self.tree.bind("<Control-z>", lambda e: self.undo())
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._update_buttons())

    def buttons(self, parent):
        from tkinter import ttk

        frm = ttk.Frame(parent)
        self.delete_btn = ttk.Button(frm, text="Delete rows", command=self.delete_selected)
        self.delete_btn.pack(side="left")
        self.undo_btn = ttk.Button(frm, text="Undo", command=self.undo)
        self.undo_btn.pack(side="left", padx=(6, 0))
        self._update_buttons()
        return frm

    def _update_buttons(self):
        if self.delete_btn:
            self.delete_btn.state(["!disabled" if self._selected() else "disabled"])
            self.undo_btn.state(["!disabled" if self.undo_steps else "disabled"])

    def _selected(self):
        return [int(i) for i in self.tree.selection() if i.isdigit()]

    # --- display
    def load(self, rows):
        """Take new rows, forgetting earlier changes. Call show() afterwards."""
        self.editor.close(False)
        self.rows, self.undo_steps = [list(r) for r in rows], []

    def show(self, headings, row_ids, col_ids, marked=None, keep_place=False):
        """Show the given rows and columns (indexes into .rows) under the headings."""
        self.editor.close(False)
        tree = self.tree
        place = tree.yview()[0], tree.xview()[0], tree.selection()
        before, self.headings = (self.headings, self.col_ids, len(self.all_ids)), [
            _one_line(h) for h in headings
        ]
        headings, self.col_ids, self.all_ids = self.headings, list(col_ids), list(row_ids)
        old, shown = self.shown, {
            r: [_one_line(_cell(self.rows[r], c)) for c in self.col_ids]
            for r in row_ids[: self.MAX_ROWS]
        }
        self.shown = shown
        if keep_place and before == (headings, self.col_ids, len(row_ids)) and list(old) == list(shown):
            for r, values in shown.items():
                if values != old[r]:
                    tree.item(str(r), values=values)
            self.mark(marked)
            self._update_buttons()
            return
        tree.delete(*tree.get_children())
        tree.configure(columns=[f"c{i}" for i in range(len(headings))])
        first = list(shown.values())[:100]
        for i, text in enumerate(headings):
            widest = max([r[i] for r in first], key=len, default="")
            heading = f"✔ PLU: {text}" if self.on_pick else text
            width = max(self.font.measure(heading), self.font.measure(widest)) + _px(24)
            tree.column(
                f"c{i}", width=min(max(width, _px(50)), _px(300)), minwidth=_px(30),
                stretch=False, anchor="w",
            )
        self.mark(marked)
        for r, values in shown.items():
            tree.insert("", "end", iid=str(r), values=values)
        if headings and len(row_ids) > len(shown):
            tree.insert("", "end", values=[f"… and {len(row_ids) - len(shown):,} more rows"])
        if keep_place:
            tree.update_idletasks()
            tree.yview_moveto(place[0])
            tree.xview_moveto(place[1])
            tree.selection_set([i for i in place[2] if tree.exists(i)])
        self._update_buttons()

    def mark(self, column):
        """Show which column is the PLU column."""
        for i, text in enumerate(self.headings):
            if i == column:
                text = "✔ PLU" if text.upper() == TARGET_HEADER else f"✔ PLU: {text}"
            self.tree.heading(f"c{i}", text=text, anchor="w")

    # --- clicks
    def _clicked(self, event):
        self.finish()
        if self.on_pick and self.tree.identify_region(event.x, event.y) == "heading":
            column = int(self.tree.identify_column(event.x)[1:]) - 1
            if 0 <= column < len(self.headings):
                self.on_pick(column)

    def _double_clicked(self, event):
        tree = self.tree
        row = tree.identify_row(event.y)
        if tree.identify_region(event.x, event.y) != "cell" or not row.isdigit():
            return None
        column = int(tree.identify_column(event.x)[1:]) - 1
        text = _one_line(_cell(self.rows[int(row)], self.col_ids[column]))
        self.editor.open(row, f"c{column}", text)
        return "break"

    # --- changes
    def finish(self):
        """Apply the value being changed, if any."""
        self.editor.close()

    def _edited(self, iid, column, text):
        row, col = int(iid), self.col_ids[int(column[1:])]
        old = str(_cell(self.rows[row], col))
        if text is None or text == _one_line(old):
            return True
        self._put(row, col, text)
        self._changed(("edit", row, col, old))
        return True

    def _put(self, row, col, text):
        cells = self.rows[row]
        cells.extend([""] * (col + 1 - len(cells)))
        cells[col] = text

    def delete_selected(self):
        self.finish()
        ids = sorted(self._selected())
        if not ids:
            return
        removed = [(i, self.rows[i]) for i in ids]
        for i in reversed(ids):
            del self.rows[i]
        self.tree.selection_set(())
        self._changed(("delete", removed))

    def undo(self):
        self.editor.close(False)
        if not self.undo_steps:
            return
        kind, *step = self.undo_steps.pop()
        if kind == "edit":
            self._put(*step)
        else:
            for i, cells in step[0]:
                self.rows.insert(i, cells)
        self.tree.selection_set(())
        self._changed()

    def _changed(self, step=None):
        if step:
            self.undo_steps.append(step)
        self.on_change()
        self._update_buttons()


def _raw_table(rows):
    """What to show for rows without a recognised header row, as RowsTable.show arguments."""
    ids = [i for i, r in enumerate(rows) if any(str(c).strip() for c in r)]
    cols = range(max((len(rows[i]) for i in ids), default=0))
    return [f"Column {c + 1}" for c in cols], ids, cols


def _paste_box(parent, root, on_change, view, height=6, on_pick=None):
    """Box for cells pasted from Excel: a text box that turns into a table after pasting.

    on_change(edited) is called when the rows (table.rows) change; edited is True if a
    value was changed or rows deleted in the table. view() gives the RowsTable.show
    arguments. Returns (frame, table, focus).
    """
    import io
    import tkinter as tk
    from tkinter import messagebox, ttk

    info = tk.StringVar()
    box = ttk.Frame(parent)
    box.columnconfigure(0, weight=1)
    box.rowconfigure(1, weight=1)
    ttk.Label(
        box, text="Copy the cells in Excel, then click in the box below and press Ctrl+V."
    ).grid(row=0, column=0, sticky="w", pady=(0, 4))

    text_frame = ttk.Frame(box)
    text_frame.columnconfigure(0, weight=1)
    text_frame.rowconfigure(0, weight=1)
    txt = tk.Text(
        text_frame, height=height, width=60, wrap="none", undo=True, relief="solid", borderwidth=1
    )
    txt.grid(row=0, column=0, sticky="nsew")
    _scrollbar(txt, "vertical", 0, 1)
    root.on_theme.append(lambda colors: txt.configure(
        background=colors["field"], foreground=colors["text"], insertbackground=colors["text"]
    ))
    table = RowsTable(box, height, lambda: table_changed(), on_pick)
    for w in (text_frame, table.frame):
        w.grid(row=1, column=0, sticky="nsew")
    table.frame.grid_remove()
    # table: whether the table is showing; text: the text that table.rows matches
    state = {"table": False, "text": ""}

    foot = ttk.Frame(box)
    foot.grid(row=2, column=0, sticky="ew", pady=(4, 0))
    foot.columnconfigure(0, weight=1)
    ttk.Label(foot, textvariable=info, style="Hint.TLabel").grid(row=0, column=0, sticky="w")

    def get_text():
        return txt.get("1.0", "end-1c")

    def update_info():
        n = sum(1 for r in table.rows if any(c.strip() for c in r))
        text = f"{_plural(n, 'row')} pasted" if n else ""
        if n and state["table"]:
            text += ". Double-click a value to change it."
        info.set(text)
        toggle_btn.state(["!disabled" if get_text().strip() else "disabled"])

    def focus():
        (table.tree if state["table"] else txt).focus_set()

    def read_text():
        """Take the rows from the text, if it is different from the rows held."""
        text = get_text()
        if text == state["text"]:
            return
        state["text"] = text
        try:
            table.load(parse_pasted(text))
        except csv.Error:
            table.load([])
        on_change(False)
        if state["table"]:
            table.show(*view())

    def table_changed():
        """A value was changed or rows were deleted: rewrite the text to match."""
        out = io.StringIO()
        csv.writer(out, delimiter="\t", lineterminator="\n").writerows(table.rows)
        state["text"] = out.getvalue()
        txt.delete("1.0", "end")
        txt.insert("1.0", state["text"])
        on_change(True)
        table.show(*view(), keep_place=True)
        update_info()

    def show_table(on):
        table.finish()
        read_text()
        on = on and bool(get_text().strip())
        state["table"] = on
        (text_frame if on else table.frame).grid_remove()
        (table.frame if on else text_frame).grid()
        (table_btns.grid if on else table_btns.grid_remove)()
        toggle_btn.configure(text="Edit as text" if on else "Show as table")
        if on:
            table.show(*view())
        update_info()
        focus()

    def paste_clipboard(_=None):
        try:
            data = root.clipboard_get()
        except tk.TclError:
            messagebox.showerror(APP_NAME, "The clipboard is empty.\nCopy the cells in Excel first.")
            return
        table.editor.close(False)
        txt.delete("1.0", "end")
        txt.insert("1.0", data)
        show_table(True)

    def clear():
        table.editor.close(False)
        txt.delete("1.0", "end")
        show_table(False)

    table_btns = table.buttons(foot)
    table_btns.grid(row=0, column=1, padx=(0, 12))
    table_btns.grid_remove()
    toggle_btn = ttk.Button(
        foot, text="Show as table", command=lambda: show_table(not state["table"])
    )
    toggle_btn.grid(row=0, column=2)
    toggle_btn.state(["disabled"])
    ttk.Button(foot, text="Paste", command=paste_clipboard).grid(row=0, column=3, padx=(6, 0))
    ttk.Button(foot, text="Clear", command=clear).grid(row=0, column=4, padx=(6, 0))

    def modified(_=None):
        if not txt.edit_modified():
            return  # fired by the reset below
        txt.edit_modified(False)
        read_text()
        update_info()

    txt.bind("<<Modified>>", modified)
    txt.bind("<<Paste>>", lambda e: txt.after_idle(show_table, True))
    table.tree.bind("<<Paste>>", paste_clipboard)
    return box, table, focus


def build_home_page(parent, root, open_page):
    import tkinter as tk
    from tkinter import ttk

    page_frm = ttk.Frame(parent, padding=_px(24))
    frm = ttk.Frame(page_frm)
    frm.pack(expand=True)  # centred
    ttk.Label(frm, text=APP_NAME, style="AppTitle.TLabel").pack(anchor="w")
    ttk.Label(frm, text="What would you like to do?").pack(anchor="w", pady=(2, 16))

    for page, label, blurb in (
        ("plu", "Generate PLU file",
         "Turn an Excel/CSV file or pasted cells into a PLU, QTY CSV."),
        ("bw", "Process B&W Flight",
         "Work out what to order for a B&W flight from a stock report."),
        ("remove", "Remove PLUs",
         "Take out the PLUs in one Excel/CSV file from another; save as CSV or XLSX."),
        ("tickets", "Catalogue tickets",
         "Split a catalogue file into tickets to print and items to remove, using an export's SOH."),
        ("export", "Order from export",
         "Check and change the order quantities of an exported order, with days on hand."),
    ):
        ttk.Button(frm, text=label, style="Big.TButton", command=lambda p=page: open_page(p)).pack(
            fill="x", pady=(8, 0)
        )
        ttk.Label(frm, text=blurb, style="Hint.TLabel").pack(anchor="w", pady=(2, 4))
    ttk.Label(page_frm, text=f"Version {APP_VERSION}", style="Hint.TLabel").place(
        relx=0, rely=1, anchor="sw"
    )
    return Page(page_frm)


def build_plu_page(parent, root, go_home):
    import subprocess
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    frm, body = _page(parent, "Generate PLU file", go_home)
    body.columnconfigure(1, weight=1)
    body.rowconfigure(2, weight=1)  # the preview takes the spare height

    mode = tk.StringVar(value="file")  # "file" or "paste"
    in_var = tk.StringVar()
    out_var = tk.StringVar()
    has_header = tk.BooleanVar(value=False)
    plu_var = tk.StringVar()
    qty_var = tk.StringVar(value="1")
    # For each input: the columns [(index, label)] and rows below the header [(row index,
    # row)] found, and the index of the PLU column (None: not chosen)
    # header: whether it has a header row; detected: whether a PLU heading was found
    sources = {
        m: {"columns": [], "body": [], "plu": None, "header": False, "detected": False}
        for m in ("file", "paste")
    }
    # path: the file the preview shows; stamp: its version; error: why it couldn't be read
    preview = {"path": "", "stamp": None, "error": "", "timer": None}

    def auto_output():
        """The output path suggested for the current input ('' if there isn't one)."""
        if mode.get() == "file" and in_var.get().strip():
            return os.path.normpath(default_output_path(in_var.get().strip()))
        return ""

    # --- input source switch
    ttk.Label(body, text="Input:").grid(row=1, column=0, sticky="w")
    src_row = ttk.Frame(body)
    src_row.grid(row=1, column=1, columnspan=2, sticky="w", padx=6)

    # --- PLU column
    def table_of(which):
        return file_rows if which == "file" else paste_rows

    def find_columns(which, keep_plu=False):
        """Work out an input's columns, going back to the assumed PLU column."""
        src, chosen = sources[which], sources[which]["plu"]
        src["columns"], src["body"], src["plu"] = plu_table(table_of(which).rows, src["header"])
        if keep_plu and any(i == chosen for i, _ in src["columns"]):
            src["plu"] = chosen

    def view(which):
        """The preview of an input, as RowsTable.show arguments."""
        src = sources[which]
        return (
            [label for _, label in src["columns"]], [i for i, _ in src["body"]],
            [i for i, _ in src["columns"]], plu_position(which),
        )

    def plu_position(which):
        """Where the PLU column is among the columns shown."""
        src = sources[which]
        return next((n for n, (i, _) in enumerate(src["columns"]) if i == src["plu"]), None)

    def pick(position):
        """Make a column of the current preview the PLU column."""
        src = sources[mode.get()]
        src["plu"] = src["columns"][position][0]
        show_plu()

    def show_plu():
        """Update the options, the mark in the preview and the Convert button."""
        which = mode.get()
        has_header.set(sources[which]["header"])
        header_info.configure(text="PLU heading found" if sources[which]["detected"] else "")
        labels = [label for _, label in sources[which]["columns"]]
        position = plu_position(which)
        plu_box.configure(values=labels, state="readonly" if labels else "disabled")
        plu_var.set("" if position is None else labels[position])
        table_of(which).mark(position)
        update_ready()

    # --- file input
    file_box = ttk.Frame(body)
    file_box.columnconfigure(1, weight=1)
    file_box.rowconfigure(1, weight=1)

    def use_file(path):
        mode.set("file")
        in_var.set(os.path.normpath(path))
        out_var.set(auto_output())
        load_preview()
        switch_mode()

    def browse_input():
        path = filedialog.askopenfilename(
            title="Select an Excel or CSV file", filetypes=FILE_TYPES,
            initialdir=remembered_dir("dir_plu"),
        )
        if path:
            set_setting("dir_plu", os.path.dirname(os.path.abspath(path)))
            use_file(path)

    ttk.Label(file_box, text="Input file:").grid(row=0, column=0, sticky="w")
    in_entry = ttk.Entry(file_box, textvariable=in_var, width=48)
    in_entry.grid(row=0, column=1, sticky="ew", padx=6)
    ttk.Button(file_box, text="Browse…", command=browse_input).grid(row=0, column=2)
    file_rows = RowsTable(file_box, 6, lambda: file_edited(), pick)
    _empty_hint(file_rows.tree, lambda: "" if in_var.get().strip() else
                "Choose a file with Browse…, or drop it onto this window.")
    file_rows.frame.grid(row=1, column=0, columnspan=3, sticky="nsew", pady=(8, 0))
    file_foot = ttk.Frame(file_box)
    file_foot.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(4, 0))
    file_foot.columnconfigure(0, weight=1)
    file_info = ttk.Label(file_foot)
    file_info.grid(row=0, column=0, sticky="w")
    file_rows.buttons(file_foot).grid(row=0, column=1)

    def show_file_info():
        text, style = preview["error"], "Warn.TLabel"
        if not text:
            style = "Hint.TLabel"
            if os.path.isfile(preview["path"]):
                text = (
                    f"{_plural(len(file_rows.rows), 'row')} in the preview. "
                    "Double-click a value to change it (the file itself isn't changed)."
                )
            elif root.can_drop:
                text = "You can also drop a file onto this window."
        file_info.configure(text=text, style=style)

    def file_stamp(path):
        try:
            info = os.stat(path)
        except OSError:
            return None
        return info.st_mtime_ns, info.st_size

    def file_edited():
        find_columns("file", keep_plu=True)
        file_rows.show(*view("file"), keep_place=True)
        show_file_info()
        show_plu()

    def load_preview():
        """Read the chosen file and show its rows."""
        if preview["timer"]:
            root.after_cancel(preview["timer"])
        path = in_var.get().strip()
        rows, error, stamp = [], "", file_stamp(path)
        if os.path.isfile(path):
            try:
                rows = [r for r in _read_busy(root, read_rows, path) if any(str(c).strip() for c in r)]
            except PermissionError:
                error = "Could not open the file. Is it open in Excel?"
            except Exception as e:  # noqa: BLE001
                error = f"Could not read the file: {_one_line(e)}"
        preview.update(path=path, stamp=stamp, error=error, timer=None)
        file_rows.load(rows)
        sources["file"]["header"] = sources["file"]["detected"] = has_plu_header(rows)
        find_columns("file")
        file_rows.show(*view("file"))
        show_file_info()
        show_plu()

    def input_changed(*_):
        # Wait for a pause in typing before reading the file
        if preview["timer"]:
            root.after_cancel(preview["timer"])
        preview["timer"] = root.after(250, load_preview)
        update_ready()

    # --- paste input
    def on_paste_change(edited):
        src, found = sources["paste"], has_plu_header(paste_rows.rows)
        if not edited and found != src["detected"]:  # otherwise keep the user's choice
            src["header"] = src["detected"] = found
        find_columns("paste", keep_plu=edited)
        show_plu()

    paste_box, paste_rows, focus_paste = _paste_box(
        body, root, on_paste_change, lambda: view("paste"), on_pick=pick
    )

    def switch_mode():
        if mode.get() == "file":
            paste_box.grid_remove()
            file_box.grid()
            if not out_var.get().strip():
                out_var.set(auto_output())
        else:
            file_box.grid_remove()
            paste_box.grid()
            # A path suggested from the input file doesn't apply to pasted data
            if in_var.get().strip() and out_var.get().strip() == os.path.normpath(
                default_output_path(in_var.get().strip())
            ):
                out_var.set("")
            focus_paste()
        show_plu()

    for value, label in (("file", "Select file"), ("paste", "Paste from Excel")):
        ttk.Radiobutton(
            src_row, text=label, value=value, variable=mode, command=switch_mode
        ).pack(side="left", padx=(0, 12))

    for box in (file_box, paste_box):
        box.grid(row=2, column=0, columnspan=3, sticky="nsew", pady=(10, 0))

    # --- options
    def header_changed():
        which = mode.get()
        table_of(which).finish()
        sources[which]["header"] = has_header.get()
        find_columns(which)
        table_of(which).show(*view(which))
        show_plu()

    header_row = ttk.Frame(body)
    header_row.grid(row=3, column=0, columnspan=3, sticky="w", pady=(10, 0))
    ttk.Checkbutton(
        header_row, text="Data has a header row", variable=has_header, command=header_changed
    ).pack(side="left")
    header_info = ttk.Label(header_row, style="Hint.TLabel")
    header_info.pack(side="left", padx=8)
    ttk.Label(body, text="PLU column:").grid(row=4, column=0, sticky="w", pady=(8, 0))
    plu_row = ttk.Frame(body)
    plu_row.grid(row=4, column=1, columnspan=2, sticky="w", padx=6, pady=(8, 0))
    plu_box = ttk.Combobox(plu_row, textvariable=plu_var, state="disabled", width=30, height=15)
    plu_box.pack(side="left")
    plu_box.bind("<<ComboboxSelected>>", lambda e: pick(plu_box.current()))
    ttk.Label(plu_row, text="or click a column heading in the preview", style="Hint.TLabel").pack(
        side="left", padx=8
    )
    ttk.Label(body, text="QTY:").grid(row=5, column=0, sticky="w", pady=(8, 0))
    qty_row = ttk.Frame(body)
    qty_row.grid(row=5, column=1, columnspan=2, sticky="w", padx=6, pady=(8, 0))
    ttk.Spinbox(qty_row, textvariable=qty_var, from_=1, to=99999, increment=1, width=8).pack(
        side="left"
    )
    ttk.Label(qty_row, text="used for every PLU", style="Hint.TLabel").pack(side="left", padx=8)

    ttk.Separator(body).grid(row=6, column=0, columnspan=3, sticky="ew", pady=12)

    # --- output file
    def browse_output():
        current = out_var.get().strip() or auto_output() or "pasted_PLU.csv"
        path = filedialog.asksaveasfilename(
            title="Save output CSV as",
            initialdir=os.path.dirname(current) or None,
            initialfile=os.path.basename(current),
            defaultextension=".csv",
            filetypes=[("CSV", "*.csv")],
        )
        if path:
            out_var.set(os.path.normpath(path))
        return bool(path)

    out_row = ttk.Frame(body)
    out_row.grid(row=7, column=0, columnspan=3, sticky="ew")
    out_row.columnconfigure(1, weight=1)
    ttk.Label(out_row, text="Output file:").grid(row=0, column=0, sticky="w")
    out_entry = ttk.Entry(out_row, textvariable=out_var, width=48)
    out_entry.grid(row=0, column=1, sticky="ew", padx=6)
    ttk.Button(out_row, text="Save as…", command=browse_output).grid(row=0, column=2)

    # When a path is filled in for the user, keep the file name (end of a long path) visible
    for var, entry in ((in_var, in_entry), (out_var, out_entry)):
        var.trace_add(
            "write", lambda *_, e=entry: None if e.focus_get() is e else _show_end(e)
        )

    # --- action + result
    def convert():
        table = table_of(mode.get())
        table.finish()
        if update_ready():
            return  # the value just changed left nothing to convert
        qty = qty_var.get().strip()
        pasting = mode.get() == "paste"
        src = in_var.get().strip()
        if not pasting and file_stamp(src) != preview["stamp"]:
            if messagebox.askyesno(
                APP_NAME,
                "The file has changed since it was opened here.\nLoad it again"
                + (" (the changes you made in the preview will be lost)" if table.undo_steps else "")
                + "?\n\nChoose No to convert what the preview shows.",
            ):
                load_preview()
                return
        plu_col = sources[mode.get()]["plu"]

        out = out_var.get().strip()
        confirmed = False
        if not out:
            if pasting:
                # No input file to put the output next to: ask where to save.
                # (The Save dialog asks about replacing an existing file itself.)
                if not browse_output():
                    return
                out = out_var.get().strip()
                confirmed = True
            else:
                out = auto_output()
                out_var.set(out)

        if not pasting and os.path.abspath(out) == os.path.abspath(src):
            messagebox.showerror(APP_NAME, "The output file can't be the same as the input file.")
            return
        if not confirmed and os.path.exists(out) and not messagebox.askyesno(
            APP_NAME, f"{os.path.basename(out)} already exists.\nReplace it?"
        ):
            return

        try:
            n, skipped = extract_rows(
                table.rows, out, sources[mode.get()]["header"], qty, plu_col,
                source="pasted data" if pasting else "file",
            )
        except ExtractError as e:
            messagebox.showerror(APP_NAME, str(e))
            return
        except PermissionError:
            messagebox.showerror(APP_NAME, "Could not write the output file.\nIs it open in Excel?")
            return
        except Exception as e:  # noqa: BLE001
            messagebox.showerror(APP_NAME, f"Unexpected error:\n{e}")
            return
        message = out
        if skipped:
            message += f"\n\n{_plural(skipped, 'row')} without a PLU left out."
        _result_dialog(
            root, f"File generated with {_plural(n, 'PLU')}", message,
            [("Open folder", lambda: subprocess.Popen(["explorer", "/select,", out]))],
        )

    run, set_reason = _footer(frm, "Convert", convert)

    def update_ready(*_):
        src = in_var.get().strip()
        reason = ""
        if mode.get() == "paste":
            if not sources["paste"]["columns"]:
                reason = "Paste the cells from Excel"
        elif not src:
            reason = "Choose an input file"
        elif not os.path.isfile(src):
            reason = "Input file not found"
        elif preview["path"] != src:
            reason = "Reading the file…"
        elif preview["error"]:
            reason = "The file could not be read"
        elif not sources["file"]["columns"]:
            reason = "There are no rows"
        if not reason and sources[mode.get()]["plu"] is None:
            reason = "Choose the PLU column"
        if not reason:
            try:
                if not math.isfinite(float(qty_var.get().strip())):
                    raise ValueError
            except ValueError:
                reason = "QTY must be a number"
        set_reason(reason)
        return reason

    in_var.trace_add("write", input_changed)
    qty_var.trace_add("write", update_ready)
    load_preview()
    switch_mode()
    return Page(frm, run, go_home, use_file)


def build_remove_page(parent, root, go_home):
    """Remove the PLUs in one file from another and save what is left as CSV or XLSX."""
    import subprocess
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    frm, body = _page(parent, "Remove PLUs", go_home)
    body.columnconfigure(0, weight=1)
    body.rowconfigure(0, weight=1)
    body.rowconfigure(1, weight=1)

    def file_stamp(path):
        try:
            info = os.stat(path)
        except OSError:
            return None
        return info.st_mtime_ns, info.st_size

    def make_input(row, title, name):
        """A file input with a preview, header option and PLU column choice."""
        # columns/body/plu: as in plu_table; header: has a header row; detected: a
        # PLU heading was found; path/stamp/error: the file the preview shows
        st = {
            "columns": [], "body": [], "plu": None, "header": False, "detected": False,
            "path": "", "stamp": None, "error": "", "timer": None, "name": name,
        }
        var, header_var, plu_var = tk.StringVar(), tk.BooleanVar(), tk.StringVar()
        box = ttk.Labelframe(body, text=title, padding=_px(8))
        box.grid(row=row, column=0, sticky="nsew", pady=(0 if row == 0 else 10, 0))
        box.columnconfigure(1, weight=1)
        box.rowconfigure(1, weight=1)

        def browse():
            path = filedialog.askopenfilename(
                title=f"Select the {name}", filetypes=FILE_TYPES,
                initialdir=remembered_dir("dir_remove"),
            )
            if path:
                set_setting("dir_remove", os.path.dirname(os.path.abspath(path)))
                var.set(os.path.normpath(path))
                load()

        ttk.Label(box, text="File:").grid(row=0, column=0, sticky="w")
        entry = ttk.Entry(box, textvariable=var, width=30)
        entry.grid(row=0, column=1, sticky="ew", padx=6)
        ttk.Button(box, text="Browse…", command=browse).grid(row=0, column=2)
        opts = ttk.Frame(box)
        opts.grid(row=0, column=3, sticky="e", padx=(16, 0))
        ttk.Checkbutton(
            opts, text="Has a header row", variable=header_var, command=lambda: header_changed()
        ).pack(side="left")
        ttk.Label(opts, text="PLU column:").pack(side="left", padx=(16, 6))
        plu_box = ttk.Combobox(opts, textvariable=plu_var, state="disabled", width=22, height=15)
        plu_box.pack(side="left")
        plu_box.bind("<<ComboboxSelected>>", lambda e: pick(plu_box.current()))

        table = RowsTable(box, 4, lambda: edited(), lambda p: pick(p))
        table.frame.grid(row=1, column=0, columnspan=4, sticky="nsew", pady=(6, 0))
        foot = ttk.Frame(box)
        foot.grid(row=2, column=0, columnspan=4, sticky="ew", pady=(4, 0))
        foot.columnconfigure(0, weight=1)
        info = ttk.Label(foot)
        info.grid(row=0, column=0, sticky="w")
        table.buttons(foot).grid(row=0, column=1)

        def find_columns(keep_plu=False):
            chosen = st["plu"]
            st["columns"], st["body"], st["plu"] = plu_table(table.rows, st["header"])
            if keep_plu and any(i == chosen for i, _ in st["columns"]):
                st["plu"] = chosen

        def position():
            return next((n for n, (i, _) in enumerate(st["columns"]) if i == st["plu"]), None)

        def view():
            return (
                [label for _, label in st["columns"]], [i for i, _ in st["body"]],
                [i for i, _ in st["columns"]], position(),
            )

        def show_plu():
            header_var.set(st["header"])
            labels = [label for _, label in st["columns"]]
            pos = position()
            plu_box.configure(values=labels, state="readonly" if labels else "disabled")
            plu_var.set("" if pos is None else labels[pos])
            table.mark(pos)
            text, style = st["error"], "Warn.TLabel"
            if not text:
                style = "Hint.TLabel"
                if os.path.isfile(st["path"]):
                    text = f"{_plural(len(st['body']), 'row')}"
                    if st["detected"]:
                        text += ", PLU heading found"
                    text += ". Click a column heading to make it the PLU column, double-click a value to change it."
                elif root.can_drop and row == 0:
                    text = "You can also drop files onto this window."
            info.configure(text=text, style=style)
            update_ready()

        def pick(pos):
            st["plu"] = st["columns"][pos][0]
            show_plu()

        def edited():
            find_columns(keep_plu=True)
            table.show(*view(), keep_place=True)
            show_plu()

        def header_changed():
            table.finish()
            st["header"] = header_var.get()
            find_columns()
            table.show(*view())
            show_plu()

        def load():
            if st["timer"]:
                root.after_cancel(st["timer"])
            path = var.get().strip()
            rows, error, stamp = [], "", file_stamp(path)
            if os.path.isfile(path):
                try:
                    rows = [r for r in _read_busy(root, read_rows, path) if any(str(c).strip() for c in r)]
                except PermissionError:
                    error = "Could not open the file. Is it open in Excel?"
                except Exception as e:  # noqa: BLE001
                    error = f"Could not read the file: {_one_line(e)}"
            st.update(path=path, stamp=stamp, error=error, timer=None)
            table.load(rows)
            st["header"] = st["detected"] = has_plu_header(rows)
            find_columns()
            table.show(*view())
            show_plu()
            if row == 0:
                suggest_output()

        def typed(*_):
            if st["timer"]:
                root.after_cancel(st["timer"])
            st["timer"] = root.after(250, load)
            update_ready()

        def reason():
            path = var.get().strip()
            if not path:
                return f"Choose the {name}"
            if not os.path.isfile(path):
                return f"The {name} was not found"
            if st["path"] != path:
                return "Reading the file…"
            if st["error"]:
                return f"The {name} could not be read"
            if not st["columns"]:
                return f"The {name} has no rows"
            if st["plu"] is None:
                return f"Choose the PLU column of the {name}"
            return ""

        var.trace_add("write", typed)
        var.trace_add("write", lambda *_: None if entry.focus_get() is entry else _show_end(entry))
        st.update(var=var, table=table, load=load, reason=reason)
        return st

    # --- output
    fmt = tk.StringVar(value=".csv")  # CSV unless the user picks XLSX
    out_var = tk.StringVar()
    auto = {"path": ""}  # the output path last suggested

    def suggest_output():
        """Suggest an output path next to the first file, unless the user chose one."""
        src = keep["var"].get().strip()
        new = os.path.normpath(default_removed_path(src, fmt.get())) if src else ""
        if not out_var.get().strip() or out_var.get().strip() == auto["path"]:
            out_var.set(new)
        auto["path"] = new

    def format_changed():
        out = out_var.get().strip()
        if out:
            new = os.path.splitext(out)[0] + fmt.get()
            if out == auto["path"]:
                auto["path"] = new
            out_var.set(new)
        else:
            suggest_output()

    keep = make_input(0, "1. File to remove PLUs from", "first file")
    drop = make_input(1, "2. File with the PLUs to remove", "file of PLUs to remove")

    ttk.Separator(body).grid(row=2, column=0, sticky="ew", pady=12)
    out_box = ttk.Frame(body)
    out_box.grid(row=3, column=0, sticky="ew")
    out_box.columnconfigure(1, weight=1)
    ttk.Label(out_box, text="Save as:").grid(row=0, column=0, sticky="w")
    fmt_row = ttk.Frame(out_box)
    fmt_row.grid(row=0, column=1, columnspan=2, sticky="w", padx=6)
    for value, label in ((".csv", "CSV"), (".xlsx", "Excel (XLSX)")):
        ttk.Radiobutton(
            fmt_row, text=label, value=value, variable=fmt, command=format_changed
        ).pack(side="left", padx=(0, 12))

    def browse_output():
        current = out_var.get().strip() or auto["path"] or "removed" + fmt.get()
        kind = ("CSV", "*.csv") if fmt.get() == ".csv" else ("Excel workbook", "*.xlsx")
        path = filedialog.asksaveasfilename(
            title="Save output as",
            initialdir=os.path.dirname(current) or None,
            initialfile=os.path.basename(current),
            defaultextension=fmt.get(),
            filetypes=[kind],
        )
        if path:
            out_var.set(os.path.normpath(path))
        return bool(path)

    ttk.Label(out_box, text="Output file:").grid(row=1, column=0, sticky="w", pady=(8, 0))
    out_entry = ttk.Entry(out_box, textvariable=out_var, width=48)
    out_entry.grid(row=1, column=1, sticky="ew", padx=6, pady=(8, 0))
    ttk.Button(out_box, text="Save as…", command=browse_output).grid(row=1, column=2, pady=(8, 0))
    out_var.trace_add(
        "write", lambda *_: None if out_entry.focus_get() is out_entry else _show_end(out_entry)
    )

    # --- action
    def remove():
        for src in (keep, drop):
            src["table"].finish()
        if update_ready():
            return
        changed = [s for s in (keep, drop) if file_stamp(s["path"]) != s["stamp"]]
        if changed:
            edits = any(s["table"].undo_steps for s in changed)
            if messagebox.askyesno(
                APP_NAME,
                "A file has changed since it was opened here.\nLoad it again"
                + (" (the changes you made in the preview will be lost)" if edits else "")
                + "?\n\nChoose No to use what the preview shows.",
            ):
                for s in changed:
                    s["load"]()
                return

        out = out_var.get().strip()
        if not out:
            suggest_output()
            out = out_var.get().strip()
        base, ext = os.path.splitext(out)
        if ext.lower() != fmt.get():
            out = (base if ext.lower() in (".csv", ".xlsx") else out) + fmt.get()
            out_var.set(out)
        if any(os.path.abspath(out) == os.path.abspath(s["path"]) for s in (keep, drop)):
            messagebox.showerror(APP_NAME, "The output file can't be one of the input files.")
            return
        if os.path.exists(out) and not messagebox.askyesno(
            APP_NAME, f"{os.path.basename(out)} already exists.\nReplace it?"
        ):
            return

        try:
            rows, kept, removed = remove_plu_rows(
                keep["table"].rows, keep["plu"], keep["header"],
                drop["table"].rows, drop["plu"], drop["header"],
            )
            write_rows(rows, out)
        except ExtractError as e:
            messagebox.showerror(APP_NAME, str(e))
            return
        except PermissionError:
            messagebox.showerror(APP_NAME, "Could not write the output file.\nIs it open in Excel?")
            return
        except Exception as e:  # noqa: BLE001
            messagebox.showerror(APP_NAME, f"Unexpected error:\n{e}")
            return
        message = f"{out}\n\n{_plural(kept, 'row')} kept."
        if not removed:
            message += "\nNone of the PLUs in the second file were in the first file."
        _result_dialog(
            root, f"{_plural(removed, 'row')} removed", message,
            [("Open folder", lambda: subprocess.Popen(["explorer", "/select,", out]))],
        )

    run, set_reason = _footer(frm, "Remove PLUs", remove)

    def update_ready(*_):
        reason = keep["reason"]() or drop["reason"]()
        set_reason(reason)
        return reason

    def on_drop(path):
        """A dropped file fills the first empty input, else the second."""
        target = drop if keep["var"].get().strip() else keep
        target["var"].set(os.path.normpath(path))
        target["load"]()

    for src in (keep, drop):
        src["load"]()
    return Page(frm, run, go_home, on_drop)


def build_tickets_page(parent, root, go_home):
    """Match a catalogue file with an exported stock file and write the ticket and remove CSVs."""
    import subprocess
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    frm, body = _page(parent, "Catalogue tickets", go_home)
    body.columnconfigure(0, weight=1)
    body.rowconfigure(1, weight=1)

    def file_stamp(path):
        try:
            info = os.stat(path)
        except OSError:
            return None
        return info.st_mtime_ns, info.st_size

    # --- inputs
    inputs = ttk.Frame(body)
    inputs.grid(row=0, column=0, sticky="ew")
    inputs.columnconfigure(1, weight=1)
    sources = []

    def make_input(row, label, name, hint):
        st = {"var": tk.StringVar(), "rows": [], "path": "", "stamp": None, "error": "",
              "timer": None, "name": name}

        def browse():
            path = filedialog.askopenfilename(
                title=f"Select the {name}", filetypes=FILE_TYPES,
                initialdir=remembered_dir("dir_tickets"),
            )
            if path:
                set_setting("dir_tickets", os.path.dirname(os.path.abspath(path)))
                st["var"].set(os.path.normpath(path))
                load()

        ttk.Label(inputs, text=label).grid(row=row * 2, column=0, sticky="w", pady=(0 if row == 0 else 8, 0))
        entry = ttk.Entry(inputs, textvariable=st["var"], width=48)
        entry.grid(row=row * 2, column=1, sticky="ew", padx=6, pady=(0 if row == 0 else 8, 0))
        ttk.Button(inputs, text="Browse…", command=browse).grid(
            row=row * 2, column=2, pady=(0 if row == 0 else 8, 0)
        )
        ttk.Label(inputs, text=hint, style="Hint.TLabel").grid(row=row * 2 + 1, column=1, sticky="w", padx=6)

        def load():
            if st["timer"]:
                root.after_cancel(st["timer"])
            path = st["var"].get().strip()
            rows, error = [], ""
            if os.path.isfile(path):
                try:
                    rows = _read_busy(root, read_rows, path)
                except PermissionError:
                    error = f"Could not open the {name}. Is it open in Excel?"
                except Exception as e:  # noqa: BLE001
                    error = f"Could not read the {name}: {_one_line(e)}"
            st.update(rows=rows, path=path, stamp=file_stamp(path), error=error, timer=None)
            if row == 0:
                suggest_output()
            refresh()

        def typed(*_):
            if st["timer"]:
                root.after_cancel(st["timer"])
            st["timer"] = root.after(250, load)
            update_ready()

        def reason():
            path = st["var"].get().strip()
            if not path:
                return f"Choose the {name}"
            if not os.path.isfile(path):
                return f"The {name} was not found"
            if st["path"] != path:
                return "Reading the file…"
            if not st["error"] and not any(any(str(c).strip() for c in r) for r in st["rows"]):
                return f"The {name} is empty"
            return st["error"]

        st["var"].trace_add("write", typed)
        st["var"].trace_add("write", lambda *_: None if entry.focus_get() is entry else _show_end(entry))
        st.update(load=load, reason=reason)
        sources.append(st)
        return st

    catalogue = make_input(0, "Catalogue file:", "catalogue file", "Needs PLU and ACTION columns.")
    exported = make_input(
        1, "Exported file:", "exported file", f"Needs PLU, SOH and {FACINGS_HEADER} columns."
    )

    # --- preview of what happens to each item
    box = ttk.Labelframe(body, text="Items", padding=_px(8))
    box.grid(row=1, column=0, sticky="nsew", pady=(12, 0))
    box.columnconfigure(0, weight=1)
    box.rowconfigure(0, weight=1)
    cols = (("plu", "PLU", 80), ("desc", "Description", 300), ("action", "Action", 260),
            ("soh", "SOH", 60), ("facings", "Facings", 60), ("result", "Goes to", 170))
    tree = ttk.Treeview(box, columns=[c[0] for c in cols], show="headings", height=8)
    for key, label, width in cols:
        tree.heading(key, text=label, anchor="w")
        tree.column(key, width=_px(width), stretch=key in ("desc", "action"), anchor="w")
    tree.grid(row=0, column=0, sticky="nsew")
    _scrollbar(tree, "vertical", 0, 1)
    summary = ttk.Label(box, style="Hint.TLabel")
    summary.grid(row=1, column=0, columnspan=2, sticky="w", pady=(4, 0))
    state = {"items": None, "error": ""}
    result_text = {TICKET: "Tickets file", REMOVE: "Remove file", NOT_RANGED: "Left out: SOH is ?",
                   NOT_EXPORTED: "Left out: not in exported file", OTHER_ACTION: "Left out: other action"}

    def refresh():
        tree.delete(*tree.get_children())
        state.update(items=None, error="")
        if all(s["rows"] for s in sources):
            try:
                state["items"] = catalogue_tickets(catalogue["rows"], exported["rows"])
            except ExtractError as e:
                state["error"] = str(e)
        items = state["items"] or []
        for item in items:
            tree.insert("", "end", values=(
                item.plu, item.description, item.action, item.soh, item.facings,
                result_text[item.result],
            ))
        text, style = state["error"] or next((s["error"] for s in sources if s["error"]), ""), "Warn.TLabel"
        if not text and items:
            count = {r: sum(i.result == r for i in items) for r in result_text}
            text = (f"{_plural(count[TICKET], 'item')} for the tickets file, "
                    f"{count[REMOVE]:,} for the remove file")
            left = [f"{count[r]:,} {r}" for r in (NOT_RANGED, NOT_EXPORTED, OTHER_ACTION) if count[r]]
            if left:
                text += "; left out: " + ", ".join(left)
            blank = sum(i.result == TICKET and not i.facings for i in items)
            if blank:
                text += f". {_plural(blank, 'ticket item')} {'has' if blank == 1 else 'have'} no facings"
            style = "Hint.TLabel"
        elif not text and root.can_drop:
            text, style = "You can also drop files onto this window.", "Hint.TLabel"
        summary.configure(text=text, style=style)
        update_ready()

    # --- output
    ttk.Separator(body).grid(row=2, column=0, sticky="ew", pady=12)
    out_box = ttk.Frame(body)
    out_box.grid(row=3, column=0, sticky="ew")
    out_box.columnconfigure(1, weight=1)
    ticket_var, remove_var = tk.StringVar(), tk.StringVar()
    auto = {"ticket": "", "remove": ""}  # the output paths last suggested
    header_var = tk.BooleanVar(value=bool(get_setting("tickets_header", True)))

    def suggest_output():
        src = catalogue["var"].get().strip()
        new = [os.path.normpath(p) for p in default_ticket_paths(src)] if src else ["", ""]
        for key, var, path in (("ticket", ticket_var, new[0]), ("remove", remove_var, new[1])):
            if not var.get().strip() or var.get().strip() == auto[key]:
                var.set(path)
            auto[key] = path

    def output_row(row, label, var, default_name):
        def browse():
            current = var.get().strip() or default_name
            path = filedialog.asksaveasfilename(
                title=f"Save the {label.lower().rstrip(':')} as",
                initialdir=os.path.dirname(current) or None,
                initialfile=os.path.basename(current),
                defaultextension=".csv", filetypes=[("CSV", "*.csv")],
            )
            if path:
                var.set(os.path.normpath(path))

        ttk.Label(out_box, text=label).grid(row=row, column=0, sticky="w", pady=(0 if row == 0 else 8, 0))
        entry = ttk.Entry(out_box, textvariable=var, width=48)
        entry.grid(row=row, column=1, sticky="ew", padx=6, pady=(0 if row == 0 else 8, 0))
        ttk.Button(out_box, text="Save as…", command=browse).grid(
            row=row, column=2, pady=(0 if row == 0 else 8, 0)
        )
        var.trace_add("write", lambda *_: None if entry.focus_get() is entry else _show_end(entry))

    output_row(0, "Tickets file:", ticket_var, "tickets.csv")
    ttk.Label(out_box, text=f"PLU, {FACINGS_HEADER}: price updates and additional lines",
              style="Hint.TLabel").grid(row=1, column=1, sticky="w", padx=6)
    output_row(2, "Remove file:", remove_var, "remove.csv")
    ttk.Label(out_box, text="PLU, Description, SOH: items to remove",
              style="Hint.TLabel").grid(row=3, column=1, sticky="w", padx=6)
    ttk.Checkbutton(
        out_box, text="Header row in the files", variable=header_var,
        command=lambda: set_setting("tickets_header", header_var.get()),
    ).grid(row=4, column=1, sticky="w", padx=6, pady=(8, 0))

    # --- action
    def write():
        if update_ready():
            return
        changed = [s for s in sources if file_stamp(s["path"]) != s["stamp"]]
        if changed:
            if messagebox.askyesno(
                APP_NAME, "A file has changed since it was opened here.\nLoad it again?"
                "\n\nChoose No to use what was read before.",
            ):
                for s in changed:
                    s["load"]()
                return

        outs = []
        for var in (ticket_var, remove_var):
            out = var.get().strip()
            if os.path.splitext(out)[1].lower() != ".csv":
                out += ".csv"
                var.set(out)
            outs.append(out)
        ticket_out, remove_out = outs
        inputs_ = [os.path.abspath(s["path"]) for s in sources]
        if os.path.abspath(ticket_out) == os.path.abspath(remove_out):
            messagebox.showerror(APP_NAME, "The tickets file and the remove file must be different files.")
            return
        if any(os.path.abspath(o) in inputs_ for o in outs):
            messagebox.showerror(APP_NAME, "An output file can't be one of the input files.")
            return
        existing = [os.path.basename(o) for o in outs if os.path.exists(o)]
        if existing and not messagebox.askyesno(
            APP_NAME, f"{' and '.join(existing)} already {'exists' if len(existing) == 1 else 'exist'}."
            "\nReplace?"
        ):
            return

        items, header = state["items"], header_var.get()
        try:
            write_order(ticket_rows(items, header), ticket_out)
            write_order(remove_rows(items, header), remove_out)
        except PermissionError:
            messagebox.showerror(APP_NAME, "Could not write an output file.\nIs it open in Excel?")
            return
        except Exception as e:  # noqa: BLE001
            messagebox.showerror(APP_NAME, f"Unexpected error:\n{e}")
            return
        tickets = sum(i.result == TICKET for i in items)
        removes = sum(i.result == REMOVE for i in items)
        _result_dialog(
            root, "Files saved",
            f"{ticket_out}\n{_plural(tickets, 'item')} to ticket.\n\n"
            f"{remove_out}\n{_plural(removes, 'item')} to remove.",
            [("Open folder", lambda: subprocess.Popen(["explorer", "/select,", ticket_out]))],
        )

    run, set_reason = _footer(frm, "Save files", write)

    def update_ready(*_):
        reason = catalogue["reason"]() or exported["reason"]()
        if not reason and state["error"]:
            reason = "See the message under the items"
        elif not reason and state["items"] is None:
            reason = "Reading the files…"
        elif not reason and not (ticket_var.get().strip() and remove_var.get().strip()):
            reason = "Choose where to save the files"
        set_reason(reason)
        return reason

    ticket_var.trace_add("write", update_ready)
    remove_var.trace_add("write", update_ready)

    def on_drop(path):
        """A dropped file fills the catalogue file, or the exported file once that is chosen."""
        target = exported if catalogue["var"].get().strip() else catalogue
        target["var"].set(os.path.normpath(path))
        target["load"]()

    refresh()
    return Page(frm, run, go_home, on_drop)


def build_bw_page(parent, root, go_home, go_next):
    """go_next(flight path, chosen sections) opens the stock report page."""
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    frm, body = _page(parent, "Process B&W Flight", go_home, step=0)
    MONTHS = list(_MONTHS.values())
    body.columnconfigure(0, weight=1)
    body.rowconfigure(3, weight=1)

    ALL_SUPPLIERS, NO_SUPPLIER = "All suppliers", "(no supplier)"
    in_var = tk.StringVar()
    found_var = tk.StringVar(
        value="Choose a B&W flight file to list its sections"
        + (", or drop it onto this window." if root.can_drop else ".")
    )
    sel_info = tk.StringVar()
    search_var = tk.StringVar()
    supplier_var = tk.StringVar(value=ALL_SUPPLIERS)
    group_var = tk.BooleanVar(value=True)
    # selected holds indexes into sections; sort is (column or None, descending);
    # shown lists the indexes that pass the filter, in display order; categories lists
    # the category names in file order and collapsed the indexes of the folded ones
    state = {
        "sections": [], "selected": set(), "sort": (None, False), "shown": [],
        "categories": [], "collapsed": set(),
        "group_of": [],  # the category each section is listed under
    }

    # --- input file
    file_row = ttk.Frame(body)
    file_row.grid(row=0, column=0, sticky="ew")
    file_row.columnconfigure(1, weight=1)
    ttk.Label(file_row, text="Flight file:").grid(row=0, column=0, sticky="w")
    in_entry = _path_entry(file_row, in_var)
    in_entry.grid(row=0, column=1, sticky="ew", padx=6)

    # --- sections list
    ttk.Label(body, textvariable=found_var).grid(row=1, column=0, sticky="w", pady=(12, 4))

    filter_row = ttk.Frame(body)
    filter_row.grid(row=2, column=0, sticky="ew", pady=(0, 6))
    filter_row.columnconfigure(1, weight=1)
    ttk.Label(filter_row, text="Search:").grid(row=0, column=0)
    search_entry = ttk.Entry(filter_row, textvariable=search_var)
    search_entry.grid(row=0, column=1, sticky="ew", padx=(6, 12))
    search_entry.bind("<Return>", lambda e: "break")  # filter only, don't go to the next page
    ttk.Label(filter_row, text="Supplier:").grid(row=0, column=2)
    supplier_box = ttk.Combobox(
        filter_row, textvariable=supplier_var, state="readonly", width=24, values=(ALL_SUPPLIERS,)
    )
    supplier_box.grid(row=0, column=3, padx=(6, 0))
    group_check = ttk.Checkbutton(
        filter_row, text="Group by category", variable=group_var, command=lambda: refresh_view()
    )
    group_check.grid(row=0, column=4, padx=(12, 0))

    list_box = ttk.Frame(body)
    list_box.grid(row=3, column=0, sticky="nsew")
    list_box.columnconfigure(0, weight=1)
    list_box.rowconfigure(0, weight=1)
    tree = ttk.Treeview(
        list_box, columns=("check", "section", "dates", "supplier", "items", "preview"), height=8,
        selectmode="none", displaycolumns=("section", "dates", "supplier", "items", "preview"),
    )
    _check_column(tree, root, lambda: set_all(not state["shown"] or not all_shown_selected()))
    _empty_hint(tree, lambda: "No sections match the search and supplier." if state["sections"]
                else "Choose a B&W flight file with Browse…, or drop it onto this window.")
    headings = {
        "section": ("Section", "w"), "dates": ("Display dates", "w"),
        "supplier": ("Supplier", "w"), "items": ("Items", "center"),
    }
    tree.column("section", width=_px(340), minwidth=_px(120), anchor="w")
    tree.column("dates", width=_px(125), minwidth=_px(60), stretch=False, anchor="w")
    tree.column("supplier", width=_px(170), minwidth=_px(60), stretch=False, anchor="w")
    tree.column("items", width=_px(80), minwidth=_px(60), stretch=False, anchor="center")
    tree.column("preview", width=_px(90), minwidth=_px(70), stretch=False, anchor="center")
    tree.heading("preview", text="Preview", anchor="center")
    tree.grid(row=0, column=0, sticky="nsew")
    _scrollbar(tree, "vertical", 0, 1)
    def recolor(colors):
        _group_colors(tree, colors)

    root.on_theme.append(recolor)
    def category_of(idx):
        """Index into state["categories"] of the group a section is listed under."""
        return state["categories"].index(state["group_of"][idx])

    def color_of(idx):
        """A section is coloured as its category, or on its own if the file has none."""
        try:
            return category_of(idx)
        except (IndexError, ValueError):
            return idx

    def default_selection(sections, rules):
        """The sections ticked when a file is opened: by the category rules, or all of
        them if the file has none of the categories."""
        if any(_known_category(s.category, rules) for s in sections):
            return {i for i, s in enumerate(sections) if bw_default_selected(s, rules)}
        return set(range(len(sections)))

    def grouped():
        return group_var.get() and any(s.category for s in state["sections"])

    def group_ids(cat):
        """A category's shown sections."""
        return [i for i in state["shown"] if category_of(i) == cat]

    def box_state(ids):
        on = sum(i in state["selected"] for i in ids)
        if not ids:
            return BLOCKED
        return CHECKED if on == len(ids) else PARTLY if on else UNCHECKED

    def refresh_row(idx):
        if not tree.exists(str(idx)):
            return
        on = idx in state["selected"]
        box = CHECKED if on else UNCHECKED
        tree.set(str(idx), "check", box)
        tags = (_group_tag("row", color_of(idx)),) if on else ()
        tree.item(str(idx), image=root.checks[box], tags=tags)

    def refresh_group(cat):
        iid = f"c{cat}"
        if not tree.exists(iid):
            return
        ids = group_ids(cat)
        box = box_state(ids)
        arrow = "▸" if cat in state["collapsed"] else "▾"
        picked = sum(i in state["selected"] for i in ids)
        tree.item(iid, image=root.checks[box], tags=(_group_tag("head", cat),), values=(
            box, f"{arrow}  {state['categories'][cat]}", "", f"{picked} of {len(ids)} selected",
            sum(len(state["sections"][i].items) for i in ids), "",
        ))

    def refresh_groups(ids=None):
        cats = range(len(state["categories"])) if ids is None else {category_of(i) for i in ids}
        for cat in cats:
            refresh_group(cat)

    def all_shown_selected():
        return state["selected"].issuperset(state["shown"])

    def update_sel_info():
        secs, sel = state["sections"], state["selected"]
        if not secs:
            sel_info.set("")
            set_reason("Choose a flight file")
            return
        items = sum(len(secs[i].items) for i in sel)
        shown = set(state["shown"])
        hidden = len(sel - shown)
        if not shown:
            box = BLOCKED
        elif all_shown_selected():
            box = CHECKED
        else:
            box = PARTLY if sel & shown else UNCHECKED
        tree.heading("#0", image=root.heading_checks[box])
        sel_info.set(
            f"{len(sel)} of {_plural(len(secs), 'section')} selected"
            + (f" ({_plural(items, 'item')})" if sel else "")
            + (f", including {hidden} hidden by the filter" if hidden else "")
        )
        set_reason("" if sel else "Select at least one section")

    def toggle_ids(ids):
        """Tick the sections, or clear them if they are all ticked already."""
        on = not state["selected"].issuperset(ids)
        (state["selected"].update if on else state["selected"].difference_update)(ids)
        for i in ids:
            refresh_row(i)
        refresh_groups(ids)
        update_sel_info()

    def toggle(idx):
        toggle_ids([idx])

    def toggle_group(cat):
        toggle_ids(group_ids(cat))

    def fold(cat, open_it=None):
        """Fold a category's sections away or show them again (open_it: force either)."""
        folded = cat in state["collapsed"]
        if open_it is not None and open_it != folded:
            return  # already open, or already folded
        state["collapsed"].symmetric_difference_update({cat})
        refresh_view()
        tree.focus(f"c{cat}")
        tree.see(f"c{cat}")

    def sort_key(col, idx):
        section = state["sections"][idx]
        if col == "items":
            return len(section.items)
        if col == "dates":
            # By the first date: month (Oct-Dec before Jan-Sep, as flights run over
            # the new year), then day; sections without dates last
            found = re.match(r"(\d+) (\w{3})", split_section_title(section.title)[1])
            if not found or found.group(2) not in MONTHS:
                return (1, 0, 0)
            month = (MONTHS.index(found.group(2)) - 9) % 12
            return (0, month, int(found.group(1)))
        name = split_section_title(section.title)[0]
        return _natural_key(name if col == "section" else section_supplier(section))

    def passes_filter(section):
        supplier = supplier_var.get()
        # A section with several suppliers shows under each of them
        if supplier != ALL_SUPPLIERS and supplier.upper() not in {
            s.upper() for s in section_suppliers(section) or [NO_SUPPLIER]
        }:
            return False
        text = f"{section.title} {section.category}".upper()
        return all(word in text for word in search_var.get().upper().split())

    def refresh_view(*_):
        """List the sections that pass the filter, in the chosen order (default: as in the
        file), under their categories if grouped."""
        col, descending = state["sort"]
        order = [i for i, s in enumerate(state["sections"]) if passes_filter(s)]
        if col:
            order.sort(key=lambda i: sort_key(col, i), reverse=descending)
        state["shown"] = order
        focus = tree.focus()
        tree.delete(*tree.get_children())

        def add(idx):
            s = state["sections"][idx]
            name, dates = split_section_title(s.title)
            values = (
                "", ("⚠ " if s.notes else "") + name, dates, section_supplier(s), len(s.items),
                "View…",
            )
            tree.insert("", "end", iid=str(idx), values=values)
            refresh_row(idx)

        if grouped():
            members = {}
            for idx in order:
                members.setdefault(category_of(idx), []).append(idx)
            for cat in sorted(members):
                tree.insert("", "end", iid=f"c{cat}")
                refresh_group(cat)
                if cat not in state["collapsed"]:
                    for idx in members[cat]:
                        add(idx)
        else:
            for idx in order:
                add(idx)
        if focus and tree.exists(focus):
            tree.focus(focus)
        for name, (label, anchor) in headings.items():
            arrow = (" ▼" if descending else " ▲") if name == col else ""
            tree.heading(name, text=label + arrow, anchor=anchor)
        update_sel_info()

    def sort_by(col):
        prev, descending = state["sort"]
        state["sort"] = (col, col == prev and not descending)
        refresh_view()

    for name in headings:
        tree.heading(name, command=lambda c=name: sort_by(c))

    def column_at(x):
        column = tree.identify_column(x)
        return tree.column(column, "id") if column not in ("", "#0") else column

    def preview(idx):
        _section_preview(root, state["sections"][idx])

    def on_click(event):
        if tree.identify_region(event.x, event.y) == "heading":
            return None  # let the heading handle it (sorts the list)
        row = tree.identify_row(event.y)
        if row and tree.identify_region(event.x, event.y) in ("cell", "tree"):
            tree.focus(row)
            tree.focus_set()
            column = column_at(event.x)
            if row.startswith("c"):
                # Category row: its tick box ticks all its sections, elsewhere folds it
                (toggle_group if column == "#0" else fold)(int(row[1:]))
            else:
                (preview if column == "preview" else toggle)(int(row))
        return "break"

    def on_motion(event):
        # After _check_column's handler, which clears the cursor elsewhere
        row = tree.identify_row(event.y)
        if row and not row.startswith("c") and column_at(event.x) == "preview":
            tree.configure(cursor="hand2")

    def on_key(section_action=None, group_action=None):
        """Key handler that runs the action for the focused section or category row.
        Keys with no action for that kind of row keep their usual meaning."""
        def handler(_):
            row = tree.focus()
            if row.startswith("c"):
                if not group_action:
                    return None
                group_action(int(row[1:]))
            elif row and int(row) in state["shown"]:
                if not section_action:
                    return None
                section_action(int(row))
            return "break"
        return handler

    tree.bind("<Button-1>", on_click)
    tree.bind("<space>", on_key(toggle, toggle_group))
    tree.bind("<Motion>", on_motion, add="+")
    for key in ("p", "P"):
        tree.bind(f"<KeyPress-{key}>", on_key(preview, lambda c: None))
    tree.bind("<Left>", on_key(group_action=lambda c: fold(c, open_it=False)))
    tree.bind("<Right>", on_key(group_action=lambda c: fold(c, open_it=True)))

    def set_all(on):
        """Select or clear the sections that are showing."""
        (state["selected"].update if on else state["selected"].difference_update)(state["shown"])
        for i in state["shown"]:
            refresh_row(i)
        refresh_groups()
        update_sel_info()

    def reset_ticks():
        """Tick the sections as when the file was opened."""
        state["selected"] = default_selection(state["sections"], bw_rules())
        for i in range(len(state["sections"])):
            refresh_row(i)
        refresh_groups()
        update_sel_info()

    def open_rules():
        def saved():
            if in_var.get():
                load(in_var.get())  # categories and ticks may have changed

        _rules_dialog(root, saved)

    sel_row = ttk.Frame(body)
    sel_row.grid(row=4, column=0, sticky="ew", pady=(6, 0))
    sel_row.columnconfigure(4, weight=1)
    ttk.Button(sel_row, text="Select all", command=lambda: set_all(True)).grid(row=0, column=0)
    ttk.Button(sel_row, text="Select none", command=lambda: set_all(False)).grid(
        row=0, column=1, padx=(6, 0)
    )
    reset_btn = ttk.Button(sel_row, text="Reset ticks", command=reset_ticks, state="disabled")
    reset_btn.grid(row=0, column=2, padx=(6, 0))
    ttk.Button(sel_row, text="Category rules…", command=open_rules).grid(
        row=0, column=3, padx=(18, 0)
    )
    ttk.Label(sel_row, textvariable=sel_info).grid(row=0, column=4, sticky="e")

    # --- loading
    def load(path):
        try:
            sections = _read_busy(root, load_bw_sections, path)
        except ExtractError as e:
            messagebox.showerror(APP_NAME, str(e))
            return
        except PermissionError:
            messagebox.showerror(APP_NAME, "Could not open the file.\nIs it open in Excel?")
            return
        except Exception as e:  # noqa: BLE001
            messagebox.showerror(APP_NAME, f"Could not read the file:\n{e}")
            return
        in_var.set(os.path.normpath(path))
        _show_end(in_entry)
        set_setting("dir_flight", os.path.dirname(os.path.abspath(path)))
        rules = bw_rules()
        state["sections"], state["sort"] = sections, (None, False)
        state["group_of"] = [bw_group(s, rules) for s in sections]
        # Known categories in file order, then the rest
        groups = list(dict.fromkeys(state["group_of"]))
        state["categories"] = [g for g in groups if g != BW_OTHER_CATEGORIES] + [
            g for g in groups if g == BW_OTHER_CATEGORIES
        ]
        state["selected"] = default_selection(sections, rules)
        reset_btn.state(["!disabled"])
        state["collapsed"] = set()
        (group_check.grid if any(s.category for s in sections) else group_check.grid_remove)()
        suppliers = {}
        for s in sections:
            for supplier in section_suppliers(s) or [NO_SUPPLIER]:
                suppliers.setdefault(supplier.upper(), supplier)
        supplier_box.configure(values=(ALL_SUPPLIERS, *(suppliers[k] for k in sorted(suppliers))))
        search_var.set("")
        supplier_var.set(ALL_SUPPLIERS)
        cats = len([g for g in state["categories"] if g != BW_OTHER_CATEGORIES])
        found_var.set(
            f"{_plural(len(sections), 'section')} found"
            + (f" in {cats} {'category' if cats == 1 else 'categories'}" if cats else "")
            + ". Click a section to include or leave it out, View… (or P) to see its items "
            "and notes (⚠ = has notes), or a heading to sort:"
        )
        refresh_view()
        tree.focus_set()

    def browse_input():
        path = filedialog.askopenfilename(
            title="Select the B&W flight file", filetypes=FILE_TYPES,
            initialdir=remembered_dir("dir_flight"),
        )
        if path:
            load(path)

    ttk.Button(file_row, text="Browse…", command=browse_input).grid(row=0, column=2)

    run, set_reason = _footer(
        frm, "Next →",
        lambda: go_next(in_var.get(), [state["sections"][i] for i in sorted(state["selected"])]),
    )
    search_var.trace_add("write", _search_trace(search_entry, refresh_view))
    supplier_var.trace_add("write", refresh_view)
    group_check.grid_remove()  # until a file with categories is loaded
    refresh_view()
    return Page(frm, run, go_home, load)


def build_bw_stock_page(parent, root, go_home, go_back, go_next, go_step=None):
    """go_next(stock table, planogram column label, threshold, stock file path) opens the
    review page.

    Page.start takes (flight path, sections).
    """
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    frm, body = _page(parent, "Process B&W Flight", go_home, step=1, go_step=go_step)
    body.columnconfigure(1, weight=1)
    body.rowconfigure(3, weight=1)

    mode = tk.StringVar(value="file")  # "file" or "paste"
    chosen_info = tk.StringVar()
    in_var = tk.StringVar()
    stock_info = tk.StringVar()
    planogram_var = tk.StringVar()
    threshold_var = tk.StringVar(value=str(get_setting("threshold", "0")))
    state = {
        "file": None,  # StockTable from the chosen file
        "paste": None,  # StockTable from the pasted cells
        "file_error": "",
        "paste_error": "",
    }

    ttk.Label(body, textvariable=chosen_info).grid(row=1, column=0, columnspan=3, sticky="w")

    # --- stock report source
    ttk.Label(body, text="Stock report:").grid(row=2, column=0, sticky="w", pady=(10, 0))
    src_row = ttk.Frame(body)
    src_row.grid(row=2, column=1, columnspan=2, sticky="w", padx=6, pady=(10, 0))

    def table_of(which):
        return file_rows if which == "file" else paste_rows

    def parse(which):
        """Read the items from an input's rows."""
        state[which], state[which + "_error"] = None, ""
        rows = table_of(which).rows
        if any(any(str(c).strip() for c in r) for r in rows):
            try:
                state[which] = parse_stock_rows(rows, "preview" if which == "file" else "pasted data")
            except ExtractError as e:
                state[which + "_error"] = str(e)
        elif which == "file" and in_var.get():
            state["file_error"] = "All the rows have been deleted."

    def view(which):
        """The labelled columns of an input's items, in report order, as RowsTable.show arguments."""
        table = state[which]
        if table is None:
            return _raw_table(table_of(which).rows)
        cols = {table.plu_col: TARGET_HEADER, table.soh_col: SOH_HEADER}
        if table.on_order_col is not None:
            cols[table.on_order_col] = "On Order"
        cols.update((ci, label) for label, ci in table.columns.items())
        order = sorted(cols)
        return [cols[c] for c in order], [i for i, _ in table.body], order

    file_box = ttk.Frame(body)
    file_box.columnconfigure(1, weight=1)
    file_box.rowconfigure(1, weight=1)
    ttk.Label(file_box, text="Stock file:").grid(row=0, column=0, sticky="w")
    in_entry = _path_entry(file_box, in_var)
    in_entry.grid(row=0, column=1, sticky="ew", padx=6)
    file_rows = RowsTable(file_box, 5, lambda: file_edited())
    file_rows.frame.grid(row=1, column=0, columnspan=3, sticky="nsew", pady=(8, 0))
    file_foot = ttk.Frame(file_box)
    file_foot.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(4, 0))
    file_foot.columnconfigure(0, weight=1)
    file_hint = ttk.Label(file_foot, style="Hint.TLabel")
    file_hint.grid(row=0, column=0, sticky="w")
    file_rows.buttons(file_foot).grid(row=0, column=1)

    def file_edited():
        parse("file")
        file_rows.show(*view("file"), keep_place=True)
        refresh_table()

    def browse_input():
        path = filedialog.askopenfilename(
            title="Select the stock report", filetypes=FILE_TYPES,
            initialdir=remembered_dir("dir_stock"),
        )
        if path:
            load(path)

    def load(path):
        try:
            rows = _read_busy(root, read_rows, path)
            parse_stock_rows(rows)
        except ExtractError as e:
            messagebox.showerror(APP_NAME, str(e))
            return
        except PermissionError:
            messagebox.showerror(APP_NAME, "Could not open the file.\nIs it open in Excel?")
            return
        except Exception as e:  # noqa: BLE001
            messagebox.showerror(APP_NAME, f"Could not read the file:\n{e}")
            return
        set_setting("dir_stock", os.path.dirname(os.path.abspath(path)))
        in_var.set(os.path.normpath(path))
        _show_end(in_entry)
        file_rows.load(rows)
        parse("file")
        file_rows.show(*view("file"))
        file_hint.configure(
            text="Double-click a value to change it (the file itself isn't changed)."
        )
        mode.set("file")
        switch_mode()

    ttk.Button(file_box, text="Browse…", command=browse_input).grid(row=0, column=2)

    def on_paste_change(_):
        parse("paste")
        refresh_table()

    paste_box, paste_rows, focus_paste = _paste_box(
        body, root, on_paste_change, lambda: view("paste"), height=5
    )

    for box in (file_box, paste_box):
        box.grid(row=3, column=0, columnspan=3, sticky="nsew", pady=(10, 0))
    paste_box.grid_remove()

    def current_table():
        return state[mode.get()]

    def switch_mode():
        if mode.get() == "file":
            paste_box.grid_remove()
            file_box.grid()
        else:
            file_box.grid_remove()
            paste_box.grid()
            focus_paste()
        refresh_table()

    for value, label in (("file", "Select file"), ("paste", "Paste from Excel")):
        ttk.Radiobutton(
            src_row, text=label, value=value, variable=mode, command=switch_mode
        ).pack(side="left", padx=(0, 12))

    ttk.Label(body, textvariable=stock_info, style="Hint.TLabel").grid(
        row=4, column=0, columnspan=3, sticky="w", pady=(6, 0)
    )

    ttk.Separator(body).grid(row=5, column=0, columnspan=3, sticky="ew", pady=10)

    # --- calculation
    ttk.Label(body, text="Planogram column:").grid(row=6, column=0, sticky="w")
    planogram_box = ttk.Combobox(
        body, textvariable=planogram_var, state="disabled", width=36, height=15
    )
    planogram_box.grid(row=6, column=1, sticky="w", padx=6)
    ttk.Label(body, text="Threshold:").grid(row=8, column=0, sticky="w", pady=(8, 0))
    ttk.Spinbox(body, textvariable=threshold_var, from_=-99999, to=99999, increment=1, width=8).grid(
        row=8, column=1, sticky="w", padx=6, pady=(8, 0)
    )
    FORMULA = "An item is ordered when  MIN QTY 770MM + Planogram − SOH − On Order  ≥  threshold."
    formula_lbl = ttk.Label(body, text=FORMULA, style="Hint.TLabel")
    formula_lbl.grid(row=9, column=0, columnspan=3, sticky="w", pady=(6, 0))

    def refresh_table():
        """Show the current stock report's item count and its columns to pick from."""
        table = current_table()
        if table is None:
            text = state[mode.get() + "_error"]
            if not text and mode.get() == "file" and root.can_drop:
                text = "You can also drop the file onto this window."
            stock_info.set(text)
            planogram_box.configure(values=(), state="disabled")
            planogram_var.set("")
        else:
            stock_info.set(f"{_plural(len(table.rows), 'item')} found in the stock report.")
            formula_lbl.configure(text=FORMULA + (
                "" if table.on_order_col is not None
                else "  (No On Order column in this report, so it counts as 0.)"
            ))
            labels = list(table.columns)
            planogram_box.configure(values=labels, state="readonly")
            if planogram_var.get() not in table.columns:
                # The column used last time, else the only one named like a planogram
                likely = [c for c in labels if "PLANOGRAM" in c.upper()]
                last = get_setting("planogram")
                planogram_var.set(
                    last if last in table.columns else likely[0] if len(likely) == 1 else ""
                )
        update_ready()

    def update_ready(*_):
        """Enable Next, or say what is missing."""
        table, reason = current_table(), ""
        if table is None:
            reason = "Choose a stock report file" if mode.get() == "file" else "Paste the stock report"
            if state[mode.get() + "_error"]:
                reason = "The stock report has no items to use"
        elif planogram_var.get() not in table.columns:
            reason = "Select the planogram column"
        threshold = threshold_var.get().strip()
        if not reason and (not threshold or _to_number(threshold) is None):
            reason = "Threshold must be a number"
        set_reason(reason)
        return reason

    def next_page():
        table_of(mode.get()).finish()
        if update_ready():
            return  # the value just changed left nothing to use
        set_setting("planogram", planogram_var.get())
        set_setting("threshold", threshold_var.get().strip())
        go_next(
            current_table(), planogram_var.get(), _to_number(threshold_var.get()),
            in_var.get() if mode.get() == "file" else "",
        )

    run, set_reason = _footer(frm, "Next →", next_page, go_back)
    for var in (planogram_var, threshold_var):
        var.trace_add("write", update_ready)
    refresh_table()

    def start(flight, sections):
        chosen_info.set(
            f"{_plural(len(sections), 'section')} selected from {os.path.basename(flight)} "
            f"({_plural(sum(len(s.items) for s in sections), 'item')})"
        )

    return Page(frm, run, go_back, load, start)


def build_bw_review_page(parent, root, go_home, go_back, go_step=None):
    """Page.start takes (flight path, sections, stock table, planogram label, threshold,
    stock file path) and returns False if the user chose to stay on the previous page."""
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    frm, body = _page(parent, "Process B&W Flight", go_home, step=2, go_step=go_step)
    body.columnconfigure(0, weight=1)
    body.rowconfigure(2, weight=1)

    ALL_SECTIONS = "All sections"
    FILTERS = {
        "order": ("To order", lambda i: i.status == ORDER or i.include),
        "not needed": ("Not needed", lambda i: i.status == NOT_NEEDED),
        "failed": ("Couldn't calculate", lambda i: i.status == FAILED),
        "check": ("To check", lambda i: i.status != FAILED and i.notes),
        "all": ("All", lambda i: True),
    }
    filter_var = tk.StringVar(value="order")
    out_var = tk.StringVar()
    total_var = tk.StringVar()
    hint_var = tk.StringVar()
    search_var = tk.StringVar()
    section_var = tk.StringVar(value=ALL_SECTIONS)
    group_var = tk.BooleanVar(value=True)
    split_var = tk.BooleanVar(value=bool(get_setting("split_by_supplier", False)))
    problems_var = tk.StringVar()
    suppliers_var = tk.StringVar()
    HINT = "Click a box to include or leave out an item. Click an order quantity to change it."
    state = {
        "flight": "", "sections": [], "inputs": None, "items": [],
        "sources": [],  # input files, which must not be overwritten
        "shown": [],  # indexes of the items that pass the filters
        "collapsed": set(),  # indexes of the sections whose items are folded away
        "sort": (None, False),  # column or None (as in the flight), descending
    }

    # --- filter
    filter_row = ttk.Frame(body)
    filter_row.grid(row=0, column=0, sticky="ew", pady=(0, 6))
    ttk.Label(filter_row, text="Show:").pack(side="left", padx=(0, 8))
    filter_btns = {}
    for name in FILTERS:
        filter_btns[name] = ttk.Radiobutton(
            filter_row, value=name, variable=filter_var, command=lambda: refresh()
        )
        filter_btns[name].pack(side="left", padx=(0, 12))

    find_row = ttk.Frame(body)
    find_row.grid(row=1, column=0, sticky="ew", pady=(0, 6))
    find_row.columnconfigure(1, weight=1)
    ttk.Label(find_row, text="Search:").grid(row=0, column=0)
    search_entry = ttk.Entry(find_row, textvariable=search_var)
    search_entry.grid(row=0, column=1, sticky="ew", padx=(6, 12))
    search_entry.bind("<Return>", lambda e: "break")  # filter only, don't generate
    ttk.Label(find_row, text="Section:").grid(row=0, column=2)
    section_box = ttk.Combobox(
        find_row, textvariable=section_var, state="readonly", width=32, values=(ALL_SECTIONS,)
    )
    section_box.grid(row=0, column=3, padx=(6, 12))
    ttk.Checkbutton(
        find_row, text="Group by section", variable=group_var, command=lambda: refresh()
    ).grid(row=0, column=4)

    # --- items list
    list_box = ttk.Frame(body)
    list_box.grid(row=2, column=0, sticky="nsew")
    list_box.columnconfigure(0, weight=1)
    list_box.rowconfigure(0, weight=1)
    columns = (
        ("check", "", 0, "center"),  # not displayed: the tick box is in column #0
        ("desc", "Item", 270, "w"), ("section", "Section", 160, "w"),
        ("plu", "PLU", 75, "w"), ("min", "MIN QTY", 80, "center"),
        ("plano", "Planogram", 90, "center"), ("soh", "SOH", 60, "center"),
        ("onorder", "On Order", 75, "center"),
        ("qty", "Order", 70, "center"), ("note", "Notes", 240, "w"),
    )
    tree = ttk.Treeview(
        list_box, columns=[c[0] for c in columns], height=8, selectmode="browse"
    )
    _check_column(tree, root, lambda: toggle_items(state["shown"]))
    for name, label, width, anchor in columns:
        tree.heading(name, text=label, anchor=anchor, command=lambda c=name: sort_by(c))
        tree.column(
            name, width=_px(width), minwidth=_px(40), stretch=name in ("desc", "note"), anchor=anchor
        )
    tree.grid(row=0, column=0, sticky="nsew")
    # An open entry doesn't scroll with the list, so close it
    _scrollbar(tree, "vertical", 0, 1, lambda: finish_edit())
    _scrollbar(tree, "horizontal", 1, 0, lambda: finish_edit())

    def recolor(colors):
        tree.tag_configure("off", foreground=colors["off"])
        tree.tag_configure("failed", foreground=colors["warn"])
        _group_colors(tree, colors)

    root.on_theme.append(recolor)

    info_row = ttk.Frame(body)
    info_row.grid(row=3, column=0, sticky="ew", pady=(6, 0))
    info_row.columnconfigure(0, weight=1)
    hint_lbl = ttk.Label(info_row, textvariable=hint_var, style="Hint.TLabel")
    hint_lbl.grid(row=0, column=0, sticky="w")
    ttk.Label(info_row, textvariable=total_var).grid(row=0, column=1, sticky="e")
    problems_lbl = _link(
        ttk.Label(info_row, textvariable=problems_var), lambda: show_filter("failed"), "WarnLink"
    )
    problems_lbl.grid(row=1, column=0, sticky="w", pady=(2, 0))
    ttk.Label(info_row, textvariable=suppliers_var, style="Hint.TLabel").grid(
        row=1, column=1, sticky="e", pady=(2, 0)
    )

    def show_filter(name):
        search_var.set("")
        section_var.set(ALL_SECTIONS)
        filter_var.set(name)
        refresh()

    def short_title(section):
        return split_section_title(state["sections"][section].title)[0]

    def hint(text="", warn=False):
        hint_var.set(text or HINT)
        hint_lbl.configure(style="Warn.TLabel" if warn else "Hint.TLabel")

    def row_values(item):
        notes = list(item.notes)
        if item.qty != item.calculated:
            was = "blank" if item.calculated is None else _format_qty(item.calculated)
            notes.insert(0, f"changed from {was}")
        indent = "      " if group_var.get() else ""
        return (
            CHECKED if item.include else UNCHECKED, indent + _one_line(item.description),
            short_title(item.section), item.plu, item.min_qty, item.planogram, item.soh,
            item.on_order,
            "" if item.qty is None else _format_qty(item.qty), "; ".join(notes),
        )

    def draw_row(idx):
        item = state["items"][idx]
        if tree.exists(str(idx)):
            box = CHECKED if item.include else BLOCKED if item.qty is None else UNCHECKED
            tag = (
                _group_tag("row", item.section) if item.include
                else "failed" if item.status == FAILED else "off"
            )
            tree.item(str(idx), values=row_values(item), image=root.checks[box], tags=(tag,))

    def refresh_row(idx):
        draw_row(idx)
        refresh_section(state["items"][idx].section)

    def box_items(ids):
        """Of the items with these indexes: (those a box for them all ticks, those ticked)."""
        items = [state["items"][i] for i in ids]
        # The box adds what needs ordering or was given a quantity, not what isn't needed
        wanted = [
            i for i in items if i.qty is not None and (i.status == ORDER or i.qty != i.calculated)
        ]
        return wanted, [i for i in items if i.include]

    def box_state(ids):
        wanted, ticked = box_items(ids)
        if not ticked:
            return UNCHECKED if wanted else BLOCKED
        return CHECKED if all(i.include for i in wanted) else PARTLY

    def section_ids(section):
        """A section's shown items."""
        return [i for i in state["shown"] if state["items"][i].section == section]

    def refresh_section(section):
        """Update a section's heading row."""
        iid = f"s{section}"
        if not tree.exists(iid):
            return
        box = box_state(section_ids(section))
        items = [i for i in state["items"] if i.section == section]
        arrow = "▸" if section in state["collapsed"] else "▾"
        values = dict.fromkeys((c[0] for c in columns), "")
        name, dates = split_section_title(state["sections"][section].title)
        values.update(
            check=box, desc=f"{arrow}  {name}",
            note=f"{sum(i.include for i in items)} of {len(items)} to order"
            + (f"   ·   {dates}" if dates else ""),
        )
        tree.item(
            iid, values=list(values.values()), image=root.checks[box],
            tags=(_group_tag("head", section),),
        )

    def update_totals():
        items = state["items"]
        for name, (label, test) in FILTERS.items():
            filter_btns[name].configure(text=f"{label} ({sum(1 for i in items if test(i))})")
        tree.heading("#0", image=root.heading_checks[box_state(state["shown"])])
        chosen = [i for i in items if i.include]
        if split_var.get():
            files = len({(i.section, supplier_key(i.supplier)) for i in chosen})
        else:
            files = len({i.section for i in chosen})
        hidden = sum(1 for i in chosen if not found(i))
        problems = sum(1 for i in items if i.status == FAILED and not i.include)
        problems_var.set(
            f"⚠ {_plural(problems, 'item')} couldn't be calculated. Show them" if problems else ""
        )
        by_supplier = {}
        for i in chosen:
            by_supplier[supplier_key(i.supplier)] = by_supplier.get(supplier_key(i.supplier), 0) + 1
        suppliers_var.set("  ·  ".join(
            f"{name} {n}" for name, n in sorted(by_supplier.items(), key=lambda x: -x[1])
        ))
        total_var.set(
            f"{_plural(len(chosen), 'item')} to order in {_plural(files, 'file')}"
            + (f", including {hidden} hidden by the search" if hidden else "")
        )
        if not chosen:
            set_reason("Tick at least one item")
        elif not out_var.get().strip():
            set_reason("Choose an output folder")
        else:
            set_reason("")

    def found(item):
        """Whether an item passes the search and the section filter."""
        if section_var.get() != ALL_SECTIONS and section_box.current() - 1 != item.section:
            return False
        text = f"{item.plu} {item.description}".upper()
        return all(word in text for word in search_var.get().upper().split())

    def sort_items(ids):
        col, descending = state["sort"]
        if col is None:
            return ids
        items, sections = state["items"], state["sections"]

        def key(idx):
            """None for blanks and non-numbers in number columns, which go last either way."""
            item = items[idx]
            if col == "qty":
                return item.qty
            if col in ("min", "plano", "soh", "onorder"):
                text = {
                    "min": item.min_qty, "plano": item.planogram, "soh": item.soh,
                    "onorder": item.on_order,
                }[col]
                return _to_number(text) if text.strip() else None
            return _natural_key({
                "desc": item.description, "section": short_title(item.section),
                "plu": item.plu, "note": row_values(item)[-1],
            }[col]) or None

        keys = {i: key(i) for i in ids}
        blank = [i for i in ids if keys[i] is None]
        rest = sorted((i for i in ids if keys[i] is not None), key=keys.get, reverse=descending)
        return rest + blank

    def sort_by(col):
        prev, descending = state["sort"]
        state["sort"] = (col, col == prev and not descending)
        refresh()

    def refresh(*_):
        """List the items that pass the filters, under their sections if grouped."""
        finish_edit()
        tree.delete(*tree.get_children())
        test, grouped = FILTERS[filter_var.get()][1], group_var.get()
        shown = [i for i, item in enumerate(state["items"]) if test(item) and found(item)]
        state["shown"] = shown = sort_items(shown)
        tree.configure(displaycolumns=[
            c[0] for c in columns if c[0] != "check" and not (grouped and c[0] == "section")
        ])
        for name, label, _, anchor in columns:
            arrow = (" ▼" if state["sort"][1] else " ▲") if name == state["sort"][0] else ""
            tree.heading(name, text=label + arrow, anchor=anchor)

        def add(ids):
            for idx in ids:
                tree.insert("", "end", iid=str(idx))
                draw_row(idx)

        if grouped:
            members = {}
            for idx in shown:
                members.setdefault(state["items"][idx].section, []).append(idx)
            for section in sorted(members):
                tree.insert("", "end", iid=f"s{section}")
                refresh_section(section)
                if section not in state["collapsed"]:
                    add(members[section])
        else:
            add(shown)
        tree.yview_moveto(0)
        update_totals()

    def fold(section):
        """Fold a section's items away, or show them again."""
        place = tree.yview()[0]
        state["collapsed"].symmetric_difference_update({section})
        refresh()
        tree.update_idletasks()
        tree.yview_moveto(place)
        tree.selection_set(f"s{section}")
        tree.focus(f"s{section}")

    def toggle_items(ids):
        """Tick or untick several items, as the box for them all would."""
        finish_edit()
        wanted, ticked = box_items(ids)
        tick = any(not i.include for i in wanted)
        for item in wanted if tick else ticked:
            item.include = tick
        hint()
        for idx in ids:
            draw_row(idx)
        for section in {state["items"][idx].section for idx in ids}:
            refresh_section(section)
        update_totals()

    def toggle_section(section):
        toggle_items(section_ids(section))

    # --- ticking items and changing quantities
    def toggle(idx):
        item = state["items"][idx]
        if item.qty is None:
            start_edit(idx)  # nothing to order until there is a quantity
            return
        hint()
        item.include = not item.include
        refresh_row(idx)
        update_totals()

    def start_edit(idx):
        finish_edit()
        item = state["items"][idx]
        if not item.key:
            hint("This item has no PLU in the flight file, so it can't be ordered.", True)
            return
        editor.open(str(idx), "qty", "" if item.qty is None else _format_qty(item.qty))
        hint("Type the quantity and press Enter. Clear it to leave the item out.")

    def edited(iid, _, text):
        """Take the quantity typed. False if it isn't usable."""
        hint()
        if text is None:
            return True
        item = state["items"][int(iid)]
        value = _to_number(text)
        if value is None:
            hint(f"'{text}' isn't a number, so the quantity wasn't changed.", True)
            return False
        if text:
            value = round(value, 6)
            if value != item.qty or not item.include:
                item.qty, item.include = value, True
        else:
            item.include = False
        refresh_row(int(iid))
        update_totals()
        return True

    editor = CellEditor(tree, edited, "center")

    def finish_edit():
        """Apply the quantity being changed, if any. False if it isn't usable."""
        return editor.close()

    def on_click(event):
        region = tree.identify_region(event.x, event.y)
        row = tree.identify_row(event.y)
        if region not in ("cell", "tree") or not row:
            return None
        finish_edit()
        number = int(tree.identify_column(event.x)[1:])
        col = tree["displaycolumns"][number - 1] if number else "check"
        tree.selection_set(row)
        tree.focus(row)
        tree.focus_set()
        if row.startswith("s"):
            (toggle_section if col == "check" else fold)(int(row[1:]))
        elif col == "check":
            toggle(int(row))
        elif col == "qty":
            start_edit(int(row))
        return "break"

    def on_key(item_action, section_action):
        def handler(_):
            row = tree.focus()
            if row and tree.exists(row):
                if row.startswith("s"):
                    section_action(int(row[1:]))
                else:
                    item_action(int(row))
            return "break"
        return handler

    tree.bind("<Button-1>", on_click)
    tree.bind("<space>", on_key(toggle, toggle_section))
    tree.bind("<Return>", on_key(start_edit, fold))
    tree.bind("<F2>", on_key(start_edit, fold))

    # --- output folder
    def browse_output():
        current = out_var.get().strip() or default_order_folder(state["flight"])
        path = filedialog.askdirectory(
            title="Choose the folder for the order files",
            initialdir=current if os.path.isdir(current) else os.path.dirname(current) or None,
        )
        if path:
            out_var.set(os.path.normpath(path))
            set_setting("order_folder", out_var.get())
            _show_end(out_entry)

    def default_output():
        set_setting("order_folder", None)
        out_var.set(os.path.normpath(default_order_folder(state["flight"])))
        _show_end(out_entry)

    def split_changed():
        set_setting("split_by_supplier", split_var.get())
        out_hint.configure(text=OUT_HINTS[split_var.get()])
        update_totals()

    OUT_HINTS = {
        False: "Each section is saved as its own CSV in this folder.",
        True: "Each section is saved as one CSV per supplier, e.g. "
              "'#1 P&G ... - WAREHOUSE.csv', in this folder.",
    }

    out_row = ttk.Frame(body)
    out_row.grid(row=4, column=0, sticky="ew", pady=(12, 0))
    out_row.columnconfigure(1, weight=1)
    ttk.Label(out_row, text="Output folder:").grid(row=0, column=0, sticky="w")
    out_entry = ttk.Entry(out_row, textvariable=out_var, width=56)
    out_entry.grid(row=0, column=1, sticky="ew", padx=6)
    # Keep the folder name (end of a long path) visible once the page is laid out
    out_entry.bind("<Configure>", lambda e: _show_end(out_entry))
    ttk.Button(out_row, text="Browse…", command=browse_output).grid(row=0, column=2)
    ttk.Button(out_row, text="Default", command=default_output).grid(row=0, column=3, padx=(6, 0))
    out_hint = ttk.Label(out_row, text=OUT_HINTS[split_var.get()], style="Hint.TLabel")
    out_hint.grid(row=1, column=0, columnspan=2, sticky="w", pady=(4, 0))
    ttk.Checkbutton(
        out_row, text="One file per supplier", variable=split_var, command=split_changed
    ).grid(row=1, column=2, columnspan=2, sticky="e", pady=(4, 0))

    # --- action + result
    def show_details():
        items = state["items"]
        for name in ("failed", "check", "not needed"):
            if any(FILTERS[name][1](i) for i in items):
                break
        else:
            name = "all"
        search_var.set("")
        section_var.set(ALL_SECTIONS)
        filter_var.set(name)
        refresh()

    def generate():
        if not finish_edit():
            return
        sections, items = state["sections"], state["items"]
        if not any(i.include for i in items):
            return  # the edit just finished left nothing to order
        folder = out_var.get().strip()
        jobs = []  # (path, rows) for every file the sections could have
        for i, name in enumerate(section_file_names(sections)):
            if split_var.get():
                base = name[: -len(".csv")]
                suppliers = dict.fromkeys(supplier_key(it.supplier) for it in items if it.section == i)
                for sup in suppliers:
                    safe = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "-", sup)
                    jobs.append((os.path.join(folder, f"{base} - {safe}.csv"), order_lines(items, i, sup)))
            else:
                jobs.append((os.path.join(folder, name), order_lines(items, i)))
        todo = [(path, rows) for path, rows in jobs if rows]
        # Files from an earlier run that now have nothing to order
        stale = [p for p, rows in jobs if not rows and os.path.exists(p)]

        def full(path):
            return os.path.normcase(os.path.abspath(path))

        clash = {full(p) for p, _ in todo} & {full(p) for p in state["sources"]}
        if clash:
            messagebox.showerror(
                APP_NAME,
                "An order file would replace an input file. Choose another output folder.\n\n"
                + "\n".join(sorted(clash)),
            )
            return
        existing = sum(os.path.exists(p) for p, _ in todo)
        if existing and not messagebox.askyesno(
            APP_NAME,
            f"{_plural(existing, 'order file')} already in this folder will be replaced.\n"
            f"Continue?\n\n{folder}",
        ):
            return

        try:
            os.makedirs(folder, exist_ok=True)
        except OSError as e:
            messagebox.showerror(APP_NAME, f"Could not create the output folder:\n{e}")
            return
        written, failed = [], []  # written: rows of each file; failed: messages
        for path, rows in todo:
            try:
                write_order(rows, path)
                written.append(rows)
            except PermissionError:
                failed.append(f"{os.path.basename(path)} (is it open in Excel?)")
            except OSError as e:
                failed.append(f"{os.path.basename(path)} ({e.strerror or e})")

        def count(test):
            return sum(1 for i in items if test(i))

        parts = [
            f"{n} {label.lower()}" for n, label in (
                (count(lambda i: i.status == NOT_NEEDED and not i.include), "not needed"),
                (count(lambda i: i.status == FAILED and not i.include), "couldn't be calculated"),
                (count(lambda i: i.status == ORDER and not i.include), "left out by you"),
                (count(lambda i: i.include and i.changed), "changed or added by you"),
                (count(FILTERS["check"][1]), "to check"),
            ) if n
        ]
        message = folder
        if parts:
            message += f"\n\nItems: {', '.join(parts)}."
        empty = sum(not order_lines(items, i) for i in range(len(sections)))
        if empty:
            message += f"\n\n{_plural(empty, 'section')} had nothing to order, so no file was made."

        def listed(names):
            return "\n".join(names[:10]) + (f"\n…and {len(names) - 10} more" if len(names) > 10 else "")

        if stale:
            message += (
                "\n\nOlder files with nothing to order now are still in the folder:\n"
                + listed([os.path.basename(p) for p in stale])
            )
        if failed:
            message += "\n\nCould not be written:\n" + listed(failed)
        _result_dialog(
            root,
            f"{_plural(len(written), 'file')} generated with "
            f"{_plural(sum(map(len, written)), 'item')} to order",
            message,
            [("Open folder", lambda: os.startfile(folder)), ("View details", show_details)],
            warn=bool(failed),
        )

    run, set_reason = _footer(frm, "Generate", generate, go_back)
    out_var.trace_add("write", lambda *_: update_totals())
    search_var.trace_add("write", _search_trace(search_entry, refresh))
    section_var.trace_add("write", refresh)
    update_totals()

    def start(flight, sections, table, planogram, threshold, stock_path):
        old, new = state["inputs"], (flight, sections, table, planogram, threshold)
        state["sources"] = [p for p in (flight, stock_path) if p]
        if (
            old and old[0] == flight and old[2] is table and old[3:] == new[3:]
            and len(old[1]) == len(sections) and all(a is b for a, b in zip(old[1], sections))
        ):
            refresh()
            return True  # nothing changed: keep the user's ticks and quantities
        if any(i.changed for i in state["items"]) and not messagebox.askyesno(
            APP_NAME,
            "The order will be worked out again, so the changes you made on the Review page "
            "will be lost.\nContinue?",
        ):
            return False
        if flight != state["flight"]:
            # The folder chosen last time, else one named after the flight file
            out_var.set(remembered_dir("order_folder") or os.path.normpath(default_order_folder(flight)))
        state.update(
            flight=flight, sections=sections, inputs=new,
            items=calculate_orders(sections, table, table.columns[planogram], threshold),
        )
        filter_var.set("order" if any(i.include for i in state["items"]) else "all")
        state["collapsed"], state["sort"] = set(), (None, False)
        titles = []
        for s in sections:
            same = sum(1 for other in sections[: len(titles)] if other.title == s.title)
            name = split_section_title(s.title)[0]
            titles.append(f"{name} ({same + 1})" if same else name)
        section_box.configure(values=(ALL_SECTIONS, *titles))
        section_var.set(ALL_SECTIONS)
        search_var.set("")
        hint()
        refresh()
        return True

    return Page(frm, run, go_back, None, start)


def build_export_page(parent, root, go_home):
    """Open an exported order, change its order quantities and save a PLU, QTY CSV."""
    import subprocess
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    frm, body = _page(parent, "Order from export", go_home)
    body.columnconfigure(0, weight=1)
    body.rowconfigure(2, weight=1)
    in_var, out_var, search_var = tk.StringVar(), tk.StringVar(), tk.StringVar()
    hint_var, total_var, notes_var = tk.StringVar(), tk.StringVar(), tk.StringVar()
    ALL_SUPPLIERS = "All suppliers"
    supplier_var = tk.StringVar(value=ALL_SUPPLIERS)
    DAYS_FORMULA = (f"{DAYS_ON_HAND_HEADER} = ({ORDER_QTY_HEADER} + {SOH_HEADER} + "
                    f"{ON_ORDER_LABEL}) ÷ ({EXP_HEADER} ÷ {DAYS_PER_EXP}), rounded up\n"
                    f"Yellow: under {EXPORT_DAYS_LOW} days  ·  Green: {EXPORT_DAYS_LOW} to "
                    f"{EXPORT_DAYS_HIGH}  ·  Red: over {EXPORT_DAYS_HIGH}\n"
                    f"{ORDER_QTY_HEADER} starts at what brings it closest to {TARGET_DAYS} "
                    f"days, in whole {MULTIPLE_LOCK_HEADER}s (at least one)")
    state = {
        "table": None, "auto_out": "",
        "paths": [],  # the files open, in the order opened: item.source indexes them
        "added": [],  # per file: the columns it didn't have, which were added
        "orders": [],  # per file: the order exported ('5079 A5 Draft'), "" if not known
        "labels": [],  # per file: what it is called on the page, see export_file_labels
        # The Supplier filter's choices: text -> the supplier names it shows (see
        # supplier_choices); empty when the files have no Supplier column
        "suppliers": {},
        "file_on": [],  # per file: a BooleanVar, whether the Files filter shows its rows
        # Indexes of the items listed, in display order: those that pass the search and
        # the supplier filter, and the deleted ones too if they are shown
        "shown": [],
        "sort": (None, False),  # column index or None (file order), descending
        # Each step: [(item index, "qty", Order Quantity before), (item index, "deleted",
        # None) or (item index, "undeleted", None)]
        "undo": [],
        "natural": [],  # per column: (width wanted for the values, for the heading)
        "pos": {},  # item index -> place in the list, for the stripes
        "saved": None,  # order_state() when the file was loaded or the order last saved
    }

    # --- input
    in_row = ttk.Frame(body)
    in_row.grid(row=0, column=0, sticky="ew")
    in_row.columnconfigure(1, weight=1)
    ttk.Label(in_row, text="Exported files:").grid(row=0, column=0, sticky="w")
    in_entry = _path_entry(in_row, in_var)
    in_entry.grid(row=0, column=1, sticky="ew", padx=6)
    ttk.Button(in_row, text="Browse…", command=lambda: browse_input()).grid(row=0, column=2)
    add_btn = ttk.Button(in_row, text="Add…", command=lambda: browse_input(add=True))
    add_btn.grid(row=0, column=3, padx=(6, 0))
    ttk.Label(
        in_row, style="Hint.TLabel",
        text=f"Needs {', '.join(EXPORT_HEADERS[:-1])} and {EXPORT_HEADERS[-1]} columns. "
             f"Browse… opens one or more files; Add… opens more beside those open.",
    ).grid(row=1, column=1, columnspan=3, sticky="w", padx=6)
    in_var.trace_add("write", lambda *_: _show_end(in_entry))

    tools = ttk.Frame(body)
    tools.grid(row=1, column=0, sticky="ew", pady=(12, 8))
    tools.columnconfigure(0, weight=1)

    # Filters: which rows are listed (and saved)
    find_box = ttk.LabelFrame(tools, text=" Show ", padding=(_px(10), _px(4), _px(10), _px(8)))
    find_box.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
    find_box.columnconfigure(1, weight=1)
    ttk.Label(find_box, text="Search:").grid(row=0, column=0)
    search_entry = ttk.Entry(find_box, textvariable=search_var)
    search_entry.grid(row=0, column=1, sticky="ew", padx=(6, 0))
    search_entry.bind("<Return>", lambda e: "break")  # filter only, don't save
    search_entry.bind("<Escape>", lambda e: search_var.set("") or "break")
    clear_btn = ttk.Button(find_box, text="✕", width=3, command=lambda: search_var.set(""))
    clear_btn.grid(row=0, column=2, padx=(4, 16))
    search_var.trace_add("write", _search_trace(search_entry, lambda: refresh()))
    ttk.Label(find_box, text="Supplier:").grid(row=0, column=3)
    supplier_box = ttk.Combobox(
        find_box, textvariable=supplier_var, state="disabled", width=20, height=15,
        values=(ALL_SUPPLIERS,),
    )
    supplier_box.grid(row=0, column=4, padx=(6, 0))
    supplier_var.trace_add("write", lambda *_: refresh())
    # Deleted rows, and those loading left out, listed greyed out so they can be put back
    show_deleted = tk.BooleanVar(value=False)
    ttk.Checkbutton(find_box, text="Show deleted items", variable=show_deleted).grid(
        row=1, column=0, columnspan=5, sticky="w", pady=(_px(6), 0)
    )
    show_deleted.trace_add("write", lambda *_: (fit_plu(), refresh(keep_place=True)))
    # Files: a chip for each open file, always in view under the filters. A click on
    # the name shows only that file's rows (again, all files'); a click on its tick box
    # (or Ctrl+click) adds or takes away the file, so a few can be picked by mouse
    files_bar = ttk.Frame(tools)
    files_bar.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(_px(10), 0))
    files_parts = {"label": ttk.Label(files_bar, text="Files:"), "all": None, "chips": [],
                   "hint": ttk.Label(files_bar, style="Hint.TLabel",
                                     text="Click a file to see only it  ·  "
                                          "click its box to add it or take it away")}

    def file_on():
        return [v.get() for v in state["file_on"]]

    def chip_label(n):
        """A file's chip: its order's name (else its file name without .xlsx), and how
        many rows it has."""
        name = state["labels"][n]
        if len(name) > 32:
            name = name[:31] + "…"
        rows = sum(1 for i in state["table"].items if i.source == n and not i.left_out)
        return f" {name}   {rows:,}"

    def chip_click(chip, n, event):
        """On the tick box, or with Ctrl: add or take away the file. Otherwise the
        chip's own command: only this file."""
        if event.state & 0x4 or event.x < _px(10) + root.checks[CHECKED].width() + _px(6):
            toggle_file(n)
            return "break"
        return None

    def update_files():
        """Make the chips again for the files open; none for just one file."""
        for chip in files_parts["chips"]:
            chip.destroy()
        if files_parts["all"]:
            files_parts["all"].destroy()
        files_parts["chips"], files_parts["all"] = [], None
        if len(state["paths"]) <= 1:
            files_bar.grid_remove()
            return
        all_rows = sum(1 for i in state["table"].items if not i.left_out)
        files_parts["all"] = ttk.Button(files_bar, command=lambda: show_all_files(),
                                        text=f"All files   {all_rows:,}", takefocus=0)
        for n in range(len(state["paths"])):
            chip = ttk.Button(files_bar, text=chip_label(n), compound="left", takefocus=0,
                              command=lambda n=n: pick_file(n))
            chip.bind("<Button-1>", lambda e, c=chip, n=n: chip_click(c, n, e))
            files_parts["chips"].append(chip)
        files_bar.grid()
        style_files()
        flow_files()

    def style_files():
        """The files shown are tinted and ticked; All files is when all of them are."""
        on = file_on()
        if files_parts["all"] is None:
            return
        files_parts["all"].configure(style="ChipOn.TButton" if all(on) else "Chip.TButton")
        for chip, shown in zip(files_parts["chips"], on):
            chip.configure(style="ChipOn.TButton" if shown else "Chip.TButton",
                           image=getattr(root, "chip_check", root.checks[CHECKED]) if shown
                           else root.checks[UNCHECKED])

    def flow_files(_=None):
        """Lay the bar's parts out left to right, onto more lines when they don't fit."""
        parts = [files_parts["label"], files_parts["all"], *files_parts["chips"],
                 files_parts["hint"]]
        if parts[1] is None:
            return
        width, gap = max(files_bar.winfo_width(), _px(200)), _px(8)
        lines, x = [[]], 0  # [(part, x)] for each line
        for part in parts:
            w = part.winfo_reqwidth()
            if x and x + w > width:
                lines.append([])
                x = 0
            lines[-1].append((part, x))
            x += w + gap + (_px(8) if part is parts[1] else 0)  # All files a little apart
        y = 0
        for line in lines:  # each part centred on its line
            height = max(part.winfo_reqheight() for part, _ in line)
            for part, x in line:
                part.place(x=x, y=y + (height - part.winfo_reqheight()) // 2)
            y += height + gap
        files_bar.configure(height=y - gap)

    files_bar.bind("<Configure>", flow_files, add="+")

    def files_changed():
        style_files()
        refresh()

    def show_all_files():
        for var in state["file_on"]:
            var.set(True)
        files_changed()

    def show_only_file(n):
        """Show the rows of one file, the n-th open, and no other's."""
        for i, var in enumerate(state["file_on"]):
            var.set(i == n)
        files_changed()

    def pick_file(n):
        """Click a file: only its rows; clicked again when it is the only one, all files."""
        on = file_on()
        if on[n] and sum(on) == 1:
            show_all_files()
        else:
            show_only_file(n)

    def toggle_file(n):
        """A file's tick box (or Ctrl+click on it): add it to the files shown or take it
        away. The last file shown can't be taken away."""
        on = file_on()
        if on[n] and sum(on) == 1:
            return
        state["file_on"][n].set(not on[n])
        files_changed()

    update_files()

    # Set the order quantities for a Days On Hand
    days_box = ttk.LabelFrame(
        tools, text=" Set order quantities ", padding=(_px(10), _px(4), _px(10), _px(8))
    )
    days_box.grid(row=0, column=1, sticky="nsew")
    days_var = tk.StringVar(value=str(TARGET_DAYS))
    ttk.Label(days_box, text=f"Target {DAYS_ON_HAND_HEADER.lower()}:").grid(row=0, column=0)
    days_entry = ttk.Entry(days_box, textvariable=days_var, width=5, justify="center")
    days_entry.grid(row=0, column=1, padx=6)
    days_entry.bind("<Return>", lambda e: apply_days() or "break")  # don't save
    apply_btn = ttk.Button(
        days_box, text="Apply to all", style="Accent.TButton", command=lambda: apply_days()
    )
    apply_btn.grid(row=0, column=2)
    none_btn = ttk.Button(days_box, text="Select none", command=lambda: select_none())
    none_btn.grid(row=0, column=3, padx=(6, 0))
    undo_btn = ttk.Button(days_box, text="↶ Undo", command=lambda: undo())
    undo_btn.grid(row=0, column=4, padx=(6, 0))

    # --- the editor
    list_box = ttk.Frame(body)
    list_box.grid(row=2, column=0, sticky="nsew")
    list_box.columnconfigure(0, weight=1)
    list_box.rowconfigure(0, weight=1)
    # Drawn on a Canvas, so it scrolls smoothly with its coloured cells and buttons
    tree = CanvasList(list_box)
    # The heading row is as high as the hidden #0 heading: two lines, so long headings
    # can wrap. The height is only worked out when the style is set, so set it again.
    tree.heading("#0", text="\n")
    tree.configure(style="Treeview")
    tree.grid(row=0, column=0, sticky="nsew")
    _empty_hint(tree, lambda: "No items match the search and filters." if state["table"]
                else "Choose one or more exported order files with Browse…, or drop them "
                     "onto this window.")

    def cell_color(iid, column):
        """Days On Hand: yellow below the range, green in it, red above. Active Plano
        Facings HZ: a colour for each number, see FACINGS_COLORS. Unit Cost: an alert
        icon above HIGH_UNIT_COST."""
        table = state["table"]
        item = table.items[int(iid)]
        if item.deleted:
            return None  # greyed out
        if column == f"c{table.days}":
            return days_band(item.days)
        if table.cost is not None and column == f"c{table.cost}":
            return "cost_high" if high_cost(item.cells[table.cost]) else None
        if column == f"c{table.facings}":
            return facings_color(item.cells[table.facings])
        return None

    def can_step(iid, direction):
        """+ always; − only while the quantity stays above 0. While the row's quantity is
        being typed, the typed value counts (a click applies it first); neither when it
        isn't a whole number, as it can't be applied."""
        table = state["table"]
        item = table.items[int(iid)]
        qty = item.qty
        if editor.entry is not None and editor.cell[0] == iid:
            qty, _, problem = check(item, table.qty, editor.entry.get().strip())
            if problem:
                return False
        return direction > 0 or (qty or 0) - lock_step(item.lock) > 0

    def file_qty(item):
        """The Order Quantity in the item's exported file, or None if it had none (no
        column, or a blank cell)."""
        return item.read

    def qty_note(iid, column):
        """Beside an Order Quantity that isn't the exported file's: what the file had."""
        table = state["table"]
        if column != f"c{table.qty}":
            return None
        item = table.items[int(iid)]
        value = file_qty(item)
        if value is None or (item.qty or 0) == value:
            return None
        return f"file {_format_qty(value)}"

    tree.badge_of, tree.can_step, tree.note_of = cell_color, can_step, qty_note
    tree.on_step = lambda iid, direction: step_qty(iid, direction)

    # An open entry moves with its cell as the list scrolls
    def scrolled():
        editor.follow()
        hide_tip()  # it was about the row that was under the mouse

    _scrollbar(tree, "vertical", 0, 1, scrolled)
    _scrollbar(tree, "horizontal", 1, 0, scrolled)

    # Tips shown after the mouse rests: on the Days On Hand heading, its formula; on a
    # deleted row, why it is out of the order and how to put it back
    tip = {"after": None, "window": None, "about": None}

    def hide_tip(_=None):
        if tip["after"]:
            tree.after_cancel(tip["after"])
        if tip["window"]:
            tip["window"].destroy()
        tip.update(after=None, window=None, about=None)

    def show_tip(text):
        tip["after"] = None
        x, y = tree.frame.winfo_pointerxy()
        tip["window"] = _tip_window(tree.frame, text, x + _px(12), y + _px(20))

    def deleted_why(item):
        """Why a deleted item is out of the order, and how to put it back."""
        table = state["table"]
        if item.left_out == ExportItem.ON_ORDER:
            why = (f"Left out on loading: already on order "
                   f"({ON_ORDER_LABEL} {item.cells[table.on_order] or 'blank'}).")
        elif item.left_out == ExportItem.NO_DAYS:
            soh, exp = item.cells[table.soh], item.cells[table.exp]
            cause = (f"{SOH_HEADER} is {soh or 'blank'}" if _to_number(soh) is None
                     else f"{EXP_HEADER} is {exp or 'blank'}")
            why = f"Left out on loading: {DAYS_ON_HAND_HEADER} can't be worked out ({cause})."
        else:
            why = "Deleted."
        return why + f"\nPress Restore, or change its {ORDER_QTY_HEADER}, to order it."

    def tip_about(event):
        """(what the tip under the mouse is about, its text, delay in ms), or None."""
        table = state["table"]
        if table is None:
            return None
        region = tree.identify_region(event.x, event.y)
        if region in ("heading", "separator"):
            number = tree.identify_column(event.x)[1:]
            columns = tree["displaycolumns"]
            if (number.isdigit() and 0 < int(number) <= len(columns)
                    and columns[int(number) - 1] == f"c{table.days}"):
                return "days", DAYS_FORMULA, 1000
        elif region == "cell":
            row = tree.identify_row(event.y)
            if row.isdigit() and table.items[int(row)].deleted:
                return row, deleted_why(table.items[int(row)]), 600
        return None

    def tip_motion(event):
        about = tip_about(event)
        if about is None or about[0] != tip["about"]:
            hide_tip()
            if about is not None:
                tip["about"] = about[0]
                tip["after"] = tree.after(about[2], lambda: show_tip(about[1]))

    tree.bind("<Motion>", tip_motion, add="+")
    tree.bind("<Leave>", hide_tip, add="+")
    frm.bind("<Unmap>", hide_tip, add="+")

    def recolor(colors):
        # Striped rows; changed rows tinted; rows not being ordered greyed out
        tree.tag_configure("stripe", background=colors["stripe"])
        tree.tag_configure("changed", background=colors["on"])
        tree.tag_configure("none", foreground=colors["off"])
        tree.tag_configure("deleted", foreground=colors["off"])

    root.on_theme.append(recolor)

    info_row = ttk.Frame(body)
    info_row.grid(row=3, column=0, sticky="ew", pady=(8, 0))
    info_row.columnconfigure(0, weight=1)
    status_var = tk.StringVar()
    ttk.Label(info_row, textvariable=total_var, style="Total.TLabel").grid(
        row=0, column=0, sticky="w"
    )
    ttk.Label(info_row, textvariable=status_var, style="Hint.TLabel").grid(
        row=0, column=1, sticky="e"
    )
    hint_lbl = ttk.Label(info_row, textvariable=hint_var, style="Hint.TLabel")
    hint_lbl.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(4, 0))
    notes_lbl = ttk.Label(info_row, textvariable=notes_var, style="Hint.TLabel")
    notes_lbl.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(2, 0))

    def wrap_labels(event):
        for label in (hint_lbl, notes_lbl):  # long messages go onto more lines
            label.configure(wraplength=max(event.width - _px(4), _px(200)))

    info_row.bind("<Configure>", wrap_labels, add="+")

    def hint(text="", warn=False):
        if not text:
            table = state["table"]
            if table is None and root.can_drop:
                text = "You can also drop files onto this window."
        hint_var.set(text)
        hint_lbl.configure(style="Warn.TLabel" if warn else "Hint.TLabel")
        if text:  # no empty line when there is nothing to say
            hint_lbl.grid()
        else:
            hint_lbl.grid_remove()

    def show_notes():
        """What loading the file did: rows left out, columns added. On one line: the
        details are in the tips (a left-out row's, the Days On Hand heading's)."""
        table, notes = state["table"], []
        if table is not None:
            causes = [f"{n:,} {why}" for n, why in (
                (table.on_order_out, "on order"),
                (table.removed, f"without {DAYS_ON_HAND_HEADER}"),
            ) if n]
            if causes:
                notes.append(f"{_plural(table.on_order_out + table.removed, 'row')} left out "
                             f"({', '.join(causes)})  ·  Tick Show deleted items to see them")
            missing = {}  # columns added -> the files that hadn't got them
            for path, added in zip(state["paths"], state["added"]):
                if added:
                    missing.setdefault(tuple(added), []).append(os.path.basename(path))
            for added, names in missing.items():
                where = "the file" if len(state["paths"]) == 1 else ", ".join(names)
                notes.append(f"No {' or '.join(added)} column in {where}, so "
                             f"{'it was' if len(added) == 1 else 'they were'} added")
        notes_var.set("  ·  ".join(notes))
        (notes_lbl.grid if notes else notes_lbl.grid_remove)()

    # --- display
    def row_values(item):
        table = state["table"]
        values = list(item.cells)
        values[table.qty] = "" if item.qty is None else _format_qty(item.qty)
        if _to_number(values[table.lock]) == 1:
            values[table.lock] = "-"  # a lock of 1 is no lock
        if table.cost is not None:
            values[table.cost] = format_unit_cost(values[table.cost])
        return values

    def draw_row(idx):
        item = state["table"].items[idx]
        if tree.exists(str(idx)):
            tags = []
            if item.changed and not item.deleted:
                tags.append("changed")
            elif state["pos"].get(idx, 0) % 2:
                tags.append("stripe")
            if item.deleted:
                tags.append("deleted")
            elif not item.qty or item.qty <= 0:
                tags.append("none")
            tree.item(str(idx), values=row_values(item), tags=tags)

    def redraw_all():
        """Draw every listed row again, e.g. so the stripes alternate after rows go."""
        state["pos"] = {idx: n for n, idx in enumerate(state["shown"])}
        for idx in state["shown"]:
            draw_row(idx)

    def heading_lines(label, arrow):
        """A heading on up to two lines, the arrow on the shorter one so it takes no room."""
        lines = _two_lines(label).split("\n")
        shorter = min(range(len(lines)), key=lambda n: len(lines[n]))
        lines[shorter] += arrow
        return lines

    def heading_text(i):
        """A column's heading, with the sort arrow if sorted by it."""
        col, descending = state["sort"]
        arrow = (" ▼" if descending else " ▲") if i == col else ""
        return "\n".join(heading_lines(heading_label(i), arrow))

    def heading_label(i):
        """The column's name; the one column that can be changed is marked ✎."""
        table = state["table"]
        return f"✎ {table.headers[i]}" if i == table.qty else table.headers[i]

    def setup_columns():
        """Make the list's columns for a newly read table."""
        from tkinter import font

        table = state["table"]
        tree.stepper = f"c{table.qty}"
        # Deleted rows (listed when shown) have a Restore button before their PLU
        tree.row_button = {
            "column": f"c{table.plu}", "text": "↺ Restore", "press": restore_one,
            "shown": lambda iid: state["table"].items[int(iid)].deleted,
        }
        names = font.names()
        cell_font = font.nametofont("TkDefaultFont")
        head_font = font.nametofont("TkHeadingFont" if "TkHeadingFont" in names else "TkDefaultFont")
        ids = [f"c{i}" for i in range(len(table.headers))]
        tree.configure(columns=ids, displaycolumns=ids)
        natural = []
        sample = [row_values(it) for it in table.items[:500]]
        for i in range(len(table.headers)):
            # Measuring text is slow; the widest is nearly always among the longest
            longest = sorted({str(r[i]) for r in sample}, key=len, reverse=True)[:5]
            content = max((cell_font.measure(v) for v in longest), default=0)
            heading = max(
                head_font.measure(line) for line in heading_lines(heading_label(i), " ▼")
            )
            if i == table.qty:
                content += tree.stepper_room()  # the − and + buttons at its two ends
                # and "file 12" beside a quantity that isn't the exported file's
                widest = max((it.read or 0 for it in table.items), default=0)
                content += tree.note_room(f"file {_format_qty(widest)}")
            if i == table.cost and any(high_cost(it.cells[i]) for it in table.items):
                content += tree.icon_room()  # an alert icon beside the value
            natural.append((content + _px(16), heading + _px(14)))
            numeric = table.numeric[i] or i in (table.qty, table.days)
            tree.column(
                ids[i], minwidth=_px(20), stretch=False,
                anchor="center" if numeric and i != table.plu else "w",
            )
            tree.heading(ids[i], command=lambda c=i: sort_by(c))
        state["natural"] = natural
        state["plu_natural"] = natural[table.plu]
        fit_plu()

    def fit_plu():
        """Room in the PLU column for the Restore buttons while deleted rows are shown."""
        table = state["table"]
        if table is None or not state["natural"]:
            return
        content, heading = state["plu_natural"]
        if show_deleted.get():
            content += tree.row_button_room()
        state["natural"][table.plu] = (content, heading)
        fit_columns()

    def fit_columns(_=None):
        """Size the columns to fill the list's width, so all of them show without scrolling.

        Each column gets what its values and heading need when there is room. When there
        isn't, the text columns (descriptions ...) give up space down to a minimum, then
        the headings of the other columns are cut short.
        """
        table, natural = state["table"], state["natural"]
        if table is None or not natural:
            return
        space = tree.winfo_width() - _px(4)
        if space <= 1:
            return
        full = [max(c, h) for c, h in natural]
        text_cols = [i for i in range(len(natural)) if not table.numeric[i] and i != table.plu]
        if sum(full) <= space:
            widths = full
            extra = space - sum(widths)
            grow = text_cols or list(range(len(widths)))
            total = sum(natural[i][0] for i in grow) or 1
            for i in grow:  # spare room goes to the text columns, the wider the more
                widths[i] += int(extra * natural[i][0] / total)
        else:
            widths = list(full)
            others = [i for i in range(len(widths)) if i not in text_cols]
            # Text columns share what the others leave, in proportion to their width,
            # down to a minimum
            least = [min(_px(90), full[i]) for i in text_cols]
            room = space - sum(full[i] for i in others)
            if room < sum(least):
                widths = [natural[i][0] if i in others else full[i] for i in range(len(full))]
                for n, i in enumerate(text_cols):
                    widths[i] = least[n]
                # The others' headings are cut short, in proportion to how much they want
                room = space - sum(least)
                values = sum(widths[i] for i in others)
                want = {i: full[i] - widths[i] for i in others}
                share = min(max(room - values, 0) / (sum(want.values()) or 1), 1)
                for i in others:
                    widths[i] += int(want[i] * share)
            else:
                # The description first, as far as the others' minimum allows
                lowest = dict(zip(text_cols, least))
                first = [i for i in text_cols
                         if _header_key(table.headers[i]) == _header_key(DESCRIPTION_HEADER)][:1]
                for i in first:
                    widths[i] = min(full[i], room - sum(v for j, v in lowest.items() if j != i))
                    room -= widths[i]
                # The other text columns: their minimum, then a share of what's left
                rest = [i for i in text_cols if i not in first]
                spare = room - sum(lowest[i] for i in rest)
                want = sum(full[i] - lowest[i] for i in rest) or 1
                for i in rest:
                    widths[i] = lowest[i] + int((full[i] - lowest[i]) * min(spare / want, 1))
        # Whatever is still too wide comes off the widest columns
        excess = sum(widths) - space
        while excess > 0:
            i = max(range(len(widths)), key=widths.__getitem__)
            cut = min(excess, widths[i] - _px(20), max(widths[i] // 10, 1))
            if cut <= 0:
                break  # too narrow a window for all the columns: it scrolls
            widths[i] -= cut
            excess -= cut
        for i, width in enumerate(widths):
            tree.column(f"c{i}", width=max(width, _px(20)))

    tree.bind("<Configure>", fit_columns, add="+")

    def sort_key(col):
        """Key for sorting by a column: None for blanks, which go last either way."""
        table = state["table"]

        def key(idx):
            item = table.items[idx]
            if col == table.qty:
                return None if item.qty is None else (0, item.qty)
            if col == table.days:
                return None if item.days is None else (0, item.days)
            text = item.cells[col]
            if not text:
                return None
            number = _to_number(text)
            # Numbers by value, then text such as '?'
            return (0, number) if number is not None else (1, _natural_key(text))

        return key

    def in_order(item):
        """Whether an item passes the search and the supplier filter: these are the rows
        saved and totalled. Deleted ones aren't."""
        return not item.deleted and matches(item)

    def order_rows():
        """Indexes of the items that are saved and totalled, in file order."""
        table = state["table"]
        return [n for n, item in enumerate(table.items) if in_order(item)]

    def listed(item):
        """Whether an item is listed: it passes the search and the supplier filter, and
        isn't deleted unless deleted items are shown."""
        return (show_deleted.get() or not item.deleted) and matches(item)

    def matches(item):
        """Whether an item passes the search, the supplier filter and the Files filter."""
        table = state["table"]
        if not state["file_on"][item.source].get():
            return False
        chosen = state["suppliers"].get(supplier_var.get())
        if (table.supplier is not None and chosen is not None
                and item.cells[table.supplier] not in chosen):
            return False
        text = " ".join(item.cells).upper()
        return all(word in text for word in search_var.get().upper().split())

    def refresh(*_, keep_place=False):
        """List the items that pass the search and the filters, in the chosen order."""
        editor.close()
        place = tree.yview()[0]
        tree.delete(*tree.get_children())
        table = state["table"]
        if table is None:
            state["shown"] = []
            update_totals()
            return
        shown = [i for i, item in enumerate(table.items) if listed(item)]
        col, descending = state["sort"]
        if col is not None:
            keys = {i: sort_key(col)(i) for i in shown}
            rest = sorted((i for i in shown if keys[i] is not None), key=keys.get, reverse=descending)
            shown = rest + [i for i in shown if keys[i] is None]
        state["shown"] = shown
        for i in range(len(table.headers)):
            tree.heading(f"c{i}", text=heading_text(i), anchor=tree.column(f"c{i}", "anchor"))
        for idx in shown:
            tree.insert("", "end", iid=str(idx))
        redraw_all()
        tree.yview_moveto(place if keep_place else 0)
        update_totals()

    def sort_by(col):
        """Sort up, then down, then back to the file's order."""
        hide_tip()
        editor.close()
        prev, descending = state["sort"]
        if col != prev:
            state["sort"] = (col, False)
        elif not descending:
            state["sort"] = (col, True)
        else:
            state["sort"] = (None, False)
        refresh()

    def update_totals():
        table = state["table"]
        undo_btn.state(["!disabled" if state["undo"] else "disabled"])
        update_apply()
        apply_btn.state(["!disabled" if table is not None else "disabled"])
        if table is None:
            total_var.set("")
            status_var.set("")
            update_ready()
            return
        rows = order_rows()  # not the deleted rows, even when they are listed
        lines = export_order_lines(table, rows)
        ordered = [table.items[n] for n in rows if table.items[n].qty and table.items[n].qty > 0]
        units = sum(i.qty for i in ordered)
        total = f"{_plural(len(lines), 'item')} to order  ·  {_format_qty(round(units, 6))} units"
        if table.cost is not None:  # what the order costs, from the Unit Cost column
            costs = [_to_number(i.cells[table.cost]) for i in ordered]
            value = sum(c * i.qty for c, i in zip(costs, ordered) if c is not None)
            total += f"  ·  ${value:,.2f}"
        total_var.set(total)
        suggest_out(ordered)
        deleted = sum(i.deleted for i in table.items)
        kept = len(table.items) - deleted
        changed = sum(i.changed and not i.deleted for i in table.items)
        # Deleted by the user: the rows left out on loading are told of in the notes
        deleted = sum(i.deleted and not i.left_out for i in table.items)
        shown = sum(not table.items[n].deleted for n in state["shown"])
        status_var.set("  ·  ".join(
            text for n, text in (
                (1, f"{shown:,} of {kept:,} rows listed" if shown != kept else ""),
                (changed, f"{changed:,} changed"), (deleted, f"{deleted:,} deleted"),
            ) if n and text
        ))
        update_ready()

    def suggest_out(ordered):
        """Name the order file after the exported files ordered from (those of the items
        with a quantity, else those the Files filter shows) and the suppliers: the one
        picked in the filter, else those of the items with a quantity. It goes beside
        the first of the files. A name the user chose is kept."""
        table, paths = state["table"], state["paths"]
        used = sorted({i.source for i in ordered}) or [
            n for n, var in enumerate(state["file_on"]) if var.get()] or [0]
        chosen = state["suppliers"].get(supplier_var.get())
        if table.supplier is None or chosen is None:
            suppliers = []
        else:  # Direct with more than one supplier: a file each, see save
            keys = ({export_supplier_key(i.cells[table.supplier]) for i in ordered}
                    or {export_supplier_key(n) for n in chosen})
            suppliers = list(keys) if len(keys) == 1 else [DIRECT_SUPPLIERS]
        orders = state["orders"]
        suggested = os.path.normpath(default_export_order_path(
            paths[used[0]], suppliers, [paths[n] for n in used[1:]],
            [orders[n] for n in used]))
        if not out_var.get().strip() or out_var.get().strip() == state["auto_out"]:
            state["auto_out"] = suggested
            out_var.set(suggested)
        else:
            state["auto_out"] = suggested

    # --- changing values
    def set_qty(idx, qty, step):
        """Give an item a new Order Quantity, noting in step (an undo step) how to put it
        back. A deleted item that is given one is no longer deleted."""
        table = state["table"]
        item = table.items[idx]
        step.append((idx, "qty", item.qty))
        if item.deleted:
            item.deleted = False
            step.append((idx, "undeleted", None))
        item.qty = qty
        table.update_days(item)
        draw_row(idx)

    def editable():
        return (state["table"].qty,)  # only the Order Quantity can be changed

    def start_edit(idx, col=None):
        """Open the editor on an item's Order Quantity."""
        editor.close()
        table = state["table"]
        col = table.qty
        item = table.items[idx]
        editor.open(str(idx), f"c{col}", row_values(item)[col])

    def check(item, col, text):
        """What typing text in a column means: (value, message, problem).

        value is the Order Quantity (None for blank) or the cell's new text; problem is
        True when the text can't be used, and message then says why.
        """
        table = state["table"]
        name, value = table.headers[col], _to_number(text)
        if col == table.qty:
            if not text:
                return None, "", False
            if value is None or value < 0 or value != int(value):
                return None, f"'{text}' isn't a whole number, so the quantity wasn't changed.", True
            step = lock_step(item.lock)
            qty = round_to_lock(int(value), step)
            if qty == value:
                return qty, "", False
            return qty, (f"{text} isn't a multiple of the {MULTIPLE_LOCK_HEADER} "
                         f"({_format_qty(item.lock)}), so it was rounded up to {qty}."), False
        if value is None:
            return None, f"'{text}' isn't a number, so the {name} wasn't changed.", True
        if col == table.exp and value <= 0:
            return None, (f"The {name} must be above 0 to work out {DAYS_ON_HAND_HEADER}, "
                          f"so it wasn't changed."), True
        return _format_qty(round(value, 6)), "", False  # blank is 0

    def preview(iid, column, text):
        """While a value is being typed: show the Days On Hand it would give."""
        table, idx, col = state["table"], int(iid), int(column[1:])
        item = table.items[idx]
        value, _, problem = check(item, col, text)
        days = ""
        if not problem:
            qty, cells = item.qty, list(item.cells)
            if col == table.qty:
                qty = value
            else:
                cells[col] = value
            found = days_on_hand(
                "" if qty is None else str(qty), *(cells[c] for c in table.inputs)
            )
            days = "" if found is None else str(found)
        if tree.exists(iid):
            tree.set(iid, f"c{table.days}", days)

    def edited(iid, column, text):
        """Take the value typed. False if it isn't usable."""
        hint()
        table, idx, col = state["table"], int(iid), int(column[1:])
        if text is None:
            draw_row(idx)  # undo the preview
            return True
        item = table.items[idx]
        value, message, problem = check(item, col, text)
        if message:
            hint(message, problem)
        if problem:
            draw_row(idx)
            return False
        if value == item.qty:  # e.g. Enter to move on: a deleted row stays deleted
            draw_row(idx)
            return True
        step = []
        set_qty(idx, value, step)
        state["undo"].append(step)
        update_totals()
        return True

    def move_edit(iid, column, step):
        """After Enter, Down or Up in the editor: edit the same column one row down or up."""
        shown, idx = state["shown"], int(iid)
        if idx not in shown:
            return
        n = shown.index(idx) + step
        if not 0 <= n < len(shown):
            return  # first or last row: just close
        message = hint_var.get()  # e.g. that the quantity typed was rounded up
        row = str(shown[n])
        tree.selection_set(row)
        tree.focus(row)
        start_edit(shown[n], int(column[1:]))
        if message:
            hint(message)

    editor = CellEditor(tree, edited, "center", move_edit, preview)

    def step_qty(iid, direction):
        """− or +: change an item's Order Quantity by one Multiple Lock (by 1 if none),
        never down to 0. If its quantity was being typed, the typed value is applied
        first, and the editor stays open on it with the new quantity."""
        table = state["table"]
        editing = editor.entry is not None and editor.cell[0] == iid
        if table is None or not tree.exists(iid) or not editor.close():
            return
        idx = int(iid)
        item = table.items[idx]
        qty = (item.qty or 0) + direction * lock_step(item.lock)
        if qty > 0:
            step = []
            set_qty(idx, qty, step)
            state["undo"].append(step)
            hint()
            update_totals()
        tree.selection_set(iid)
        tree.focus(iid)
        tree.focus_set()
        if editing:
            start_edit(idx)

    def on_step_key(direction):
        row = tree.focus()
        if row.isdigit() and tree.exists(row):
            step_qty(row, direction)
        return "break"

    for key in ("<plus>", "<KP_Add>"):
        tree.bind(key, lambda e: on_step_key(1))
    for key in ("<minus>", "<KP_Subtract>"):
        tree.bind(key, lambda e: on_step_key(-1))

    def undo():
        editor.close(False)
        if not state["undo"]:
            return
        table = state["table"]
        step = state["undo"].pop()
        relist = False  # rows deleted or put back: the list changes
        for idx, what, old in reversed(step):
            item = table.items[idx]
            if what == "deleted":  # a deleted row: put it back
                item.deleted = False
                relist = True
            elif what == "undeleted":  # a row put back by changing it: delete it again
                item.deleted = True
                relist = True
            else:
                item.qty = old
                table.update_days(item)
        hint()
        rows = list(dict.fromkeys(str(idx) for idx, _, _ in step))
        if relist:
            refresh(keep_place=True)
        else:
            for row in rows:
                if tree.exists(row):
                    draw_row(int(row))
            update_totals()
        rows = [r for r in rows if tree.exists(r)]
        if rows:
            tree.selection_set(rows)
            tree.focus(rows[0])
            tree.see(rows[0])

    def select_none():
        editor.close()
        tree.selection_set(())
        update_apply()

    def update_apply(_=None):
        n = len(tree.selection())
        apply_btn.configure(text=f"Apply to {n:,} selected" if n else "Apply to all")
        none_btn.state(["!disabled" if n else "disabled"])

    tree.bind("<<TreeviewSelect>>", update_apply, add="+")

    def apply_days():
        """Set the Order Quantity of the selected rows, or of all the rows listed if none
        are, to what brings Days On Hand closest to the number typed."""
        table = state["table"]
        if table is None or not editor.close():
            return
        text = days_var.get().strip()
        target = _to_number(text)
        if target is None or target <= 0:
            hint(f"'{text}' isn't a number of days above 0, so nothing was changed.", True)
            return
        target = round(target, 6)
        # The selected rows (a deleted one comes back), else those listed and not deleted
        rows = [int(r) for r in tree.selection() if r.isdigit()] or [
            n for n in state["shown"] if not table.items[n].deleted
        ]
        step = []
        for idx in rows:
            item = table.items[idx]
            qty = suggest_qty(*(item.cells[c] for c in table.inputs), item.lock, target)
            if qty is not None and qty != item.qty:
                set_qty(idx, qty, step)
        if step:
            state["undo"].append(step)
        update_totals()
        changed = len({idx for idx, _, _ in step})
        hint(f"{ORDER_QTY_HEADER} set for {DAYS_ON_HAND_HEADER} {_format_qty(target)} on "
             f"{_plural(len(rows), 'row')}: {changed:,} changed.")

    def on_click(event):
        table = state["table"]
        row = tree.identify_row(event.y)
        if table is None or tree.identify_region(event.x, event.y) != "cell" or not row.isdigit():
            return None
        editor.close()
        if event.state & 0x5:  # Ctrl or Shift: add to the selection, the list's own way
            return None
        tree.selection_set(row)
        tree.focus(row)
        tree.focus_set()
        number = int(tree.identify_column(event.x)[1:])
        col = int(tree["displaycolumns"][number - 1][1:])
        if col in editable():
            start_edit(int(row), col)
        return "break"

    def on_key(_):
        row = tree.focus()
        if state["table"] is not None and row.isdigit() and tree.exists(row):
            start_edit(int(row))
        return "break"

    def delete_row(_=None):
        """Del: take the selected rows off the list, so they aren't saved. Undo puts them back."""
        rows = [r for r in tree.selection() if r.isdigit() and tree.exists(r)]
        if not rows and tree.focus().isdigit() and tree.exists(tree.focus()):
            rows = [tree.focus()]
        if state["table"] is None:
            return "break"
        rows = [r for r in rows if not state["table"].items[int(r)].deleted]
        if not rows:
            return "break"
        editor.close(False)
        shown = state["shown"]
        n = min(shown.index(int(r)) for r in rows)
        for row in rows:
            state["table"].items[int(row)].deleted = True
        state["undo"].append([(int(r), "deleted", None) for r in rows])
        if show_deleted.get():  # they stay listed, greyed out
            for row in rows:
                draw_row(int(row))
            hint()
            update_totals()
            return "break"
        for row in rows:
            shown.remove(int(row))
        tree.delete(*rows)
        redraw_all()
        if shown:  # select the row that took their place
            nxt = str(shown[min(n, len(shown) - 1)])
            tree.selection_set(nxt)
            tree.focus(nxt)
            tree.see(nxt)
        hint()
        update_totals()
        return "break"

    tree.bind("<Button-1>", on_click)
    tree.bind("<Return>", on_key)
    tree.bind("<F2>", on_key)
    tree.bind("<Delete>", delete_row)

    def selected_rows():
        return [int(r) for r in tree.selection() if r.isdigit() and tree.exists(r)]

    def restore_one(iid):
        """A row's Restore button: put it back in the order."""
        table = state["table"]
        idx = int(iid)
        if table is None or not table.items[idx].deleted or not editor.close():
            return
        hide_tip()
        table.items[idx].deleted = False
        state["undo"].append([(idx, "undeleted", None)])
        draw_row(idx)
        tree.selection_set(iid)
        tree.focus(iid)
        hint()
        update_totals()

    def restore_rows():
        """Put the selected deleted rows back in the order."""
        table = state["table"]
        editor.close(False)
        rows = [idx for idx in selected_rows() if table.items[idx].deleted]
        for idx in rows:
            table.items[idx].deleted = False
            draw_row(idx)
        if rows:
            state["undo"].append([(idx, "undeleted", None) for idx in rows])
        hint()
        update_totals()

    def row_menu(event):
        """Right-click a row: delete it or put it back; all the selected rows if it is one
        of them."""
        iid = tree.identify_row(event.y)
        if state["table"] is None or not iid.isdigit():
            return None
        if iid not in tree.selection():
            tree.selection_set(iid)
        tree.focus(iid)
        items = [state["table"].items[idx] for idx in selected_rows()]

        def rows(n):
            return "row" if n == 1 else f"{n} rows"

        deleted = sum(i.deleted for i in items)
        kept = len(items) - deleted
        menu = tk.Menu(tree.frame, tearoff=False)
        if kept:
            menu.add_command(label=f"Delete {rows(kept)}", command=delete_row)
        if deleted:
            menu.add_command(label=f"Restore {rows(deleted)}", command=restore_rows)
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()
        return "break"

    tree.bind("<Button-3>", row_menu, add="+")
    tree.bind("<Control-z>", lambda e: undo())

    # --- changes not saved
    def order_state():
        """What the order is: each item's quantity and whether it is deleted."""
        return tuple((i.qty, i.deleted) for i in state["table"].items)

    def unsaved():
        """Whether the order was changed since it was loaded or last saved."""
        return state["table"] is not None and order_state() != state["saved"]

    def closing():
        """The window is being closed: offer to save changes first. False stays open."""
        editor.close()
        if not unsaved():
            return True
        table = state["table"]
        others = sorted({  # suppliers not shown with changes not saved: Save can't do them
            export_supplier_key(table.items[n].cells[table.supplier])
            for n, (now, before) in enumerate(zip(order_state(), state["saved"]))
            if now != before and not matches(table.items[n])
        }, key=_natural_key) if table.supplier is not None else []
        if others:
            return messagebox.askyesno(
                APP_NAME, f"The order{'s' if len(others) > 1 else ''} for {', '.join(others)} "
                          f"on the Order from export page "
                          f"have changes that haven't been saved.\nClose anyway?",
                icon="warning",
            )
        answer = messagebox.askyesnocancel(
            APP_NAME, "The order on the Order from export page has changes that haven't "
                      "been saved.\nSave it before closing?",
        )
        if answer is None:  # Cancel: stay
            return False
        return save(quiet=True) if answer else True

    # --- reading the files
    def same_file(a, b):
        return os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))

    def load(paths, add=False):
        """Open exported files: in place of those open, or with add, beside them (the
        changes made so far are kept). A file that can't be read is told of and the
        others are still opened."""
        paths = [os.path.normpath(p) for p in ([paths] if isinstance(paths, str) else paths)]
        add = add and state["table"] is not None
        already = state["paths"] if add else []
        new = []
        for path in paths:  # each file once
            if not any(same_file(path, p) for p in [*already, *new]):
                new.append(path)
        if not new:
            hint(f"{_plural(len(paths), 'file')} dropped or chosen {'is' if len(paths) == 1 else 'are'} "
                 f"already open.")
            return
        if not add and unsaved() and not messagebox.askyesno(
            APP_NAME, f"Open {'this file' if len(new) == 1 else 'these files'} and lose the "
                      f"changes you haven't saved?"
        ):
            return
        editor.close(False)
        read, errors = [], []
        for path in new:
            name = "" if len(new) == 1 else f"{os.path.basename(path)}:\n"
            try:
                read.append((path, parse_export_rows(
                    _read_busy(root, read_rows, path), "exported file")))
            except PermissionError:
                errors.append(f"{name}Could not open the file. Is it open in Excel?")
            except ExtractError as e:
                errors.append(f"{name}{e}")
            except Exception as e:  # noqa: BLE001
                errors.append(f"{name}Could not read the file:\n{_one_line(e)}")
        if errors:
            messagebox.showerror(APP_NAME, "\n\n".join(errors))
        if not read:
            return
        old = state["table"] if add else None
        files = [*already, *(path for path, _ in read)]
        for n, (_, t) in enumerate(read):
            for item in t.items:
                item.source = len(already) + n
        sort_name = None
        if old is not None and state["sort"][0] is not None:
            sort_name = old.names[state["sort"][0]]
        saved = state["saved"] if old is not None else ()
        orders = [*(state["orders"] if old else []), *(t.order for _, t in read)]
        labels = export_file_labels(files, orders)
        table = merge_export_tables([*([old] if old else []), *(t for _, t in read)], files,
                                    labels)
        state.update(table=table, paths=files, orders=orders, labels=labels)
        state["added"] = [*(state["added"] if old else []), *(t.added for _, t in read)]
        state["file_on"] = [*(state["file_on"] if old else []),
                            *(tk.BooleanVar(value=True) for _ in read)]
        # What is saved so far: the files open before as they were; the new ones as read
        state["saved"] = saved + tuple((i.qty, i.deleted) for _, t in read for i in t.items)
        if old is None:
            # Sorted by SOH, lowest first, to begin with
            state.update(sort=(table.soh, False), undo=[])
        else:  # the same column, wherever it is now (the item indexes stay, for Undo)
            state["sort"] = (table.names.index(sort_name) if sort_name else None,
                             state["sort"][1])
        in_var.set(files[0] if len(files) == 1 else "; ".join(map(os.path.basename, files)))
        setup_columns()
        update_files()
        if table.supplier is None:
            state["suppliers"] = {}
            supplier_box.configure(values=(ALL_SUPPLIERS,), state="disabled")
            supplier_var.set(ALL_SUPPLIERS)
        else:  # one supplier, or Direct, at a time: SI to begin with
            choices = supplier_choices(i.cells[table.supplier] for i in table.items)
            state["suppliers"] = dict(choices)
            supplier_box.configure(values=[text for text, _ in choices], state="readonly")
            if old is None or supplier_var.get() not in state["suppliers"]:
                supplier_var.set(choices[0][0])
        if old is None:
            search_var.set("")  # refreshes the list
        else:
            refresh(keep_place=True)
        hint(f"Added {', '.join(os.path.basename(p) for p, _ in read)}." if old else "")
        show_notes()

    def browse_input(add=False):
        paths = filedialog.askopenfilenames(
            title="Select the exported files to add" if add else "Select the exported files",
            filetypes=FILE_TYPES, initialdir=remembered_dir("dir_export"),
        )
        if paths:
            set_setting("dir_export", os.path.dirname(os.path.abspath(paths[0])))
            load(list(paths), add)

    # --- output
    ttk.Separator(body).grid(row=4, column=0, sticky="ew", pady=12)
    out_box = ttk.Frame(body)
    out_box.grid(row=5, column=0, sticky="ew")
    out_box.columnconfigure(1, weight=1)
    ttk.Label(out_box, text="Order file:").grid(row=0, column=0, sticky="w")
    out_entry = ttk.Entry(out_box, textvariable=out_var, width=48)
    out_entry.grid(row=0, column=1, sticky="ew", padx=6)

    def browse_output():
        current = out_var.get().strip() or "order.csv"
        path = filedialog.asksaveasfilename(
            title="Save the order file as", initialdir=os.path.dirname(current) or None,
            initialfile=os.path.basename(current), defaultextension=".csv",
            filetypes=[("CSV", "*.csv")],
        )
        if path:
            out_var.set(os.path.normpath(path))

    ttk.Button(out_box, text="Save as…", command=browse_output).grid(row=0, column=2)
    out_var.trace_add("write", lambda *_: None if out_entry.focus_get() is out_entry else _show_end(out_entry))
    out_var.trace_add("write", lambda *_: update_ready())

    def supplier_orders():
        """The order shown, by supplier: [(supplier key, its PLU, QTY lines)], those with
        something to order. One entry (key None) when the files have no Supplier column.
        My Retail Manager sends an order to one supplier, so each gets its own file."""
        table, rows = state["table"], order_rows()
        if table.supplier is None:
            return [(None, export_order_lines(table, rows))]
        by_supplier = {}
        for n in rows:
            key = export_supplier_key(table.items[n].cells[table.supplier])
            by_supplier.setdefault(key, []).append(n)
        orders = [(key, export_order_lines(table, by_supplier[key]))
                  for key in sorted(by_supplier, key=_natural_key)]
        return [(key, lines) for key, lines in orders if lines]

    def save(quiet=False):
        """Write the order file, or with more than one supplier shown (Direct) a file for
        each, see supplier_order_paths. True if written. quiet: no dialog after (the
        window is closing)."""
        if not editor.close() or update_ready():
            if quiet and update_ready():  # nothing to save, or nowhere: say why
                messagebox.showerror(APP_NAME, f"The order can't be saved: {update_ready()}.")
            return False
        out = out_var.get().strip()
        if os.path.splitext(out)[1].lower() != ".csv":
            out += ".csv"
            out_var.set(out)
        orders = supplier_orders()
        outs = [out] if len(orders) == 1 else supplier_order_paths(out, [k for k, _ in orders])
        if any(same_file(o, p) for o in outs for p in state["paths"]):
            messagebox.showerror(APP_NAME, "The order file can't be one of the exported files.")
            return False
        there = [os.path.basename(o) for o in outs if os.path.exists(o)]
        if there and not messagebox.askyesno(
            APP_NAME, f"{', '.join(there)} already exist{'s' if len(there) == 1 else ''}."
                      f"\nReplace {'it' if len(there) == 1 else 'them'}?"
        ):
            return False
        written = []
        for o, (_, lines) in zip(outs, orders):
            try:
                write_order(lines, o)
            except PermissionError:
                error = f"Could not write {os.path.basename(o)}.\nIs it open in Excel?"
            except Exception as e:  # noqa: BLE001
                error = f"Unexpected error writing {os.path.basename(o)}:\n{e}"
            else:
                written.append(o)
                continue
            if written:
                error += "\n\nWritten before it: " + ", ".join(map(os.path.basename, written))
            messagebox.showerror(APP_NAME, error)
            return False
        # Saved: the items of the supplier(s) shown, so changes to others' are still told of
        shown = {n for n, item in enumerate(state["table"].items) if matches(item)}
        state["saved"] = tuple(now if n in shown else before for n, (now, before) in
                               enumerate(zip(order_state(), state["saved"])))
        if quiet:
            return True
        count = sum(len(lines) for _, lines in orders)
        rows = sum(1 for n in order_rows() if (state["table"].items[n].qty or 0) > 0)
        combined = ""
        if rows > count:  # a PLU in more than one row is written once
            combined = (f"\n{rows:,} rows, with PLUs in more than one row written once "
                        f"with their quantities added up.")
        if len(outs) == 1:
            message = f"{out}\n{_plural(count, 'item')} to order.{combined}"
        else:
            message = (f"A file for each supplier, in {os.path.dirname(out)}:\n"
                       + "\n".join(f"{os.path.basename(o)}  ·  {_plural(len(lines), 'item')}"
                                   for o, (_, lines) in zip(outs, orders)) + combined)
        _result_dialog(
            root, "Order saved", message,
            [("Open folder", lambda: subprocess.Popen(["explorer", "/select,", outs[0]]))],
        )
        return True

    run, set_reason = _footer(frm, "Save order", save)

    def update_ready(*_):
        table = state["table"]
        if table is None:
            reason = "Choose the exported file"
        elif not export_order_lines(table, order_rows()):
            reason = "Give at least one listed item an order quantity"
        elif not out_var.get().strip():
            reason = "Choose where to save the order file"
        else:
            reason = ""
        set_reason(reason)
        return reason

    refresh()
    hint()
    return Page(frm, run, go_home, lambda paths: load(paths, add=True), closing=closing,
                drop_many=True)


def enable_file_drop(root, widget, on_drop):
    """Call on_drop(paths) when files are dropped on widget. False if not available."""
    try:
        from tkinterdnd2 import DND_FILES, TkinterDnD

        TkinterDnD.require(root)

        def dropped(event):
            # Let the drop finish first: a message box here would freeze Explorer
            root.after(10, on_drop, root.tk.splitlist(event.data))
            return event.action

        widget.drop_target_register(DND_FILES)
        widget.dnd_bind("<<Drop>>", dropped)
        return True
    except Exception:  # noqa: BLE001 - dropping files is a convenience; run without it
        return False


def run_gui():
    import tkinter as tk
    from tkinter import messagebox, ttk

    root = tk.Tk()
    root.withdraw()  # until it is laid out
    root.title(f"{APP_NAME}  {APP_VERSION}")
    set_window_icon(root)

    global _scale
    # Everything bigger than the display scaling alone makes it: fonts in points follow
    # Tk's scaling, and sizes in pixels follow _scale, which is worked out from it
    root.tk.call("tk", "scaling", float(root.tk.call("tk", "scaling")) * UI_ZOOM)
    _scale = root.winfo_fpixels("1i") / 96
    root.on_theme, root.dark = [], bool(get_setting("dark", False))
    root.dark_var = tk.BooleanVar(value=root.dark)
    apply_theme(root, root.dark)
    # One dark mode switch, in the same place on every page: the top right corner
    dark_switch = _dark_switch(root)
    if dark_switch:
        root.update_idletasks()
        root.switch_width = dark_switch.winfo_reqwidth()

    container = ttk.Frame(root)
    container.pack(fill="both", expand=True)

    pages = {}  # name -> Page
    current = {"name": None}

    def show(name):
        if current["name"]:
            pages[current["name"]].frame.pack_forget()
        pages[name].frame.pack(fill="both", expand=True)
        current["name"] = name

    def on_drop(paths):
        page = pages[current["name"]]
        if page.drop is None or root.grab_current() is not None:
            return
        if page.drop_many:
            page.drop(list(paths))
            return
        if len(paths) != 1:
            messagebox.showerror(APP_NAME, "Drop one file at a time.")
            return
        page.drop(paths[0])

    root.can_drop = enable_file_drop(root, container, on_drop)

    flight = {}  # path and sections chosen on the first B&W page

    def open_stock(path, sections):
        flight.update(path=path, sections=sections)
        pages["bw_stock"].start(path, sections)
        show("bw_stock")

    def open_review(table, planogram, threshold, stock_path):
        if pages["bw_review"].start(
            flight["path"], flight["sections"], table, planogram, threshold, stock_path
        ):
            show("bw_review")

    go_home = lambda: show("home")  # noqa: E731
    pages["home"] = build_home_page(container, root, show)
    pages["plu"] = build_plu_page(container, root, go_home)
    pages["bw"] = build_bw_page(container, root, go_home, open_stock)
    pages["remove"] = build_remove_page(container, root, go_home)
    pages["tickets"] = build_tickets_page(container, root, go_home)
    pages["export"] = build_export_page(container, root, go_home)
    steps = ("bw", "bw_stock", "bw_review")  # the pages of BW_STEPS

    def go_step(i):
        show(steps[i])

    pages["bw_stock"] = build_bw_stock_page(
        container, root, go_home, lambda: show("bw"), open_review, go_step
    )
    pages["bw_review"] = build_bw_review_page(
        container, root, go_home, lambda: show("bw_stock"), go_step
    )

    def on_return(event):
        kind = event.widget.winfo_class()
        if kind == "TButton":
            event.widget.invoke()
        elif kind != "Text":  # Enter in the paste box is a new line
            action = pages[current["name"]].action
            if action:
                action()

    def on_escape(_):
        back = pages[current["name"]].back
        if back:
            back()

    def on_close():
        # A page with work not saved may keep the window open
        if all(page.closing() for page in pages.values() if page.closing):
            root.destroy()

    root.protocol("WM_DELETE_WINDOW", on_close)
    root.bind("<Return>", on_return)
    root.bind("<Escape>", on_escape)
    show("home")
    apply_theme(root, root.dark)  # again, for the widgets made since

    # One size for all pages, so the buttons stay put when moving between them
    root.update_idletasks()
    screen_w, screen_h = root.winfo_screenwidth(), root.winfo_screenheight()
    min_w = min(max(_px(900), pages["plu"].frame.winfo_reqwidth()), screen_w)
    min_h = min(max(p.frame.winfo_reqheight() for p in pages.values()), screen_h - 80)
    w, h = min(max(_px(1060), min_w), screen_w), min(max(_px(700), min_h), screen_h - 80)
    root.minsize(min_w, min_h)
    root.geometry(f"{w}x{h}+{(screen_w - w) // 2}+{max((screen_h - h) // 3, 0)}")
    if dark_switch:
        # In line with the pages' header row (the Home button), at their padding
        bar = pages["plu"].frame.grid_slaves(row=0, column=0)[0]
        dark_switch.place(
            relx=1, x=-_px(16), y=_px(16) + bar.winfo_reqheight() // 2, anchor="e"
        )
        dark_switch.lift()  # above the pages, which were made after it
    # Start maximised (restoring goes back to the size above). The window is shown see-
    # through until it is laid out and drawn at its full size, so it appears all at once
    # rather than piece by piece.
    try:
        root.attributes("-alpha", 0.0)
    except Exception:  # noqa: BLE001 - only how it appears
        pass
    root.deiconify()
    root.state("zoomed")
    root.update()
    try:
        root.attributes("-alpha", 1.0)
    except Exception:  # noqa: BLE001
        pass

    root.mainloop()


def run_dropped(paths):
    """Files dragged onto the exe: process each without dialogs, then report."""
    import tkinter as tk
    from tkinter import messagebox

    root = tk.Tk()
    root.withdraw()
    set_window_icon(root)
    msgs, ok = [], True
    for p in paths:
        out = default_output_path(p)
        try:
            n, _ = extract(p, out)
            msgs.append(f"{os.path.basename(p)} -> {os.path.basename(out)} ({n} rows)")
        except Exception as e:  # noqa: BLE001
            ok = False
            msgs.append(f"{os.path.basename(p)}: ERROR - {e}")
    (messagebox.showinfo if ok else messagebox.showerror)(APP_NAME, "\n\n".join(msgs))
    root.destroy()


if __name__ == "__main__":
    enable_high_dpi()
    if len(sys.argv) > 1:
        run_dropped(sys.argv[1:])
    else:
        run_gui()
