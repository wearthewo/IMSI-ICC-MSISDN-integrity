"""
xlsx-guardrail core engine.

Detects silent corruption introduced when Excel/openpyxl/pandas parse
numeric-looking identifier columns (ICCID, IMSI, phone numbers, account
numbers, etc). The main failure mode: Excel stores everything as an
IEEE-754 double unless the cell is explicitly text-formatted, so long
digit strings lose precision or trailing digits get mangled the moment
any tool "helpfully" interprets them as numbers.

Strategy: read the RAW <v> value straight out of the sheet XML (the most
authoritative representation available short of the original source),
then compare it against what openpyxl and pandas each produce. Any
mismatch is a red flag, independent of whether it "looks fine".
"""

import re
import zipfile
from dataclasses import dataclass, field
from xml.etree import ElementTree as ET

import openpyxl
import pandas as pd

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


# ---------------------------------------------------------------- rules ----

@dataclass
class ColumnRule:
    name: str
    pattern: str = None          # regex the final string value must match
    exact_length: int = None
    min_length: int = None
    max_length: int = None
    starts_with: str = None
    description: str = ""

    def check(self, value: str):
        problems = []
        if value is None:
            return problems
        if self.exact_length is not None and len(value) != self.exact_length:
            problems.append(f"expected length {self.exact_length}, got {len(value)}")
        if self.min_length is not None and len(value) < self.min_length:
            problems.append(f"shorter than minimum length {self.min_length}")
        if self.max_length is not None and len(value) > self.max_length:
            problems.append(f"longer than maximum length {self.max_length}")
        if self.starts_with is not None and not value.startswith(self.starts_with):
            problems.append(f"expected to start with '{self.starts_with}'")
        if self.pattern is not None and not re.fullmatch(self.pattern, value):
            problems.append(f"does not match expected pattern {self.pattern}")
        return problems


BUILTIN_RULES = {
    "iccid": ColumnRule(
        name="ICCID", pattern=r"\d{18,22}", min_length=18, max_length=22,
        starts_with="89", description="SIM card ICCID (usually 19-20 digits, starts with 89)",
    ),
    "imsi": ColumnRule(
        name="IMSI", pattern=r"\d{15}", exact_length=15,
        description="Mobile subscriber identity, always 15 digits",
    ),
    "msisdn": ColumnRule(
        name="MSISDN / phone", pattern=r"\d{9,15}", min_length=9, max_length=15,
        description="Mobile phone number in international format",
    ),
}

AUTO_DETECT_HINTS = {
    "iccid": ["iccid"],
    "imsi": ["imsi"],
    "msisdn": ["msisdn", "phone", "msisdn_number"],
}


def guess_rule_for_column(col_name: str):
    lc = str(col_name).strip().lower()
    for rule_key, hints in AUTO_DETECT_HINTS.items():
        if any(h in lc for h in hints):
            return BUILTIN_RULES[rule_key]
    return None


# ------------------------------------------------------------- raw xml ----

def _col_letters_to_index(letters: str) -> int:
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx - 1


def extract_raw_grid(xlsx_path: str, sheet_index: int = 0):
    """
    Returns (headers, rows, cell_types) where every cell value is exactly
    the raw string stored in the sheet XML <v> tag (shared strings
    resolved), with NO numeric interpretation applied, plus the raw XML
    type code per cell ('n' numeric, 's'/'str'/'inlineStr' text, etc).
    This is the ground truth we diff everything else against.
    """
    with zipfile.ZipFile(xlsx_path) as z:
        wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
        sheets = wb_xml.findall("m:sheets/m:sheet", NS)
        rels_xml = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {
            r.attrib["Id"]: r.attrib["Target"]
            for r in rels_xml
        }
        sheet_el = sheets[sheet_index]
        r_id = sheet_el.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]
        target = rid_to_target[r_id]
        if target.startswith("/"):
            target = target.lstrip("/")
        elif not target.startswith("xl/"):
            target = "xl/" + target

        shared_strings = []
        if "xl/sharedStrings.xml" in z.namelist():
            ss_xml = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in ss_xml.findall("m:si", NS):
                texts = si.findall(".//m:t", NS)
                shared_strings.append("".join(t.text or "" for t in texts))

        sheet_xml = ET.fromstring(z.read(target))
        raw_rows = {}
        type_rows = {}
        max_col = 0
        for row_el in sheet_xml.findall("m:sheetData/m:row", NS):
            row_idx = int(row_el.attrib["r"])
            row_cells = {}
            row_types = {}
            for c_el in row_el.findall("m:c", NS):
                ref = c_el.attrib["r"]
                col_letters = re.match(r"[A-Z]+", ref).group(0)
                col_idx = _col_letters_to_index(col_letters)
                max_col = max(max_col, col_idx)
                ctype = c_el.attrib.get("t", "n")
                v_el = c_el.find("m:v", NS)
                is_el = c_el.find("m:is", NS)

                if v_el is None and is_el is None:
                    raw_val = None
                elif ctype == "s":
                    raw_val = shared_strings[int(v_el.text)]
                elif ctype == "str":
                    raw_val = v_el.text
                elif ctype == "inlineStr" and is_el is not None:
                    t_el = is_el.find("m:t", NS)
                    raw_val = t_el.text if t_el is not None else ""
                else:
                    raw_val = v_el.text if v_el is not None else None
                row_cells[col_idx] = raw_val
                row_types[col_idx] = ctype
            raw_rows[row_idx] = row_cells
            type_rows[row_idx] = row_types

        min_row = min(raw_rows) if raw_rows else 1
        max_row = max(raw_rows) if raw_rows else 1
        grid = []
        type_grid = []
        for r in range(min_row, max_row + 1):
            row_cells = raw_rows.get(r, {})
            row_types = type_rows.get(r, {})
            grid.append([row_cells.get(c) for c in range(max_col + 1)])
            type_grid.append([row_types.get(c, "n") for c in range(max_col + 1)])

        headers = grid[0] if grid else []
        data_rows = grid[1:] if len(grid) > 1 else []
        type_data_rows = type_grid[1:] if len(type_grid) > 1 else []
        return headers, data_rows, type_data_rows


# ------------------------------------------------------- parsed variants --

def extract_openpyxl_grid(xlsx_path: str, sheet_index: int = 0):
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb.worksheets[sheet_index]
    rows = list(ws.iter_rows(values_only=True))
    headers = list(rows[0]) if rows else []
    data_rows = [list(r) for r in rows[1:]] if len(rows) > 1 else []
    return headers, data_rows


def extract_pandas_grid(xlsx_path: str, sheet_index: int = 0):
    df = pd.read_excel(xlsx_path, sheet_name=sheet_index, header=0)
    headers = list(df.columns)
    data_rows = df.astype(object).where(pd.notnull(df), None).values.tolist()
    return headers, data_rows


def _stringify(value):
    """Normalize a parsed value (which may be float/int/str/None) to the
    string form it would take if written back out, so we can diff it
    against the raw XML string fairly."""
    if value is None:
        return None
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return repr(value)
    return str(value)


# ------------------------------------------------------------- reporting --

@dataclass
class CellIssue:
    row: int          # 1-indexed, relative to data rows (row 1 = first data row)
    col: int           # 0-indexed
    column_name: str
    raw_value: str
    openpyxl_value: str
    pandas_value: str
    issue_type: str
    detail: str


@dataclass
class ColumnSummary:
    name: str
    rule_applied: str = None
    issue_count: int = 0


@dataclass
class GuardrailReport:
    headers: list
    total_rows: int
    issues: list = field(default_factory=list)
    columns: list = field(default_factory=list)

    @property
    def total_issues(self):
        return len(self.issues)

    @property
    def affected_columns(self):
        return sorted({i.column_name for i in self.issues})


def run_guardrail(xlsx_path: str, sheet_index: int = 0, custom_rules: dict = None):
    raw_headers, raw_rows, type_rows = extract_raw_grid(xlsx_path, sheet_index)
    _, op_rows = extract_openpyxl_grid(xlsx_path, sheet_index)
    _, pd_rows = extract_pandas_grid(xlsx_path, sheet_index)

    n = max(len(raw_rows), len(op_rows), len(pd_rows))
    ncols = len(raw_headers)
    custom_rules = custom_rules or {}

    issues = []
    col_issue_counts = {c: 0 for c in range(ncols)}

    for r in range(n):
        raw_row = raw_rows[r] if r < len(raw_rows) else [None] * ncols
        type_row = type_rows[r] if r < len(type_rows) else ["n"] * ncols
        op_row = op_rows[r] if r < len(op_rows) else [None] * ncols
        pd_row = pd_rows[r] if r < len(pd_rows) else [None] * ncols

        for c in range(ncols):
            col_name = raw_headers[c] if c < len(raw_headers) else f"Column {c+1}"
            raw_v = raw_row[c] if c < len(raw_row) else None
            cell_type = type_row[c] if c < len(type_row) else "n"
            op_v = _stringify(op_row[c]) if c < len(op_row) else None
            pd_v = _stringify(pd_row[c]) if c < len(pd_row) else None

            if raw_v is None:
                continue

            row_issue_types = []
            rule = custom_rules.get(col_name) or guess_rule_for_column(col_name)

            # 0. root cause: identifier column stored as a numeric cell type.
            # The precision loss already happened inside the xlsx itself,
            # before any Python library touched it - this is the thing to
            # fix at the source (format the column as Text in Excel).
            if rule and cell_type == "n":
                row_issue_types.append(("stored_as_number",
                    f"cell is stored as an Excel NUMBER, not text — precision loss for "
                    f"{rule.name} may have already occurred when this was entered/saved "
                    f"in Excel, before this tool ever saw it"))

            # 1. precision / value drift between raw XML and parsed libs
            if op_v is not None and op_v != raw_v:
                row_issue_types.append(("precision_drift_openpyxl",
                    f"openpyxl parsed as '{op_v}' but raw XML stores '{raw_v}'"))
            if pd_v is not None and pd_v != raw_v:
                row_issue_types.append(("precision_drift_pandas",
                    f"pandas parsed as '{pd_v}' but raw XML stores '{raw_v}'"))

            # 2. leading zero loss (raw has leading zero, parsed doesn't)
            if raw_v.startswith("0") and len(raw_v) > 1 and raw_v.isdigit():
                if (op_v and not op_v.startswith("0")) or (pd_v and not pd_v.startswith("0")):
                    row_issue_types.append(("leading_zero_loss",
                        f"raw value '{raw_v}' has a leading zero that parsed output dropped"))

            # 3. scientific notation leakage
            if op_v and ("e+" in op_v.lower() or "e-" in op_v.lower()):
                row_issue_types.append(("scientific_notation",
                    f"openpyxl value '{op_v}' rendered in scientific notation"))

            # 4. domain rule violations (checked against the RAW value, our ground truth)
            if rule:
                problems = rule.check(raw_v)
                for p in problems:
                    row_issue_types.append(("rule_violation", f"[{rule.name}] {p}"))

            for issue_type, detail in row_issue_types:
                issues.append(CellIssue(
                    row=r + 1, col=c, column_name=str(col_name),
                    raw_value=raw_v, openpyxl_value=op_v, pandas_value=pd_v,
                    issue_type=issue_type, detail=detail,
                ))
                col_issue_counts[c] += 1

    columns = []
    for c in range(ncols):
        col_name = raw_headers[c] if c < len(raw_headers) else f"Column {c+1}"
        rule = custom_rules.get(col_name) or guess_rule_for_column(col_name)
        columns.append(ColumnSummary(
            name=str(col_name),
            rule_applied=rule.name if rule else None,
            issue_count=col_issue_counts[c],
        ))

    return GuardrailReport(headers=[str(h) for h in raw_headers], total_rows=n,
                            issues=issues, columns=columns)


# ---------------------------------------------------------- correction ----

@dataclass
class CorrectionEntry:
    row: int             # excel row number (1-indexed, includes header offset)
    column_name: str
    original_value: str
    corrected_value: str
    status: str           # "fixed" | "unrecoverable" | "needs_review"
    detail: str


FIXED_FILL = "C6EFCE"        # light green
UNRECOVERABLE_FILL = "FFC7CE"  # light red
REVIEW_FILL = "FFEB9C"        # light amber


def build_corrected_workbook(xlsx_path: str, sheet_index: int = 0, custom_rules: dict = None):
    """
    Produces a corrected copy of the workbook:
    - Identifier columns (matched by rule) are rewritten using the raw XML
      value (the most trustworthy source available) and reformatted as
      Text, which prevents Excel/pandas from re-corrupting them later.
    - Cells whose raw XML value is itself already in scientific notation
      are UNRECOVERABLE: the original digits are gone from the file and
      no post-processing can bring them back. These are highlighted red
      with a comment rather than silently "fixed".
    - Cells that pass through as text fine but still fail the format rule
      (wrong length/prefix) are marked amber for manual review.
    - Every other cell/sheet is left completely untouched.

    Returns (openpyxl Workbook, list[CorrectionEntry]).
    """
    from openpyxl.styles import PatternFill
    from openpyxl.comments import Comment

    raw_headers, raw_rows, type_rows = extract_raw_grid(xlsx_path, sheet_index)
    custom_rules = custom_rules or {}
    wb = openpyxl.load_workbook(xlsx_path)
    ws = wb.worksheets[sheet_index]

    log = []
    ncols = len(raw_headers)

    for c in range(ncols):
        col_name = raw_headers[c] if c < len(raw_headers) else f"Column {c+1}"
        rule = custom_rules.get(col_name) or guess_rule_for_column(col_name)
        if not rule:
            continue

        for r in range(len(raw_rows)):
            raw_v = raw_rows[r][c] if c < len(raw_rows[r]) else None
            cell_type = type_rows[r][c] if c < len(type_rows[r]) else "n"
            if raw_v is None:
                continue

            excel_row = r + 2  # +1 header, +1 for 1-indexing
            excel_col = c + 1
            cell = ws.cell(row=excel_row, column=excel_col)
            original_display = _stringify(cell.value)

            is_scientific = "e+" in raw_v.lower() or "e-" in raw_v.lower()

            if is_scientific:
                # digits are already gone from the source file - do not
                # pretend to fix this, just make it impossible to miss
                cell.value = "⚠ UNRECOVERABLE — see Guardrail Log"
                cell.fill = PatternFill("solid", fgColor=UNRECOVERABLE_FILL)
                cell.comment = Comment(
                    f"UNRECOVERABLE: this {rule.name} was stored as a floating-point "
                    f"number and Excel already discarded precision (raw value: {raw_v}). "
                    f"The original digits are not present anywhere in this file - "
                    f"re-pull this value from the source system.",
                    "xlsx-guardrail",
                )
                log.append(CorrectionEntry(
                    row=excel_row, column_name=str(col_name),
                    original_value=original_display, corrected_value="(unrecoverable)",
                    status="unrecoverable",
                    detail=f"stored as floating-point number; precision already lost in source file (raw: {raw_v})",
                ))
                continue

            # safe to restore: write the raw (authoritative) value back as text
            if cell_type not in ("s", "str", "inlineStr") or original_display != raw_v:
                cell.value = raw_v
                cell.number_format = "@"
                changed = True
            else:
                changed = False

            problems = rule.check(raw_v)
            if problems:
                cell.fill = PatternFill("solid", fgColor=REVIEW_FILL)
                cell.comment = Comment(
                    f"NEEDS REVIEW: {'; '.join(problems)} (value: {raw_v})",
                    "xlsx-guardrail",
                )
                log.append(CorrectionEntry(
                    row=excel_row, column_name=str(col_name),
                    original_value=original_display, corrected_value=raw_v,
                    status="needs_review", detail="; ".join(problems),
                ))
            elif changed:
                cell.fill = PatternFill("solid", fgColor=FIXED_FILL)
                log.append(CorrectionEntry(
                    row=excel_row, column_name=str(col_name),
                    original_value=original_display, corrected_value=raw_v,
                    status="fixed",
                    detail="normalized to Text format to prevent re-corruption; value unchanged",
                ))

    if log:
        log_sheet = wb.create_sheet("Guardrail Log")
        log_sheet.append(["Row", "Column", "Original (as parsed)", "Corrected value", "Status", "Detail"])
        for entry in log:
            log_sheet.append([entry.row, entry.column_name, entry.original_value,
                               entry.corrected_value, entry.status, entry.detail])
        log_sheet.column_dimensions["B"].width = 16
        log_sheet.column_dimensions["C"].width = 22
        log_sheet.column_dimensions["D"].width = 22
        log_sheet.column_dimensions["F"].width = 60

    return wb, log
