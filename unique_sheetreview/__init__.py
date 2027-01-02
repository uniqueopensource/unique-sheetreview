"""Scan a spreadsheet and annotate its data quality findings."""
import csv
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from decimal import Decimal, localcontext
from html import escape
from pathlib import Path
from statistics import quantiles
from tempfile import TemporaryFile
from shutil import copyfileobj
from time import perf_counter

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.cell.cell import MergedCell
from openpyxl.formula.tokenizer import TokenizerError
from openpyxl.formula.translate import Translator, TranslatorError
from openpyxl.styles import PatternFill
import regex

COLORS = {"High": "FFC7CE", "Moderate": "FFEB9C", "Low": "DDEBF7"}
DATE = re.compile(r"(\d{1,2})/(\d{1,2})/(\d{4})")
NUMBER = re.compile(r"[+-]?(?:0|[1-9]\d*)(?:\.\d+)?")
AMOUNT = re.compile(r"amount|price|cost|quantity|total|revenue|balance", re.I)


@dataclass(frozen=True)
class Finding:
    severity: str
    sheet: str
    cell: str
    code: str
    message: str


@dataclass
class Report:
    findings: list[Finding]
    _book: Workbook = field(repr=False)
    _source: Path = field(repr=False)

    def __str__(self):
        counts = Counter(f.severity for f in self.findings)
        lines = [" | ".join(f"{s}: {counts[s]}" for s in COLORS)]
        lines.extend(f"[{f.severity}] {f.sheet}!{f.cell} — {f.message}" for f in self.findings)
        return "\n".join(lines)

    def _repr_html_(self):
        """Show a short preview when a notebook displays the report."""
        total = len(self.findings)
        if not total:
            return "<p>No findings.</p>"
        rows = []
        for finding in self.findings[:20]:
            color = COLORS[finding.severity]
            rows.append(
                "<tr>"
                f'<td style="background-color: #{color}; color: #202020">{escape(finding.severity)}</td>'
                f"<td>{escape(finding.sheet)}</td><td>{escape(finding.cell)}</td>"
                f"<td>{escape(finding.message)}</td></tr>"
            )
        caption = "1 finding" if total == 1 else f"{total} findings"
        if total > len(rows):
            caption = f"Showing {len(rows)} of {caption}"
        return (
            f"<table><caption>{caption}</caption>"
            "<thead><tr><th>Priority</th><th>Sheet</th><th>Cell</th><th>Finding</th></tr></thead>"
            f"<tbody>{''.join(rows)}</tbody></table>"
        )

    def save_review_copy(self, path):
        """Create a new .xlsx review workbook. Existing files are protected."""
        target = Path(path)
        if target.suffix.lower() != ".xlsx" or target.resolve() == self._source:
            raise ValueError("Choose a new .xlsx output path.")
        if target.exists():
            raise FileExistsError(target)
        grouped = defaultdict(list)
        for finding in self.findings:
            ws = self._book[finding.sheet]
            address = finding.cell
            if isinstance(ws[address], MergedCell):
                area = next(r for r in ws.merged_cells.ranges if address in r)
                address = ws.cell(area.min_row, area.min_col).coordinate
            grouped[finding.sheet, address].append(finding)
        # Clone the scan snapshot so multiple exports never accumulate comments.
        with TemporaryFile() as snapshot:
            self._book.save(snapshot)
            snapshot.seek(0)
            book = load_workbook(snapshot)
        for (sheet, address), issues in grouped.items():
            cell = book[sheet][address]
            severity = next(s for s in COLORS if any(i.severity == s for i in issues))
            cell.fill = PatternFill("solid", fgColor=COLORS[severity])
            notes = [f"[{i.severity}] {i.cell}: {i.message}" for i in issues]
            if cell.comment:
                notes.insert(0, f"{cell.comment.author}: {cell.comment.text}")
            cell.comment = Comment("\n".join(notes), "SheetReview")
        if self._source.suffix.lower() == ".xlsm" and book.worksheets:
            # A chart sheet can be the only visible tab, but it has no cells.
            first = next((ws for ws in book.worksheets if ws.sheet_state == "visible"), book.worksheets[0])
            header = first["A1"]
            notice = "Macros were omitted from this .xlsx review copy."
            if header.comment:
                notice = f"{header.comment.author}: {header.comment.text}\n{notice}"
            header.comment = Comment(notice, "SheetReview")
        with TemporaryFile() as output:
            book.save(output)
            output.seek(0)
            with target.open("xb") as dest:
                copyfileobj(output, dest)
        return target


def _csv_delimiter(header):
    # Only consider the header. Punctuation in subsequent values is data.
    # Paired quotes inside a quoted cell do not change the quote state.
    outside = "".join(header.split('"')[::2])
    candidates = [sep for sep in (",", ";", "\t") if sep in outside]
    return candidates[0] if len(candidates) == 1 else ","


def _open(path, delimiter):
    if path.suffix.lower() in {".xlsx", ".xlsm"}:
        return load_workbook(path, keep_vba=False), []
    if path.suffix.lower() != ".csv":
        raise ValueError("Supported formats are .csv, .xlsx and .xlsm.")
    book = Workbook()
    ws = book.active
    ws.title = "Data"
    crlf_cells = []
    with path.open(encoding="utf-8-sig", newline="") as stream:
        if delimiter is None:
            delimiter = _csv_delimiter(stream.readline())
            stream.seek(0)
        for row_no, row in enumerate(csv.reader(stream, delimiter=delimiter, strict=True), 1):
            if len(row) > 16384 or row_no > 1048576:
                raise ValueError("CSV exceeds Excel worksheet limits.")
            for col, value in enumerate(row, 1):
                if len(value) > 32767:
                    raise ValueError(f"Value exceeds Excel cell limit on row {row_no}.")
                cell = ws.cell(row_no, col, value)
                cell.data_type = "s"  # Preserve IDs and literal text, including leading '='.
                if "\r\n" in value:
                    crlf_cells.append(cell)
    return book, crlf_cells


def _translated_formula(cell, destination):
    if cell.data_type != "f" or not isinstance(cell.value, str):
        return None
    try:
        return Translator(cell.value, origin=cell.coordinate).translate_formula(destination)
    except (TokenizerError, TranslatorError, ValueError, IndexError):
        # Some Excel syntax (such as spill references) cannot be translated.
        return None


def _check_formula(ws, below, flag):
    # Compare both neighbors as if copied into the middle cell. Leave the
    # first and last records (often totals) and empty cells to other checks.
    cell = ws.cell(below.row - 1, below.column)
    if cell.value is None or (isinstance(cell.value, str) and not cell.value.strip()):
        return
    above = ws.cell(below.row - 2, below.column)
    expected = _translated_formula(above, cell.coordinate)
    if expected is None or expected != _translated_formula(below, cell.coordinate):
        return
    if cell.data_type == "f":
        actual = _translated_formula(cell, cell.coordinate)
        if actual is None or actual == expected:
            return
    flag(cell, "Moderate", "inconsistent_formula",
         f"Check this cell against the formulas in {above.coordinate} and {below.coordinate}.")


def _check_outliers(cells, flag):
    numbers = []
    for cell in cells:
        value = cell.value
        if type(value) in (int, float):
            number = Decimal(str(value))
        elif cell.data_type == "s" and isinstance(value, str) and NUMBER.fullmatch(value.strip()):
            number = Decimal(value.strip())
        else:
            continue
        if number.is_finite():
            numbers.append((cell, number))
    if len(numbers) < 5:
        return

    values = [value for _, value in numbers]
    with localcontext() as context:
        # Keep all input places, with room for quarter steps and the margins.
        context.prec = max(v.adjusted() for v in values) - min(v.as_tuple().exponent for v in values) + 5
        q1, _, q3 = quantiles(values, method="inclusive")
        # When the middle half is constant, allow small changes around that value.
        spread = q3 - q1 or abs(q1)
        if not spread:
            return
        low, high = q1 - 3 * spread, q3 + 3 * spread
    for cell, value in numbers:
        if value < low or value > high:
            flag(cell, "Low", "outlier",
                 f"Check this value against the middle half of the column ({q1:g} to {q3:g}).")


def _names(names):
    if isinstance(names, str):
        names = [names]
    return {name.strip().casefold() for name in names}


PATTERN_SECONDS = 5  # for all values of one column


def _matches(column, pattern, text, spent):
    """Match one value. All values of a column share PATTERN_SECONDS."""
    started = perf_counter()
    try:
        return pattern.fullmatch(text, timeout=max(PATTERN_SECONDS - spent[column], 0.001))
    except TimeoutError:
        raise ValueError(
            f"The pattern for column '{column}' takes too long. "
            "Avoid repeats inside repeats, such as (a+)+.") from None
    finally:
        spent[column] += perf_counter() - started


def _compile_patterns(patterns):
    """Compile column patterns up front, so a bad one fails before scanning."""
    compiled = {}
    for name, pattern in (patterns or {}).items():
        column = str(name).strip().casefold()
        if not isinstance(pattern, str) or not pattern:
            raise ValueError(f"Pattern for column '{name}' must be a non-empty string.")
        try:
            compiled[column] = regex.compile(pattern)
        except regex.error as error:
            raise ValueError(f"Invalid pattern for column '{name}': {error}.") from error
    return compiled


def scan(path, *, required=(), unique=(), normalize_unique=False, outliers=(),
         patterns=None, sheet=None, delimiter=None):
    """Inspect row-one headers and subsequent records, optionally on one sheet.

    Set normalize_unique=True to ignore case and outer whitespace in unique text columns.
    """
    patterns = _compile_patterns(patterns)
    spent = Counter()
    source = Path(path)
    book, crlf_cells = _open(source, delimiter)
    required, unique, outliers = _names(required), _names(unique), _names(outliers)
    findings = []
    for ws in ([book[sheet]] if sheet is not None else book.worksheets):
        def flag(cell, severity, code, message):
            findings.append(Finding(severity, ws.title, cell.coordinate, code, message))

        headers = next(ws.iter_rows(min_row=1, max_row=1))
        # CSV fields, including explicit empty fields, are strings. Only the
        # padding added by iter_rows for shorter records has a value of None.
        csv_width = sum(c.value is not None for c in headers) if source.suffix.lower() == ".csv" else 0
        names = [str(c.value).strip().casefold() if c.value is not None else "" for c in headers]
        counts = Counter(names)
        for c, name in zip(headers, names):
            if not name:
                flag(c, "High", "empty_header", "Give this column a name.")
            elif counts[name] > 1:
                flag(c, "High", "duplicate_header", "Give each column a distinct name.")
            if name and isinstance(c.value, str) and c.data_type != "f" and c.value != c.value.strip():
                leading = c.value != c.value.lstrip()
                trailing = c.value != c.value.rstrip()
                where = "leading and trailing" if leading and trailing else "leading" if leading else "trailing"
                flag(c, "Low", "header_whitespace", f"Trim {where} whitespace from this column name.")
        for missing in sorted((required | unique | outliers | set(patterns)) - set(names)):
            flag(headers[0], "High", "missing_column", f"Add the expected column '{missing}'.")
        seen = defaultdict(dict)
        repeated = set()
        last_record = 1
        for row_no, row in enumerate(ws.iter_rows(min_row=2), 2):
            if all(c.value is None or c.value == "" for c in row):
                continue
            # A gap is only inside the data once another record follows it.
            for gap in range(last_record + 1, row_no):
                flag(ws.cell(gap, 1), "Low", "blank_row", "Review this empty row before import.")
            last_record = row_no
            if csv_width and row[csv_width - 1].value is None:
                width = next(i for i, c in enumerate(row) if c.value is None)
                flag(row[width], "High", "short_row",
                     f"Expected {csv_width} values but found {width}. Check the CSV separators.")
            for c, name in zip(row, names):
                value = c.value
                if value is None or (isinstance(value, str) and not value.strip()):
                    if name in required:
                        flag(c, "High", "required", "Enter the required value.")
                    continue
                if name in unique:
                    if normalize_unique and c.data_type == "s":
                        key = ("text", value.strip().casefold())
                    else:
                        key = (type(value), value)
                    previous = seen[c.column].setdefault(key, c)
                    if previous != c:
                        if normalize_unique and previous.value != value:
                            msg = ("This value is similar to another in this column. "
                                   "They match if you ignore case and surrounding spaces.")
                        else:
                            msg = "This value repeats in a column declared unique."
                        if previous.coordinate not in repeated:
                            flag(previous, "High", "unique", msg)
                            repeated.add(previous.coordinate)
                        flag(c, "High", "unique", msg)
                if c.data_type == "f" and row_no >= 4:
                    _check_formula(ws, c, flag)
                if c.data_type == "e":
                    flag(c, "High", "excel_error", "Resolve the Excel error before import.")
                if name in patterns and c.data_type != "f" and isinstance(value, (str, int, float)) \
                        and not isinstance(value, bool):
                    if not _matches(name, patterns[name], str(value).strip(), spent):
                        flag(c, "Moderate", "pattern_mismatch",
                             f"Value does not match the expected pattern "
                             f"'{patterns[name].pattern}' for this column.")
                if not isinstance(value, str) or c.data_type == "f":
                    continue
                clean = value.strip()
                if clean != value:
                    flag(c, "Low", "whitespace", "Trim leading or trailing whitespace.")
                date = DATE.fullmatch(clean)
                if date:
                    a, b = map(int, date.groups()[:2])
                    if a != b and 1 <= a <= 12 and 1 <= b <= 12:
                        flag(c, "Moderate", "ambiguous_date", "Confirm day/month order or use YYYY-MM-DD.")
                if source.suffix.lower() in {".xlsx", ".xlsm"} and AMOUNT.search(name) and NUMBER.fullmatch(clean):
                    flag(c, "Moderate", "numeric_text", "Review this numeric text and convert to a number if appropriate.")
        for column, name in enumerate(names, 1):
            if name in outliers:
                cells = (ws.cell(row, column) for row in range(2, last_record + 1))
                _check_outliers(cells, flag)
    # Keep the original CSV text for all rules. The first XLSX serialization
    # can turn CRLF into two breaks on Windows without lxml.
    for cell in crlf_cells:
        cell.value = cell.value.replace("\r\n", "\n")
        cell.data_type = "s"  # A leading '=' is still literal CSV text.
    return Report(findings, book, source.resolve())
