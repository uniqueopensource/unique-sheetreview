<div align="center">

<h1>SheetReview</h1>

**Review CSV and Excel files, and flag data-quality issues.**

Get back a marked-up copy of the workbook.

[Website](https://uniqueoss.com) · [Releases](https://github.com/uniqueopensource/unique-sheetreview/releases) · [Issues](https://github.com/uniqueopensource/unique-sheetreview/issues)

[![PyPI version](https://img.shields.io/pypi/v/unique-sheetreview?logo=pypi&logoColor=white&label=PyPI&color=3775A9)](https://pypi.org/project/unique-sheetreview/)
[![Docker pulls](https://img.shields.io/docker/pulls/uniqueoss/unique-sheetreview?logo=docker&logoColor=white&label=docker%20pulls&color=2496ED)](https://hub.docker.com/r/uniqueoss/unique-sheetreview)
[![Open in Colab](https://colab.research.google.com/assets/colab-badge.svg)](https://colab.research.google.com/github/uniqueopensource/unique-sheetreview/blob/bf3832f723a7a3389bd642cfe7d8ecf5fcc22d03/SheetReview.ipynb)
[![Launch Jupyter](https://img.shields.io/badge/Jupyter-launch-F37626?logo=jupyter&logoColor=white)](https://mybinder.org/v2/gh/uniqueopensource/unique-sheetreview/bf3832f723a7a3389bd642cfe7d8ecf5fcc22d03?urlpath=lab%2Ftree%2FSheetReview.ipynb)
[![Open in VS Code](https://img.shields.io/badge/VS_Code-open-007ACC)](https://vscode.dev/github/uniqueopensource/unique-sheetreview/blob/bf3832f723a7a3389bd642cfe7d8ecf5fcc22d03/SheetReview.ipynb)
[![License](https://img.shields.io/badge/license-MIT-2EA44F)](LICENSE)

</div>

**Windows**

```powershell
py -m pip install unique-sheetreview
```

**macOS and Linux (Terminal)**

```sh
python3 -m pip install unique-sheetreview
```

## Run the notebook

If Colab still shows **Upload (1)** and **Review file**, you are looking at the older widget. Open the Colab badge above in a fresh tab and run the install cell before the upload cell. The fixed Colab notebook shows **Choose Files** and starts the review automatically.

In Colab, run the install cell and then the upload cell. Click **Choose Files** and pick one CSV, XLSX or XLSM file. The upload cell waits for Colab to finish receiving the file, reviews it automatically, and downloads the annotated workbook. There is no separate **Review file** button in Colab. Run the upload cell again to review another file. If your browser blocks the download, use the printed workbook path to find and download it from Colab’s **Files** panel. Use the sample cell to try the scanner without uploading a file. Your input is processed in the connected Colab runtime.

In JupyterLab or the desktop VS Code notebook editor, select a Python kernel and run the same notebook. Select a CSV or XLSX in the SheetReview widget, click **Review file**, then download the marked workbook. The Jupyter badge launches Binder, a public hosted service. For a local runtime, download [SheetReview.ipynb](https://raw.githubusercontent.com/uniqueopensource/unique-sheetreview/bf3832f723a7a3389bd642cfe7d8ecf5fcc22d03/SheetReview.ipynb).

To use the widget in a notebook of your own, install the notebook extra with `python -m pip install "unique-sheetreview[notebook]"`. In a Python notebook, run:

```python
from unique_sheetreview.notebook import launch_review

review = launch_review()
```

The Jupyter widget is provided by [Unique Interface](https://github.com/uniqueopensource/unique-interface#readme). The [cell-based quickstart](https://github.com/uniqueopensource/unique-sheetreview/blob/main/Quickstart.ipynb) is also available.

Give SheetReview a CSV or Excel file and get a list of data-quality issues with the sheet, cell, priority, and suggested fix. Export the findings as an Excel copy with highlighted cells and comments for the person who supplied the data.

## Quick start

Requires Python 3.10 or later.

```sh
python -m pip install unique-sheetreview
```

```python
from unique_sheetreview import scan

report = scan("orders.xlsx")
print(report)
report.save_review_copy("orders_review.xlsx")
```

For CSV files, `scan` checks the first header line for a comma, semicolon or tab.
If the header is ambiguous, it defaults to a comma. To choose the separator
yourself, use `scan("orders.csv", delimiter=";")` or `delimiter="\t"`.

## Run with Docker

No Python needed. From the folder with your CSV or XLSX file:

```sh
docker run --rm -v "${PWD}:/data" uniqueoss/unique-sheetreview:0.1.0 orders.csv --output review.xlsx
```

The command is the same in Bash, zsh and PowerShell. Add `--required OrderID` or `--unique OrderID` to check a column.

## Try the sample

From the repository root, use the included [orders.csv](examples/orders.csv). For this example, each row must have a distinct order ID.

```python
from unique_sheetreview import scan

report = scan("examples/orders.csv", required=["OrderID"], unique=["OrderID"])
print(report)
report.save_review_copy("orders_review.xlsx")
```

The sample produces **3 High, 1 Moderate, and 1 Low** findings.

| Priority | Cells | Finding |
| --- | --- | --- |
| High | A2, A3 | Order ID 101 occurs twice. |
| High | A4 | A required order ID is missing. |
| Moderate | B2 | 04/05/2026 has two possible day/month interpretations. |
| Low | C2 | The name has a leading space. |

## Preview a report in Jupyter

Put `report` on the last line of a cell to see the first 20 findings in scan order, with the total count and the same priority colors as the review workbook.

```python
from unique_sheetreview import scan

report = scan("examples/orders.csv", required=["OrderID"], unique=["OrderID"])
report
```

Use `print(report)` for the full text or `report.findings` for every finding. The preview limit only affects the table.

## Checks

| Priority | What the scanner checks |
| --- | --- |
| High | Missing or duplicate headers, CSV records with fewer fields than the header, absent rule columns, empty required values, repeated values in declared unique columns, stored Excel error cells |
| Moderate | Values that do not match a declared column pattern, ambiguous slash dates, numeric text in Excel amount, price, cost, quantity, total, revenue, or balance columns, breaks in copied Excel formulas |
| Low | Blank rows before or between records, surrounding whitespace in text values, unusual numbers in selected columns |

Use `scan("orders.csv", outliers=["Price"])` to look for unusual numbers. This check is off by default. Choose measurements such as prices or quantities and leave out identifiers. Each column on each sheet needs at least five numbers. Excel numbers and plain numeric text such as `12.50` count. Blanks, formulas, and codes such as `00123` are skipped.

For prices `10, 20, 30, 40, 19900`, the middle half runs from 20 to 40. SheetReview flags a value more than three times that width beyond either end, so only 19900 gets a Low `outlier` finding. If both ends are the same, it uses the size of that number as the width and skips the check if both are zero.

To check that values in a column follow a format, pass a regular expression per column with `patterns`. The whole value must match:

```python
report = scan(
    "orders.xlsx",
    patterns={
        "OrderID": r"ORD-\d{4}-\d{4}",   # ORD-2026-0001
        "Postcode": r"\d{5}",              # 11001
    },
)
```

Values that do not match get a `pattern_mismatch` finding; blank values are skipped (add a `required` rule if blanks should also be reported). Patterns are compiled before the scan starts, so an invalid pattern raises `ValueError` naming the column instead of failing halfway through. Matching has a time limit of 5 seconds in total for all values of one column, so a slow pattern such as `(a+)+` stops the scan with a `ValueError` naming the column instead of hanging.

Use `report.findings` to integrate with an upload form. Each finding has `severity`, `sheet`, `cell`, `code`, and `message`. Use `scan(path, sheet="Orders")` to restrict an Excel scan to one worksheet. By default the scanner runs on all worksheets, applying the same rules to each. Header rule names ignore case and surrounding spaces. Headers with leading or trailing spaces receive a `header_whitespace` finding at the header cell; matching still uses the trimmed name. Unique checks skip blanks and compare typed values exactly by default. Add a required rule when blanks should also be reported.

To also catch similar entries such as `ann@example.com` and `Ann@Example.com `, opt in when calling `scan`:

```python
report = scan("contacts.csv", unique="Email", normalize_unique=True)
```

This ignores case and surrounding whitespace in text for all columns listed in `unique`. It keeps spaces inside the text and compares numbers and formulas exactly. The `unique` finding explains when values are only similar. The review copy keeps the original spelling and spaces.

For example, if B2 contains `=A2*2` and B4 contains `=A4*2`, SheetReview expects `=A3*2` in B3. A fixed value or a different formula there gets an `inconsistent_formula` finding. Both neighboring formulas must agree when copied to that row. This skips blanks, trailing totals and formulas that openpyxl cannot translate. Review intentional exceptions before changing them.

## Input and export behavior

- Supports UTF-8 CSV (including BOM), .xlsx and .xlsm workbooks with headers in row one. Files are processed locally in memory.
- You can pass an .xlsm workbook to `scan` or upload it in Colab. SheetReview never runs macros. The .xlsx review copy omits them and adds a note to cell A1 on the first visible worksheet. Keep the original .xlsm file if you need the macros.
- CSV identifiers keep their leading zeros. CSV values beginning with an equals sign remain literal text in the review workbook.
- The review copy uses a new .xlsx path and retains cell values. Review copies of complex workbooks are subject to openpyxl's format support. Formulas are preserved and are not evaluated.
- Review labels are based on the checks above. Business-specific rules, additional layouts, and large streaming inputs are outside this release.

## Development

```sh
python -m pip install -e .
python -m unittest discover -s tests -v
```

Released under the [MIT license](LICENSE).

<!-- CONTRIBUTORS:START -->
<h2>Contributors <a href="https://github.com/uniqueopensource/unique-sheetreview/graphs/contributors"><img src="https://raw.githubusercontent.com/uniqueopensource/unique-sheetreview/main/.github/contributors/count.svg" alt="9" height="20" align="top"/></a></h2>
<p>
  <a href="https://github.com/KPhanindraReddy" title="KPhanindraReddy"><img src="https://raw.githubusercontent.com/uniqueopensource/unique-sheetreview/main/.github/contributors/kphanindrareddy.svg" width="40" height="40" alt="KPhanindraReddy"/></a>
  <a href="https://github.com/Saksham576" title="Saksham576"><img src="https://raw.githubusercontent.com/uniqueopensource/unique-sheetreview/main/.github/contributors/saksham576.svg" width="40" height="40" alt="Saksham576"/></a>
  <a href="https://github.com/claude" title="claude"><img src="https://raw.githubusercontent.com/uniqueopensource/unique-sheetreview/main/.github/contributors/claude.svg" width="40" height="40" alt="claude"/></a>
  <a href="https://github.com/jamalstingray" title="jamalstingray"><img src="https://raw.githubusercontent.com/uniqueopensource/unique-sheetreview/main/.github/contributors/jamalstingray.svg" width="40" height="40" alt="jamalstingray"/></a>
  <a href="https://github.com/durgeshmatam" title="durgeshmatam"><img src="https://raw.githubusercontent.com/uniqueopensource/unique-sheetreview/main/.github/contributors/durgeshmatam.svg" width="40" height="40" alt="durgeshmatam"/></a>
  <a href="https://github.com/Enrilefty" title="Enrilefty"><img src="https://raw.githubusercontent.com/uniqueopensource/unique-sheetreview/main/.github/contributors/enrilefty.svg" width="40" height="40" alt="Enrilefty"/></a>
  <a href="https://github.com/mingqian-lab" title="mingqian-lab"><img src="https://raw.githubusercontent.com/uniqueopensource/unique-sheetreview/main/.github/contributors/mingqian-lab.svg" width="40" height="40" alt="mingqian-lab"/></a>
  <a href="https://github.com/Murtuza-Chawala" title="Murtuza-Chawala"><img src="https://raw.githubusercontent.com/uniqueopensource/unique-sheetreview/main/.github/contributors/murtuza-chawala.svg" width="40" height="40" alt="Murtuza-Chawala"/></a>
  <a href="https://github.com/Vivekp088" title="Vivekp088"><img src="https://raw.githubusercontent.com/uniqueopensource/unique-sheetreview/main/.github/contributors/vivekp088.svg" width="40" height="40" alt="Vivekp088"/></a>
</p>
<!-- CONTRIBUTORS:END -->
