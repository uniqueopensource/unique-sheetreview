# SheetReview

[![Open in Colab](https://colab.research.google.com/assets/colab-badge.svg)](https://colab.research.google.com/github/uniqueopensource/unique-sheetreview/blob/bf3832f723a7a3389bd642cfe7d8ecf5fcc22d03/SheetReview.ipynb) [![Launch Jupyter](https://img.shields.io/badge/Jupyter-launch-F37626?logo=jupyter&logoColor=white)](https://mybinder.org/v2/gh/uniqueopensource/unique-sheetreview/bf3832f723a7a3389bd642cfe7d8ecf5fcc22d03?urlpath=lab%2Ftree%2FSheetReview.ipynb) [![Open in VS Code](https://img.shields.io/badge/VS_Code-open-007ACC)](https://vscode.dev/github/uniqueopensource/unique-sheetreview/blob/bf3832f723a7a3389bd642cfe7d8ecf5fcc22d03/SheetReview.ipynb)

## Run the notebook

If Colab still shows **Upload (1)** and **Review file**, you are looking at the older widget. Open the Colab badge above in a fresh tab and run the install cell before the upload cell. The fixed Colab notebook shows **Choose Files** and starts the review automatically.

In Colab, run the install cell and then the upload cell. Click **Choose Files** and pick one CSV or XLSX. The upload cell waits for Colab to finish receiving the file, reviews it automatically, and downloads the annotated workbook. There is no separate **Review file** button in Colab. Run the upload cell again to review another file. If your browser blocks the download, use the printed workbook path to find and download it from Colab’s **Files** panel. Use the sample cell to try the scanner without uploading a file. Your input is processed in the connected Colab runtime.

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

## Checks

| Priority | What the scanner checks |
| --- | --- |
| High | Missing or duplicate headers, absent rule columns, empty required values, repeated values in declared unique columns, stored Excel error cells |
| Moderate | Ambiguous slash dates, numeric text in Excel amount, price, cost, quantity, total, revenue, or balance columns |
| Low | Blank rows and surrounding whitespace in text values |

Use `report.findings` to integrate with an upload form. Each finding has `severity`, `sheet`, `cell`, `code`, and `message`. Use `scan(path, sheet="Orders")` to restrict an Excel scan to one worksheet. By default the scanner runs on all worksheets, applying the same rules to each. Header rule names ignore case and surrounding spaces. Unique checks compare typed values exactly and skip blanks. Add a required rule when blanks should also be reported.

## Input and export behavior

- Supports comma-delimited UTF-8 CSV (including BOM) and ordinary .xlsx workbooks with headers in row one. Files are processed locally in memory.
- CSV identifiers keep their leading zeros. CSV values beginning with an equals sign remain literal text in the review workbook.
- The review copy uses a new .xlsx path and retains cell values. Review copies of complex workbooks are subject to openpyxl's format support. Formulas are preserved and are not evaluated.
- Review labels are based on the checks above. Business-specific rules, additional layouts, and large streaming inputs are outside this release.

## Development

```sh
python -m pip install -e .
python -m unittest discover -s tests -v
```

Released under the [MIT license](LICENSE).
