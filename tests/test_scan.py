import tempfile
import unittest
from decimal import localcontext
from io import BytesIO
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from unique_sheetreview import scan


class ScanTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.folder = Path(tmp.name)

    def test_xlsm_review_excludes_macros_and_preserves_header_note(self):
        book = Workbook()
        book.active.append(["Amount"])
        book.active.append(["12.50"])
        book.active["A1"].comment = Comment("In euros", "Owner")
        stream = BytesIO()
        book.save(stream)
        path = self.folder / "orders.XLSM"
        with ZipFile(stream) as source, ZipFile(path, "w") as target:
            for name in source.namelist():
                data = source.read(name)
                if name == "[Content_Types].xml":
                    data = data.replace(b"openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                                        b"ms-excel.sheet.macroEnabled.main+xml")
                target.writestr(name, data)
            target.writestr("xl/vbaProject.bin", b"inert test placeholder")

        original = path.read_bytes()
        report = scan(path)
        self.assertEqual([f.code for f in report.findings], ["numeric_text"])
        with self.assertRaises(ValueError):
            report.save_review_copy(self.folder / "review.xlsm")
        out = report.save_review_copy(self.folder / "review.xlsx")
        with ZipFile(out) as review:
            self.assertNotIn("xl/vbaProject.bin", review.namelist())
            self.assertNotIn(b"macroEnabled", review.read("[Content_Types].xml"))
        ws = load_workbook(out).active
        self.assertIn("In euros", ws["A1"].comment.text)
        self.assertIn("Macros were omitted", ws["A1"].comment.text)
        self.assertEqual(ws["A2"].value, "12.50")
        self.assertEqual(path.read_bytes(), original)

    def test_xlsm_review_with_only_a_chart_sheet_visible(self):
        book = Workbook()
        data = book.active
        data.append(["Amount"])
        data.append([12])
        chart = BarChart()
        chart.add_data(Reference(data, min_col=1, min_row=2, max_row=2))
        book.create_chartsheet("Chart").add_chart(chart)
        data.sheet_state = "hidden"
        path = self.folder / "chart.xlsm"
        book.save(path)

        review = load_workbook(scan(path).save_review_copy(self.folder / "review.xlsx"))
        self.assertEqual(review["Chart"].sheet_state, "visible")
        self.assertEqual(review[data.title].sheet_state, "hidden")
        self.assertIn("Macros were omitted", review[data.title]["A1"].comment.text)

    def test_csv_delimiters_preserve_values(self):
        for i, (sep, options) in enumerate([
            (",", {}), (";", {}), ("\t", {}), (";", {"delimiter": ";"}),
            ("|", {"delimiter": "|"}),
        ]):
            with self.subTest(separator=sep, options=options):
                path = self.folder / "orders.csv"
                path.write_text(f'ID{sep}"Note, detail"\n001{sep}"=a;b"\n', encoding="utf-8-sig")
                report = scan(path, unique="ID", **options)
                self.assertEqual(report.findings, [])
                copy = report.save_review_copy(self.folder / f"review{i}.xlsx")
                self.assertEqual(list(load_workbook(copy).active.values),
                                 [("ID", "Note, detail"), ("001", "=a;b")])

    def test_single_csv_header_ignores_separators_in_data(self):
        path = self.folder / "notes.csv"
        path.write_text("Note\na;b\n", encoding="utf-8")
        copy = scan(path).save_review_copy(self.folder / "notes.xlsx")
        self.assertEqual(list(load_workbook(copy).active.values), [("Note",), ("a;b",)])

    def test_csv(self):
        path = self.folder / "data.csv"
        path.write_text("ID,Date,Name\n001,04/05/2026, Pat\n001,2026-01-01,=literal\n,,Ann\n")
        report = scan(path, required="ID", unique="ID")
        self.assertCountEqual([f.code for f in report.findings],
                              ["unique", "unique", "required", "ambiguous_date", "whitespace"])
        out = report.save_review_copy(self.folder / "review.xlsx")
        ws = load_workbook(out).active
        self.assertEqual(ws["A2"].value, "001")
        self.assertEqual(ws["C3"].data_type, "s")
        self.assertIn("Moderate", ws["B2"].comment.text)
        with self.assertRaises(FileExistsError):
            report.save_review_copy(out)

    def test_unique_can_ignore_case_and_surrounding_spaces(self):
        path = self.folder / "contacts.csv"
        path.write_text("Email,ID\nann@example.com,AB\n Ann@Example.com ,ab\nANN@example.com,AB\n",
                        encoding="utf-8")
        exact = scan(path, unique="Email")
        self.assertFalse(any(f.code == "unique" for f in exact.findings))

        report = scan(path, unique="Email", normalize_unique=True)
        matches = [f for f in report.findings if f.code == "unique"]
        self.assertEqual([f.cell for f in matches], ["A2", "A3", "A4"])
        self.assertTrue(all("similar" in f.message for f in matches))
        self.assertIn(("A3", "whitespace"), [(f.cell, f.code) for f in report.findings])
        reviewed = load_workbook(report.save_review_copy(self.folder / "review.xlsx")).active
        self.assertEqual(reviewed["A3"].value, " Ann@Example.com ")
        self.assertIn("similar", reviewed["A3"].comment.text)

    def test_normalized_unique_keeps_types_formulas_and_internal_spaces_distinct(self):
        book = Workbook()
        ws = book.active
        columns = ["Name", "Code", "ID", "Blank", "Formula", "Exact"]
        ws.append(columns)
        ws.append(["Straße", "a b", 1, " ", '="yes"', "same"])
        ws.append(["STRASSE", "ab", "1", "  ", '="YES"', "same"])
        ws.append([None, None, True])
        path = self.folder / "values.xlsx"
        book.save(path)

        report = scan(path, unique=columns, normalize_unique=True)
        matches = [f for f in report.findings if f.code == "unique"]
        self.assertEqual([f.cell for f in matches], ["A2", "A3", "F2", "F3"])
        self.assertIn("similar", matches[0].message)
        self.assertIn("repeats", matches[2].message)

    def test_header_whitespace_keeps_rules_matching_normalized_names(self):
        rows = [[" ID", "Name ", "\tCode ", "Clean", "   "],
                ["A", "", "BAD", "ok", ""], ["A", "Pat", "OK", "ok", ""]]
        for suffix in ("csv", "xlsx"):
            with self.subTest(suffix=suffix):
                path = self.folder / f"headers.{suffix}"
                if suffix == "csv":
                    path.write_text("\n".join(",".join(row) for row in rows) + "\n", encoding="utf-8")
                else:
                    book = Workbook()
                    for row in rows:
                        book.active.append(row)
                    book.save(path)
                original = path.read_bytes()
                report = scan(path, required=["name"], unique=["ID"], patterns={"code": "OK"})
                spaces = [f for f in report.findings if f.code == "header_whitespace"]
                self.assertEqual([(f.cell, f.severity) for f in spaces],
                                 [("A1", "Low"), ("B1", "Low"), ("C1", "Low")])
                for finding, where in zip(spaces, ("leading", "trailing", "leading and trailing")):
                    self.assertIn(where, finding.message)
                self.assertCountEqual([(f.cell, f.code) for f in report.findings if f not in spaces],
                                      [("E1", "empty_header"), ("B2", "required"),
                                       ("C2", "pattern_mismatch"), ("A2", "unique"), ("A3", "unique")])
                output = report.save_review_copy(self.folder / f"review-{suffix}.xlsx")
                reviewed = load_workbook(output).active
                self.assertEqual([reviewed[f.cell].value for f in spaces], rows[0][:3])
                self.assertTrue(all(f.message in reviewed[f.cell].comment.text for f in spaces))
                self.assertEqual(path.read_bytes(), original)

    def test_csv_review_preserves_line_count_but_checks_original_values(self):
        path = self.folder / "addresses.csv"
        data = b'ID,Address,Note\r\n001,"A\r\nB","=A\r\nB"\r\n002,"A\nB","C\r\n\r\nD"\r\n'
        path.write_bytes(data)
        report = scan(path, unique=["Address"], patterns={"Address": r"A\r\nB"})
        self.assertEqual([(f.cell, f.code) for f in report.findings], [("B3", "pattern_mismatch")])

        for name in ("first.xlsx", "second.xlsx"):
            book = load_workbook(report.save_review_copy(self.folder / name))
            try:
                ws = book.active
                self.assertEqual(ws["B2"].value, "A\nB")
                self.assertEqual(ws["B3"].value, "A\nB")
                self.assertEqual(ws["C2"].value, "=A\nB")
                self.assertEqual(ws["C2"].data_type, "s")
                self.assertEqual(ws["C3"].value, "C\n\nD")
            finally:
                book.close()
        self.assertEqual(path.read_bytes(), data)

    def test_csv_short_record(self):
        path = self.folder / "short.csv"
        path.write_text('ID,Name,City\n1,"Lee, Pat"\n2,Ann,\n3,,Paris\n4,Sam,Rome,extra\n')
        report = scan(path)
        short = [f for f in report.findings if f.code == "short_row"]
        self.assertEqual([f.cell for f in short], ["C2"])
        self.assertIn("Expected 3", short[0].message)
        self.assertIn("found 2", short[0].message)
        ws = load_workbook(report.save_review_copy(self.folder / "marked.xlsx")).active
        self.assertIn(short[0].message, ws["C2"].comment.text)

    def test_empty_excel_cell_is_not_a_short_record(self):
        book = Workbook()
        book.active.append(["ID", "Name", "City"])
        book.active.append([1, "Pat"])
        path = self.folder / "optional.xlsx"
        book.save(path)
        self.assertEqual(scan(path).findings, [])

    def test_breaks_in_copied_formulas(self):
        book = Workbook()
        ws = book.active
        ws.append(["Units", "Cost", "Tax", "Rate"])
        ws.append([2, "=A2*10", "=B2*$D$2", 0.1])
        ws.append([3, 30, "=B2*$D$2"])
        ws.append([4, "=A4*10", "=B4*$D$2"])
        path = self.folder / "copied.xlsx"
        book.save(path)
        report = scan(path)
        self.assertEqual([(f.cell, f.code) for f in report.findings],
                         [("B3", "inconsistent_formula"), ("C3", "inconsistent_formula")])
        marked = load_workbook(report.save_review_copy(self.folder / "marked.xlsx")).active
        self.assertEqual(marked["B3"].value, 30)
        self.assertEqual(marked["C3"].value, "=B2*$D$2")
        self.assertIn("C3", marked["C3"].comment.text)

    def test_copied_formulas_and_trailing_totals(self):
        book = Workbook()
        ws = book.active
        ws.append(["Units", "Cost", "Sum so far"])
        for row in range(2, 6):
            ws.append([10, f"=$A{row}*2", f"=SUM(B$2:B{row})"])
        ws.append(["Total", "=SUM(B2:B5)", 80])
        path = self.folder / "totals.xlsx"
        book.save(path)
        self.assertEqual(scan(path).findings, [])

    def test_only_compare_matching_excel_neighbors(self):
        book = Workbook()
        ws = book.active
        ws.append(["Units", "Different rules", "Gap", "Spill"])
        ws.append([10, "=A2*2", "=A2", "=A2#"])
        ws.append([15, 45, None, 15])
        ws.append([20, "=A4*4", "=A4", "=A4#"])
        path = self.folder / "boundaries.xlsx"
        book.save(path)
        self.assertEqual(scan(path).findings, [])

        path = self.folder / "literal.csv"
        path.write_text("Units,Cost\n10,=A2*2\n15,30\n20,=A4*2\n", encoding="utf-8")
        self.assertEqual(scan(path).findings, [])

    def test_notebook_table_escapes_text_and_keeps_print_output(self):
        book = Workbook()
        book.active.title = "Orders <West> & Co"
        book.active.append(["Amount", "Name"])
        book.active.append(["1.75", " Alex"])
        path = self.folder / "orders.xlsx"
        book.save(path)
        report = scan(path, required=["<region>"])
        table = report._repr_html_()
        self.assertIn("Orders &lt;West&gt; &amp; Co", table)
        self.assertIn("&lt;region&gt;", table)
        self.assertNotIn("<region>", table)
        for label, color in [("High", "FFC7CE"), ("Moderate", "FFEB9C"), ("Low", "DDEBF7")]:
            self.assertIn(label, table)
            self.assertIn(color, table)
        self.assertEqual(str(report).splitlines()[0], "High: 1 | Moderate: 1 | Low: 1")
        self.assertIn("[High] Orders <West> & Co!A1", str(report))

    def test_notebook_table_limits_only_the_preview(self):
        path = self.folder / "orders.csv"
        path.write_text("ID\n" + "duplicate\n" * 25, encoding="utf-8")
        report = scan(path, unique=["ID"])
        table = report._repr_html_()
        self.assertIn("20 of 25 findings", table)
        self.assertIn(">A2<", table)
        self.assertIn(">A21<", table)
        self.assertNotIn(">A22<", table)
        self.assertIn("Data!A26", str(report))
        self.assertEqual(len(report.findings), 25)
        self.assertIn("No findings", scan(path)._repr_html_())

    def test_xlsx(self):
        book = Workbook()
        ws = book.active
        ws.append(["Amount", "Amount", "Name"])
        ws.append(["1.75", 2, "Bob"])
        ws.merge_cells("C1:D1")
        path = self.folder / "sample.xlsx"
        book.save(path)
        report = scan(path, required=["Code"])
        self.assertCountEqual([f.code for f in report.findings],
                              ["duplicate_header", "duplicate_header", "empty_header", "missing_column", "numeric_text"])
        with self.assertRaises(ValueError):
            report.save_review_copy(path)
        ws = load_workbook(report.save_review_copy(self.folder / "marked.xlsx")).active
        self.assertIn("D1", ws["C1"].comment.text)
        self.assertIsNone(load_workbook(path).active["A2"].comment)

    def test_trailing_formatting_does_not_add_blank_row_comments(self):
        book = Workbook()
        ws = book.active
        ws.append(["ID", "Total"])
        ws.append(["A", 10])
        ws["B5"] = 0
        for i in range(6, 1001):
            ws.cell(i, 2).number_format = "0.00"
        path = self.folder / "formatted.xlsx"
        book.save(path)

        report = scan(path)
        blanks = [f.cell for f in report.findings if f.code == "blank_row"]
        self.assertEqual(blanks, ["A3", "A4"])
        review = load_workbook(report.save_review_copy(self.folder / "review.xlsx")).active
        self.assertIsNotNone(review["A3"].comment)
        self.assertIsNone(review["A6"].comment)
        self.assertIsNone(review["A1000"].comment)
        self.assertEqual(review["B1000"].number_format, "0.00")

    def test_clean(self):
        path = self.folder / "clean.csv"
        path.write_text("ID,Total\n001,42\n")
        self.assertEqual(scan(path).findings, [])

    def test_outliers_are_opt_in_and_column_specific(self):
        path = self.folder / "prices.csv"
        path.write_text("ID,Price\n1,10\n2,20\n3,30\n4,40\n19900,19900\n", encoding="utf-8")
        self.assertEqual(scan(path).findings, [])
        report = scan(path, outliers=" price ")
        self.assertEqual([(f.cell, f.code, f.severity) for f in report.findings],
                         [("B6", "outlier", "Low")])
        self.assertIn("20 to 40", report.findings[0].message)

    def test_outliers_need_five_numbers_per_sheet(self):
        book = Workbook()
        for sheet, values in [(book.active, [10, 20, 30, 19900, None, True, "=2", "00123", "N/A"]),
                              (book.create_sheet("Returns"), [10, 20, "-199.50", 30, 40])]:
            sheet.append(["Value"])
            for value in values:
                sheet.append([value])
        path = self.folder / "values.xlsx"
        book.save(path)
        report = scan(path, outliers=["Value"])
        self.assertEqual([(f.sheet, f.cell) for f in report.findings if f.code == "outlier"],
                         [("Returns", "A4")])

    def test_outliers_with_repeated_values_and_exact_boundary(self):
        path = self.folder / "prices.csv"
        path.write_text("Price,Cost\n10,0.01\n10,0.01\n10,0.03\n10,0.05\n10,0.17\n"
                        "11,\n19900,\n10,\n10,\n", encoding="utf-8")
        report = scan(path, outliers=["Price", "Cost"])
        self.assertEqual([(f.cell, f.code) for f in report.findings], [("A8", "outlier")])

    def test_outliers_are_independent_of_decimal_precision(self):
        path = self.folder / "prices.csv"
        path.write_text("Price\n10001\n10002\n10003\n10004\n19999\n", encoding="utf-8")
        with localcontext() as context:
            context.prec = 4
            report = scan(path, outliers="Price")
            self.assertEqual(context.prec, 4)
        self.assertEqual([(f.cell, f.code) for f in report.findings], [("A6", "outlier")])

    def test_column_patterns(self):
        path = self.folder / "orders.csv"
        path.write_text("OrderID,Postcode\nORD-2026-0001,11001\nORD/2,1100\n,12345\n")
        report = scan(path, patterns={"orderid": r"ORD-\d{4}-\d{4}", "Postcode": r"\d{5}"})
        mismatches = [(f.cell, f.code) for f in report.findings if f.code == "pattern_mismatch"]
        self.assertEqual(mismatches, [("A3", "pattern_mismatch"), ("B3", "pattern_mismatch")])

    def test_bad_pattern_fails_before_scan(self):
        missing = self.folder / "does-not-exist.csv"
        with self.assertRaisesRegex(ValueError, "Invalid pattern for column 'OrderID'"):
            scan(missing, patterns={"OrderID": "(["})

    def test_slow_pattern_stops_the_scan_with_an_explanation(self):
        path = self.folder / "slow.csv"
        path.write_text("ID\n" + "a" * 60 + "!\n")
        with patch("unique_sheetreview.PATTERN_SECONDS", 0.2):
            for pattern in [r"(a|a)+", r"(a{1,30}){1,30}"]:
                with self.subTest(pattern=pattern), self.assertRaisesRegex(ValueError, "column 'id' takes too long"):
                    scan(path, patterns={"ID": pattern})

    def test_pattern_for_missing_column(self):
        path = self.folder / "clean.csv"
        path.write_text("ID\n001\n")
        report = scan(path, patterns={"OrderID": r"ORD-\d+"})
        self.assertEqual([f.code for f in report.findings], ["missing_column"])
