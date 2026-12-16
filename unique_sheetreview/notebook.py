"""Launch SheetReview in Colab or a Jupyter-compatible notebook."""
from pathlib import Path
from tempfile import TemporaryDirectory, mkdtemp

from . import scan


def _review_in_colab(files, review):
    """Use Colab's file bridge instead of the ipywidgets upload channel."""
    print("Choose one CSV or XLSX file to review.")
    with TemporaryDirectory(prefix="sheetreview-upload-") as upload_dir:
        uploaded = files.upload(target_dir=upload_dir)
        if not uploaded:
            print("No file uploaded. Run this cell again to try again.")
            return None
        if len(uploaded) != 1:
            print("Select one file at a time. Run this cell again to try again.")
            return None

        source = Path(next(iter(uploaded)))
        if not source.is_absolute():
            source = Path(upload_dir) / source
        if source.resolve().parent != Path(upload_dir).resolve() or not source.is_file():
            raise ValueError("Colab did not save the selected file in the upload folder.")
        if source.suffix.lower() not in {".csv", ".xlsx"}:
            print("SheetReview supports CSV and XLSX files. Run this cell again to choose one.")
            return None
        del uploaded  # The upload helper already saved the file in the runtime.

        # Colab starts the download in the frontend. Keep the export available
        # after this cell completes so it can also be downloaded again.
        with TemporaryDirectory(prefix="sheetreview-export-") as work_dir:
            summary, reviewed = review(source, Path(work_dir))
            final = Path(mkdtemp(prefix="sheetreview-result-")) / reviewed.name
            reviewed.replace(final)

    print(summary)
    print(f"Review workbook: {final}")
    files.download(str(final))
    return final


def launch_review(*, required=(), unique=(), sheet=None):
    """Review a notebook upload, using Colab's native picker in Colab."""
    def review(path, folder):
        report = scan(path, required=required, unique=unique, sheet=sheet)
        return str(report), report.save_review_copy(folder / "sheet_review.xlsx")

    try:
        from google.colab import files
    except ImportError:
        from unique_interface import FileInterface

        return FileInterface(review, title="SheetReview").launch()

    return _review_in_colab(files, review)
