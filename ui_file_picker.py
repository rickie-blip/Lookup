"""File picker UI helpers for selecting input Excel files."""

from pathlib import Path
import tkinter as tk
from tkinter import filedialog

from config import DEFAULT_OUTPUT_SUFFIX


def select_input_file() -> Path | None:
    """Open a file picker and return the selected Excel file path."""
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    file_path = filedialog.askopenfilename(
        title="Select products Excel file",
        filetypes=[
            ("Excel files", "*.xlsx *.xls"),
            ("All files", "*.*"),
        ],
    )
    root.destroy()

    if not file_path:
        return None
    return Path(file_path)


def build_output_path(input_file: Path) -> Path:
    """Create output path beside input file with a deterministic suffix."""
    if not input_file.name:
        raise ValueError("Input file path must include a filename.")
    return input_file.with_name(f"{input_file.stem}{DEFAULT_OUTPUT_SUFFIX}.xlsx")
