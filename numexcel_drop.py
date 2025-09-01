#!/usr/bin/env python3
"""
numexcel_drop: Drag-and-drop friendly Numbers -> Excel converter for Windows.

- Drag .numbers file(s) or a folder onto the EXE → creates .xlsx next to them.
- Double-click the EXE (no args) → file/folder picker appears.
- Windows only: .numbers -> .xlsx. (Excel -> Numbers needs macOS + Numbers app.)

Build (no console window):
    python -m PyInstaller --onefile --windowed --name numexcel ^
        --hidden-import numbers_parser numexcel_drop.py
"""

from __future__ import annotations

import sys
import traceback
from pathlib import Path
from typing import Any, Iterable, List, Sequence

# ---------- normalize numbers-parser API differences ----------

def _to_list(maybe: Any) -> List[Any]:
    val = maybe() if callable(maybe) else maybe
    try:
        return list(val)  # type: ignore[arg-type]
    except TypeError:
        return [val]

def _get_sheets(doc: Any) -> List[Any]:
    return _to_list(getattr(doc, "sheets"))

def _get_tables(sheet: Any) -> List[Any]:
    return _to_list(getattr(sheet, "tables"))

def _get_rows(table: Any) -> Iterable[Any]:
    rows_attr = getattr(table, "rows", None)
    return (_to_list(rows_attr) if rows_attr is not None else [])

# ---------- lazy imports ----------

def _require_numbers_parser():
    try:
        from numbers_parser import Document  # type: ignore
        return Document
    except Exception:
        _fatal_gui(
            "Missing dependency",
            "The 'numbers-parser' package is required.\n\nInstall it, then rebuild:\n\npip install numbers-parser openpyxl"
        )
        raise

def _require_openpyxl():
    try:
        import openpyxl  # type: ignore
        from openpyxl import Workbook
        return openpyxl, Workbook
    except Exception:
        _fatal_gui(
            "Missing dependency",
            "The 'openpyxl' package is required.\n\nInstall it, then rebuild:\n\npip install openpyxl"
        )
        raise

# ---------- file helpers ----------

def is_numbers_file(p: Path) -> bool:
    return p.suffix.lower() == ".numbers"

def is_excel_file(p: Path) -> bool:
    return p.suffix.lower() in (".xlsx", ".xlsm")

def default_out_path(inp: Path) -> Path:
    if is_numbers_file(inp):
        return inp.with_suffix(".xlsx")
    elif is_excel_file(inp):
        return inp.with_suffix(".numbers")
    return inp

def sanitize_ws_title(title: str) -> str:
    bad = set(r'[]:*?/\\')
    cleaned = ''.join('_' if c in bad else c for c in title).strip() or "Sheet"
    return cleaned[:31]

# ---------- conversions ----------

def numbers_to_xlsx(inp: Path, out: Path) -> None:
    Document = _require_numbers_parser()
    openpyxl, Workbook = _require_openpyxl()

    doc = Document(str(inp))

    wb = Workbook()
    if wb.worksheets:
        wb.remove(wb.worksheets[0])

    sheet_index = 0
    for sheet in _get_sheets(doc):
        sheet_index += 1
        tables = _get_tables(sheet)

        if not tables:
            wb.create_sheet(sanitize_ws_title(f"{getattr(sheet, 'name', None) or 'Sheet'}"))
            continue

        for t_index, table in enumerate(tables, start=1):
            sheet_name = getattr(sheet, "name", None) or f"Sheet{sheet_index}"
            table_name = getattr(table, "name", None) or f"Table{t_index}"
            ws_name = sanitize_ws_title(f"{sheet_name} - {table_name}")

            # ensure unique worksheet names
            base, i = ws_name, 1
            while ws_name in (ws.title for ws in wb.worksheets):
                suf = f"_{i}"
                ws_name = (base[:31 - len(suf)]) + suf
                i += 1

            ws = wb.create_sheet(ws_name)

            for r_idx, row in enumerate(_get_rows(table), start=1):
                for c_idx, cell in enumerate(row, start=1):
                    try:
                        ws.cell(row=r_idx, column=c_idx, value=getattr(cell, "value", None))
                    except Exception:
                        ws.cell(row=r_idx, column=c_idx, value=str(getattr(cell, "value", "")))

    if not wb.worksheets:
        wb.create_sheet("Sheet1")

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))

# ---------- GUI helpers (lazy tkinter import to keep linters happy) ----------

def _with_tk():
    import tkinter as tk  # type: ignore
    from tkinter import filedialog, messagebox  # type: ignore
    return tk, filedialog, messagebox

def _fatal_gui(title: str, msg: str) -> None:
    try:
        tk, _, messagebox = _with_tk()
        root = tk.Tk(); root.withdraw()
        messagebox.showerror(title, msg)
        root.destroy()
    except Exception:
        # fallback console
        print(f"[ERROR] {title}: {msg}", file=sys.stderr)

def _info_gui(title: str, msg: str) -> None:
    try:
        tk, _, messagebox = _with_tk()
        root = tk.Tk(); root.withdraw()
        messagebox.showinfo(title, msg)
        root.destroy()
    except Exception:
        print(f"[INFO] {title}: {msg}")

# ---------- core ----------

def process_path(p: Path) -> List[Path]:
    outputs: List[Path] = []
    if p.is_dir():
        for f in p.rglob("*"):
            if f.is_file() and is_numbers_file(f):
                out = default_out_path(f)
                try:
                    numbers_to_xlsx(f, out)
                    outputs.append(out)
                except Exception as e:
                    _fatal_gui("Conversion error", f"Failed on:\n{f}\n\n{e}")
    else:
        if is_numbers_file(p):
            out = default_out_path(p)
            numbers_to_xlsx(p, out)
            outputs.append(out)
        elif is_excel_file(p):
            _fatal_gui("Unsupported on Windows", "Excel → Numbers requires macOS with Apple Numbers installed.")
        else:
            _fatal_gui("Unsupported file", f"Not a .numbers/.xlsx: {p}")
    return outputs

def run_with_gui_picker() -> None:
    try:
        tk, filedialog, _ = _with_tk()
    except Exception:
        _fatal_gui("No GUI", "tkinter is not available. Please run from command line with a file path.")
        return

    root = tk.Tk(); root.withdraw()
    paths: List[Path] = []

    filenames = filedialog.askopenfilenames(
        title="Select .numbers files (or Cancel to choose a folder)",
        filetypes=[("Apple Numbers", "*.numbers"), ("All files", "*.*")]
    )
    if filenames:
        paths.extend(Path(f) for f in filenames)
    else:
        folder = filedialog.askdirectory(title="Or select a folder to batch convert")
        if folder:
            paths.append(Path(folder))
        else:
            root.destroy()
            return  # user cancelled

    root.destroy()

    converted: List[Path] = []
    for p in paths:
        try:
            converted.extend(process_path(Path(p)))
        except Exception as e:
            _fatal_gui(
                "Conversion error",
                f"Failed while processing:\n{p}\n\n{e}\n\n{traceback.format_exc()}"
            )

    if not converted:
        _info_gui("No files converted", "No .numbers files found/converted.")
    else:
        msg = "Converted file(s):\n" + "\n".join(str(x) for x in converted[:10])
        if len(converted) > 10:
            msg += f"\n... and {len(converted)-10} more."
        _info_gui("Done", msg)

def main(argv: Sequence[str]) -> None:
    # Drag & drop onto EXE → Windows passes paths as argv[1:].
    # Double-click (no args) → open GUI picker.
    args = list(argv[1:])
    if not args:
        run_with_gui_picker()
        return

    converted: List[Path] = []
    for a in args:
        try:
            converted.extend(process_path(Path(a)))
        except Exception as e:
            _fatal_gui("Conversion error", f"Failed on:\n{a}\n\n{e}")

    if converted:
        msg = "Converted file(s):\n" + "\n".join(str(x) for x in converted[:10])
        if len(converted) > 10:
            msg += f"\n... and {len(converted)-10} more."
        _info_gui("Done", msg)

if __name__ == "__main__":
    main(sys.argv)
