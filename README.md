# numexcel

Convert **Apple Numbers** (`.numbers`) files to **Microsoft Excel** (`.xlsx`) on Windows  
with a simple drag-and-drop `.exe`.

---

## ✨ Features
- **Drag & drop**: Drop one or more `.numbers` files (or a folder) onto the EXE.
- **Double-click**: Opens a file/folder picker dialog if no arguments are provided.
- **Batch conversion**: If you drop a folder, it will convert every `.numbers` file inside.
- **Clean `.xlsx` output**: Writes each file as an Excel workbook, next to the original.
- **No console window**: Built with `--windowed`, shows message boxes instead.

> ⚠️ Note: On Windows only **Numbers → Excel** is supported.  
> **Excel → Numbers** requires macOS and the Apple Numbers app.

---

## 📦 Requirements (for building from source)
- Python 3.12 (recommended)
- Packages:
  ```bash
  pip install pyinstaller numbers-parser openpyxl
  ```

---

## 🔨 Build the EXE

1. Create and activate a virtual environment:
   ```bat
   py -3.12 -m venv .venv
   .venv\Scripts\activate
   ```

2. Install dependencies:
   ```bat
   python -m pip install --upgrade pip setuptools wheel
   python -m pip install pyinstaller numbers-parser openpyxl
   ```

3. Build:
   ```bat
   python -m PyInstaller --onefile --windowed --name numexcel --hidden-import numbers_parser numexcel_drop.py
   ```

4. The executable will be in:
   ```
   dist\numexcel.exe
   ```

---

## 🚀 Usage

### Drag & Drop
- Drag a `.numbers` file or a folder onto `numexcel.exe`.
- Output `.xlsx` will be created in the same folder.

### Double-Click
- Double-click `numexcel.exe`.
- A file dialog will open:
  - Select one or more `.numbers` files, or
  - Cancel and choose a folder to batch convert.

### Example
Input:
```
C:\Documents\Budget.numbers
```
Output:
```
C:\Documents\Budget.xlsx
```

---

## 🛠 Limitations
- Only table data is preserved (no charts, images, formatting).
- Multiple Numbers tables are exported as multiple Excel worksheets.
- Excel → Numbers conversion is not supported on Windows.

---

## 📄 License
MIT
