# MeasureToEXCEL

Utility to convert **OGP MeasureMind 3D** `.txt` measurement reports into formatted **Excel (`.xlsx`)** spreadsheets.

## Features

- **Automatic parsing:** Detects each `Step` block as an individual part (`Pieza 1, 2, 3...`) and extracts values from the `Actual` column.
- **Dynamic columns:** Automatically creates columns for all measured parameters found in the report, translating common MeasureMind 3D names (e.g., `Diameter` → `Diámetro`, `3D Circulari` → `Circularidad`, `X/Y/Z Location` → `Posición X/Y/Z`, `True Positio` → `Posición Real`, etc.) while keeping any new/unlisted parameters with their original names.
- **Clean Excel formatting:** Styled header row, 6-decimal numeric formatting (`0.000000`), and auto-adjusted column widths on a `"Mediciones"` worksheet.
- **Batch support:** Convert one or multiple `.txt` files at once; each `.xlsx` file is saved alongside its source `.txt` file.

## Usage

### Option 1: Standalone Executable (Windows)

Use `dist/ogp_a_excel.exe` (no Python installation required):

- **Double-click** `ogp_a_excel.exe` and select one or more `.txt` files from the dialog, **or**
- **Drag and drop** one or more `.txt` files directly onto `ogp_a_excel.exe`.

### Option 2: Run from Python

Install the dependency (`openpyxl`) and run the script:

```powershell
pip install openpyxl
python ogp_a_excel.py
```

You can also pass `.txt` files as command-line arguments:

```powershell
python ogp_a_excel.py report1.txt report2.txt
```

## Building the `.exe`

```powershell
pip install openpyxl pyinstaller
pyinstaller --onefile --windowed --clean ogp_a_excel.py
```

The standalone executable will be created at `dist/ogp_a_excel.exe`.

## Customization

To add or change Spanish column translations, edit the `RENOMBRAR_COLUMNAS` dictionary at the top of `ogp_a_excel.py`.
