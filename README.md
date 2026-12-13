# Simple Sheets

A small, free Windows app for opening and lightly editing **.xlsx, .xls and .csv** files.
It doesn't try to replace Excel: use it to view, make quick edits, and copy data into Google Sheets.

## Install on a new PC

1. Go to this repo's **Releases** page and download `SimpleSheets-windows.zip`.
2. Unzip it, right-click `install.ps1` and choose **Run with PowerShell**.
   (Or run: `powershell -ExecutionPolicy Bypass -File install.ps1`)

That adds Start Menu and desktop shortcuts, and puts "Simple Sheets" under right-click > **Open with** for
spreadsheet files. No admin rights or Python needed.

**Portable use:** skip the installer and run `SimpleSheets.exe` from anywhere, even a USB stick.

**Uninstall:** `powershell -ExecutionPolicy Bypass -File install.ps1 -Uninstall`

## Features

- Opens .xlsx / .xlsm / .xls / .csv / .tsv (multiple sheets show as tabs at the bottom)
- Edit cells, insert/delete rows and columns (right-click), undo/redo (Ctrl+Z / Ctrl+Y)
- Formula bar, find (Ctrl+F), add/rename sheets
- **Copy all** button: copies the whole sheet so you can paste it into Google Sheets with Ctrl+V
- Saving .xlsx keeps the formulas and formatting of cells you didn't change
- .xls files are saved as .xlsx. CSV files keep their delimiter and encoding.

Limits: it doesn't calculate formulas (it shows the values Excel last saved), and it has no charts or cell styling.

## Build it yourself

Needs Python 3.10+: run `build.bat`, and the exe appears in `dist\`.

## Publish a new release

```
git tag v1.0.0
git push origin v1.0.0
```
GitHub Actions builds the exe and attaches it to a release automatically.
