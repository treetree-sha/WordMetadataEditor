# Office Metadata Editor

<p align="center">
  <a href="README.md"><img src="https://img.shields.io/badge/Language-简体中文-grey?style=for-the-badge&logo=china" alt="简体中文"></a>
  <a href="README_EN.md"><img src="https://img.shields.io/badge/Language-English-blue?style=for-the-badge&logo=github" alt="English"></a>
</p>

<p align="center">
  <img src="assets/app_icon.png" width="128" height="128" alt="Office Metadata Editor Icon">
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Release-v1.3.0-blue?style=flat-square&logo=github" alt="Release">
  <img src="https://img.shields.io/badge/License-MIT-green?style=flat-square" alt="License">
  <img src="https://img.shields.io/badge/Platform-Windows%20x64-0078D4?style=flat-square&logo=windows11" alt="Platform">
  <img src="https://img.shields.io/badge/Style-Win11%20Fluent%20Design-0078D4?style=flat-square&logo=windows11" alt="Style">
  <img src="https://img.shields.io/badge/Python-3.9%2B-blue?style=flat-square&logo=python" alt="Python">
  <img src="https://img.shields.io/badge/GUI-PySide6%20%2B%20FluentWidgets-purple?style=flat-square" alt="GUI">
</p>

A desktop editor for Microsoft Word, Excel, and PowerPoint file metadata and Windows NTFS timestamps, built with **PySide6** and **Windows 11 Fluent Design** (covering modern OOXML, binary `.xlsb`, and legacy Office 97–2003 OLE formats).

---

## 📥 Download Release (No Python Required)

No Python or Microsoft Office installation required. Download the portable Windows x64 standalone release:

👉 **[View the v1.3.0 release](https://github.com/treetree-sha/WordMetadataEditor/releases/tag/v1.3.0)**

- [Download standalone EXE (`OfficeMetadataEditor_v1.3.0_x64.exe`)](https://github.com/treetree-sha/WordMetadataEditor/releases/download/v1.3.0/OfficeMetadataEditor_v1.3.0_x64.exe)
- [Download ZIP with instructions and MIT license](https://github.com/treetree-sha/WordMetadataEditor/releases/download/v1.3.0/OfficeMetadataEditor_v1.3.0_x64.zip)
- [Download SHA-256 checksums](https://github.com/treetree-sha/WordMetadataEditor/releases/download/v1.3.0/OfficeMetadataEditor_v1.3.0_x64.SHA256.txt)

---

## 📁 Supported File Formats

Supports **10** Office file formats across three Microsoft Office applications:

| File Type | Supported Formats |
| --- | --- |
| Word Documents | `.docx`, `.docm`, common unencrypted `.doc` (Word 97–2003) |
| Excel Workbooks | `.xlsx`, `.xlsm`, `.xlsb`, unencrypted BIFF8 `.xls` (Excel 97–2003) |
| PowerPoint Presentations | `.pptx`, `.pptm`, common unencrypted `.ppt` (PowerPoint 97–2003) |

---

## 🌟 Key Features

1. **📄 Single File Fine Editing**
   - **Browse & Drag-and-Drop**: Browse or drop any supported Word, Excel, or PowerPoint file directly onto the window to inspect its metadata.
   - **Editable Metadata Fields**:
     - **Author (`Creator`)** & **Last Modified By**
     - **Company / Organization** & **Document Title**
     - **Comments / Description**
     - **Created Time** & **Modified Time**: Displayed in local time (`YYYY-MM-DD HH:MM:SS`) and converted to UTC when written; preserves original sub-second precision if the displayed value is unchanged, with a "Set Now" shortcut.
     - **Total Editing Time** (in minutes) & **Revision Number**
   - **1-Click Anonymize**: Clears author, modifier, company, and comments; resets total editing time to `0` and revision to `1`.
   - **Reset to Original**: Reloads unmodified properties directly from disk.

2. **📂 Mixed-Format Batch Processing & Anonymization**
   - **Mixed Imports & Recursive Folder Scan**: Combine Word, Excel, and PowerPoint files in one queue or scan directories recursively, deduplicating paths and skipping Office `~$` temporary lock files automatically.
   - **Responsive Background Worker & Retained Status**: Powered by `QThread` so the GUI stays responsive; locks import, clear, and rule controls during execution, updates a live progress bar, and retains per-file `Success` / `Failed` statuses with error tooltips after completion.
   - **Flexible Batch Rules**: Apply unified author, modifier, or comments; set fixed OR randomized-range total editing time; set fixed OR randomized-range creation timestamps; or bulk anonymize all queued files.

3. **🛡️ Lossless Dual-Engine & Atomic Save Protection**
   - **OOXML & XLSB Package Engine (`metadata_engine.py`)**: Updates only `docProps/core.xml` and `docProps/app.xml` (automatically creating and registering missing property parts in `[Content_Types].xml` and `_rels/.rels`, and supporting both `Default` and `Override` main-part declarations for `.xlsb`), copying document bodies, worksheets, formulas, charts, slides, media, and `vbaProject.bin` macro streams byte-for-byte.
   - **Windows Native OLE Engine (`ole_metadata.py`)**: Reads and writes `SummaryInformation` and `DocumentSummaryInformation` on `.doc`, `.xls`, and `.ppt` files via Windows `ole32` COM interfaces (`IPropertySetStorage` / `IPropertyStorage`) using Python's standard-library `ctypes` only (zero Office or `pywin32` runtime dependency), preserving unknown properties, custom property sets, and non-property/VBA streams.
   - **Validation & Atomic Replacement**: Validates containers and rejects password-encrypted files, mismatched extensions, and unsupported legacy formats before modifying anything; writes through a same-directory temporary copy, performs property readback verification for legacy files, and commits via atomic `os.replace` with brief lock retries.

4. **⏰ Windows NTFS Timestamp Synchronization**
   - When enabled, saving metadata also synchronizes Windows NTFS file system **Created (`ctime`)** and **Modified (`mtime`)** timestamps using 64-bit-safe Win32 `CreateFileW` / `SetFileTime` APIs.

5. **🎨 Windows 11 Fluent Design Interface**
   - Switch seamlessly between **Dark Mode** and **Light Mode**.
   - Live bilingual UI switching between **Simplified Chinese** and **English** (`ui/i18n.py`).
   - Built-in Settings & About view for theme, language, and project links.

---

## ⚠️ Scope & Known Notes

- This tool edits file-level metadata properties only; it does not edit document bodies, worksheet cells, slides, tracked changes, in-document annotation threads, custom property sets, or cloud version history.
- Password-encrypted files and unsupported pre-97–2003 binary formats are rejected safely without altering the original file.
- Office applications differ in how they display and retain statistics: for instance, Excel does not expose Total Editing Time in its UI, and Microsoft's [Excel `BuiltInDocumentProperties` documentation](https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.builtindocumentproperties) notes that not every built-in property has a defined value. Legacy Word may display internal `WordDocument` editing statistics for `.doc` files rather than the summary property; the UI explicitly notes this limitation.

---

## 📂 Project Structure

```text
WordMetadataEditor/
├── main.py                      # Application entry point (FluentWindow navigation shell)
├── metadata_engine.py           # Unified metadata engine (OOXML/XLSB/OLE dispatch & Win32 time sync)
├── ole_metadata.py              # Windows native OLE structured storage reader/writer & validation
├── metadata_errors.py           # Metadata and encryption exception types
├── create_test_docx.py          # Helper script to generate sample .docx test files
├── assets/                      # Application icons (app_icon.png, app_icon.ico)
├── ui/                          # GUI modules
│   ├── __init__.py
│   ├── i18n.py                  # Simplified Chinese / English translation manager
│   ├── file_filters.py          # Shared Office file dialog filters
│   ├── single_file_interface.py # Single-file metadata editor page
│   ├── batch_interface.py       # Mixed-format batch processing & anonymization page
│   └── settings_interface.py    # Settings & About page
├── tests/                       # Automated regression test suite
│   ├── README.md                # Test guide and optional native Office verification instructions
│   ├── test_office_metadata.py  # OOXML & XLSB round-trip, preservation, and atomicity tests
│   ├── test_legacy_metadata.py  # Legacy OLE format, encryption rejection, and integrity tests
│   └── test_office_ui.py        # Qt form, drag-drop, i18n, and background worker tests
├── tools/
│   └── native_office_check.py   # Optional developer tool to verify copies in installed Office apps
├── README.md                    # Simplified Chinese documentation
├── README_EN.md                 # English documentation
├── RELEASE_NOTES_v1.2.0.md      # Release notes for v1.2.0
├── RELEASE_NOTES_v1.3.0.md      # Release notes for v1.3.0
└── LICENSE                      # MIT License
```

---

## 🚀 Getting Started, Testing & Building

### 1. Run from Source

Requires Python 3.9+ (Windows enables full NTFS timestamp sync and legacy OLE support):

```bash
pip install PySide6 PySide6-Fluent-Widgets
python main.py
```

### 2. Run Automated Tests

Install test dependencies and run `pytest`:

```powershell
pip install pytest python-docx openpyxl python-pptx pywin32
python -m pytest tests -q
```

- Tests cover all 10 formats, non-metadata part and VBA stream preservation, creation of missing property parts, atomic failure protection, encrypted file rejection, Windows timestamp sync, Qt UI workflows, and multithreaded mixed-format batches.
- The production legacy OLE backend uses only standard-library `ctypes`; `pywin32` is solely a test dependency used to construct and inspect independent compound-file fixtures. Macro preservation tests use synthetic binary payloads without executing VBA.
- See [test instructions](tests/README.md) for optional read-only verification using a local Microsoft Office installation.

### 3. Build Standalone Windows EXE

Package into a single Windows x64 executable with PyInstaller:

```bash
pyinstaller --noconsole --onefile --icon="assets/app_icon.ico" --add-data "assets;assets" --name "OfficeMetadataEditor_v1.3.0_x64" --exclude-module PyQt5 --clean main.py
```

---

## 📋 Changelog

- **v1.3.0**: Added `.xlsb` and common unencrypted legacy `.doc` / `.xls` / `.ppt` (97–2003) support using a native Windows `ctypes` OLE backend that preserves unknown/custom properties and non-property streams, expanding coverage to 10 formats with explicit encryption rejection and `.doc` statistics hints. See [v1.3.0 Release Notes](RELEASE_NOTES_v1.3.0.md).
- **v1.2.0**: Added Excel (`.xlsx` / `.xlsm`) and PowerPoint (`.pptx` / `.pptm`) support and rebranded to Office Metadata Editor; added mixed-format batch processing, missing property-part creation, atomic saves with retry, and fixes for batch creation times, local/UTC conversions, and 64-bit Windows timestamp sync. See [v1.2.0 Release Notes](RELEASE_NOTES_v1.2.0.md).
- **v1.1.0**: Added `dc:description` comments/description editing and anonymization in single and batch modes, randomized total editing time and creation date ranges in batch processing, a 3D Win11 Fluent Design app icon, and PyInstaller bundle size optimization.

---

## 📄 License

This project is licensed under the **[MIT License](LICENSE)**.

Developed with ❤️ by **[treetree-sha](https://github.com/treetree-sha)**.
