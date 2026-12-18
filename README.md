# PDF/A-2b / 3b Converter + veraPDF Validator

## A small, free, offline and safe Windows desktop app that converts normal PDFs (and Word `.doc`/`.docx`) to compliant **PDF/A-2b** or **PDF/A-3b**, then verifies the result with **veraPDF**.
### ⬇️ [Download PDFAConverter-windows-x64.zip](https://github.com/saywhy11/pdfa-converter/releases/latest/download/PDFAConverter-windows-x64.zip)
### 📦 [View all Releases](https://github.com/saywhy11/pdfa-converter/releases/latest)

> **Important:** Download from the **Releases link above**, not the green `<> Code → Download ZIP` button. The Code ZIP contains only source code and does not include `PDFAConverter.exe` or the bundled tools.
## You are welcome to verify the privacy safety of this app from its sauce code on GitHub.

## Features
- Convert single or multiple PDF/Word files at once
- Select PDF/A-2b, PDF/A-3b, or both together
- Automatic veraPDF compliance check with clear PASS/FAIL log
- Self-contained release build (bundled Node.js, Temurin JRE 21, and veraPDF)

## Download & Run
1. Download `PDFAConverter-windows-x64.zip` from **Releases**.
2. Extract the entire zip to a folder.
3. Double-click `PDFAConverter.exe`.

> Do not run the `.exe` directly inside the ZIP preview; `_internal\` must be extracted too.

## Notes
- **Word conversion** (`.doc`/`.docx`) requires desktop Microsoft Word installed on the PC. If Word is unavailable, export the document to PDF first.
- **Windows SmartScreen** may warn because the exe is unsigned. Click *More info* → *Run anyway*.
- Output files are written beside the source file by default, or to a folder you choose.

## Third-party components (bundled in release)
- **Node.js** (MIT)
- **Eclipse Temurin JRE 21** (GPLv2 with Classpath Exception)
- **veraPDF** (GPLv3 / MPL)
- **fynepdf-pdfa**
