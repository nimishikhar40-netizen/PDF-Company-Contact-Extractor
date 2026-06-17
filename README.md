# PDF-Company-Contact-Extractor
A set of Python scripts designed to extract company names, phone numbers, and email addresses from PDF documents (specifically directory lists/scans) and export them into Excel spreadsheets.
## Project Structure

- `extract_pdf_to_excel.py`: Parses an inline markdown table containing company contact information and exports it directly to an Excel file (`company_contacts_from_markdown.xlsx`).
- `create_companies_excel.py`: Contains a pre-defined list of company names, phone numbers, and email addresses extracted from documents and writes them to `companies.xlsx`.
- `extract_all_companies.py`: A script using `pdfplumber` to programmatically extract text directly from the PDF file (`SKM_C284e25121822480_compressed.pdf`) and search for company patterns.
- `extract_pdf_with_ocr.py`: A robust OCR-based extraction script utilizing `pytesseract` and `pdf2image` to perform OCR on scanned PDF pages.
- `run_ocr.bat`: A helper batch script to execute the OCR extraction with pre-selected choices.
- `install_poppler.ps1`: A PowerShell script to automate the download and extraction of Poppler for Windows, which is required by `pdf2image`.

## Prerequisites & Installation

### 1. Python Dependencies
Install the required packages in your virtual environment:
```bash
pip install openpyxl pandas pdfplumber pdf2image pytesseract
```

### 2. External Dependencies

#### Poppler (Required for PDF-to-Image conversion in `extract_pdf_with_ocr.py`)
Run the helper PowerShell script to download and install Poppler automatically:
```powershell
powershell -ExecutionPolicy Bypass -File install_poppler.ps1
```
The script downloads Poppler to `poppler` and configures it for the extraction environment.

#### Tesseract OCR (Required for image text recognition in `extract_pdf_with_ocr.py`)
Download and install Tesseract:
- Windows Installer: [Tesseract OCR for Windows](https://github.com/UB-Mannheim/tesseract/wiki)
- Alternatively, via winget:
  ```bash
  winget install UB-Mannheim.TesseractOCR
  ```

## Usage

### Direct Markdown-based Extraction
To export the structured markdown list to Excel:
```bash
python extract_pdf_to_excel.py
```

### PDF Text Search (Standard PDFs)
For PDFs that have extractable text layers:
```bash
python extract_all_companies.py
```

### OCR Scanned PDF Extraction
For scanned PDF documents requiring optical character recognition:
1. Run the Python script directly:
   ```bash
   python extract_pdf_with_ocr.py
   ```
2. Or use the batch file:
   ```cmd
   run_ocr.bat
   ```
