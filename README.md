# Invoice Data Extraction Tool

This tool automatically extracts information from PDF invoices and populates an Excel spreadsheet with the extracted data.

## Features

- Extracts the following information from invoices:
  - Invoice Number
  - Vendor Name
  - Subsidiary
  - Date
  - Terms
  - Memo
  - Amount
- Handles different invoice formats
- Uses OCR for scanned PDFs
- Automatically updates Excel spreadsheet
- Includes logging for tracking processing status

## Requirements

- Python 3.7+
- Tesseract OCR engine installed on your system

### Installing Tesseract OCR

#### macOS
```bash
brew install tesseract
```

#### Windows
1. Download the installer from [GitHub](https://github.com/UB-Mannheim/tesseract/wiki)
2. Add Tesseract to your system PATH

## Installation

1. Create a virtual environment (recommended):
```bash
python -m venv venv
source venv/bin/activate  # On Windows: venv\Scripts\activate
```

2. Install required packages:
```bash
pip install -r requirements.txt
```

## Usage

1. Place your PDF invoices in a directory
2. Update the `main()` function in `invoice_processor.py` with your Excel file path and invoice directory path
3. Run the script:
```bash
python invoice_processor.py
```

## How It Works

1. The tool scans through all PDF files in the specified directory
2. For each PDF:
   - Extracts text using pdfplumber
   - Falls back to OCR if needed
   - Processes the text to find relevant information
   - Updates the Excel file with the extracted data

## Troubleshooting

- If OCR is not working, ensure Tesseract is properly installed and accessible
- Check the logs for detailed error messages
- Make sure PDFs are readable and not password-protected
- Verify the Excel file is not open in another program when running the script

## Limitations

- OCR accuracy depends on the quality of the scanned documents
- Some invoice formats might require additional pattern matching rules
- The tool might need adjustments for specific vendor formats 