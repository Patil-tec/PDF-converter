# Document Converter

A Django web application for converting documents between different formats.

## Supported Conversions

- PDF ↔ DOCX, TXT
- DOCX ↔ PDF, TXT
- DOC → PDF, TXT
- XLSX → PDF, TXT
- PPTX → PDF, TXT
- TXT ↔ PDF, DOCX
- RTF → PDF, TXT
- ODT → TXT
- CSV → PDF, TXT
- Same format (copy)

## Supported Formats

- **PDF**: A widely used electronic format for documents, often used for sharing and storing information.
- **Word (DOCX/DOC)**: A popular word processing format for creating documents.
- **Excel (XLSX)**: A spreadsheet format used for organizing and analyzing data.
- **PowerPoint (PPTX)**: A presentation format that allows for visual elements alongside text.
- **TXT**: A plain text format that can be easily read and edited.
- **RTF**: A rich text format that supports basic formatting, similar to DOCX but with limitations.
- **ODT**: An open-source format used by LibreOffice and OpenOffice, allowing for rich text formatting.
- **CSV**: A comma-separated values format used for data exchange, often converted to other formats for compatibility.

These formats are essential for digital document management and accessibility.

## Quick Start

Double-click `DocumentConverter.exe` to start the app. It will automatically open in your browser.

## Manual Installation

1. Ensure Python 3.8+ is installed.
2. Clone or download the project.
3. Create a virtual environment: `python -m venv .venv`
4. Activate the virtual environment: `.venv\Scripts\activate` (Windows)
5. Install dependencies: `pip install -r requirements.txt`
6. Run migrations: `python manage.py migrate`
7. Start the server: `python manage.py runserver`

## Usage

1. Open http://127.0.0.1:8000/ in your browser.
2. Upload a document (PDF, DOCX, DOC, XLSX, PPTX, TXT, RTF, ODT, CSV).
3. Select the desired output format.
4. Optionally check "Compress output" to reduce file size (for PDFs).
5. Click Convert to download the converted file.

## Requirements

- Django
- PyPDF2
- python-docx
- pdf2docx
- docx2pdf
- reportlab
- openpyxl
- pywin32
- mammoth

Note: DOC, XLSX, PPTX, and RTF conversions require Microsoft Office installed on your system. DOCX to PDF may require LibreOffice. ODT to PDF is not implemented.