# 📄 OCR PDF Extraction Tool

A Streamlit-based intelligent document processing tool that extracts **text and structured tables** from PDF files — including scanned, image-based, and digitally generated PDFs — and exports clean, structured data to Excel.

---

## ✨ Features

- 🔍 **Multi-engine OCR** — combines Tesseract, Camelot, Tabula, and pdfplumber for maximum extraction accuracy across different PDF types
- 📊 **Structured table extraction** — identifies and exports tables with correct row/column structure directly to `.xlsx`
- 🖼️ **Scanned PDF support** — converts PDF pages to images via Poppler, then runs OCR to handle non-text-layer documents
- 🤖 **AI-assisted parsing** — optional OpenAI integration for post-processing and data cleaning
- 📁 **Batch processing** — handles multi-page PDFs end-to-end in a single run
- 💻 **Clean Streamlit UI** — drag-and-drop PDF upload, live extraction preview, one-click Excel download

---

## 🛠️ Tech Stack

| Library | Purpose |
|---|---|
| `streamlit` | Web UI |
| `pytesseract` | OCR engine for image-based text |
| `pdfplumber` | Text and table extraction from digital PDFs |
| `camelot-py` | Structured table detection |
| `tabula-py` | Java-based table extraction (handles complex layouts) |
| `pdf2image` + Poppler | PDF → image conversion for scanned files |
| `opencv-python` | Image preprocessing for better OCR accuracy |
| `openai` | Optional AI post-processing |
| `pandas` + `openpyxl` | Data structuring and Excel export |

---

## ⚙️ Setup & Installation

### Prerequisites

- **Python 3.10–3.12** — [Download](https://www.python.org/downloads/) *(check "Add Python to PATH" during install)*
- **Java JDK** — [Download from Adoptium](https://adoptium.net/) *(required for Tabula and Camelot)*
- **Poppler** — already included in this repo under `poppler-26.02.0/Library/bin/`

Verify Java is installed:
```bash
java -version
```

### Install Python Dependencies

```bash
pip install streamlit pdf2image Pillow opencv-python numpy pandas openpyxl openai pytesseract camelot-py[cv] pdfplumber sqlalchemy
```

---

## 🚀 Running the App

```bash
streamlit run OCR_app3.py
```

The app opens in your browser at `http://localhost:8501`.

---

## 📂 Project Structure

```
OCR_Check/
│
├── OCR_app3.py               # Main app (latest version)
├── ocrp3v2.py                # Version 2
├── ocrp3v4.py                # Version 4
├── poppler-26.02.0/          # Poppler binaries (bundled)
│   └── Library/bin/
│       ├── pdftoppm.exe
│       ├── pdfinfo.exe
│       └── ...
└── README.md
```

---

## 🧩 How It Works

1. **Upload a PDF** via the Streamlit UI
2. The tool detects whether the PDF has a text layer or is image-based
3. For **digital PDFs** → pdfplumber and Camelot extract text and tables directly
4. For **scanned PDFs** → Poppler converts pages to images → Tesseract runs OCR
5. Tables are parsed and structured using Tabula/Camelot
6. Results are previewed in the UI and exported as a clean `.xlsx` file

---

## ⚠️ Common Issues

| Error | Cause | Fix |
|---|---|---|
| `WinError 32` | PDF still open in another app | Close the PDF before processing |
| `ModuleNotFoundError` | Missing library | Run `pip install <library-name>` |
| `TabError` | Mixed tabs/spaces in code | Use 4 spaces consistently |
| Tabula not working | Java not installed | Install JDK and ensure it's in PATH |

---

## 📌 Notes

- Always run commands from inside the project folder
- Do not open the PDF in an external viewer while the app is processing it
- Poppler executables must remain inside `poppler-26.02.0/Library/bin/`

---

*Built with Python, Streamlit, and a collection of the best open-source PDF parsing libraries available.*
