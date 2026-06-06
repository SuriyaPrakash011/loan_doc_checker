# VeriLoan AI — ML-Powered Loan Document Verification

An interactive, machine-learning-powered Streamlit web application that verifies borrower information across multiple loan documents (PDF, Image, and TXT files) and generates a styled Excel report highlighting discrepancies in red.

## Features & Workflow

1. **Step 1: Upload Documents**: Drag & drop PDF files, scanned image files (PNG, JPG, JPEG), or text files for the four core loan documents (Loan Application, Driver's License, W-2 Form, and Bank Statement).
2. **Step 2: Text Extraction (OCR)**:
   - Digitally generated PDFs are parsed using `pdfplumber`.
   - Scanned PDF pages and images (like Driver's Licenses or W-2 pictures) are processed using `easyocr` (or Gemini Multimodal API if configured).
3. **Step 3: ML Comparison & Entity Check**:
   - Compares Name, Social Security Number, Address, Employer, and Monthly Income across all four documents.
   - Evaluates similarity using **Local NLP Fuzzy Matching** (`difflib.SequenceMatcher`) or using the **Google Gemini API** (by providing your Gemini API key in the sidebar).
4. **Step 4: Color-Coded Excel Generation**:
   - Click to compile the verification audit into an Excel spreadsheet.
   - Cells and rows with mismatching details are automatically styled with a **light red background** and **dark red text** using `openpyxl`.
5. **Step 5: Direct Download**: Download the styled `.xlsx` file immediately using the interface button.

---

## Local Installation Guide

To run this application on your computer, follow these simple steps:

### Prerequisites: Install Python
If you do not have Python installed:
1. Download Python 3.9 or newer from [Python's Official Site](https://www.python.org/downloads/).
2. Run the installer.
3. **CRITICAL**: Make sure to check the box that says **"Add Python to PATH"** before clicking install.

### Installation Steps

1. Open **Command Prompt** (CMD) or **PowerShell** on your computer.
2. Navigate to this project directory:
   ```cmd
   cd "C:\Users\ADMIN\.gemini\antigravity\scratch\loan-document-checker-python"
   ```
3. Install all required libraries using pip:
   ```cmd
   pip install -r requirements.txt
   ```
   *Note: On some systems, the command might be `pip3 install -r requirements.txt`.*

---

## Running the Application

1. In the same terminal window, run the Streamlit command:
   ```cmd
   streamlit run app.py
   ```
2. Your default web browser will automatically open a new tab loading the app at:
   `http://localhost:8501`

---

## Using an AI Model (Optional)

- The application works completely **offline** using a local fuzzy-matching NLP model to verify details.
- To use an advanced AI model (Google Gemini) to read scanned text structures, enter a **Gemini API Key** in the app's sidebar.
- You can obtain a free Gemini API key from [Google AI Studio](https://aistudio.google.com/).
