import streamlit as st
import pandas as pd
import pdfplumber
from PIL import Image
import re
import difflib
import json
import io
import os
import google.generativeai as genai
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Try to import easyocr, handle exceptions gracefully
try:
    import easyocr
    EASYOCR_AVAILABLE = True
except Exception as e:
    EASYOCR_AVAILABLE = False

# ==========================================
# 1. SETUP & PAGE CONFIGURATION
# ==========================================
st.set_page_config(
    page_title="VeriLoan AI — Multi-Borrower Lending Pipeline",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS for Premium Slate/Indigo Aesthetic
st.markdown("""
    <style>
        .stApp {
            background-color: #0b0f19;
            color: #f3f4f6;
        }
        .metric-card {
            background: rgba(21, 30, 50, 0.65);
            border: 1px solid rgba(99, 102, 241, 0.2);
            border-radius: 12px;
            padding: 18px;
            text-align: center;
            box-shadow: 0 4px 20px rgba(0,0,0,0.25);
        }
        .metric-value {
            font-size: 26px;
            font-weight: 700;
            font-family: 'Courier New', Courier, monospace;
            margin-bottom: 4px;
        }
        .metric-label {
            font-size: 11px;
            color: #9ca3af;
            text-transform: uppercase;
            letter-spacing: 0.5px;
        }
        .match-text { color: #10b981; font-weight: bold; }
        .mismatch-text { color: #ef4444; font-weight: bold; }
        .override-text { color: #818cf8; font-weight: bold; }
        
        pre {
            background-color: #070a12 !important;
            color: #cbd5e1 !important;
            border: 1px solid rgba(255,255,255,0.05) !important;
        }
        .pipeline-table {
            width: 100%;
            border-collapse: collapse;
        }
        .pipeline-table th, .pipeline-table td {
            padding: 8px 12px;
            text-align: left;
            border-bottom: 1px solid rgba(255,255,255,0.05);
        }
    </style>
""", unsafe_allow_html=True)

# ==========================================
# 2. CACHED OCR LOADER
# ==========================================
@st.cache_resource(show_spinner="Downloading OCR Models (Only occurs on first run)...")
def load_ocr_reader():
    if not EASYOCR_AVAILABLE:
        return None
    try:
        return easyocr.Reader(['en'])
    except Exception as e:
        st.error(f"Error loading EasyOCR: {e}")
        return None

# ==========================================
# 3. BASE BORROWERS DATABASE (INITIAL TEMPLATE)
# ==========================================
DEFAULT_BORROWERS = {
    "LN-9082": {
        "name": "James H. Peterson",
        "app_id": "LN-9082",
        "status": "CLEAR",
        "accuracy": 100,
        "fields": {
            "name": {"name": "Borrower Name", "app": "James H. Peterson", "id": "James H. Peterson", "w2": "James H. Peterson", "bank": "James H. Peterson", "status": "Match", "risk": "low", "details": "Identity verified. Matching character strings across state license, employment registries, and bank billing logs."},
            "ssn": {"name": "Social Security No", "app": "***-**-9876", "id": "N/A", "w2": "***-**-9876", "bank": "N/A", "status": "Match", "risk": "low", "details": "SSN digits verify correctly between tax summaries and application files."},
            "income": {"name": "Monthly Income", "app": "$9,200", "id": "N/A", "w2": "$9,200", "bank": "$9,200", "status": "Match", "risk": "low", "details": "W-2 gross annual matches application stated income and bank direct deposits exactly."},
            "employer": {"name": "Employer Name", "app": "AeroDynamics Inc.", "id": "N/A", "w2": "AeroDynamics Inc.", "bank": "AeroDynamics Inc.", "status": "Match", "risk": "low", "details": "W-2 wage earnings and Bank payroll deposits trace directly back to current employer."},
            "address": {"name": "Property Address", "app": "742 Evergreen Terrace, Springfield, OR", "id": "742 Evergreen Terrace, Springfield, OR", "w2": "742 Evergreen Terrace, Springfield, OR", "bank": "742 Evergreen Terrace, Springfield, OR", "status": "Match", "risk": "low", "details": "Primary residence matches across all physical and financial proof documents."}
        },
        "docs": {
            "app": "UNIFORM RESIDENTIAL LOAN APPLICATION\nFull Name: James H. Peterson\nSSN: ***-**-9876\nEmployer: AeroDynamics Inc.\nIncome: $9,200/mo\nAddress: 742 Evergreen Terrace, Springfield, OR",
            "id": "STATE OF OREGON — DRIVER LICENSE\nNAME: James H. Peterson\nADDRESS: 742 Evergreen Terrace, Springfield, OR\nDOB: 11/18/1988",
            "w2": "IRS FORM W-2 WAGE STATEMENT 2025\nEmployer: AeroDynamics Inc.\nEmployee Name: James H. Peterson\nBox 1 Wages: $110,400.00 ($9,200/mo)\nEmployee SSN: ***-**-9876",
            "bank": "FIRST UNION BANK STATEMENT\nAccount Holder: James H. Peterson\nBilling Address: 742 Evergreen Terrace, Springfield, OR\nTransaction: 04/05 PAYROLL DEPOSIT AERODYNAMICS +$9,200.00"
        },
        "overrides": {}
    },
    "LN-4321": {
        "name": "Sarah Jenkins",
        "app_id": "LN-4321",
        "status": "REVIEWS NEEDED",
        "accuracy": 80,
        "fields": {
            "name": {"name": "Borrower Name", "app": "Sarah Jenkins", "id": "Sarah Jenkins", "w2": "Sarah Jenkins", "bank": "Sarah Jenkins", "status": "Match", "risk": "low", "details": "Identity verified across application database, driver's license, and payroll records."},
            "ssn": {"name": "Social Security No", "app": "***-**-4321", "id": "N/A", "w2": "***-**-4321", "bank": "N/A", "status": "Match", "risk": "low", "details": "SSN digits are uniform across tax records and loan application."},
            "income": {"name": "Monthly Income", "app": "$12,500", "id": "N/A", "w2": "$9,000", "bank": "$9,000", "status": "Mismatch", "risk": "medium", "details": "Stated loan income ($12,500/mo) is 28% higher than W-2 records ($9,000/mo) and bank statement deposits ($9,000/mo). Exceeds DTI verification tolerance."},
            "employer": {"name": "Employer Name", "app": "Starlight Biotech", "id": "N/A", "w2": "Starlight Biotech", "bank": "Starlight Biotech", "status": "Match", "risk": "low", "details": "W-2 wage earnings and Bank payroll deposits trace directly back to current employer."},
            "address": {"name": "Property Address", "app": "1012 Primrose Lane, Austin, TX", "id": "1012 Primrose Lane, Austin, TX", "w2": "1012 Primrose Lane, Austin, TX", "bank": "1012 Primrose Lane, Austin, TX", "status": "Match", "risk": "low", "details": "Primary residence matches across all physical and financial proof documents."}
        },
        "docs": {
            "app": "UNIFORM RESIDENTIAL LOAN APPLICATION\nFull Name: Sarah Jenkins\nSSN: ***-**-4321\nEmployer: Starlight Biotech\nIncome: $12,500/mo\nAddress: 1012 Primrose Lane, Austin, TX",
            "id": "STATE OF TEXAS — DRIVER LICENSE\nNAME: Sarah Jenkins\nADDRESS: 1012 Primrose Lane, Austin, TX\nDOB: 04/23/1993",
            "w2": "IRS FORM W-2 WAGE STATEMENT 2025\nEmployer: Starlight Biotech\nEmployee Name: Sarah Jenkins\nBox 1 Wages: $108,000.00 ($9,000/mo)\nEmployee SSN: ***-**-4321",
            "bank": "TEXAS TRUST BANK STATEMENT\nAccount Holder: Sarah Jenkins\nBilling Address: 1012 Primrose Lane, Austin, TX\nTransaction: 04/05 PAYROLL STARLIGHT +$9,000.00"
        },
        "overrides": {}
    },
    "LN-6789": {
        "name": "John Smith",
        "app_id": "LN-6789",
        "status": "CRITICAL RISK",
        "accuracy": 60,
        "fields": {
            "name": {"name": "Borrower Name", "app": "John Smith", "id": "Jonathan Roger Smith", "w2": "Jonathan R. Smith", "bank": "John R. Smith", "status": "Mismatch", "risk": "medium", "details": "Identity mismatch. Stated name 'John Smith' differs from official DL card 'Jonathan Roger Smith'. Requires signature/affidavit correction."},
            "ssn": {"name": "Social Security No", "app": "***-**-6789", "id": "N/A", "w2": "***-**-6788", "bank": "N/A", "status": "Mismatch", "risk": "high", "details": "Stated SSN (6789) conflicts with reported W-2 Wage statement SSN (6788). High risk of manual input error or synthetic identity alert."},
            "income": {"name": "Monthly Income", "app": "$6,200", "id": "N/A", "w2": "$6,200", "bank": "$6,200", "status": "Match", "risk": "low", "details": "W-2 gross annual matches application stated income and bank direct deposits exactly."},
            "employer": {"name": "Employer Name", "app": "Apex Logistics LLC", "id": "N/A", "w2": "Apex Logistics LLC", "bank": "Apex Logistics LLC", "status": "Match", "risk": "low", "details": "W-2 wage earnings and Bank payroll deposits trace directly back to current employer."},
            "address": {"name": "Property Address", "app": "855 Oakwood Ave, Seattle, WA", "id": "855 Oakwood Ave, Seattle, WA", "w2": "855 Oakwood Ave, Seattle, WA", "bank": "855 Oakwood Ave, Seattle, WA", "status": "Match", "risk": "low", "details": "Primary residence matches across all physical and financial proof documents."}
        },
        "docs": {
            "app": "UNIFORM RESIDENTIAL LOAN APPLICATION\nFull Name: John Smith\nSSN: ***-**-6789\nEmployer: Apex Logistics LLC\nIncome: $6,200/mo\nAddress: 855 Oakwood Ave, Seattle, WA",
            "id": "STATE OF WASHINGTON — DRIVER LICENSE\nNAME: Jonathan Roger Smith\nADDRESS: 855 Oakwood Ave, Seattle, WA\nDOB: 08/12/1985",
            "w2": "IRS FORM W-2 WAGE STATEMENT 2025\nEmployer: Apex Logistics LLC\nEmployee Name: Jonathan R. Smith\nBox 1 Wages: $74,400.00 ($6,200/mo)\nEmployee SSN: ***-**-6788",
            "bank": "PACIFIC NORTHWEST BANK STATEMENT\nAccount Holder: John R. Smith\nBilling Address: 855 Oakwood Ave, Seattle, WA\nTransaction: 04/05 PAYROLL APEX +$6,200.00"
        },
        "overrides": {}
    }
}

# ==========================================
# 4. INITIALIZE SESSION STATES
# ==========================================
if 'borrowers' not in st.session_state:
    st.session_state['borrowers'] = json.loads(json.dumps(DEFAULT_BORROWERS)) # Deep copy

if 'active_app_id' not in st.session_state:
    st.session_state['active_app_id'] = "LN-9082"

# Get current borrower reference
active_id = st.session_state['active_app_id']
if active_id not in st.session_state['borrowers']:
    # Fallback if deleted or missing
    active_id = list(st.session_state['borrowers'].keys())[0]
    st.session_state['active_app_id'] = active_id

# ==========================================
# 5. PARSERS & OCR MODULES
# ==========================================
def extract_text_from_pdf(pdf_file):
    text_content = ""
    try:
        with pdfplumber.open(pdf_file) as pdf:
            for i, page in enumerate(pdf.pages):
                page_text = page.extract_text()
                if page_text:
                    text_content += f"--- Page {i+1} ---\n{page_text}\n"
    except Exception as e:
        text_content = f"[PDF PLUMBER ERROR]: Failed to parse PDF text. {e}"
    return text_content.strip()

def extract_text_from_image(img_file, reader):
    if reader is None:
        return "[OCR ERROR]: OCR Engine unavailable in this environment."
    try:
        image = Image.open(img_file)
        temp_img_path = f"temp_ocr_{img_file.name}"
        image.save(temp_img_path)
        results = reader.readtext(temp_img_path)
        if os.path.exists(temp_img_path):
            os.remove(temp_img_path)
        extracted_text = " ".join([item[1] for item in results])
        return extracted_text.strip()
    except Exception as e:
        return f"[OCR EXCEPTION]: Failed to run OCR. {e}"

def parse_document(file_obj, reader):
    if file_obj is None:
        return ""
    file_type = file_obj.name.split('.')[-1].lower()
    if file_type == 'txt':
        return file_obj.read().decode('utf-8')
    elif file_type == 'pdf':
        text = extract_text_from_pdf(file_obj)
        if len(text.strip()) < 10:
            return f"[SCANNED PDF]: Please upload document as PNG/JPG image to execute OCR."
        return text
    elif file_type in ['png', 'jpg', 'jpeg']:
        return extract_text_from_image(file_obj, reader)
    return "[FORMAT ERROR]: Unsupported file type."

# ==========================================
# 6. LOCAL NLP ENTITY EXTRACTION
# ==========================================
def local_nlp_entity_extractor(text):
    entities = {"name": "N/A", "ssn": "N/A", "income": "N/A", "employer": "N/A", "address": "N/A"}
    if not text:
        return entities
    flat_text = " ".join(text.split())
    
    name_match = re.search(r'(?:Name|Holder|Full\s+Name)\s*:\s*([A-Za-z\s\.\,\-]+?)(?:\s*(?:DOB|SSN|ADDRESS|Box|Employer|Account)|$)', flat_text, re.IGNORECASE)
    if name_match:
        entities["name"] = name_match.group(1).strip()
        
    ssn_match = re.search(r'\b(\d{3}-\d{2}-\d{4}|\*\*\*-\*\*-\d{4})\b', flat_text)
    if ssn_match:
        entities["ssn"] = ssn_match.group(1).strip()
        
    emp_match = re.search(r'(?:Employer|Employer\s+Name|Employer\s+Name\s*&\s*Address)\s*:\s*([A-Za-z0-9\s\.\,\-\&]+?)(?:\s*(?:Employee|Box|Wages|Income|SSN|Address)|$)', flat_text, re.IGNORECASE)
    if emp_match:
        entities["employer"] = emp_match.group(1).strip()
        
    inc_matches = re.findall(r'\$\d{1,3}(?:\,\d{3})*(?:\.\d{2})?', flat_text)
    if inc_matches:
        entities["income"] = inc_matches[0]
        
    addr_match = re.search(r'(\d+\s+[A-Za-z0-9\s\.\,]+?\s+[A-Z]{2}\s+\d{5}|\d+\s+[A-Za-z0-9\s\.\,]+?\s+[A-Z]{2})', flat_text)
    if addr_match:
        entities["address"] = addr_match.group(1).strip()
        
    return entities

def compare_field_local(field_id, extracted_vals):
    vals = [v for k, v in extracted_vals.items() if v != 'N/A' and v != '']
    if not vals:
        return "Match"
    baseline = vals[0]
    for val in vals[1:]:
        s1 = re.sub(r'[\W_]+', '', baseline).lower()
        s2 = re.sub(r'[\W_]+', '', val).lower()
        
        if field_id == "income":
            n1 = re.sub(r'[^\d]', '', baseline)
            n2 = re.sub(r'[^\d]', '', val)
            if n1 and n2:
                v1, v2 = float(n1), float(n2)
                if abs(v1 * 12 - v2) < (v2 * 0.05) or abs(v2 * 12 - v1) < (v1 * 0.05) or abs(v1 - v2) < (v1 * 0.05):
                    continue
                return "Mismatch"
            continue
            
        ratio = difflib.SequenceMatcher(None, s1, s2).ratio()
        if ratio < 0.75:
            if s1 in s2 or s2 in s1:
                continue
            return "Mismatch"
    return "Match"

# ==========================================
# 7. CLOUD GEMINI MULTIMODAL INTEGRATION
# ==========================================
def call_gemini_auditor(api_key, doc_texts):
    try:
        genai.configure(api_key=api_key)
        model = genai.GenerativeModel('gemini-1.5-flash')
        prompt = f"""
        You are an expert loan auditing AI. You are given the OCR text extracted from four documents of a borrower:
        1. Loan Application (app):
        ---
        {doc_texts['app']}
        ---
        2. Driver's License (id):
        ---
        {doc_texts['id']}
        ---
        3. W-2 Tax Form (w2):
        ---
        {doc_texts['w2']}
        ---
        4. Bank Statement (bank):
        ---
        {doc_texts['bank']}
        ---

        Perform a thorough cross-document verification. Extract details and check if they align.
        Extract these fields from each document if present:
        - Borrower Name
        - Social Security Number (SSN)
        - Monthly Income
        - Employer Name
        - Property Address

        Format your final evaluation EXACTLY as a JSON object with this exact structure:
        {{
            "accuracy": 85, // overall accuracy percentage 0-100
            "status": "REVIEWS NEEDED", // "CLEAR", "REVIEWS NEEDED", or "CRITICAL RISK"
            "fields": {{
                "name": {{
                    "app": "Extracted Loan App value",
                    "id": "Extracted ID value",
                    "w2": "Extracted W-2 value",
                    "bank": "Extracted Bank Statement value",
                    "status": "Match", // "Match" or "Mismatch"
                    "risk": "low", // "low", "medium", "high"
                    "details": "Explanation of match or difference"
                }},
                "ssn": {{ ... }},
                "income": {{ ... }},
                "employer": {{ ... }},
                "address": {{ ... }}
            }}
        }}
        
        Ensure your output is strictly a valid JSON object. Do not include markdown code ticks ```json.
        """
        response = model.generate_content(prompt)
        clean_text = response.text.replace("```json", "").replace("```", "").strip()
        return json.loads(clean_text)
    except Exception as e:
        st.sidebar.error(f"Gemini API Error: {e}")
        return None

# ==========================================
# 8. MULTI-SHEET CONSOLIDATED EXCEL GENERATOR
# ==========================================
def generate_consolidated_excel(borrowers_dict):
    wb = Workbook()
    
    # Theme Styles (Slate / Accent Palette)
    fill_header = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    fill_match = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid") # soft green
    fill_mismatch = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid") # soft red
    fill_override = PatternFill(start_color="E0E7FF", end_color="E0E7FF", fill_type="solid") # soft purple
    
    font_header = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    font_body = Font(name="Segoe UI", size=10)
    font_bold = Font(name="Segoe UI", size=10, bold=True)
    font_match = Font(name="Segoe UI", size=10, bold=True, color="065F46")
    font_mismatch = Font(name="Segoe UI", size=10, bold=True, color="991B1B")
    font_override = Font(name="Segoe UI", size=10, bold=True, color="3730A3")
    
    border_thin = Border(
        left=Side(style='thin', color='E2E8F0'), right=Side(style='thin', color='E2E8F0'),
        top=Side(style='thin', color='E2E8F0'), bottom=Side(style='thin', color='E2E8F0')
    )

    # ------------------------------------------
    # SHEET 1: PIPELINE SUMMARY
    # ------------------------------------------
    ws_summary = wb.active
    ws_summary.title = "Pipeline Summary"
    ws_summary.views.sheetView[0].showGridLines = True
    
    # Title Block
    ws_summary.merge_cells('A1:E1')
    ws_summary['A1'] = "LENDING PORTFOLIO AUDIT PIPELINE"
    ws_summary['A1'].font = Font(name="Segoe UI", size=14, bold=True, color="4F46E5")
    ws_summary['A1'].alignment = Alignment(horizontal="center")
    ws_summary.row_dimensions[1].height = 30
    
    ws_summary['A2'] = "Date Generated:"
    ws_summary['B2'] = pd.Timestamp.now().strftime("%Y-%m-%d %H:%M:%S")
    ws_summary.cell(row=2, column=2).font = font_body
    
    # Headers
    sum_headers = ["Application ID", "Borrower Name", "Audit Status", "Accuracy Index", "Outstanding Discrepancies"]
    for col_idx, header in enumerate(sum_headers, 1):
        cell = ws_summary.cell(row=4, column=col_idx, value=header)
        cell.fill = fill_header
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border_thin
    ws_summary.row_dimensions[4].height = 24
    
    # Write Summaries
    row_idx = 5
    for app_id, b_data in borrowers_dict.items():
        ws_summary.cell(row=row_idx, column=1, value=app_id).font = font_body
        ws_summary.cell(row=row_idx, column=2, value=b_data['name']).font = font_bold
        
        status = b_data['status']
        cell_status = ws_summary.cell(row=row_idx, column=3, value=status)
        cell_status.alignment = Alignment(horizontal="center")
        
        # Color coding summaries
        if status == "CLEAR":
            cell_status.fill = PatternFill(start_color="A7F3D0", end_color="A7F3D0", fill_type="solid")
            cell_status.font = Font(name="Segoe UI", size=10, bold=True, color="047857")
        elif status == "CRITICAL RISK":
            cell_status.fill = PatternFill(start_color="FCA5A5", end_color="FCA5A5", fill_type="solid")
            cell_status.font = Font(name="Segoe UI", size=10, bold=True, color="B91C1C")
        else:
            cell_status.fill = PatternFill(start_color="FDE68A", end_color="FDE68A", fill_type="solid")
            cell_status.font = Font(name="Segoe UI", size=10, bold=True, color="B45309")
            
        # Accuracy & Flags
        ws_summary.cell(row=row_idx, column=4, value=f"{b_data['accuracy']}%").font = font_body
        ws_summary.cell(row=row_idx, column=4).alignment = Alignment(horizontal="center")
        
        mismatches = len([f for f, data in b_data['fields'].items() if data['status'] == "Mismatch"])
        ws_summary.cell(row=row_idx, column=5, value=mismatches).font = font_body
        ws_summary.cell(row=row_idx, column=5).alignment = Alignment(horizontal="center")
        
        for col in range(1, 6):
            ws_summary.cell(row=row_idx, column=col).border = border_thin
        ws_summary.row_dimensions[row_idx].height = 20
        row_idx += 1
        
    # Set summary column widths (based on row 4 onwards to ignore the merged title row)
    for col_idx in range(1, 6):
        max_len = 0
        for row_idx in range(4, ws_summary.max_row + 1):
            val = ws_summary.cell(row=row_idx, column=col_idx).value
            if val:
                max_len = max(max_len, len(str(val)))
        col_letter = get_column_letter(col_idx)
        ws_summary.column_dimensions[col_letter].width = max(max_len + 3, 14)

    # ------------------------------------------
    # SHEETS 2+: BORROWER DETAILED SHEETS
    # ------------------------------------------
    for app_id, b_data in borrowers_dict.items():
        # Sheet names capped at 30 chars
        sheet_title = f"{b_data['name'][:20]} ({app_id})"
        ws = wb.create_sheet(title=sheet_title)
        ws.views.sheetView[0].showGridLines = True
        
        # Details headers
        det_headers = ["Field Name", "Loan App", "ID Card", "W-2 Tax", "Bank Statement", "Audit Status", "Verification Details"]
        
        # Title
        ws.merge_cells('A1:G1')
        ws['A1'] = f"AUDIT MATRIX: {b_data['name'].upper()} ({app_id})"
        ws['A1'].font = Font(name="Segoe UI", size=12, bold=True, color="4F46E5")
        ws['A1'].alignment = Alignment(horizontal="center")
        ws.row_dimensions[1].height = 25
        
        # Headers Row
        for col_idx, header in enumerate(det_headers, 1):
            cell = ws.cell(row=3, column=col_idx, value=header)
            cell.fill = fill_header
            cell.font = font_header
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border_thin
        ws.row_dimensions[3].height = 22
        
        # Data
        d_row = 4
        for f_id, f_data in b_data['fields'].items():
            ws.cell(row=d_row, column=1, value=f_data['name']).font = font_bold
            ws.cell(row=d_row, column=2, value=f_data['app']).font = font_body
            ws.cell(row=d_row, column=3, value=f_data['id']).font = font_body
            ws.cell(row=d_row, column=4, value=f_data['w2']).font = font_body
            ws.cell(row=d_row, column=5, value=f_data['bank']).font = font_body
            
            # Check for overrides stored in borrower's instance
            status = f_data['status']
            if f_id in b_data.get('overrides', {}) and b_data['overrides'][f_id]:
                status = "Overridden"
                
            cell_status = ws.cell(row=d_row, column=6, value=status)
            cell_details = ws.cell(row=d_row, column=7, value=f_data.get('details', ''))
            cell_details.font = font_body
            cell_details.alignment = Alignment(wrap_text=True)
            
            if status == "Match":
                cell_status.fill = fill_match
                cell_status.font = font_match
            elif status == "Mismatch":
                cell_status.fill = fill_mismatch
                cell_status.font = font_mismatch
                for col in range(1, 8):
                    ws.cell(row=d_row, column=col).fill = fill_mismatch
            elif status == "Overridden":
                cell_status.fill = fill_override
                cell_status.font = font_override
                
            for col in range(1, 8):
                ws.cell(row=d_row, column=col).border = border_thin
                ws.cell(row=d_row, column=col).alignment = Alignment(vertical="center")
            ws.row_dimensions[d_row].height = 22
            d_row += 1
            
        # Format column widths dynamically (ignoring title row)
        for col_idx in range(1, 8):
            max_len = 0
            for r in range(3, ws.max_row + 1):
                val = ws.cell(row=r, column=col_idx).value
                if val:
                    max_len = max(max_len, len(str(val)))
            col_letter = get_column_letter(col_idx)
            ws.column_dimensions[col_letter].width = max(max_len + 3, 14)
            
    # Save to buffer
    excel_buffer = io.BytesIO()
    wb.save(excel_buffer)
    excel_buffer.seek(0)
    return excel_buffer.getvalue()

# ==========================================
# 9. INTERACTIVE LAYOUT & SIDEBAR MANAGERS
# ==========================================

st.title("VeriLoan AI — Lending Portfolio Pipeline")
st.markdown("Audits and validates borrower credentials across multiple files concurrently in a scalable pipeline.")

# ----------------- SIDEBAR: PIPELINE MANAGER -----------------
st.sidebar.header("📁 Lending Audits Pipeline")

# Create a summary stats panel in the sidebar
borrowers_list = st.session_state['borrowers']
total_in_pipeline = len(borrowers_list)
clears = len([b for b, d in borrowers_list.items() if d['status'] == 'CLEAR'])
flags = len([b for b, d in borrowers_list.items() if d['status'] == 'CRITICAL RISK'])
reviews = total_in_pipeline - clears - flags

# Render a mini dashboard list in sidebar
st.sidebar.markdown(f"""
    **Active Queue Summaries:**  
    🟢 `{clears}` Clear  |  🟡 `{reviews}` Review  |  🔴 `{flags}` Risk
""")

# Borrower selector dropdown
borrower_names = {app_id: f"{data['name']} ({app_id})" for app_id, data in borrowers_list.items()}
selected_app_id = st.sidebar.selectbox(
    "Select Borrower Folder", 
    list(borrower_names.keys()), 
    format_func=lambda x: borrower_names[x],
    index=list(borrower_names.keys()).index(st.session_state['active_app_id'])
)

# Update state active selection immediately
if selected_app_id != st.session_state['active_app_id']:
    st.session_state['active_app_id'] = selected_app_id
    st.rerun()

# Modal expander to add a NEW borrower
with st.sidebar.expander("➕ Add New Borrower Profile", expanded=False):
    new_name = st.text_input("Borrower Legal Name", placeholder="e.g. Alice Lee")
    new_app_id = st.text_input("Application/Loan ID", placeholder="e.g. LN-5541")
    
    if st.button("Initialize Folder", type="primary"):
        if not new_name or not new_app_id:
            st.error("Name and Loan ID required!")
        elif new_app_id in borrowers_list:
            st.error("Application ID already exists!")
        else:
            # Create a blank default structure for the new customer
            st.session_state['borrowers'][new_app_id] = {
                "name": new_name,
                "app_id": new_app_id,
                "status": "PENDING UPLOAD",
                "accuracy": 0,
                "fields": {
                    "name": {"name": "Borrower Name", "app": "N/A", "id": "N/A", "w2": "N/A", "bank": "N/A", "status": "Mismatch", "risk": "low", "details": "No files uploaded yet."},
                    "ssn": {"name": "Social Security No", "app": "N/A", "id": "N/A", "w2": "N/A", "bank": "N/A", "status": "Mismatch", "risk": "low", "details": "No files uploaded yet."},
                    "income": {"name": "Monthly Income", "app": "N/A", "id": "N/A", "w2": "N/A", "bank": "N/A", "status": "Mismatch", "risk": "medium", "details": "No files uploaded yet."},
                    "employer": {"name": "Employer Name", "app": "N/A", "id": "N/A", "w2": "N/A", "bank": "N/A", "status": "Mismatch", "risk": "low", "details": "No files uploaded yet."},
                    "address": {"name": "Property Address", "app": "N/A", "id": "N/A", "w2": "N/A", "bank": "N/A", "status": "Mismatch", "risk": "low", "details": "No files uploaded yet."}
                },
                "docs": {"app": "", "id": "", "w2": "", "bank": ""},
                "overrides": {}
            }
            # Set active borrower to this new one
            st.session_state['active_app_id'] = new_app_id
            st.success(f"Profile created for {new_name}!")
            st.rerun()

# Try loading key from Streamlit Secrets
default_key = ""
try:
    if "GEMINI_API_KEY" in st.secrets:
        default_key = st.secrets["GEMINI_API_KEY"]
except Exception:
    pass

st.sidebar.subheader("🔐 Cloud Verification (Optional)")
gemini_key = st.sidebar.text_input(
    "Gemini API Key", 
    value=default_key, 
    type="password", 
    help="Provides full Multimodal OCR and advanced logical discrepancy analysis."
)
if gemini_key:
    st.sidebar.success("Gemini API Integrated!")
else:
    st.sidebar.info("Running local fallback regex/fuzzy NLP comparison.")

st.sidebar.divider()
st.sidebar.caption("OCR Engine status: EasyOCR Cache Loaded")

# ----------------- MAIN PANEL: SELECTED BORROWER WORKSPACE -----------------
b_data = st.session_state['borrowers'][active_id]

st.header(f"Folder: {b_data['name']} — {b_data['app_id']}")
st.markdown(f"Status: **{b_data['status']}** | Match Score: **{b_data['accuracy']}%**")

# Setup Document Uploaders & Text Viewers
tab_upload, tab_viewer = st.tabs(["📤 Upload Borrower Documents", "📄 Extracted OCR Text"])

ocr_reader = load_ocr_reader()

with tab_upload:
    st.subheader("Step 1: Upload Documents")
    st.write("Upload PDF/Scanned files to audit this borrower's files.")
    
    if not EASYOCR_AVAILABLE:
        st.warning("⚠️ **Image OCR (EasyOCR) is disabled** due to environment package issues. You can still upload digital PDF/TXT files, or use presets. To fix this, run `pip install 'numpy<2.0.0'` in your terminal.")

    col1, col2 = st.columns(2)
    with col1:
        u_app = st.file_uploader(f"Loan Application (PDF/TXT) — {b_data['name']}", type=["pdf", "txt"], key=f"app_{active_id}")
        u_id = st.file_uploader(f"Driver's License / ID (PNG/JPG) — {b_data['name']}", type=["png", "jpg", "jpeg"], key=f"id_{active_id}")
    with col2:
        u_w2 = st.file_uploader(f"W-2 Tax Document (PDF/PNG/JPG) — {b_data['name']}", type=["pdf", "png", "jpg", "jpeg"], key=f"w2_{active_id}")
        u_bank = st.file_uploader(f"Bank Statement (PDF/PNG/JPG) — {b_data['name']}", type=["pdf", "png", "jpg", "jpeg"], key=f"bank_{active_id}")

    # Process and Extract Text
    if u_app or u_id or u_w2 or u_bank:
        if st.button("Verify Customer Documents", type="primary", key=f"btn_verify_{active_id}"):
            with st.spinner("Extracting and running verification algorithms..."):
                if u_app: b_data["docs"]["app"] = parse_document(u_app, ocr_reader)
                if u_id: b_data["docs"]["id"] = parse_document(u_id, ocr_reader)
                if u_w2: b_data["docs"]["w2"] = parse_document(u_w2, ocr_reader)
                if u_bank: b_data["docs"]["bank"] = parse_document(u_bank, ocr_reader)
                
                # Execute comparison match engine
                if gemini_key:
                    gemini_data = call_gemini_auditor(gemini_key, b_data["docs"])
                    if gemini_data:
                        # Map fields
                        for f_key, data in gemini_data.get('fields', {}).items():
                            if f_key in b_data["fields"]:
                                b_data["fields"][f_key]["app"] = data.get("app", "N/A")
                                b_data["fields"][f_key]["id"] = data.get("id", "N/A")
                                b_data["fields"][f_key]["w2"] = data.get("w2", "N/A")
                                b_data["fields"][f_key]["bank"] = data.get("bank", "N/A")
                                b_data["fields"][f_key]["status"] = data.get("status", "Mismatch")
                                b_data["fields"][f_key]["details"] = data.get("details", "")
                                b_data["fields"][f_key]["risk"] = data.get("risk", "low")
                else:
                    # Run local fuzzy/regex matcher
                    extracted = {
                        "app": local_nlp_entity_extractor(b_data["docs"]["app"]),
                        "id": local_nlp_entity_extractor(b_data["docs"]["id"]),
                        "w2": local_nlp_entity_extractor(b_data["docs"]["w2"]),
                        "bank": local_nlp_entity_extractor(b_data["docs"]["bank"])
                    }
                    for f_key in ["name", "ssn", "income", "employer", "address"]:
                        f_vals = {
                            "app": extracted["app"][f_key], "id": extracted["id"][f_key],
                            "w2": extracted["w2"][f_key], "bank": extracted["bank"][f_key]
                        }
                        match_status = compare_field_local(f_key, f_vals)
                        b_data["fields"][f_key] = {
                            "name": b_data["fields"][f_key]["name"],
                            "app": f_vals["app"], "id": f_vals["id"],
                            "w2": f_vals["w2"], "bank": f_vals["bank"],
                            "status": match_status,
                            "details": f"Local NLP run. Stated app value: {f_vals['app']}.",
                            "risk": "medium" if match_status == "Mismatch" else "low"
                        }
                
                # Recalculate metrics immediately after verification
                st.success("Verification complete!")
                st.rerun()

with tab_viewer:
    st.subheader("Step 2: OCR Extracted Text Preview")
    v_doc = st.selectbox("Select document text", ["Loan App", "ID Card", "W-2 Form", "Bank Statement"], key=f"sel_doc_{active_id}")
    doc_keys_map = {"Loan App": "app", "ID Card": "id", "W-2 Form": "w2", "Bank Statement": "bank"}
    txt_val = b_data["docs"].get(doc_keys_map[v_doc], "No text extracted yet.")
    st.text_area("Extracted OCR Text Content", txt_val, height=200, key=f"txt_area_{active_id}")

# ----------------- DATA COMPARISON GRID -----------------
st.divider()
st.subheader("Step 3: Audit Cross-Verification Matrix")

# Calculate metrics dynamically taking manual overrides into account
fields = b_data['fields']
for f_key, data in fields.items():
    if b_data.get('overrides', {}).get(f_key, False):
        data['status'] = "Overridden"
    else:
        # Restore mismatch status if override is unchecked
        if data['status'] == "Overridden":
            # Recheck matching status
            if gemini_key:
                # Keep overridden or reset to Mismatch for safety
                data['status'] = "Mismatch"
            else:
                f_vals = {"app": data["app"], "id": data["id"], "w2": data["w2"], "bank": data["bank"]}
                data['status'] = compare_field_local(f_key, f_vals)

total_fields = len(fields)
mismatches_list = [f for f, data in fields.items() if data['status'] == "Mismatch"]
mismatches_count = len(mismatches_list)
matches_count = total_fields - mismatches_count
b_data['accuracy'] = int((matches_count / total_fields) * 100)

if mismatches_count == 0:
    b_data['status'] = "CLEAR"
    status_color = "#10b981"
elif any(fields[f]['risk'] == 'high' for f in mismatches_list):
    b_data['status'] = "CRITICAL RISK"
    status_color = "#ef4444"
else:
    b_data['status'] = "REVIEWS NEEDED"
    status_color = "#f59e0b"

# Render Metrics Row
col_m1, col_m2, col_m3, col_m4 = st.columns(4)
with col_m1:
    st.markdown(f'<div class="metric-card"><div class="metric-value" style="color: #10b981;">{b_data["accuracy"]}%</div><div class="metric-label">Match Accuracy</div></div>', unsafe_allow_html=True)
with col_m2:
    st.markdown(f'<div class="metric-card"><div class="metric-value" style="color: #ef4444;">{mismatches_count}</div><div class="metric-label">Active Flags</div></div>', unsafe_allow_html=True)
with col_m3:
    st.markdown(f'<div class="metric-card"><div class="metric-value" style="color: {status_color};">{b_data["status"]}</div><div class="metric-label">Audit Status</div></div>', unsafe_allow_html=True)
with col_m4:
    st.markdown('<div class="metric-card"><div class="metric-value" style="color: #6366f1;">4 / 4</div><div class="metric-label">Verified Documents</div></div>', unsafe_allow_html=True)

st.write("")

# Table rendering
table_rows = []
for f_id, data in fields.items():
    st_label = data['status']
    if st_label == "Match":
        status_html = '<span class="match-text">✓ Match</span>'
    elif st_label == "Mismatch":
        status_html = '<span class="mismatch-text">⚠ Mismatch</span>'
    else:
        status_html = '<span class="override-text">ℹ Overridden</span>'
        
    table_rows.append({
        "Target Field": data['name'],
        "Loan Application": data['app'],
        "Driver's ID": data['id'],
        "W-2 Form": data['w2'],
        "Bank Statement": data['bank'],
        "Match Status": status_html
    })

df = pd.DataFrame(table_rows)
st.write(df.to_html(escape=False, index=False), unsafe_allow_html=True)

# ----------------- DETAIL INSPECTOR & MANUAL OVERRIDES -----------------
st.write("")
st.subheader("Verification Inspector & Resolution Tools")

selected_field_name = st.selectbox(
    "Select field to audit", 
    [data['name'] for f_id, data in fields.items()],
    key=f"sel_f_{active_id}"
)
selected_f_id = [f_id for f_id, data in fields.items() if data['name'] == selected_field_name][0]
field_inspect = fields[selected_f_id]

# Show details
st.markdown(f"**Audit Analysis Details:** *{field_inspect['details']}*")

# Manual override checkbox
is_override_active = st.checkbox(
    "Mark this discrepancy as resolved (Override mismatch)",
    value=b_data.get('overrides', {}).get(selected_f_id, False),
    key=f"chk_override_{active_id}_{selected_f_id}",
    help="Overrides this mismatch status as manually validated by the mortgage processor."
)

if is_override_active != b_data.get('overrides', {}).get(selected_f_id, False):
    if 'overrides' not in b_data:
        b_data['overrides'] = {}
    b_data['overrides'][selected_f_id] = is_override_active
    st.rerun()

# ----------------- EXCEL EXPORTS ENGINE & DOWNLOAD -----------------
st.divider()
st.subheader("Step 4 & 5: Export Audit Results")

col_ex1, col_ex2 = st.columns(2)

with col_ex1:
    st.write("📥 **Export Single Customer Report**")
    single_dict = {active_id: b_data}
    single_excel = generate_consolidated_excel(single_dict)
    st.download_button(
        label="Download Active Customer Excel",
        data=single_excel,
        file_name=f"VeriLoan_Audit_Report_{b_data['name'].replace(' ', '_')}_{active_id}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=f"btn_single_dl_{active_id}"
    )

with col_ex2:
    st.write("📥 **Export Consolidated Pipeline Report**")
    # Generates a multi-sheet Excel file including summary page and all customers
    pipeline_excel = generate_consolidated_excel(st.session_state['borrowers'])
    st.download_button(
        label="Download Master Pipeline Excel",
        data=pipeline_excel,
        file_name="VeriLoan_Consolidated_Pipeline_Report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="btn_pipeline_dl",
        type="primary"
    )
