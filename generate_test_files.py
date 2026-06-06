import os
from PIL import Image, ImageDraw, ImageFont

# ----------------- TEST STRINGS DATABASE -----------------
CASE_DOCS = {
    "james_peterson": {
        "app": """UNIFORM RESIDENTIAL LOAN APPLICATION
==================================================
BORROWER INFORMATION:
--------------------------------------------------
Full Name: James H. Peterson
Social Security Number: ***-**-9876
Employer: AeroDynamics Inc.
Stated Monthly Income: $9,200
Property Address: 742 Evergreen Terrace, Springfield, OR
--------------------------------------------------
CO-BORROWER INFORMATION:
--------------------------------------------------
Full Name: N/A
--------------------------------------------------
SIGNATURE & DECLARATIONS:
--------------------------------------------------
Applicant Signature: /s/ James H. Peterson
Date of Application: 05/12/2026""",
        
        "id": """STATE OF OREGON — DRIVER LICENSE
==================================================
LICENSE NO: DL-88741029
CLASS: C  |  EXPIRES: 09/14/2030
--------------------------------------------------
NAME: James H. Peterson
DOB: 11/18/1988  |  SEX: M  |  EYES: BLU
ADDRESS: 742 Evergreen Terrace, Springfield, OR
--------------------------------------------------
ISSUED: 09/14/2022 by OR DMV
[SECURE HOLOGRAM ENABLED]""",
        
        "w2": """FORM W-2 WAGE AND TAX STATEMENT 2025
==================================================
c. Employer Name & Address:
   AeroDynamics Inc.
   100 Innovation Way, Seattle, WA 98101
d. Employee SSN: ***-**-9876
e. Employee Name: James H. Peterson
f. Employee Address: 742 Evergreen Terrace, Springfield, OR
--------------------------------------------------
Box 1 Wages, Tips, Compensation: $110,400.00
Box 2 Federal Income Tax Withheld: $24,120.00
Box 3 Social Security Wages: $110,400.00""",
        
        "bank": """METROPOLITAN FIRST UNION BANK
==================================================
ACCOUNT HOLDER: James H. Peterson
BILLING ADDRESS: 742 Evergreen Terrace, Springfield, OR
ACCOUNT NUMBER: *******9401
STATEMENT PERIOD: 04/01/2026 to 04/30/2026
--------------------------------------------------
TRANSACTION LEDGER:
--------------------------------------------------
04/05/2026  DEPOSIT  AERODYNAMICS INC PAYROLL  +$9,200.00
04/10/2026  WITHDRAW MORTGAGE AUTO-PAY         -$3,150.00
04/15/2026  WITHDRAW SPRINGFIELD POWER CO      -$185.00
04/28/2026  WITHDRAW WHOLE FOODS MARKET        -$340.50"""
    },
    "sarah_jenkins": {
        "app": """UNIFORM RESIDENTIAL LOAN APPLICATION
==================================================
BORROWER INFORMATION:
--------------------------------------------------
Full Name: Sarah Jenkins
Social Security Number: ***-**-4321
Employer: Starlight Biotech
Stated Monthly Income: $12,500
Property Address: 1012 Primrose Lane, Austin, TX
--------------------------------------------------
CO-BORROWER INFORMATION:
--------------------------------------------------
Full Name: N/A
--------------------------------------------------
SIGNATURE & DECLARATIONS:
--------------------------------------------------
Applicant Signature: /s/ Sarah Jenkins
Date of Application: 05/18/2026""",
        
        "id": """STATE OF TEXAS — DRIVER LICENSE
==================================================
LICENSE NO: DL-40912444
CLASS: C  |  EXPIRES: 12/04/2031
--------------------------------------------------
NAME: Sarah Jenkins
DOB: 04/23/1993  |  SEX: F  |  EYES: BRN
ADDRESS: 1012 Primrose Lane, Austin, TX
--------------------------------------------------
ISSUED: 12/04/2023 by TX DMV""",
        
        "w2": """FORM W-2 WAGE AND TAX STATEMENT 2025
==================================================
c. Employer Name & Address:
   Starlight Biotech
   800 Research Blvd, Austin, TX 78759
d. Employee SSN: ***-**-4321
e. Employee Name: Sarah Jenkins
f. Employee Address: 1012 Primrose Lane, Austin, TX
--------------------------------------------------
Box 1 Wages, Tips, Compensation: $108,000.00
Box 2 Federal Income Tax Withheld: $21,600.00
Box 3 Social Security Wages: $108,000.00""",
        
        "bank": """TEXAS GUARANTY TRUST BANK
==================================================
ACCOUNT HOLDER: Sarah Jenkins
BILLING ADDRESS: 1012 Primrose Lane, Austin, TX
ACCOUNT NUMBER: *******3320
STATEMENT PERIOD: 04/01/2026 to 04/30/2026
--------------------------------------------------
TRANSACTION LEDGER:
--------------------------------------------------
04/01/2026  BALANCE FORWARD                    +$14,200.00
04/05/2026  DEPOSIT  STARLIGHT BIOTECH PAY     +$9,000.00
04/10/2026  WITHDRAW WATERMARK APARTMENTS      -$2,800.00
04/18/2026  WITHDRAW HEB GROCERY               -$225.40"""
    }
}

# ----------------- HELPER GENERATORS -----------------
def create_image_doc(text, filename, title_doc):
    # Create a white canvas (800 width, 700 height)
    img = Image.new('RGB', (850, 700), color=(255, 255, 255))
    d = ImageDraw.Draw(img)
    
    # Draw simple background shapes to mimic form look
    d.rectangle([(20, 20), (830, 80)], fill=(241, 245, 249), outline=(100, 116, 139), width=2)
    d.rectangle([(20, 100), (830, 680)], fill=(255, 255, 255), outline=(226, 232, 240), width=1)
    
    # Draw document titles
    d.text((40, 40), title_doc, fill=(15, 23, 42))
    d.text((700, 40), "[SAMPLE RECORD]", fill=(148, 163, 184))
    
    # Print the lines of document text on canvas
    y = 120
    for line in text.split('\n'):
        # Skip dividers, draw clean readable labels
        if "===" in line or "---" in line:
            d.line([(40, y + 5), (810, y + 5)], fill=(226, 232, 240), width=1)
            y += 20
            continue
        d.text((50, y), line, fill=(51, 65, 85))
        y += 24
        
    img.save(filename)
    print(f"Generated Scanned Image: {filename}")

def create_pdf_doc(text, filename, title_doc):
    # Create the Pillow Image
    img = Image.new('RGB', (850, 950), color=(255, 255, 255))
    d = ImageDraw.Draw(img)
    
    # Draw header bar
    d.rectangle([(20, 20), (830, 80)], fill=(30, 41, 59), outline=(15, 23, 42), width=1)
    d.rectangle([(20, 100), (830, 930)], fill=(255, 255, 255), outline=(203, 213, 225), width=1)
    
    # Header Title
    d.text((40, 40), title_doc, fill=(255, 255, 255))
    d.text((720, 40), "[DIGITIZED]", fill=(148, 163, 184))
    
    y = 130
    for line in text.split('\n'):
        if "===" in line or "---" in line:
            d.line([(40, y + 5), (810, y + 5)], fill=(241, 245, 249), width=1)
            y += 20
            continue
        d.text((50, y), line, fill=(15, 23, 42))
        y += 26
        
    # Pillow allows saving images directly as PDF byte structures
    img.save(filename, "PDF")
    print(f"Generated PDF Document: {filename}")

# ----------------- MAIN PIPELINE RUNNER -----------------
if __name__ == "__main__":
    print("Initializing test document compiler...\n")
    
    for case_key, docs in CASE_DOCS.items():
        base_dir = f"test_documents/{case_key}"
        os.makedirs(base_dir, exist_ok=True)
        
        # 1. Generate text version (for direct text upload test)
        for doc_key, text in docs.items():
            txt_path = f"{base_dir}/{doc_key}_doc.txt"
            with open(txt_path, "w") as f:
                f.write(text)
            print(f"Generated TXT Document: {txt_path}")
            
        # 2. Generate PDF and Image versions for W-2, ID and Bank Statements
        # Case 1: James
        if case_key == "james_peterson":
            create_pdf_doc(docs["app"], f"{base_dir}/loan_application.pdf", "Uniform Residential Loan Application (Form 1003)")
            create_image_doc(docs["id"], f"{base_dir}/driver_license.png", "State of Oregon - Driver License")
            create_pdf_doc(docs["w2"], f"{base_dir}/w2_wage_statement.pdf", "IRS Form W-2 Wage & Tax Statement")
            create_pdf_doc(docs["bank"], f"{base_dir}/bank_statement.pdf", "Checking Account Statement")
            
        # Case 2: Sarah
        elif case_key == "sarah_jenkins":
            create_pdf_doc(docs["app"], f"{base_dir}/loan_application.pdf", "Uniform Residential Loan Application (Form 1003)")
            create_image_doc(docs["id"], f"{base_dir}/driver_license.png", "State of Texas - Driver License")
            create_pdf_doc(docs["w2"], f"{base_dir}/w2_wage_statement.pdf", "IRS Form W-2 Wage & Tax Statement")
            create_pdf_doc(docs["bank"], f"{base_dir}/bank_statement.pdf", "Checking Account Statement")

    print("\nTest document generation completed successfully! Check the 'test_documents' directory.")
