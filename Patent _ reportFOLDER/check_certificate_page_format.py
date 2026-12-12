import sys
import subprocess

try:
    from docx import Document
except ImportError:
    print("Installing python-docx...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "python-docx"])
    from docx import Document

def check_certificate_page():
    """Check if certificate page has proper header and border like Part A"""
    
    print("="*80)
    print("CHECKING CERTIFICATE & DECLARATION PAGE FORMAT")
    print("="*80)
    
    # Check Part A template first
    print("\n>>> PART A TEMPLATE STRUCTURE:")
    print("-" * 80)
    
    template = Document(r"c:\Users\sreej\Downloads\FOLDER\Revised_PART A_B.Tech Final Year Project Phase-II Final Report format 2026-27_CIT.docx")
    
    # Look for Certificate page structure
    cert_found = False
    for i, para in enumerate(template.paragraphs):
        text = para.text.strip()
        if "DEPARTMENT NAME" in text.upper():
            print(f"Found at para {i}: DEPARTMENT NAME")
        if "CERTIFICATE" in text.upper() and len(text) < 30:
            cert_found = True
            print(f"Found at para {i}: CERTIFICATE heading")
            # Show next 10 paragraphs
            print("\nContent structure:")
            for j in range(i, min(i + 15, len(template.paragraphs))):
                content = template.paragraphs[j].text.strip()
                if content:
                    print(f"  Para {j}: {content[:80]}")
            break
    
    # Check for tables (might contain the header)
    print(f"\nTotal tables in Part A: {len(template.tables)}")
    if len(template.tables) > 0:
        print("\nFirst few tables:")
        for idx, table in enumerate(template.tables[:5]):
            if len(table.rows) > 0:
                first_cell = table.rows[0].cells[0].text.strip()
                print(f"  Table {idx}: {first_cell[:60]}")
    
    print("\n" + "="*80)
    print(">>> YOUR CURRENT REPORT STRUCTURE:")
    print("-" * 80)
    
    report = Document(r"c:\Users\sreej\Downloads\FOLDER\Final_phase_2_report_updated2.docx")
    
    # Check for Certificate
    for i, para in enumerate(report.paragraphs):
        text = para.text.strip()
        if "DEPARTMENT" in text.upper() and "NAME" in text.upper():
            print(f"Found at para {i}: DEPARTMENT reference")
        if "CERTIFICATE" in text.upper() and len(text) < 30:
            print(f"Found at para {i}: CERTIFICATE heading")
            # Show context
            print("\nContent structure:")
            for j in range(max(0, i-5), min(i + 10, len(report.paragraphs))):
                content = report.paragraphs[j].text.strip()
                if content:
                    print(f"  Para {j}: {content[:80]}")
            break
    
    print("\n" + "="*80)
    print("WHAT'S NEEDED (from Part A screenshots):")
    print("="*80)
    print("""
1. ✓ College logo/header at top (CAMBRIDGE INSTITUTE OF TECHNOLOGY)
2. ✓ DEPARTMENT NAME line
3. ✓ CERTIFICATE heading (centered)
4. ✓ Certificate text with proper wording
5. ✓ Signature lines at bottom
6. ✓ Page border around entire content

Same structure for DECLARATION page.
""")
    
    print("\nThe certificate and declaration pages need to have:")
    print("  - Header with college name")
    print("  - Department name in GREEN/colored text")
    print("  - Bordered page layout")
    print("  - Exact text from Part A template")

if __name__ == "__main__":
    check_certificate_page()
