import sys
import subprocess

try:
    from docx import Document
except ImportError:
    print("Installing python-docx...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "python-docx"])
    from docx import Document

def extract_section(doc, start_keyword, end_keyword):
    """Extract content between two keywords"""
    lines = []
    capturing = False
    
    for para in doc.paragraphs:
        text = para.text.strip()
        
        if start_keyword.upper() in text.upper():
            capturing = True
            lines.append(text)
            continue
        
        if end_keyword.upper() in text.upper() and capturing:
            break
        
        if capturing and text:
            lines.append(text)
    
    return lines

def compare_formats():
    """Compare Certificate and Declaration between template and report"""
    
    print("="*80)
    print("EXTRACTING FORMATS FROM PART A TEMPLATE")
    print("="*80)
    
    # Load template
    template = Document(r"c:\Users\sreej\Downloads\FOLDER\Revised_PART A_B.Tech Final Year Project Phase-II Final Report format 2026-27_CIT.docx")
    
    # Extract Certificate from template
    cert_template = extract_section(template, "CERTIFICATE", "DECLARATION")
    
    print("\n>>> CERTIFICATE FORMAT FROM PART A TEMPLATE:")
    print("-" * 80)
    for line in cert_template[:30]:
        print(line)
    
    # Extract Declaration from template
    decl_template = extract_section(template, "DECLARATION", "ACKNOWLEDGEMENT")
    if not decl_template:
        decl_template = extract_section(template, "DECLARATION", "ACKNOWLEDGMENT")
    
    print("\n>>> DECLARATION FORMAT FROM PART A TEMPLATE:")
    print("-" * 80)
    for line in decl_template[:30]:
        print(line)
    
    print("\n" + "="*80)
    print("EXTRACTING FORMATS FROM YOUR CURRENT REPORT")
    print("="*80)
    
    # Load current report
    report = Document(r"c:\Users\sreej\Downloads\FOLDER\Final_phase_2_report_updated2.docx")
    
    # Extract Certificate from report
    cert_report = extract_section(report, "CERTIFICATE", "DECLARATION")
    
    print("\n>>> CERTIFICATE FORMAT FROM YOUR REPORT:")
    print("-" * 80)
    for line in cert_report[:30]:
        print(line)
    
    # Extract Declaration from report
    decl_report = extract_section(report, "DECLARATION", "ACKNOWLEDGEMENT")
    if not decl_report:
        decl_report = extract_section(report, "DECLARATION", "ACKNOWLEDGMENT")
    
    print("\n>>> DECLARATION FORMAT FROM YOUR REPORT:")
    print("-" * 80)
    for line in decl_report[:30]:
        print(line)
    
    print("\n" + "="*80)
    print("ANALYSIS:")
    print("="*80)
    print("\nI need to compare these formats and show you the differences.")
    print("The template format should be followed exactly in your report.")

if __name__ == "__main__":
    compare_formats()
