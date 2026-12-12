import sys
import subprocess

try:
    from docx import Document
    from docx.shared import Pt, Inches, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("Installing python-docx...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "python-docx"])
    from docx import Document
    from docx.shared import Pt, Inches, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

def check_report_structure():
    """Comprehensive check of report against Part A and Part B requirements"""
    
    print("="*80)
    print("COMPREHENSIVE REPORT STRUCTURE CHECK")
    print("="*80)
    
    doc = Document(r"c:\Users\sreej\Downloads\FOLDER\Final_phase_2_report_updated2.docx")
    
    # Track all issues
    issues = []
    
    # Check 1: Page sequence (Part A)
    required_sequence = [
        "Cover Page",
        "Certificate", 
        "Declaration",
        "Acknowledgment",
        "Abstract",
        "Table of Contents",
        "List of Figures",
        "List of Tables",
        "List of Abbreviations",
        "Chapter I - Introduction, Problem Statement, Objective",
        "Chapter II - Literature Survey (20-25 papers)",
        "Chapter III - Methodology/Flow Chart",
        "Chapter IV - Block/Circuit Diagram, Hardware/Software",
        "Chapter V - Working Model/Results",
        "Chapter VI - Conclusion/Future Scope",
        "References (35+ papers)",
        "SDG Mapping",
        "Appendix I - Paper/Patent/Code",
        "Appendix II - Plagiarism Report",
        "Appendix III - Published Paper/Patent Copy"
    ]
    
    print("\n" + "="*80)
    print("1. CHECKING PAGE SEQUENCE (Part A Requirement)")
    print("="*80)
    
    found_sections = {
        "Certificate": False,
        "Declaration": False,
        "Acknowledgment": False,
        "Abstract": False,
        "Table of Contents": False,
        "List of Figures": False,
        "List of Tables": False,
        "List of Abbreviations": False,
        "Chapter I": False,
        "Chapter II": False,
        "Chapter III": False,
        "Chapter IV": False,
        "Chapter V": False,
        "Chapter VI": False,
        "References": False,
        "SDG": False,
        "Appendix I": False,
        "Appendix II": False,
        "Appendix III": False
    }
    
    # Scan document for sections
    for para in doc.paragraphs:
        text = para.text.upper().strip()
        
        if "CERTIFICATE" in text:
            found_sections["Certificate"] = True
        if "DECLARATION" in text:
            found_sections["Declaration"] = True
        if "ACKNOWLEDGMENT" in text or "ACKNOWLEDGEMENT" in text:
            found_sections["Acknowledgment"] = True
        if "ABSTRACT" in text and len(text) < 20:
            found_sections["Abstract"] = True
        if "TABLE OF CONTENTS" in text:
            found_sections["Table of Contents"] = True
        if "LIST OF FIGURES" in text:
            found_sections["List of Figures"] = True
        if "LIST OF TABLES" in text:
            found_sections["List of Tables"] = True
        if "LIST OF ABBR" in text:
            found_sections["List of Abbreviations"] = True
        if "CHAPTER" in text and ("I" in text or "1" in text) and "INTRODUCTION" in text:
            found_sections["Chapter I"] = True
        if "CHAPTER" in text and ("II" in text or "2" in text):
            found_sections["Chapter II"] = True
        if "CHAPTER" in text and ("III" in text or "3" in text):
            found_sections["Chapter III"] = True
        if "CHAPTER" in text and ("IV" in text or "4" in text):
            found_sections["Chapter IV"] = True
        if "CHAPTER" in text and ("V" in text or "5" in text):
            found_sections["Chapter V"] = True
        if "CHAPTER" in text and ("VI" in text or "6" in text):
            found_sections["Chapter VI"] = True
        if "REFERENCES" in text and len(text) < 20:
            found_sections["References"] = True
        if "SDG" in text and "MAPPING" in text:
            found_sections["SDG"] = True
        if "APPENDIX" in text and ("I" in text or "1" in text):
            found_sections["Appendix I"] = True
        if "APPENDIX" in text and ("II" in text or "2" in text):
            found_sections["Appendix II"] = True
        if "APPENDIX" in text and ("III" in text or "3" in text):
            found_sections["Appendix III"] = True
    
    for section, found in found_sections.items():
        status = "✓" if found else "✗"
        print(f"{status} {section}")
        if not found:
            issues.append(f"Missing section: {section}")
    
    # Check 2: Appendix I format (Part B requirement)
    print("\n" + "="*80)
    print("2. CHECKING APPENDIX I FORMAT (Part B Requirement)")
    print("="*80)
    
    appendix_content = []
    in_appendix = False
    
    for para in doc.paragraphs:
        text = para.text.strip()
        if "APPENDIX" in text.upper() and ("I" in text.upper() or "1" in text):
            in_appendix = True
        if "APPENDIX" in text.upper() and ("II" in text.upper() or "2" in text):
            in_appendix = False
        
        if in_appendix and len(text) > 10:
            appendix_content.append(text)
    
    # Check for required Appendix I sections
    has_paper_section = any("Research Paper" in line or "Title of the Paper" in line for line in appendix_content)
    has_patent_section = any("Patent" in line or "Title of the Invention" in line for line in appendix_content)
    has_code_section = any("Program Code" in line or "Programming Language" in line for line in appendix_content)
    
    print(f"{'✓' if has_paper_section else '✗'} A. Research Paper Published/Communicated section")
    print(f"{'✓' if has_patent_section else '✗'} B. Patent Filed/Published section")
    print(f"{'✓' if has_code_section else '✗'} C. Program Code section")
    
    if not has_paper_section:
        issues.append("Appendix I missing: Research Paper section")
    if not has_patent_section:
        issues.append("Appendix I missing: Patent section")
    if not has_code_section:
        issues.append("Appendix I missing: Program Code section")
    
    # Check if code section has proper format
    if has_code_section:
        print("\nChecking Program Code section format:")
        has_language = any("Programming Language" in line for line in appendix_content)
        has_platform = any("Software/Development Platform" in line for line in appendix_content)
        has_modules = any("Major Modules" in line for line in appendix_content)
        has_github = any("GitHub" in line or "Repository" in line for line in appendix_content)
        
        print(f"  {'✓' if has_language else '✗'} Programming Language(s) Used")
        print(f"  {'✓' if has_platform else '✗'} Software/Development Platform")
        print(f"  {'✓' if has_modules else '✗'} Major Modules Developed")
        print(f"  {'✓' if has_github else '✗'} GitHub/Repository Link")
        
        if not all([has_language, has_platform, has_modules, has_github]):
            issues.append("Program Code section incomplete - missing required fields")
    
    # Check 3: Tables with borders
    print("\n" + "="*80)
    print("3. CHECKING INDEX TABLES")
    print("="*80)
    
    index_tables = []
    for idx, table in enumerate(doc.tables):
        if len(table.rows) > 0:
            headers = [cell.text.strip() for cell in table.rows[0].cells]
            header_text = " ".join(headers).upper()
            
            if "FIGURE" in header_text and "PAGE" in header_text:
                index_tables.append(("List of Figures", idx, len(table.rows)))
            elif "TABLE" in header_text and "PAGE" in header_text and "FIGURE" not in header_text:
                index_tables.append(("List of Tables", idx, len(table.rows)))
            elif "ABBR" in header_text or "FULL FORM" in header_text:
                index_tables.append(("List of Abbreviations", idx, len(table.rows)))
    
    for name, idx, rows in index_tables:
        print(f"✓ {name}: Table #{idx + 1} with {rows} rows")
    
    if len(index_tables) < 3:
        issues.append("Missing one or more index tables")
    
    # Check 4: References count
    print("\n" + "="*80)
    print("4. CHECKING REFERENCES")
    print("="*80)
    
    ref_count = 0
    in_references = False
    
    for para in doc.paragraphs:
        text = para.text.strip()
        if "REFERENCES" in text.upper() and len(text) < 20:
            in_references = True
            continue
        if "SDG" in text.upper() and "MAPPING" in text.upper():
            in_references = False
        
        if in_references and text.startswith("["):
            ref_count += 1
    
    print(f"References found: {ref_count}")
    print(f"Required: 35+")
    
    if ref_count >= 35:
        print("✓ References requirement met")
    else:
        print(f"✗ Need {35 - ref_count} more references")
        issues.append(f"Only {ref_count} references, need 35+")
    
    # Summary
    print("\n" + "="*80)
    print("SUMMARY")
    print("="*80)
    
    if len(issues) == 0:
        print("✓✓✓ ALL CHECKS PASSED! Report is compliant with Part A & B ✓✓✓")
        return True
    else:
        print(f"\n❌ Found {len(issues)} issues:\n")
        for i, issue in enumerate(issues, 1):
            print(f"{i}. {issue}")
        return False

if __name__ == "__main__":
    check_report_structure()
