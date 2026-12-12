import sys
import subprocess

# Check if python-docx is installed, if not, install it
try:
    from docx import Document
except ImportError:
    print("Installing python-docx...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "python-docx"])
    from docx import Document

def extract_docx_content(filepath):
    """Extract all text content from a docx file"""
    doc = Document(filepath)
    content = []
    
    for para in doc.paragraphs:
        content.append(para.text)
    
    # Also extract text from tables
    for table in doc.tables:
        for row in table.rows:
            row_text = []
            for cell in row.cells:
                row_text.append(cell.text)
            content.append(" | ".join(row_text))
    
    return "\n".join(content)

if __name__ == "__main__":
    files = [
        r"c:\Users\sreej\Downloads\FOLDER\Final_phase_2_report_updated2.docx",
        r"c:\Users\sreej\Downloads\FOLDER\Revised_PART A_B.Tech Final Year Project Phase-II Final Report format 2026-27_CIT.docx",
        r"c:\Users\sreej\Downloads\FOLDER\Revised_PART B_B.Tech Final Year Project Phase-II Final Report format 2026-27_CIT.docx"
    ]
    
    for filepath in files:
        print(f"\n{'='*80}")
        print(f"FILE: {filepath}")
        print(f"{'='*80}\n")
        try:
            content = extract_docx_content(filepath)
            print(content)
        except Exception as e:
            print(f"Error reading {filepath}: {e}")
