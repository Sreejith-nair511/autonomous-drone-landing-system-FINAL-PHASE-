import sys
import subprocess

try:
    from docx import Document
    from docx.shared import Pt, RGBColor
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("Installing python-docx...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "python-docx"])
    from docx import Document
    from docx.shared import Pt, RGBColor
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

def set_table_borders(table):
    """Add visible borders to a table"""
    tbl = table._tbl
    tblPr = tbl.tblPr
    
    # Create table borders element
    tblBorders = OxmlElement('w:tblBorders')
    
    # Define border types
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'single')
        border.set(qn('w:sz'), '4')  # Border size
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), '000000')  # Black color
        tblBorders.append(border)
    
    tblPr.append(tblBorders)

def fix_report_tables():
    """Add visible borders to List of Figures, Tables, and Abbreviations"""
    
    print("Loading document...")
    doc = Document(r"c:\Users\sreej\Downloads\FOLDER\Final_phase_2_report_updated2.docx")
    
    print(f"\nFound {len(doc.tables)} tables in the document")
    
    # Based on previous analysis:
    # Table 6 = List of Figures
    # Table 7 = List of Tables  
    # Table 8 = List of Abbreviations
    
    tables_to_fix = []
    
    for idx, table in enumerate(doc.tables):
        if len(table.rows) > 0:
            headers = [cell.text.strip() for cell in table.rows[0].cells]
            header_text = " ".join(headers).upper()
            
            # Identify the index tables
            if "FIGURE" in header_text and "PAGE" in header_text:
                tables_to_fix.append(("List of Figures", idx, table))
            elif "TABLE" in header_text and "PAGE" in header_text and "FIGURE" not in header_text:
                tables_to_fix.append(("List of Tables", idx, table))
            elif "ABBR" in header_text or "FULL FORM" in header_text:
                tables_to_fix.append(("List of Abbreviations", idx, table))
    
    print(f"\nFound {len(tables_to_fix)} index tables to fix:")
    for name, idx, _ in tables_to_fix:
        print(f"  - {name} (Table #{idx + 1})")
    
    # Add borders to these tables
    print("\nAdding visible borders to index tables...")
    for name, idx, table in tables_to_fix:
        set_table_borders(table)
        print(f"  ✓ Fixed borders for {name}")
    
    # Save the modified document
    output_path = r"c:\Users\sreej\Downloads\FOLDER\Final_phase_2_report_updated2_FIXED.docx"
    doc.save(output_path)
    
    print(f"\n{'='*80}")
    print("✓ DOCUMENT SAVED SUCCESSFULLY!")
    print(f"{'='*80}")
    print(f"\nOutput file: Final_phase_2_report_updated2_FIXED.docx")
    print("\nChanges made:")
    print("  ✓ Added visible borders to List of Figures table")
    print("  ✓ Added visible borders to List of Tables table")
    print("  ✓ Added visible borders to List of Abbreviations table")
    print("\nThe tables now have visible black borders like in the template!")

if __name__ == "__main__":
    fix_report_tables()
