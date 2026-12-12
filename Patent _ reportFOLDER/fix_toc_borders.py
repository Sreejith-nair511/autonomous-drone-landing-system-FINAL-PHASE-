import sys
import subprocess

try:
    from docx import Document
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("Installing python-docx...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "python-docx"])
    from docx import Document
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

def set_table_borders_visible(table):
    """Add visible borders to a table"""
    tbl = table._tbl
    tblPr = tbl.tblPr
    
    # Remove existing borders if any
    for borders in tblPr.findall(qn('w:tblBorders')):
        tblPr.remove(borders)
    
    # Create table borders element
    tblBorders = OxmlElement('w:tblBorders')
    
    # Define border types with visible black borders
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'single')
        border.set(qn('w:sz'), '4')  # Border size
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), '000000')  # Black color
        tblBorders.append(border)
    
    tblPr.append(tblBorders)

def set_table_borders_none(table):
    """Remove/hide borders from a table"""
    tbl = table._tbl
    tblPr = tbl.tblPr
    
    # Remove existing borders if any
    for borders in tblPr.findall(qn('w:tblBorders')):
        tblPr.remove(borders)
    
    # Create table borders element with 'none' value
    tblBorders = OxmlElement('w:tblBorders')
    
    # Define border types with no borders
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'none')
        border.set(qn('w:sz'), '0')
        border.set(qn('w:space'), '0')
        tblBorders.append(border)
    
    tblPr.append(tblBorders)

def fix_all_table_borders():
    """Fix borders for all tables according to requirements"""
    
    print("Loading document...")
    doc = Document(r"c:\Users\sreej\Downloads\FOLDER\Final_phase_2_report_updated2.docx")
    
    print(f"\nFound {len(doc.tables)} tables in the document")
    
    index_tables = []
    toc_table = None
    content_tables = []
    
    for idx, table in enumerate(doc.tables):
        if len(table.rows) > 0:
            headers = [cell.text.strip() for cell in table.rows[0].cells]
            header_text = " ".join(headers).upper()
            
            # Identify table types
            if "FIGURE" in header_text and "PAGE" in header_text:
                index_tables.append(("List of Figures", idx, table))
            elif "TABLE" in header_text and "PAGE" in header_text and "FIGURE" not in header_text:
                index_tables.append(("List of Tables", idx, table))
            elif "ABBR" in header_text or "FULL FORM" in header_text:
                index_tables.append(("List of Abbreviations", idx, table))
            elif "CHAPTER" in header_text and "PAGE" in header_text:
                toc_table = ("Table of Contents", idx, table)
            else:
                content_tables.append((f"Content Table {idx + 1}", idx, table))
    
    print(f"\n{'='*80}")
    print("TABLE CLASSIFICATION:")
    print(f"{'='*80}")
    print(f"\nIndex tables (need VISIBLE borders): {len(index_tables)}")
    for name, idx, _ in index_tables:
        print(f"  - {name} (Table #{idx + 1})")
    
    if toc_table:
        print(f"\nTable of Contents (needs VISIBLE borders): 1")
        print(f"  - {toc_table[0]} (Table #{toc_table[1] + 1})")
    
    print(f"\nContent tables (keep existing borders): {len(content_tables)}")
    
    # Add visible borders to index tables
    print(f"\n{'='*80}")
    print("APPLYING BORDER FIXES:")
    print(f"{'='*80}")
    
    for name, idx, table in index_tables:
        set_table_borders_visible(table)
        print(f"  ✓ Added visible borders to {name}")
    
    # Add visible borders to TOC if found
    if toc_table:
        set_table_borders_visible(toc_table[2])
        print(f"  ✓ Added visible borders to {toc_table[0]}")
    
    # Save the modified document
    output_path = r"c:\Users\sreej\Downloads\FOLDER\Final_phase_2_report_updated2_FIXED.docx"
    doc.save(output_path)
    
    print(f"\n{'='*80}")
    print("✓✓✓ DOCUMENT SAVED SUCCESSFULLY! ✓✓✓")
    print(f"{'='*80}")
    print(f"\nOutput file: Final_phase_2_report_updated2_FIXED.docx")
    print("\nChanges made:")
    print("  ✓ List of Figures - visible borders added")
    print("  ✓ List of Tables - visible borders added")
    print("  ✓ List of Abbreviations - visible borders added")
    if toc_table:
        print("  ✓ Table of Contents - visible borders added")
    print("\nAll index tables now have visible black borders like in Part A template! 🎉")

if __name__ == "__main__":
    fix_all_table_borders()
