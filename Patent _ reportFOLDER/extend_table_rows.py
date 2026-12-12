import sys
import subprocess

try:
    from docx import Document
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    from docx.shared import Pt
except ImportError:
    print("Installing python-docx...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "python-docx"])
    from docx import Document
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    from docx.shared import Pt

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

def extend_table_rows(table, target_rows):
    """Extend table to have more rows"""
    current_rows = len(table.rows)
    
    if current_rows >= target_rows:
        return current_rows
    
    # Get the number of columns from first row
    num_cols = len(table.rows[0].cells)
    
    # Add empty rows
    rows_to_add = target_rows - current_rows
    for i in range(rows_to_add):
        row = table.add_row()
        # Optional: Add row numbers for first column
        # row.cells[0].text = str(current_rows + i)
    
    return len(table.rows)

def fix_index_tables_with_rows():
    """Fix borders and extend rows for index tables"""
    
    print("Loading document...")
    doc = Document(r"c:\Users\sreej\Downloads\FOLDER\Final_phase_2_report_updated2.docx")
    
    print(f"\nFound {len(doc.tables)} tables in the document")
    
    index_tables = []
    
    for idx, table in enumerate(doc.tables):
        if len(table.rows) > 0:
            headers = [cell.text.strip() for cell in table.rows[0].cells]
            header_text = " ".join(headers).upper()
            
            # Identify index tables
            if "FIGURE" in header_text and "PAGE" in header_text:
                index_tables.append(("List of Figures", idx, table, 20))  # 20 rows for figures
            elif "TABLE" in header_text and "PAGE" in header_text and "FIGURE" not in header_text:
                index_tables.append(("List of Tables", idx, table, 15))  # 15 rows for tables
            elif "ABBR" in header_text or "FULL FORM" in header_text:
                index_tables.append(("List of Abbreviations", idx, table, 40))  # 40 rows for abbreviations
    
    print(f"\n{'='*80}")
    print("FOUND INDEX TABLES:")
    print(f"{'='*80}")
    
    for name, idx, table, target in index_tables:
        current = len(table.rows)
        print(f"  - {name} (Table #{idx + 1}): {current} rows → extending to {target} rows")
    
    # Process each index table
    print(f"\n{'='*80}")
    print("APPLYING FIXES:")
    print(f"{'='*80}")
    
    for name, idx, table, target_rows in index_tables:
        # First, extend the rows
        old_count = len(table.rows)
        
        # Count how many data rows exist (excluding header)
        data_rows = old_count - 1
        
        # Calculate how many empty rows to add to make it look full
        # We want at least 15-20 visible rows after the data
        min_empty_rows = 15
        total_needed = data_rows + min_empty_rows + 1  # +1 for header
        
        if old_count < total_needed:
            rows_to_add = total_needed - old_count
            for i in range(rows_to_add):
                table.add_row()
        
        new_count = len(table.rows)
        
        # Then apply borders
        set_table_borders_visible(table)
        
        print(f"  ✓ {name}:")
        print(f"    - Extended from {old_count} to {new_count} rows")
        print(f"    - Added visible borders")
    
    # Save the modified document
    output_path = r"c:\Users\sreej\Downloads\FOLDER\Final_phase_2_report_updated2_FIXED.docx"
    doc.save(output_path)
    
    print(f"\n{'='*80}")
    print("✓✓✓ DOCUMENT SAVED SUCCESSFULLY! ✓✓✓")
    print(f"{'='*80}")
    print(f"\nOutput file: Final_phase_2_report_updated2_FIXED.docx")
    print("\nChanges made:")
    print("  ✓ Extended all index tables with empty rows")
    print("  ✓ Added visible black borders to all index tables")
    print("  ✓ Tables now extend down the page like in Part A template")
    print("\nAll index tables now match the Part A format! 🎉")

if __name__ == "__main__":
    fix_index_tables_with_rows()
