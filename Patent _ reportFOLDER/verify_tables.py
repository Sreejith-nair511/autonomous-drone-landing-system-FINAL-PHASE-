import sys
import subprocess

try:
    from docx import Document
except ImportError:
    print("Installing python-docx...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "python-docx"])
    from docx import Document

def check_tables_in_report():
    """Check if the report has proper tables for figures, tables, and abbreviations"""
    
    doc = Document(r"c:\Users\sreej\Downloads\FOLDER\Final_phase_2_report_updated2.docx")
    
    print("="*80)
    print("CHECKING FOR TABLES IN THE REPORT")
    print("="*80)
    
    # Look for specific sections
    list_of_figures_found = False
    list_of_tables_found = False
    list_of_abbrev_found = False
    
    figures_table = None
    tables_table = None
    abbrev_table = None
    
    # Search through paragraphs for section headings
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip().upper()
        
        if "LIST OF FIGURES" in text:
            list_of_figures_found = True
            print(f"\n✓ Found 'LIST OF FIGURES' at paragraph {i}")
            # Check if next few elements contain a table
            
        if "LIST OF TABLES" in text:
            list_of_tables_found = True
            print(f"✓ Found 'LIST OF TABLES' at paragraph {i}")
            
        if "LIST OF ABBR" in text or "LIST OF ABBREV" in text:
            list_of_abbrev_found = True
            print(f"✓ Found 'LIST OF ABBREVIATIONS' at paragraph {i}")
    
    print(f"\n{'='*80}")
    print("TABLES FOUND IN DOCUMENT:")
    print(f"{'='*80}")
    print(f"\nTotal number of tables in document: {len(doc.tables)}")
    
    if len(doc.tables) == 0:
        print("\n❌ WARNING: NO TABLES FOUND IN THE DOCUMENT!")
        print("\nThe document does NOT have proper table formatting for:")
        print("  - List of Figures")
        print("  - List of Tables") 
        print("  - List of Abbreviations")
        print("\nThese need to be formatted as TABLES, not just text!")
        return False
    
    # Show details of each table
    for idx, table in enumerate(doc.tables):
        print(f"\n--- Table {idx + 1} ---")
        print(f"Rows: {len(table.rows)}, Columns: {len(table.columns)}")
        
        # Show first row (headers)
        if len(table.rows) > 0:
            headers = [cell.text.strip() for cell in table.rows[0].cells]
            print(f"Headers: {headers}")
            
            # Show first data row
            if len(table.rows) > 1:
                first_row = [cell.text.strip() for cell in table.rows[1].cells]
                print(f"First data row: {first_row}")
        
        # Try to identify what this table is for
        header_text = " ".join(headers).upper()
        if "FIGURE" in header_text:
            figures_table = idx + 1
            print("→ This appears to be LIST OF FIGURES table")
        elif "TABLE" in header_text:
            tables_table = idx + 1
            print("→ This appears to be LIST OF TABLES table")
        elif "ABBR" in header_text or "FULL FORM" in header_text:
            abbrev_table = idx + 1
            print("→ This appears to be LIST OF ABBREVIATIONS table")
    
    print(f"\n{'='*80}")
    print("VERIFICATION SUMMARY:")
    print(f"{'='*80}")
    
    if figures_table:
        print(f"✓ List of Figures table: FOUND (Table #{figures_table})")
    else:
        print("❌ List of Figures table: NOT FOUND or not formatted as table")
    
    if tables_table:
        print(f"✓ List of Tables table: FOUND (Table #{tables_table})")
    else:
        print("❌ List of Tables table: NOT FOUND or not formatted as table")
    
    if abbrev_table:
        print(f"✓ List of Abbreviations table: FOUND (Table #{abbrev_table})")
    else:
        print("❌ List of Abbreviations table: NOT FOUND or not formatted as table")
    
    if figures_table and tables_table and abbrev_table:
        print(f"\n{'='*80}")
        print("✓✓✓ ALL REQUIRED TABLES ARE PRESENT! ✓✓✓")
        print(f"{'='*80}")
        return True
    else:
        print(f"\n{'='*80}")
        print("❌ MISSING TABLES - DOCUMENT NEEDS FIXES!")
        print(f"{'='*80}")
        return False

if __name__ == "__main__":
    check_tables_in_report()
