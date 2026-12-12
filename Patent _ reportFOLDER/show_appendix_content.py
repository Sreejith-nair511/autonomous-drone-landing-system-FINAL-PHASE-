import sys
import subprocess

try:
    from docx import Document
except ImportError:
    print("Installing python-docx...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "python-docx"])
    from docx import Document

def show_appendix_i():
    """Show current Appendix I content"""
    
    doc = Document(r"c:\Users\sreej\Downloads\FOLDER\Final_phase_2_report_updated2.docx")
    
    print("="*80)
    print("CURRENT APPENDIX I CONTENT")
    print("="*80)
    
    in_appendix_i = False
    appendix_lines = []
    
    for para in doc.paragraphs:
        text = para.text.strip()
        
        # Start capturing at Appendix I
        if "APPENDIX" in text.upper() and ("–" in text or "-" in text) and ("I" in text.upper() or "1" in text):
            in_appendix_i = True
            appendix_lines.append("\n>>> START OF APPENDIX I <<<\n")
            appendix_lines.append(text)
            continue
        
        # Stop at Appendix II
        if "APPENDIX" in text.upper() and ("–" in text or "-" in text) and ("II" in text.upper() or "2" in text):
            in_appendix_i = False
            appendix_lines.append("\n>>> END OF APPENDIX I <<<\n")
            break
        
        if in_appendix_i:
            appendix_lines.append(text)
    
    # Print content
    for line in appendix_lines[:100]:  # Limit to first 100 lines
        print(line)
    
    print("\n" + "="*80)
    print("WHAT PART B REQUIRES FOR PROGRAM CODE SECTION:")
    print("="*80)
    print("""
C. Program Code (if Applicable)

The source code developed during the implementation of the project should be 
included in this appendix.

Programming Language(s) Used: _______________________

Software/Development Platform: _______________________

Major Modules Developed: _______________________

GitHub/Repository Link (if available): _______________________

Supporting Document: Attach the relevant source code, including major functions 
and modules, with appropriate comments. If the complete code is lengthy, provide 
the repository link and include essential code sections.
""")
    
    print("\n" + "="*80)
    print("CHECKING IF FORMAT MATCHES:")
    print("="*80)
    
    content = "\n".join(appendix_lines)
    
    checks = {
        "Programming Language(s) Used:": "Programming Language" in content,
        "Software/Development Platform:": "Software/Development Platform" in content or "Development Platform" in content,
        "Major Modules Developed:": "Major Modules" in content,
        "GitHub/Repository Link:": "GitHub" in content or "Repository" in content,
    }
    
    all_good = True
    for field, found in checks.items():
        status = "✓" if found else "✗"
        print(f"{status} {field}")
        if not found:
            all_good = False
    
    if all_good:
        print("\n✓✓✓ Appendix I Program Code section has proper format!")
    else:
        print("\n❌ Appendix I Program Code section is MISSING required fields!")
        print("   The report needs these fields added in the proper Part B format.")

if __name__ == "__main__":
    show_appendix_i()
