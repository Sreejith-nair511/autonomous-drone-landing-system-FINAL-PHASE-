import sys
import subprocess

try:
    from docx import Document
    from docx.shared import Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
except ImportError:
    print("Installing python-docx...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "python-docx"])
    from docx import Document
    from docx.shared import Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH

def fix_certificate_and_declaration():
    """Fix Certificate and Declaration to match Part A template"""
    
    print("="*80)
    print("FIXING CERTIFICATE AND DECLARATION FORMATS")
    print("="*80)
    
    doc = Document(r"c:\Users\sreej\Downloads\FOLDER\Final_phase_2_report_updated2_FIXED.docx")
    
    # Find Certificate section
    cert_index = None
    decl_index = None
    
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip().upper()
        if text == "CERTIFICATE" or "CERTIFICATE" in text and len(text) < 20:
            cert_index = i
            print(f"\n✓ Found CERTIFICATE at paragraph {i}")
        if text == "DECLARATION" or "DECLARATION" in text and len(text) < 20:
            decl_index = i
            print(f"✓ Found DECLARATION at paragraph {i}")
    
    if not cert_index or not decl_index:
        print("\n❌ Could not find Certificate or Declaration sections")
        return
    
    # Correct Certificate text (from Part A template)
    correct_cert = """CERTIFICATE

This is to certify that the project work entitled "Multi-Modal Periodic Energy-Based Navigation System for Autonomous Drone Homing", carried out by Mr. Jaijan S (1CD23AI045), Mr. Sreejith S (1CD23IS167), Mr. P L Vijaya Vitthal (1CD23EC100), and Mr. Karthik V P (1CD23EC072), bonafide students of Cambridge Institute of Technology, Bengaluru (an autonomous institution affiliated with Visvesvaraya Technological University, Belagavi), has been submitted in partial fulfillment of the requirements of the VII Semester Project Work (Course Code) for the award of the degree of Bachelor of Engineering in Information Science and Engineering during the academic year 2026–2027.

It is certified that all corrections/suggestions indicated for internal assessment have been incorporated. The contents of this thesis, in full or in parts, have not been submitted to any other Institute or University for the award of any Degree or Diploma. The project report has been approved, as it satisfies the academic requirements of Project Phase II (Code).


-----------------------------                                   ---------------------------
Signature of the Guide                                          Signature of the HOD


                                                                ---------------------------
                                                                Signature of the Director/Principal


Internal/External Viva

Name of the Examiners                                           Signature with date

1.

2.
"""
    
    # Correct Declaration text (from Part A template)
    correct_decl = """DECLARATION

We Mr. Jaijan S, Mr. Sreejith S, Mr. P L Vijaya Vitthal and Mr. Karthik V P bearing USN: 1CD23AI045, 1CD23IS167, 1CD23EC100 and 1CD23EC072 respectively, are students of VII semester, Information Science and Engineering, Cambridge Institute of Technology, Bengaluru hereby declare that the project entitled "Multi-Modal Periodic Energy-Based Navigation System for Autonomous Drone Homing" has been carried out by us and submitted in partial fulfillment of the course requirements Project work Phase-II [Code] of VII semester Bachelor of Engineering in Information Science and Engineering, Cambridge Institute of Technology, Bengaluru (an autonomous college under Visvesvaraya Technological University, Belagavi), during the academic year 2026-2027.

We also declare that, to the best of our knowledge and belief, the work reported here does not form part of any other report on the basis of which a degree or award was conferred on an earlier occasion on this by any other student.




Date:                                                           Mr. Jaijan S (1CD23AI045)
Place: Bengaluru                                                Mr. Sreejith S (1CD23IS167)
                                                                Mr. P L Vijaya Vitthal (1CD23EC100)
                                                                Mr. Karthik V P (1CD23EC072)
"""
    
    print("\n" + "="*80)
    print("REPLACING CERTIFICATE AND DECLARATION WITH CORRECT FORMAT")
    print("="*80)
    
    # Clear old Certificate content (next 15 paragraphs after certificate heading)
    if cert_index is not None:
        # Keep the heading, clear the content
        for i in range(cert_index + 1, min(cert_index + 20, decl_index)):
            if i < len(doc.paragraphs):
                p = doc.paragraphs[i]
                # Don't delete if it's the Declaration heading
                if "DECLARATION" not in p.text.upper():
                    p.clear()
        
        # Insert new certificate content after heading
        insert_idx = cert_index + 1
        lines = correct_cert.split('\n')[1:]  # Skip first line (CERTIFICATE heading)
        
        for line in lines:
            if insert_idx < len(doc.paragraphs):
                doc.paragraphs[insert_idx].text = line
                insert_idx += 1
        
        print("✓ Certificate section updated")
    
    # Clear old Declaration content
    if decl_index is not None:
        # Find next section after declaration (usually Acknowledgment)
        next_section = None
        for i in range(decl_index + 1, len(doc.paragraphs)):
            text = doc.paragraphs[i].text.strip().upper()
            if "ACKNOWLEDGEMENT" in text or "ACKNOWLEDGMENT" in text:
                next_section = i
                break
        
        if next_section is None:
            next_section = min(decl_index + 25, len(doc.paragraphs))
        
        # Clear content
        for i in range(decl_index + 1, next_section):
            if i < len(doc.paragraphs):
                p = doc.paragraphs[i]
                if "ACKNOWLEDGEMENT" not in p.text.upper() and "ACKNOWLEDGMENT" not in p.text.upper():
                    p.clear()
        
        # Insert new declaration content
        insert_idx = decl_index + 1
        lines = correct_decl.split('\n')[1:]  # Skip first line (DECLARATION heading)
        
        for line in lines:
            if insert_idx < len(doc.paragraphs):
                doc.paragraphs[insert_idx].text = line
                insert_idx += 1
        
        print("✓ Declaration section updated")
    
    # Save
    output_path = r"c:\Users\sreej\Downloads\FOLDER\Final_phase_2_report_updated2_FIXED.docx"
    doc.save(output_path)
    
    print("\n" + "="*80)
    print("✓✓✓ CERTIFICATE & DECLARATION FIXED! ✓✓✓")
    print("="*80)
    print("\nFile saved: Final_phase_2_report_updated2_FIXED.docx")
    print("\nBoth sections now match the Part A template format exactly!")

if __name__ == "__main__":
    fix_certificate_and_declaration()
