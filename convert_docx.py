import os
from docx2pdf import convert
from pathlib import Path

# Automatically use the folder this script is in
WATCH_DIR = Path(__file__).parent
OUTPUT_DIR = WATCH_DIR

def convert_all_docx():
    """Convert all DOCX files in WATCH_DIR to PDF"""
    
    # Ensure output directory exists
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    
    # Find all .docx files
    docx_files = list(Path(WATCH_DIR).glob("*.docx"))
    
    if not docx_files:
        print("❌ No .docx files found in folder")
        return
    
    print(f"📁 Found {len(docx_files)} file(s) to convert\n")
    
    for docx_path in docx_files:
        filename = docx_path.name
        name = docx_path.stem
        pdf_path = os.path.join(OUTPUT_DIR, f"{name}.pdf")
        
        try:
            print(f"📄 Converting: {filename}")
            convert(str(docx_path), pdf_path)
            print(f"✅ Saved: {pdf_path}")
            
            # Delete original file
            os.remove(docx_path)
            print(f"🗑️  Deleted: {filename}\n")
            
        except Exception as e:
            print(f"❌ Error converting {filename}: {e}\n")
    
    print("🎉 All conversions complete!")


if __name__ == "__main__":
    print(f"👀 Scanning folder: {WATCH_DIR}\n")
    convert_all_docx()
    input("\nPress Enter to exit...")