import os
from pathlib import Path
from docx2pdf import convert as docx_convert
import comtypes.client

# Automatically use the folder this script is in
WATCH_DIR = Path(__file__).parent
OUTPUT_DIR = WATCH_DIR
DONE_DIR = WATCH_DIR / "done"

def convert_pptx_to_pdf(pptx_path, pdf_path):
    """Convert a PPTX file to PDF using PowerPoint"""
    powerpoint = comtypes.client.CreateObject("PowerPoint.Application")
    powerpoint.Visible = 1

    presentation = powerpoint.Presentations.Open(str(pptx_path), WithWindow=False)
    presentation.SaveAs(str(pdf_path), 32)  # 32 = PDF format
    presentation.Close()

    powerpoint.Quit()

def convert_all_files():
    """Convert DOCX and PPTX files to PDF and move originals to 'done'"""

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    os.makedirs(DONE_DIR, exist_ok=True)

    docx_files = list(WATCH_DIR.glob("*.docx"))
    pptx_files = list(WATCH_DIR.glob("*.pptx"))

    if not docx_files and not pptx_files:
        print("❌ No .docx or .pptx files found")
        return

    print(f"📁 Found {len(docx_files)} DOCX and {len(pptx_files)} PPTX file(s)\n")

    # ---- DOCX ----
    for docx_path in docx_files:
        pdf_path = OUTPUT_DIR / f"{docx_path.stem}.pdf"
        done_path = DONE_DIR / docx_path.name

        try:
            print(f"📄 Converting DOCX: {docx_path.name}")
            docx_convert(str(docx_path), str(pdf_path))
            docx_path.replace(done_path)
            print(f"✅ Saved: {pdf_path}")
            print(f"📦 Moved original to: {done_path}\n")

        except Exception as e:
            print(f"❌ DOCX error ({docx_path.name}): {e}\n")

    # ---- PPTX ----
    for pptx_path in pptx_files:
        pdf_path = OUTPUT_DIR / f"{pptx_path.stem}.pdf"
        done_path = DONE_DIR / pptx_path.name

        try:
            print(f"📊 Converting PPTX: {pptx_path.name}")
            convert_pptx_to_pdf(pptx_path, pdf_path)
            pptx_path.replace(done_path)
            print(f"✅ Saved: {pdf_path}")
            print(f"📦 Moved original to: {done_path}\n")

        except Exception as e:
            print(f"❌ PPTX error ({pptx_path.name}): {e}\n")

    print("🎉 All conversions complete!")

if __name__ == "__main__":
    print(f"👀 Scanning folder: {WATCH_DIR}\n")
    convert_all_files()
    input("\nPress Enter to exit...")
