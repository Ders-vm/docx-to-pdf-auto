🪶 DOCX → PDF Auto Converter


A lightweight utility that automatically converts all .docx files in its folder to .pdf format.
Just drop your Word documents into the folder, double-click the .bat file, and they’ll be converted automatically.
Original .docx files are deleted after successful conversion.

⚙️ Features

✅ Converts all .docx files in the same directory to .pdf
🗑️ Deletes originals after successful conversion
📁 Automatically detects its own folder (no path setup needed)
🖱️ One-click batch launcher for Windows
💼 Uses Microsoft Word’s export for accurate results

🧩 Requirements

You’ll need:

🐍 Python 3.8+

📦 The docx2pdf package
Install it by running:

pip install docx2pdf


💼 Microsoft Word (desktop version) installed on Windows.

⚠️ Without Word installed, the script will raise a comtypes.client or 'Word is not installed' error.

📂 Folder Layout
Convert Word/
│
├── watch_convert.py      # main converter script
├── convert.bat           # double-click launcher
└── README.md             # this file


convert.bat

@echo off
cd /d "%~dp0"
python watch_convert.py
pause


The cd /d "%~dp0" command ensures the script runs inside its own folder, so it can be moved or renamed freely.

▶️ How to Use

Unzip or clone the folder anywhere (e.g., Desktop).

Drop .docx files into the same folder.

Double-click convert.bat.

Watch the terminal window for conversion progress.

Example output:

👀 Scanning folder: C:\Users\Anders.LEVIATHAN\Desktop\Convert Word

📁 Found 3 file(s) to convert

📄 Converting: Report.docx
✅ Saved: Report.pdf
🗑️  Deleted: Report.docx

🎉 All conversions complete!

🧰 Notes

To keep your .docx files, comment out or remove this line in the script:

os.remove(docx_path)


Works only on Windows systems with Word installed.

For portability, you can package it into an .exe using auto-py-to-exe
.

🪙 License

Released under the MIT License — free for personal or commercial use.
Feel free to fork, modify, and share.