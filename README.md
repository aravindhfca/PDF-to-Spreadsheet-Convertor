
PDF → Excel Converter
Bank & Financial Statement Specialist
Version 2.0  |  Windows & macOS  |  Python-based Desktop Application


Overview
PDF to Excel Converter is a desktop application designed to extract tabular financial data from PDF files and save it as clean, structured Excel spreadsheets. It was built with bank statements and credit card statements in mind, handling both documents with visible table borders and the more common text-column layouts used by most banks.

The application runs entirely on your local machine. No data is sent to the internet.

Key Features

Feature	Description
Stream Extraction	Reads borderless, text-column PDFs — the format used by most bank and credit card statements.
Lattice Extraction	Reads PDFs with drawn/visible table borders for structured invoice or report-style documents.
Auto Mode	Tries both Stream and Lattice extraction, merges all results into a single output.
Batch Processing	Process a single file or an entire folder of PDFs in one click.
Password Support	Automatically tries a user-supplied password list to unlock encrypted PDFs.
Flexible Output	Save all tables to a single merged sheet, or each table to a separate named tab.
Custom Output Folder	Choose where Excel files are saved, or default to the same folder as each source PDF.
Live Progress Log	Real-time per-file status log with success (✔), warning (⚠), and error (✘) indicators.
Non-blocking UI	Conversion runs in a background thread — the interface stays responsive during batch jobs.

Extraction Modes Explained
Stream Mode (Recommended for Bank Statements)
Most banks and credit card providers generate PDFs where data is laid out as aligned text columns — with no actual table borders drawn in the document. Stream mode reads the whitespace spacing and column alignment to reconstruct the table. This is the default mode.

Use Stream mode for: HDFC, ICICI, SBI, Axis, HSBC, Amex, and most bank/CC statement PDFs.

Lattice Mode
Some documents — such as invoices, salary slips, or government forms — have visible grid lines drawn around each cell. Lattice mode detects these borders and uses them to identify table boundaries precisely.

Auto Mode
Runs both Stream and Lattice extraction on the same file and combines all tables found by either method. Useful when a PDF contains a mix of bordered and borderless sections.


Prerequisites
The following software must be installed before running the application. The launcher scripts (launch_windows.bat and launch_mac.sh) will install Python packages automatically, but Python and Java must be installed manually first.

Software	Version	Required For	Download
Python 3	3.8 or newer	Running the app	python.org/downloads
Java (JRE)	8 or newer	tabula-py PDF reading	java.com/en/download
pandas	Latest	Data handling	Auto-installed by launcher
tabula-py	Latest	PDF extraction	Auto-installed by launcher
openpyxl	Latest	Excel writing	Auto-installed by launcher
xlrd	Latest	Excel password file reading	Auto-installed by launcher

Important: When installing Python on Windows, tick the checkbox 'Add Python to PATH' on the first installer screen. Without this, the launcher will not be able to find Python.

How to Run
Step 1 — Folder Setup
Place all three files in the same folder on your computer:
•	pdf_to_excel_converter.py
•	launch_windows.bat  (Windows only)
•	launch_mac.sh  (Mac only)

Step 2 — First-Time Setup
Windows:
•	Double-click launch_windows.bat
•	The script will check for Python and Java, install all packages, and launch the app

macOS:
•	Open Terminal (press Cmd + Space, type Terminal, press Enter)
•	Drag the launch_mac.sh file into the Terminal window and press Enter
•	If you see a permissions error, first run:  chmod +x launch_mac.sh

After the first run, packages are already installed. Subsequent launches are faster.


Using the Application
Step	Action	Notes
1	Select Input	Choose a single PDF file, or a folder containing multiple PDFs.
2	Set Output Folder	Optional. If not set, Excel files are saved next to each source PDF.
3	Configure Passwords	Optional. Load a list from Excel (column A) or type passwords manually. Only needed for encrypted PDFs.
4	Choose Extraction Mode	Stream for bank statements. Lattice for bordered tables. Auto if unsure.
5	Choose Sheet Layout	Single sheet merges all tables. Separate tabs creates one tab per table/page found.
6	Click Convert All	Monitor progress in the log panel. A summary popup appears when the batch completes.

Recommended System Specifications

Component	Minimum	Recommended
Operating System	Windows 10 / macOS 11	Windows 11 / macOS 13 (Ventura) or newer
Processor	Intel/AMD dual-core 1.5 GHz	Quad-core 2.5 GHz or better
RAM	4 GB	8 GB or more (for large batch jobs)
Disk Space	500 MB free	1 GB free (for Python, Java, and outputs)
Python	Python 3.8	Python 3.11 or 3.12
Java	JRE 8	JRE 11 or 17 (LTS releases)
Display	1280 x 720	1920 x 1080 or higher
Internet	Required for setup only	Not required after first-time install

Processing speed depends on PDF size and complexity. A 50-page bank statement typically converts in under 10 seconds on recommended hardware.


Known Limitations
•	Scanned PDFs (photos of statements) are not supported. The PDF must contain real selectable text.
•	tabula-py (and therefore this app) requires Java to be installed on the machine — it cannot be bundled into a single executable without switching the extraction library.
•	Complex multi-column layouts or PDFs with merged cells may not extract perfectly. Manual cleanup in Excel may occasionally be needed.
•	Password-protected PDFs use trial-and-error — if the password list is long, processing may take a few extra seconds per file.

Tip: If a bank statement is not extracting correctly, try switching from Stream to Auto mode before troubleshooting further.

Troubleshooting
Problem	Solution
"Python not found" error	Reinstall Python and tick 'Add Python to PATH' during setup.
"Java not found" error	Install Java from java.com and restart your computer, then re-run the launcher.
No tables found in output	The PDF may be scanned (image-based). Try switching to Auto mode. If still empty, the PDF likely requires OCR software.
App window does not open	On Mac, run 'brew install python-tk' in Terminal. On Windows, reinstall Python with the tcl/tk option enabled.
Garbled or merged cell data	Switch extraction mode. Stream works better for most bank statements; Lattice works better for bordered grids.
Password not accepted	Verify the correct password is in your list. Some PDFs use owner passwords (print-only locks) that cannot be bypassed this way.

Files Included
File	Purpose
pdf_to_excel_converter.py	Main application. Run this with Python to launch the converter.
launch_windows.bat	Windows launcher. Installs prerequisites and starts the app.
launch_mac.sh	Mac/Linux launcher. Installs prerequisites and starts the app.
README.docx	This documentation file.

