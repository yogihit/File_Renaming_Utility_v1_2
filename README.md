# File Renaming Utility 1.2

Windows 11 desktop utility for exporting file lists, preparing new names, validating them, renaming files in place, and rolling back the last completed rename operation.

## Python baseline
- Python 3.14.7
- Tkinter
- openpyxl
- tkinterdnd2
- PyInstaller

## Version 1.2 workflow
- Mode 1 recursively scans one or more selected root folders.
- Export uses the Windows Save As dialog.
- Supported export formats are `.xlsx` and `.csv`.
- Excel/CSV columns are:
  - A: File Path
  - B: File Name, without extension
  - C: New File Name, without extension
  - D: Extension
- Column D is validated as protected extension data. If it is changed, the user can continue using the original extension or stop validation.
- Clean File Names operates on Column C only and creates a new cleaned file.
- Validation precedes rename. Preview opens in a separate resizable window with independent vertical and horizontal scrolling.
- Preview headers are sortable A-Z / Z-A.
- Rename transaction data supports Undo / Rollback.
- The main application uses the fixed 1200 x 820 design size when the display allows it, opens centered on the current display, and cannot be widened beyond its designed width.
- The About menu contains Version and Help. Version opens the About dialog. Help opens the bundled HTML user manual in the default browser.
- The About dialog contains the utility logo, version, and copyright.

## Help manual
The final approved editable User Manual is stored under `help_source\\File_Renaming_Utility_v1_2_User_Manual.docx`.
The runtime Help page is `docs\\manual.html`, with its screenshots under `docs\\images`.

## Build
Run `build_windows.bat` on Windows 11 with Python 3.14 installed.

The build creates:

`output\\File_Renaming_Utility.exe`

The build bundles the Help manual and its images into the EXE so About -> Help can open the manual in the default browser.
