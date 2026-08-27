@echo off
setlocal
cd /d "%~dp0"

echo ================================================
echo File Renaming Utility 1.2 - Windows Build
echo ================================================
echo.

if not exist .venv (
    py -3.14 -m venv .venv
    if errorlevel 1 (
        echo Could not create the Python 3.14 virtual environment.
        exit /b 1
    )
)

call .venv\Scripts\activate.bat
python --version
python -m pip install --upgrade pip
python -m pip install -r requirements.txt

rmdir /s /q build 2>nul
rmdir /s /q dist 2>nul

python -m PyInstaller --noconfirm --clean --onefile --windowed ^
    --name File_Renaming_Utility ^
    --icon "assets\File_Renaming_Utility.ico" ^
    --version-file "version_info.txt" ^
    --additional-hooks-dir "." ^
    --add-data "assets\File_Renaming_Utility-Logo.png;assets" ^
    --add-data "assets\File_Renaming_Utility.ico;assets" ^
    --add-data "docs;docs" ^
    main.py

if errorlevel 1 (
    echo.
    echo Build failed.
    exit /b 1
)

mkdir output 2>nul
copy /y dist\File_Renaming_Utility.exe output\File_Renaming_Utility.exe
if errorlevel 1 exit /b 1

echo.
echo ================================================
echo Build complete:
echo %CD%\output\File_Renaming_Utility.exe
echo ================================================
endlocal
