@echo off
echo ============================================================
echo   Maritime LOP & NOR Manager - Local Windows Build Script
echo ============================================================
python -m pip install --upgrade pip
pip install -r requirements.txt

echo [1/3] Building onedir app...
pyinstaller --clean --noconfirm MaritimeLOPManager.spec

echo [2/3] Building Portable single-file EXE...
pyinstaller --clean --noconfirm --onefile --windowed --name Maritime_LOP_Manager_Portable --icon assets\app_icon.ico --add-data "templates\Maritime_LOP_Blank_Forms_68_Final-v16.docx;templates" --add-data "assets\app_icon.ico;assets" --add-data "assets\app_icon.png;assets" --hidden-import docx --hidden-import lxml.etree --hidden-import lxml._elementpath --hidden-import win32com.client --hidden-import pythoncom app.py

echo [3/3] Building Windows Setup Installer (if Inno Setup 6 is installed)...
if exist "C:\Program Files (x86)\Inno Setup 6\ISCC.exe" (
    "C:\Program Files (x86)\Inno Setup 6\ISCC.exe" installer.iss
    echo Setup Installer created in: installer_output\Maritime_LOP_Manager_Setup_v1.0.exe
) else (
    echo Inno Setup 6 not found locally. Portable EXE is ready at: dist\Maritime_LOP_Manager_Portable.exe
)
pause
