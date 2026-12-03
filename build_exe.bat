@echo off
rem QBR Deck Factory - one-click PyInstaller build for QBRDeckBuilder.exe
rem Run from the QBR_DeckFactory folder. Output: dist\QBRDeckBuilder.exe
cd /d "%~dp0"

pyinstaller --noconfirm --onefile --windowed --name QBRDeckBuilder ^
  --paths "%~dp0.." ^
  --hidden-import=pyodbc ^
  --collect-all pandas --collect-all openpyxl --collect-all pptx ^
  qbr_app.py

if errorlevel 1 (
  echo BUILD FAILED
  exit /b 1
)
echo.
echo Built: %~dp0dist\QBRDeckBuilder.exe
echo Note: the exe needs templates\Standard_ERM_Deck.pptx next to it only for deck builds.
