@echo off
rem Builds "InkFolio.html" and "InkFolio Setup.exe" in the folder above this one.
rem Needs Python with: pip install pyinstaller pywebview
rem Close InkFolio first. Change the version in folio_app.py, installer\setup_app.py and both
rem installer\version_*.txt files before building a new version.
setlocal
cd /d "%~dp0"
set SRC=%~dp0
set OUT=%~dp0..

echo 1. The page (InkFolio.html)
powershell -NoProfile -ExecutionPolicy Bypass -File "%SRC%build.ps1" || goto :failed

echo 2. The app
python -m PyInstaller --noconfirm --clean --log-level WARN --windowed --name "InkFolio" ^
  --icon "%SRC%icon.ico" --version-file "%SRC%installer\version_app.txt" ^
  --add-data "%OUT%\InkFolio.html;." --add-data "%SRC%icon.ico;." --add-data "%SRC%pdf_doc.ico;." ^
  --distpath "%SRC%build\dist" --workpath "%SRC%build\work" --specpath "%SRC%build" "%SRC%folio_app.py" || goto :failed

echo 3. Packing the app into Setup
if exist "%SRC%payload.zip" del "%SRC%payload.zip"
powershell -NoProfile -Command "Compress-Archive -Path '%SRC%build\dist\InkFolio\*' -DestinationPath '%SRC%payload.zip'" || goto :failed

echo 4. Setup
python -m PyInstaller --noconfirm --clean --log-level WARN --onefile --windowed --name "InkFolio Setup" ^
  --icon "%SRC%icon.ico" --version-file "%SRC%installer\version_setup.txt" ^
  --add-data "%SRC%payload.zip;." --add-data "%SRC%icon.ico;." --add-data "%SRC%installer\setup_logo.png;." ^
  --distpath "%SRC%build\dist" --workpath "%SRC%build\work-setup" --specpath "%SRC%build" "%SRC%installer\setup_app.py" || goto :failed
copy /y "%SRC%build\dist\InkFolio Setup.exe" "%OUT%\InkFolio Setup.exe" >nul || goto :failed
del "%SRC%payload.zip"
echo.
echo Done: "%OUT%\InkFolio Setup.exe"
exit /b 0

:failed
echo.
echo The build stopped because of the error above.
exit /b 1
