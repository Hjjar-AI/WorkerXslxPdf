@echo off
REM Builds a Windows program from the scripts. Run on Windows, in this folder.
REM Result: dist\WorkerProfiles\WorkerProfiles.exe (window)  and  dist\WorkerProfiles\WorkerProfilesCLI.exe (command line)
chcp 65001 >nul
python -m pip install --upgrade pip
python -m pip install -r requirements.txt pyinstaller
if errorlevel 1 goto :fail

REM 1) the window (no black console)
python -m PyInstaller --noconfirm --clean --windowed --name WorkerProfiles ^
  --collect-all fpdf --collect-all uharfbuzz --collect-all tkinterdnd2 ^
  profiles_gui.py
if errorlevel 1 goto :fail

REM 2) the command-line tool, put into the same folder
python -m PyInstaller --noconfirm --name WorkerProfilesCLI ^
  --collect-all fpdf --collect-all uharfbuzz ^
  make_profiles.py
if errorlevel 1 goto :fail
xcopy /E /I /Y dist\WorkerProfilesCLI\* dist\WorkerProfiles\ >nul

REM the font + design next to the exe (style.css is also recreated automatically if missing)
xcopy /E /I /Y fonts dist\WorkerProfiles\fonts >nul
copy /Y style.css dist\WorkerProfiles\ >nul
REM settings.json only exists after the window has run once (it is not committed), so copy it only if present
if exist settings.json copy /Y settings.json dist\WorkerProfiles\ >nul

echo.
echo Done:  dist\WorkerProfiles\WorkerProfiles.exe
goto :eof
:fail
echo Build failed - see the messages above.
exit /b 1
