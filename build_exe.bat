@echo off
REM Builds dist\POSitemupdate.exe: one file with Python, all libraries and the
REM Chromium browser inside, so it runs on a PC with nothing installed.
REM Needs: pip install -r requirements.txt pyinstaller   and   playwright install chromium
setlocal
cd /d "%~dp0"

REM Find the Chromium revision this Playwright version uses.
for /f %%r in ('python -c "import json,os,playwright;p=os.path.join(os.path.dirname(playwright.__file__),'driver','package','browsers.json');print(next(b['revision'] for b in json.load(open(p))['browsers'] if b['name']=='chromium'))"') do set REV=%%r
set SRC=%LOCALAPPDATA%\ms-playwright\chromium-%REV%
if not exist "%SRC%\INSTALLATION_COMPLETE" (
    echo Chromium %REV% not found. Run: playwright install chromium
    exit /b 1
)

REM Stage only the browser the script needs.
if exist build\browsers rmdir /s /q build\browsers
mkdir build\browsers\ms-playwright
xcopy /e /i /q "%SRC%" "build\browsers\ms-playwright\chromium-%REV%" >nul || exit /b 1

pyinstaller --noconfirm --clean --onefile --windowed ^
    --name POSitemupdate ^
    --splash splash.png ^
    --collect-all playwright ^
    --add-data "build\browsers\ms-playwright;ms-playwright" ^
    POSitemupdate_Playwright.py || exit /b 1

echo.
echo Built dist\POSitemupdate.exe
