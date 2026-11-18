@echo off
setlocal
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  py -3.13 -m venv .venv
  if errorlevel 1 exit /b 1
)
set "PY=.venv\Scripts\python.exe"
"%PY%" -m pip install -r requirements-build.txt || exit /b 1
"%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /target:exe /platform:anycpu /r:System.Windows.Forms.dll /out:mdxlsx.exe packaging\Launcher.cs || exit /b 1
"%PY%" packaging\release.py resource || exit /b 1
"%PY%" -m PyInstaller --noconfirm --onefile --windowed --paths engine --icon assets/folio.ico --add-data "assets/folio.ico;assets" --version-file build\version.txt --add-data "VERSION;." --add-data "THIRD-PARTY-NOTICES.txt;." --add-data "skills/mdxlsx-desktop/SKILL.md;skills/mdxlsx-desktop" --add-data "mdxlsx.exe;." --name MD-to-Excel --distpath . --specpath . app.py || exit /b 1
"%PY%" packaging\release.py manifest
exit /b %errorlevel%
