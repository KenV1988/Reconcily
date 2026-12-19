@echo off
rem Reconcily kaivitaja (Windows). Topeltklopsa sellel failil.
cd /d "%~dp0"
set "PY=python"
where py >nul 2>nul && set "PY=py -3"
if not exist ".venv\Scripts\python.exe" (
  echo Loon keskkonna, esimesel korral votab see mone minuti...
  %PY% -m venv .venv || goto viga
)
".venv\Scripts\python.exe" -m pip install -q --disable-pip-version-check -r requirements.txt || goto viga
echo Kaivitan... brauseris avaneb http://localhost:8501  (sulgemiseks pane see aken kinni)
".venv\Scripts\python.exe" -m streamlit run app.py
goto :eof
:viga
echo.
echo Paigaldus ebaonnestus. Kontrolli, et Python 3 on paigaldatud: https://www.python.org/downloads/
pause
