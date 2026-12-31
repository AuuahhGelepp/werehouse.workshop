@echo off
cd /d "%~dp0"
where py >nul 2>nul && (set PY=py -3) || (set PY=python)
if not exist .venv\Scripts\python.exe (
  echo Menyiapkan aplikasi, hanya sekali...
  %PY% -m venv .venv || goto gagal
)
.venv\Scripts\python -m pip install -q --disable-pip-version-check -r requirements.txt || goto gagal
.venv\Scripts\python app.py
goto akhir
:gagal
echo.
echo Gagal menyiapkan. Pastikan Python 3.12 atau lebih baru terpasang dari python.org, dan komputer tersambung internet.
:akhir
pause
