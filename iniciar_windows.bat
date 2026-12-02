@echo off
cd /d "%~dp0"
echo Preparando la app FUR (la primera vez tarda unos minutos)...
where py >nul 2>nul && (set PY=py) || (set PY=python)
if not exist .venv (
  %PY% -m venv .venv || (echo No se encontro Python. Instale Python 3 desde https://www.python.org/downloads/ marcando "Add Python to PATH". & pause & exit /b)
  .venv\Scripts\python -m pip install --upgrade pip
  .venv\Scripts\python -m pip install -r requirements.txt
)
rem Instala lo que falte (por ejemplo, despues de una actualizacion de la app)
.venv\Scripts\python -m pip install -q -r requirements.txt
if not exist "%USERPROFILE%\.streamlit\credentials.toml" (
  mkdir "%USERPROFILE%\.streamlit" 2>nul
  > "%USERPROFILE%\.streamlit\credentials.toml" echo [general]
  >> "%USERPROFILE%\.streamlit\credentials.toml" echo email = ""
)
set FUR_LOCAL=1
.venv\Scripts\python -m streamlit run app.py --server.address localhost
pause
