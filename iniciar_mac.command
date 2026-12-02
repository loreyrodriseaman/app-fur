#!/bin/bash
cd "$(dirname "$0")"
echo "Preparando la app FUR (la primera vez tarda unos minutos)..."
if [ ! -d .venv ]; then
  python3 -m venv .venv || { echo "Instale Python 3 desde https://www.python.org/downloads/"; read; exit 1; }
  .venv/bin/python -m pip install --upgrade pip
  .venv/bin/python -m pip install -r requirements.txt
fi
.venv/bin/python -m pip install -q -r requirements.txt
FUR_LOCAL=1 .venv/bin/python -m streamlit run app.py --server.address localhost
