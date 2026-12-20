@echo off
REM Ejecuta SURVEY·3D desde el código fuente (sin compilar)
cd /d "%~dp0"
if not exist .venv ( py -3.11 -m venv .venv || python -m venv .venv )
call .venv\Scripts\activate.bat
pip install -q -r requirements.txt
python app.py
