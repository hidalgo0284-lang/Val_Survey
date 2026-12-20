@echo off
REM ============================================================
REM  SURVEY·3D - Compilación local del ejecutable para Windows
REM  Requisitos: Python 3.11 (64 bits) instalado y en el PATH
REM  Resultado : dist\Survey3D\Survey3D.exe  y  Survey3D-win64.zip
REM ============================================================
setlocal
cd /d "%~dp0"
if not exist .venv (
  echo [1/4] Creando entorno virtual...
  py -3.11 -m venv .venv || python -m venv .venv || goto :error
)
call .venv\Scripts\activate.bat || goto :error
echo [2/4] Instalando dependencias...
python -m pip install --upgrade pip >nul
pip install -r requirements-build.txt || goto :error
echo [3/4] Compilando con PyInstaller...
pyinstaller --noconfirm --clean Survey3D.spec || goto :error
echo [4/4] Auto-prueba del ejecutable...
if exist selftest_out rmdir /s /q selftest_out
start /wait "" dist\Survey3D\Survey3D.exe --selftest "%cd%\selftest_out"
if not exist selftest_out\SELFTEST_OK.txt (
  echo La auto-prueba fallo. Revisa selftest_out\SELFTEST_ERROR.txt
  goto :error
)
powershell -NoProfile -Command "Compress-Archive -Path dist\Survey3D\* -DestinationPath Survey3D-win64.zip -Force"
echo.
echo  LISTO:  dist\Survey3D\Survey3D.exe   y   Survey3D-win64.zip
goto :eof
:error
echo.
echo  ERROR durante la compilacion.
exit /b 1
