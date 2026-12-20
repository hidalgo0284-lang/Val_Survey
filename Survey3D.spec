# -*- mode: python ; coding: utf-8 -*-
# Compilación:  pyinstaller --noconfirm Survey3D.spec   →  dist\Survey3D\Survey3D.exe
from PyInstaller.utils.hooks import collect_all

datas = [("ui/index.html", "ui"),
         ("survey3d/vendor/chart.umd.min.js", "survey3d/vendor"),
         ("survey3d/vendor/plotly.min.js", "survey3d/vendor"),
         ("survey3d/vendor/LICENSE-chartjs.txt", "survey3d/vendor"),
         ("survey3d/vendor/LICENSE-plotly.txt", "survey3d/vendor"),
         ("assets/survey3d.ico", "assets")]
binaries, hiddenimports = [], ["openpyxl", "xlrd", "matplotlib.backends.backend_agg", "matplotlib.backends.backend_pdf"]
for pkg in ("webview",):
    d, b, h = collect_all(pkg)
    datas += d; binaries += b; hiddenimports += h

a = Analysis(["app.py"], pathex=["."], binaries=binaries, datas=datas, hiddenimports=hiddenimports,
             excludes=["tkinter", "PyQt5", "PyQt6", "PySide2", "PySide6", "IPython", "jupyter", "notebook", "pytest"],
             noarchive=False)
pyz = PYZ(a.pure)
exe = EXE(pyz, a.scripts, [], exclude_binaries=True, name="Survey3D", icon="assets/survey3d.ico",
          console=False, upx=False, version=None)
coll = COLLECT(exe, a.binaries, a.datas, strip=False, upx=False, name="Survey3D")
