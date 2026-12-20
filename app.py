# -*- coding: utf-8 -*-
"""
SURVEY·3D — App de escritorio para Windows (Minera Chinalco Perú S.A.)

Uso:
    python app.py                      → abre la app (ventana con interfaz futurista)
    python app.py --cli config.json    → procesa sin interfaz (automatización)
    python app.py --selftest [carpeta] → prueba completa con datos sintéticos (la usa GitHub Actions)
"""
import json
import os
import sys
import threading
import traceback
from pathlib import Path

# En el .exe "ventana" (sin consola) PyInstaller deja stdout/stderr en None: se redirigen para evitar errores.
if sys.stdout is None or sys.stderr is None:
    _nul = open(os.devnull, "w", encoding="utf-8")
    sys.stdout = sys.stdout or _nul
    sys.stderr = sys.stderr or _nul

APP_NOMBRE = "SURVEY·3D"
APP_TITULO = "SURVEY·3D · Validación de Desviación de Sondajes · Minera Chinalco Perú"


def ruta_recurso(rel):
    """Ruta a un recurso empaquetado (funciona en desarrollo y dentro del .exe de PyInstaller)."""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / rel


def carpeta_config():
    base = Path(os.environ.get("APPDATA", Path.home())) / "Survey3D"
    base.mkdir(parents=True, exist_ok=True)
    return base


# ============================================================================ API expuesta a la interfaz
class Api:
    """Métodos llamados desde JavaScript con window.pywebview.api.<metodo>(...)."""

    # IMPORTANTE: pywebview expone al JavaScript TODOS los atributos públicos de este objeto y los recorre
    # recursivamente. Guardar la ventana o los resultados (DataFrames) en atributos públicos bloquea la
    # inyección de window.pywebview.api (~60 s) y los botones quedan sin respuesta. Por eso van con "_".
    def __init__(self):
        self._window = None
        self._resultado = None
        self._procesando = False

    # ---------- utilidades
    def _js(self, fn, *args):
        if self._window is not None:
            try:
                self._window.evaluate_js(f"{fn}({','.join(json.dumps(a, ensure_ascii=False, default=str) for a in args)})")
            except Exception:
                pass

    def version(self):
        from survey3d.motor import VERSION
        return VERSION

    # ---------- configuración persistente
    def cargar_config(self):
        f = carpeta_config() / "config.json"
        try:
            return json.loads(f.read_text(encoding="utf-8")) if f.exists() else {}
        except Exception:
            return {}

    def guardar_config(self, cfg):
        try:
            (carpeta_config() / "config.json").write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception:
            pass
        return True

    # ---------- diálogos nativos de Windows
    def seleccionar(self, tipo):
        import webview
        FD = getattr(webview, "FileDialog", None)
        OPEN = FD.OPEN if FD else webview.OPEN_DIALOG
        FOLDER = FD.FOLDER if FD else webview.FOLDER_DIALOG
        tablas = ("Tablas (*.xlsx;*.xlsm;*.xls;*.csv)", "Todos los archivos (*.*)")
        if tipo in ("maestro", "collar", "programa"):
            r = self._window.create_file_dialog(OPEN, allow_multiple=False, file_types=tablas)
        elif tipo == "validacion_archivos":
            r = self._window.create_file_dialog(OPEN, allow_multiple=True,
                                               file_types=("Survey (*.csv;*.zip)", "Todos los archivos (*.*)"))
        elif tipo in ("validacion_carpeta", "salida"):
            r = self._window.create_file_dialog(FOLDER)
        else:
            r = None
        if not r:
            return []
        return [str(x) for x in (r if isinstance(r, (list, tuple)) else [r])]

    # ---------- proceso principal (en segundo plano para no congelar la ventana)
    def procesar(self, cfg):
        if self._procesando:
            return {"ok": False, "error": "Ya hay un proceso en curso."}
        self._procesando = True
        self.guardar_config(cfg)
        threading.Thread(target=self._procesar, args=(cfg,), daemon=True).start()
        return {"ok": True}

    def _procesar(self, cfg):
        from survey3d.motor import ejecutar_pipeline
        pasos = {"①": 2, "②": 2, "③": 3, "④": 4, "⑤": 5, "⑥": 5, "⑦": 5}

        def log(msg):
            msg = str(msg)
            if msg[:1] in pasos:
                self._js("ui.paso", pasos[msg[:1]])
            self._js("ui.log", msg)

        try:
            cfg = dict(cfg)
            cfg["validacion"] = [v for v in cfg.get("validacion", []) if v]
            r = ejecutar_pipeline(cfg, log=log)
            self._resultado = r
            k = json.loads(json.dumps(r["kpi"], default=float))
            entregables = [{"nombre": "Reporte gerencial (HTML)", "ruta": str(r["html"]), "tipo": "html"},
                           {"nombre": "Excel de auditoría (.xlsx)", "ruta": str(r["excel"]), "tipo": "xlsx"},
                           {"nombre": "compilado.csv", "ruta": str(r["compilado"]), "tipo": "csv"},
                           {"nombre": "Fichas DDH — PDF combinado", "ruta": str(r["contexto"]["pdf_dir"] / "Fichas_DDH_Todas.pdf"), "tipo": "pdf"},
                           {"nombre": "Carpeta duplicados/", "ruta": str(r["salida"] / "duplicados"), "tipo": "dir"},
                           {"nombre": "ZIP con todos los entregables", "ruta": str(r["zip"]), "tipo": "zip"}]
            res = r["resumen"][["Sondaje", "Estado"]].to_dict("records")
            self._js("ui.fin", {"kpi": k, "entregables": entregables, "sondajes": res, "salida": str(r["salida"])})
        except Exception as e:
            self._js("ui.log", "✖ " + str(e))
            self._js("ui.error", str(e), traceback.format_exc())
        finally:
            self._procesando = False

    def generar_pdf(self, sondaje):
        from survey3d.motor import generar_fichas_pdf
        if not self._resultado:
            return {"ok": False, "error": "Primero procesa los datos."}
        try:
            ruta = generar_fichas_pdf(self._resultado["contexto"], [sondaje])[0]
            self.abrir(str(ruta))
            return {"ok": True, "ruta": str(ruta)}
        except Exception as e:
            return {"ok": False, "error": str(e)}

    def abrir(self, ruta):
        """Abre un archivo o carpeta con la aplicación predeterminada de Windows."""
        try:
            if sys.platform.startswith("win"):
                os.startfile(ruta)  # noqa: S606
            else:
                import subprocess
                subprocess.Popen(["xdg-open" if sys.platform.startswith("linux") else "open", ruta])
            return True
        except Exception as e:
            return str(e)


# ============================================================================ interfaz
def construir_ui():
    from survey3d.motor import HUD_CSS, hud_html, HUD_MINI, VERSION
    html = ruta_recurso("ui/index.html").read_text(encoding="utf-8")
    # Los marcadores van como comentarios para que la plantilla se vea limpia si se abre sola en un navegador
    return (html.replace("/*__HUD_CSS__*/", HUD_CSS).replace("<!--__HUD_MINI__-->", HUD_MINI)
            .replace("<!--__HUD__-->", hud_html("SURVEY·3D", "MOTOR EN LÍNEA")).replace("__VERSION__", VERSION))


def main_gui():
    import webview
    api = Api()
    win = webview.create_window(APP_TITULO, html=construir_ui(), js_api=api, width=1500, height=940,
                                min_size=(1150, 720), background_color="#050B18")
    api._window = win
    webview.start(debug="--debug" in sys.argv)


# ============================================================================ CLI y auto-prueba
def main_cli(ruta_cfg):
    from survey3d.motor import ejecutar_pipeline
    cfg = json.loads(Path(ruta_cfg).read_text(encoding="utf-8"))
    r = ejecutar_pipeline(cfg)
    print(json.dumps(r["kpi"], default=float, indent=2))


def main_selftest(carpeta=None):
    """Genera datos sintéticos (maestro, collar, programa y un ZIP con CSV anidados) y corre todo el flujo."""
    import tempfile
    import zipfile
    import numpy as np
    import pandas as pd
    from survey3d.motor import ejecutar_pipeline

    base = Path(carpeta or tempfile.mkdtemp(prefix="survey3d_test_"))
    ent = base / "entrada"; ent.mkdir(parents=True, exist_ok=True)
    rng = np.random.default_rng(7)
    filas, collar, prog = [], [], []
    for k in range(1, 6):
        h = f"MR26{k:03d}-11"
        prof = 150 + 20 * k
        d = np.arange(0, prof + 1, 10.0)
        dip = -89.5 + np.cumsum(rng.normal(0.02, 0.15, len(d)))
        az = (40 * k + np.cumsum(rng.normal(0, 2, len(d)))) % 360
        for run, ruido in (("IN", 0.0), ("OUT", 0.05)):
            for di, dp, a in zip(d, dip, az):
                filas.append((f"{h}_{run}", di, round(dp + ruido, 2), round(a + ruido * 10, 2)))
        collar.append((h, 300000 + 120 * k, 8710000 + 90 * k, 4300 + k, prof))
        prog.append((h, -90.0, 0.0, prof))
    df = pd.DataFrame(filas, columns=["Hole ID", "Depth", "Dip", "Azimuth T"])
    (ent / "zipsrc" / "DDH" / "GRAFICOS").mkdir(parents=True, exist_ok=True)
    for h in df["Hole ID"].str[:10].unique():
        df[df["Hole ID"].str.startswith(h)].to_csv(ent / "zipsrc" / "DDH" / "GRAFICOS" / f"{h}_Survey_Final.csv", index=False)
    with zipfile.ZipFile(ent / "SURVEY_TEST.zip", "w") as z:
        for f in (ent / "zipsrc").rglob("*.csv"):
            z.write(f, f.relative_to(ent / "zipsrc"))
    df.head(30).to_csv(ent / "suelto_duplicado.csv", index=False)
    m = df[df["Hole ID"].str.endswith("_IN")].copy()
    m["Hole ID"] = m["Hole ID"].str.replace("_IN", "", regex=False)
    m.columns = ["HOLEID", "AT", "DIP", "AZIMUTH"]
    m.to_excel(ent / "maestro.xlsx", index=False)
    # Plan en el formato de la hoja DDH (DDHID, PLAT, ESTE, NORTE, ELEV, LENGTH, DIP, AZIMUTH), con fila vacía
    # arriba y plataformas aún sin DDHID asignado; incluye una hoja de cronograma que debe ignorarse.
    plan = pd.DataFrame([(c[0], f"EH-{40 + i}", c[1], c[2], c[3], p[3], p[1], p[2]) for i, (c, p) in enumerate(zip(collar, prog))]
                        + [(None, "EO-10", 300900, 8710900, 4400, 300, -90, 0), (None, "EP-11", 300960, 8710960, 4400, 220, -90, 0)],
                        columns=["DDHID", "PLAT", "ESTE", "NORTE", "ELEV", "LENGTH", "DIP", "AZIMUTH"])
    with pd.ExcelWriter(ent / "DDH_Avance_Plan_TEST.xlsx") as xw:
        plan.to_excel(xw, sheet_name="DDH", index=False, startrow=1)
        pd.DataFrame({"ISID": ["EH-40"], "LENGTH": [170], "Sondaje": ["MR26-001-11"]}).to_excel(xw, sheet_name="Noviembre", index=False, startrow=1)
    cfg = {"maestro": str(ent / "maestro.xlsx"), "collar": "", "programa": str(ent / "DDH_Avance_Plan_TEST.xlsx"),
           "validacion": [str(ent / "SURVEY_TEST.zip"), str(ent / "suelto_duplicado.csv")], "salida": str(base / "salida"),
           "operacion": "Tajo Abierto (Open Pit)", "vertical": True, "tolerancia": 1.0, "reporte_offline": True,
           "patron_hole": r"([A-Za-z]{2,4})[-_ ]?(\d{2})[-_ ]?(\d{2,3})[-_ ]?(\d{1,3})"}
    r = ejecutar_pipeline(cfg)
    esperado = [r["html"], r["excel"], r["compilado"], r["zip"], base / "salida" / "duplicados" / "registros_duplicados.csv"]
    faltan = [str(p) for p in esperado if not Path(p).exists()]
    assert not faltan, f"Faltan entregables: {faltan}"
    assert r["kpi"]["sondajes"] == 5, r["kpi"]
    assert r["kpi"]["prog_total"] == 5 and r["kpi"]["prog_con_survey"] == 5, r["kpi"]
    assert set(r["resumen"]["Plataforma"]) == {"EH-40", "EH-41", "EH-42", "EH-43", "EH-44"}
    assert r["kpi"]["dup_registros"] >= 30, r["kpi"]
    assert len(r["pdfs"]) == 5
    assert "Plotly" in Path(r["html"]).read_text(encoding="utf-8")[:4_000_000]
    ui = construir_ui()
    assert "INICIAR VALIDACIÓN" in ui and "__HUD" not in ui, "La interfaz no quedó empaquetada correctamente"
    (base / "SELFTEST_OK.txt").write_text(json.dumps(r["kpi"], default=float, indent=2))
    print("SELFTEST OK →", base)
    return 0


if __name__ == "__main__":
    if "--selftest" in sys.argv:
        i = sys.argv.index("--selftest")
        destino = sys.argv[i + 1] if len(sys.argv) > i + 1 else None
        try:
            sys.exit(main_selftest(destino))
        except Exception:
            err = traceback.format_exc()
            Path(destino or ".").mkdir(parents=True, exist_ok=True)
            (Path(destino or ".") / "SELFTEST_ERROR.txt").write_text(err)
            print(err)
            sys.exit(1)
    elif "--cli" in sys.argv:
        main_cli(sys.argv[sys.argv.index("--cli") + 1])
    else:
        main_gui()
