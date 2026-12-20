# %% [markdown]
# # Validador QA/QC de Survey de Sondajes — Programado vs. Ejecutado
# **Compilación masiva (.csv / .zip recursivo) · Duplicados · Validación vs. Maestro y Programa · Desurvey 3D (Minimum Curvature) · Reporte gerencial HTML · Fichas PDF por DDH · Excel de auditoría**
#
# **Cómo usarlo**
# 1. Ejecuta la **Celda 1** (instala librerías).
# 2. (Opcional) La **Celda 2** sube archivos desde tu PC en bloque. También puedes usar el botón **⬆ Subir desde PC** de cada Browse. Para ZIP grandes (>50 MB) es más rápido copiarlos a Google Drive y elegirlos con **📂 Browse**.
# 3. Ejecuta la **Celda 3**: aparece el panel con los 5 *Browse* y los parámetros operativos. Pulsa **▶ PROCESAR**.
#
# **Formato del Plan de sondajes** (p. ej. `DDH_Avance_Plan_MREDP_2026_v5.xlsx`, hoja **DDH**: DDHID, PLAT, ESTE, NORTE, ELEV, LENGTH, DIP, AZIMUTH): sirve como **Programa y Collar** a la vez. El Maestro de survey y el Collar son opcionales.

# %% Celda 1 — Instalación de dependencias
import subprocess, sys
def _pip(*pk):
    subprocess.run([sys.executable, "-m", "pip", "install", "-q", *pk], check=False)
try:
    import openpyxl, xlrd, matplotlib  # noqa
except Exception:
    _pip("openpyxl", "xlrd", "matplotlib")
print("✔ Dependencias listas")

# %% Celda 2 — (Opcional) Subir archivos desde tu PC a /content/entrada
SUBIR_DESDE_PC = False   # ← cambia a True y ejecuta esta celda para abrir el selector de archivos del navegador
if SUBIR_DESDE_PC:
    import os, shutil
    from google.colab import files
    os.makedirs("/content/entrada", exist_ok=True)
    _up = files.upload()
    for _n in _up:
        shutil.move(_n, os.path.join("/content/entrada", _n))
    print("✔ Archivos guardados en /content/entrada:", list(_up))

# %% Celda 3 — Motor de procesamiento + Interfaz
# ==============================================================================================
#  MOTOR (idéntico a survey3d/motor.py del repositorio SURVEY·3D; también puede llamarse con ejecutar_pipeline(config))
# ==============================================================================================
import os, re, io, json, math, shutil, zipfile, hashlib, unicodedata, datetime, traceback, warnings
from pathlib import Path
import numpy as np
import pandas as pd
warnings.filterwarnings("ignore")

VERSION = "1.1.0"

# ---------------------------------------------------------------- utilidades de texto / columnas
def _norm(s):
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]", "", s.lower())

ALIAS = {
    "hole":  ["holeid", "ddhid", "iddelhoyo", "idhoyo", "sondaje", "idsondaje", "nombresondaje", "nombredelsondaje",
              "ddh", "bhid", "hole", "holename", "pozo", "taladro", "dhid", "hole_id"],
    "depth": ["depth", "profundidad", "measureddepth", "md", "prof", "at", "distance", "distancia", "from"],
    "dip":   ["dip", "inclinacion", "inclination", "buzamiento", "dipdeg"],
    "az":    ["azimutht", "azimuthtrue", "azimutreal", "rejillaazimut", "azimuthcorrected", "azimuthgrid",
              "azimuth", "azimut", "az", "azimutbruto", "azimuthraw"],
}
ALIAS_PROG = {
    "hole":  ALIAS["hole"],
    "plat":  ["plat", "plataforma", "platform", "pad", "isid"],
    "dip":   ["dipprogramado", "dipprog", "dipplan", "dipplaneado", "inclinacionprogramada", "dip"],
    "az":    ["azimuthprogramado", "azimutprogramado", "azprog", "azimuthprog", "azimutprog", "azplan",
              "azimuthplan", "azimuth", "azimut", "az"],
    "depth": ["profundidadprogramada", "profprogramada", "depthprog", "profprog", "longitudprogramada",
              "profundidad", "depth", "length", "longitud", "maxdepth", "prof", "eoh"],
}
ALIAS_COLLAR = {
    "hole":  ALIAS["hole"],
    "x":     ["easting", "east", "este", "x", "coordx", "xcollar", "locationx", "e"],
    "y":     ["northing", "north", "norte", "y", "coordy", "ycollar", "locationy", "n"],
    "z":     ["elevation", "elevacion", "elev", "cota", "z", "rl", "coordz", "zcollar", "locationz"],
    "maxd":  ["maxdepth", "profundidadmaxima", "profmax", "profundidad", "depth", "length", "longitud",
              "totaldepth", "eoh", "prof", "profundidadfinal"],
}

def _match_cols(cols, alias_map, required=("hole",)):
    """Devuelve {clave: nombre_columna}. Primero coincidencia exacta, luego 'contiene' (>=3 letras)."""
    ncols = {c: _norm(c) for c in cols}
    out, used = {}, set()
    for key, cands in alias_map.items():
        found = None
        for cand in cands:                          # exacta
            for c, n in ncols.items():
                if c not in used and n == _norm(cand):
                    found = c; break
            if found: break
        if not found:
            for cand in cands:                      # contiene
                nc = _norm(cand)
                if len(nc) < 3: continue
                for c, n in ncols.items():
                    if c not in used and nc in n:
                        found = c; break
                if found: break
        if found:
            out[key] = found; used.add(found)
    if all(k in out for k in required):
        return out
    return None

def leer_csv_flexible(path, nrows=None):
    for enc in ("utf-8-sig", "latin-1"):
        for sep in (",", ";", "\t"):
            try:
                df = pd.read_csv(path, sep=sep, encoding=enc, nrows=nrows, skipinitialspace=True,
                                 engine="python", on_bad_lines="skip")
                if df.shape[1] >= 3:
                    df.columns = [str(c).strip() for c in df.columns]
                    return df
            except Exception:
                continue
    return None

def _ids_validos(serie):
    """Limpia IDs de sondaje y marca como no válidos los vacíos (p. ej. plataformas aún sin DDHID asignado)."""
    s = pd.Series([("" if (v is None or (not isinstance(v, str) and pd.isna(v))) else str(v).strip()) for v in serie],
                  index=serie.index, dtype=object)
    return s, ~s.str.lower().isin(["", "nan", "none", "nat", "-", "0"])

def leer_tabla(path, alias_map, required, hojas_pref=()):
    """Lee .csv/.xlsx/.xlsm/.xls buscando la hoja y la fila de encabezado que contengan las columnas requeridas.
    hojas_pref: palabras clave para priorizar hojas por nombre (p. ej. ("collar",) o ("ddh", "programa", "plan"))."""
    path = str(path); ext = Path(path).suffix.lower()
    if ext == ".csv":
        df = leer_csv_flexible(path)
        if df is None: raise ValueError(f"No se pudo leer {path}")
        m = _match_cols(df.columns, alias_map, required)
        if m: return df, m
        # encabezado no está en la primera fila
        raw = pd.read_csv(path, header=None, sep=None, engine="python", encoding="latin-1")
        frames = {"csv": raw}
    else:
        engine = "xlrd" if ext == ".xls" else "openpyxl"
        frames = pd.read_excel(path, sheet_name=None, header=None, engine=engine)
    def _prio(nombre):
        n = _norm(nombre)
        for i, k in enumerate(hojas_pref):
            if _norm(k) in n: return i
        return len(hojas_pref)
    for sh, raw in sorted(frames.items(), key=lambda kv: _prio(kv[0])):
        for r in range(min(15, len(raw))):
            hdr = [str(v).strip() for v in raw.iloc[r].tolist()]
            m = _match_cols(hdr, alias_map, required)
            if m:
                df = raw.iloc[r + 1:].copy(); df.columns = hdr
                df = df.loc[:, [c for c in df.columns if c and c != "nan"]]
                df = df.reset_index(drop=True); df.attrs["hoja"] = sh
                return df, m
    raise ValueError(f"No se encontraron columnas requeridas {required} en {Path(path).name}")

# ---------------------------------------------------------------- normalización del ID de sondaje
def normalizar_hole(raw, patron):
    s = str(raw).strip()
    if patron:
        m = re.search(patron, s, flags=re.I)
        if m:
            g = m.groups()
            if len(g) == 4:
                return f"{g[0].upper()}{g[1]}{int(g[2]):03d}-{g[3]}"
            return m.group(0).upper()
    s = re.sub(r"(?i)^(ms|cs|gs)_", "", s)
    s = re.sub(r"(?i)[_-](in|out)$", "", s)
    s = re.sub(r"(?i)[ _-]*(final|control+|standardrep|basicrep|survey).*$", "", s)
    return s.upper().strip(" _-")

def detectar_corrida(raw):
    s = str(raw).upper()
    if re.search(r"[_-]IN$", s): return "IN"
    if re.search(r"[_-]OUT$", s): return "OUT"
    return ""

def detectar_etapa(*textos):
    t = " ".join(str(x) for x in textos).upper()
    return "CONTROL" if "CONTROL" in t else "FINAL"

def detectar_fuente(nombre):
    n = nombre.lower()
    if "survey_final" in n or "surveyfinal" in n: return "PROCESADO"
    if "standardrep" in n: return "STANDARDREP"
    if "basicrep" in n: return "BASICREP"
    return "GENERICO"

PRIORIDAD_FUENTE = {"PROCESADO": 0, "STANDARDREP": 1, "GENERICO": 2, "BASICREP": 3}

def _md5(path):
    h = hashlib.md5()
    with open(path, "rb") as f:
        for ch in iter(lambda: f.read(1 << 20), b""): h.update(ch)
    return h.hexdigest()

# ---------------------------------------------------------------- extracción recursiva
def extraer_recursivo(entradas, destino, log):
    """Devuelve lista de dicts {ruta, origen} con TODOS los .csv encontrados (sueltos, en ZIP y en ZIP anidados)."""
    destino = Path(destino); destino.mkdir(parents=True, exist_ok=True)
    csvs, cont = [], [0]

    def _zip(zpath, origen, nivel):
        cont[0] += 1
        out = destino / f"z{cont[0]:04d}_{re.sub(r'[^A-Za-z0-9._-]', '_', Path(zpath).stem)[:40]}"
        try:
            with zipfile.ZipFile(zpath) as zf:
                for info in zf.infolist():
                    if info.is_dir(): continue
                    name = info.filename.replace("\\", "/")
                    low = name.lower()
                    if not (low.endswith(".csv") or low.endswith(".zip")): continue
                    parts = [p for p in name.split("/") if p not in ("", ".", "..")]   # anti zip-slip
                    tgt = out.joinpath(*parts)
                    tgt.parent.mkdir(parents=True, exist_ok=True)
                    with zf.open(info) as src, open(tgt, "wb") as dst:
                        shutil.copyfileobj(src, dst)
                    ruta_logica = f"{origen}/{'/'.join(parts)}"
                    if low.endswith(".zip"):
                        _zip(tgt, ruta_logica, nivel + 1)
                    else:
                        csvs.append({"ruta": str(tgt), "origen": ruta_logica})
        except zipfile.BadZipFile:
            log(f"⚠ ZIP dañado u omitido: {origen}")

    for e in entradas:
        p = Path(e)
        if p.is_dir():
            for q in sorted(p.rglob("*")):
                if q.suffix.lower() == ".csv": csvs.append({"ruta": str(q), "origen": str(q)})
                elif q.suffix.lower() == ".zip": _zip(q, q.name, 0)
        elif p.suffix.lower() == ".zip":
            _zip(p, p.name, 0)
        elif p.suffix.lower() == ".csv":
            csvs.append({"ruta": str(p), "origen": p.name})
        else:
            log(f"⚠ Formato no soportado, se omite: {p.name}")
    return csvs

# ---------------------------------------------------------------- lectura de un CSV de survey
def leer_csv_survey(item, patron):
    ruta, origen = item["ruta"], item["origen"]
    head = leer_csv_flexible(ruta, nrows=5)
    if head is None: return None, "No legible"
    m = _match_cols(head.columns, ALIAS, required=("hole", "depth", "dip", "az"))
    if not m: return None, "Sin columnas Hole/Depth/Dip/Azimuth (archivo crudo del instrumento u otro formato)"
    df = leer_csv_flexible(ruta)
    hora_cols = [c for c in df.columns if _norm(c) in ("fecha", "recorddate", "date")]
    time_cols = [c for c in df.columns if _norm(c) in ("hora", "recordtime", "time")]
    out = pd.DataFrame({
        "Hole ID": df[m["hole"]].astype(str).str.strip(),
        "Depth":   pd.to_numeric(df[m["depth"]], errors="coerce"),
        "Dip":     pd.to_numeric(df[m["dip"]], errors="coerce"),
        "Azimuth": pd.to_numeric(df[m["az"]], errors="coerce"),
    })
    nombre = Path(origen).name
    out["Hole_ID_Norm"] = out["Hole ID"].map(lambda s: normalizar_hole(s, patron))
    out["Corrida"] = out["Hole ID"].map(detectar_corrida)
    # archivos crudos con dos lecturas por profundidad (bajada/subida): asignar IN/OUT por orden temporal
    if (out["Corrida"] == "").all() and out["Depth"].duplicated().any():
        orden = pd.Series(range(len(out)), index=out.index)
        if hora_cols and time_cols:
            ts = pd.to_datetime(df[hora_cols[0]].astype(str) + " " + df[time_cols[0]].astype(str),
                                dayfirst=True, errors="coerce")
            if ts.notna().all(): orden = ts
        rk = out.assign(_o=orden).groupby("Depth")["_o"].rank(method="first")
        out["Corrida"] = np.where(rk == 1, "IN", np.where(rk == 2, "OUT", "R" + rk.astype(int).astype(str)))
    out["Etapa"] = [detectar_etapa(h, nombre, Path(origen).parent.name) for h in out["Hole ID"]]
    out["Tipo_Fuente"] = detectar_fuente(nombre)
    out["Archivo"] = nombre
    out["Ruta_Origen"] = origen
    nulos = out[["Depth", "Dip", "Azimuth"]].isna().any(axis=1)
    return (out, nulos.sum()), None

# ---------------------------------------------------------------- matemática direccional
def wrap180(a):
    return (np.asarray(a, float) + 180.0) % 360.0 - 180.0

def circmean_deg(a):
    a = np.radians(np.asarray(a, float)); a = a[~np.isnan(a)]
    if len(a) == 0: return np.nan
    return float(np.degrees(np.arctan2(np.sin(a).mean(), np.cos(a).mean())) % 360)

def min_curvature(md, dip, az, x0, y0, z0, prof_final=None):
    """Minimum Curvature. Dip negativo = hacia abajo (−90 = vertical descendente). Devuelve DataFrame MD,X,Y,Z,DLS."""
    md = np.asarray(md, float); dip = np.asarray(dip, float); az = np.asarray(az, float)
    ok = ~(np.isnan(md) | np.isnan(dip) | np.isnan(az))
    md, dip, az = md[ok], dip[ok], az[ok]
    if len(md) == 0:
        return pd.DataFrame(columns=["MD", "X", "Y", "Z", "DLS_30m"])
    o = np.argsort(md); md, dip, az = md[o], dip[o], az[o]
    if md[0] > 0:
        md = np.r_[0.0, md]; dip = np.r_[dip[0], dip]; az = np.r_[az[0], az]
    if prof_final is not None and not np.isnan(prof_final) and prof_final > md[-1] + 1e-6:
        md = np.r_[md, prof_final]; dip = np.r_[dip, dip[-1]]; az = np.r_[az, az[-1]]
    I = np.radians(90.0 + dip); A = np.radians(az)
    X, Y, Z, D = [x0], [y0], [z0], [0.0]
    for i in range(1, len(md)):
        dmd = md[i] - md[i - 1]
        cb = np.cos(I[i] - I[i-1]) - np.sin(I[i-1]) * np.sin(I[i]) * (1 - np.cos(A[i] - A[i-1]))
        b = np.arccos(np.clip(cb, -1, 1))
        rf = 1.0 if b < 1e-9 else 2.0 / b * np.tan(b / 2.0)
        dN = dmd / 2 * (np.sin(I[i-1]) * np.cos(A[i-1]) + np.sin(I[i]) * np.cos(A[i])) * rf
        dE = dmd / 2 * (np.sin(I[i-1]) * np.sin(A[i-1]) + np.sin(I[i]) * np.sin(A[i])) * rf
        dV = dmd / 2 * (np.cos(I[i-1]) + np.cos(I[i])) * rf
        X.append(X[-1] + dE); Y.append(Y[-1] + dN); Z.append(Z[-1] - dV)
        D.append(np.degrees(b) * 30.0 / dmd if dmd > 0 else 0.0)
    return pd.DataFrame({"MD": md, "X": X, "Y": Y, "Z": Z, "DLS_30m": D, "Dip": dip, "Azimuth": az})

def interp_traza(tr, mds):
    return np.c_[np.interp(mds, tr.MD, tr.X), np.interp(mds, tr.MD, tr.Y), np.interp(mds, tr.MD, tr.Z)]

# ==============================================================================================
#  PIPELINE PRINCIPAL
# ==============================================================================================
def ejecutar_pipeline(cfg, log=print):
    t0 = datetime.datetime.now()
    out = Path(cfg["salida"]); out.mkdir(parents=True, exist_ok=True)
    dup_dir = out / "duplicados"; dup_dir.mkdir(exist_ok=True)
    pdf_dir = out / "fichas_pdf"; pdf_dir.mkdir(exist_ok=True)
    tmp = out / "_tmp_extraccion"
    if tmp.exists(): shutil.rmtree(tmp)
    patron = cfg.get("patron_hole") or None
    vertical = bool(cfg.get("vertical"))
    tol = float(cfg.get("tolerancia", 1.0))
    tol_m_dip, tol_m_az = float(cfg.get("tol_maestro_dip", 0.05)), float(cfg.get("tol_maestro_az", 0.5))
    modo = cfg.get("modo_ejecutado", "PROMEDIO")
    etapa_pref = cfg.get("etapa_preferida", "FINAL")
    clave_dup = cfg.get("clave_duplicados", "LITERAL")

    # ---------- 1. extracción recursiva
    log("① Extrayendo .csv de archivos sueltos y .zip (recursivo, incluye ZIP anidados)…")
    items = extraer_recursivo(cfg["validacion"], tmp, log)
    log(f"   {len(items)} archivos .csv encontrados")

    # ---------- 2. lectura y compilación
    frames, reg_arch = [], []
    for it in items:
        res, err = leer_csv_survey(it, patron)
        if err:
            reg_arch.append({"Archivo": Path(it["origen"]).name, "Ruta_Origen": it["origen"], "Estado": "OMITIDO",
                             "Motivo": err, "Registros": 0})
            continue
        df, nnul = res
        df = df.dropna(subset=["Depth", "Dip", "Azimuth"])
        it["md5"] = _md5(it["ruta"]); it["survey"] = True
        reg_arch.append({"Archivo": Path(it["origen"]).name, "Ruta_Origen": it["origen"], "Estado": "COMPILADO",
                         "Motivo": f"{nnul} filas sin valor descartadas" if nnul else "", "Registros": len(df),
                         "MD5": it["md5"]})
        frames.append(df)
    if not frames:
        raise RuntimeError("Ningún CSV contiene columnas de survey (Hole ID, Depth, Dip, Azimuth).")
    comp_all = pd.concat(frames, ignore_index=True)
    comp_all["_prio"] = comp_all["Tipo_Fuente"].map(PRIORIDAD_FUENTE).fillna(9)
    comp_all = comp_all.sort_values(["Hole_ID_Norm", "_prio", "Ruta_Origen", "Depth"], kind="stable").reset_index(drop=True)
    df_arch = pd.DataFrame(reg_arch)
    log(f"   {int((df_arch.Estado == 'COMPILADO').sum())} archivos de survey compilados · "
        f"{int((df_arch.Estado == 'OMITIDO').sum())} omitidos (crudos del instrumento / otro formato)")

    # ---------- 3. duplicados
    log("② Detectando duplicados (nombre de archivo y registros exactos)…")
    surv_items = [i for i in items if i.get("survey")]
    nombres = pd.Series([Path(i["origen"]).name.lower() for i in surv_items])
    dn_rows = []
    nd_dir = dup_dir / "archivos_nombre_duplicado"
    for nm in nombres[nombres.duplicated(keep=False)].unique():
        grupo = [i for i in surv_items if Path(i["origen"]).name.lower() == nm]
        hashes = {g["md5"] for g in grupo}
        nd_dir.mkdir(exist_ok=True)
        for k, g in enumerate(grupo, 1):
            dst = nd_dir / f"{Path(g['origen']).stem}__copia{k}{Path(g['origen']).suffix}"
            shutil.copy2(g["ruta"], dst)
            dn_rows.append({"Archivo": Path(g["origen"]).name, "Copia": k, "Ruta_Origen": g["origen"],
                            "MD5": g["md5"], "Contenido_Identico_Entre_Copias": "SÍ" if len(hashes) == 1 else "NO",
                            "Guardado_Como": dst.name})
    df_dup_nom = pd.DataFrame(dn_rows)
    key_hole = "Hole ID" if clave_dup == "LITERAL" else "Hole_ID_Norm"
    key = [key_hole, "Depth", "Dip", "Azimuth"]
    kdf = comp_all[key].copy()
    for c in ("Depth", "Dip", "Azimuth"): kdf[c] = kdf[c].round(4)
    mask_dup_all = kdf.duplicated(keep=False)
    mask_dup_rm = kdf.duplicated(keep="first")
    df_dup_reg = comp_all[mask_dup_all].drop(columns="_prio").copy()
    df_dup_reg["Accion"] = np.where(mask_dup_rm[mask_dup_all], "ELIMINADO DEL COMPILADO", "CONSERVADO (1ra ocurrencia)")
    df_dup_reg = df_dup_reg.sort_values(key)
    compilado = comp_all[~mask_dup_rm].drop(columns="_prio").reset_index(drop=True)
    df_dup_reg.to_csv(dup_dir / "registros_duplicados.csv", index=False, encoding="utf-8-sig")
    if len(df_dup_nom): df_dup_nom.to_csv(dup_dir / "archivos_nombre_duplicado.csv", index=False, encoding="utf-8-sig")
    compilado.to_csv(out / "compilado.csv", index=False, encoding="utf-8-sig")
    df_arch.to_csv(out / "log_archivos_procesados.csv", index=False, encoding="utf-8-sig")
    log(f"   compilado.csv: {len(compilado)} registros · {int(mask_dup_rm.sum())} registros duplicados aislados · "
        f"{df_dup_nom['Archivo'].nunique() if len(df_dup_nom) else 0} nombres de archivo repetidos")

    # ---------- 4. maestro, collar, programa
    log("③ Leyendo Programa, Collar y Maestro…")
    def _misma(a, b):
        try: return bool(a) and bool(b) and Path(str(a)).resolve() == Path(str(b)).resolve()
        except Exception: return False
    # --- Programa (p. ej. hoja DDH del Plan: DDHID, PLAT, ESTE, NORTE, ELEV, LENGTH, DIP, AZIMUTH)
    p_df, pm = leer_tabla(cfg["programa"], ALIAS_PROG, ("hole", "dip"), hojas_pref=("ddh", "programa", "program", "plan", "collar"))
    p_ids, p_ok = _ids_validos(p_df[pm["hole"]])
    n_sin_id = int((~p_ok).sum())
    p_df = p_df[p_ok]; p_ids = p_ids[p_ok]
    programa = pd.DataFrame({"Hole": p_ids.map(lambda s: normalizar_hole(s, patron)).values,
                             "Plataforma": p_df[pm["plat"]].astype(str).str.strip().values if "plat" in pm else "",
                             "Dip_Prog": pd.to_numeric(p_df[pm["dip"]], errors="coerce").values,
                             "Az_Prog": pd.to_numeric(p_df[pm["az"]], errors="coerce").values if "az" in pm else 0.0,
                             "Prof_Prog": pd.to_numeric(p_df[pm["depth"]], errors="coerce").values if "depth" in pm else np.nan}
                            ).dropna(subset=["Dip_Prog"])
    dup_prog = sorted(programa.Hole[programa.Hole.duplicated()].unique())
    programa = programa.drop_duplicates("Hole", keep="last").set_index("Hole")
    programa["Az_Prog"] = programa["Az_Prog"].fillna(0.0)
    log(f"   Programa: {len(programa)} sondajes (hoja «{p_df.attrs.get('hoja', 'csv')}»)"
        + (f" · {n_sin_id} plataformas sin DDHID omitidas" if n_sin_id else "")
        + (f" · ⚠ repetidos en programa (se usa la última fila): {', '.join(dup_prog)}" if dup_prog else ""))
    # --- Collar (opcional: si no se indica, se toma del mismo archivo del programa)
    ruta_collar = cfg.get("collar") or cfg["programa"]
    collar_desde_programa = (not cfg.get("collar")) or _misma(cfg.get("collar"), cfg["programa"])
    c_df, cm = leer_tabla(ruta_collar, ALIAS_COLLAR, ("hole", "x", "y", "z"), hojas_pref=("collar", "ddh", "plan", "programa"))
    c_ids, c_ok = _ids_validos(c_df[cm["hole"]]); c_df = c_df[c_ok]; c_ids = c_ids[c_ok]
    collar = pd.DataFrame({"Hole": c_ids.map(lambda s: normalizar_hole(s, patron)).values,
                           "X": pd.to_numeric(c_df[cm["x"]], errors="coerce").values,
                           "Y": pd.to_numeric(c_df[cm["y"]], errors="coerce").values,
                           "Z": pd.to_numeric(c_df[cm["z"]], errors="coerce").values,
                           # si el collar viene del programa, LENGTH es la profundidad PROGRAMADA, no la ejecutada
                           "Max_Depth": (pd.to_numeric(c_df[cm["maxd"]], errors="coerce").values
                                         if ("maxd" in cm and not collar_desde_programa) else np.nan)}
                          ).dropna(subset=["X", "Y", "Z"]).drop_duplicates("Hole", keep="last").set_index("Hole")
    log(f"   Collar: {len(collar)} sondajes" + (" (tomado del archivo del programa)" if collar_desde_programa else f" (hoja «{c_df.attrs.get('hoja', 'csv')}»)"))
    # --- Maestro de survey (opcional)
    maestro = pd.DataFrame(columns=["Hole_Raw", "Depth", "Dip", "Azimuth", "Hole"])
    hay_maestro = False
    if cfg.get("maestro"):
        try:
            m_df, mm = leer_tabla(cfg["maestro"], ALIAS, ("hole", "depth", "dip", "az"), hojas_pref=("survey", "desv", "maestro"))
            m_ids, m_ok = _ids_validos(m_df[mm["hole"]]); m_df = m_df[m_ok]; m_ids = m_ids[m_ok]
            maestro = pd.DataFrame({"Hole_Raw": m_ids.values,
                                    "Depth": pd.to_numeric(m_df[mm["depth"]], errors="coerce").values,
                                    "Dip": pd.to_numeric(m_df[mm["dip"]], errors="coerce").values,
                                    "Azimuth": pd.to_numeric(m_df[mm["az"]], errors="coerce").values}).dropna(subset=["Depth"])
            maestro["Hole"] = maestro.Hole_Raw.map(lambda s: normalizar_hole(s, patron))
            hay_maestro = len(maestro) > 0
            log(f"   Maestro: {maestro.Hole.nunique()} sondajes / {len(maestro)} registros (hoja «{m_df.attrs.get('hoja', 'csv')}»)")
        except ValueError:
            log(f"⚠ El maestro «{Path(str(cfg['maestro'])).name}» no tiene una hoja de survey (Hole ID, Depth, Dip, Azimuth): se omite la validación contra maestro")
    else:
        log("⚠ Sin archivo maestro: se omite la validación contra maestro")

    # ---------- 5. por sondaje: ejecutado, comparación, desurvey, alertas
    log("④ Validando y calculando trayectorias 3D (Minimum Curvature)…")
    holes = sorted(set(compilado.Hole_ID_Norm) | set(maestro.Hole))
    res_rows, comp_rows, coord_rows, alert_rows, mae_rows, js_holes = [], [], [], [], [], []

    for h in holes:
        sub = compilado[compilado.Hole_ID_Norm == h]
        etapas = set(sub.Etapa)
        etapa = etapa_pref if etapa_pref in etapas else ("FINAL" if "FINAL" in etapas else (next(iter(etapas)) if etapas else ""))
        s_et = sub[sub.Etapa == etapa]
        archivo_sel = ""
        if len(s_et):
            best_f = s_et.Tipo_Fuente.map(PRIORIDAD_FUENTE).min()
            s_et = s_et[s_et.Tipo_Fuente.map(PRIORIDAD_FUENTE) == best_f]
            # si hay varias versiones del mismo archivo, usar la de mayor profundidad y más registros
            rk = s_et.groupby("Ruta_Origen").agg(mx=("Depth", "max"), n=("Depth", "size")).sort_values(["mx", "n"])
            archivo_sel = rk.index[-1]
            s_et = s_et[s_et.Ruta_Origen == archivo_sel]
        fuente_ejec = "COMPILADO"
        if len(s_et) == 0:     # sin datos compilados → usar maestro como ejecutado
            mh = maestro[maestro.Hole == h]
            s_et = pd.DataFrame({"Depth": mh.Depth, "Dip": mh.Dip, "Azimuth": mh.Azimuth, "Corrida": ""})
            fuente_ejec = "MAESTRO"; archivo_sel = Path(str(cfg["maestro"])).name
        # series IN / OUT / consolidado
        def _serie(df):
            g = df.groupby("Depth")
            return pd.DataFrame({"Dip": g.Dip.mean(), "Azimuth": g.Azimuth.apply(circmean_deg)}).reset_index()
        s_in, s_out = _serie(s_et[s_et.Corrida == "IN"]), _serie(s_et[s_et.Corrida == "OUT"])
        if modo == "IN" and len(s_in): ejec = s_in.copy()
        elif modo == "OUT" and len(s_out): ejec = s_out.copy()
        else: ejec = _serie(s_et)
        ejec = ejec.sort_values("Depth").reset_index(drop=True)

        # programa / collar
        tiene_prog, tiene_col = h in programa.index, h in collar.index
        dip_p = programa.at[h, "Dip_Prog"] if tiene_prog else np.nan
        az_p = programa.at[h, "Az_Prog"] if tiene_prog else np.nan
        prof_p = programa.at[h, "Prof_Prog"] if tiene_prog else np.nan
        cx, cy, cz = (collar.loc[h, ["X", "Y", "Z"]].tolist() if tiene_col else [0.0, 0.0, 0.0])
        maxd_col = collar.at[h, "Max_Depth"] if tiene_col else np.nan
        plat = programa.at[h, "Plataforma"] if tiene_prog else ""
        prof_ejec = np.nanmax([maxd_col, ejec.Depth.max() if len(ejec) else np.nan])
        if np.isnan(prof_p): prof_p = prof_ejec

        # desurvey
        tr_e = min_curvature(ejec.Depth, ejec.Dip, ejec.Azimuth, cx, cy, cz, prof_ejec)
        mh = maestro[maestro.Hole == h].sort_values("Depth")
        tr_m = min_curvature(mh.Depth, mh.Dip, mh.Azimuth, cx, cy, cz, prof_ejec) if len(mh) else None
        tr_in = min_curvature(s_in.Depth, s_in.Dip, s_in.Azimuth, cx, cy, cz, prof_ejec) if len(s_in) else None
        tr_out = min_curvature(s_out.Depth, s_out.Dip, s_out.Azimuth, cx, cy, cz, prof_ejec) if len(s_out) else None
        prof_ref = max(prof_p, prof_ejec)
        if tiene_prog:
            mds_p = np.unique(np.r_[np.arange(0, prof_ref, 10.0), prof_p, prof_ref])
            tr_p = min_curvature(mds_p, np.full(len(mds_p), dip_p), np.full(len(mds_p), az_p), cx, cy, cz)
        else:
            tr_p = None

        # comparación por estación
        n_alert = 0
        for _, r in ejec.iterrows():
            d = r.Depth
            p_e = interp_traza(tr_e, [d])[0]
            p_p = interp_traza(tr_p, [d])[0] if tr_p is not None else [np.nan] * 3
            ddip = r.Dip - dip_p
            daz = float(wrap180(r.Azimuth - az_p)) if not np.isnan(az_p) else np.nan
            perm = tol * max(d, 100.0) / 100.0
            a_dip = bool(abs(ddip) > perm) if not np.isnan(ddip) else False
            a_az = bool(abs(daz) > perm) if (not vertical and not np.isnan(daz)) else False
            fin = s_in[s_in.Depth == d]; fout = s_out[s_out.Depth == d]; fm = mh[mh.Depth == d]
            comp_rows.append({
                "Sondaje": h, "Depth": d, "Dip_Prog": dip_p, "Az_Prog": az_p,
                "Dip_Ejec": round(r.Dip, 3), "Az_Ejec": round(r.Azimuth, 3),
                "Delta_Dip": round(ddip, 3) if not np.isnan(ddip) else np.nan,
                "Delta_Az": round(daz, 3) if not np.isnan(daz) else np.nan,
                "Dip_IN": fin.Dip.iloc[0] if len(fin) else np.nan, "Dip_OUT": fout.Dip.iloc[0] if len(fout) else np.nan,
                "Az_IN": fin.Azimuth.iloc[0] if len(fin) else np.nan, "Az_OUT": fout.Azimuth.iloc[0] if len(fout) else np.nan,
                "Dip_Maestro": fm.Dip.iloc[0] if len(fm) else np.nan, "Az_Maestro": fm.Azimuth.iloc[0] if len(fm) else np.nan,
                "Tolerancia_Acum_Permitida": round(perm, 3),
                "Alerta_Dip_Acum": "ALERTA" if a_dip else "OK",
                "Alerta_Az_Acum": ("N/A (vertical)" if vertical else ("ALERTA" if a_az else "OK")),
                "Desv_3D_m": round(float(np.linalg.norm(np.array(p_e) - np.array(p_p))), 3) if tr_p is not None else np.nan,
            })
            for tipo, flag, delta in (("Dip acumulado vs programa (estación)", a_dip, ddip), ("Azimuth acumulado vs programa (estación)", a_az, daz)):
                if flag:
                    n_alert += 1
                    alert_rows.append({"Sondaje": h, "Tipo_Control": tipo, "Desde_m": d, "Hasta_m": d,
                                       "Valor_deg": round(abs(delta), 3), "Limite_deg": round(perm, 3),
                                       "Exceso_deg": round(abs(delta) - perm, 3)})
        # control por tramos de 100 m
        if len(ejec) >= 2:
            max_d = ejec.Depth.max()
            for ini in np.arange(0, max_d, 100.0):
                fin_t = min(ini + 100.0, max_d)
                seg = ejec[(ejec.Depth >= ini) & (ejec.Depth <= fin_t)]
                if len(seg) < 2: continue
                v_dip = abs(seg.Dip.iloc[-1] - seg.Dip.iloc[0])
                v_az = abs(float(wrap180(seg.Azimuth.iloc[-1] - seg.Azimuth.iloc[0])))
                checks = [("Variación Dip por tramo 100 m", v_dip)]
                if not vertical: checks.append(("Variación Azimuth por tramo 100 m", v_az))
                for tipo, v in checks:
                    if v > tol:
                        n_alert += 1
                        alert_rows.append({"Sondaje": h, "Tipo_Control": tipo, "Desde_m": seg.Depth.iloc[0],
                                           "Hasta_m": seg.Depth.iloc[-1], "Valor_deg": round(v, 3),
                                           "Limite_deg": tol, "Exceso_deg": round(v - tol, 3)})

        # validación contra maestro
        est_m = {"OK": 0, "DIFERENCIA": 0, "NO_EN_MAESTRO": 0, "SOLO_MAESTRO": 0}
        if not hay_maestro:
            estado_maestro = "NO EVALUADO (sin maestro)"
        elif len(mh) == 0:
            estado_maestro = "SONDAJE NO EXISTE EN MAESTRO"
        else:
            for _, r in ejec.iterrows():
                cand_all = sub[(sub.Depth - r.Depth).abs() < 1e-6]
                fm = mh[(mh.Depth - r.Depth).abs() < 1e-6]
                if len(fm) == 0:
                    est_m["NO_EN_MAESTRO"] += 1
                    mae_rows.append({"Sondaje": h, "Depth": r.Depth, "Dip_Maestro": np.nan, "Az_Maestro": np.nan,
                                     "Dip_Compilado": r.Dip, "Az_Compilado": r.Azimuth, "Coincide_Con": "",
                                     "Dif_Dip": np.nan, "Dif_Az": np.nan, "Estado": "PROFUNDIDAD NO EXISTE EN MAESTRO"})
                    continue
                fm = fm.iloc[0]
                # busca la mejor coincidencia entre: consolidado + cada registro compilado (IN/OUT/versiones)
                cands = [("Consolidado " + modo, r.Dip, r.Azimuth)] + \
                        [(f"{c.Corrida or 'S/C'} · {c.Etapa} · {c.Tipo_Fuente}", c.Dip, c.Azimuth) for c in cand_all.itertuples()]
                best = min(cands, key=lambda c: abs(c[1] - fm.Dip) + (0 if vertical else abs(float(wrap180(c[2] - fm.Azimuth))) / 10))
                ddp = best[1] - fm.Dip; dda = float(wrap180(best[2] - fm.Azimuth))
                okm = abs(ddp) <= tol_m_dip and (vertical or abs(dda) <= tol_m_az)
                est_m["OK" if okm else "DIFERENCIA"] += 1
                mae_rows.append({"Sondaje": h, "Depth": r.Depth, "Dip_Maestro": fm.Dip, "Az_Maestro": fm.Azimuth,
                                 "Dip_Compilado": best[1], "Az_Compilado": best[2], "Coincide_Con": best[0],
                                 "Dif_Dip": round(ddp, 3), "Dif_Az": round(dda, 3), "Estado": "OK" if okm else "DIFERENCIA"})
            solo = mh[~mh.Depth.round(3).isin(ejec.Depth.round(3))]
            for r in solo.itertuples():
                est_m["SOLO_MAESTRO"] += 1
                mae_rows.append({"Sondaje": h, "Depth": r.Depth, "Dip_Maestro": r.Dip, "Az_Maestro": r.Azimuth,
                                 "Dip_Compilado": np.nan, "Az_Compilado": np.nan, "Coincide_Con": "",
                                 "Dif_Dip": np.nan, "Dif_Az": np.nan, "Estado": "SOLO EN MAESTRO (sin dato compilado)"})
            if fuente_ejec == "MAESTRO":
                estado_maestro = "SIN DATA DE VALIDACIÓN (solo maestro)"
            elif est_m["DIFERENCIA"] == 0 and est_m["NO_EN_MAESTRO"] == 0 and est_m["SOLO_MAESTRO"] == 0:
                estado_maestro = "COINCIDE"
            else:
                estado_maestro = f"DIFERENCIAS ({est_m['DIFERENCIA']} dif · {est_m['NO_EN_MAESTRO']} faltan · {est_m['SOLO_MAESTRO']} solo maestro)"

        # coordenadas 3D + desviación final
        for tipo, tr in (("EJECUTADO", tr_e), ("PROGRAMADO", tr_p), ("IN", tr_in), ("OUT", tr_out), ("MAESTRO", tr_m)):
            if tr is None: continue
            for r in tr.itertuples():
                coord_rows.append({"Sondaje": h, "Traza": tipo, "MD": round(r.MD, 2), "X": round(r.X, 3), "Y": round(r.Y, 3),
                                   "Z": round(r.Z, 3), "Dip": round(r.Dip, 3), "Azimuth": round(r.Azimuth, 3),
                                   "DLS_deg_30m": round(r.DLS_30m, 3)})
        if tr_p is not None:
            pe = interp_traza(tr_e, [prof_ejec])[0]; pp = interp_traza(tr_p, [prof_ejec])[0]
            d3 = float(np.linalg.norm(pe - pp)); dh = float(np.hypot(*(pe[:2] - pp[:2]))); dv = float(pe[2] - pp[2])
        else:
            d3 = dh = dv = np.nan
        last = ejec.iloc[-1] if len(ejec) else None
        estado = ("NO CONFORME" if n_alert else
                  ("OBSERVADO" if (not tiene_prog or not tiene_col or estado_maestro not in ("COINCIDE", "NO EVALUADO (sin maestro)")) else "CONFORME"))
        obs = []
        if not tiene_prog: obs.append("Sin programa")
        if not tiene_col: obs.append("Sin collar (origen 0,0,0)")
        if fuente_ejec == "MAESTRO": obs.append("Sin archivos de validación")
        # motivo del estado (texto para gerencia / auditoría)
        motivo = []
        al_h = [a for a in alert_rows if a["Sondaje"] == h]
        for tipo in dict.fromkeys(a["Tipo_Control"] for a in al_h):
            g = [a for a in al_h if a["Tipo_Control"] == tipo]
            peor = max(g, key=lambda a: a["Exceso_deg"])
            rango = f"@ {peor['Hasta_m']:.0f} m" if peor["Desde_m"] == peor["Hasta_m"] else f"{peor['Desde_m']:.0f}–{peor['Hasta_m']:.0f} m"
            motivo.append(f"{len(g)} alerta(s) {tipo.replace(' (estación)', '')}: máx {peor['Valor_deg']:.2f}° {rango} (límite {peor['Limite_deg']:.2f}°)")
        if estado_maestro not in ("COINCIDE", "NO EVALUADO (sin maestro)"): motivo.append(f"Maestro: {estado_maestro.lower()}")
        motivo += obs
        motivo_txt = " | ".join(motivo) if estado != "CONFORME" else ("Dentro de tolerancia" + (" y coincide con el maestro" if hay_maestro else ""))
        res_rows.append({
            "Sondaje": h, "Plataforma": plat, "Estado": estado, "Etapa_Usada": etapa or "—", "Fuente_Ejecutado": fuente_ejec,
            "Archivo_Seleccionado": archivo_sel, "Este_X": cx, "Norte_Y": cy, "Cota_Z": cz,
            "Prof_Programada": round(prof_p, 2) if not np.isnan(prof_p) else np.nan, "Prof_Ejecutada": round(prof_ejec, 2),
            "Dip_Prog": dip_p, "Az_Prog": az_p,
            "Dip_Ejec_Fondo": round(last.Dip, 3) if last is not None else np.nan,
            "Az_Ejec_Fondo": round(last.Azimuth, 3) if last is not None else np.nan,
            "Delta_Dip_Fondo": round(last.Dip - dip_p, 3) if last is not None and tiene_prog else np.nan,
            "Delta_Az_Fondo": round(float(wrap180(last.Azimuth - az_p)), 3) if last is not None and tiene_prog else np.nan,
            "Desv_3D_Fondo_m": round(d3, 3), "Desv_Horizontal_m": round(dh, 3), "Desv_Vertical_m": round(dv, 3),
            "Desv_pct_Prof": round(100 * d3 / prof_ejec, 2) if prof_ejec and not np.isnan(d3) else np.nan,
            "N_Estaciones": len(ejec), "N_Alertas": n_alert, "Validacion_Maestro": estado_maestro,
            "Observaciones": "; ".join(obs), "Motivo_Estado": motivo_txt,
            "Aceptado_Revisor": "", "Comentario_Revisor": "",
        })
        js_holes.append({
            "id": h,
            "collar": {"x": cx, "y": cy, "z": cz, "maxd": None if np.isnan(maxd_col) else float(maxd_col), "ok": tiene_col},
            "prog": {"dip": None if np.isnan(dip_p) else float(dip_p), "az": None if np.isnan(az_p) else float(az_p),
                     "depth": None if np.isnan(prof_p) else float(prof_p)},
            "st": {"d": ejec.Depth.tolist(), "dip": ejec.Dip.round(3).tolist(), "az": ejec.Azimuth.round(3).tolist()},
            "in": {"d": s_in.Depth.tolist(), "dip": s_in.Dip.round(3).tolist(), "az": s_in.Azimuth.round(3).tolist()},
            "out": {"d": s_out.Depth.tolist(), "dip": s_out.Dip.round(3).tolist(), "az": s_out.Azimuth.round(3).tolist()},
            "mae": {"d": mh.Depth.tolist(), "dip": mh.Dip.round(3).tolist(), "az": mh.Azimuth.round(3).tolist()},
            "te": tr_e[["X", "Y", "Z", "MD"]].round(3).values.tolist(),
            "tp": tr_p[["X", "Y", "Z", "MD"]].round(3).values.tolist() if tr_p is not None else [],
            "ti": tr_in[["X", "Y", "Z", "MD"]].round(3).values.tolist() if tr_in is not None else [],
            "to": tr_out[["X", "Y", "Z", "MD"]].round(3).values.tolist() if tr_out is not None else [],
            "tm": tr_m[["X", "Y", "Z", "MD"]].round(3).values.tolist() if tr_m is not None else [],
        })

    resumen = pd.DataFrame(res_rows)
    comparativo = pd.DataFrame(comp_rows)
    coords = pd.DataFrame(coord_rows)
    alertas = pd.DataFrame(alert_rows, columns=["Sondaje", "Tipo_Control", "Desde_m", "Hasta_m", "Valor_deg", "Limite_deg", "Exceso_deg"])
    val_maestro = pd.DataFrame(mae_rows)
    for r, j in zip(res_rows, js_holes):
        j["res"] = {k: (None if isinstance(v, float) and np.isnan(v) else v) for k, v in r.items()}
        j["alerts"] = alertas[alertas.Sondaje == r["Sondaje"]].to_dict("records")

    # cobertura del programa: qué sondajes programados ya tienen survey
    est = resumen.set_index("Sondaje")["Estado"].to_dict() if len(resumen) else {}
    con_surv = set(compilado.Hole_ID_Norm) | set(maestro.Hole)
    cobertura = pd.DataFrame([{"Sondaje": h, "Plataforma": r.Plataforma, "Prof_Programada": r.Prof_Prog, "Dip_Prog": r.Dip_Prog,
                               "Az_Prog": r.Az_Prog, "Con_Survey": "SÍ" if h in con_surv else "NO",
                               "Estado_Validacion": est.get(h, "PENDIENTE · SIN SURVEY")} for h, r in programa.iterrows()])
    fuera_prog = sorted(con_surv - set(programa.index))
    if fuera_prog:
        cobertura = pd.concat([cobertura, pd.DataFrame([{"Sondaje": h, "Plataforma": "", "Con_Survey": "SÍ",
                                                         "Estado_Validacion": f"FUERA DEL PROGRAMA · {est.get(h, '')}"} for h in fuera_prog])], ignore_index=True)
    kpi = {
        "prog_total": int(len(programa)), "prog_con_survey": int(sum(h in con_surv for h in programa.index)),
        "fuera_programa": len(fuera_prog),
        "sondajes": len(resumen), "conformes": int((resumen.Estado == "CONFORME").sum()),
        "observados": int((resumen.Estado == "OBSERVADO").sum()), "no_conformes": int((resumen.Estado == "NO CONFORME").sum()),
        "registros": len(compilado), "archivos": int((df_arch.Estado == "COMPILADO").sum()),
        "archivos_omitidos": int((df_arch.Estado == "OMITIDO").sum()),
        "dup_registros": int(mask_dup_rm.sum()), "dup_nombres": int(df_dup_nom["Archivo"].nunique()) if len(df_dup_nom) else 0,
        "alertas": len(alertas),
        "pct_maestro_ok": round(100 * (val_maestro.Estado == "OK").mean(), 1) if len(val_maestro) else None,
        "desv_media": None if resumen.Desv_3D_Fondo_m.isna().all() else round(float(resumen.Desv_3D_Fondo_m.mean()), 2),
        "desv_max": None if resumen.Desv_3D_Fondo_m.isna().all() else round(float(resumen.Desv_3D_Fondo_m.max()), 2),
    }
    params = {"operacion": cfg.get("operacion", ""), "vertical": vertical, "tolerancia": tol, "modo": modo,
              "etapa": etapa_pref, "clave_dup": clave_dup, "fecha": t0.strftime("%Y-%m-%d %H:%M"),
              "maestro": Path(str(cfg["maestro"])).name if cfg.get("maestro") else "—",
              "collar": Path(str(cfg["collar"])).name if cfg.get("collar") else "del programa",
              "programa": Path(str(cfg["programa"])).name}

    # ---------- 6. entregables
    log("⑤ Generando Excel de auditoría…")
    xlsx = out / "Reporte_Validacion_Survey.xlsx"
    escribir_excel(xlsx, kpi, params, resumen, compilado, df_dup_reg, df_dup_nom, comparativo, coords, alertas, val_maestro, df_arch, cobertura)
    log("⑥ Generando reporte gerencial HTML (Chart.js + Plotly.js)…")
    html = out / "Reporte_Gerencial_Survey.html"
    html.write_text(construir_html(js_holes, kpi, params, offline=bool(cfg.get("reporte_offline"))), encoding="utf-8")
    log("⑦ Generando fichas técnicas PDF por DDH…")
    contexto = {"holes": {j["id"]: j for j in js_holes}, "params": params, "pdf_dir": pdf_dir}
    pdfs = generar_fichas_pdf(contexto, [j["id"] for j in js_holes], combinado=True)
    shutil.rmtree(tmp, ignore_errors=True)
    zip_path = out.parent / f"{out.name}_entregables.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for p in out.rglob("*"):
            if p.is_file(): zf.write(p, p.relative_to(out.parent))
    log(f"✔ Terminado en {(datetime.datetime.now() - t0).seconds} s · Salida: {out}")
    return {"kpi": kpi, "resumen": resumen, "contexto": contexto, "salida": out, "excel": xlsx, "html": html,
            "zip": zip_path, "pdfs": pdfs, "compilado": out / "compilado.csv"}

# ==============================================================================================
#  EXCEL
# ==============================================================================================
def escribir_excel(path, kpi, params, resumen, compilado, dup_reg, dup_nom, comparativo, coords, alertas, val_maestro, arch, cobertura=None):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    portada = pd.DataFrame([
        ("Fecha de proceso", params["fecha"]), ("Tipo de operación", params["operacion"]),
        ("Sondajes verticales (Azimuth no crítico)", "SÍ" if params["vertical"] else "NO"),
        ("Tolerancia (° por cada 100 m)", params["tolerancia"]), ("Modo de lectura ejecutada", params["modo"]),
        ("Etapa preferida", params["etapa"]), ("Clave de duplicados", params["clave_dup"]),
        ("Archivo Maestro", params["maestro"]), ("Archivo Collar", params["collar"]), ("Programa de Sondajes", params["programa"]),
        ("", ""),
        ("Sondajes programados", kpi["prog_total"]), ("Programados con survey", kpi["prog_con_survey"]),
        ("Sondajes con survey fuera del programa", kpi["fuera_programa"]),
        ("Sondajes evaluados", kpi["sondajes"]), ("Conformes", kpi["conformes"]), ("Observados", kpi["observados"]),
        ("No conformes (con alertas)", kpi["no_conformes"]), ("Alertas fuera de tolerancia", kpi["alertas"]),
        ("Archivos de survey compilados", kpi["archivos"]), ("Archivos omitidos (crudos/otro formato)", kpi["archivos_omitidos"]),
        ("Registros en compilado", kpi["registros"]), ("Registros duplicados aislados", kpi["dup_registros"]),
        ("Nombres de archivo duplicados", kpi["dup_nombres"]),
        ("% estaciones coincidentes con Maestro", kpi["pct_maestro_ok"]),
        ("Desviación 3D media al fondo (m)", kpi["desv_media"]), ("Desviación 3D máxima al fondo (m)", kpi["desv_max"]),
    ], columns=["Indicador", "Valor"])
    hojas = [("Resumen_Ejecutivo", None), ("Compilado_Validado", compilado), ("Duplicados", dup_reg),
             ("Comparativo_Prog_vs_Ejec", comparativo), ("Coordenadas_3D", coords), ("Alertas_Tolerancia", alertas),
             ("Validacion_vs_Maestro", val_maestro), ("Cobertura_Programa", cobertura), ("Archivos_Nombre_Dup", dup_nom), ("Log_Archivos", arch)]
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        portada.to_excel(xw, sheet_name="Resumen_Ejecutivo", index=False, startrow=2)
        resumen.to_excel(xw, sheet_name="Resumen_Ejecutivo", index=False, startrow=len(portada) + 6)
        for nombre, df in hojas[1:]:
            (df if df is not None and len(df) else pd.DataFrame({"Info": ["Sin registros"]})).to_excel(xw, sheet_name=nombre, index=False)
        wb = xw.book
        navy, gold = "1F3A5F", "C9A227"
        hfill = PatternFill("solid", fgColor=navy); hfont = Font(bold=True, color="FFFFFF")
        thin = Side(style="thin", color="D0D7E2")
        fills = {"CONFORME": "D9F2E3", "OBSERVADO": "FFF2CC", "NO CONFORME": "F8D7DA", "ALERTA": "F8D7DA",
                 "DIFERENCIA": "FFF2CC", "ELIMINADO DEL COMPILADO": "F8D7DA",
                 "PENDIENTE · SIN SURVEY": "E7ECF3", "SÍ": "D9F2E3"}
        for ws in wb.worksheets:
            hdr_rows = [1]
            if ws.title == "Resumen_Ejecutivo":
                ws["A1"] = "RESUMEN EJECUTIVO — VALIDACIÓN DE SURVEY DE SONDAJES"
                ws["A1"].font = Font(bold=True, size=14, color=navy)
                hdr_rows = [3, len(portada) + 7]
            for hr in hdr_rows:
                for c in ws[hr]:
                    if c.value is not None:
                        c.fill = hfill; c.font = hfont; c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for row in ws.iter_rows(min_row=2):
                for c in row:
                    if c.value is None: continue
                    c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
                    if isinstance(c.value, str) and c.value in fills:
                        c.fill = PatternFill("solid", fgColor=fills[c.value]); c.font = Font(bold=True)
                    elif isinstance(c.value, str) and c.value.startswith("DIFERENCIAS"):
                        c.fill = PatternFill("solid", fgColor="FFF2CC")
            for i, col in enumerate(ws.columns, 1):
                w = max((len(str(c.value)) for c in list(col)[:300] if c.value is not None), default=8)
                ws.column_dimensions[get_column_letter(i)].width = min(max(10, w + 2), 55)
            if ws.title != "Resumen_Ejecutivo":
                ws.freeze_panes = "A2"
                if ws.max_row > 1: ws.auto_filter.ref = ws.dimensions
            else:
                ws.freeze_panes = f"B{len(portada) + 8}"
                from openpyxl.worksheet.datavalidation import DataValidation
                hr = len(portada) + 7; last = hr + len(resumen)
                for c in ws[hr]:
                    L = c.column_letter
                    if c.value == "Motivo_Estado":
                        ws.column_dimensions[L].width = 70
                        for r_ in range(hr + 1, last + 1): ws[f"{L}{r_}"].alignment = Alignment(wrap_text=True, vertical="top")
                    elif c.value == "Aceptado_Revisor":
                        dv = DataValidation(type="list", formula1='"SÍ,NO"', allow_blank=True)
                        ws.add_data_validation(dv); dv.add(f"{L}{hr + 1}:{L}{last}")
                        ws.column_dimensions[L].width = 18
                        for r_ in range(hr + 1, last + 1):
                            ws[f"{L}{r_}"].fill = PatternFill("solid", fgColor="EAF7F0"); ws[f"{L}{r_}"].border = Border(top=thin, bottom=thin, left=thin, right=thin)
                    elif c.value == "Comentario_Revisor":
                        ws.column_dimensions[L].width = 50
                        for r_ in range(hr + 1, last + 1):
                            ws[f"{L}{r_}"].fill = PatternFill("solid", fgColor="FFFBEA"); ws[f"{L}{r_}"].border = Border(top=thin, bottom=thin, left=thin, right=thin)

# ==============================================================================================
#  FICHAS PDF (matplotlib)
# ==============================================================================================
def _ficha_fig(j, params):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.gridspec import GridSpec
    C_P, C_E, C_M, C_IN, C_OUT, NAVY = "#C9A227", "#1F6FB2", "#7A8699", "#2E9E6A", "#D9534F", "#1F3A5F"
    r = j["res"]
    fig = plt.figure(figsize=(16.54, 11.69))  # A3 apaisado → buena legibilidad al imprimir en A4
    gs = GridSpec(3, 4, figure=fig, height_ratios=[0.55, 1.6, 1.6], hspace=0.38, wspace=0.32,
                  left=0.05, right=0.98, top=0.895, bottom=0.10)
    est_col = {"CONFORME": "#2E9E6A", "OBSERVADO": "#D9A400", "NO CONFORME": "#D9534F"}[r["Estado"]]
    fig.text(0.04, 0.965, f"FICHA TÉCNICA DE DESVIACIÓN — {j['id']}", fontsize=20, weight="bold", color=NAVY)
    fig.text(0.98, 0.965, r["Estado"], fontsize=18, weight="bold", color="white", ha="right",
             bbox=dict(boxstyle="round,pad=0.4", fc=est_col, ec="none"))
    fig.text(0.04, 0.938, f"Operación: {params['operacion']} · Tolerancia: {params['tolerancia']}°/100 m · "
             f"Verticales: {'Sí (Azimuth no crítico)' if params['vertical'] else 'No'} · Lectura: {params['modo']} · "
             f"Generado: {params['fecha']}", fontsize=10, color="#555")

    def _tabla(ax, titulo, filas):
        ax.axis("off"); ax.set_title(titulo, loc="left", fontsize=12, weight="bold", color=NAVY)
        t = ax.table(cellText=[[a, b] for a, b in filas], colWidths=[0.58, 0.42], loc="upper left", cellLoc="left")
        t.auto_set_font_size(False); t.set_fontsize(9.5); t.scale(1, 1.25)
        for (i, k), c in t.get_celld().items():
            c.set_edgecolor("#D0D7E2")
            if k == 0: c.set_facecolor("#F2F5F9")
    f = lambda v, d=2: "—" if v is None or (isinstance(v, float) and np.isnan(v)) else (f"{v:,.{d}f}" if isinstance(v, (int, float)) else str(v))
    _tabla(fig.add_subplot(gs[0, 0]), "Collar", [("Este (X)", f(r["Este_X"], 3)), ("Norte (Y)", f(r["Norte_Y"], 3)),
                                                 ("Cota (Z)", f(r["Cota_Z"], 3)), ("Plataforma · Prof. ejec. (m)", f"{r.get('Plataforma') or '—'} · {f(r['Prof_Ejecutada'])}")])
    _tabla(fig.add_subplot(gs[0, 1]), "Programa", [("Dip programado (°)", f(r["Dip_Prog"])), ("Azimuth programado (°)", f(r["Az_Prog"])),
                                                   ("Prof. programada (m)", f(r["Prof_Programada"])), ("Etapa / fuente", f"{r['Etapa_Usada']} / {r['Fuente_Ejecutado']}")])
    _tabla(fig.add_subplot(gs[0, 2]), "Desviación al fondo", [("Δ Dip (°)", f(r["Delta_Dip_Fondo"], 3)), ("Δ Azimuth (°)", f(r["Delta_Az_Fondo"], 3)),
                                                              ("Desv. 3D (m)", f(r["Desv_3D_Fondo_m"])), ("Horiz. / Vert. (m)", f"{f(r['Desv_Horizontal_m'])} / {f(r['Desv_Vertical_m'])}")])
    _tabla(fig.add_subplot(gs[0, 3]), "Control QA/QC", [("Desv. % prof.", f(r["Desv_pct_Prof"])), ("N° estaciones", str(r["N_Estaciones"])),
                                                        ("N° alertas", str(r["N_Alertas"])), ("Maestro", str(r["Validacion_Maestro"])[:34])])
    d = np.array(j["st"]["d"], float)
    # Dip vs profundidad
    ax = fig.add_subplot(gs[1, 0:2])
    if j["prog"]["dip"] is not None: ax.axvline(j["prog"]["dip"], color=C_P, lw=2.5, label="Programado")
    if j["in"]["d"]: ax.plot(j["in"]["dip"], j["in"]["d"], "-", color=C_IN, lw=1, alpha=.8, label="IN")
    if j["out"]["d"]: ax.plot(j["out"]["dip"], j["out"]["d"], "-", color=C_OUT, lw=1, alpha=.8, label="OUT")
    if j["mae"]["d"]: ax.plot(j["mae"]["dip"], j["mae"]["d"], "s", color=C_M, ms=3.5, mfc="none", label="Maestro")
    ax.plot(j["st"]["dip"], d, "o-", color=C_E, lw=2, ms=3.5, label="Ejecutado")
    ax.invert_yaxis(); ax.set_xlabel("Dip (°)"); ax.set_ylabel("Profundidad (m)")
    ax.set_title("Dip: Programado vs. Ejecutado", loc="left", weight="bold", color=NAVY); ax.grid(alpha=.3); ax.legend(fontsize=8, loc="lower left")
    # Azimuth
    ax = fig.add_subplot(gs[1, 2:4])
    if j["prog"]["az"] is not None: ax.axvline(j["prog"]["az"], color=C_P, lw=2.5, label="Programado")
    if j["in"]["d"]: ax.plot(j["in"]["az"], j["in"]["d"], "-", color=C_IN, lw=1, alpha=.8, label="IN")
    if j["out"]["d"]: ax.plot(j["out"]["az"], j["out"]["d"], "-", color=C_OUT, lw=1, alpha=.8, label="OUT")
    ax.plot(j["st"]["az"], d, "o-", color=C_E, lw=2, ms=3.5, label="Ejecutado")
    ax.invert_yaxis(); ax.set_xlim(0, 360); ax.set_xlabel("Azimuth (°)"); ax.set_ylabel("Profundidad (m)")
    ttl = "Azimuth: Programado vs. Ejecutado" + ("  (referencial — sondaje vertical)" if params["vertical"] else "")
    ax.set_title(ttl, loc="left", weight="bold", color=NAVY); ax.grid(alpha=.3); ax.legend(fontsize=8, loc="lower left")
    te, tp = np.array(j["te"]), np.array(j["tp"]) if j["tp"] else None
    c = j["collar"]
    capas = [(np.array(j[k]), col, lab, lw, ls) for k, col, lab, lw, ls in
             (("ti", C_IN, "IN", 1.2, "-"), ("to", C_OUT, "OUT", 1.2, "-"), ("tm", C_M, "Maestro BD", 1.4, "--")) if j.get(k)]
    # Planta
    ax = fig.add_subplot(gs[2, 0])
    if tp is not None: ax.plot(tp[:, 0] - c["x"], tp[:, 1] - c["y"], color=C_P, lw=2.5, label="Programado")
    for a, col, lab, lw, ls in capas: ax.plot(a[:, 0] - c["x"], a[:, 1] - c["y"], ls, color=col, lw=lw, label=lab)
    ax.plot(te[:, 0] - c["x"], te[:, 1] - c["y"], color=C_E, lw=2, label="Ejecutado")
    ax.plot(0, 0, "k^", ms=8); ax.set_aspect("equal", "datalim"); ax.grid(alpha=.3)
    ax.set_xlabel("ΔEste desde collar (m)"); ax.set_ylabel("ΔNorte (m)"); ax.set_title("Vista en planta", loc="left", weight="bold", color=NAVY)
    ax.legend(fontsize=8)
    # Sección
    ax = fig.add_subplot(gs[2, 1])
    if tp is not None: ax.plot(np.hypot(tp[:, 0] - c["x"], tp[:, 1] - c["y"]), tp[:, 2], color=C_P, lw=2.5, label="Programado")
    for a, col, lab, lw, ls in capas: ax.plot(np.hypot(a[:, 0] - c["x"], a[:, 1] - c["y"]), a[:, 2], ls, color=col, lw=lw, label=lab)
    ax.plot(np.hypot(te[:, 0] - c["x"], te[:, 1] - c["y"]), te[:, 2], color=C_E, lw=2, label="Ejecutado")
    ax.set_xlabel("Distancia horizontal desde collar (m)"); ax.set_ylabel("Cota (m)"); ax.grid(alpha=.3)
    ax.set_title("Sección longitudinal", loc="left", weight="bold", color=NAVY); ax.legend(fontsize=8)
    # Desviación vs profundidad
    ax = fig.add_subplot(gs[2, 2])
    if tp is not None:
        mds = te[:, 3]
        pp = np.c_[np.interp(mds, tp[:, 3], tp[:, 0]), np.interp(mds, tp[:, 3], tp[:, 1]), np.interp(mds, tp[:, 3], tp[:, 2])]
        ax.plot(np.linalg.norm(te[:, :3] - pp, axis=1), mds, "o-", color=C_E, ms=3)
    ax.invert_yaxis(); ax.grid(alpha=.3); ax.set_xlabel("Desviación 3D (m)"); ax.set_ylabel("Profundidad (m)")
    ax.set_title("Desviación espacial vs. profundidad", loc="left", weight="bold", color=NAVY)
    # 3D
    ax = fig.add_subplot(gs[2, 3], projection="3d")
    if tp is not None: ax.plot(tp[:, 0] - c["x"], tp[:, 1] - c["y"], tp[:, 2], color=C_P, lw=2.5, label="Programado")
    for a, col, lab, lw, ls in capas: ax.plot(a[:, 0] - c["x"], a[:, 1] - c["y"], a[:, 2], ls, color=col, lw=lw, label=lab)
    ax.plot(te[:, 0] - c["x"], te[:, 1] - c["y"], te[:, 2], color=C_E, lw=2, label="Ejecutado")
    ax.scatter([0], [0], [c["z"]], c="k", marker="^", s=30)
    ax.set_title("Trayectoria 3D", loc="left", weight="bold", color=NAVY); ax.tick_params(labelsize=7)
    ax.set_xlabel("ΔE (m)", fontsize=8); ax.set_ylabel("ΔN (m)", fontsize=8); ax.set_zlabel("Cota (m)", fontsize=8); ax.legend(fontsize=7)
    if j["alerts"]:
        def _tr(a):
            rango = f"@ {a['Hasta_m']:.0f} m" if a['Desde_m'] == a['Hasta_m'] else f"{a['Desde_m']:.0f}–{a['Hasta_m']:.0f} m"
            return f"{a['Tipo_Control']} {rango} ({a['Valor_deg']:.2f}° > {a['Limite_deg']:.2f}°)"
        lin = [_tr(a) for a in j["alerts"][:6]]
        txt = f"ALERTAS ({len(j['alerts'])}): " + " · ".join(lin[:3]) + ("\n" + " · ".join(lin[3:]) if len(lin) > 3 else "") + \
              (f"  … (+{len(j['alerts']) - 6}, ver Excel hoja Alertas_Tolerancia)" if len(j["alerts"]) > 6 else "")
        fig.text(0.05, 0.015, txt, fontsize=9, color="#B02A37")
    return fig

def generar_fichas_pdf(contexto, ids, combinado=False):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.backends.backend_pdf import PdfPages
    rutas = []
    pp_all = PdfPages(contexto["pdf_dir"] / "Fichas_DDH_Todas.pdf") if combinado else None
    for h in ids:
        fig = _ficha_fig(contexto["holes"][h], contexto["params"])
        ruta = contexto["pdf_dir"] / f"Ficha_{re.sub(r'[^A-Za-z0-9_-]', '_', h)}.pdf"
        fig.savefig(ruta); rutas.append(ruta)
        if pp_all: pp_all.savefig(fig)
        plt.close(fig)
    if pp_all: pp_all.close()
    return rutas


# ==============================================================================================
#  HUD ANIMADO CHINALCO (imagen + anillos SVG giratorios, núcleo pulsante, vibración y escaneo)
# ==============================================================================================
HUD_IMG_B64 = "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"

HUD_CSS = """
.hud{position:relative;width:100%;aspect-ratio:582/352;background:#02070F url(data:image/jpeg;base64,""" + HUD_IMG_B64 + """) center/100% 100% no-repeat;
 border-radius:14px;overflow:hidden;animation:hudVib 4.2s infinite steps(1),hudFlk 6s infinite;isolation:isolate}
.hud:before{content:"";position:absolute;inset:0;background:repeating-linear-gradient(0deg,rgba(34,211,238,.07) 0 1px,transparent 1px 3px);mix-blend-mode:screen;pointer-events:none;z-index:2}
.hud:after{content:"";position:absolute;left:0;right:0;height:22%;top:-25%;background:linear-gradient(180deg,transparent,rgba(34,211,238,.16),transparent);animation:hudScan 3.4s linear infinite;z-index:3;pointer-events:none}
.hud .rx{position:absolute;left:24.57%;top:19.52%;width:41.24%;height:68.18%;overflow:visible;z-index:1}
.hud .txt{animation:hudTxt 1.6s ease-in-out infinite}
.hud .blip{position:absolute;width:6px;height:6px;border-radius:50%;background:#7DF9FF;box-shadow:0 0 10px #22D3EE,0 0 20px #22D3EE;animation:hudBlink 1.9s infinite;z-index:1}
.hud .tag{position:absolute;font:600 10px/1 "JetBrains Mono",Consolas,monospace;color:#7DF9FF;letter-spacing:1.5px;text-shadow:0 0 6px #22D3EE;z-index:4;opacity:.9}
@keyframes hudSpin{to{transform:rotate(360deg)}}
@keyframes hudPulse{0%,100%{transform:scale(.94);opacity:.85}50%{transform:scale(1.06);opacity:1}}
@keyframes hudTxt{0%,100%{opacity:.85}50%{opacity:1}}
@keyframes hudScan{to{top:110%}}
@keyframes hudBlink{0%,100%{opacity:.15}45%,55%{opacity:1}}
@keyframes hudFlk{0%,100%{filter:brightness(1) saturate(1.1)}48%{filter:brightness(1.18) saturate(1.3)}50%{filter:brightness(.92)}52%{filter:brightness(1.15) saturate(1.25)}}
@keyframes hudVib{0%{transform:translate(0,0)}88%{transform:translate(0,0)}89%{transform:translate(1.5px,-1px)}90%{transform:translate(-1.5px,1px)}91%{transform:translate(1px,1px)}92%{transform:translate(-1px,-1.5px)}93%{transform:translate(0,0)}}
@media (prefers-reduced-motion:reduce){.hud,.hud *,.hud:after,.mini-r *{animation:none!important}}
"""

def hud_html(etiqueta="SURVEY·3D", sub="SISTEMA EN LÍNEA"):
    """Bloque HUD animado (imagen + reactor SVG). Escala al ancho del contenedor."""
    global _HUD_N
    _HUD_N = globals().get("_HUD_N", 0) + 1; u = f"h{_HUD_N}"
    arcs = "".join(f'<path d="M{70*np.cos(np.radians(a)):.2f} {70*np.sin(np.radians(a)):.2f} A70 70 0 0 1 {70*np.cos(np.radians(a+55)):.2f} {70*np.sin(np.radians(a+55)):.2f}" '
                   f'fill="none" stroke="#7DF9FF" stroke-width="3" stroke-linecap="round" opacity=".9"/>' for a in (0, 120, 240))
    blips = "".join(f'<i class="blip" style="left:{x}%;top:{y}%;animation-delay:{d}s"></i>' for x, y, d in
                    ((18, 13, 0), (72, 14, .5), (76, 27, 1.1), (14, 45, .3), (88, 61, .8), (60, 76, 1.4), (22, 88, .9), (93, 86, .2)))
    return f'''<div class="hud">
<svg class="rx" viewBox="-120 -120 240 240">
 <defs><radialGradient id="hcg{u}"><stop offset="0" stop-color="#03202C" stop-opacity=".97"/><stop offset=".55" stop-color="#075E78" stop-opacity=".92"/><stop offset=".82" stop-color="#22D3EE" stop-opacity=".9"/><stop offset="1" stop-color="#22D3EE" stop-opacity="0"/></radialGradient>
 <linearGradient id="hsw{u}" x1="0" y1="0" x2="1" y2="0"><stop offset="0" stop-color="#22D3EE" stop-opacity="0"/><stop offset="1" stop-color="#22D3EE" stop-opacity=".55"/></linearGradient>
 <filter id="hgl{u}" x="-50%" y="-50%" width="200%" height="200%"><feGaussianBlur stdDeviation="2.4" result="b"/><feMerge><feMergeNode in="b"/><feMergeNode in="SourceGraphic"/></feMerge></filter></defs>
 <g filter="url(#hgl{u})">
  <g><circle r="104" fill="none" stroke="#22D3EE" stroke-width="2" stroke-dasharray="26 8 4 8" opacity=".85"/><animateTransform attributeName="transform" type="rotate" from="0" to="360" dur="18s" repeatCount="indefinite"/></g>
  <g><circle r="88" fill="none" stroke="#38BDF8" stroke-width="5" stroke-dasharray="1.5 5" opacity=".8"/><animateTransform attributeName="transform" type="rotate" from="360" to="0" dur="11s" repeatCount="indefinite"/></g>
  <g>{arcs}<animateTransform attributeName="transform" type="rotate" from="0" to="360" dur="5s" repeatCount="indefinite"/></g>
  <g><path d="M0 0 L86 0 A86 86 0 0 0 60.8 -60.8 Z" fill="url(#hsw{u})" opacity=".55"/><animateTransform attributeName="transform" type="rotate" from="0" to="360" dur="3.2s" repeatCount="indefinite"/></g>
  <g><circle r="46" fill="url(#hcg{u})" opacity=".95"/><circle r="38" fill="none" stroke="#A5F3FC" stroke-width="1.4"/><animateTransform attributeName="transform" type="scale" values=".93;1.07;.93" dur="1.6s" repeatCount="indefinite"/></g>
  <text class="txt" y="-2" text-anchor="middle" font-family="Orbitron,Rajdhani,sans-serif" font-weight="800" font-size="11.5" letter-spacing="1.6" fill="#F0FDFF">CHINALCO</text>
  <text y="11" text-anchor="middle" font-family="JetBrains Mono,Consolas,monospace" font-size="5.6" letter-spacing="1.3" fill="#A5F3FC">{etiqueta}</text>
 </g>
</svg>{blips}
<span class="tag" style="left:3%;top:5%">◢ MINERA CHINALCO PERÚ</span><span class="tag" style="right:3%;bottom:5%">{sub} ◣</span>
</div>'''

HUD_MINI = '''<svg class="logo mini-r" viewBox="0 0 100 100"><defs><radialGradient id="mcg"><stop offset="0" stop-color="#E9FFFF"/><stop offset=".5" stop-color="#22D3EE"/><stop offset="1" stop-color="#0E7490" stop-opacity="0"/></radialGradient></defs>
 <circle cx="50" cy="50" r="47" fill="rgba(4,16,34,.95)" stroke="#164E63" stroke-width="2"/>
 <g><circle cx="50" cy="50" r="42" fill="none" stroke="#22D3EE" stroke-width="2.5" stroke-dasharray="14 5 3 5"/><animateTransform attributeName="transform" type="rotate" from="0 50 50" to="360 50 50" dur="9s" repeatCount="indefinite"/></g>
 <g><circle cx="50" cy="50" r="34" fill="none" stroke="#38BDF8" stroke-width="4" stroke-dasharray="1.2 3.6"/><animateTransform attributeName="transform" type="rotate" from="360 50 50" to="0 50 50" dur="5s" repeatCount="indefinite"/></g>
 <circle cx="50" cy="50" r="22" fill="url(#mcg)"><animate attributeName="r" values="19;24;19" dur="1.6s" repeatCount="indefinite"/></circle>
 <text x="50" y="53" text-anchor="middle" font-family="Orbitron,sans-serif" font-weight="800" font-size="8" fill="#F0FDFF">CMP</text></svg>'''

# ==============================================================================================
#  REPORTE HTML GERENCIAL
# ==============================================================================================
HTML_TEMPLATE = r"""<!doctype html><html lang="es"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>Validación de Survey 3D</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=Orbitron:wght@600;800&family=Rajdhani:wght@500;600;700&family=JetBrains+Mono:wght@400;600&display=swap" rel="stylesheet">
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/plotly.js/2.27.0/plotly.min.js"></script>
<style>
:root{--bg:#050B18;--panel:rgba(12,26,48,.78);--panel2:rgba(16,34,62,.9);--line:rgba(56,189,248,.16);--line2:rgba(56,189,248,.35);
--cyan:#22D3EE;--cyan2:#38BDF8;--vio:#A78BFA;--amber:#FFB020;--green:#34D399;--pink:#F472B6;--red:#F87171;--ink:#E6F1FF;--mut:#8FA6BF;--mut2:#5E7591;
--ok:#34D399;--warn:#FBBF24;--bad:#F87171;--mono:"JetBrains Mono",Consolas,monospace;--ui:"Rajdhani","Segoe UI",sans-serif}
*{box-sizing:border-box}html{-webkit-print-color-adjust:exact;print-color-adjust:exact}
body{margin:0;font-family:var(--ui);font-size:15px;color:var(--ink);background:var(--bg);min-height:100vh;
background-image:radial-gradient(900px 500px at 8% -10%,rgba(34,211,238,.13),transparent 60%),radial-gradient(900px 600px at 100% 110%,rgba(167,139,250,.14),transparent 60%),
linear-gradient(rgba(56,189,248,.035) 1px,transparent 1px),linear-gradient(90deg,rgba(56,189,248,.035) 1px,transparent 1px);background-size:auto,auto,42px 42px,42px 42px;background-attachment:fixed}
header{display:flex;align-items:center;gap:22px;padding:18px 34px;background:linear-gradient(90deg,rgba(7,20,40,.95),rgba(10,28,58,.9));border-bottom:1px solid var(--line2);box-shadow:0 1px 0 rgba(34,211,238,.25),0 10px 40px rgba(0,0,0,.4);flex-wrap:wrap}
.logo{width:68px;height:68px;filter:drop-shadow(0 0 10px rgba(34,211,238,.55))}
.brand h1{margin:0;font-family:"Orbitron",sans-serif;font-weight:800;font-size:34px;letter-spacing:12px;background:linear-gradient(90deg,#67E8F9,#38BDF8 55%,#A78BFA);-webkit-background-clip:text;background-clip:text;color:transparent}
.brand{flex:1;min-width:320px}.brand .t1{font-weight:700;font-size:17px;margin-top:2px}.brand .t2{color:var(--mut);font-family:var(--mono);font-size:12.5px;margin-top:3px}
.hright{margin-left:auto;flex:none;display:flex;align-items:center;gap:18px;flex-wrap:wrap}
.pill{border:1px solid rgba(52,211,153,.5);color:var(--green);padding:9px 18px;border-radius:30px;font-weight:700;letter-spacing:3px;font-size:13px;background:rgba(52,211,153,.07);box-shadow:inset 0 0 14px rgba(52,211,153,.12)}
.pill i{display:inline-block;width:8px;height:8px;border-radius:50%;background:var(--green);margin-right:9px;box-shadow:0 0 8px var(--green);animation:pulse 1.6s infinite}
@keyframes pulse{50%{opacity:.35}}
.clock{text-align:right}.clock b{font-family:var(--mono);font-size:24px;letter-spacing:2px;display:block}.clock span{color:var(--mut);font-size:12px;letter-spacing:2px}
.area{padding:13px 22px;border-radius:9px;font-weight:700;letter-spacing:4px;font-size:13px;color:#06122a;background:linear-gradient(90deg,#22D3EE,#818CF8);box-shadow:0 0 22px rgba(56,189,248,.45)}
.wrap{max-width:1640px;margin:0 auto;padding:22px 30px 40px}
.sec{display:flex;align-items:center;gap:16px;margin:6px 0 14px;color:var(--cyan);font-weight:700;letter-spacing:5px;font-size:13.5px}
.sec:after{content:"";flex:1;height:1px;background:linear-gradient(90deg,var(--line2),transparent)}
.panel{background:var(--panel);border:1px solid var(--line);border-radius:14px;padding:18px 20px;margin-bottom:20px;backdrop-filter:blur(6px);box-shadow:0 10px 30px rgba(0,0,0,.35),inset 0 1px 0 rgba(255,255,255,.03);position:relative}
.panel h2{margin:0 0 14px;font-size:13.5px;letter-spacing:4px;color:#CFE6FF;font-weight:700;text-transform:uppercase;display:flex;align-items:center;gap:10px}
.panel h2 svg{width:18px;height:18px;stroke:var(--cyan)}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:14px;margin-bottom:22px}
.kpi{background:var(--panel);border:1px solid var(--line);border-radius:12px;padding:15px 18px;position:relative;overflow:hidden}
.kpi:before{content:"";position:absolute;left:0;top:12px;bottom:12px;width:3px;border-radius:3px;background:var(--c,var(--cyan));box-shadow:0 0 12px var(--c,var(--cyan))}
.kpi .l{color:#BFD6F2;font-size:12px;letter-spacing:3px;font-weight:700;text-transform:uppercase}
.kpi .v{font-family:var(--mono);font-size:30px;font-weight:600;margin:8px 0 2px;color:var(--c,var(--ink));text-shadow:0 0 16px color-mix(in srgb,var(--c,#22D3EE) 45%,transparent)}
.kpi .s{color:var(--mut);font-size:12.5px;font-family:var(--mono)}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:20px}.grid3{display:grid;grid-template-columns:2.2fr 1fr;gap:20px}
@media(max-width:1100px){.grid2,.grid3,.v3d{grid-template-columns:1fr!important}}
.bar{display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin-bottom:12px}
select,input[type=text]{padding:8px 12px;border:1px solid var(--line2);border-radius:8px;font-size:14px;background:rgba(5,14,30,.85);color:var(--ink);font-family:var(--ui);font-weight:600;outline:none}
select:focus,input:focus{border-color:var(--cyan);box-shadow:0 0 0 3px rgba(34,211,238,.15)}
label{color:var(--mut);font-weight:600;letter-spacing:.5px}
.btn{padding:9px 16px;border:1px solid var(--line2);border-radius:8px;background:rgba(14,40,74,.8);color:#DDF4FF;font-weight:700;cursor:pointer;font-size:13px;letter-spacing:1.5px;font-family:var(--ui);transition:.15s}
.btn:hover{border-color:var(--cyan);box-shadow:0 0 14px rgba(34,211,238,.35)}
.btn.glow{color:#06122a;border:0;background:linear-gradient(90deg,#22D3EE,#818CF8);box-shadow:0 0 18px rgba(56,189,248,.4)}
.btn.sm{padding:4px 10px;font-size:11.5px;letter-spacing:1px}
.tbl{max-height:470px;overflow:auto;border:1px solid var(--line);border-radius:10px}
table{border-collapse:collapse;width:100%;font-size:13.5px}
th{position:sticky;top:0;background:#0B1E3A;color:var(--cyan);padding:10px 9px;text-align:left;white-space:nowrap;cursor:pointer;font-size:11.5px;letter-spacing:2px;text-transform:uppercase;border-bottom:1px solid var(--line2);z-index:1}
td{padding:8px 9px;border-bottom:1px solid rgba(56,189,248,.08);white-space:nowrap;font-family:var(--mono);font-size:12.5px;color:#D3E4F7}
td.mot{white-space:normal;min-width:330px;max-width:460px;font-size:11.5px;line-height:1.35;color:#C7D8EE}
td.mot.CONFORME{color:#86EFAC}
.acc{display:flex;align-items:center;gap:8px;cursor:pointer;font-family:var(--ui);font-weight:700;font-size:11.5px;letter-spacing:1px;color:var(--mut)}
.acc input{display:none}.acc .box{width:22px;height:22px;border-radius:6px;border:1.5px solid var(--line2);display:grid;place-items:center;flex:none;transition:.15s}
.acc input:checked+.box{background:var(--green);border-color:var(--green);box-shadow:0 0 12px var(--green)}
.acc input:checked+.box:after{content:"";width:6px;height:11px;border:solid #061226;border-width:0 2.5px 2.5px 0;transform:rotate(45deg) translate(-1px,-1px)}
.acc input:checked~span{color:var(--green)}
.com{width:260px;padding:6px 9px;border:1px solid var(--line2);border-radius:7px;background:rgba(5,14,30,.85);color:var(--ink);font-family:var(--ui);font-size:13px;font-weight:600}
.com.req{border-color:var(--bad);box-shadow:0 0 0 3px rgba(248,113,113,.22)}
tr.ok td{background:rgba(52,211,153,.045)}
.stamp{display:inline-block;margin-left:6px;padding:2px 8px;border-radius:20px;font-size:10.5px;letter-spacing:1.5px;font-weight:700;color:#061226;background:var(--green);font-family:var(--ui)}
.revbox{display:flex;gap:14px;align-items:center;flex-wrap:wrap;background:rgba(5,14,30,.6);border:1px solid var(--line);border-radius:10px;padding:10px 12px;margin:0 0 10px}
.revbox .mt{flex:1;min-width:260px;font-size:13px;color:#C7D8EE}.revbox .mt b{color:var(--cyan);letter-spacing:2px;font-size:11px;display:block}
#toast{position:fixed;right:24px;bottom:24px;background:#0B1E3A;border:1px solid var(--bad);color:#FECACA;padding:10px 16px;border-radius:10px;font-weight:700;display:none;z-index:9;box-shadow:0 0 20px rgba(248,113,113,.3)}
td:first-child{font-family:var(--ui);font-weight:700;font-size:14px;color:#fff}
tr{cursor:pointer}tr:hover td{background:rgba(34,211,238,.06)}tr.sel td{background:rgba(129,140,248,.14)}
.st{padding:3px 10px;border-radius:20px;font-weight:700;font-size:11px;letter-spacing:1.5px;font-family:var(--ui);border:1px solid}
.st.CONFORME{color:var(--ok);border-color:rgba(52,211,153,.5);background:rgba(52,211,153,.1)}
.st.OBSERVADO{color:var(--warn);border-color:rgba(251,191,36,.5);background:rgba(251,191,36,.1)}
.st.NO{color:var(--bad);border-color:rgba(248,113,113,.5);background:rgba(248,113,113,.1)}
.fhead{display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap;margin-bottom:6px}
.fhead h3{margin:0;font-family:"Orbitron",sans-serif;font-size:22px;letter-spacing:3px;color:#fff}
.mini{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:10px;margin:14px 0}
.mini div{background:rgba(5,14,30,.6);border:1px solid var(--line);border-radius:10px;padding:9px 12px}
.mini span{color:var(--mut);font-size:11px;letter-spacing:2px;text-transform:uppercase;font-weight:700}.mini b{display:block;font-family:var(--mono);font-size:15.5px;margin-top:4px;color:#EAF6FF;font-weight:600}
.alerts{list-style:none;padding:0;margin:4px 0 10px;display:flex;flex-wrap:wrap;gap:8px}
.alerts li{font-family:var(--mono);font-size:12px;color:#FECACA;background:rgba(248,113,113,.09);border:1px solid rgba(248,113,113,.35);padding:5px 10px;border-radius:7px}
.chart{position:relative;height:430px}
.v3d{display:grid;grid-template-columns:290px 1fr;gap:16px}
.ctrl{background:rgba(5,14,30,.6);border:1px solid var(--line);border-radius:12px;padding:14px}
.ctrl h4{margin:4px 0 10px;color:var(--cyan);letter-spacing:4px;font-size:12px}
.chk{display:flex;align-items:center;gap:10px;padding:6px 6px;border-radius:7px;cursor:pointer;color:#DCEBFF;font-weight:600;letter-spacing:.4px}
.chk:hover{background:rgba(34,211,238,.06)}.chk input{display:none}
.chk .box{width:18px;height:18px;border-radius:5px;border:1.5px solid var(--line2);display:grid;place-items:center;flex:none}
.chk input:checked+.box{background:var(--sw,var(--cyan));border-color:var(--sw,var(--cyan));box-shadow:0 0 10px var(--sw,var(--cyan))}
.chk input:checked+.box:after{content:"";width:5px;height:9px;border:solid #061226;border-width:0 2px 2px 0;transform:rotate(45deg) translate(-1px,-1px)}
.chk .ln{width:26px;height:0;border-top:3px solid var(--sw);flex:none}.chk .ln.d{border-top-style:dashed}.chk .ln.o{border-top-style:dotted}
.chk.dis{opacity:.35}
.hlist{max-height:300px;overflow:auto;margin-top:8px;border-top:1px solid var(--line);padding-top:6px}
.hlist .chk{font-family:var(--mono);font-size:12.5px;padding:4px 6px}
.dot{width:8px;height:8px;border-radius:50%;flex:none;margin-left:auto}
#plot3d{height:680px;border-radius:12px;border:1px solid var(--line);overflow:hidden}
.badge{font-family:var(--mono);font-size:12px;color:var(--warn);margin-left:8px}
.note{color:var(--mut2);font-size:12.5px;font-family:var(--mono);margin-top:8px}
#img3d{display:none;width:100%;border-radius:10px}
footer{display:flex;justify-content:space-between;color:var(--mut2);font-family:var(--mono);font-size:12px;padding:14px 30px;border-top:1px solid var(--line)}
::-webkit-scrollbar{width:9px;height:9px}::-webkit-scrollbar-thumb{background:#1E3A5F;border-radius:9px}::-webkit-scrollbar-track{background:transparent}
@media print{
 @page{size:A4 landscape;margin:7mm}
 body{background:#050B18!important;background-image:none!important;font-size:13px}
 header .hright,.noprint,#secKpi,#secKpiT,#secGlobal,#secTabla,#secTablaT,#sec3dT,footer,.ctrl,#plot3d{display:none!important}
 header{padding:10px 16px}.logo{width:44px;height:44px}.brand h1{font-size:22px}
 .wrap{padding:8px 4px}.panel{box-shadow:none;break-inside:avoid;padding:12px}
 .v3d{grid-template-columns:1fr!important}#img3d{display:block}.chart{height:320px}
 #toast{display:none!important}.revbox .com{width:520px}.revbox .acc{pointer-events:none}
}
__HUD_CSS__
#splash{position:fixed;inset:0;z-index:50;display:grid;place-items:center;background-color:#02060E;background-image:radial-gradient(1000px 600px at 50% 40%,rgba(14,116,144,.25),#02060E 70%);transition:opacity .7s,visibility .7s}
#splash.off{opacity:0;visibility:hidden}
.sp-in{width:min(860px,94vw);text-align:center}
.sp-hud{width:100%;box-shadow:0 0 60px rgba(34,211,238,.22);border-radius:14px;border:1px solid rgba(34,211,238,.25)}
.sp-t{font-family:"Orbitron",sans-serif;font-weight:800;font-size:clamp(20px,3.4vw,34px);letter-spacing:.42em;margin-top:22px;background:linear-gradient(90deg,#67E8F9,#38BDF8 55%,#A78BFA);-webkit-background-clip:text;background-clip:text;color:transparent;text-shadow:0 0 30px rgba(34,211,238,.25)}
.sp-s{color:#8FA6BF;letter-spacing:.35em;font-weight:700;font-size:13px;margin-top:8px}
#boot{font-family:var(--mono);font-size:12.5px;color:#7DF9FF;text-align:left;margin:16px auto 10px;width:min(560px,90vw);min-height:96px;white-space:pre-wrap;text-shadow:0 0 6px rgba(34,211,238,.5)}
.sp-bar{height:3px;width:min(560px,90vw);margin:0 auto 16px;background:rgba(56,189,248,.15);border-radius:3px;overflow:hidden}
.sp-bar i{display:block;height:100%;width:0;background:linear-gradient(90deg,#22D3EE,#818CF8);box-shadow:0 0 12px #22D3EE;animation:spbar 3.2s ease-out forwards}
@keyframes spbar{to{width:100%}}
.hero{display:grid;grid-template-columns:minmax(300px,520px) 1fr;gap:22px;align-items:center}
.hero .hud{box-shadow:0 0 40px rgba(34,211,238,.18);border:1px solid rgba(34,211,238,.22)}
.hero h3{font-family:"Orbitron",sans-serif;letter-spacing:.3em;font-size:20px;margin:0 0 4px;color:#E6F1FF}
.hero .cs{color:var(--cyan);letter-spacing:.3em;font-weight:700;font-size:12px;margin-bottom:14px}
.syslog{font-family:var(--mono);font-size:13px;line-height:1.9;color:#C7D8EE}.syslog b{color:#7DF9FF;font-weight:600}.syslog .okk{color:var(--green)}.syslog .ww{color:var(--warn)}.syslog .bb{color:var(--bad)}
@media(max-width:1000px){.hero{grid-template-columns:1fr}}
@media print{#splash,#hero,#heroT{display:none!important}}
</style></head><body>
<div id="splash" onclick="cerrarSplash()"><div class="sp-in"><div class="sp-hud">__HUD__</div>
 <div class="sp-t">MINERA CHINALCO PERÚ</div><div class="sp-s">SURVEY·3D · VALIDACIÓN DE DESVIACIÓN DE SONDAJES</div>
 <pre id="boot"></pre><div class="sp-bar"><i></i></div><button class="btn glow" onclick="cerrarSplash()">ENTRAR AL CENTRO DE CONTROL ▸</button></div></div>
<header>
 __HUDMINI__
 <div class="brand"><h1>SURVEY·3D</h1><div class="t1">Minera Chinalco Perú S.A. · Validación de Desviación de Sondajes · Programado vs. Ejecutado</div>
  <div class="t2" id="sub"></div></div>
 <div class="hright"><div class="pill"><i></i>VALIDACIÓN COMPLETADA</div>
  <div class="clock"><b id="clk">--:--:--</b><span id="fch"></span></div><div class="area">ÁREA DE GEOLOGÍA</div></div>
</header>
<div class="wrap">
<div class="sec" id="heroT">CENTRO DE CONTROL · CHINALCO</div>
<div class="panel hero" id="hero"><div>__HUD2__</div>
 <div><h3>SURVEY·3D</h3><div class="cs">QA/QC DE DESVIACIÓN · GEOLOGÍA DE RECURSOS</div><div class="syslog" id="syslog"></div></div></div>
<div class="sec" id="secKpiT">INDICADORES CLAVE</div>
<div class="kpis" id="secKpi"></div>
<div class="grid3" id="secGlobal">
 <div class="panel"><h2><svg viewBox="0 0 24 24" fill="none" stroke-width="2"><path d="M4 20V10M10 20V4M16 20v-7M22 20H2"/></svg>Desviación espacial 3D al fondo por sondaje (m)</h2><div class="chart" style="height:310px"><canvas id="cDesv"></canvas></div></div>
 <div class="panel"><h2><svg viewBox="0 0 24 24" fill="none" stroke-width="2"><circle cx="12" cy="12" r="9"/><path d="M12 3v9l6 5"/></svg>Estado de validación</h2><div class="chart" style="height:310px"><canvas id="cEst"></canvas></div></div>
</div>
<div class="sec" id="secTablaT">RESUMEN POR SONDAJE</div>
<div class="panel" id="secTabla">
 <div class="bar"><input type="text" id="fTxt" placeholder="⌕  Buscar sondaje…" oninput="renderTabla()">
  <select id="fEst" onchange="renderTabla()"><option value="">Todos los estados</option><option>CONFORME</option><option>OBSERVADO</option><option>NO CONFORME</option><option value="PEND">Pendientes de aceptar</option><option value="ACEP">Aceptados</option></select>
  <span class="note" id="nFil" style="margin:0"></span>
  <span style="margin-left:auto;display:flex;gap:8px;flex-wrap:wrap"><button class="btn" onclick="aceptarConformes()">✔ ACEPTAR TODOS LOS CONFORMES</button>
  <button class="btn glow" onclick="exportarRev()">⬇ EXPORTAR VALIDACIÓN (CSV)</button></span></div>
 <div class="note" style="margin:0 0 10px">Para aceptar un sondaje OBSERVADO o NO CONFORME escribe primero el sustento en «Comentario del revisor». Las aceptaciones se guardan en este navegador; usa «Exportar validación» para dejar el registro formal.</div>
 <div class="tbl"><table id="tbl"><thead></thead><tbody></tbody></table></div></div>
<div class="sec">FICHA TÉCNICA DDH</div>
<div class="panel" id="ficha">
 <div class="fhead"><h3 id="fTitle">—</h3>
  <div class="bar noprint" style="margin:0"><label>Sondaje&nbsp;<select id="selHole" onchange="selHole(this.value)"></select></label>
   <button class="btn glow" onclick="imprimir()">⎙ IMPRIMIR / GUARDAR PDF</button></div></div>
 <div class="revbox" id="revbox"></div><div class="mini" id="mini"></div><ul class="alerts" id="alerts"></ul>
 <div class="grid2"><div><h2 class="pl">Dip — Programado vs. Ejecutado</h2><div class="chart"><canvas id="cDip"></canvas></div></div>
 <div><h2 id="hAz">Azimuth — Programado vs. Ejecutado</h2><div class="chart"><canvas id="cAz"></canvas></div></div></div>
 <div class="sec" id="sec3dT" style="margin-top:22px">VISTA 3D INTERACTIVA · TRAYECTORIAS</div>
 <div class="v3d">
  <div class="ctrl noprint">
   <h4>CAPAS</h4><div id="layers"></div>
   <h4 style="margin-top:16px">ESCALA</h4>
   <select id="esc3d" onchange="draw3d()" style="width:100%"><option value="cube">Exagerada · realza la desviación</option><option value="data">Real 1:1:1</option></select>
   <h4 style="margin-top:16px">SONDAJES <span id="nVis" class="badge" style="color:var(--mut)"></span></h4>
   <div class="bar" style="margin:0;gap:6px"><button class="btn sm" onclick="visSet('all')">TODOS</button><button class="btn sm" onclick="visSet('none')">NINGUNO</button><button class="btn sm" onclick="visSet('cur')">SOLO ACTUAL</button></div>
   <input type="text" id="hSearch" placeholder="⌕ filtrar…" oninput="renderHList()" style="width:100%;margin-top:8px">
   <div class="hlist" id="hlist"></div>
  </div>
  <div><div id="plot3d"></div><img id="img3d" alt="Vista 3D">
   <div class="note" id="n3d" style="color:var(--warn)"></div><div class="note noprint">Arrastra para rotar · rueda para zoom · doble clic para reiniciar · clic en la leyenda o en los checks para mostrar u ocultar.</div></div>
 </div>
</div>
</div>
<div id="toast"></div><footer><span>SURVEY·3D · Minimum Curvature · Chart.js + Plotly.js</span><span>Geología de Recursos · Uso interno · __FECHA__</span></footer>
<script>
const D=__DATA__;const K=__KPI__;const P=__PARAMS__;
const H={};D.forEach(h=>H[h.id]=h);let cur=D.length?((D.find(h=>h.tp.length&&h.te.length)||D[0]).id):null,cDip,cAz;
const C={prog:'#FFB020',ejec:'#22D3EE',in:'#34D399',out:'#F472B6',mae:'#A78BFA',grid:'rgba(120,190,255,.09)',tick:'#8FA6BF'};
Chart.defaults.color=C.tick;Chart.defaults.borderColor=C.grid;Chart.defaults.font.family='Rajdhani, Segoe UI, sans-serif';Chart.defaults.font.size=13;
const fmt=(v,d=2)=>v===null||v===undefined||Number.isNaN(v)?'—':(typeof v==='number'?v.toLocaleString('es-PE',{minimumFractionDigits:d,maximumFractionDigits:d}):v);
const MES=['ENE','FEB','MAR','ABR','MAY','JUN','JUL','AGO','SET','OCT','NOV','DIC'];
function tick(){const n=new Date();document.getElementById('clk').textContent=n.toTimeString().slice(0,8);document.getElementById('fch').textContent=`LIMA · ${n.getDate()} ${MES[n.getMonth()]}. ${n.getFullYear()}`}tick();setInterval(tick,1000);
document.getElementById('sub').textContent=`${P.operacion} · Tol. ${P.tolerancia}°/100 m · Verticales: ${P.vertical?'Sí':'No'} · Lectura: ${P.modo} · Maestro: ${P.maestro} · Programa: ${P.programa} · Collar: ${P.collar} · Proceso: ${P.fecha}`;
const kp=[[`${K.prog_con_survey}/${K.prog_total}`,'Cobertura del programa',`con survey · ${K.fuera_programa} fuera del programa`,'#818CF8'],[K.sondajes,'Sondajes evaluados','Programa vs. ejecutado','#38BDF8'],[K.conformes,'Conformes','Dentro de tolerancia','#34D399'],[K.observados,'Observados','Maestro / collar / programa','#FBBF24'],
[K.no_conformes,'No conformes','Con alertas','#F87171'],[K.alertas,'Alertas',`> ${P.tolerancia}° / 100 m`,K.alertas?'#F87171':'#34D399'],[K.pct_maestro_ok===null?'—':K.pct_maestro_ok+'%','Coincidencia maestro','Estaciones vs. BD survey','#A78BFA'],
[fmt(K.desv_media),'Desv. 3D media','metros al fondo','#22D3EE'],[fmt(K.desv_max),'Desv. 3D máxima','metros al fondo','#22D3EE'],[K.registros.toLocaleString('es-PE'),'Registros compilados',`${K.archivos} archivos · ${K.archivos_omitidos} omitidos`,'#38BDF8'],
[K.dup_registros.toLocaleString('es-PE'),'Duplicados aislados',`${K.dup_nombres} nombres repetidos`,K.dup_registros?'#FBBF24':'#34D399'],
['<span id="kAcc">—</span>','Aceptados por revisor','Validación del Jefe de Recursos','#34D399']];
document.getElementById('secKpi').innerHTML=kp.map(k=>`<div class="kpi" style="--c:${k[3]}"><div class="l">${k[1]}</div><div class="v">${k[0]}</div><div class="s">${k[2]}</div></div>`).join('');
const col=e=>e==='CONFORME'?'#34D399':e==='OBSERVADO'?'#FBBF24':'#F87171';
new Chart(document.getElementById('cDesv'),{type:'bar',data:{labels:D.map(h=>h.id),datasets:[{label:'Desv. 3D fondo (m)',data:D.map(h=>h.res.Desv_3D_Fondo_m),backgroundColor:D.map(h=>col(h.res.Estado)+'B3'),borderColor:D.map(h=>col(h.res.Estado)),borderWidth:1,borderRadius:4}]},
 options:{maintainAspectRatio:false,plugins:{legend:{display:false}},onClick:(e,el)=>{if(el.length)selHole(D[el[0].index].id,true)},scales:{y:{title:{display:true,text:'m'}},x:{ticks:{maxRotation:70,minRotation:50,font:{size:11,family:'JetBrains Mono'}}}}}});
new Chart(document.getElementById('cEst'),{type:'doughnut',data:{labels:['Conforme','Observado','No conforme'],datasets:[{data:[K.conformes,K.observados,K.no_conformes],backgroundColor:['#34D399CC','#FBBF24CC','#F87171CC'],borderColor:'#050B18',borderWidth:3}]},options:{cutout:'68%',maintainAspectRatio:false,plugins:{legend:{position:'bottom'}}}});
const COLS=[['Sondaje','Sondaje'],['Plataforma','Plat.'],['Estado','Estado'],['_acc','✔ Aceptar'],['Motivo_Estado','Motivo del estado'],['Prof_Programada','Prof prog'],['Prof_Ejecutada','Prof ejec'],['Dip_Prog','Dip prog'],['Dip_Ejec_Fondo','Dip ejec'],['Delta_Dip_Fondo','Δ Dip'],
['Az_Prog','Az prog'],['Az_Ejec_Fondo','Az ejec'],['Delta_Az_Fondo','Δ Az'],['Desv_3D_Fondo_m','Desv 3D m'],['Desv_Horizontal_m','Desv H m'],['N_Alertas','Alertas'],['Validacion_Maestro','Maestro'],['Etapa_Usada','Etapa'],['_com','Comentario del revisor']];
/* ---------- aceptación del revisor (se guarda por navegador + exportable) ---------- */
const RKEY='survey3d_rev_'+P.fecha+'_'+D.length;let REV={};
try{REV=JSON.parse(localStorage.getItem(RKEY)||'{}')||{}}catch(e){REV={}}
const rv=id=>REV[id]||(REV[id]={ok:false,com:'',f:''});
function saveRev(){try{localStorage.setItem(RKEY,JSON.stringify(REV))}catch(e){}updKpiAcc()}
function toast(t){const e=document.getElementById('toast');e.textContent=t;e.style.display='block';clearTimeout(e._t);e._t=setTimeout(()=>e.style.display='none',3200)}
function setCom(id,v){rv(id).com=v;if(!v.trim()&&rv(id).ok&&H[id].res.Estado!=='CONFORME'){REV[id].ok=false;REV[id].f='';renderTabla();renderRev()}saveRev();
 document.querySelectorAll(`[data-com="${id}"]`).forEach(i=>{if(i.value!==v)i.value=v;i.classList.remove('req')})}
function setAcc(id,on,el){const r=rv(id);
 if(on&&H[id].res.Estado!=='CONFORME'&&!r.com.trim()){if(el)el.checked=false;
  document.querySelectorAll(`[data-com="${id}"]`).forEach(i=>{i.classList.add('req');i.placeholder='Sustento obligatorio para aceptar';i.focus()});
  toast(`${id}: escribe el sustento antes de aceptar un sondaje ${H[id].res.Estado}`);return}
 r.ok=on;r.f=on?new Date().toLocaleString('es-PE'):'';saveRev();renderTabla();renderRev()}
function aceptarConformes(){D.filter(h=>h.res.Estado==='CONFORME').forEach(h=>{const r=rv(h.id);if(!r.ok){r.ok=true;r.f=new Date().toLocaleString('es-PE')}});saveRev();renderTabla();renderRev()}
function exportarRev(){const q=v=>'"'+String(v??'').replace(/"/g,'""')+'"';
 const rows=[['Sondaje','Estado','Motivo_Estado','Aceptado','Comentario_Revisor','Fecha_Aceptacion','Desv_3D_Fondo_m','N_Alertas','Validacion_Maestro']].concat(
  D.map(h=>{const r=rv(h.id);return[h.id,h.res.Estado,h.res.Motivo_Estado,r.ok?'SÍ':'NO',r.com,r.f,h.res.Desv_3D_Fondo_m,h.res.N_Alertas,h.res.Validacion_Maestro]}));
 const blob=new Blob(['\ufeff'+rows.map(r=>r.map(q).join(';')).join('\r\n')],{type:'text/csv;charset=utf-8'});
 const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=`Validacion_Revisor_Survey_${P.fecha.replace(/[: ]/g,'-')}.csv`;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),2000)}
function accCell(id){const r=rv(id);return `<label class="acc" onclick="event.stopPropagation()"><input type="checkbox" ${r.ok?'checked':''} onchange="setAcc('${id}',this.checked,this)"><span class="box"></span><span>${r.ok?'ACEPTADO':'PENDIENTE'}</span></label>`}
function comCell(id){const r=rv(id);return `<input class="com" data-com="${id}" type="text" value="${(r.com||'').replace(/"/g,'&quot;')}" placeholder="${H[id].res.Estado==='CONFORME'?'Opcional':'Sustento para aceptar…'}" onclick="event.stopPropagation()" oninput="setCom('${id}',this.value)">`}
function renderRev(){if(!cur)return;const h=H[cur],r=rv(cur);
 document.getElementById('revbox').innerHTML=`<div class="mt"><b>MOTIVO DEL ESTADO</b>${h.res.Motivo_Estado}</div>${accCell(cur)}<div>${comCell(cur)}</div>`+(r.ok?`<span class="note" style="margin:0">Aceptado: ${r.f}</span>`:'');
 document.getElementById('fTitle').innerHTML=`${cur} <span class="st ${h.res.Estado.split(' ')[0]}" style="font-size:12px;vertical-align:middle">${h.res.Estado}</span>`+(r.ok?'<span class="stamp">✔ ACEPTADO</span>':'')}
function updKpiAcc(){const n=D.filter(h=>rv(h.id).ok).length;const e=document.getElementById('kAcc');if(e)e.textContent=`${n}/${D.length}`}
let sortK='Sondaje',sortA=true;
document.querySelector('#tbl thead').innerHTML='<tr>'+COLS.map(c=>c[0]==='_com'?`<th>${c[1]}</th>`:`<th onclick="ordenar('${c[0]}')">${c[1]}</th>`).join('')+'<th>PDF</th></tr>';
function ordenar(k){sortA=sortK===k?!sortA:true;sortK=k;renderTabla()}
function renderTabla(){const t=document.getElementById('fTxt').value.toLowerCase(),e=document.getElementById('fEst').value;
 let r=D.filter(h=>h.id.toLowerCase().includes(t)&&(!e||(e==='PEND'?!rv(h.id).ok:e==='ACEP'?rv(h.id).ok:h.res.Estado===e)));
 const gv=(h,k)=>k==='_acc'?(rv(h.id).ok?1:0):h.res[k];
 r.sort((a,b)=>{let x=gv(a,sortK),y=gv(b,sortK);x=x===null?-1e99:x;y=y===null?-1e99:y;return (x>y?1:x<y?-1:0)*(sortA?1:-1)});
 document.getElementById('nFil').textContent=`${r.length} / ${D.length} sondajes`;
 document.querySelector('#tbl tbody').innerHTML=r.map(h=>'<tr class="'+(h.id===cur?'sel ':'')+(rv(h.id).ok?'ok':'')+'" onclick="selHole(\''+h.id+'\',true)">'+COLS.map(c=>{const v=h.res[c[0]];
  if(c[0]==='Estado')return `<td><span class="st ${v.split(' ')[0]}">${v}</span></td>`;
  if(c[0]==='_acc')return `<td>${accCell(h.id)}</td>`;if(c[0]==='_com')return `<td>${comCell(h.id)}</td>`;
  if(c[0]==='Motivo_Estado')return `<td class="mot ${h.res.Estado.split(' ')[0]}">${v}</td>`;return `<td>${typeof v==='number'?fmt(v,c[0].startsWith('N_')?0:2):(v??'—')}</td>`}).join('')+
  `<td><button class="btn sm" onclick="event.stopPropagation();selHole('${h.id}');setTimeout(imprimir,350)">⎙ PDF</button></td></tr>`).join('')}
const sh=document.getElementById('selHole');sh.innerHTML=D.map(h=>`<option>${h.id}</option>`).join('');
function serie(o,k,lab,color,extra={}){return Object.assign({label:lab,data:o.d.map((d,i)=>({x:o[k][i],y:d})),borderColor:color,backgroundColor:color,showLine:true,pointRadius:0,borderWidth:1.3,tension:0},extra)}
function lineChart(id,h,k,prog,xlab){const maxd=Math.max(h.prog.depth||0,...h.st.d,10);const ds=[];
 if(prog!==null)ds.push({label:'Programado',data:[{x:prog,y:0},{x:prog,y:maxd}],borderColor:C.prog,backgroundColor:C.prog,showLine:true,borderWidth:3,borderDash:[8,5],pointRadius:0});
 if(h.in.d.length)ds.push(serie(h.in,k,'IN',C.in));if(h.out.d.length)ds.push(serie(h.out,k,'OUT',C.out));
 if(h.mae.d.length)ds.push(serie(h.mae,k,'Maestro BD',C.mae,{showLine:false,pointRadius:3.5,pointStyle:'rectRot',backgroundColor:'transparent'}));
 ds.push(serie(h.st,k,'Ejecutado',C.ejec,{borderWidth:2.6,pointRadius:3}));
 return new Chart(document.getElementById(id),{type:'scatter',data:{datasets:ds},options:{maintainAspectRatio:false,animation:false,
  scales:{y:{reverse:true,title:{display:true,text:'Profundidad (m)'}},x:Object.assign({title:{display:true,text:xlab}},k==='az'?{min:0,max:360}:{})},
  plugins:{legend:{position:'bottom',labels:{usePointStyle:true,boxWidth:10}},tooltip:{callbacks:{label:c=>`${c.dataset.label}: ${fmt(c.parsed.x)}° @ ${fmt(c.parsed.y,1)} m`}}}}})}
/* ---------- 3D ---------- */
const LAY=[{k:'tp',n:'Programado',c:C.prog,w:9,cls:''},{k:'te',n:'Ejecutado',c:C.ejec,w:7,cls:''},{k:'ti',n:'IN (bajada)',c:C.in,w:4,cls:''},
 {k:'to',n:'OUT (subida)',c:C.out,w:4,cls:''},{k:'tm',n:'Maestro BD survey',c:C.mae,w:5,cls:''},{k:'lbl',n:'Collar + etiquetas',c:'#E6F1FF',cls:''}];
const LON={tp:true,te:true,ti:true,to:true,tm:true,lbl:true};let vis=new Set(cur?[cur]:[]);
function renderLayers(){const h=H[cur]||{};document.getElementById('layers').innerHTML=LAY.map(l=>{const has=l.k==='lbl'||(h[l.k]&&h[l.k].length);
 return `<label class="chk ${has?'':'dis'}" style="--sw:${l.c}" title="${has?'':'No disponible para '+cur}"><input type="checkbox" ${LON[l.k]?'checked':''} onchange="LON['${l.k}']=this.checked;draw3d()"><span class="box"></span>
 ${l.k==='lbl'?'<span style="width:26px;text-align:center;color:#fff">◆</span>':`<span class="ln ${l.cls}" style="--sw:${l.c}"></span>`}${l.n}${has?'':' <span class="badge">sin dato</span>'}</label>`}).join('')}
function renderHList(){const q=document.getElementById('hSearch').value.toLowerCase();
 document.getElementById('hlist').innerHTML=D.filter(h=>h.id.toLowerCase().includes(q)).map(h=>`<label class="chk" style="--sw:${h.id===cur?'#818CF8':C.ejec}"><input type="checkbox" ${vis.has(h.id)?'checked':''} onchange="togHole('${h.id}',this.checked)"><span class="box"></span>${h.id}${h.id===cur?' ◂':''}<span class="dot" style="background:${col(h.res.Estado)}"></span></label>`).join('');
 document.getElementById('nVis').textContent=`${vis.size}/${D.length}`}
function togHole(id,on){on?vis.add(id):vis.delete(id);renderHList();draw3d()}
function visSet(m){vis=m==='all'?new Set(D.map(h=>h.id)):m==='none'?new Set():new Set([cur]);renderHList();draw3d()}
/* WebGL usa float32: con UTM (8.7e6) las líneas se cortan. Se dibuja en coordenadas locales (X−X0, Y−Y0) y el tooltip muestra la UTM real. */
let X0=0,Y0=0;
function setRef(hs){const c=hs.filter(h=>h.collar.ok);if(!c.length){X0=hs.length?hs[0].collar.x:0;Y0=hs.length?hs[0].collar.y:0;return}
 X0=Math.floor(Math.min(...c.map(h=>h.collar.x))/100)*100;Y0=Math.floor(Math.min(...c.map(h=>h.collar.y))/100)*100}
const nf=v=>v.toLocaleString('es-PE',{minimumFractionDigits:2,maximumFractionDigits:2});
function tr3(h,l,first,multi){const a=h[l.k];const hi=h.id===cur;return{type:'scatter3d',mode:'lines',name:l.n,legendgroup:l.k,showlegend:first,
 x:a.map(p=>p[0]-X0),y:a.map(p=>p[1]-Y0),z:a.map(p=>p[2]),line:{color:l.c,width:multi&&!hi?Math.max(3,l.w-3):l.w},opacity:multi&&!hi?.8:1,
 text:a.map(p=>`<b>${h.id}</b> · ${l.n}<br>MD ${p[3]} m<br>Este ${nf(p[0])}<br>Norte ${nf(p[1])}<br>Cota ${nf(p[2])}`),hovertemplate:'%{text}<extra></extra>'}}
function draw3d(){let hs=D.filter(h=>vis.has(h.id));const sinCol=hs.length>1?hs.filter(h=>!h.collar.ok).map(h=>h.id):[];
 if(sinCol.length)hs=hs.filter(h=>h.collar.ok);const multi=hs.length>1,tr=[];setRef(hs);
 LAY.filter(l=>l.k!=='lbl'&&LON[l.k]).forEach(l=>{let first=true;hs.forEach(h=>{if(h[l.k]&&h[l.k].length){tr.push(tr3(h,l,first,multi));first=false}})});
 if(LON.lbl&&hs.length)tr.push({type:'scatter3d',mode:'markers+text',name:'Collar',x:hs.map(h=>h.collar.x-X0),y:hs.map(h=>h.collar.y-Y0),z:hs.map(h=>h.collar.z),text:hs.map(h=>h.id),textposition:'top center',
  marker:{size:5,color:'#E6F1FF',symbol:'diamond',line:{color:C.ejec,width:1}},textfont:{size:11,color:'#E6F1FF',family:'JetBrains Mono'},hovertemplate:'%{text}<br>Collar<extra></extra>'});
 const notas=[];if(sinCol.length)notas.push(`Sin collar (no se dibujan en vista múltiple): ${sinCol.join(', ')}`);
 const hc=H[cur];if(hs.length===1&&hc&&!hc.tp.length)notas.push(`${cur}: sin programa → no hay traza programada`);
 if(hs.length===1&&hc&&!hc.collar.ok)notas.push(`${cur}: sin collar → origen local 0,0,0`);
 document.getElementById('n3d').textContent=notas.join(' · ');
 const ax=t=>({title:{text:t,font:{color:C.ejec,size:12}},backgroundcolor:'rgba(8,20,40,.9)',gridcolor:'rgba(56,189,248,.18)',zerolinecolor:'rgba(56,189,248,.3)',showbackground:true,color:'#8FA6BF',tickfont:{family:'JetBrains Mono',size:10}});
 Plotly.react('plot3d',tr,{paper_bgcolor:'#06101F',plot_bgcolor:'#06101F',font:{color:'#CFE6FF',family:'Rajdhani'},margin:{l:0,r:0,t:30,b:0},
  legend:{orientation:'h',y:1.04,x:0,bgcolor:'rgba(0,0,0,0)',font:{size:13}},
  annotations:hs.length?[]:[{text:'Activa al menos un sondaje en el panel SONDAJES',showarrow:false,font:{size:16,color:'#8FA6BF'},xref:'paper',yref:'paper',x:.5,y:.5}],
  scene:{aspectmode:document.getElementById('esc3d').value,xaxis:ax(`Este − ${X0.toLocaleString('es-PE')} m`),yaxis:ax(`Norte − ${Y0.toLocaleString('es-PE')} m`),zaxis:ax('Cota (m)'),camera:{eye:{x:1.6,y:1.6,z:.9}}}},{responsive:true,displaylogo:false})}
function selHole(id,scroll){const prev=cur;cur=id;sh.value=id;const h=H[id],r=h.res;
 if(vis.size<=1||(vis.size===1&&vis.has(prev)))vis=new Set([id]);else vis.add(id);
 
 const m=[['Plataforma',r.Plataforma||'—'],['Este (X)',fmt(h.collar.x,3)],['Norte (Y)',fmt(h.collar.y,3)],['Cota (Z)',fmt(h.collar.z,3)],['Prof prog / ejec (m)',fmt(r.Prof_Programada,1)+' / '+fmt(r.Prof_Ejecutada,1)],
 ['Dip prog / ejec fondo',fmt(r.Dip_Prog)+' / '+fmt(r.Dip_Ejec_Fondo)],['Az prog / ejec fondo',fmt(r.Az_Prog)+' / '+fmt(r.Az_Ejec_Fondo)],['Δ Dip / Δ Az fondo (°)',fmt(r.Delta_Dip_Fondo,3)+' / '+fmt(r.Delta_Az_Fondo,3)],
 ['Desv 3D al fondo (m)',fmt(r.Desv_3D_Fondo_m)],['Desv H / V (m)',fmt(r.Desv_Horizontal_m)+' / '+fmt(r.Desv_Vertical_m)],['Desv % profundidad',fmt(r.Desv_pct_Prof)+' %'],
 ['Alertas',r.N_Alertas],['Validación maestro',r.Validacion_Maestro],['Etapa / fuente',r.Etapa_Usada+' / '+r.Fuente_Ejecutado]];
 if(r.Observaciones)m.push(['Observaciones',r.Observaciones]);
 document.getElementById('mini').innerHTML=m.map(x=>`<div><span>${x[0]}</span><b>${x[1]}</b></div>`).join('');
 document.getElementById('alerts').innerHTML=h.alerts.map(a=>`<li>⚠ ${a.Tipo_Control} ${a.Desde_m===a.Hasta_m?'@ '+fmt(a.Hasta_m,0):fmt(a.Desde_m,0)+'–'+fmt(a.Hasta_m,0)} m · ${fmt(a.Valor_deg,3)}° &gt; ${fmt(a.Limite_deg,2)}°</li>`).join('');
 if(cDip)cDip.destroy();if(cAz)cAz.destroy();
 cDip=lineChart('cDip',h,'dip',h.prog.dip,'Dip (°)');cAz=lineChart('cAz',h,'az',h.prog.az,'Azimuth (°)');
 document.getElementById('hAz').textContent='Azimuth — Programado vs. Ejecutado'+(P.vertical?' · referencial (vertical)':'');
 renderRev();renderLayers();renderHList();draw3d();renderTabla();if(scroll)document.getElementById('ficha').scrollIntoView({behavior:'smooth'})}
async function imprimir(){const keep=new Set(vis);vis=new Set([cur]);draw3d();
 try{const url=await Plotly.toImage('plot3d',{format:'png',width:1500,height:620});document.getElementById('img3d').src=url}catch(e){}
 setTimeout(()=>{window.print();vis=keep;renderHList();draw3d()},300)}
renderTabla();updKpiAcc();if(cur)selHole(cur);
/* ---------- arranque HUD ---------- */
document.getElementById('syslog').innerHTML=[
 `<b>&gt;</b> Motor de validación ............ <span class="okk">EN LÍNEA</span>`,
 `<b>&gt;</b> Cobertura del programa ......... ${K.prog_con_survey}/${K.prog_total} con survey`,
 `<b>&gt;</b> Sondajes evaluados ............. ${K.sondajes}`,
 `<b>&gt;</b> Conformes / Observados / No conf. <span class="okk">${K.conformes}</span> / <span class="ww">${K.observados}</span> / <span class="bb">${K.no_conformes}</span>`,
 `<b>&gt;</b> Alertas fuera de tolerancia .... <span class="${K.alertas?'bb':'okk'}">${K.alertas}</span>  (tol. ${P.tolerancia}°/100 m)`,
 `<b>&gt;</b> Coincidencia con maestro ....... ${K.pct_maestro_ok===null?'—':K.pct_maestro_ok+'%'}`,
 `<b>&gt;</b> Desviación 3D máx. al fondo .... ${fmt(K.desv_max)} m`,
 `<b>&gt;</b> Desurvey ....................... Minimum Curvature`].join('<br>');
let _sp=false;function cerrarSplash(){if(_sp)return;_sp=true;const e=document.getElementById('splash');e.classList.add('off');setTimeout(()=>e.remove(),800)}
(function(){const red=window.matchMedia&&matchMedia('(prefers-reduced-motion: reduce)').matches;if(red){cerrarSplash();return}
 const L=[`> Inicializando núcleo SURVEY·3D ...`,`> Cargando ${K.registros.toLocaleString('es-PE')} registros · ${K.sondajes} sondajes ... OK`,`> Desurvey Minimum Curvature ... OK`,
  `> Validación vs. maestro y programa ... OK`,`> ${K.no_conformes} no conformes · ${K.observados} observados · ${K.conformes} conformes`,`> Sistema listo.`];
 const pre=document.getElementById('boot');let i=0,c=0;(function typ(){if(_sp)return;if(i>=L.length){setTimeout(cerrarSplash,700);return}
  pre.textContent+=L[i][c++]||'';if(c>L[i].length){pre.textContent+='\n';i++;c=0;setTimeout(typ,120)}else setTimeout(typ,9)})()})();
</script></body></html>"""

# En un notebook (Colab/Jupyter) no existe __file__: se usa la carpeta actual (allí no hay vendor/ y el reporte usa CDN)
VENDOR_DIR = (Path(globals()["__file__"]).resolve().parent if "__file__" in globals() else Path.cwd()) / "vendor"
CDN_CHART = '<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js"></script>'
CDN_PLOTLY = '<script src="https://cdnjs.cloudflare.com/ajax/libs/plotly.js/2.27.0/plotly.min.js"></script>'

def _incrustar_librerias(html):
    """Reemplaza los CDN por las librerías locales (reporte 100 % offline, ~3.8 MB más)."""
    for cdn, fn in ((CDN_CHART, "chart.umd.min.js"), (CDN_PLOTLY, "plotly.min.js")):
        f = VENDOR_DIR / fn
        if f.exists():
            js = f.read_text(encoding="utf-8").replace("</script>", "<\\/script>")
            html = html.replace(cdn, "<script>" + js + "</script>")
    return html

def construir_html(js_holes, kpi, params, offline=False):
    def _clean(o):
        if isinstance(o, dict): return {k: _clean(v) for k, v in o.items()}
        if isinstance(o, (list, tuple)): return [_clean(v) for v in o]
        if isinstance(o, (np.integer,)): return int(o)
        if isinstance(o, (np.floating, float)): return None if np.isnan(o) else float(o)
        if isinstance(o, np.bool_): return bool(o)
        return o
    html = (HTML_TEMPLATE.replace("__DATA__", json.dumps(_clean(js_holes), ensure_ascii=False))
            .replace("__KPI__", json.dumps(_clean(kpi))).replace("__PARAMS__", json.dumps(_clean(params), ensure_ascii=False))
            .replace("__FECHA__", params["fecha"]).replace("__HUD_CSS__", HUD_CSS).replace("__HUDMINI__", HUD_MINI)
            .replace("__HUD2__", hud_html("SURVEY·3D", "VALIDACIÓN COMPLETADA")).replace("__HUD__", hud_html("SURVEY·3D", "INICIALIZANDO SISTEMA")))
    return _incrustar_librerias(html) if offline else html

# ==============================================================================================
#  INTERFAZ GOOGLE COLAB (ipywidgets)
# ==============================================================================================
def lanzar_interfaz():
    import ipywidgets as W
    from IPython.display import display, HTML as _H
    try:
        from google.colab import files as _files, drive as _drive
        EN_COLAB = True
    except Exception:
        EN_COLAB = False
    raiz = "/content/drive/MyDrive" if os.path.isdir("/content/drive/MyDrive") else ("/content" if os.path.isdir("/content") else os.getcwd())

    class Browse:
        """Explorador de archivos/carpetas sobre el sistema de archivos de Colab (incluye Google Drive montado)."""
        def __init__(self, titulo, exts, multi=False, carpeta=False, ayuda=""):
            self.exts, self.multi, self.carpeta = tuple(exts), multi, carpeta
            self.dir = raiz; self.sel = []
            self.txt = W.Textarea(placeholder="Ruta(s) — una por línea" if multi else "Ruta", layout=W.Layout(width="100%", height="60px" if multi else "34px"))
            self.btn = W.Button(description="📂 Browse", button_style="info", layout=W.Layout(width="110px"),
                                tooltip="Explorar Google Drive / Colab")
            # Selector de archivos del PC (abre el explorador de Windows). Para ZIP muy grandes conviene Google Drive.
            self.up = None if carpeta else W.FileUpload(accept=",".join(exts), multiple=multi, description="⬆ Subir desde PC",
                                                        button_style="warning", layout=W.Layout(width="170px"))
            if self.up is not None: self.up.observe(self._subido, names="value")
            self.lista = (W.SelectMultiple if multi else W.Select)(options=[], rows=9, layout=W.Layout(width="100%"))
            self.ruta_lbl = W.HTML()
            self.b_up = W.Button(description="⬆ Subir nivel", layout=W.Layout(width="120px"))
            self.b_ok = W.Button(description=("✔ Usar esta carpeta" if carpeta else ("✔ Agregar seleccionados" if multi else "✔ Seleccionar")),
                                 button_style="success", layout=W.Layout(width="190px"))
            self.b_all = W.Button(description="➕ Agregar todos (.csv/.zip) de la carpeta", layout=W.Layout(width="290px"))
            self.b_new = W.Text(placeholder="nueva subcarpeta…", layout=W.Layout(width="180px"))
            self.b_mk = W.Button(description="Crear", layout=W.Layout(width="70px"))
            self.b_clr = W.Button(description="🗑 Limpiar", layout=W.Layout(width="100px"))
            extras = [self.b_up, self.b_ok]
            if multi: extras += [self.b_all, self.b_clr]
            if carpeta: extras += [self.b_new, self.b_mk]
            self.panel = W.VBox([self.ruta_lbl, self.lista, W.HBox(extras)], layout=W.Layout(display="none", border="1px solid #d0d7e2", padding="6px"))
            self.btn.on_click(lambda _: self._toggle()); self.b_up.on_click(lambda _: self._ir(str(Path(self.dir).parent)))
            self.b_ok.on_click(lambda _: self._ok()); self.b_all.on_click(lambda _: self._all()); self.b_clr.on_click(lambda _: setattr(self.txt, "value", ""))
            self.b_mk.on_click(lambda _: self._mk())
            self.lista.observe(self._nav, names="value")
            self.widget = W.VBox([W.HTML(f"<b style='color:#1F3A5F'>{titulo}</b> <span style='color:#667085;font-size:12px'>{ayuda}</span>"),
                                  W.HBox([self.txt, self.btn] + ([self.up] if self.up is not None else []), layout=W.Layout(width="100%")), self.panel],
                                 layout=W.Layout(margin="4px 0 10px 0"))
        def _toggle(self):
            vis = self.panel.layout.display == "none"; self.panel.layout.display = "flex" if vis else "none"
            if vis: self._ir(self.dir)
        def _ir(self, d):
            if not os.path.isdir(d): return
            self.dir = d; self.ruta_lbl.value = f"<code>{d}</code>"
            try: ents = sorted(os.listdir(d), key=str.lower)
            except Exception: ents = []
            dirs = [("📁 " + e, os.path.join(d, e)) for e in ents if os.path.isdir(os.path.join(d, e)) and not e.startswith(".")]
            fil = [] if self.carpeta else [("📄 " + e, os.path.join(d, e)) for e in ents if e.lower().endswith(self.exts)]
            self.lista.unobserve(self._nav, names="value")
            self.lista.options = dirs + fil
            self.lista.value = () if self.multi else None
            self.lista.observe(self._nav, names="value")
        def _nav(self, ch):
            v = ch["new"]; vs = v if isinstance(v, tuple) else ([v] if v else [])
            if len(vs) == 1 and os.path.isdir(vs[0]) and not self.multi: self._ir(vs[0])
            elif self.multi and len(vs) == 1 and os.path.isdir(vs[0]): self._ir(vs[0])
            elif not self.multi and vs and os.path.isfile(vs[0]): self.txt.value = vs[0]
        def _ok(self):
            if self.carpeta: self.txt.value = self.dir; self.panel.layout.display = "none"; return
            v = self.lista.value; vs = list(v) if isinstance(v, tuple) else ([v] if v else [])
            vs = [x for x in vs if os.path.isfile(x)]
            if self.multi:
                cur = [l for l in self.txt.value.splitlines() if l.strip()]
                self.txt.value = "\n".join(dict.fromkeys(cur + vs))
            elif vs:
                self.txt.value = vs[0]; self.panel.layout.display = "none"
        def _all(self):
            cur = [l for l in self.txt.value.splitlines() if l.strip()]
            nuevos = [os.path.join(self.dir, e) for e in sorted(os.listdir(self.dir)) if e.lower().endswith(self.exts)]
            self.txt.value = "\n".join(dict.fromkeys(cur + nuevos))
        def _subido(self, ch):
            """Guarda en /content/entrada lo subido desde el PC (compatible con ipywidgets 7 y 8)."""
            v = ch["new"]
            if not v: return
            items = ([{"name": k, "content": d["content"]} for k, d in v.items()] if isinstance(v, dict)
                     else [{"name": d["name"], "content": d["content"]} for d in v])
            os.makedirs("/content/entrada" if os.path.isdir("/content") else "entrada", exist_ok=True)
            base = "/content/entrada" if os.path.isdir("/content") else os.path.abspath("entrada")
            rutas = []
            for it in items:
                ruta = os.path.join(base, it["name"])
                with open(ruta, "wb") as f: f.write(bytes(it["content"]))
                rutas.append(ruta)
            if self.multi:
                cur = [l for l in self.txt.value.splitlines() if l.strip()]
                self.txt.value = "\n".join(dict.fromkeys(cur + rutas))
            else:
                self.txt.value = rutas[0]
        def _mk(self):
            n = self.b_new.value.strip()
            if n: p = os.path.join(self.dir, n); os.makedirs(p, exist_ok=True); self._ir(p); self.txt.value = p
        @property
        def valor(self):
            v = [l.strip() for l in self.txt.value.splitlines() if l.strip()]
            return v if self.multi else (v[0] if v else "")

    display(_H("<style>" + HUD_CSS + """.vs-hero{display:flex;gap:18px;align-items:center;background:radial-gradient(700px 300px at 20% 30%,rgba(14,116,144,.35),#050B18 70%);padding:14px;border-radius:14px;border:1px solid rgba(34,211,238,.3);box-shadow:0 0 30px rgba(34,211,238,.15)}
.vs-hero .hb{width:380px;flex:none}.vs-hero h2{margin:0;font-family:Orbitron,Rajdhani,'Segoe UI',sans-serif;font-weight:800;letter-spacing:.32em;font-size:28px;background:linear-gradient(90deg,#67E8F9,#38BDF8 55%,#A78BFA);-webkit-background-clip:text;background-clip:text;color:transparent}
.vs-hero .s1{color:#E6F1FF;font:700 15px 'Segoe UI',sans-serif;margin-top:6px}.vs-hero .s2{color:#7DF9FF;font:12.5px Consolas,monospace;margin-top:8px;line-height:1.7}</style>
<link href="https://fonts.googleapis.com/css2?family=Orbitron:wght@800&display=swap" rel="stylesheet">
<div class='vs-hero'><div class='hb'>""" + hud_html("SURVEY·3D", "MOTOR EN LÍNEA") + """</div><div><h2>SURVEY·3D</h2>
<div class='s1'>Minera Chinalco Perú S.A. · Validador QA/QC de Survey de Sondajes</div>
<div class='s2'>&gt; Compilación masiva .csv/.zip recursiva<br>&gt; Duplicados · Maestro · Programa<br>&gt; Desurvey 3D Minimum Curvature<br>&gt; Reporte gerencial · Fichas PDF por DDH · Excel de auditoría</div></div></div>"""))
    b_drive = W.Button(description="🔗 Montar Google Drive", button_style="warning", layout=W.Layout(width="200px"))
    st_drive = W.HTML("<span style='color:#667085'>Monta Drive para navegar tus carpetas. Los archivos subidos con la Celda 2 están en <code>/content/entrada</code>.</span>")
    def _mount(_):
        if not EN_COLAB: st_drive.value = "No se detectó Google Colab."; return
        _drive.mount("/content/drive"); st_drive.value = "<b style='color:#2E9E6A'>✔ Drive montado en /content/drive/MyDrive</b>"
        for b in (b1, b2, b3, b4, b5): b.dir = "/content/drive/MyDrive"
    b_drive.on_click(_mount)

    XL = (".csv", ".xlsx", ".xlsm", ".xls")
    b1 = Browse("Browse 1 — Archivo Maestro de Survey (opcional)", XL, ayuda="(.csv .xlsx .xlsm .xls) · Hole ID, Depth, Dip, Azimuth · se busca la hoja «Survey»; si queda vacío se omite la validación contra maestro")
    b2 = Browse("Browse 2 — Archivo de Collar (opcional)", XL, ayuda="(.csv .xlsx .xlsm .xls) · Hole_ID, Este/X, Norte/Y, Cota/Z, Max_Depth · si queda vacío se usa ESTE/NORTE/ELEV del Plan (Browse 4)")
    b3 = Browse("Browse 3 — Carga masiva de validación", (".csv", ".zip"), multi=True, ayuda="(.csv y/o .zip, múltiples) · los ZIP se recorren recursivamente, incluso ZIP dentro de ZIP")
    b4 = Browse("Browse 4 — Programa de Sondajes / Plan DDH", XL, ayuda="(.xlsx .xlsm .xls .csv) · p. ej. DDH_Avance_Plan_MREDP_2026 · hoja DDH: DDHID, PLAT, ESTE, NORTE, ELEV, LENGTH, DIP, AZIMUTH · plataformas sin DDHID se omiten")
    b5 = Browse("Browse 5 — Ruteo de salida (carpeta destino)", (), carpeta=True, ayuda="se crearán compilado.csv, duplicados/, fichas_pdf/, Excel y HTML")
    b5.txt.value = "/content/salida_validacion_survey"

    op = W.ToggleButtons(options=["Tajo Abierto (Open Pit)", "Subterránea / Inclinado (Vetas)"], button_style="", layout=W.Layout(width="auto"))
    vert = W.Checkbox(value=True, description="Sondajes verticales (Azimuth no crítico; solo se controla el Dip)", indent=False, layout=W.Layout(width="auto"))
    tol = W.BoundedFloatText(value=1.0, min=0.01, max=45, step=0.1, description="Tolerancia (°/100 m):", style={"description_width": "150px"}, layout=W.Layout(width="260px"))
    def _op(ch):
        if ch["new"].startswith("Subterr"): vert.value = False; vert.disabled = True
        else: vert.disabled = False; vert.value = True
    op.observe(_op, names="value")
    modo = W.Dropdown(options=[("Promedio IN/OUT", "PROMEDIO"), ("Solo IN (bajada)", "IN"), ("Solo OUT (subida)", "OUT")], value="PROMEDIO",
                      description="Lectura ejecutada:", style={"description_width": "130px"})
    etapa = W.Dropdown(options=["FINAL", "CONTROL"], value="FINAL", description="Etapa preferida:", style={"description_width": "130px"})
    clave = W.Dropdown(options=[("Literal: Col A tal cual + Depth + Dip + Az", "LITERAL"), ("Normalizado: ID de sondaje unificado + Depth + Dip + Az", "NORMALIZADO")],
                       value="LITERAL", description="Clave duplicados:", style={"description_width": "130px"}, layout=W.Layout(width="520px"))
    tmd = W.FloatText(value=0.05, description="Tol. Maestro Dip (°):", style={"description_width": "150px"}, layout=W.Layout(width="250px"))
    tma = W.FloatText(value=0.5, description="Tol. Maestro Az (°):", style={"description_width": "150px"}, layout=W.Layout(width="250px"))
    patron = W.Text(value=r"([A-Za-z]{2,4})[-_ ]?(\d{2})[-_ ]?(\d{2,3})[-_ ]?(\d{1,3})", description="Regex ID sondaje:",
                    style={"description_width": "130px"}, layout=W.Layout(width="620px"))
    avanz = W.Accordion(children=[W.VBox([W.HBox([modo, etapa]), clave, W.HBox([tmd, tma]), patron,
        W.HTML("<span style='color:#667085;font-size:12px'>El regex unifica variantes como <code>ms_MR26017-11-Final</code>, <code>MR-26027-11_IN</code>, "
               "<code>Mr26011-11</code>, <code>MR2608-11</code> → <code>MR26017-11</code>, <code>MR26008-11</code>. Déjalo vacío para usar el ID tal cual (quitando prefijos ms_/cs_ y sufijos _IN/_OUT).</span>")])])
    avanz.set_title(0, "⚙ Parámetros avanzados")
    params_box = W.VBox([W.HTML("<b style='color:#1F3A5F'>Parámetros operativos</b>"), op, vert, tol, avanz],
                        layout=W.Layout(border="1px solid #d0d7e2", padding="10px", margin="6px 0"))
    run = W.Button(description="▶ PROCESAR", button_style="success", layout=W.Layout(width="200px", height="42px"))
    log_out = W.Output(layout=W.Layout(border="1px solid #d0d7e2", max_height="260px", overflow="auto", padding="6px"))
    res_box = W.VBox()
    estado = {}

    def _descargar(p):
        if EN_COLAB: _files.download(str(p))
        else: print("Archivo:", p)

    def _procesar(_):
        log_out.clear_output(); res_box.children = []
        faltan = [n for n, v in (("Validación", b3.valor), ("Programa / Plan DDH", b4.valor), ("Salida", b5.valor)) if not v]
        with log_out:
            if faltan: print("✖ Falta seleccionar:", ", ".join(faltan)); return
            cfg = {"maestro": b1.valor, "collar": b2.valor, "validacion": b3.valor, "programa": b4.valor, "salida": b5.valor,
                   "operacion": op.value, "vertical": vert.value, "tolerancia": tol.value, "modo_ejecutado": modo.value,
                   "etapa_preferida": etapa.value, "clave_duplicados": clave.value, "tol_maestro_dip": tmd.value,
                   "tol_maestro_az": tma.value, "patron_hole": patron.value.strip()}
            run.disabled = True
            try:
                r = ejecutar_pipeline(cfg); estado["r"] = r
            except Exception as e:
                print("✖ Error:", e); traceback.print_exc(); run.disabled = False; return
            run.disabled = False
        k = r["kpi"]
        kp = W.HTML(f"""<div style='display:flex;gap:10px;flex-wrap:wrap;margin:8px 0'>{''.join(
            f"<div style='background:#fff;border-top:3px solid {c};border-radius:8px;padding:8px 14px;box-shadow:0 1px 3px #0002'><div style='font-size:22px;font-weight:700;color:{c}'>{v}</div><div style='font-size:11px;color:#667085'>{l}</div></div>"
            for v, l, c in [(k['sondajes'], 'Sondajes', '#1F3A5F'), (k['conformes'], 'Conformes', '#2E9E6A'), (k['observados'], 'Observados', '#D9A400'),
                            (k['no_conformes'], 'No conformes', '#D9534F'), (k['alertas'], 'Alertas', '#D9534F'), (k['registros'], 'Registros compilados', '#1F3A5F'),
                            (k['dup_registros'], 'Duplicados aislados', '#D9A400'), (k['desv_max'], 'Desv. 3D máx (m)', '#1F3A5F')])}</div>""")
        bz = W.Button(description="⬇ ZIP con todos los entregables", button_style="primary", layout=W.Layout(width="260px"))
        bx = W.Button(description="⬇ Excel (.xlsx)", layout=W.Layout(width="150px"))
        bh = W.Button(description="⬇ Reporte HTML", layout=W.Layout(width="150px"))
        bc = W.Button(description="⬇ compilado.csv", layout=W.Layout(width="150px"))
        bz.on_click(lambda _: _descargar(r["zip"])); bx.on_click(lambda _: _descargar(r["excel"]))
        bh.on_click(lambda _: _descargar(r["html"])); bc.on_click(lambda _: _descargar(r["compilado"]))
        ids = list(r["contexto"]["holes"].keys())
        dd = W.Dropdown(options=ids, description="DDH:", layout=W.Layout(width="260px"))
        bp = W.Button(description="📄 Generar y descargar ficha PDF", button_style="warning", layout=W.Layout(width="260px"))
        ball = W.Button(description="📚 PDF combinado (todos)", layout=W.Layout(width="200px"))
        def _pdf(_):
            p = generar_fichas_pdf(r["contexto"], [dd.value])[0]; _descargar(p)
        bp.on_click(_pdf); ball.on_click(lambda _: _descargar(r["contexto"]["pdf_dir"] / "Fichas_DDH_Todas.pdf"))
        bprev = W.Button(description="👁 Vista previa del reporte", layout=W.Layout(width="220px"))
        prev = W.Output()
        def _prev(_):
            with prev:
                prev.clear_output()
                import html as _html
                display(_H(f"<iframe srcdoc=\"{_html.escape(r['html'].read_text(encoding='utf-8'))}\" style='width:100%;height:900px;border:1px solid #ccc;border-radius:8px'></iframe>"))
        bprev.on_click(_prev)
        res_box.children = [W.HTML(f"<h3 style='color:#1F3A5F;margin:10px 0 0'>Resultados</h3><span style='color:#667085'>Guardado en <code>{r['salida']}</code></span>"),
                            kp, W.HBox([bz, bx, bh, bc]), W.HTML("<b>Ficha técnica por DDH</b>"), W.HBox([dd, bp, ball]), bprev, prev]

    run.on_click(_procesar)
    display(W.VBox([W.HBox([b_drive, st_drive]), b1.widget, b2.widget, b3.widget, b4.widget, b5.widget, params_box, run, log_out, res_box]))

if __name__ == "__main__":
    try:
        get_ipython  # noqa: F821  — solo lanza la interfaz dentro de un notebook
        lanzar_interfaz()
    except NameError:
        pass
