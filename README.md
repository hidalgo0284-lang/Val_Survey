<p align="center"><img src="assets/survey3d.png" width="120" alt="SURVEY·3D"></p>

<h1 align="center">SURVEY·3D</h1>
<p align="center"><b>Validación de Desviación de Sondajes · Programado vs. Ejecutado</b><br>
Minera Chinalco Perú S.A. · Geología de Recursos · Uso interno</p>

---

Aplicación de escritorio para Windows que valida la base de datos de **survey** (desviación) de sondajes diamantinos y su **trayectoria 3D**, y genera los entregables de reporte para Gerencia.

## Qué hace

| Paso | Detalle |
|---|---|
| **Compilación** | Lee `.csv` sueltos, carpetas y `.zip` (recorre todas las subcarpetas, incluso ZIP dentro de ZIP) y genera `compilado.csv`. Omite y registra los CSV crudos del instrumento. |
| **Duplicados** | Aísla los archivos con nombre repetido y los registros exactos (Sondaje + Depth + Dip + Azimuth) en `duplicados/`. |
| **Validación** | Coteja cada estación contra el **Maestro** y el **Programa**: Δ Dip = Dip ejec − Dip prog, Δ Azimuth = Az ejec − Az prog. |
| **Desurvey 3D** | Método *Minimum Curvature* con el **Collar**: trazas Programado, Ejecutado, IN, OUT y Maestro BD; desviación espacial al fondo. |
| **Tolerancia** | Editable (por defecto 1.0°/100 m). Control por tramo de 100 m y acumulado. Con "sondajes verticales" activo, solo se controla el Dip. |
| **Entregables** | Reporte gerencial HTML interactivo (KPIs, tabla con aceptación del revisor, gráficos Dip/Azimuth, vista 3D con capas), fichas PDF por DDH, Excel de auditoría y ZIP con todo. |

## Instalación para usuarios (sin Python)

1. Entra a **Releases** del repositorio y descarga `Survey3D-vX.Y.Z-win64.zip`.
2. Descomprímelo en una carpeta, por ejemplo `C:\Apps\Survey3D\`.
3. Ejecuta **`Survey3D.exe`**. Puedes crear un acceso directo en el escritorio.

> Requiere Windows 10/11 con **Microsoft Edge WebView2 Runtime**, que ya viene instalado en Windows 11 y en la mayoría de equipos con Windows 10. Si la ventana sale en blanco, instálalo desde la página oficial de Microsoft.
> Si Windows SmartScreen muestra un aviso, elige *Más información → Ejecutar de todas formas* (el .exe no está firmado digitalmente).

## Uso

1. **01 Maestro** *(opcional)*: base de datos de survey (`Hole ID, Depth, Dip, Azimuth`). Si es un libro Excel, se busca la hoja «Survey». Sin maestro se omite esa validación.
2. **02 Collar** *(opcional)*: `Hole_ID, Este/X, Norte/Y, Cota/Z, Max_Depth`. Si queda vacío, se usa el collar del Plan (04).
3. **03 Archivos de validación**: `.csv`, `.zip` o carpetas completas.
4. **04 Programa / Plan DDH**: el Plan de sondajes (ver formato abajo) o una tabla `Sondaje, Dip, Azimuth, Profundidad`.
5. **05 Salida**: carpeta donde se guardan los entregables.
6. **06 Parámetros**: Tajo Abierto / Subterránea, sondajes verticales, tolerancia y opción de reporte offline.
7. **▶ INICIAR VALIDACIÓN**. Al terminar, abre los entregables desde el panel *Entregables* o genera la ficha PDF de cualquier DDH.

### Formato del Plan de sondajes

Se usa directamente el libro `DDH_Avance_Plan_MREDP_2026_vX.xlsx`. La app toma la hoja **DDH**, aunque el encabezado no esté en la primera fila:

| DDHID | PLAT | ESTE | NORTE | ELEV | LENGTH | DIP | AZIMUTH |
|---|---|---|---|---|---|---|---|
| MR26002-11 | EK-40 | 376220 | 8717720 | 4505 | 221.0 | -90 | 0 |

- Funciona como **Programa** (DIP, AZIMUTH, LENGTH = profundidad programada) y como **Collar** (ESTE, NORTE, ELEV).
- Las plataformas aún **sin DDHID** se omiten, y las demás hojas (cronograma, leyenda) se ignoran.
- Si un DDHID se repite, se usa la última fila y se avisa en el registro.
- Si el libro incorpora más adelante una hoja **Survey** (`Hole ID, Depth, Dip, Azimuth`), puede usarse también como Maestro (01). Las hojas de **Assay** no se usan en esta validación.

Los nombres de columnas se reconocen automáticamente en español e inglés (p. ej. `HOLEID / Sondaje / ID del Hoyo`, `AT / Depth / Profundidad`, `Rejilla azimut / Azimuth T`). La configuración se recuerda entre sesiones (`%APPDATA%\Survey3D\config.json`).

## Desarrollo

```bat
git clone https://github.com/<usuario>/Survey3D.git
cd Survey3D
ejecutar_desarrollo.bat        :: crea .venv, instala dependencias y abre la app
```

O manualmente con Python 3.11:

```bat
py -3.11 -m venv .venv
.venv\Scripts\activate
pip install -r requirements-build.txt
python app.py                  :: interfaz
python app.py --selftest out   :: prueba completa con datos sintéticos
pytest -q                      :: pruebas unitarias
```

Ejecución sin interfaz (automatización): `python app.py --cli config.json`, con un JSON que tenga las claves `maestro, collar, programa, validacion (lista), salida, operacion, vertical, tolerancia, reporte_offline`.

## Compilar el ejecutable

**Local:** ejecuta `build_exe.bat`. Crea el entorno, compila con PyInstaller, corre la auto-prueba sobre el `.exe` y genera `dist\Survey3D\Survey3D.exe` y `Survey3D-win64.zip`.

**Automático en GitHub (recomendado):** el flujo `.github/workflows/build-windows.yml` se ejecuta en cada *push* a `main`:
1. corre las pruebas en Linux;
2. compila el `.exe` en Windows y le hace la auto-prueba;
3. deja el `.zip` en *Actions → (ejecución) → Artifacts*.

Para publicar una versión:

```bat
git tag v1.0.0
git push origin v1.0.0
```

GitHub crea el **Release v1.0.0** con `Survey3D-v1.0.0-win64.zip` adjunto.

## Estructura

```
Survey3D/
├─ app.py                     Lanzador de escritorio (pywebview) + CLI + auto-prueba
├─ survey3d/
│  ├─ motor.py                Motor: compilación, duplicados, validación, desurvey, HTML, PDF, Excel
│  └─ vendor/                 Chart.js y Plotly.js para el reporte offline (licencia MIT)
├─ ui/index.html              Interfaz de la app (Centro de Control)
├─ assets/                    Ícono de la aplicación
├─ tests/test_motor.py        Pruebas (pytest)
├─ colab/                     Versión Google Colab (notebook + .py)
├─ datos/                     Tus datos locales (excluidos de Git)
├─ Survey3D.spec              Configuración de PyInstaller
├─ build_exe.bat              Compilación local
├─ ejecutar_desarrollo.bat    Ejecutar desde código
└─ .github/workflows/         Compilación y Release automáticos
```

## Confidencialidad

El `.gitignore` excluye `*.csv, *.xlsx, *.xls, *.xlsm, *.zip, *.pdf`, la carpeta `datos/` y las salidas, para que **ningún dato de la mina se suba al repositorio**. Se recomienda que el repositorio sea **privado**.

## Licencias de terceros

Chart.js (MIT) y Plotly.js (MIT) están incluidos en `survey3d/vendor/` con sus licencias. Dependencias Python: pandas, NumPy, openpyxl, xlrd, Matplotlib y pywebview (BSD/MIT), y PyInstaller (GPL con excepción de *bootloader*, que permite distribuir el ejecutable).
