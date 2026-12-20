# Historial de versiones

## v1.1.0 — 2026-12-20
- Soporte del **Plan de sondajes** (formato `DDH_Avance_Plan_MREDP_2026`, hoja **DDH**: DDHID, PLAT, ESTE, NORTE, ELEV, LENGTH, DIP, AZIMUTH) como Programa y Collar a la vez.
- Selección automática de hoja por nombre (DDH / Plan / Programa, Collar, Survey) y de la fila de encabezado.
- Se omiten las plataformas sin DDHID asignado; aviso de DDHID repetidos en el programa.
- Collar opcional (se toma del Plan); con collar del Plan, LENGTH se usa solo como profundidad programada.
- Maestro de survey opcional (estado «NO EVALUADO (sin maestro)», sin penalizar el estado del sondaje).
- Nueva columna **Plataforma** y nuevo indicador **Cobertura del programa** (programados con survey / total) con hoja `Cobertura_Programa` en el Excel.

## v1.0.0 — 2026-12-20
- Primera versión de escritorio para Windows (pywebview + PyInstaller).
- Compilación masiva de .csv / .zip (recursivo, incluye ZIP anidados) en `compilado.csv`.
- Aislamiento de duplicados (nombre de archivo y registros exactos) en `duplicados/`.
- Validación contra Maestro y Programa; Δ Dip / Δ Azimuth por estación.
- Desurvey 3D Minimum Curvature: Programado, Ejecutado, IN, OUT y Maestro BD.
- Control de tolerancia por tramo de 100 m y acumulado; modo sondajes verticales.
- Reporte gerencial HTML (Chart.js + Plotly) con HUD animado, aceptación del revisor y opción offline.
- Fichas técnicas PDF por DDH y Excel de auditoría.
