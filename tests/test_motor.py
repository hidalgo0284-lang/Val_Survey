"""Pruebas del motor de SURVEY·3D (se ejecutan en GitHub Actions con: pytest -q)."""
import sys
from pathlib import Path

import numpy as np
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from survey3d.motor import min_curvature, normalizar_hole, wrap180, circmean_deg  # noqa: E402

PATRON = r"([A-Za-z]{2,4})[-_ ]?(\d{2})[-_ ]?(\d{2,3})[-_ ]?(\d{1,3})"


def test_vertical_baja_en_z():
    tr = min_curvature([0, 100, 200], [-90, -90, -90], [0, 0, 0], 1000, 2000, 4000)
    assert tr.Z.iloc[-1] == pytest.approx(3800, abs=1e-6)
    assert tr.X.iloc[-1] == pytest.approx(1000, abs=1e-6)
    assert tr.Y.iloc[-1] == pytest.approx(2000, abs=1e-6)


def test_inclinado_45_hacia_el_este():
    tr = min_curvature([0, 100], [-45, -45], [90, 90], 0, 0, 0)
    assert tr.X.iloc[-1] == pytest.approx(100 * np.sqrt(2) / 2, rel=1e-6)
    assert tr.Z.iloc[-1] == pytest.approx(-100 * np.sqrt(2) / 2, rel=1e-6)
    assert tr.Y.iloc[-1] == pytest.approx(0, abs=1e-6)


def test_extiende_hasta_profundidad_final():
    tr = min_curvature([10, 50], [-60, -60], [0, 0], 0, 0, 0, prof_final=120)
    assert tr.MD.iloc[0] == 0 and tr.MD.iloc[-1] == 120


@pytest.mark.parametrize("raw,esperado", [
    ("ms_MR-2600411-FINAL", "MR26004-11"), ("ms_MR2608-11-Final", "MR26008-11"),
    ("MR-26027-11_IN", "MR26027-11"), ("Mr26011-11_OUT", "MR26011-11"),
    ("cs_MR26030-11controll_standardrep_IN", "MR26030-11"), ("MR26002-11", "MR26002-11"),
])
def test_normalizar_hole(raw, esperado):
    assert normalizar_hole(raw, PATRON) == esperado


def test_angulos():
    assert wrap180(350 - 10) == pytest.approx(-20)
    assert circmean_deg([355, 5]) in (pytest.approx(0, abs=1e-6), pytest.approx(360, abs=1e-6))


def test_flujo_completo(tmp_path):
    import app
    assert app.main_selftest(str(tmp_path)) == 0
    assert (tmp_path / "SELFTEST_OK.txt").exists()


def test_sin_maestro_y_collar_desde_programa(tmp_path):
    """Plan DDH como programa + collar, sin maestro: debe validar igual y no marcar OBSERVADO por falta de maestro."""
    import app
    from survey3d.motor import ejecutar_pipeline
    app.main_selftest(str(tmp_path / "base"))
    ent = tmp_path / "base" / "entrada"
    r = ejecutar_pipeline({"maestro": "", "collar": "", "programa": str(ent / "DDH_Avance_Plan_TEST.xlsx"),
                           "validacion": [str(ent / "SURVEY_TEST.zip")], "salida": str(tmp_path / "s2"),
                           "operacion": "Tajo Abierto (Open Pit)", "vertical": True, "tolerancia": 5.0,
                           "patron_hole": PATRON}, log=lambda m: None)
    assert r["kpi"]["pct_maestro_ok"] is None
    assert (r["resumen"]["Validacion_Maestro"] == "NO EVALUADO (sin maestro)").all()
    assert r["kpi"]["observados"] == 0
