"""Pruebas seguras (no abren SIREJ, no envían nada, no escriben en la Carpeta Roja)."""
import sqlite3
import sys
from pathlib import Path

import pytest
from pypdf import PdfReader

BASE = Path(__file__).resolve().parents[1]
DIR_32 = BASE / "32_CNS_10216050_EXCEPCION_NULIDAD_PRUEBAS_03DIC2026"
sys.path.insert(0, str(DIR_32))


@pytest.fixture(scope="module")
def memorial():
    import memorial_contundente_v2 as V
    return V


def test_gitignore_protege_credenciales():
    gi = (BASE / ".gitignore").read_text(encoding="utf-8")
    for patron in (".env", ".chrome_sirej_cdp/", "ACCESO_SIREJ_MANUAL.json"):
        assert patron in gi, f"Falta {patron} en .gitignore"


def test_env_con_permisos_restringidos():
    env = BASE / ".env"
    if not env.exists():
        pytest.skip(".env no existe")
    assert oct(env.stat().st_mode & 0o777) == "0o600"


def test_numeracion_romana(memorial):
    assert [memorial._rom(n) for n in (1, 4, 9, 14, 16)] == ["I", "IV", "IX", "XIV", "XVI"]


def test_estructura_memorial(memorial):
    secs = memorial.C.SECCIONES
    assert len(secs) == 15
    for i, (tit, pars) in enumerate(secs, start=1):
        assert tit.startswith(f"{memorial._rom(i)}. "), tit
        assert pars and all(p.strip() for p in pars)
    assert len(memorial.C.PETITORIO) >= 8


def test_datos_procesales_criticos(memorial):
    texto = memorial.C.EXORDIO + " ".join(" ".join(p) for _, p in memorial.C.SECCIONES)
    for dato in ("12740296", "224/2026", "1176350/2026", "5571820JCSG", "AV N° 223/2026", "MARZO 2022"):
        assert dato in texto, dato
    assert "5652794" not in texto, "C.I. incorrecto de Marvin Medrano"
    assert "no representante" in memorial.C.EXORDIO.lower() or "SIN ser representante" in memorial.C.EXORDIO


def test_pdf_sirej_bajo_limite():
    pdf = DIR_32 / "10216050_FIRMADO_CON_PRUEBAS_SIREJ.pdf"
    if not pdf.exists():
        pytest.skip("PDF no compilado")
    assert pdf.stat().st_size < 1.85 * 1024 * 1024
    r = PdfReader(str(pdf))
    w, h = float(r.pages[0].mediabox.width), float(r.pages[0].mediabox.height)
    assert abs(w - 595.3) < 1 and abs(h - 841.9) < 1, "No es A4"


def test_cerebro_db_accesible():
    db = BASE / "cerebro_sirej.db"
    con = sqlite3.connect(f"file:{db}?mode=ro", uri=True)
    n = con.execute("SELECT COUNT(*) FROM memoria_compartida_modelos").fetchone()[0]
    con.close()
    assert n > 0
