#!/usr/bin/env python3
"""Envía por SIREJ-WEB (DOCUMENTOS EXTERNOS, sin ARCHIVO, sin WEBSI) el memorial de pericia documentológica al J13 Civil (10215380)."""
import json, sys, time, subprocess
from pathlib import Path
BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER"); D = BASE / "33_PERICIA_DOCUMENTOLOGICA_JUDICIAL_04DIC2026"
sys.path.insert(0, str(BASE)); sys.path.insert(0, str(D)); sys.argv = [sys.argv[0], "10215380"]
import construir_y_enviar_6_sirej_cns_pedro_sarah_03dic2026 as M
import memorial_pericia_documentologica as P
from pypdf import PdfReader
pdf = P.build(firmado=True)
mb = pdf.stat().st_size / 1048576
print(f"PDF firmado: {pdf.name} | {len(PdfReader(str(pdf)).pages)}p | {mb:.2f} MB")
assert mb < 1.85
item = {"orden": 1, "tag": "01_J13_10215380_PERICIA_DOCUMENTOLOGICA", "nurej": "10215380", "clonado": None, "es_sala": False,
        "forzar_lugar_secundario": False, "idunidad_objetivo": "18266013", "juzgado_objetivo_substr": "PUBLICO CIVIL 13",
        "juzgado_nombre": "Juzgado Público Civil y Comercial N° 13 (Sucre)",
        "caso": "VASER LIPO CENTER S.R.L. c/ Loayza y García — Pericia documentológica judicial", "pdf_sirej": pdf, "pdf": pdf,
        "mb_sirej": round(mb, 2), "cargos_prev": "",
        "descripcion": "PONE EN CONOCIMIENTO ESTUDIO PRELIMINAR PRIVADO Y SOLICITA PERICIA DOCUMENTOLOGICA JUDICIAL DE FIRMAS DE DEUDA CON DEPOSITO DE ORIGINALES E IMPRESORA"}
if "--enviar" not in sys.argv[1:] and "--enviar" not in __import__("os").environ.get("ENVIAR", ""):
    pass
from playwright.sync_api import sync_playwright
M.OUT_CARGOS.mkdir(parents=True, exist_ok=True)
subprocess.run(["osascript", "-e", 'tell application "Google Chrome" to activate'], check=False)
with sync_playwright() as pw:
    browser = M.conectar_cdp_paciente(pw, timeout_ms=90000)
    tabs = [pg for ctx in browser.contexts for pg in ctx.pages if "sirej.organojudicial.gob.bo/admin" in pg.url]
    page = tabs[-1] if tabs else browser.contexts[0].new_page()
    if "sirej.organojudicial.gob.bo/admin" not in page.url:
        page.goto("https://sirej.organojudicial.gob.bo/admin", wait_until="domcontentloaded", timeout=45000); time.sleep(3)
    page.bring_to_front(); page.keyboard.press("Escape"); time.sleep(0.35)
    cdp = page.context.new_cdp_session(page); cdp.send("Page.enable")
    res = M.enviar_uno_seguro(page, cdp, item)
(D / "REPORTE_ENVIO_10215380.json").write_text(json.dumps(res, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
print(json.dumps(res, ensure_ascii=False, indent=2, default=str))
