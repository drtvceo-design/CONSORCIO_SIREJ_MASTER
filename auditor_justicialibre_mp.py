#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
auditor_justicialibre_mp.py — Auditor en Solo Lectura de Causas Penales (CUD) en Justicia Libre MP
URL Oficial Vigente: https://justicialibre.mp.gob.bo/portafolio/mis-casos
Guarda PDF + resumen TXT + SHA-256 en:
  ~/CONSORCIO_SIREJ_MASTER/04_EXPEDIENTES_ACTUALIZADOS/05_CONSTITUCIONAL_PENAL/JUSTICIA_LIBRE_MP/
y sincroniza con Google Drive local.
"""

import base64
import hashlib
import json
import time
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from playwright.sync_api import sync_playwright

from agente_autonomo_sirej import sincronizar_google_drive
from orquestador_sirej_total import DIR_ACTUALIZADOS, conectar_chrome_cdp

TZ_BO = ZoneInfo("America/La_Paz")
OUT_DIR = DIR_ACTUALIZADOS / "05_CONSTITUCIONAL_PENAL" / "JUSTICIA_LIBRE_MP"


def main() -> int:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    with sync_playwright() as pw:
        browser = conectar_chrome_cdp(pw)
        jl_tabs = [
            pg for ctx in browser.contexts for pg in ctx.pages
            if "justicialibre.mp.gob.bo" in pg.url
        ]
        if not jl_tabs:
            print("No hay pestaña abierta en https://justicialibre.mp.gob.bo/portafolio/mis-casos")
            return 1

        page = jl_tabs[-1]
        print(f"[JUSTICIA LIBRE MP] Conectado en solo lectura a: {page.url} ({page.title()})")
        time.sleep(1.0)

        info = page.evaluate("""() => {
            const bodyText = document.body ? document.body.innerText : '';
            const btns = Array.from(document.querySelectorAll('button, a'))
                .map(el => (el.innerText || '').trim())
                .filter(Boolean)
                .slice(0, 60);
            return { url: location.href, title: document.title, bodyText, btns };
        }""")

        cdp = page.context.new_cdp_session(page)
        cdp.send("Page.enable")
        pdf_res = cdp.send("Page.printToPDF", {
            "printBackground": True,
            "paperWidth": 8.5,
            "paperHeight": 13.0,
            "marginTop": 0.4,
            "marginBottom": 0.4,
            "marginLeft": 0.4,
            "marginRight": 0.4,
        })
        pdf_bytes = base64.b64decode(pdf_res["data"])
        ts = datetime.now(TZ_BO).strftime("%Y%m%d_%H%M%S")
        pdf_path = OUT_DIR / f"PORTAFOLIO_MIS_CASOS_MP_{ts}.pdf"
        txt_path = OUT_DIR / "resumen_mis_casos_mp.txt"
        json_path = OUT_DIR / "estado_portal_mp.json"

        pdf_path.write_bytes(pdf_bytes)
        txt_path.write_text(info["bodyText"], encoding="utf-8")
        json_path.write_text(json.dumps({
            "fecha_corte_bo": datetime.now(TZ_BO).strftime("%Y-%m-%d %H:%M:%S %z"),
            "url": info["url"],
            "title": info["title"],
            "botones_visibles": info["btns"],
            "sha256_pdf": hashlib.sha256(pdf_bytes).hexdigest(),
        }, indent=2, ensure_ascii=False), encoding="utf-8")

        print(f"✓ Guardado PDF Mis Casos MP: {pdf_path.name} ({len(pdf_bytes)//1024} KB)")
        print(f"✓ Botones detectados: {info['btns'][:15]}")

    sincronizar_google_drive()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
