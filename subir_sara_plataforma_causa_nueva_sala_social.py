#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
subir_sara_plataforma_causa_nueva_sala_social.py
Sube por #full-width-tab-5 (PLATAFORMA -> Presentar Causa Nueva MARCADO -> Chuquisaca -> 18020001 PLATAFORMA - SUCRE)
el paquete con Encabezado Anti-Desvío exclusivo para Reparto/Sorteo a SALA SOCIAL Y ADMINISTRATIVA (evitando que caiga
en el buzón 18010003 del Juzgado 3° del Trabajo).
"""

import json
import shutil
import sqlite3
import sys
import time
from pathlib import Path

from playwright.sync_api import sync_playwright

BASE_DIR = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
sys.path.insert(0, str(BASE_DIR))

from orquestador_sirej_total import DB_PATH, cdp_pdf_oficio  # noqa: E402
from subir_7_paquetes_autorizados_sirej import (  # noqa: E402
    CARGOS_OUT,
    DRIVE_SYNC,
    ROJA_CARGOS,
    conectar_cdp_paciente,
    now_iso,
    now_slug,
    sha256_bytes,
    sha256_file,
)

RED_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
PDF_SARA = (
    BASE_DIR
    / "02_FIRMADOS_LISTOS"
    / "REVISION_PREVIA_26_NOV_2026"
    / "06_SALA_SOCIAL_1RA_LUGAR_SEC_18168005__NUREJ_10169733__SARAH_LOAYZA_QUEJA_ART281_EJECUCION_AUTO20_APERSONAMIENTO_MARVIN_AUTOS_FRAGUADOS_AV131_Y_7_PRUEBAS_FIRMADO_A4.pdf"
)
CLAVE_UNICA = "10169733__06_PlataformaCausaNueva_SalaSocial_Sarah_Queja_Art281_9Anexos"


def main() -> int:
    if not PDF_SARA.is_file():
        print(f"ERROR: No existe {PDF_SARA}", file=sys.stderr)
        return 1

    conn = sqlite3.connect(DB_PATH)
    ya = conn.execute("SELECT cargo_pdf FROM envios_unicos WHERE nurej = ?", (CLAVE_UNICA,)).fetchone()
    if ya:
        print(f"[PROTECCION DUPLICADOS] Ya enviado: {ya[0]}")
        conn.close()
        return 0

    with sync_playwright() as pw:
        browser = conectar_cdp_paciente(pw, timeout_ms=120000)
        page = [pg for ctx in browser.contexts for pg in ctx.pages if "sirej.organojudicial.gob.bo/admin" in pg.url][-1]
        page.bring_to_front()
        cdp = page.context.new_cdp_session(page)
        cdp.send("Page.enable")

        page.evaluate("""() => document.getElementById('full-width-tab-5')?.click()""")
        time.sleep(1.5)

        # Marcar 'Presentar Causa Nueva' para que Plataforma NO lo anexe automáticamente al buzón del Juzgado 3°
        page.evaluate("""() => {
            const p = document.getElementById('full-width-tabpanel-5');
            const chk = p?.querySelector("input[type='checkbox']");
            if (chk && !chk.checked) chk.click();
        }""")
        time.sleep(0.8)

        # Paso 0: Chuquisaca
        page.evaluate("""() => {
            const c = document.querySelector("#full-width-tabpanel-5 #comboDistrito");
            const btn = c?.getAttribute("role") === "button" ? c : (c?.querySelector("[role=button]") || c);
            if (btn) btn.dispatchEvent(new MouseEvent("mousedown", {bubbles:true}));
        }""")
        time.sleep(0.7)
        page.evaluate("""() => {
            const li = Array.from(document.querySelectorAll("ul[role=listbox] li")).find(x => (x.getAttribute("data-value")||"").includes("ojsirejch"));
            if (li) li.click();
        }""")
        time.sleep(1.3)

        # Paso 1: PLATAFORMA - SUCRE ('18020001')
        page.evaluate("""() => {
            const c = document.querySelector("#full-width-tabpanel-5 #combotd");
            const btn = c?.getAttribute("role") === "button" ? c : (c?.querySelector("[role=button]") || c);
            if (btn) btn.dispatchEvent(new MouseEvent("mousedown", {bubbles:true}));
        }""")
        time.sleep(0.7)
        page.evaluate("""() => {
            const li = Array.from(document.querySelectorAll("ul[role=listbox] li")).find(x => x.getAttribute("data-value") === "18020001");
            if (li) li.click();
        }""")
        time.sleep(0.7)

        # Paso 2: Email
        email_inp = page.locator("#full-width-tabpanel-5 #email")
        if email_inp.count() > 0:
            email_inp.first.fill("drtvceo@gmail.com")
            page.evaluate("""() => {
                const el = document.querySelector('#full-width-tabpanel-5 #email');
                if (el) {
                    el.dispatchEvent(new Event('input', { bubbles: true }));
                    el.dispatchEvent(new Event('change', { bubbles: true }));
                }
            }""")
        time.sleep(0.5)

        # Paso 3: Archivo PDF
        fc = page.locator("#full-width-tabpanel-5 #filechooser")
        fc.first.set_input_files(str(PDF_SARA))
        time.sleep(1.4)

        is_dis = page.evaluate("""() => !!document.querySelector('#full-width-tabpanel-5 #bt1')?.disabled""")
        if is_dis:
            diag = page.evaluate("""() => document.getElementById('full-width-tabpanel-5')?.innerText || ''""")
            raise RuntimeError(f"#bt1 sigue disabled en PLATAFORMA: {diag[:600]}")

        prev_rows = page.locator("#full-width-tabpanel-5 table tbody tr").count()
        post_responses = []

        def cap_post(resp):
            if resp.request.method in ("POST", "PUT") and ("sirej" in resp.url.lower() or "oj.gob.bo" in resp.url.lower()):
                try:
                    body = resp.json()
                except Exception:
                    body = "<non-json>"
                post_responses.append({"url": resp.url, "status": resp.status, "body": body})

        page.on("response", cap_post)
        try:
            page.evaluate("""() => document.querySelector('#full-width-tabpanel-5 #bt1')?.click()""")
            t0 = time.time()
            while (time.time() - t0) < 60.0:
                cur_rows = page.locator("#full-width-tabpanel-5 table tbody tr").count()
                if post_responses or cur_rows > prev_rows:
                    time.sleep(2.5)
                    break
                time.sleep(0.7)
        finally:
            page.remove_listener("response", cap_post)

        page.evaluate("""() => {
            const b2 = document.querySelector('#full-width-tabpanel-5 #bt2');
            if (b2 && !b2.disabled) b2.click();
        }""")
        time.sleep(2.5)

        panel_txt = page.evaluate("""() => document.getElementById('full-width-tabpanel-5')?.innerText || ''""")
        ts = now_slug()
        cargo_pdf = CARGOS_OUT / f"CARGO_PLATAFORMA_SALA_SOCIAL_10169733_{ts}.pdf"
        cargo_png = CARGOS_OUT / f"CARGO_PLATAFORMA_SALA_SOCIAL_10169733_{ts}.png"
        pdf_bytes = cdp_pdf_oficio(cdp)
        cargo_pdf.write_bytes(pdf_bytes)
        page.screenshot(path=str(cargo_png), full_page=True)

        for dst in (ROJA_CARGOS, DRIVE_SYNC):
            dst.mkdir(parents=True, exist_ok=True)
            (dst / cargo_pdf.name).write_bytes(pdf_bytes)

        roja_engrapable = RED_DIR / "COMPROBANTE_OFICIAL_SIREJ_PLATAFORMA_PARA_SALA_SOCIAL__NUREJ_10169733_A4.pdf"
        shutil.copy2(cargo_pdf, roja_engrapable)

        conn.execute(
            "INSERT OR REPLACE INTO envios_unicos (nurej, pdf_enviado, sha256_pdf, fecha_envio, cargo_pdf, sha256_cargo) VALUES (?, ?, ?, ?, ?, ?)",
            (CLAVE_UNICA, PDF_SARA.name, sha256_file(PDF_SARA), now_iso(), cargo_pdf.name, sha256_bytes(pdf_bytes)),
        )
        conn.commit()
        conn.close()

        print(json.dumps({
            "fecha_hora_bo": now_iso(),
            "comprobante_pdf": str(cargo_pdf),
            "comprobante_roja": str(roja_engrapable),
            "extracto_tabla": panel_txt[:1500],
            "xhr_responses": post_responses,
        }, indent=2, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
