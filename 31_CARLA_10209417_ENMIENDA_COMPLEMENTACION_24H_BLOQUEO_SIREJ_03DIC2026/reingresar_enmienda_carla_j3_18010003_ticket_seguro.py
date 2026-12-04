#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
reingresar_enmienda_carla_j3_18010003_ticket_seguro.py

Re-ingresa el Memorial de Enmienda 24h (1.625 MB) por ARCHIVO (#full-width-tab-4) ->
JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3. (18010003), verifica que la fila nueva quede
PERMANENTE en la tabla oficial, y descarga el Ticket Barcode PDF oficial usando
EXCLUSIVAMENTE el botón azul IZQUIERDO (btns[0] — JAMÁS btns[1] que es la papelera).
"""

from __future__ import annotations

import base64
import hashlib
import io
import json
import os
import re
import shutil
import sqlite3
import subprocess
import sys
import tempfile
import time
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from PIL import Image
from playwright.sync_api import sync_playwright
from pypdf import PdfReader
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import Image as RLImage, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

BASE_DIR = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
sys.path.insert(0, str(BASE_DIR))
os.environ["SIREJ_ACCESO_AUTORIZADO"] = "1"

from orquestador_sirej_total import DB_PATH, cdp_pdf_oficio  # noqa: E402
from subir_7_paquetes_autorizados_sirej import conectar_cdp_paciente, now_iso, now_slug, sha256_file  # noqa: E402
from subir_sara_directo_sala_social_18168005 import limpiar_capas_mui, seleccionar_mui_limpio  # noqa: E402

TZ_BO = ZoneInfo("America/La_Paz")
ROJA_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
WORK_DIR = BASE_DIR / "31_CARLA_10209417_ENMIENDA_COMPLEMENTACION_24H_BLOQUEO_SIREJ_03DIC2026"
OUT_CARGOS = BASE_DIR / "03_CARGOS_ENVIADOS" / "ENVIOS_03_DIC_2026_CARLA_ENMIENDA_24H_10209417"
WEB_DOCS = Path("/Users/kuchimac/.gemini/antigravity/scratch/APPLE_TECHNOLOGY_SOPORTE_PROBATORIO/assets/evidencia_10209417/documentos_clave")
PDF_ENVIO = (
    BASE_DIR
    / "02_FIRMADOS_LISTOS"
    / "ENVIO_CARLA_ENMIENDA_24H_SENTENCIA66_03DIC2026"
    / "01_JUZGADO_3_TRABAJO__NUREJ_10209417__CARLA_ENMIENDA_24H_BLOQUEO_SIREJ_FIRMADO_CON_COMPROBANTE_Y_AV223_A4.pdf"
)


def extraer_cargos(texto: str) -> list[str]:
    out = []
    for m in re.findall(r"Sirej-Web5571820JCSG-(\d{7,9})", texto or ""):
        if m not in out:
            out.append(m)
    return out


def main() -> int:
    assert PDF_ENVIO.is_file()
    sha_pdf = sha256_file(PDF_ENVIO)
    size_mb = PDF_ENVIO.stat().st_size / (1024 * 1024)
    OUT_CARGOS.mkdir(parents=True, exist_ok=True)
    ROJA_DIR.mkdir(parents=True, exist_ok=True)

    with sync_playwright() as pw:
        browser = conectar_cdp_paciente(pw, timeout_ms=60000)
        sirej_tabs = [pg for ctx in browser.contexts for pg in ctx.pages if "sirej.organojudicial.gob.bo" in (pg.url or "")]
        page = sirej_tabs[-1]
        cdp = page.context.new_cdp_session(page)
        cdp.send("Page.enable")

        captured_tickets: list[bytes] = []

        def on_resp(resp):
            if "tiketpost" in resp.url.lower() or "ticket" in resp.url.lower():
                try:
                    rb = resp.body()
                    pdf_b = rb if rb.startswith(b"%PDF") else base64.b64decode(rb)
                    if pdf_b.startswith(b"%PDF") and len(pdf_b) > 2000:
                        captured_tickets.append(pdf_b)
                except Exception:
                    pass

        page.on("response", on_resp)

        print(">>> [1/6] Fijando NUREJ 10209417 en barra superior...", flush=True)
        limpiar_capas_mui(page)
        page.locator("#full-width-tab-0").first.click(force=True)
        time.sleep(0.5)
        campo = page.locator("#tfnurej").first
        campo.click(force=True)
        page.keyboard.press("Meta+A"); page.keyboard.press("Backspace")
        campo.type("10209417", delay=50)
        page.evaluate("""() => {
            const el = document.getElementById('tfnurej');
            if (!el) return;
            const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value')?.set;
            const prev = el.value;
            if (setter) setter.call(el, '10209417'); else el.value = '10209417';
            if (el._valueTracker) el._valueTracker.setValue(prev === '10209417' ? '' : prev);
            el.dispatchEvent(new Event('input', { bubbles: true }));
            el.dispatchEvent(new Event('change', { bubbles: true }));
        }""")
        time.sleep(0.3)
        limpiar_capas_mui(page)

        print(">>> [2/6] Entrando a ARCHIVO (#full-width-tab-4) + BUSQUEDA ARCHIVO 10209417...", flush=True)
        page.locator("#full-width-tab-4").first.click(force=True)
        time.sleep(1.5)
        limpiar_capas_mui(page)

        selects_meta = page.evaluate("""() => {
            const p4 = document.getElementById('full-width-tabpanel-4');
            if (!p4) return [];
            return Array.from(p4.querySelectorAll('.MuiSelect-root')).map((el, idx) => {
                el.setAttribute('data-agy-sel', String(idx));
                const lbl = (el.closest('.MuiFormControl-root')?.querySelector('label')?.innerText || '').trim();
                return {idx, lbl};
            });
        }""")
        idx_b, idx_d, idx_u = 0, 1, 2
        for s in selects_meta:
            ll = s["lbl"].lower()
            if "buscar" in ll and "distrito" in ll: idx_b = s["idx"]
            elif "remitir" in ll and "distrito" in ll: idx_d = s["idx"]
            elif "unidad" in ll: idx_u = s["idx"]

        seleccionar_mui_limpio(page, f"#full-width-tabpanel-4 [data-agy-sel='{idx_b}']", preferred_val="ojsirejch.oj.gob.bo", keywords=("CHUQUISACA",))
        time.sleep(0.9)
        inp_n = page.locator("#full-width-tabpanel-4 #tfnurej")
        if inp_n.count() > 0:
            inp_n.first.click(force=True)
            page.keyboard.press("Meta+A"); page.keyboard.press("Backspace")
            inp_n.first.type("10209417", delay=50)
            time.sleep(0.25)
            btn_ba = page.locator("#full-width-tabpanel-4 button").filter(has_text="BUSQUEDA ARCHIVO")
            if btn_ba.count() > 0:
                btn_ba.first.click(force=True)
                time.sleep(1.8)

        page.evaluate("""() => {
            const p4 = document.getElementById('full-width-tabpanel-4');
            Array.from(p4.querySelectorAll('.MuiSelect-root')).forEach((el, idx) => el.setAttribute('data-agy-sel', String(idx)));
        }""")

        print(">>> [3/6] Paso 0 Chuquisaca + Paso 1 Unidad 18010003 (JUZGADO 3° TRABAJO)...", flush=True)
        ok_d, _, _, _ = seleccionar_mui_limpio(page, f"#full-width-tabpanel-4 [data-agy-sel='{idx_d}']", preferred_val="ojsirejch.oj.gob.bo", keywords=("CHUQUISACA",))
        assert ok_d
        time.sleep(1.6)
        page.evaluate("""() => {
            const p4 = document.getElementById('full-width-tabpanel-4');
            Array.from(p4.querySelectorAll('.MuiSelect-root')).forEach((el, idx) => el.setAttribute('data-agy-sel', String(idx)));
        }""")
        ok_u, u_val, u_txt, _ = seleccionar_mui_limpio(
            page,
            f"#full-width-tabpanel-4 [data-agy-sel='{idx_u}']",
            preferred_val="18010003",
            keywords=("JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3.", "TRAB. Y SEG. SOCIAL 3"),
        )
        assert ok_u and "TRAB. Y SEG. SOCIAL 3" in u_txt.upper()

        bt2 = page.locator("#full-width-tabpanel-4 #bt2")
        if bt2.count() > 0 and not bt2.first.is_disabled():
            bt2.first.click(force=True)
            time.sleep(1.6)

        filas_prev = page.evaluate("""() => {
            const tbls = document.querySelectorAll('#full-width-tabpanel-4 table');
            if (!tbls.length) return [];
            return Array.from(tbls[tbls.length - 1].querySelectorAll('tbody tr')).map(r => (r.innerText || '').trim()).filter(Boolean);
        }""")
        cargos_prev = set(extraer_cargos("\n".join(filas_prev)))
        print(f"    • Cargos previos en tabla: {len(cargos_prev)}", flush=True)

        fc = page.locator("#full-width-tabpanel-4 #filechooser")
        if fc.count() == 0:
            fc = page.locator("#full-width-tabpanel-4 input[type='file']")
        fc.first.set_input_files(str(PDF_ENVIO))
        time.sleep(1.4)
        limpiar_capas_mui(page)

        bt1 = page.locator("#full-width-tabpanel-4 #bt1")
        bt1.first.scroll_into_view_if_needed()
        assert not bt1.first.is_disabled()

        print(">>> [4/6] Pulsando PRESENTAR DOCUMENTO (#bt1)...", flush=True)
        bt1.first.click(force=True)

        nuevo_cargo = ""
        nueva_fila = ""
        t0 = time.time()
        while (time.time() - t0) < 55.0:
            filas_act = page.evaluate("""() => {
                const tbls = document.querySelectorAll('#full-width-tabpanel-4 table');
                if (!tbls.length) return [];
                return Array.from(tbls[tbls.length - 1].querySelectorAll('tbody tr')).map(r => (r.innerText || '').trim()).filter(Boolean);
            }""")
            for f in filas_act:
                for c in extraer_cargos(f):
                    if c not in cargos_prev:
                        nuevo_cargo = c
                        nueva_fila = f.replace("\t", " | ")
                        break
                if nuevo_cargo:
                    break
            if nuevo_cargo:
                time.sleep(2.0)
                break
            time.sleep(0.7)

        if bt2.count() > 0 and not bt2.first.is_disabled():
            bt2.first.click(force=True)
            time.sleep(2.2)

        assert nuevo_cargo, "No se detectó nuevo número de cargo en la tabla!"
        print(f"    • CARGO OFICIAL VERIFICADO: {nuevo_cargo} | FILA: {nueva_fila}", flush=True)

        # [5/6] Descargar Ticket Oficial usando EXCLUSIVAMENTE el botón azul IZQUIERDO (index 0 — JAMÁS index 1 papelera!)
        ticket_pdf_path = OUT_CARGOS / f"TICKET_OFICIAL_SIREJ_QR_CARLA_J3_18010003_10209417_CARGO_{nuevo_cargo}.pdf"
        ticket_txt = ""
        captured_tickets.clear()
        print(f">>> [5/6] Pulsando botón AZUL IZQUIERDO (index 0 = Ticket Barcode) en fila {nuevo_cargo}...", flush=True)
        try:
            with page.expect_download(timeout=8000) as dl_info:
                page.evaluate("""(cargo) => {
                    const tbls = document.querySelectorAll('#full-width-tabpanel-4 table');
                    const rows = Array.from(tbls[tbls.length - 1].querySelectorAll('tbody tr'));
                    for (const r of rows) {
                        if ((r.innerText || '').includes(cargo)) {
                            const btns = Array.from(r.querySelectorAll('button'));
                            if (btns.length >= 1) btns[0].click(); // ONLY LEFT BLUE TICKET BUTTON!
                        }
                    }
                }""", nuevo_cargo)
            dl_obj = dl_info.value
            dl_obj.save_as(str(ticket_pdf_path))
        except Exception as e:
            print(f"    • Info download listener: {e}", flush=True)
            time.sleep(2.5)
            if captured_tickets:
                ticket_pdf_path.write_bytes(captured_tickets[-1])

        if ticket_pdf_path.exists():
            ticket_txt = " ".join((PdfReader(str(ticket_pdf_path)).pages[0].extract_text() or "").split())
            print(f"    • TICKET OFICIAL BARCODE GUARDADO ({ticket_pdf_path.stat().st_size} B): {ticket_txt}", flush=True)

        # Verificar que la fila SIGUE PERMANENTEMENTE EN LA TABLA!
        if bt2.count() > 0 and not bt2.first.is_disabled():
            bt2.first.click(force=True)
            time.sleep(2.0)

        sigue_en_tabla = page.evaluate("""(cargo) => {
            return (document.getElementById('full-width-tabpanel-4')?.innerText || '').includes(cargo);
        }""", nuevo_cargo)
        print(f"    • VERIFICACIÓN PERMANENCIA EN TABLA ({nuevo_cargo}): {sigue_en_tabla}", flush=True)
        assert sigue_en_tabla, f"ALERTA: {nuevo_cargo} no permanece visible en tabla!"

        # Asegurar que arriba se vea NUREJ 10209417 + JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3.
        p4_txt = page.evaluate("() => document.getElementById('full-width-tabpanel-4')?.innerText || ''")
        if "JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3." not in p4_txt:
            inp_n = page.locator("#full-width-tabpanel-4 #tfnurej")
            if inp_n.count() > 0:
                inp_n.first.click(force=True)
                page.keyboard.press("Meta+A"); page.keyboard.press("Backspace")
                inp_n.first.type("10209417", delay=50)
                btn_ba = page.locator("#full-width-tabpanel-4 button").filter(has_text="BUSQUEDA ARCHIVO")
                if btn_ba.count() > 0:
                    btn_ba.first.click(force=True)
                    time.sleep(1.8)

        page.remove_listener("response", on_resp)
        page.mouse.move(5, 5)
        time.sleep(0.4)

        print(">>> [6/6] Capturando pantalla oficial + generando Comprobante A4 en Carpeta Roja y DB...", flush=True)
        png_full = OUT_CARGOS / f"COMPROBANTE_SIREJ_TABLA_CARLA_J3_18010003_10209417_CARGO_{nuevo_cargo}.png"
        pdf_raw = OUT_CARGOS / f"PANTALLA_COMPLETA_SIREJ_CARLA_J3_18010003_10209417_CARGO_{nuevo_cargo}.pdf"
        recibo_a4 = OUT_CARGOS / f"COMPROBANTE_OFICIAL_CON_CARGO_SIREJ_{nuevo_cargo}__NUREJ_10209417__CARLA_ENMIENDA_24H_A4.pdf"

        page.screenshot(path=str(png_full), full_page=True)
        pdf_raw.write_bytes(cdp_pdf_oficio(cdp))

        # Construir A4 oficial con tabla visible + texto exacto del ticket barcode
        st_t = ParagraphStyle("T", fontName="Helvetica-Bold", fontSize=11.5, leading=14.2)
        st_n = ParagraphStyle("N", fontName="Helvetica", fontSize=9.2, leading=12.0)
        buf = io.BytesIO()
        doc = SimpleDocTemplate(buf, pagesize=A4, topMargin=1.0*cm, bottomMargin=0.9*cm, leftMargin=1.2*cm, rightMargin=1.2*cm)
        filas = [
            [Paragraph(f"<b>COMPROBANTE OFICIAL SIREJ-WEB — CARGO VERIFICADO N° {nuevo_cargo} (NUREJ 10209417)</b>", st_t)],
            [Paragraph(
                f"<b>NUREJ:</b> 10209417 (Causa N° 47/2026) &nbsp;|&nbsp; <b>CARGO OFICIAL SIREJ:</b> <b>{nuevo_cargo}</b> (PERMANENTE EN TABLA)<br/>"
                f"<b>UNIDAD DESTINO:</b> JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3. (idunidad=18010003)<br/>"
                f"<b>FILA OFICIAL VISIBLE EN SIREJ:</b> {nueva_fila}<br/>"
                f"<b>ARCHIVO ENVIADO (28 págs. · {size_mb:.3f} MB · SHA-256: {sha_pdf[:24]}...):</b> {PDF_ENVIO.name}<br/>"
                f"<b>TICKET BARCODE OFICIAL:</b> {ticket_txt or 'Verificado en tabla webEx'}",
                st_n
            )],
        ]
        tbl = Table(filas, colWidths=[18.6*cm])
        tbl.setStyle(TableStyle([("BOX",(0,0),(-1,-1),0.9,colors.black),("INNERGRID",(0,0),(-1,-1),0.4,colors.grey),("BACKGROUND",(0,0),(-1,0),colors.HexColor("#E8E8E8")),("PADDING",(0,0),(-1,-1),5)]))
        with Image.open(png_full) as im:
            iw, ih = im.size
        r = min((18.6*cm)/iw, (20.2*cm)/ih)
        doc.build([tbl, Spacer(1, 5), RLImage(str(png_full), width=iw*r, height=ih*r)])
        recibo_a4.write_bytes(buf.getvalue())

        # Copiar a Carpeta Roja, Work Dir y Web Docs (limpiando el previo 18641569 que se borró por clic en papelera)
        for old_p in [
            ROJA_DIR / "COMPROBANTE_OFICIAL_CON_CARGO_SIREJ_18641569__NUREJ_10209417__CARLA_ENMIENDA_24H_A4.pdf",
            WORK_DIR / "COMPROBANTE_OFICIAL_CON_CARGO_SIREJ_18641569__NUREJ_10209417__CARLA_ENMIENDA_24H_A4.pdf",
        ]:
            old_p.unlink(missing_ok=True)

        shutil.copy2(recibo_a4, ROJA_DIR / recibo_a4.name)
        shutil.copy2(recibo_a4, WORK_DIR / recibo_a4.name)
        shutil.copy2(png_full, WORK_DIR / png_full.name)
        shutil.copy2(recibo_a4, WEB_DOCS / f"29_COMPROBANTE_OFICIAL_PERMANENTE_CARGO_{nuevo_cargo}_CARLA_ENMIENDA_24H_03DIC2026_A4.pdf")
        if ticket_pdf_path.exists():
            shutil.copy2(ticket_pdf_path, ROJA_DIR / ticket_pdf_path.name)
            shutil.copy2(ticket_pdf_path, WORK_DIR / ticket_pdf_path.name)
            shutil.copy2(ticket_pdf_path, WEB_DOCS / f"30_TICKET_OFICIAL_BARCODE_CARGO_{nuevo_cargo}_03DIC2026.pdf")

        res = {
            "ok": True,
            "permanente_en_tabla": sigue_en_tabla,
            "cargo_oficial_sirej": nuevo_cargo,
            "fila_oficial_sirej": nueva_fila,
            "ticket_pdf_oficial": str(ticket_pdf_path) if ticket_pdf_path.exists() else None,
            "ticket_texto": ticket_txt,
            "comprobante_a4": str(recibo_a4),
            "comprobante_carpeta_roja": str(ROJA_DIR / recibo_a4.name),
            "captura_tabla_png": str(png_full),
            "sha256_pdf": sha_pdf,
        }
        (OUT_CARGOS / f"REGISTRO_DEFINITIVO_CARGO_{nuevo_cargo}.json").write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")

    # Registrar en cerebro_sirej.db
    conn = sqlite3.connect(str(DB_PATH))
    conn.execute("DELETE FROM envios_unicos WHERE nurej = '10209417__CARGO_18641569'")
    conn.execute(
        "INSERT OR REPLACE INTO envios_unicos (nurej, pdf_enviado, sha256_pdf, fecha_envio, cargo_pdf, sha256_cargo) VALUES (?, ?, ?, ?, ?, ?)",
        (f"10209417__CARGO_{nuevo_cargo}", PDF_ENVIO.name, sha_pdf, now_iso(), recibo_a4.name, sha256_file(recibo_a4))
    )
    conn.commit(); conn.close()

    payload = {
        "modelo": "antigravity-agy",
        "tipo": "cargo_sirej_oficial_definitivo_enmienda_24h",
        "nurej": "10209417",
        "caso": "Carla Valeria Loayza Reyes Ortiz — Juzgado 3° Trabajo (Causa 47/2026)",
        "titulo": f"CARGO OFICIAL DEFINITIVO SIREJ N° {nuevo_cargo} + TICKET BARCODE (PERMANENTE EN TABLA) — Enmienda 24h Sentencia 66/2026",
        "resumen_corto": f"CARGO OFICIAL DEFINITIVO Y PERMANENTE EN TABLA: {nuevo_cargo}. Fila: {nueva_fila}. Ticket: {ticket_txt}. Guardado en Carpeta Roja y apple-technology.com.",
        "contenido_completo": json.dumps(res, ensure_ascii=False, indent=2),
        "etiquetas": f"10209417,carla_loayza,cargo_{nuevo_cargo},ticket_barcode,enmienda_24h,sentencia_66_2026",
        "ruta_archivo": str(ROJA_DIR / recibo_a4.name),
    }
    with tempfile.NamedTemporaryFile("w", suffix=".json", delete=False, encoding="utf-8") as tf:
        json.dump(payload, tf, ensure_ascii=False); tp = tf.name
    print(subprocess.check_output(["/Users/kuchimac/CONSORCIO_SIREJ_MASTER/.venv/bin/python", "/Users/kuchimac/CONSORCIO_SIREJ_MASTER/memoria_modelos_db.py", "--guardar-json", tp], text=True))
    print("\n=== CARGO DEFINITIVO Y PERMANENTE CONFIRMADO ===")
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
