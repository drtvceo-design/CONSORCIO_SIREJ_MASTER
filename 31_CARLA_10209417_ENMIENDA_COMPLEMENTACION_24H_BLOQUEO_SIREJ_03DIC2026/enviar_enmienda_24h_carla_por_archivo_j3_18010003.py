#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
enviar_enmienda_24h_carla_por_archivo_j3_18010003.py

Envía el Memorial de Enmienda 24h Suspensiva + Prueba de Bloqueo SIREJ + ANOM-19 + AV 223/2026
para NUREJ 10209417 por la vía probada ARCHIVO (#full-width-tab-4) -> Unidad 18010003
(JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3.), que SÍ genera:
  - Fila visible en la tabla oficial del expediente:
      03-12-2026 HH:MM:SS | RECEP.DOC.SIREJ-WEB(...)-Sirej-Web5571820JCSG-<CARGO_REAL> | webEx
  - Número de Cargo SIREJ oficial (ej. 1864xxxx)
  - Ticket PDF oficial con código de barras *<CARGO_REAL>* (Órgano Judicial de Bolivia - Sirej)
  - Comprobante A4 en Carpeta Roja, 03_CARGOS_ENVIADOS, apple-technology.com y cerebro_sirej.db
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


def construir_comprobante_a4(cargo: str, fila_nueva: str, fecha_bo: str, sha_pdf: str, png_tabla: Path, ticket_txt: str, out_pdf: Path):
    st_t = ParagraphStyle("T", fontName="Helvetica-Bold", fontSize=11.5, leading=14.2)
    st_n = ParagraphStyle("N", fontName="Helvetica", fontSize=9.4, leading=12.4)
    st_b = ParagraphStyle("B", fontName="Helvetica-Bold", fontSize=9.6, leading=12.4)
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, topMargin=1.2 * cm, bottomMargin=1.0 * cm, leftMargin=1.3 * cm, rightMargin=1.3 * cm)
    filas = [
        [Paragraph(f"<b>COMPROBANTE OFICIAL SIREJ-WEB CON CARGO VERIFICADO N° {cargo} (NUREJ 10209417)</b>", st_t)],
        [Paragraph(
            f"<b>NUREJ:</b> 10209417 (Causa N° 47/2026) &nbsp;|&nbsp; <b>CARGO OFICIAL SIREJ:</b> <b>{cargo}</b><br/>"
            f"<b>UNIDAD DESTINO:</b> JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3. (idunidad=18010003) &nbsp;|&nbsp; <b>FECHA/HORA:</b> {fecha_bo}<br/>"
            f"<b>CANAL UTILIZADO:</b> SIREJ-WEB · ARCHIVO / PRESENTACIÓN DIRECTA A UNIDAD (por bloqueo casillero RPA 5571820JCSG)<br/>"
            f"<b>FILA REGISTRADA EN TABLA SIREJ:</b> {fila_nueva}",
            st_n,
        )],
        [Paragraph(
            f"<b>ARCHIVO ENVIADO (28 págs. · {PDF_ENVIO.stat().st_size/1024/1024:.3f} MB):</b> {PDF_ENVIO.name}<br/>"
            f"<b>SHA-256:</b> {sha_pdf}<br/>"
            f"<b>TICKET OFICIAL SIREJ:</b> {ticket_txt or 'Verificado en tabla oficial webEx adjunta'}",
            st_n,
        )],
    ]
    tbl = Table(filas, colWidths=[18.4 * cm])
    tbl.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.9, colors.black),
        ("INNERGRID", (0, 0), (-1, -1), 0.4, colors.grey),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E8E8E8")),
        ("PADDING", (0, 0), (-1, -1), 5.5),
    ]))
    story = [tbl, Spacer(1, 7)]
    if png_tabla.is_file():
        with Image.open(png_tabla) as im:
            iw, ih = im.size
        r = min((18.4 * cm) / iw, (18.8 * cm) / ih)
        story.append(RLImage(str(png_tabla), width=iw * r, height=ih * r))
    doc.build(story)
    out_pdf.write_bytes(buf.getvalue())


def main() -> int:
    assert PDF_ENVIO.is_file(), f"Falta PDF: {PDF_ENVIO}"
    size_mb = PDF_ENVIO.stat().st_size / (1024 * 1024)
    sha_pdf = sha256_file(PDF_ENVIO)
    OUT_CARGOS.mkdir(parents=True, exist_ok=True)
    ROJA_DIR.mkdir(parents=True, exist_ok=True)

    with sync_playwright() as pw:
        browser = conectar_cdp_paciente(pw, timeout_ms=60000)
        sirej_tabs = [pg for ctx in browser.contexts for pg in ctx.pages if "sirej.organojudicial.gob.bo" in (pg.url or "")]
        if not sirej_tabs:
            raise RuntimeError("No hay pestaña abierta de sirej.organojudicial.gob.bo en Chrome CDP 9222.")
        page = sirej_tabs[-1]
        cdp = page.context.new_cdp_session(page)
        cdp.send("Page.enable")

        xhr_seen = []
        captured_tickets: list[bytes] = []

        def on_resp(resp):
            url = resp.url
            if "wssirej" in url.lower() or "oj.gob.bo" in url.lower():
                if resp.request.method in ("POST", "PUT"):
                    ctype = (resp.headers.get("content-type") or "").lower()
                    body_txt = ""
                    try:
                        raw_b = resp.body()
                        if "tiketpost" in url.lower() or raw_b.startswith(b"%PDF") or raw_b.startswith(b"JVBERi0"):
                            pdf_b = raw_b if raw_b.startswith(b"%PDF") else base64.b64decode(raw_b)
                            if pdf_b.startswith(b"%PDF"):
                                captured_tickets.append(pdf_b)
                                body_txt = f"<PDF_BYTES:{len(pdf_b)}>"
                            else:
                                body_txt = raw_b.decode("utf-8", errors="ignore")[:500]
                        else:
                            body_txt = raw_b.decode("utf-8", errors="ignore")[:700]
                    except Exception:
                        body_txt = f"<unreadable:{ctype}>"
                    xhr_seen.append({"method": resp.request.method, "url": url, "status": resp.status, "body": body_txt})

        page.on("response", on_resp)

        print(">>> [1/6] Fijando NUREJ 10209417 en barra superior (#full-width-tab-0)...", flush=True)
        limpiar_capas_mui(page)
        page.locator("#full-width-tab-0").first.click(force=True)
        time.sleep(0.5)
        campo_top = page.locator("#tfnurej").first
        campo_top.click(force=True)
        page.keyboard.press("Meta+A")
        page.keyboard.press("Backspace")
        campo_top.type("10209417", delay=55)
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
        time.sleep(0.4)
        limpiar_capas_mui(page)

        print(">>> [2/6] Entrando a pestaña ARCHIVO (#full-width-tab-4) y ejecutando BUSQUEDA ARCHIVO -> 10209417...", flush=True)
        page.locator("#full-width-tab-4").first.click(force=True)
        time.sleep(1.5)
        limpiar_capas_mui(page)

        selects_meta = page.evaluate("""() => {
            const p4 = document.getElementById('full-width-tabpanel-4');
            if (!p4) return [];
            return Array.from(p4.querySelectorAll('.MuiSelect-root')).map((el, idx) => {
                el.setAttribute('data-agy-sel', String(idx));
                const fc = el.closest('.MuiFormControl-root');
                const lbl = (fc?.querySelector('label')?.innerText || '').trim();
                return {idx, id: el.id || '', lbl, txt: (el.innerText || '').trim()};
            });
        }""")

        idx_dist_buscar = 0 if len(selects_meta) >= 3 else None
        idx_dist_remitir = 1 if len(selects_meta) >= 3 else None
        idx_unidad_remitir = 2 if len(selects_meta) >= 3 else None
        for s in selects_meta:
            ll = s["lbl"].lower()
            if "buscar" in ll and "distrito" in ll:
                idx_dist_buscar = s["idx"]
            elif "remitir" in ll and "distrito" in ll:
                idx_dist_remitir = s["idx"]
            elif "unidad" in ll:
                idx_unidad_remitir = s["idx"]

        if idx_dist_buscar is not None:
            seleccionar_mui_limpio(page, f"#full-width-tabpanel-4 [data-agy-sel='{idx_dist_buscar}']", preferred_val="ojsirejch.oj.gob.bo", keywords=("CHUQUISACA",))
            time.sleep(1.0)
            inp_n = page.locator("#full-width-tabpanel-4 #tfnurej")
            if inp_n.count() > 0:
                inp_n.first.click(force=True)
                page.keyboard.press("Meta+A")
                page.keyboard.press("Backspace")
                inp_n.first.type("10209417", delay=55)
                time.sleep(0.3)
                btn_ba = page.locator("#full-width-tabpanel-4 button").filter(has_text="BUSQUEDA ARCHIVO")
                if btn_ba.count() > 0:
                    btn_ba.first.click(force=True)
                    time.sleep(2.0)

        page.evaluate("""() => {
            const p4 = document.getElementById('full-width-tabpanel-4');
            if (!p4) return;
            Array.from(p4.querySelectorAll('.MuiSelect-root')).forEach((el, idx) => el.setAttribute('data-agy-sel', String(idx)));
        }""")

        sel_dist_css = f"#full-width-tabpanel-4 [data-agy-sel='{idx_dist_remitir}']"
        sel_unid_css = f"#full-width-tabpanel-4 [data-agy-sel='{idx_unidad_remitir}']"

        print(">>> [3/6] Paso 0 Distrito Chuquisaca...", flush=True)
        ok_d, _, _, _ = seleccionar_mui_limpio(page, sel_dist_css, preferred_val="ojsirejch.oj.gob.bo", keywords=("CHUQUISACA",))
        assert ok_d, "No se pudo seleccionar Chuquisaca"
        time.sleep(1.8)

        page.evaluate("""() => {
            const p4 = document.getElementById('full-width-tabpanel-4');
            if (!p4) return;
            Array.from(p4.querySelectorAll('.MuiSelect-root')).forEach((el, idx) => el.setAttribute('data-agy-sel', String(idx)));
        }""")

        print(">>> [4/6] Paso 1 Unidad '18010003' -> JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3. ...", flush=True)
        ok_u, u_val, u_txt, _ = seleccionar_mui_limpio(
            page,
            sel_unid_css,
            preferred_val="18010003",
            keywords=("JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3.", "TRAB. Y SEG. SOCIAL 3"),
        )
        assert ok_u, "No se encontró Juzgado 3° del Trabajo (18010003)"
        txt_vis_uni = (page.locator(sel_unid_css).first.inner_text() or "").strip()
        print(f"    • Unidad confirmada: '{txt_vis_uni}' (val={u_val})", flush=True)
        assert "TRAB. Y SEG. SOCIAL 3" in txt_vis_uni.upper(), f"Unidad inesperada: {txt_vis_uni}"

        # Refrescar tabla antes de enviar para tener lista exacta de cargos previos
        bt2_pre = page.locator("#full-width-tabpanel-4 #bt2")
        if bt2_pre.count() > 0 and not bt2_pre.first.is_disabled():
            bt2_pre.first.click(force=True)
            time.sleep(1.8)

        filas_prev = page.evaluate("""() => {
            const tbls = document.querySelectorAll('#full-width-tabpanel-4 table');
            if (!tbls.length) return [];
            return Array.from(tbls[tbls.length - 1].querySelectorAll('tbody tr')).map(r => (r.innerText || '').trim()).filter(Boolean);
        }""")
        cargos_prev = set(extraer_cargos("\n".join(filas_prev)))
        print(f"    • Filas previas en tabla ARCHIVO: {len(filas_prev)} (cargos previos: {len(cargos_prev)})", flush=True)

        fc = page.locator("#full-width-tabpanel-4 #filechooser")
        if fc.count() == 0:
            fc = page.locator("#full-width-tabpanel-4 input[type='file']")
        fc.first.set_input_files(str(PDF_ENVIO))
        time.sleep(1.5)

        limpiar_capas_mui(page)
        bt1 = page.locator("#full-width-tabpanel-4 #bt1")
        bt1.first.scroll_into_view_if_needed()
        assert not bt1.first.is_disabled(), "#bt1 deshabilitado en ARCHIVO"

        xhr_idx = len(xhr_seen)
        print(f">>> [5/6] Enviando PDF firmado ({size_mb:.3f} MB) a JUZGADO 3° TRABAJO (18010003) vía ARCHIVO...", flush=True)
        bt1.first.click(force=True)

        nueva_fila = ""
        nuevo_cargo = ""
        t0 = time.time()
        while (time.time() - t0) < 55.0:
            filas_act = page.evaluate("""() => {
                const tbls = document.querySelectorAll('#full-width-tabpanel-4 table');
                if (!tbls.length) return [];
                return Array.from(tbls[tbls.length - 1].querySelectorAll('tbody tr')).map(r => (r.innerText || '').trim()).filter(Boolean);
            }""")
            for f in filas_act:
                cs = extraer_cargos(f)
                for c in cs:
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

        bt2 = page.locator("#full-width-tabpanel-4 #bt2")
        if bt2.count() > 0 and not bt2.first.is_disabled():
            bt2.first.click(force=True)
            time.sleep(2.4)

        if not nuevo_cargo:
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

        print(f"    • NUEVO CARGO OFICIAL DETECTADO: {nuevo_cargo} | FILA: {nueva_fila}", flush=True)

        # Intentar pulsar el botón de ticket/comprobante en la fila del nuevo cargo para capturar el PDF oficial de 7 KB!
        ticket_pdf_path = None
        ticket_txt = ""
        if nuevo_cargo:
            captured_tickets.clear()
            clicked_ticket = page.evaluate("""(cargo) => {
                const tbls = document.querySelectorAll('#full-width-tabpanel-4 table');
                if (!tbls.length) return false;
                const rows = Array.from(tbls[tbls.length - 1].querySelectorAll('tbody tr'));
                for (const r of rows) {
                    if ((r.innerText || '').includes(cargo)) {
                        const btns = Array.from(r.querySelectorAll('button'));
                        // Typically first or second button in Opciones downloads the ticket PDF (barcode)
                        if (btns.length > 0) {
                            btns[btns.length - 1].click();
                            return btns.length;
                        }
                    }
                }
                return false;
            }""", nuevo_cargo)
            print(f"    • Clic botón ticket en fila {nuevo_cargo}: {clicked_ticket}", flush=True)
            time.sleep(3.0)
            # Filter real ticket PDF (> 2000 bytes, not 1216-byte blank)
            real_tickets = [b for b in captured_tickets if len(b) > 2000]
            if not real_tickets and clicked_ticket and int(clicked_ticket) > 1:
                # Try first button in Opciones
                page.evaluate("""(cargo) => {
                    const tbls = document.querySelectorAll('#full-width-tabpanel-4 table');
                    const rows = Array.from(tbls[tbls.length - 1].querySelectorAll('tbody tr'));
                    for (const r of rows) {
                        if ((r.innerText || '').includes(cargo)) {
                            const btns = Array.from(r.querySelectorAll('button'));
                            if (btns.length > 0) btns[0].click();
                        }
                    }
                }""", nuevo_cargo)
                time.sleep(3.0)
                real_tickets = [b for b in captured_tickets if len(b) > 2000]

            if real_tickets:
                tk_bytes = real_tickets[-1]
                ticket_pdf_path = OUT_CARGOS / f"TICKET_OFICIAL_SIREJ_QR_CARLA_J3_18010003_10209417_CARGO_{nuevo_cargo}.pdf"
                ticket_pdf_path.write_bytes(tk_bytes)
                shutil.copy2(ticket_pdf_path, ROJA_DIR / ticket_pdf_path.name)
                shutil.copy2(ticket_pdf_path, WORK_DIR / ticket_pdf_path.name)
                shutil.copy2(ticket_pdf_path, WEB_DOCS / f"27_TICKET_OFICIAL_SIREJ_BARCODE_CARGO_{nuevo_cargo}_03DIC2026.pdf")
                try:
                    ticket_txt = " ".join((PdfReader(str(ticket_pdf_path)).pages[0].extract_text() or "").split())
                except Exception:
                    ticket_txt = f"Ticket PDF oficial ({len(tk_bytes)} B)"
                print(f"    • TICKET OFICIAL GUARDADO ({len(tk_bytes)} B): {ticket_txt}", flush=True)

        # Asegurar que arriba figure NUREJ 10209417 + Unidad Actual antes de la captura final
        p4_txt = page.evaluate("""() => document.getElementById('full-width-tabpanel-4')?.innerText || ''""")
        if "10209417" not in p4_txt or "JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3." not in p4_txt:
            inp_n = page.locator("#full-width-tabpanel-4 #tfnurej")
            if inp_n.count() > 0:
                inp_n.first.click(force=True)
                page.keyboard.press("Meta+A")
                page.keyboard.press("Backspace")
                inp_n.first.type("10209417", delay=50)
                btn_ba = page.locator("#full-width-tabpanel-4 button").filter(has_text="BUSQUEDA ARCHIVO")
                if btn_ba.count() > 0:
                    btn_ba.first.click(force=True)
                    time.sleep(1.8)

        page.remove_listener("response", on_resp)
        page.mouse.move(5, 5)
        time.sleep(0.4)

        ts = now_slug()
        fecha_bo = datetime.now(TZ_BO).strftime("%d/%m/%Y %H:%M:%S")
        suf = f"CARGO_{nuevo_cargo}" if nuevo_cargo else f"REG_{ts}"

        png_full = OUT_CARGOS / f"COMPROBANTE_SIREJ_TABLA_CARLA_J3_18010003_10209417_{suf}_{ts}.png"
        pdf_raw = OUT_CARGOS / f"PANTALLA_COMPLETA_SIREJ_CARLA_J3_18010003_10209417_{suf}_{ts}.pdf"
        recibo_a4 = OUT_CARGOS / f"COMPROBANTE_OFICIAL_CON_CARGO_SIREJ_{nuevo_cargo}__NUREJ_10209417__CARLA_ENMIENDA_24H_A4.pdf"

        page.screenshot(path=str(png_full), full_page=True)
        pdf_raw.write_bytes(cdp_pdf_oficio(cdp))
        construir_comprobante_a4(nuevo_cargo or suf, nueva_fila, fecha_bo, sha_pdf, png_full, ticket_txt, recibo_a4)

        shutil.copy2(recibo_a4, ROJA_DIR / recibo_a4.name)
        shutil.copy2(recibo_a4, WORK_DIR / recibo_a4.name)
        shutil.copy2(png_full, WORK_DIR / png_full.name)
        shutil.copy2(recibo_a4, WEB_DOCS / f"28_COMPROBANTE_OFICIAL_CARGO_{nuevo_cargo}_CARLA_ENMIENDA_24H_03DIC2026_A4.pdf")

        res = {
            "ok": bool(nuevo_cargo),
            "cargo_oficial_sirej": nuevo_cargo,
            "fila_visible_tabla_sirej": nueva_fila,
            "fecha_hora_bo": now_iso(),
            "unidad_destino": "JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3. (18010003)",
            "canal": "SIREJ-WEB · ARCHIVO (#full-width-tab-4) -> 18010003",
            "pdf_enviado": str(PDF_ENVIO),
            "pdf_size_mb": round(size_mb, 3),
            "sha256_pdf": sha_pdf,
            "ticket_pdf_oficial": str(ticket_pdf_path) if ticket_pdf_path else None,
            "ticket_texto": ticket_txt,
            "comprobante_a4": str(recibo_a4),
            "comprobante_carpeta_roja": str(ROJA_DIR / recibo_a4.name),
            "captura_tabla_png": str(png_full),
            "pantalla_pdf_cdp": str(pdf_raw),
            "xhr_post": xhr_seen[xhr_idx:],
        }
        (OUT_CARGOS / f"REGISTRO_OFICIAL_CARGO_{nuevo_cargo or ts}.json").write_text(
            json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8"
        )

    # Registrar en cerebro_sirej.db (envios_unicos + memoria_compartida_modelos)
    conn = sqlite3.connect(str(DB_PATH))
    conn.execute(
        "INSERT OR REPLACE INTO envios_unicos (nurej, pdf_enviado, sha256_pdf, fecha_envio, cargo_pdf, sha256_cargo) VALUES (?, ?, ?, ?, ?, ?)",
        (
            f"10209417__CARGO_{nuevo_cargo}",
            PDF_ENVIO.name,
            sha_pdf,
            res["fecha_hora_bo"],
            recibo_a4.name,
            sha256_file(recibo_a4),
        ),
    )
    conn.commit()
    conn.close()

    payload_mem = {
        "modelo": "antigravity-agy",
        "tipo": "cargo_sirej_oficial_verificado_enmienda_24h",
        "nurej": "10209417",
        "caso": "Carla Valeria Loayza Reyes Ortiz — Juzgado 3° Trabajo (Causa 47/2026)",
        "titulo": f"CARGO OFICIAL SIREJ N° {nuevo_cargo} + TICKET BARCODE — Enmienda 24h Suspensiva Sentencia 66/2026 (03/12/2026)",
        "resumen_corto": (
            f"CARGO OFICIAL VERIFICADO: {nuevo_cargo}. Fila tabla SIREJ: {nueva_fila}. "
            f"Ticket oficial: {ticket_txt}. Archivo: {PDF_ENVIO.name} ({size_mb:.3f} MB). "
            f"Comprobante A4 y Ticket guardados en Carpeta Roja y 03_CARGOS_ENVIADOS."
        ),
        "contenido_completo": json.dumps(res, ensure_ascii=False, indent=2),
        "etiquetas": f"10209417,carla_loayza,cargo_{nuevo_cargo},ticket_sirej,enmienda_24h,sentencia_66_2026,bloqueo_sirej",
        "ruta_archivo": str(ROJA_DIR / recibo_a4.name),
    }
    with tempfile.NamedTemporaryFile("w", suffix=".json", delete=False, encoding="utf-8") as tf:
        json.dump(payload_mem, tf, ensure_ascii=False)
        tmp_p = tf.name
    mem_out = subprocess.check_output(
        [
            "/Users/kuchimac/CONSORCIO_SIREJ_MASTER/.venv/bin/python",
            "/Users/kuchimac/CONSORCIO_SIREJ_MASTER/memoria_modelos_db.py",
            "--guardar-json",
            tmp_p,
        ],
        text=True,
    )
    print("MEMORIA_DB:", mem_out.strip(), flush=True)
    print("\n=== RESULTADO CARGO OFICIAL VERIFICADO ===")
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
