#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
subir_carla_por_archivo_sala_social_18168005.py
Ejecuta la misma jugada maestra verificada con el Dr. Ignacio Pastor Tapia Vargas para CARLA VALERIA LOAYZA REYES ORTIZ (NUREJ 10209417):
  1. En pestaña EXPEDIENTE (#full-width-tab-0), escribe '10209417' en #tfnurej (y cierra el banner rojo de Secretaría
     dejando visible '10209417' arriba).
  2. Entra a la pestaña ARCHIVO (#full-width-tab-4).
  3. En 'Búsqueda de expediente en Archivo': selecciona 'Chuquisaca', escribe '10209417' y pulsa 'BUSQUEDA ARCHIVO'
     para que el comprobante impreso muestre 'Nurej: 10209417' + 'Unidad Actual: JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3.'.
  4. En 'Presentar Memorial de Desarchivo':
     • Paso 0 (Lista Distritos): 'Chuquisaca' ('ojsirejch.oj.gob.bo')
     • Paso 1 (Unidad): '18168005' -> 'SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1.' (candado estricto: jamás Juzgado 3°)
     • Paso 2 (*.PDF < 10 MB): adjunta el paquete firmado completo de Carla Loayza (Queja Art. 281.II + 8 Anexos QR)
     • Paso 3: pulsa '#bt1' (PRESENTAR DOCUMENTO DE DESARCHIVO), refresca ('#bt2'), y genera en 1 sola hoja A4
       escala de grises de alto contraste el Comprobante Oficial SIREJ en la Carpeta Roja del Escritorio.
"""

import io
import json
import shutil
import sqlite3
import subprocess
import sys
import time
from pathlib import Path

import pypdfium2 as pdfium
from PIL import ImageOps
from playwright.sync_api import sync_playwright
from reportlab.lib.pagesizes import A4
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas as rl_canvas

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
from subir_sara_directo_sala_social_18168005 import (  # noqa: E402
    limpiar_capas_mui,
    seleccionar_mui_limpio,
)

RED_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
PDF_CARLA = (
    BASE_DIR
    / "02_FIRMADOS_LISTOS"
    / "REVISION_PREVIA_26_NOV_2026"
    / "07_SALA_SOCIAL_1RA_ARCHIVO_18168005__NUREJ_10209417__CARLA_LOAYZA_QUEJA_ART281_SUBIDA_COMPULSA_DEMOLICION_MULTA_1000BS_EFECTO_DEVOLUTIVO_MARVIN_AV131_Y_8_ANEXOS_FIRMADO_A4.pdf"
)
CLAVE_UNICA = "10209417__07_ArchivoDirecto_SalaSocial1_18168005_Carla_Queja_8Anexos"


def pdf_primera_pagina_a4_gris(pdf_bytes: bytes, dst_path: Path) -> bytes:
    """Convierte la página 1 del comprobante SIREJ en 1 sola página A4 en escala de grises nítida."""
    doc = pdfium.PdfDocument(pdf_bytes)
    pil_img = doc[0].render(scale=3.0).to_pil().convert("L")
    pil_img = ImageOps.autocontrast(pil_img, cutoff=0.5)
    doc.close()

    buf_img = io.BytesIO()
    pil_img.save(buf_img, format="PNG")
    buf_img.seek(0)

    out_buf = io.BytesIO()
    w_a4, h_a4 = A4
    margin = 24.0
    avail_w = w_a4 - 2 * margin
    avail_h = h_a4 - 2 * margin
    iw, ih = pil_img.size
    ratio = min(avail_w / iw, avail_h / ih)
    dw, dh = iw * ratio, ih * ratio
    x = (w_a4 - dw) / 2.0
    y = h_a4 - margin - dh

    c = rl_canvas.Canvas(out_buf, pagesize=A4)
    c.drawImage(ImageReader(buf_img), x, y, width=dw, height=dh)
    c.save()
    final_b = out_buf.getvalue()
    dst_path.write_bytes(final_b)
    return final_b


def main() -> int:
    if not PDF_CARLA.is_file():
        print(f"ERROR: No existe el PDF listo en {PDF_CARLA}", file=sys.stderr)
        return 1

    size_mb = PDF_CARLA.stat().st_size / (1024 * 1024)
    if size_mb > 9.85:
        print(f"ERROR: {PDF_CARLA.name} pesa {size_mb:.2f} MB (> 10 MB límite SIREJ).", file=sys.stderr)
        return 1

    CARGOS_OUT.mkdir(parents=True, exist_ok=True)
    ROJA_CARGOS.mkdir(parents=True, exist_ok=True)
    DRIVE_SYNC.mkdir(parents=True, exist_ok=True)

    conn = sqlite3.connect(DB_PATH)
    ya = conn.execute("SELECT cargo_pdf FROM envios_unicos WHERE nurej = ?", (CLAVE_UNICA,)).fetchone()
    if ya:
        print(f"[PROTECCION DUPLICADOS] Ya fue enviado previamente con cargo: {ya[0]}")
        conn.close()
        return 0

    with sync_playwright() as pw:
        subprocess.run(["osascript", "-e", 'tell application "Google Chrome" to activate'], check=False)
        browser = conectar_cdp_paciente(pw, timeout_ms=300000)
        sirej_tabs = [
            pg for ctx in browser.contexts for pg in ctx.pages
            if "sirej.organojudicial.gob.bo/admin" in pg.url
        ]
        if not sirej_tabs:
            print("ERROR: Abra https://sirej.organojudicial.gob.bo/admin autenticado en Chrome.", file=sys.stderr)
            return 2

        page = sirej_tabs[-1]
        page.bring_to_front()
        page.mouse.move(5, 5)
        cdp = page.context.new_cdp_session(page)
        cdp.send("Page.enable")

        xhr_seen = []

        def log_xhr(resp):
            if "wssirej" in resp.url.lower() or "oj.gob.bo" in resp.url.lower():
                if resp.request.resource_type in ("xhr", "fetch"):
                    try:
                        b = resp.json()
                    except Exception:
                        try:
                            b = resp.text()[:600]
                        except Exception:
                            b = "<binary>"
                    xhr_seen.append({"method": resp.request.method, "url": resp.url, "status": resp.status, "body": b})

        page.on("response", log_xhr)

        print("\n>>> [1/5] Fijando NUREJ 10209417 en la barra superior (pestaña EXPEDIENTE)...", flush=True)
        limpiar_capas_mui(page)
        page.locator("#full-width-tab-0").first.click(force=True)
        time.sleep(0.5)
        campo_top = page.locator("#tfnurej").first
        campo_top.click(force=True)
        page.keyboard.press("Meta+A")
        page.keyboard.press("Backspace")
        campo_top.type("10209417", delay=70)
        page.evaluate("""() => {
            const el = document.getElementById('tfnurej');
            if (!el) return;
            const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value')?.set;
            const prev = el.value;
            if (setter) setter.call(el, '10209417');
            else el.value = '10209417';
            if (el._valueTracker) el._valueTracker.setValue(prev === '10209417' ? '' : prev);
            el.dispatchEvent(new Event('input', { bubbles: true }));
            el.dispatchEvent(new Event('change', { bubbles: true }));
        }""")
        time.sleep(0.4)
        limpiar_capas_mui(page)

        print(">>> [2/5] Entrando a pestaña ARCHIVO (#full-width-tab-4) y ejecutando BUSQUEDA ARCHIVO -> 10209417...", flush=True)
        page.locator("#full-width-tab-4").first.click(force=True)
        time.sleep(1.5)
        limpiar_capas_mui(page)

        selects_meta = page.evaluate("""() => {
            const p4 = document.getElementById('full-width-tabpanel-4');
            if (!p4) return [];
            const sels = Array.from(p4.querySelectorAll('.MuiSelect-root'));
            return sels.map((el, idx) => {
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
            lbl_low = s["lbl"].lower()
            if "buscar" in lbl_low and "distrito" in lbl_low:
                idx_dist_buscar = s["idx"]
            elif "remitir" in lbl_low and "distrito" in lbl_low:
                idx_dist_remitir = s["idx"]
            elif "unidad" in lbl_low:
                idx_unidad_remitir = s["idx"]

        if idx_dist_buscar is not None:
            sel_busq_css = f"#full-width-tabpanel-4 [data-agy-sel='{idx_dist_buscar}']"
            seleccionar_mui_limpio(page, sel_busq_css, preferred_val="ojsirejch.oj.gob.bo", keywords=("CHUQUISACA",))
            time.sleep(1.0)
            inp_nurej_arch = page.locator("#full-width-tabpanel-4 #tfnurej")
            if inp_nurej_arch.count() > 0:
                inp_nurej_arch.first.click(force=True)
                page.keyboard.press("Meta+A")
                page.keyboard.press("Backspace")
                inp_nurej_arch.first.type("10209417", delay=70)
                time.sleep(0.3)
                btn_ba = page.locator("#full-width-tabpanel-4 button").filter(has_text="BUSQUEDA ARCHIVO")
                if btn_ba.count() > 0:
                    btn_ba.first.click(force=True)
                    time.sleep(2.0)

        page.evaluate("""() => {
            const p4 = document.getElementById('full-width-tabpanel-4');
            if (!p4) return;
            Array.from(p4.querySelectorAll('.MuiSelect-root')).forEach((el, idx) => {
                el.setAttribute('data-agy-sel', String(idx));
            });
        }""")

        sel_dist_css = f"#full-width-tabpanel-4 [data-agy-sel='{idx_dist_remitir}']"
        sel_unid_css = f"#full-width-tabpanel-4 [data-agy-sel='{idx_unidad_remitir}']"

        print(">>> [3/5] Seleccionando Paso 0 Distrito Chuquisaca...", flush=True)
        ok_dist, dist_val, dist_txt, dist_all = seleccionar_mui_limpio(
            page,
            sel_dist_css,
            preferred_val="ojsirejch.oj.gob.bo",
            keywords=("CHUQUISACA",),
        )
        if not ok_dist:
            raise RuntimeError(f"No se pudo seleccionar Chuquisaca en ARCHIVO ({dist_all}).")
        time.sleep(2.0)

        page.evaluate("""() => {
            const p4 = document.getElementById('full-width-tabpanel-4');
            if (!p4) return;
            Array.from(p4.querySelectorAll('.MuiSelect-root')).forEach((el, idx) => {
                el.setAttribute('data-agy-sel', String(idx));
            });
        }""")

        print(">>> [4/5] Seleccionando Paso 1 Unidad '18168005' -> SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1. ...", flush=True)
        ok_uni, uni_val, uni_txt, uni_all = seleccionar_mui_limpio(
            page,
            sel_unid_css,
            preferred_val="18168005",
            keywords=("SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1", "SALA SOCIAL Y ADMINISTRATIVA 1", "SALA SOCIAL"),
        )
        print(f"    • Unidad seleccionada: ok={ok_uni} | val={uni_val} | txt='{uni_txt}'", flush=True)
        if not ok_uni:
            raise RuntimeError(f"CANDADO ACTIVADO: No se encontró Sala Social 1ª (18168005) en ARCHIVO.")

        txt_vis_uni = (page.locator(sel_unid_css).first.inner_text() or "").strip()
        print(f"    • Texto visible confirmado en Paso 1 Unidad: '{txt_vis_uni}'", flush=True)
        if "SALA SOCIAL" not in txt_vis_uni.upper() or "TRAB. Y SEG. SOCIAL 3" in txt_vis_uni.upper():
            raise RuntimeError(f"CANDADO ACTIVADO: Unidad visible '{txt_vis_uni}' no es Sala Social. Abortado.")

        # Antes de adjuntar, contar los códigos de seguimiento existentes en la tabla para detectar el nuevo
        codigos_previos = set(page.evaluate("""() => {
            const tbls = document.querySelectorAll('#full-width-tabpanel-4 table');
            if (!tbls.length) return [];
            const rows = Array.from(tbls[tbls.length - 1].querySelectorAll('tbody tr'));
            return rows.map(r => (r.innerText || '').trim()).filter(Boolean);
        }"""))

        fc = page.locator("#full-width-tabpanel-4 #filechooser")
        if fc.count() == 0:
            fc = page.locator("#full-width-tabpanel-4 input[type='file']")
        print(f"    • Adjuntando PDF Carla Loayza ({size_mb:.2f} MB < 10 MB)...", flush=True)
        fc.first.set_input_files(str(PDF_CARLA))
        time.sleep(1.6)

        limpiar_capas_mui(page)
        bt1 = page.locator("#full-width-tabpanel-4 #bt1")
        bt1.first.scroll_into_view_if_needed()
        if bt1.first.is_disabled():
            diag = page.evaluate("""() => document.getElementById('full-width-tabpanel-4')?.innerText || ''""")
            raise RuntimeError(f"#bt1 deshabilitado en ARCHIVO: {diag[:700]}")

        txt_vis_final = (page.locator(sel_unid_css).first.inner_text() or "").strip()
        if "SALA SOCIAL" not in txt_vis_final.upper():
            raise RuntimeError(f"CANDADO PRE-CLIC: Unidad cambió a '{txt_vis_final}'. Abortado.")

        xhr_before_post = len(xhr_seen)
        print(f">>> [5/5] Pulsando PRESENTAR DOCUMENTO en ARCHIVO -> {uni_txt} ({uni_val}) para NUREJ 10209417...", flush=True)
        bt1.first.click(force=True)

        t0 = time.time()
        while (time.time() - t0) < 65.0:
            post_ac = any("/ac/" in x["url"] and x["method"] == "POST" for x in xhr_seen[xhr_before_post:])
            codigos_act = set(page.evaluate("""() => {
                const tbls = document.querySelectorAll('#full-width-tabpanel-4 table');
                if (!tbls.length) return [];
                const rows = Array.from(tbls[tbls.length - 1].querySelectorAll('tbody tr'));
                return rows.map(r => (r.innerText || '').trim()).filter(Boolean);
            }"""))
            if post_ac or (codigos_act - codigos_previos):
                time.sleep(2.8)
                break
            time.sleep(0.7)

        page.remove_listener("response", log_xhr)

        bt2 = page.locator("#full-width-tabpanel-4 #bt2")
        if bt2.count() > 0 and not bt2.first.is_disabled():
            bt2.first.click(force=True)
            time.sleep(2.5)

        # Re-ejecutar BUSQUEDA ARCHIVO 10209417 por si #bt2 refrescó la vista superior, para garantizar NUREJ + Unidad Actual en el comprobante
        p4_after = page.evaluate("""() => document.getElementById('full-width-tabpanel-4')?.innerText || ''""")
        if "10209417" not in p4_after or "JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3." not in p4_after:
            inp_nurej_arch = page.locator("#full-width-tabpanel-4 #tfnurej")
            if inp_nurej_arch.count() > 0:
                inp_nurej_arch.first.click(force=True)
                page.keyboard.press("Meta+A")
                page.keyboard.press("Backspace")
                inp_nurej_arch.first.type("10209417", delay=60)
                btn_ba = page.locator("#full-width-tabpanel-4 button").filter(has_text="BUSQUEDA ARCHIVO")
                if btn_ba.count() > 0:
                    btn_ba.first.click(force=True)
                    time.sleep(1.8)

        page.mouse.move(5, 5)
        time.sleep(0.4)

        panel_txt = page.evaluate("""() => document.getElementById('full-width-tabpanel-4')?.innerText || ''""")

        ts = now_slug()
        etiqueta_corta = "07_ArchivoDirecto_SalaSocial1_18168005_Carla_8Anexos"
        cargo_raw_pdf = CARGOS_OUT / f"CARGO_RAW_SALA_SOCIAL_1RA_18168005_10209417_{ts}.pdf"
        cargo_png = CARGOS_OUT / f"CARGO_SIREJ_SALA_SOCIAL_1RA_18168005_10209417_{ts}.png"
        cargo_a4_pdf = CARGOS_OUT / f"CARGO_SIREJ_SALA_SOCIAL_1RA_18168005_10209417_{ts}_A4_GRIS.pdf"

        raw_pdf_bytes = cdp_pdf_oficio(cdp)
        cargo_raw_pdf.write_bytes(raw_pdf_bytes)
        page.screenshot(path=str(cargo_png), full_page=True)

        a4_gris_bytes = pdf_primera_pagina_a4_gris(raw_pdf_bytes, cargo_a4_pdf)

        for dst in (ROJA_CARGOS, DRIVE_SYNC):
            dst.mkdir(parents=True, exist_ok=True)
            (dst / cargo_a4_pdf.name).write_bytes(a4_gris_bytes)

        roja_engrapable = RED_DIR / "COMPROBANTE_OFICIAL_SIREJ_SALA_SOCIAL_1RA_18168005__NUREJ_10209417__ENGRAPAR_ADELANTE_DE_CARLA_LOAYZA_A4.pdf"
        shutil.copy2(cargo_a4_pdf, roja_engrapable)

        post_xhrs = xhr_seen[xhr_before_post:]
        res = {
            "fecha_hora_bo": now_iso(),
            "canal": f"ARCHIVO_DIRECTO_UNIDAD ({uni_val} -> {uni_txt})",
            "nurej": "10209417",
            "etiqueta": etiqueta_corta,
            "archivo_subido": PDF_CARLA.name,
            "peso_mb": round(size_mb, 2),
            "sha256_pdf_subido": sha256_file(PDF_CARLA),
            "comprobante_pdf": str(cargo_a4_pdf),
            "comprobante_roja_engrapable": str(roja_engrapable),
            "comprobante_png": str(cargo_png),
            "sha256_comprobante": sha256_bytes(a4_gris_bytes),
            "extracto_tabla": panel_txt[:2200],
            "xhr_responses": post_xhrs,
        }

        conn.execute(
            "INSERT OR REPLACE INTO envios_unicos (nurej, pdf_enviado, sha256_pdf, fecha_envio, cargo_pdf, sha256_cargo) VALUES (?, ?, ?, ?, ?, ?)",
            (
                CLAVE_UNICA,
                PDF_CARLA.name,
                res["sha256_pdf_subido"],
                res["fecha_hora_bo"],
                cargo_a4_pdf.name,
                res["sha256_comprobante"],
            ),
        )
        try:
            conn.execute(
                "UPDATE procesos SET cargo_archivo = ?, ultima_revision = ? WHERE nurej = '10209417'",
                (cargo_a4_pdf.name, res["fecha_hora_bo"]),
            )
        except Exception:
            pass
        conn.commit()
        conn.close()

        print("\n=== ENVIO DIRECTO DE CARLA LOAYZA (10209417) A SECRETARIA SALA SOCIAL 1RA (18168005) COMPLETADO ===")
        print(json.dumps(res, indent=2, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
