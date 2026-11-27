#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
subir_sara_por_archivo_sala_social_18168005.py
Ejecuta la vía directa indicada por el Dr. Ignacio Pastor Tapia Vargas ("a sala por archivo"):
  1. Carga NUREJ 10169733 en EXPEDIENTE (#full-width-tab-0) para dejar limpia la barra superior.
  2. Entra a la pestaña ARCHIVO (#full-width-tab-4 -> #full-width-tabpanel-4).
  3. En 'Presentar Memorial de Desarchivo':
     • Paso 0 (Lista Distritos): selecciona 'Chuquisaca' ('ojsirejch.oj.gob.bo').
     • Paso 1 (Unidad): selecciona '18168005' -> 'SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1.'
       (verificando con candado estricto que el texto visible sea SALA SOCIAL 1 y jamás Juzgado 3°).
     • Paso 2 (*.PDF, máx. 10 MB): adjunta el paquete firmado de 77 págs. (6.93 MB).
     • Paso 3: pulsa '#bt1' (PRESENTAR DOCUMENTO DE DESARCHIVO), espera confirmación XHR/tabla,
       pulsa '#bt2' (REFRESCAR) y guarda el Comprobante Oficial SIREJ en PDF + PNG + Carpeta Roja.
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
    rellenar_inputs_texto_visibles,
    sha256_bytes,
    sha256_file,
)
from subir_sara_directo_sala_social_18168005 import (  # noqa: E402
    PDF_SARA,
    abrir_expediente_exacto,
    limpiar_capas_mui,
    seleccionar_mui_limpio,
)

RED_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
CLAVE_UNICA = "10169733__06_ArchivoDirecto_SalaSocial1_18168005_Sarah_Queja_9Anexos"
DESC_SIREJ = (
    "SALA SOCIAL 1RA NUREJ 10169733 QUEJA DIRECTA ART 281.II CPC AUTO 20/2026 "
    "APERSONAMIENTO MARVIN MEDRANO VASER LIPO CENTER SRL TERCERO AD CAUTELAM AV 131/2026 Y 9 ANEXOS QR"
)


def main() -> int:
    if not PDF_SARA.is_file():
        print(f"ERROR: No existe el PDF listo en {PDF_SARA}", file=sys.stderr)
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
        browser = conectar_cdp_paciente(pw, timeout_ms=120000)
        sirej_tabs = [
            pg for ctx in browser.contexts for pg in ctx.pages
            if "sirej.organojudicial.gob.bo/admin" in pg.url
        ]
        if not sirej_tabs:
            print("ERROR: Abra https://sirej.organojudicial.gob.bo/admin autenticado en Chrome.", file=sys.stderr)
            return 2

        page = sirej_tabs[-1]
        page.bring_to_front()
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

        print("\n>>> [1/5] Cargando NUREJ 10169733 en pestaña EXPEDIENTE para fijar contexto limpio...", flush=True)
        abrir_expediente_exacto(page, "10169733")

        print(">>> [2/5] Entrando a pestaña ARCHIVO (#full-width-tab-4)...", flush=True)
        limpiar_capas_mui(page)
        page.locator("#full-width-tab-4").first.click(force=True)
        time.sleep(1.5)
        limpiar_capas_mui(page)

        # Inspeccionar selectores exactos dentro de #full-width-tabpanel-4
        controles_p4 = page.evaluate("""() => {
            const p4 = document.getElementById('full-width-tabpanel-4');
            if (!p4) return {};
            const ids = Array.from(p4.querySelectorAll('[id]')).map(el => ({
                id: el.id,
                tag: el.tagName,
                role: el.getAttribute('role') || '',
                type: el.type || '',
                txt: (el.innerText || '').trim().slice(0, 80)
            }));
            const selects = Array.from(p4.querySelectorAll('.MuiSelect-root, [role="button"]')).map((el, idx) => ({
                idx,
                id: el.id || '',
                parentId: el.parentElement?.id || '',
                label: (el.closest('.MuiFormControl-root')?.querySelector('label')?.innerText || '').trim(),
                txt: (el.innerText || '').trim()
            }));
            return {ids, selects};
        }""")
        print(f"    • Controles detectados en ARCHIVO: {json.dumps(controles_p4, ensure_ascii=False)}", flush=True)

        # Determinar los 2 selectores de 'Presentar Memorial de Desarchivo' (Paso 0: Distrito, Paso 1: Unidad)
        # Nota: arriba de tabpanel-4 hay un primer select 'Seleccione el distrito donde desea buscar' (Búsqueda en Archivo),
        # y abajo en 'Presentar Memorial de Desarchivo' están Paso 0 (Distrito a Remitir) y Paso 1 (Unidad a Remitir).
        # Marquemos temporalmente atributos data-agy-idx en los .MuiSelect-root de #full-width-tabpanel-4 para apuntar con precisión milimétrica.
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
        print(f"    • Selects MUI numerados en ARCHIVO: {selects_meta}", flush=True)

        # Encontrar los 3 selects de ARCHIVO: [0]=buscar distrito arriba, [1]=remitir distrito, [2]=remitir unidad
        idx_dist_buscar = 0 if len(selects_meta) >= 3 else None
        idx_dist_remitir = None
        idx_unidad_remitir = None
        for s in selects_meta:
            lbl_low = s["lbl"].lower()
            if "buscar" in lbl_low and "distrito" in lbl_low:
                idx_dist_buscar = s["idx"]
            elif "remitir" in lbl_low and "distrito" in lbl_low:
                idx_dist_remitir = s["idx"]
            elif "unidad" in lbl_low:
                idx_unidad_remitir = s["idx"]

        # Fallback por posición si las etiquetas cambian: [0]=buscar distrito, [1]=remitir distrito, [2]=remitir unidad
        if idx_dist_remitir is None and len(selects_meta) >= 3:
            idx_dist_remitir = 1
        if idx_unidad_remitir is None and len(selects_meta) >= 3:
            idx_unidad_remitir = 2

        if idx_dist_remitir is None or idx_unidad_remitir is None:
            raise RuntimeError(f"No se identificaron los selects de Remitir Distrito/Unidad en ARCHIVO: {selects_meta}")

        # Ejecutar primero BUSQUEDA ARCHIVO arriba (hallazgo Dr. Tapia) para que el comprobante muestre NUREJ + Unidad Actual
        if idx_dist_buscar is not None:
            sel_busq_css = f"#full-width-tabpanel-4 [data-agy-sel='{idx_dist_buscar}']"
            seleccionar_mui_limpio(page, sel_busq_css, preferred_val="ojsirejch.oj.gob.bo", keywords=("CHUQUISACA",))
            time.sleep(1.0)
            inp_nurej_arch = page.locator("#full-width-tabpanel-4 #tfnurej")
            if inp_nurej_arch.count() > 0:
                inp_nurej_arch.first.click(force=True)
                page.keyboard.press("Meta+A")
                page.keyboard.press("Backspace")
                inp_nurej_arch.first.type("10169733", delay=70)
                time.sleep(0.3)
                btn_ba = page.locator("#full-width-tabpanel-4 button").filter(has_text="BUSQUEDA ARCHIVO")
                if btn_ba.count() > 0:
                    btn_ba.first.click(force=True)
                    time.sleep(1.8)
            # Re-etiquetar selects tras el renderizado de Búsqueda en Archivo
            page.evaluate("""() => {
                const p4 = document.getElementById('full-width-tabpanel-4');
                if (!p4) return;
                Array.from(p4.querySelectorAll('.MuiSelect-root')).forEach((el, idx) => {
                    el.setAttribute('data-agy-sel', String(idx));
                });
            }""")

        sel_dist_css = f"#full-width-tabpanel-4 [data-agy-sel='{idx_dist_remitir}']"
        sel_unid_css = f"#full-width-tabpanel-4 [data-agy-sel='{idx_unidad_remitir}']"

        print(f">>> [3/5] Seleccionando Paso 0 Distrito Chuquisaca ({sel_dist_css})...", flush=True)
        ok_dist, dist_val, dist_txt, dist_all = seleccionar_mui_limpio(
            page,
            sel_dist_css,
            preferred_val="ojsirejch.oj.gob.bo",
            keywords=("CHUQUISACA",),
        )
        print(f"    • Distrito seleccionado: ok={ok_dist} | val={dist_val} | txt='{dist_txt}'", flush=True)
        if not ok_dist:
            raise RuntimeError(f"No se pudo seleccionar Chuquisaca en ARCHIVO ({dist_all}).")

        # Esperar carga XHR de todas las unidades de Chuquisaca
        time.sleep(2.2)

        # Re-etiquetar selects por si React re-renderizó el nodo de Unidad al cambiar Distrito
        page.evaluate("""() => {
            const p4 = document.getElementById('full-width-tabpanel-4');
            if (!p4) return;
            Array.from(p4.querySelectorAll('.MuiSelect-root')).forEach((el, idx) => {
                el.setAttribute('data-agy-sel', String(idx));
            });
        }""")

        print(f">>> [4/5] Seleccionando Paso 1 Unidad '18168005' -> SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1. ({sel_unid_css})...", flush=True)
        ok_uni, uni_val, uni_txt, uni_all = seleccionar_mui_limpio(
            page,
            sel_unid_css,
            preferred_val="18168005",
            keywords=("SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1", "SALA SOCIAL Y ADMINISTRATIVA 1", "SALA SOCIAL"),
        )
        salas_sociales = [x for x in uni_all if "SOCIAL" in x.get("txt", "").upper() or "SALA" in x.get("txt", "").upper()]
        print(f"    • Salas detectadas en Chuquisaca: {salas_sociales}", flush=True)
        print(f"    • Unidad seleccionada: ok={ok_uni} | val={uni_val} | txt='{uni_txt}'", flush=True)

        if not ok_uni:
            raise RuntimeError(f"CANDADO ACTIVADO: No se encontró Sala Social 1ª (18168005) en Unidad de ARCHIVO. Total unidades={len(uni_all)}.")

        # Candado estricto sobre el texto visible del select de Unidad
        txt_vis_uni = (page.locator(sel_unid_css).first.inner_text() or "").strip()
        print(f"    • Texto visible confirmado en Paso 1 Unidad: '{txt_vis_uni}'", flush=True)
        if "SALA SOCIAL" not in txt_vis_uni.upper() or "TRAB. Y SEG. SOCIAL 3" in txt_vis_uni.upper():
            raise RuntimeError(f"CANDADO ACTIVADO: Unidad visible '{txt_vis_uni}' no es Sala Social. Abortado.")

        # Rellenar cualquier campo adicional de texto/email en la sección de presentación si existiera (sin tocar el buscador superior de archivo)
        fc = page.locator("#full-width-tabpanel-4 #filechooser")
        if fc.count() == 0:
            fc = page.locator("#full-width-tabpanel-4 input[type='file']")
        print(f"    • Adjuntando PDF ({PDF_SARA.stat().st_size/1024/1024:.2f} MB < 10 MB)...", flush=True)
        fc.first.set_input_files(str(PDF_SARA))
        time.sleep(1.6)

        limpiar_capas_mui(page)
        bt1 = page.locator("#full-width-tabpanel-4 #bt1")
        if bt1.count() == 0:
            bt1 = page.locator("#full-width-tabpanel-4 button").filter(has_text="PRESENTAR DOCUMENTO")
        bt1.first.scroll_into_view_if_needed()

        if bt1.first.is_disabled():
            diag = page.evaluate("""() => document.getElementById('full-width-tabpanel-4')?.innerText || ''""")
            raise RuntimeError(f"#bt1 sigue deshabilitado en ARCHIVO. Texto panel: {diag[:800]}")

        # Re-verificación final pre-clic
        txt_vis_final = (page.locator(sel_unid_css).first.inner_text() or "").strip()
        if "SALA SOCIAL" not in txt_vis_final.upper():
            raise RuntimeError(f"CANDADO PRE-CLIC: Unidad cambió a '{txt_vis_final}'. Abortado.")

        prev_rows = page.locator("#full-width-tabpanel-4 table").last.locator("tbody tr").count()
        xhr_before_post = len(xhr_seen)

        print(f">>> [5/5] Pulsando PRESENTAR DOCUMENTO en ARCHIVO -> {uni_txt} ({uni_val})...", flush=True)
        bt1.first.click(force=True)

        t0 = time.time()
        while (time.time() - t0) < 65.0:
            p4_txt_live = page.evaluate("""() => document.getElementById('full-width-tabpanel-4')?.innerText || ''""")
            post_done = any(x["method"] in ("POST", "PUT") for x in xhr_seen[xhr_before_post:])
            cur_rows = page.locator("#full-width-tabpanel-4 table").last.locator("tbody tr").count()
            if post_done or cur_rows > prev_rows or "anexado" in p4_txt_live.lower() or "enviado" in p4_txt_live.lower() or "registrado" in p4_txt_live.lower():
                time.sleep(2.8)
                break
            time.sleep(0.7)

        page.remove_listener("response", log_xhr)

        bt2 = page.locator("#full-width-tabpanel-4 #bt2")
        if bt2.count() > 0 and not bt2.first.is_disabled():
            bt2.first.click(force=True)
            time.sleep(2.8)

        panel_txt = page.evaluate("""() => document.getElementById('full-width-tabpanel-4')?.innerText || ''""")

        ts = now_slug()
        etiqueta_corta = "06_ArchivoDirecto_SalaSocial1_18168005_Sarah_9Anexos"
        cargo_pdf = CARGOS_OUT / f"CARGO_SIREJ_SALA_SOCIAL_1RA_18168005_10169733_{ts}.pdf"
        cargo_png = CARGOS_OUT / f"CARGO_SIREJ_SALA_SOCIAL_1RA_18168005_10169733_{ts}.png"
        pdf_bytes = cdp_pdf_oficio(cdp)
        cargo_pdf.write_bytes(pdf_bytes)
        page.screenshot(path=str(cargo_png), full_page=True)

        for dst in (ROJA_CARGOS, DRIVE_SYNC):
            dst.mkdir(parents=True, exist_ok=True)
            (dst / cargo_pdf.name).write_bytes(pdf_bytes)

        roja_engrapable = RED_DIR / "COMPROBANTE_OFICIAL_SIREJ_SALA_SOCIAL_1RA_18168005__NUREJ_10169733__ENGRAPAR_ADELANTE_DE_LAS_9_HOJAS_A4.pdf"
        shutil.copy2(cargo_pdf, roja_engrapable)

        post_xhrs = xhr_seen[xhr_before_post:]
        res = {
            "fecha_hora_bo": now_iso(),
            "canal": f"ARCHIVO_DIRECTO_UNIDAD ({uni_val} -> {uni_txt})",
            "nurej": "10169733",
            "etiqueta": etiqueta_corta,
            "archivo_subido": PDF_SARA.name,
            "peso_mb": round(PDF_SARA.stat().st_size / (1024 * 1024), 2),
            "sha256_pdf_subido": sha256_file(PDF_SARA),
            "comprobante_pdf": str(cargo_pdf),
            "comprobante_roja_engrapable": str(roja_engrapable),
            "comprobante_png": str(cargo_png),
            "sha256_comprobante": sha256_bytes(pdf_bytes),
            "extracto_tabla": panel_txt[:2200],
            "xhr_responses": post_xhrs,
        }

        conn.execute(
            "INSERT OR REPLACE INTO envios_unicos (nurej, pdf_enviado, sha256_pdf, fecha_envio, cargo_pdf, sha256_cargo) VALUES (?, ?, ?, ?, ?, ?)",
            (
                CLAVE_UNICA,
                PDF_SARA.name,
                res["sha256_pdf_subido"],
                res["fecha_hora_bo"],
                cargo_pdf.name,
                res["sha256_comprobante"],
            ),
        )
        try:
            conn.execute(
                "UPDATE procesos SET cargo_archivo = ?, ultima_revision = ? WHERE nurej = '10169733'",
                (cargo_pdf.name, res["fecha_hora_bo"]),
            )
        except Exception:
            pass
        conn.commit()
        conn.close()

        print("\n=== ENVIO DIRECTO A SECRETARIA SALA SOCIAL 1RA (18168005) POR ARCHIVO COMPLETADO ===")
        print(json.dumps(res, indent=2, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
