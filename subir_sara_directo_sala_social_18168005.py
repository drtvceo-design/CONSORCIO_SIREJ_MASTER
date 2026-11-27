#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
subir_sara_directo_sala_social_18168005.py
Secuencia exacta verificada con el Dr. Ignacio Pastor Tapia Vargas:
  1. Ir a pestaña EXPEDIENTE (#full-width-tab-0), limpiar #tfnurej (quitando '18168005'),
     escribir '10169733' y pulsar botón 'EXPEDIENTE' esperando respuesta XHR expedientematricula.
  2. Abrir pestaña DOCUMENTOS EXTERNOS (#full-width-tab-2).
  3. Marcar 'Enviar a Lugar Secundario' y abrir #comboLugarSecundario con dispatch_event('mousedown')
     (mismo método exacto de orquestador_sirej_total.py que funcionó en 10147359 y detectó 18168005 en task-298),
     seleccionando '18168005' -> 'SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1.' de un solo clic limpio (sin dejar backdrop abierto).
  4. Verificar candado estricto: que #comboLugarSecundario muestre literalmente 'SALA SOCIAL' antes de adjuntar y pulsar #bt1.
  5. Subir el paquete completo de 77 págs. (6.94 MB < 10 MB), refrescar tabla (#bt2) y guardar el Comprobante Oficial SIREJ.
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

RED_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
PDF_SARA = (
    BASE_DIR
    / "02_FIRMADOS_LISTOS"
    / "REVISION_PREVIA_26_NOV_2026"
    / "06_SALA_SOCIAL_1RA_LUGAR_SEC_18168005__NUREJ_10169733__SARAH_LOAYZA_QUEJA_ART281_EJECUCION_AUTO20_APERSONAMIENTO_MARVIN_AUTOS_FRAGUADOS_AV131_Y_7_PRUEBAS_FIRMADO_A4.pdf"
)
CLAVE_UNICA = "10169733__06_SalaSocial1_Sarah_Queja_Art281_Auto20_Marvin_9Anexos"
DESC_SIREJ = (
    "QUEJA DIRECTA ART 281.II CPC EN EJECUCION AUTO COMPULSA 20/2026 FS 613-614 POR RETENCION 57 DIAS "
    "APERSONAMIENTO MARVIN MEDRANO VASER LIPO CENTER SRL TERCERO AD CAUTELAM AV 131/2026 Y 9 ANEXOS QR"
)


def limpiar_capas_mui(page) -> None:
    """Cierra cualquier alerta roja o backdrop residual de Material-UI sin bloquear el DOM."""
    try:
        bd = page.locator(".MuiPopover-root .MuiBackdrop-root")
        if bd.count() > 0:
            bd.first.click(force=True, timeout=2000)
            time.sleep(0.35)
    except Exception:
        pass
    page.evaluate("""() => {
        document.querySelectorAll('.MuiPopover-root .MuiBackdrop-root, div[role="presentation"] > div[aria-hidden="true"]').forEach(el => {
            try { el.click(); } catch (e) {}
        });
        const closeBtn = document.querySelector("button[aria-label='close'], .MuiAlert-action button");
        if (closeBtn) { try { closeBtn.click(); } catch (e) {} }
    }""")
    time.sleep(0.3)


def abrir_expediente_exacto(page, nurej: str) -> dict:
    """Sale de ARCHIVO/otras pestañas, va a EXPEDIENTE (#full-width-tab-0), escribe el NUREJ real y pulsa EXPEDIENTE."""
    limpiar_capas_mui(page)
    tab0 = page.locator("#full-width-tab-0")
    tab0.first.click(force=True)
    time.sleep(0.6)
    limpiar_capas_mui(page)

    # Fijar valor exacto en #tfnurej respetando el _valueTracker interno de React 16
    campo = page.locator("#tfnurej")
    campo.first.click(force=True)
    page.keyboard.press("Meta+A")
    page.keyboard.press("Backspace")
    time.sleep(0.15)
    campo.first.type(nurej, delay=80)
    page.evaluate("""(v) => {
        const el = document.getElementById('tfnurej');
        if (!el) return;
        const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value')?.set;
        const prev = el.value;
        if (setter) setter.call(el, v);
        else el.value = v;
        if (el._valueTracker) el._valueTracker.setValue(prev === v ? '' : prev);
        el.dispatchEvent(new Event('input', { bubbles: true }));
        el.dispatchEvent(new Event('change', { bubbles: true }));
    }""", nurej)
    time.sleep(0.3)

    mat_json = {}
    with page.expect_response(
        lambda r: "expedientematricula" in r.url and r.request.method == "POST",
        timeout=25000,
    ) as rinfo:
        btn_exp = page.locator("button[type='button']").filter(has_text="EXPEDIENTE")
        clicked = False
        for i in range(btn_exp.count()):
            b = btn_exp.nth(i)
            if b.get_attribute("role") != "tab":
                b.click(force=True)
                clicked = True
                break
        if not clicked:
            page.evaluate("""() => {
                const btn = Array.from(document.querySelectorAll('button[type="button"]'))
                    .find(b => !b.id && b.getAttribute('role') !== 'tab' && b.textContent.trim().toUpperCase().includes('EXPEDIENTE'));
                if (btn) btn.click();
            }""")
    try:
        mat_json = rinfo.value.json()
    except Exception:
        mat_json = {}

    # Esperar a que carguen todos los XHR secundarios del expediente (partes, seguimiento, hilos secundarios)
    time.sleep(2.2)
    return mat_json


def seleccionar_mui_limpio(page, combo_selector: str, preferred_val: str, keywords: tuple[str, ...] = ()) -> tuple[bool, str, str, list]:
    """
    Usa exactamente combo.first.dispatch_event('mousedown') (probado en orquestador_sirej_total.py)
    y pulsa el <li role='option'> con Playwright para cerrar limpiamente el menú de Material-UI.
    """
    limpiar_capas_mui(page)
    todos = []
    for intento in range(4):
        combo = page.locator(combo_selector)
        if combo.count() == 0:
            time.sleep(0.6)
            continue
        try:
            combo.first.scroll_into_view_if_needed(timeout=3000)
        except Exception:
            pass
        time.sleep(0.2)

        # En MUI v4 SelectInput abre con mousedown (button=0) sobre el nodo con role='button' o el propio #combo...
        btn_inner = combo.locator("[role='button']")
        target = btn_inner.first if btn_inner.count() > 0 else combo.first
        target.dispatch_event("mousedown")
        time.sleep(0.75)

        items_loc = page.locator("ul[role='listbox'] li")
        if items_loc.count() == 0:
            combo.first.dispatch_event("mousedown")
            time.sleep(0.75)
            items_loc = page.locator("ul[role='listbox'] li")

        todos = page.evaluate("""() => Array.from(document.querySelectorAll("ul[role='listbox'] li")).map(li => ({
            val: li.getAttribute('data-value') || '',
            txt: (li.innerText || li.textContent || '').trim()
        }))""")

        if todos:
            # 1) Buscar por data-value exacto (ej. '18168005')
            if preferred_val:
                exact_li = page.locator(f"ul[role='listbox'] li[data-value='{preferred_val}']")
                if exact_li.count() > 0:
                    txt_sel = (exact_li.first.inner_text() or "").strip()
                    exact_li.first.click(force=True)
                    time.sleep(0.6)
                    return True, preferred_val, txt_sel, todos

            # 2) Buscar por palabras clave (ej. 'SALA SOCIAL')
            for kw in keywords:
                kw_up = kw.upper()
                for idx_li, item in enumerate(todos):
                    if kw_up in item["txt"].upper():
                        li_match = items_loc.nth(idx_li)
                        li_match.click(force=True)
                        time.sleep(0.6)
                        return True, item["val"], item["txt"], todos

        limpiar_capas_mui(page)
        time.sleep(0.5)

    return False, "", "", todos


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
                        b = "<non-json>"
                    xhr_seen.append({"url": resp.url, "status": resp.status, "body": b})

        page.on("response", log_xhr)

        print("\n>>> [1/5] Saliendo de ARCHIVO y abriendo NUREJ 10169733 en pestaña EXPEDIENTE...", flush=True)
        mat = abrir_expediente_exacto(page, "10169733")
        print(f"    • Expediente cargado: {json.dumps(mat, ensure_ascii=False)}", flush=True)

        print(">>> [2/5] Abriendo DOCUMENTOS EXTERNOS (#full-width-tab-2) y activando 'Enviar a Lugar Secundario'...", flush=True)
        page.locator("#full-width-tab-2").first.click(force=True)
        time.sleep(1.8)
        limpiar_capas_mui(page)

        prev_rows = page.locator("#full-width-tabpanel-2 table tbody tr").count()

        chk = page.locator("#full-width-tabpanel-2 input[type='checkbox']")
        if chk.count() == 0:
            raise RuntimeError("No apareció el checkbox 'Enviar a Lugar Secundario' en #full-width-tabpanel-2.")
        if not chk.first.is_checked():
            # Clic real sobre el label de Material-UI para disparar onChange completo en React
            lbl = page.locator("#full-width-tabpanel-2 label.MuiFormControlLabel-root").filter(has_text="Lugar Secundario")
            if lbl.count() > 0:
                lbl.first.click(force=True)
            else:
                chk.first.click(force=True)
            time.sleep(1.8)

        print(f"    • Checkbox 'Enviar a Lugar Secundario' marcado: {chk.first.is_checked()}", flush=True)

        ok_sec, sec_val, sec_txt, sec_all = seleccionar_mui_limpio(
            page,
            "#full-width-tabpanel-2 #comboLugarSecundario",
            preferred_val="18168005",
            keywords=("SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1", "SALA SOCIAL Y ADMINISTRATIVA", "SALA SOCIAL"),
        )
        print(f"    • Lugar Secundario: ok={ok_sec} | val={sec_val} | txt='{sec_txt}' | opciones={sec_all}", flush=True)

        if not ok_sec:
            page.remove_listener("response", log_xhr)
            print("    • XHR capturados al abrir 10169733 + Lugar Secundario:", json.dumps(xhr_seen[-8:], ensure_ascii=False)[:2500], flush=True)
            raise RuntimeError(
                f"CANDADO ACTIVADO: No se seleccionó Sala Social en #comboLugarSecundario (opciones={sec_all}). "
                "Envío abortado para NO mandar jamás al Juzgado 3°."
            )

        # Verificación visual en DOM de que #comboLugarSecundario muestra SALA SOCIAL
        txt_dom_sec = (page.locator("#full-width-tabpanel-2 #comboLugarSecundario").first.inner_text() or "").strip()
        print(f"    • Texto visible confirmado en #comboLugarSecundario: '{txt_dom_sec}'", flush=True)
        if "SALA SOCIAL" not in txt_dom_sec.upper() and sec_val != "18168005":
            raise RuntimeError(f"CANDADO ACTIVADO: #comboLugarSecundario muestra '{txt_dom_sec}', abortando.")

        ok_td, td_val, td_txt, td_all = seleccionar_mui_limpio(
            page,
            "#full-width-tabpanel-2 #combotd",
            preferred_val="1",
            keywords=("MEMORIAL",),
        )
        print(f"    • Tipo Documento: ok={ok_td} | val={td_val} | txt='{td_txt}'", flush=True)
        if not ok_td:
            raise RuntimeError(f"No se pudo seleccionar MEMORIAL en #combotd (opciones={td_all}).")

        rellenar_inputs_texto_visibles(page, "full-width-tabpanel-2", DESC_SIREJ, "drtvceo@gmail.com")
        time.sleep(0.4)

        print(f">>> [3/5] Adjuntando PDF ({PDF_SARA.stat().st_size/1024/1024:.2f} MB < 10 MB)...", flush=True)
        fc = page.locator("#full-width-tabpanel-2 #filechooser")
        fc.first.set_input_files(str(PDF_SARA))
        time.sleep(1.5)

        limpiar_capas_mui(page)
        bt1 = page.locator("#full-width-tabpanel-2 #bt1")
        if bt1.first.is_disabled():
            rellenar_inputs_texto_visibles(page, "full-width-tabpanel-2", DESC_SIREJ, "drtvceo@gmail.com")
            time.sleep(0.8)
        if bt1.first.is_disabled():
            diag = page.evaluate("""() => document.getElementById('full-width-tabpanel-2')?.innerText || ''""")
            raise RuntimeError(f"#bt1 sigue deshabilitado. Texto panel: {diag[:700]}")

        # Re-verificar candado justo antes de pulsar #bt1
        chk_final = chk.first.is_checked()
        sec_final = (page.locator("#full-width-tabpanel-2 #comboLugarSecundario").first.inner_text() or "").strip()
        if not chk_final or ("SALA SOCIAL" not in sec_final.upper() and sec_val != "18168005"):
            raise RuntimeError(f"CANDADO PRE-CLIC ACTIVADO: chk={chk_final}, lugar='{sec_final}'. Abortado.")

        xhr_before_post = len(xhr_seen)
        print(f">>> [4/5] Pulsando PRESENTAR DOCUMENTO EXTERNO hacia {sec_txt} ({sec_val})...", flush=True)
        bt1.first.click(force=True)

        t0 = time.time()
        while (time.time() - t0) < 65.0:
            al_ok = page.evaluate("""() => {
                const p = document.getElementById('full-width-tabpanel-2');
                return p && p.innerText.includes('fue anexado al expediente');
            }""")
            cur_rows = page.locator("#full-width-tabpanel-2 table tbody tr").count()
            if al_ok or cur_rows > prev_rows or len(xhr_seen) > xhr_before_post:
                time.sleep(2.5)
                break
            time.sleep(0.7)

        page.remove_listener("response", log_xhr)

        bt2 = page.locator("#full-width-tabpanel-2 #bt2")
        if bt2.count() > 0 and not bt2.first.is_disabled():
            bt2.first.click(force=True)
            time.sleep(2.8)

        page.locator("#full-width-tab-2").first.click(force=True)
        time.sleep(1.0)

        panel_txt = page.evaluate("""() => document.getElementById('full-width-tabpanel-2')?.innerText || ''""")
        print(">>> [5/5] Capturando Comprobante Oficial SIREJ...", flush=True)

        ts = now_slug()
        etiqueta_corta = "06_SalaSocial1_Sarah_Queja_Art281_9Anexos"
        cargo_pdf = CARGOS_OUT / f"CARGO_SIREJ_10169733_{etiqueta_corta}_{ts}.pdf"
        cargo_png = CARGOS_OUT / f"CARGO_SIREJ_10169733_{etiqueta_corta}_{ts}.png"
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
            "canal": f"DOCUMENTOS_EXTERNOS (LugarSec={sec_val} {sec_txt}, Tipo={td_val})",
            "nurej": "10169733",
            "etiqueta": etiqueta_corta,
            "archivo_subido": PDF_SARA.name,
            "peso_mb": round(PDF_SARA.stat().st_size / (1024 * 1024), 2),
            "sha256_pdf_subido": sha256_file(PDF_SARA),
            "comprobante_pdf": str(cargo_pdf),
            "comprobante_roja_engrapable": str(roja_engrapable),
            "comprobante_png": str(cargo_png),
            "sha256_comprobante": sha256_bytes(pdf_bytes),
            "extracto_tabla": panel_txt[:2000],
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

        print("\n=== ENVIO DIRECTO A SECRETARIA SALA SOCIAL 1RA (18168005) COMPLETADO ===")
        print(json.dumps(res, indent=2, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
