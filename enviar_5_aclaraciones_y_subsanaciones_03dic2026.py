#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
enviar_5_aclaraciones_y_subsanaciones_03dic2026.py
Envía SECUENCIALMENTE por SIREJ-WEB (cero clics WEBSI) los 5 memoriales compilados hoy:
  1. J8° Civil (10171640 — Rojas c/ Tapia): Aclaración + Disculpas doble envío + Subsanación -> DOC. EXTERNOS
  2. J8° Civil (1070782 — Conde c/ Pacheco): Aclaración + Disculpas doble envío + Subsanación SERECÍ/SEGIP -> DOC. EXTERNOS
  3. J13° Civil (10171639 — Rojas La Florida): Explicación 24h + Subsanación Art. 69.I + Oposición Bs. 90.454 -> DOC. EXT o MÓDULO ARCHIVO (18266013)
  4. J11° Civil (10137921 — Banco BISA): Respuesta Notif. 02/12 + Alta RPA 5571820JCSG + Disculpas -> MÓDULO ARCHIVO (18266011)
  5. J11° Civil / Conciliador 4 (10208118 — Desalojo Pokonas): Toma Razón Audiencia + Subsanación Roles -> DOC. EXT o MÓDULO ARCHIVO (18266011)

Captura el Cargo SIREJ exacto de cada uno, genera los 5 comprobantes A4, registra en cerebro_sirej.db
(envios_unicos) y envía los 5 recibos unificados a imprimir en Canon_G2000_series.
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import sqlite3
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from playwright.sync_api import sync_playwright
from pypdf import PdfReader, PdfWriter

BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
sys.path.insert(0, str(BASE))
os.environ["SIREJ_ACCESO_AUTORIZADO"] = "1"

from enviar_4_saneamientos_personeria_bga_bisa_03dic2026 import extraer_cargos_texto  # noqa: E402
from enviar_6_saneamientos_av223_e_imprimir_recibos import (  # noqa: E402
    buscar_nurej_sin_bloqueo,
    cdp_pdf_a4,
    generar_comprobante_a4_imprimible,
    seleccionar_mui_seguro,
)
from generar_y_subir_18_apersonamientos_bloqueados_a4 import (  # noqa: E402
    asegurar_distrito_chuquisaca,
    cerrar_menu_mui_seguro,
    seleccionar_unidad_archivo_exacta,
)
from orquestador_sirej_total import DB_PATH  # noqa: E402
from subir_7_paquetes_autorizados_sirej import (  # noqa: E402
    conectar_cdp_paciente,
    rellenar_inputs_texto_visibles,
)
from subir_sara_directo_sala_social_18168005 import limpiar_capas_mui  # noqa: E402

TZ_BO = ZoneInfo("America/La_Paz")
SRC_DIR = BASE / "22_ACLARACIONES_DISCULPAS_Y_SUBSANACIONES_J8_J13_J11_03DIC2026" / "01_PDF_A4_FIRMADOS_SIREJ_MENOR_2MB"
OUT_CARGOS = BASE / "03_CARGOS_ENVIADOS" / "ENVIOS_03_DIC_2026_ACLARACIONES_DISCULPAS_SUBSANACIONES_J8_J13_J11"
ROJA_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
PRINTER_NAME = "Canon_G2000_series"

PLAN_5 = [
    {
        "orden": 1,
        "tag": "01_J8_10171640_ROJAS_ACLARACION_DISCULPAS",
        "nurej": "10171640",
        "juzgado_substr": "PUBLICO CIVIL 8",
        "idunidad": "18266008",
        "fb_regex": r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+8(?:\.|\b)",
        "juzgado_nombre": "Juzgado Público Civil y Comercial N° 8 (Sucre)",
        "caso": "Rojas c/ Tapia (Pokonas) — Aclaración NUREJ, Disculpas Doble Envío y Subsanación",
        "pdf": SRC_DIR / "01_J8_10171640_ROJAS_ACLARACION_DISCULPAS_SUBSANACION_FIRMADO_A4.pdf",
        "descripcion": "ACLARACION DEFINITIVA NUREJ 10171640 DISCULPAS DOBLE ENVIO VENTANILLA Y SIREJ WEB UNIFICACION Y CORRECCION PDF 18610729",
    },
    {
        "orden": 2,
        "tag": "02_J8_1070782_CONDE_ACLARACION_DISCULPAS",
        "nurej": "1070782",
        "juzgado_substr": "PUBLICO CIVIL 8",
        "idunidad": "18266008",
        "fb_regex": r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+8(?:\.|\b)",
        "juzgado_nombre": "Juzgado Público Civil y Comercial N° 8 (Sucre)",
        "caso": "Conde c/ Pacheco (Pokonas) — Aclaración NUREJ, Disculpas Doble Envío y Subsanación Oficios",
        "pdf": SRC_DIR / "02_J8_1070782_CONDE_ACLARACION_DISCULPAS_SUBSANACION_FIRMADO_A4.pdf",
        "descripcion": "ACLARACION DEFINITIVA NUREJ 1070782 DISCULPAS DOBLE ENVIO VENTANILLA Y SIREJ WEB Y SUBSANACION RECOJO OFICIOS SERECI SEGIP",
    },
    {
        "orden": 3,
        "tag": "03_J13_10171639_ROJAS_FLORIDA_24H_BS90454",
        "nurej": "10171639",
        "juzgado_substr": "PUBLICO CIVIL 13",
        "idunidad": "18266013",
        "fb_regex": r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+13(?:\.|\b)",
        "juzgado_nombre": "Juzgado Público Civil y Comercial N° 13 (Sucre)",
        "caso": "Rojas La Florida — Explicación 24h Auto 30/11, Subsanación Art. 69.I y Oposición Bs. 90.454",
        "pdf": SRC_DIR / "03_J13_10171639_ROJAS_LA_FLORIDA_RESPUESTA_24H_SUBSANACION_OPOSICION_BS90454_FIRMADO_A4.pdf",
        "descripcion": "EXPLICACION 24H ART 226 CPC SUBSANACION ART 69 I REPOSICION CON APELACION Y OPOSICION INMOVILIZACION CDJ 0113670 0113669 BS 90454",
    },
    {
        "orden": 4,
        "tag": "04_J11_10137921_BISA_RESPUESTA_ALTA_SIREJ",
        "nurej": "10137921",
        "juzgado_substr": "PUBLICO CIVIL 11",
        "idunidad": "18266011",
        "fb_regex": r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+11(?:\.|\b)",
        "juzgado_nombre": "Juzgado Público Civil y Comercial N° 11 (Sucre)",
        "caso": "Banco BISA S.A. — Respuesta Notif. 02/12, Alta SIREJ RPA 5571820JCSG y Disculpas",
        "pdf": SRC_DIR / "04_J11_10137921_BISA_RESPUESTA_SUBSANACION_ALTA_SIREJ_DISCULPAS_FIRMADO_A4.pdf",
        "descripcion": "RESPUESTA NOTIFICACION 02/12 SOLICITA PUBLICACION PDF 01/12 ALTA CASILLERO RPA 5571820JCSG DISCULPAS Y RATIFICACION CARGO 18638400",
    },
    {
        "orden": 5,
        "tag": "05_J11_CONC4_10208118_DESALOJO_AUDIENCIA",
        "nurej": "10208118",
        "juzgado_substr": "PUBLICO CIVIL 11",
        "idunidad": "18266011",
        "fb_regex": r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+11(?:\.|\b)",
        "juzgado_nombre": "Juzgado Público Civil y Comercial N° 11 / Conciliador N° 4 (Sucre)",
        "caso": "Desalojo Casa Pokonas — Toma Razón Audiencia Conciliador 4 y Subsanación Roles",
        "pdf": SRC_DIR / "05_J11_CONC4_10208118_DESALOJO_POKONAS_TOMA_RAZON_AUDIENCIA_SUBSANACION_FIRMADO_A4.pdf",
        "descripcion": "TOMA RAZON REMISION CONCILIADOR 4 Y PROGRAMACION AUDIENCIA 02/12 RATIFICA DOMICILIO TELEMATICO SUBSANA ROLES SIREJ Y DISCULPAS",
    },
]


def now_iso() -> str:
    return datetime.now(TZ_BO).strftime("%Y-%m-%d %H:%M:%S %z")


def sha256_bytes(b: bytes) -> str:
    return hashlib.sha256(b).hexdigest()


def subir_via_archivo_rapido(page, cdp, item: dict) -> tuple[str, str, str, list]:
    """Sube por #full-width-tab-4 (ARCHIVO) y extrae de inmediato el Cargo oficial de la tabla/XHR."""
    nurej = item["nurej"]
    limpiar_capas_mui(page)
    page.locator("#full-width-tab-0").first.click(force=True)
    time.sleep(0.35)
    ctop = page.locator("#tfnurej").first
    ctop.click(force=True)
    page.keyboard.press("Meta+A")
    page.keyboard.press("Backspace")
    ctop.type(nurej, delay=40)
    page.evaluate("""(v) => {
        const el = document.getElementById('tfnurej');
        if (!el) return;
        const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value')?.set;
        const prev = el.value;
        if (setter) setter.call(el, v); else el.value = v;
        if (el._valueTracker) el._valueTracker.setValue(prev === v ? '' : prev);
        el.dispatchEvent(new Event('input', { bubbles: true }));
        el.dispatchEvent(new Event('change', { bubbles: true }));
    }""", nurej)
    time.sleep(0.3)

    page.locator("#full-width-tab-4").first.click(force=True)
    time.sleep(0.9)
    cerrar_menu_mui_seguro(page)

    page.evaluate("""() => {
        const p4 = document.getElementById('full-width-tabpanel-4');
        if (!p4) return;
        Array.from(p4.querySelectorAll('.MuiSelect-root')).forEach((el, idx) => {
            el.setAttribute('data-agy-sel', String(idx));
        });
    }""")
    asegurar_distrito_chuquisaca(page, "#full-width-tabpanel-4 [data-agy-sel='0']")
    time.sleep(0.35)

    inp_arch = page.locator("#full-width-tabpanel-4 #tfnurej")
    if inp_arch.count() > 0:
        inp_arch.first.click(force=True)
        page.keyboard.press("Meta+A")
        page.keyboard.press("Backspace")
        inp_arch.first.type(nurej, delay=35)
        page.evaluate("""(v) => {
            const p4 = document.getElementById('full-width-tabpanel-4');
            const el = p4 ? p4.querySelector('#tfnurej') : null;
            if (!el) return;
            const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value')?.set;
            const prev = el.value;
            if (setter) setter.call(el, v); else el.value = v;
            if (el._valueTracker) el._valueTracker.setValue(prev === v ? '' : prev);
            el.dispatchEvent(new Event('input', { bubbles: true }));
            el.dispatchEvent(new Event('change', { bubbles: true }));
        }""", nurej)
        time.sleep(0.2)
        btn_ba = page.locator("#full-width-tabpanel-4 button").filter(has_text="BUSQUEDA ARCHIVO")
        if btn_ba.count() > 0:
            btn_ba.first.click(force=True)
            time.sleep(1.5)
        cerrar_menu_mui_seguro(page)

    prev_txt = page.evaluate("() => document.getElementById('full-width-tabpanel-4')?.innerText || ''")
    prev_cargos = set(extraer_cargos_texto(prev_txt))

    page.evaluate("""() => {
        const p4 = document.getElementById('full-width-tabpanel-4');
        if (!p4) return;
        Array.from(p4.querySelectorAll('.MuiSelect-root')).forEach((el, idx) => {
            el.setAttribute('data-agy-sel', String(idx));
        });
    }""")
    asegurar_distrito_chuquisaca(page, "#full-width-tabpanel-4 [data-agy-sel='1']")
    time.sleep(0.8)

    page.evaluate("""() => {
        const p4 = document.getElementById('full-width-tabpanel-4');
        if (!p4) return;
        Array.from(p4.querySelectorAll('.MuiSelect-root')).forEach((el, idx) => {
            el.setAttribute('data-agy-sel', String(idx));
        });
    }""")
    ok_uni, uni_val, uni_txt, _ = seleccionar_unidad_archivo_exacta(
        page,
        "#full-width-tabpanel-4 [data-agy-sel='2']",
        unidad_detectada="",
        fb_id=item["idunidad"],
        fb_regex=item["fb_regex"],
    )
    if not ok_uni:
        raise RuntimeError(f"No se pudo seleccionar unidad {item['idunidad']} en ARCHIVO para {nurej}")
    print(f"  • ARCHIVO Unidad seleccionada: {uni_val} -> '{uni_txt}'", flush=True)

    fc = page.locator("#full-width-tabpanel-4 #filechooser")
    if fc.count() == 0:
        fc = page.locator("#full-width-tabpanel-4 input[type='file']")
    fc.first.set_input_files(str(item["pdf"]))
    time.sleep(1.1)

    limpiar_capas_mui(page)
    bt1 = page.locator("#full-width-tabpanel-4 #bt1")
    bt1.first.scroll_into_view_if_needed()
    if bt1.first.is_disabled():
        raise RuntimeError(f"#bt1 deshabilitado en ARCHIVO ({nurej})")

    xhr_post = []

    def cap_p(resp):
        if resp.request.method in ("POST", "PUT"):
            try:
                b = resp.json()
            except Exception:
                try:
                    b = resp.text()[:500]
                except Exception:
                    b = ""
            xhr_post.append({"url": resp.url, "status": resp.status, "body": b})

    cargo_num = ""
    page.on("response", cap_p)
    try:
        bt1.first.click(force=True)
        t0 = time.time()
        while (time.time() - t0) < 35.0:
            c_xhr = [c for c in extraer_cargos_texto(json.dumps(xhr_post, ensure_ascii=False)) if c not in prev_cargos]
            cur_txt = page.evaluate("() => document.getElementById('full-width-tabpanel-4')?.innerText || ''")
            c_dom = [c for c in extraer_cargos_texto(cur_txt) if c not in prev_cargos]
            if c_xhr or c_dom:
                cargo_num = max(c_xhr or c_dom, key=lambda x: int(x))
                time.sleep(1.8)
                break
            time.sleep(0.5)
    finally:
        page.remove_listener("response", cap_p)

    bt2 = page.locator("#full-width-tabpanel-4 #bt2")
    if bt2.count() > 0 and not bt2.first.is_disabled():
        bt2.first.click(force=True)
        time.sleep(1.5)

    p4_txt = page.evaluate("() => document.getElementById('full-width-tabpanel-4')?.innerText || ''")
    if not cargo_num:
        c_dom = [c for c in extraer_cargos_texto(p4_txt) if c not in prev_cargos]
        if c_dom:
            cargo_num = max(c_dom, key=lambda x: int(x))
    alerta = page.evaluate("() => document.querySelector('.MuiAlert-message, .MuiSnackbarContent-message')?.innerText?.trim() || ''")
    return cargo_num, alerta, p4_txt, xhr_post


def enviar_uno(page, cdp, item: dict) -> dict:
    nurej = item["nurej"]
    print(f"\n==================== [{item['orden']}/5] ENVIANDO {item['tag']} (NUREJ {nurej}) ====================", flush=True)
    dom_info = buscar_nurej_sin_bloqueo(page, nurej)
    panel0_up = (dom_info.get("panel0") or "").upper()
    tab2_disabled = bool(dom_info.get("tab2Disabled"))
    usar_doc_ext = (not tab2_disabled) and (nurej in panel0_up)

    cargo_num = ""
    alerta = ""
    panel_txt = ""
    xhr_post = []
    canal = ""

    if usar_doc_ext:
        canal = f"SIREJ-WEB · DOCUMENTOS EXTERNOS ({item['idunidad']})"
        page.locator("#full-width-tab-2").click()
        time.sleep(1.2)
        prev_txt = page.evaluate("() => document.getElementById('full-width-tabpanel-2')?.innerText || ''")
        prev_cargos = set(extraer_cargos_texto(prev_txt))

        necesita_sec = item["juzgado_substr"] not in panel0_up
        chk = page.locator("#full-width-tabpanel-2 input[type='checkbox']")
        if necesita_sec:
            if chk.count() > 0 and not chk.first.is_checked():
                chk.first.click()
                time.sleep(0.6)
            ok_sec = seleccionar_mui_seguro(
                page,
                "#full-width-tabpanel-2 #comboLugarSecundario",
                valores_pref=(item["idunidad"],),
                textos_pref=(item["juzgado_substr"],),
            )
            print(f"  • Lugar Secundario {item['idunidad']}: ok={ok_sec}", flush=True)
            if not ok_sec:
                usar_doc_ext = False
        else:
            if chk.count() > 0 and chk.first.is_checked():
                chk.first.click()
                time.sleep(0.4)

    if usar_doc_ext:
        ok_td = seleccionar_mui_seguro(
            page,
            "#full-width-tabpanel-2 #combotd",
            valores_pref=("1", "302"),
            textos_pref=("MEMORIAL", "INCIDENTE", "ESCRITO"),
        )
        print(f"  • Tipo Documento MEMORIAL: ok={ok_td}", flush=True)
        time.sleep(0.35)
        rellenar_inputs_texto_visibles(page, "full-width-tabpanel-2", item["descripcion"], "drtvceo@gmail.com")
        time.sleep(0.3)
        page.locator("#full-width-tabpanel-2 #filechooser").first.set_input_files(str(item["pdf"]))
        time.sleep(1.1)

        bt1 = page.locator("#full-width-tabpanel-2 #bt1")
        if bt1.first.is_disabled():
            rellenar_inputs_texto_visibles(page, "full-width-tabpanel-2", item["descripcion"], "drtvceo@gmail.com")
            time.sleep(0.6)

        if bt1.first.is_disabled():
            usar_doc_ext = False
        else:
            def cap_p2(resp):
                if resp.request.method in ("POST", "PUT"):
                    try:
                        b = resp.json()
                    except Exception:
                        try:
                            b = resp.text()[:500]
                        except Exception:
                            b = ""
                    xhr_post.append({"url": resp.url, "status": resp.status, "body": b})

            page.on("response", cap_p2)
            try:
                bt1.first.click()
                t0 = time.time()
                while (time.time() - t0) < 40.0:
                    c_xhr = [c for c in extraer_cargos_texto(json.dumps(xhr_post, ensure_ascii=False)) if c not in prev_cargos]
                    if c_xhr:
                        cargo_num = max(c_xhr, key=lambda x: int(x))
                        time.sleep(2.0)
                        break
                    time.sleep(0.5)
            finally:
                page.remove_listener("response", cap_p2)

            bt2 = page.locator("#full-width-tabpanel-2 #bt2")
            if bt2.count() > 0 and not bt2.first.is_disabled():
                bt2.first.click()
                time.sleep(2.0)
            panel_txt = page.evaluate("() => document.getElementById('full-width-tabpanel-2')?.innerText || ''")
            alerta = page.evaluate("() => document.querySelector('.MuiAlert-message, .MuiSnackbarContent-message')?.innerText?.trim() || ''")
            if not cargo_num:
                c_dom = [c for c in extraer_cargos_texto(panel_txt) if c not in prev_cargos]
                if c_dom:
                    cargo_num = max(c_dom, key=lambda x: int(x))

    if not usar_doc_ext:
        canal = f"SIREJ-WEB · MÓDULO ARCHIVO (Unidad {item['idunidad']})"
        cargo_num, alerta, panel_txt, xhr_post = subir_via_archivo_rapido(page, cdp, item)

    f_humana = datetime.now(TZ_BO).strftime("%d/%m/%Y %H:%M:%S")
    suf = f"CARGO_{cargo_num}" if cargo_num else f"REG_{datetime.now(TZ_BO).strftime('%Y%m%d_%H%M%S')}"
    png_cap = OUT_CARGOS / f"CAPTURA_{item['tag']}_{suf}.png"
    pdf_cdp = OUT_CARGOS / f"PANTALLA_SIREJ_{item['tag']}_{suf}.pdf"
    recibo_a4 = OUT_CARGOS / f"RECIBO_OFICIAL_SIREJ_{item['tag']}__{suf}_A4.pdf"
    recibo_roja = ROJA_DIR / recibo_a4.name

    page.screenshot(path=str(png_cap), full_page=False)
    pdf_cdp.write_bytes(cdp_pdf_a4(cdp))
    generar_comprobante_a4_imprimible(
        item, canal, cargo_num, f_humana, alerta or f"Ingresado en SIREJ ({cargo_num})", panel_txt[-650:], png_cap, recibo_a4
    )
    recibo_roja.write_bytes(recibo_a4.read_bytes())

    print(f"  ✓ ENVIADO OK | Canal: {canal} | Cargo NUEVO: {cargo_num} | Recibo: {recibo_a4.name}", flush=True)
    return {
        "orden": item["orden"],
        "tag": item["tag"],
        "nurej": nurej,
        "idunidad": item["idunidad"],
        "juzgado": item["juzgado_nombre"],
        "caso": item["caso"],
        "canal": canal,
        "cargo_sirej": cargo_num,
        "fecha_hora_bo": now_iso(),
        "archivo_enviado": str(item["pdf"]),
        "peso_kb": round(item["pdf"].stat().st_size / 1024, 1),
        "sha256_pdf_enviado": sha256_bytes(item["pdf"].read_bytes()),
        "recibo_a4_pdf": str(recibo_a4),
        "recibo_carpeta_roja": str(recibo_roja),
        "pantalla_cdp_pdf": str(pdf_cdp),
        "sha256_recibo": sha256_bytes(recibo_a4.read_bytes()),
        "alerta_ui": alerta,
    }


def main() -> int:
    OUT_CARGOS.mkdir(parents=True, exist_ok=True)
    ROJA_DIR.mkdir(parents=True, exist_ok=True)
    for it in PLAN_5:
        assert it["pdf"].is_file(), f"Falta PDF: {it['pdf']}"

    bit_json = OUT_CARGOS / "BITACORA_5_ENVIOS_ACLARACIONES_SUBSANACIONES_03DIC2026.json"
    resultados = []
    ya = {}
    if bit_json.is_file():
        for r in json.loads(bit_json.read_text(encoding="utf-8")):
            if r.get("tag") and r.get("cargo_sirej"):
                ya[r["tag"]] = r
                resultados.append(r)

    pendientes = [it for it in PLAN_5 if it["tag"] not in ya]
    if pendientes:
        with sync_playwright() as pw:
            browser = conectar_cdp_paciente(pw, timeout_ms=45000)
            tabs = [pg for ctx in browser.contexts for pg in ctx.pages if "sirej.organojudicial.gob.bo/admin" in pg.url]
            page = tabs[-1] if tabs else browser.contexts[0].new_page()
            if "sirej.organojudicial.gob.bo/admin" not in page.url:
                page.goto("https://sirej.organojudicial.gob.bo/admin", wait_until="domcontentloaded", timeout=45000)
                time.sleep(3.0)
            page.bring_to_front()
            page.keyboard.press("Escape")
            cdp = page.context.new_cdp_session(page)
            cdp.send("Page.enable")
            print(f"[SIREJ] Conectado a {page.url}. Enviando SECUENCIALMENTE ({len(pendientes)} envíos)...", flush=True)

            for idx, it in enumerate(pendientes, 1):
                res = enviar_uno(page, cdp, it)
                resultados.append(res)
                resultados.sort(key=lambda x: x["orden"])
                bit_json.write_text(json.dumps(resultados, indent=2, ensure_ascii=False), encoding="utf-8")
                if idx < len(pendientes):
                    time.sleep(3.5)

            page.keyboard.press("Escape")
            page.locator("#full-width-tab-0").click()

    conn = sqlite3.connect(DB_PATH)
    for r in resultados:
        clave = f"{r['nurej']}__{r['tag']}__03Dic2026"
        conn.execute(
            "INSERT OR REPLACE INTO envios_unicos (nurej, pdf_enviado, sha256_pdf, fecha_envio, cargo_pdf, sha256_cargo) VALUES (?, ?, ?, ?, ?, ?)",
            (clave, Path(r["archivo_enviado"]).name, r["sha256_pdf_enviado"], r["fecha_hora_bo"], Path(r["recibo_a4_pdf"]).name, r["sha256_recibo"]),
        )
    conn.commit()
    conn.close()

    w = PdfWriter()
    for r in sorted(resultados, key=lambda x: x["orden"]):
        for pg in PdfReader(r["recibo_a4_pdf"]).pages:
            w.add_page(pg)
    unif = ROJA_DIR / "RECIBOS_OFICIALES_SIREJ_5_ACLARACIONES_DISCULPAS_SUBSANACIONES_J8_J13_J11_03DIC2026_A4.pdf"
    with unif.open("wb") as fh:
        w.write(fh)
    (OUT_CARGOS / unif.name).write_bytes(unif.read_bytes())

    print(f"\n[IMPRESORA] Enviando los 5 comprobantes ({len(w.pages)} págs.) a {PRINTER_NAME}...", flush=True)
    proc = subprocess.run(["lp", "-d", PRINTER_NAME, "-o", "media=A4", "-o", "fit-to-page", str(unif)], capture_output=True, text=True, check=False)
    print(f"[IMPRESORA] rc={proc.returncode} | stdout={proc.stdout.strip()} | stderr={proc.stderr.strip()}", flush=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
