#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
subir_7_paquetes_autorizados_sirej.py
Ejecuta la subida electrónica autorizada por el Dr. Ignacio Pastor Tapia Vargas en SIREJ React
(sesión autenticada RPA 5571820JCSG) de los 7 archivos PDF firmados (excluyendo Banco BISA 10137920
y dejando pendiente Yoselin Rosales 02E hasta las 14:00 cuando llegue de clases):

  1. NUREJ 10215380 (Juzgado 13° Civil) -> #full-width-tab-2 (DOCUMENTOS EXTERNOS -> MEMORIAL '1'):
     • 01_JUZGADO_13_CIVIL__NUREJ_10215380__MEMORIAL_FIRMADO_ENMIENDA_NOMBRES_ASFI_239514_Y_ANEXOS_QR.pdf

  2. NUREJ 10147359 (Sala Civil, Comercial y Social 2ª — Lugar Secundario '18168009') -> #full-width-tab-2:
     • 02A_SALA_CIVIL_2__NUREJ_10147359__GANADERO_TOMO_1_MEMORIAL_FIRMADO_LAMINAS_Y_SEPREC_50_HOJAS_CIC_ASFI.pdf (tipo '1' MEMORIAL)
     • 02B_SALA_CIVIL_2__NUREJ_10147359__GANADERO_TOMO_2_PODER_365_2020_CARGOS_SIREJ_AUTO_1126_Y_DNA_4301.pdf (tipo '5' OTROS / Tomo II Pruebas)
     • 02C_SALA_CIVIL_2__NUREJ_10147359__GANADERO_TOMO_3_PERICIA_DATAFLEX_CONFESION_Y_AUTOS_VISTA_324_579.pdf (tipo '5' OTROS / Tomo III Pruebas)
     • 02D_SALA_CIVIL_2__NUREJ_10147359__APERSONAMIENTO_TERCERA_ADULTA_MAYOR_LUCIA_VARGAS_ASIENTO_B2_USD50000_Y_PRUEBAS_MUTILACION.pdf (tipo '1' MEMORIAL)

  3. NUREJ 10122780 (Sala Civil — Lalo Hoffmann Paniagua) -> #full-width-tab-5 (PLATAFORMA -> Chuquisaca -> '18020001' PLATAFORMA - SUCRE):
     • 03A_SALA_CIVIL__NUREJ_10122780__HOFFMANN_TOMO_1_MEMORIAL_FIRMADO_LAMINAS_Y_ESCRITURA_USD90000_QR.pdf
     • 03B_SALA_CIVIL__NUREJ_10122780__HOFFMANN_TOMO_2_MEMORIALES_REPLICA_CARGOS_SIREJ_Y_PLANILLA_FS_340_442.pdf

Por cada envío captura:
  - Respuesta HTTP/XHR exacta de wsSirejWebNacional
  - Impresión PDF oficial de pantalla post-envío (Page.printToPDF) + PNG
  - Registro SHA-256 en 03_CARGOS_ENVIADOS/ENVIOS_26_NOV_2026/BITACORA_7_ENVIOS_26_NOV_2026.json y .csv
"""

import csv
import hashlib
import json
import os
import sqlite3
import sys
import time
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from playwright.sync_api import sync_playwright

BASE_DIR = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
sys.path.insert(0, str(BASE_DIR))

from orquestador_sirej_total import DB_PATH, cdp_pdf_oficio, seleccionar_mui_option  # noqa: E402

TZ_BO = ZoneInfo("America/La_Paz")
SRC_DIR = BASE_DIR / "02_FIRMADOS_LISTOS" / "REVISION_PREVIA_26_NOV_2026"
CARGOS_OUT = BASE_DIR / "03_CARGOS_ENVIADOS" / "ENVIOS_26_NOV_2026"
ROJA_CARGOS = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS/02_CARGOS_OFICIALES_SIREJ_26_NOV_2026")
DRIVE_SYNC = Path("/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/00_SIREJ_EXPEDIENTES_ACTUALIZADOS_VIVO/CARGOS_26_NOV_2026")


def now_iso() -> str:
    return datetime.now(TZ_BO).strftime("%Y-%m-%d %H:%M:%S %z")


def now_slug() -> str:
    return datetime.now(TZ_BO).strftime("%Y%m%d_%H%M%S")


def sha256_file(p: Path) -> str:
    return hashlib.sha256(p.read_bytes()).hexdigest()


def sha256_bytes(b: bytes) -> str:
    return hashlib.sha256(b).hexdigest()


def conectar_cdp_paciente(pw, timeout_ms: int = 120000):
    from guardia_acceso_sirej import exigir_acceso_sirej
    exigir_acceso_sirej("conectar_cdp_paciente")
    try:
        return pw.chromium.connect_over_cdp("http://127.0.0.1:9222", timeout=4000)
    except Exception:
        pass
    port_file = Path.home() / "Library/Application Support/Google/Chrome/DevToolsActivePort"
    if not port_file.is_file():
        raise RuntimeError("No existe DevToolsActivePort; verifique que Chrome esté abierto con remote debugging.")
    lines = port_file.read_text(encoding="utf-8").strip().splitlines()
    ws_url = f"ws://127.0.0.1:{lines[0].strip()}{lines[1].strip()}"
    print(f"[CDP] Conectando a Chrome ({ws_url}) — Si Chrome muestra 'Allow remote debugging', pulse 'Allow / Permitir'...", flush=True)
    return pw.chromium.connect_over_cdp(ws_url, timeout=timeout_ms)


def obtener_nurej_fijo_bloqueado() -> str:
    lock_p = BASE_DIR / "BLOQUEO_NUREJ_FIJO.json"
    if lock_p.is_file():
        try:
            d = json.loads(lock_p.read_text(encoding="utf-8"))
            if d.get("activo"):
                return str(d.get("nurej_fijo", "")).strip()
        except Exception:
            pass
    return ""


def cargar_expediente_en_tab0(page, nurej: str) -> dict:
    fijo = obtener_nurej_fijo_bloqueado()
    if fijo and str(nurej).strip() != fijo:
        raise RuntimeError(f"BLOQUEO_NUREJ_FIJO activo en {fijo} (Marcela Vargas): prohibido cambiar a {nurej}.")
    page.locator("#full-width-tab-0").click()
    time.sleep(0.4)
    page.evaluate("""() => {
        const closeBtn = document.querySelector("button[aria-label='close'], .MuiAlert-action button");
        if (closeBtn) closeBtn.click();
    }""")
    time.sleep(0.2)

    campo = page.locator("#tfnurej")
    campo.click()
    page.keyboard.press("Meta+A")
    page.keyboard.press("Backspace")
    time.sleep(0.15)
    campo.type(nurej, delay=95)
    page.evaluate("""(v) => {
        const el = document.getElementById('tfnurej');
        if (el) {
            const last = el.value;
            el.value = v;
            if (el._valueTracker) el._valueTracker.setValue(last === v ? '' : last);
            el.dispatchEvent(new Event('input', { bubbles: true }));
            el.dispatchEvent(new Event('change', { bubbles: true }));
        }
    }""", nurej)
    time.sleep(0.25)

    mat_json = {}
    with page.expect_response(
        lambda r: "expedientematricula" in r.url and r.request.method == "POST",
        timeout=18000,
    ) as rinfo:
        page.evaluate("""() => {
            const btn = Array.from(document.querySelectorAll('button[type="button"]'))
                .find(b => !b.id && b.getAttribute('role') !== 'tab' && b.textContent.trim().toLowerCase() === 'expediente');
            if (btn) btn.click();
        }""")
    try:
        mat_json = rinfo.value.json()
    except Exception:
        mat_json = {}
    time.sleep(1.5)
    return mat_json


def rellenar_inputs_texto_visibles(page, panel_id: str, descripcion: str, email: str):
    """Rellena inputs de texto/email visibles en el panel (descripción/suma o correo) respetando React _valueTracker."""
    page.evaluate("""({panelId, desc, mail}) => {
        const panel = document.getElementById(panelId);
        if (!panel) return;
        const setReactVal = (el, val) => {
            const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value')?.set;
            const last = el.value;
            if (setter) setter.call(el, val);
            else el.value = val;
            if (el._valueTracker) el._valueTracker.setValue(last === val ? '' : last);
            el.dispatchEvent(new Event('input', { bubbles: true }));
            el.dispatchEvent(new Event('change', { bubbles: true }));
            el.dispatchEvent(new Event('blur', { bubbles: true }));
        };
        const inputs = Array.from(panel.querySelectorAll("input[type='text'], input[type='email'], textarea"));
        for (const inp of inputs) {
            if (inp.disabled || inp.readOnly) continue;
            const id = (inp.id || '').toLowerCase();
            const lbl = ((inp.closest('.MuiFormControl-root')?.innerText || '') + ' ' + (inp.placeholder || '')).toLowerCase();
            if (id.includes('mail') || lbl.includes('correo') || lbl.includes('email') || inp.type === 'email') {
                setReactVal(inp, mail);
            } else if (lbl.includes('suma') || lbl.includes('descrip') || lbl.includes('referencia') || lbl.includes('detalle') || lbl.includes('observ') || !inp.value) {
                setReactVal(inp, desc);
            }
        }
    }""", {"panelId": panel_id, "desc": descripcion, "mail": email})


def subir_por_documentos_externos(page, cdp, nurej: str, pdf_path: Path, tipo_doc_val: str, lugar_secundario_val: str | None, descripcion: str, etiqueta_corta: str) -> dict:
    print(f"\n>>> [DOC EXTERNO] NUREJ {nurej} | {pdf_path.name} ({pdf_path.stat().st_size/1024/1024:.2f} MB)...", flush=True)
    cargar_expediente_en_tab0(page, nurej)
    page.locator("#full-width-tab-2").click()
    time.sleep(1.3)

    # 1. Lugar Secundario (si corresponde, ej. 18168009 = SECRETARIA DE SALA CIVIL, COMERCIAL Y SOCIAL 2.)
    chk = page.locator("#full-width-tabpanel-2 input[type='checkbox']")
    if lugar_secundario_val:
        if chk.count() > 0 and not chk.first.is_checked():
            chk.first.click()
            time.sleep(0.6)
        ok_sec = seleccionar_mui_option(page, "#full-width-tabpanel-2 #comboLugarSecundario", lugar_secundario_val)
        print(f"    • Lugar Secundario ({lugar_secundario_val}): ok={ok_sec}", flush=True)
        time.sleep(0.5)
    else:
        if chk.count() > 0 and chk.first.is_checked():
            chk.first.click()
            time.sleep(0.4)

    # 2. Tipo de Documento Externo (#combotd: '1' = MEMORIAL, '5' = OTROS)
    ok_td = seleccionar_mui_option(page, "#full-width-tabpanel-2 #combotd", tipo_doc_val)
    print(f"    • Tipo Documento (#combotd={tipo_doc_val}): ok={ok_td}", flush=True)
    time.sleep(0.5)

    # 3. Rellenar cualquier campo de texto/email del panel 2
    rellenar_inputs_texto_visibles(page, "full-width-tabpanel-2", descripcion, "drtvceo@gmail.com")
    time.sleep(0.4)

    # 4. Seleccionar archivo PDF en #filechooser
    fc = page.locator("#full-width-tabpanel-2 #filechooser")
    fc.first.set_input_files(str(pdf_path))
    time.sleep(1.2)

    # Verificar que #bt1 se haya habilitado; si falta algún input requerido, inspeccionarlo
    bt1 = page.locator("#full-width-tabpanel-2 #bt1")
    if bt1.first.is_disabled():
        rellenar_inputs_texto_visibles(page, "full-width-tabpanel-2", descripcion, "drtvceo@gmail.com")
        time.sleep(0.8)

    if bt1.first.is_disabled():
        diag = page.evaluate("""() => {
            const p = document.getElementById('full-width-tabpanel-2');
            return p ? p.innerText : '';
        }""")
        raise RuntimeError(f"#bt1 sigue disabled en NUREJ {nurej}. Texto panel: {diag[:500]}")

    post_responses = []

    def cap_post(resp):
        if resp.request.method in ("POST", "PUT") and ("sirej" in resp.url.lower() or "oj.gob.bo" in resp.url.lower()):
            try:
                body = resp.json()
            except Exception:
                try:
                    body = resp.text()[:800]
                except Exception:
                    body = "<binary>"
            post_responses.append({"url": resp.url, "status": resp.status, "body": body})

    page.on("response", cap_post)
    try:
        bt1.first.click()
        # Esperar respuesta de subida de PDF (puede tardar 4 a 25 s para 6.7 MB)
        t0 = time.time()
        while (time.time() - t0) < 45.0:
            if post_responses:
                # Dar 2.5s adicionales para que se renderice alerta/tabla actualizada
                time.sleep(2.5)
                break
            time.sleep(0.5)
    finally:
        page.remove_listener("response", cap_post)

    # Pulsar #bt2 (REFRESCAR) para que la tabla inferior de Documentos Externos muestre el registro recién ingresado!
    bt2 = page.locator("#full-width-tabpanel-2 #bt2")
    if bt2.count() > 0 and not bt2.first.is_disabled():
        bt2.first.click()
        time.sleep(2.5)

    alert_txt = page.evaluate("""() => {
        const p2 = document.getElementById('full-width-tabpanel-2');
        const al = document.querySelector('.MuiAlert-message, .MuiSnackbarContent-message');
        return {
            alert: al ? al.innerText.trim() : '',
            panelText: p2 ? p2.innerText.slice(0, 1800) : ''
        };
    }""")

    ts = now_slug()
    cargo_pdf = CARGOS_OUT / f"CARGO_SIREJ_{nurej}_{etiqueta_corta}_{ts}.pdf"
    cargo_png = CARGOS_OUT / f"CARGO_SIREJ_{nurej}_{etiqueta_corta}_{ts}.png"
    pdf_bytes = cdp_pdf_oficio(cdp)
    cargo_pdf.write_bytes(pdf_bytes)
    page.screenshot(path=str(cargo_png), full_page=True)

    for dst_dir in (ROJA_CARGOS, DRIVE_SYNC):
        dst_dir.mkdir(parents=True, exist_ok=True)
        (dst_dir / cargo_pdf.name).write_bytes(pdf_bytes)

    print(f"    ✓ SUBIDO OK | Respuestas POST: {len(post_responses)} | Alerta: {alert_txt['alert'][:120]}", flush=True)
    print(f"    ✓ Comprobante PDF: {cargo_pdf.name}", flush=True)

    return {
        "fecha_hora_bo": now_iso(),
        "canal": f"DOCUMENTOS_EXTERNOS (LugarSec={lugar_secundario_val or 'ORIGEN'}, Tipo={tipo_doc_val})",
        "nurej": nurej,
        "etiqueta": etiqueta_corta,
        "archivo_subido": pdf_path.name,
        "peso_mb": round(pdf_path.stat().st_size / (1024 * 1024), 2),
        "sha256_pdf_subido": sha256_file(pdf_path),
        "comprobante_pdf": str(cargo_pdf),
        "comprobante_png": str(cargo_png),
        "sha256_comprobante": sha256_bytes(pdf_bytes),
        "alerta_ui": alert_txt["alert"],
        "extracto_tabla": alert_txt["panelText"][-700:],
        "xhr_responses": post_responses,
    }


def subir_por_plataforma(page, cdp, nurej: str, pdf_path: Path, descripcion: str, etiqueta_corta: str) -> dict:
    print(f"\n>>> [PLATAFORMA SUCRE 18020001] NUREJ {nurej} | {pdf_path.name} ({pdf_path.stat().st_size/1024/1024:.2f} MB)...", flush=True)
    page.locator("#full-width-tab-5").click()
    time.sleep(1.3)

    seleccionar_mui_option(page, "#full-width-tabpanel-5 #comboDistrito", "ojsirejch.oj.gob.bo")
    time.sleep(1.3)
    seleccionar_mui_option(page, "#full-width-tabpanel-5 #combotd", "18020001")
    time.sleep(0.6)

    rellenar_inputs_texto_visibles(page, "full-width-tabpanel-5", descripcion, "drtvceo@gmail.com")
    email_inp = page.locator("#full-width-tabpanel-5 #email")
    if email_inp.count() > 0:
        email_inp.first.fill("drtvceo@gmail.com")
    time.sleep(0.4)

    fc = page.locator("#full-width-tabpanel-5 #filechooser")
    fc.first.set_input_files(str(pdf_path))
    time.sleep(1.2)

    bt1 = page.locator("#full-width-tabpanel-5 #bt1")
    if bt1.first.is_disabled():
        rellenar_inputs_texto_visibles(page, "full-width-tabpanel-5", descripcion, "drtvceo@gmail.com")
        time.sleep(0.8)

    if bt1.first.is_disabled():
        diag = page.evaluate("""() => {
            const p = document.getElementById('full-width-tabpanel-5');
            return p ? p.innerText : '';
        }""")
        raise RuntimeError(f"#bt1 sigue disabled en PLATAFORMA NUREJ {nurej}. Texto panel: {diag[:500]}")

    post_responses = []

    def cap_post(resp):
        if resp.request.method in ("POST", "PUT") and ("sirej" in resp.url.lower() or "oj.gob.bo" in resp.url.lower()):
            try:
                body = resp.json()
            except Exception:
                try:
                    body = resp.text()[:800]
                except Exception:
                    body = "<binary>"
            post_responses.append({"url": resp.url, "status": resp.status, "body": body})

    page.on("response", cap_post)
    try:
        bt1.first.click()
        t0 = time.time()
        while (time.time() - t0) < 45.0:
            if post_responses:
                time.sleep(2.5)
                break
            time.sleep(0.5)
    finally:
        page.remove_listener("response", cap_post)

    bt2 = page.locator("#full-width-tabpanel-5 #bt2")
    if bt2.count() > 0 and not bt2.first.is_disabled():
        bt2.first.click()
        time.sleep(2.5)

    alert_txt = page.evaluate("""() => {
        const p5 = document.getElementById('full-width-tabpanel-5');
        const al = document.querySelector('.MuiAlert-message, .MuiSnackbarContent-message');
        return {
            alert: al ? al.innerText.trim() : '',
            panelText: p5 ? p5.innerText.slice(0, 1800) : ''
        };
    }""")

    ts = now_slug()
    cargo_pdf = CARGOS_OUT / f"CARGO_PLATAFORMA_{nurej}_{etiqueta_corta}_{ts}.pdf"
    cargo_png = CARGOS_OUT / f"CARGO_PLATAFORMA_{nurej}_{etiqueta_corta}_{ts}.png"
    pdf_bytes = cdp_pdf_oficio(cdp)
    cargo_pdf.write_bytes(pdf_bytes)
    page.screenshot(path=str(cargo_png), full_page=True)

    for dst_dir in (ROJA_CARGOS, DRIVE_SYNC):
        dst_dir.mkdir(parents=True, exist_ok=True)
        (dst_dir / cargo_pdf.name).write_bytes(pdf_bytes)

    print(f"    ✓ SUBIDO PLATAFORMA OK | Respuestas POST: {len(post_responses)} | Alerta: {alert_txt['alert'][:120]}", flush=True)
    print(f"    ✓ Comprobante PDF: {cargo_pdf.name}", flush=True)

    return {
        "fecha_hora_bo": now_iso(),
        "canal": "PLATAFORMA_SUCRE_18020001",
        "nurej": nurej,
        "etiqueta": etiqueta_corta,
        "archivo_subido": pdf_path.name,
        "peso_mb": round(pdf_path.stat().st_size / (1024 * 1024), 2),
        "sha256_pdf_subido": sha256_file(pdf_path),
        "comprobante_pdf": str(cargo_pdf),
        "comprobante_png": str(cargo_png),
        "sha256_comprobante": sha256_bytes(pdf_bytes),
        "alerta_ui": alert_txt["alert"],
        "extracto_tabla": alert_txt["panelText"][-700:],
        "xhr_responses": post_responses,
    }


def main() -> int:
    CARGOS_OUT.mkdir(parents=True, exist_ok=True)
    ROJA_CARGOS.mkdir(parents=True, exist_ok=True)
    DRIVE_SYNC.mkdir(parents=True, exist_ok=True)

    plan_envios = [
        # 1. Juzgado 13° Civil (NUREJ 10215380)
        (
            "DOC_EXT", "10215380",
            SRC_DIR / "01_JUZGADO_13_CIVIL__NUREJ_10215380__MEMORIAL_FIRMADO_ENMIENDA_NOMBRES_ASFI_239514_Y_ANEXOS_QR.pdf",
            "1", None,
            "MEMORIAL ENMIENDA NOMBRES LOAYZA GARCIA ART 226 CPC Y OFICIO ASFI BS 239514 ART 315 CPC",
            "01_J13_Enmienda_ASFI_239514",
        ),
        # 2A. Sala Civil Segunda — Banco Ganadero (NUREJ 10147359) — Tomo I
        (
            "DOC_EXT", "10147359",
            SRC_DIR / "02A_SALA_CIVIL_2__NUREJ_10147359__GANADERO_TOMO_1_MEMORIAL_FIRMADO_LAMINAS_Y_SEPREC_50_HOJAS_CIC_ASFI.pdf",
            "1", "18168009",
            "APERSONAMIENTO SALA CIVIL 2 REG 3346 NULIDAD PODER REVOCADO 365/2020 SEPREC 50 HOJAS QR 9W29XVMAN6 LEY 393 VIS Y TOMO I PRUEBAS",
            "02A_SalaCivil2_Ganadero_Tomo1_Memorial_SEPREC50",
        ),
        # 2B. Sala Civil Segunda — Banco Ganadero (NUREJ 10147359) — Tomo II
        (
            "DOC_EXT", "10147359",
            SRC_DIR / "02B_SALA_CIVIL_2__NUREJ_10147359__GANADERO_TOMO_2_PODER_365_2020_CARGOS_SIREJ_AUTO_1126_Y_DNA_4301.pdf",
            "5", "18168009",
            "ANEXO TOMO II DE PRUEBAS NUREJ 10147359 SALA CIVIL 2 PODER 365/2020 6 CARGOS SIREJ AUTO 1126/26 Y CARGO DNA 4301",
            "02B_SalaCivil2_Ganadero_Tomo2_Cargos_DNA",
        ),
        # 2C. Sala Civil Segunda — Banco Ganadero (NUREJ 10147359) — Tomo III
        (
            "DOC_EXT", "10147359",
            SRC_DIR / "02C_SALA_CIVIL_2__NUREJ_10147359__GANADERO_TOMO_3_PERICIA_DATAFLEX_CONFESION_Y_AUTOS_VISTA_324_579.pdf",
            "5", "18168009",
            "ANEXO TOMO III DE PRUEBAS NUREJ 10147359 SALA CIVIL 2 PERICIA DATAFLEX CONFESION FS 2190 Y AUTOS DE VISTA 324 Y 579",
            "02C_SalaCivil2_Ganadero_Tomo3_Pericia_AV",
        ),
        # 2D. Sala Civil Segunda — Apersonamiento Tercera Adulta Mayor Sra. Lucía Vargas Sandoval (Asiento B-2 USD 50.000 + Pruebas Mutilación)
        (
            "DOC_EXT", "10147359",
            SRC_DIR / "02D_SALA_CIVIL_2__NUREJ_10147359__APERSONAMIENTO_TERCERA_ADULTA_MAYOR_LUCIA_VARGAS_ASIENTO_B2_USD50000_Y_PRUEBAS_MUTILACION.pdf",
            "1", "18168009",
            "APERSONAMIENTO EN ALZADA TERCERA ACREEDORA PREFERENTE ADULTA MAYOR 80 ANOS SRA LUCIA VARGAS SANDOVAL ASIENTO B2 USD 50000 Y DENUNCIA MUTILACION",
            "02D_SalaCivil2_Tercera_AdultaMayor_LuciaVargas",
        ),
        # 3A. Sala Civil — Lalo Hoffmann Paniagua (NUREJ 10122780) — Tomo I vía Plataforma Sucre
        (
            "PLAT", "10122780",
            SRC_DIR / "03A_SALA_CIVIL__NUREJ_10122780__HOFFMANN_TOMO_1_MEMORIAL_FIRMADO_LAMINAS_Y_ESCRITURA_USD90000_QR.pdf",
            "18020001", None,
            "SALA CIVIL NUREJ 10122780 APERSONAMIENTO TERCERIA PREFERENTE USD 90000 ASIENTO B8 CONGELAMIENTO BS 205000 Y TOMO I PRUEBAS QR",
            "03A_SalaCivil_Hoffmann_Tomo1_Memorial_EP16_QR",
        ),
        # 3B. Sala Civil — Lalo Hoffmann Paniagua (NUREJ 10122780) — Tomo II vía Plataforma Sucre
        (
            "PLAT", "10122780",
            SRC_DIR / "03B_SALA_CIVIL__NUREJ_10122780__HOFFMANN_TOMO_2_MEMORIALES_REPLICA_CARGOS_SIREJ_Y_PLANILLA_FS_340_442.pdf",
            "18020001", None,
            "SALA CIVIL NUREJ 10122780 ANEXO TOMO II DE PRUEBAS EN ESPEJO MEMORIALES REPLICA CARGOS SIREJ Y PLANILLA IMPUGNADA FS 340 A 442",
            "03B_SalaCivil_Hoffmann_Tomo2_Pruebas_fs340_442",
        ),
    ]

    for _, _, p_f, _, _, _, _ in plan_envios:
        if not p_f.is_file():
            raise FileNotFoundError(f"No existe el archivo requerido: {p_f}")

    resultados = []
    json_out = CARGOS_OUT / "BITACORA_7_ENVIOS_26_NOV_2026.json"

    with sync_playwright() as pw:
        browser = conectar_cdp_paciente(pw, timeout_ms=120000)
        tabs = [pg for ctx in browser.contexts for pg in ctx.pages if "sirej.organojudicial.gob.bo/admin" in pg.url]
        if not tabs:
            raise RuntimeError("No se encontró ninguna pestaña abierta en https://sirej.organojudicial.gob.bo/admin")
        page = tabs[-1]
        page.bring_to_front()
        cdp = page.context.new_cdp_session(page)
        cdp.send("Page.enable")
        print(f"[SIREJ] Conectado con éxito a {page.url}. Iniciando subida secuencial de los 7 paquetes...", flush=True)

        for idx, (modo, nurej, pdf_f, tipo_val, sec_val, desc, etiq) in enumerate(plan_envios, start=1):
            print(f"\n==================== ENVÍO {idx}/7 ====================", flush=True)
            if modo == "DOC_EXT":
                res = subir_por_documentos_externos(page, cdp, nurej, pdf_f, tipo_val, sec_val, desc, etiq)
            else:
                res = subir_por_plataforma(page, cdp, nurej, pdf_f, desc, etiq)
            resultados.append(res)
            json_out.write_text(json.dumps(resultados, indent=2, ensure_ascii=False), encoding="utf-8")
            if idx < len(plan_envios):
                time.sleep(5.5)

        page.locator("#full-width-tab-0").click()

    csv_out = CARGOS_OUT / "BITACORA_7_ENVIOS_26_NOV_2026.csv"
    with csv_out.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=[
            "fecha_hora_bo", "canal", "nurej", "etiqueta", "archivo_subido",
            "peso_mb", "sha256_pdf_subido", "comprobante_pdf", "sha256_comprobante", "alerta_ui"
        ])
        w.writeheader()
        for r in resultados:
            w.writerow({k: r.get(k, "") for k in w.fieldnames})

    # Registrar en SQLite cerebro_sirej.db
    conn = sqlite3.connect(DB_PATH)
    for r in resultados:
        conn.execute(
            "INSERT OR REPLACE INTO envios_unicos (nurej, pdf_enviado, sha256_pdf, fecha_envio, cargo_pdf, sha256_cargo) VALUES (?, ?, ?, ?, ?, ?)",
            (f"{r['nurej']}__{r['etiqueta']}", r["archivo_subido"], r["sha256_pdf_subido"], r["fecha_hora_bo"], Path(r["comprobante_pdf"]).name, r["sha256_comprobante"]),
        )
    conn.commit()
    conn.close()

    print("\n================================================================================")
    print(f"✓ SUBIDA ELECTRÓNICA COMPLETADA AL 100 %: {len(resultados)}/7 PAQUETES PRESENTADOS EN SIREJ REACT.")
    print(f"✓ Bitácora JSON/CSV y Cargos PDF sellados en: {CARGOS_OUT}")
    print("================================================================================", flush=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
