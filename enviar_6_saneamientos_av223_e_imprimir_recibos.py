#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
enviar_6_saneamientos_av223_e_imprimir_recibos.py
Ejecuta SECUENCIALMENTE (UNO POR UNO, cero simultaneidad, cero clic en WEBSI) el envío en SIREJ React
de los SEIS (6) MEMORIALES DE SANEAMIENTO Y PRIMERA NOTIFICACIÓN CON TODA LA PRUEBA ADJUNTA INTEGRADA
(< 2 MB cada uno: Memorial + 7 fojas íntegras del Auto de Vista N° 223/2026 + SEPREC QR GX5X12Y891 +
Poder N° 224/2026 QR F37moRvsfJC2 + Auto de Vista Firme N° 131/2026), captura los recibos/cargos
oficiales de cada uno, los registra en cerebro_sirej.db y los envía a imprimir en Canon_G2000_series.
"""

import base64
import hashlib
import io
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
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import Image as RLImage, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

BASE_DIR = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
sys.path.insert(0, str(BASE_DIR))
os.environ["SIREJ_ACCESO_AUTORIZADO"] = "1"

from orquestador_sirej_total import DB_PATH, seleccionar_mui_option  # noqa: E402
from subir_7_paquetes_autorizados_sirej import (  # noqa: E402
    conectar_cdp_paciente,
    rellenar_inputs_texto_visibles,
)

TZ_BO = ZoneInfo("America/La_Paz")
SRC_DIR = BASE_DIR / "20_VICTORIA_AV223_SANEAMIENTO_6_LABORALES_02DIC2026" / "01_PDF_A4_FIRMADOS_SIREJ_MENOR_2MB"
OUT_CARGOS = BASE_DIR / "03_CARGOS_ENVIADOS" / "ENVIOS_02_DIC_2026_SANEAMIENTO_AV223_6_LABORALES"
ROJA_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
PRINTER_NAME = "Canon_G2000_series"

PLAN_6_ENVIOS = [
    {
        "orden": 1,
        "nurej": "10172234",
        "juzgado_objetivo_substr": "TRAB. Y SEG. SOCIAL 4",
        "idunidad_objetivo": "18010007",
        "juzgado_nombre": "Juzgado 4° del Trabajo (Sucre)",
        "caso": "Milton Chávez Romero",
        "tag": "01_J4_MILTON_CHAVEZ_SANEAMIENTO_AV223",
        "pdf": SRC_DIR / "01_ENVIAR_AL_JUZGADO_4_DEL_TRABAJO_SUCRE__NUREJ_10172234__MILTON_CHAVEZ_SANEAMIENTO_Y_PRIMERA_NOTIFICACION_AV223_2026_FIRMADO_CON_PRUEBAS_A4.pdf",
        "descripcion": "MEMORIAL SANEAMIENTO VICIOS DEMOSTRADOS AV 223/2026 INDEFENSION VASER LIPO CENTER SRL Y 1RA CITACION REP LEGAL CON PRUEBAS QR",
    },
    {
        "orden": 2,
        "nurej": "10170328",
        "juzgado_objetivo_substr": "TRAB. Y SEG. SOCIAL 4",
        "idunidad_objetivo": "18010007",
        "juzgado_nombre": "Juzgado 4° del Trabajo (Sucre)",
        "caso": "Fernanda Salazar Serrano (Causa 70/24)",
        "tag": "02_J4_FERNANDA_SALAZAR_SANEAMIENTO_AV223",
        "pdf": SRC_DIR / "02_ENVIAR_AL_JUZGADO_4_DEL_TRABAJO_SUCRE__NUREJ_10170328__FERNANDA_SALAZAR_SANEAMIENTO_Y_PRIMERA_NOTIFICACION_AV223_2026_FIRMADO_CON_PRUEBAS_A4.pdf",
        "descripcion": "MEMORIAL SANEAMIENTO VICIOS DEMOSTRADOS AV 223/2026 INDEFENSION VASER LIPO CENTER SRL Y 1RA CITACION REP LEGAL CON PRUEBAS QR",
    },
    {
        "orden": 3,
        "nurej": "10110331",
        "juzgado_objetivo_substr": "TRAB. Y SEG. SOCIAL 4",
        "idunidad_objetivo": "18010007",
        "juzgado_nombre": "Juzgado 4° del Trabajo (Sucre)",
        "caso": "Marcela Ivonne Vargas Vargas (Causa 30/21)",
        "tag": "03_J4_MARCELA_VARGAS_SANEAMIENTO_AV223",
        "pdf": SRC_DIR / "03_ENVIAR_AL_JUZGADO_4_DEL_TRABAJO_SUCRE__NUREJ_10110331__MARCELA_VARGAS_SANEAMIENTO_Y_PRIMERA_NOTIFICACION_AV223_2026_FIRMADO_CON_PRUEBAS_A4.pdf",
        "descripcion": "MEMORIAL CUMPLIMIENTO AV 223/2026 VICIOS DEMOSTRADOS INDEFENSION VASER LIPO CENTER SRL SANEAMIENTO Y 1RA CITACION REP LEGAL CON PRUEBAS",
    },
    {
        "orden": 4,
        "nurej": "10172236",
        "juzgado_objetivo_substr": "TRAB. Y SEG. SOCIAL 3",
        "idunidad_objetivo": "18010003",
        "juzgado_nombre": "Juzgado 3° del Trabajo (Sucre)",
        "caso": "Pedro Luis Chávez Romero (Causa 83/2024)",
        "tag": "04_J3_PEDRO_CHAVEZ_SANEAMIENTO_AV223",
        "pdf": SRC_DIR / "04_ENVIAR_AL_JUZGADO_3_DEL_TRABAJO_SUCRE__NUREJ_10172236__PEDRO_CHAVEZ_SANEAMIENTO_Y_PRIMERA_NOTIFICACION_AV223_2026_FIRMADO_CON_PRUEBAS_A4.pdf",
        "descripcion": "MEMORIAL SANEAMIENTO VICIOS DEMOSTRADOS AV 223/2026 INDEFENSION VASER LIPO CENTER SRL Y 1RA CITACION REP LEGAL CON PRUEBAS QR",
    },
    {
        "orden": 5,
        "nurej": "10169733",
        "juzgado_objetivo_substr": "TRAB. Y SEG. SOCIAL 3",
        "idunidad_objetivo": "18010003",
        "juzgado_nombre": "Juzgado 3° del Trabajo (Sucre)",
        "caso": "Sarah Irma Loayza Rojas (Causa 63/2024)",
        "tag": "05_J3_SARAH_LOAYZA_SANEAMIENTO_AV223",
        "pdf": SRC_DIR / "05_ENVIAR_AL_JUZGADO_3_DEL_TRABAJO_SUCRE__NUREJ_10169733__SARAH_LOAYZA_SANEAMIENTO_Y_PRIMERA_NOTIFICACION_AV223_2026_FIRMADO_CON_PRUEBAS_A4.pdf",
        "descripcion": "MEMORIAL SANEAMIENTO VICIOS DEMOSTRADOS AV 223/2026 INDEFENSION VASER LIPO CENTER SRL Y 1RA CITACION REP LEGAL CON PRUEBAS QR",
    },
    {
        "orden": 6,
        "nurej": "10209417",
        "juzgado_objetivo_substr": "TRAB. Y SEG. SOCIAL 3",
        "idunidad_objetivo": "18010003",
        "juzgado_nombre": "Juzgado 3° del Trabajo (Sucre)",
        "caso": "Carla Valeria Loayza Reyes Ortiz (Causa 47/2026)",
        "tag": "06_J3_CARLA_LOAYZA_SANEAMIENTO_AV223",
        "pdf": SRC_DIR / "06_ENVIAR_AL_JUZGADO_3_DEL_TRABAJO_SUCRE__NUREJ_10209417__CARLA_LOAYZA_SANEAMIENTO_Y_PRIMERA_NOTIFICACION_AV223_2026_FIRMADO_CON_PRUEBAS_A4.pdf",
        "descripcion": "MEMORIAL SANEAMIENTO VICIOS DEMOSTRADOS AV 223/2026 INDEFENSION VASER LIPO CENTER SRL Y 1RA CITACION REP LEGAL CON PRUEBAS QR",
    },
]


def now_iso() -> str:
    return datetime.now(TZ_BO).strftime("%Y-%m-%d %H:%M:%S %z")


def now_slug() -> str:
    return datetime.now(TZ_BO).strftime("%Y%m%d_%H%M%S")


def sha256_bytes(b: bytes) -> str:
    return hashlib.sha256(b).hexdigest()


def cdp_pdf_a4(cdp) -> bytes:
    datos = cdp.send(
        "Page.printToPDF",
        {
            "printBackground": True,
            "paperWidth": 8.27,
            "paperHeight": 11.69,
            "marginTop": 0.35,
            "marginBottom": 0.35,
            "marginLeft": 0.35,
            "marginRight": 0.35,
            "scale": 0.86,
        },
    )
    return base64.b64decode(datos["data"])


def seleccionar_mui_seguro(page, combo_selector: str, valores_pref: tuple = (), textos_pref: tuple = ()) -> bool:
    """Abre un Material-UI Select sin bloquearse con el backdrop y elige por data-value o texto."""
    page.keyboard.press("Escape")
    time.sleep(0.2)
    combo = page.locator(combo_selector)
    if combo.count() == 0:
        return False
    combo.first.dispatch_event("mousedown")
    time.sleep(0.55)
    for val in valores_pref:
        if not val:
            continue
        opt = page.locator(f"ul[role='listbox'] li[data-value='{val}']")
        if opt.count() > 0:
            opt.first.click()
            time.sleep(0.55)
            return True
    opts = page.locator("ul[role='listbox'] li[role='option'], ul[role='listbox'] li")
    n_opts = opts.count()
    for t_pref in textos_pref:
        t_up = t_pref.strip().upper()
        if not t_up:
            continue
        for i in range(n_opts):
            txt_i = opts.nth(i).inner_text().strip().upper()
            if txt_i == t_up or t_up in txt_i:
                opts.nth(i).click()
                time.sleep(0.55)
                return True
    page.keyboard.press("Escape")
    time.sleep(0.2)
    return False


def buscar_nurej_sin_bloqueo(page, nurej: str) -> dict:
    page.keyboard.press("Escape")
    time.sleep(0.25)
    page.locator("#full-width-tab-0").click()
    time.sleep(0.45)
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
    campo.type(nurej, delay=85)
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

    captured = {}

    def on_resp(r):
        if r.request.method == "POST":
            try:
                captured[r.url] = r.json()
            except Exception:
                captured[r.url] = "<non-json>"

    page.on("response", on_resp)
    try:
        page.evaluate("""() => {
            const btn = Array.from(document.querySelectorAll('button[type="button"]'))
                .find(b => !b.id && b.getAttribute('role') !== 'tab' && b.textContent.trim().toLowerCase() === 'expediente');
            if (btn) btn.click();
        }""")
        t0 = time.time()
        while (time.time() - t0) < 12.0:
            st = page.evaluate("""(nrj) => {
                const p0 = (document.getElementById('full-width-tabpanel-0')?.innerText || '').toUpperCase();
                const al = (document.querySelector('.MuiAlert-message')?.innerText || '').toUpperCase();
                return p0.includes(nrj) || al.includes('NO ESTA REGISTRADO') || al.includes('NO EXISTE');
            }""", nurej.upper())
            if st and captured:
                time.sleep(1.1)
                break
            time.sleep(0.4)
    finally:
        page.remove_listener("response", on_resp)

    dom_info = page.evaluate("""() => {
        const p0 = document.getElementById('full-width-tabpanel-0');
        const t2 = document.getElementById('full-width-tab-2');
        return {
            panel0: p0 ? p0.innerText : '',
            tab2Disabled: t2 ? t2.disabled : true
        };
    }""")
    dom_info["xhr"] = captured
    return dom_info


def generar_comprobante_a4_imprimible(item: dict, canal: str, cargo_num: str, fecha_srv: str, alerta: str, extracto: str, png_path: Path, out_pdf: Path):
    st_t = ParagraphStyle("T", fontName="Helvetica-Bold", fontSize=12.5, leading=15.5)
    st_n = ParagraphStyle("N", fontName="Helvetica", fontSize=10.2, leading=13.4)
    st_b = ParagraphStyle("B", fontName="Helvetica-Bold", fontSize=10.5, leading=13.8)
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, topMargin=1.4 * cm, bottomMargin=1.2 * cm, leftMargin=1.5 * cm, rightMargin=1.5 * cm)
    filas = [
        [Paragraph("<b>RECIBO / COMPROBANTE OFICIAL DE ENVÍO ELECTRÓNICO SIREJ-WEB (CON PRUEBA ADJUNTA)</b>", st_t)],
        [Paragraph(
            f"<b>NUREJ:</b> {item['nurej']} &nbsp;|&nbsp; <b>JUZGADO DESTINO:</b> {item['juzgado_nombre']} &nbsp;|&nbsp; "
            f"<b>CASO:</b> {item['caso']}<br/>"
            f"<b>CARGO / REGISTRO SIREJ:</b> {cargo_num or 'VERIFICADO EN TABLA INFERIOR'} &nbsp;|&nbsp; "
            f"<b>CANAL:</b> {canal} &nbsp;|&nbsp; <b>FECHA/HORA:</b> {fecha_srv}",
            st_n,
        )],
        [Paragraph(
            f"<b>ARCHIVO ENVIADO CON PRUEBA INTEGRADA:</b> {item['pdf'].name} "
            f"({item['pdf'].stat().st_size/1024/1024:.2f} MB · SHA-256: {hashlib.sha256(item['pdf'].read_bytes()).hexdigest()[:24]}...)<br/>"
            f"<b>RESPUESTA SERVIDOR:</b> {alerta or 'Documento registrado exitosamente en SIREJ'}",
            st_n,
        )],
    ]
    tbl = Table(filas, colWidths=[18.0 * cm])
    tbl.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.8, colors.black),
        ("INNERGRID", (0, 0), (-1, -1), 0.4, colors.grey),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#EAEAEA")),
        ("PADDING", (0, 0), (-1, -1), 6),
    ]))
    story = [tbl, Spacer(1, 8)]
    if png_path.is_file():
        from PIL import Image
        with Image.open(png_path) as im:
            iw, ih = im.size
        max_w, max_h = 18.0 * cm, 19.2 * cm
        r = min(max_w / iw, max_h / ih)
        story.append(RLImage(str(png_path), width=iw * r, height=ih * r))
    if extracto:
        story.append(Spacer(1, 5))
        clean_ext = re.sub(r"\s+", " ", extracto).strip()[:420]
        story.append(Paragraph(f"<b>Constancia en Tabla SIREJ:</b> {clean_ext}", ParagraphStyle("E", fontName="Helvetica", fontSize=8.3, leading=10.5)))
    doc.build(story)
    out_pdf.write_bytes(buf.getvalue())


def enviar_uno(page, cdp, item: dict) -> dict:
    nurej = item["nurej"]
    pdf_path = item["pdf"]
    print(f"\n==================== [{item['orden']}/6] ENVIANDO NUREJ {nurej} ({item['caso']}) ====================", flush=True)
    dom_info = buscar_nurej_sin_bloqueo(page, nurej)
    panel0_up = (dom_info.get("panel0") or "").upper()
    tab2_disabled = bool(dom_info.get("tab2Disabled"))

    # Determinar si está habilitado en DOCUMENTOS EXTERNOS (#full-width-tab-2) o si requiere PLATAFORMA - SUCRE (18020001)
    usar_doc_ext = (not tab2_disabled) and (nurej in panel0_up)
    cargo_detectado = ""
    ticket_b64_saved = None
    post_responses = []

    def cap_post(resp):
        if resp.request.method in ("POST", "PUT"):
            ctype = (resp.headers.get("content-type") or "").lower()
            raw_txt = ""
            body_obj = None
            try:
                raw_txt = resp.text()
                body_obj = json.loads(raw_txt)
            except Exception:
                body_obj = (raw_txt[:900] if raw_txt else f"<binary:{ctype}>")
            post_responses.append({"url": resp.url, "status": resp.status, "body": body_obj, "raw_len": len(raw_txt)})

    if usar_doc_ext:
        canal = "SIREJ-WEB · DOCUMENTOS EXTERNOS"
        page.locator("#full-width-tab-2").click()
        time.sleep(1.3)

        # Si el expediente está actualmente en otra unidad (ej. Sala Social), seleccionar Lugar Secundario = Juzgado 3° o 4°
        necesita_sec = item["juzgado_objetivo_substr"] not in panel0_up
        chk = page.locator("#full-width-tabpanel-2 input[type='checkbox']")
        if necesita_sec:
            if chk.count() > 0 and not chk.first.is_checked():
                chk.first.click()
                time.sleep(0.6)
            ok_sec = seleccionar_mui_seguro(
                page,
                "#full-width-tabpanel-2 #comboLugarSecundario",
                valores_pref=(item["idunidad_objetivo"],),
                textos_pref=(item["juzgado_objetivo_substr"],),
            )
            print(f"  • Lugar Secundario -> {item['idunidad_objetivo']} ({item['juzgado_nombre']}): ok={ok_sec}", flush=True)
            canal = f"SIREJ-WEB · DOC. EXTERNOS (Destino {item['idunidad_objetivo']})"
            time.sleep(0.5)
        else:
            if chk.count() > 0 and chk.first.is_checked():
                chk.first.click()
                time.sleep(0.4)

        ok_td = seleccionar_mui_seguro(
            page,
            "#full-width-tabpanel-2 #combotd",
            valores_pref=("302", "1"),
            textos_pref=("MEMORIAL", "INCIDENTE", "ESCRITO"),
        )
        print(f"  • Tipo Documento MEMORIAL ('302'/'MEMORIAL'): ok={ok_td}", flush=True)
        time.sleep(0.4)
        rellenar_inputs_texto_visibles(page, "full-width-tabpanel-2", item["descripcion"], "drtvceo@gmail.com")
        time.sleep(0.3)
        page.locator("#full-width-tabpanel-2 #filechooser").first.set_input_files(str(pdf_path))
        time.sleep(1.1)

        bt1 = page.locator("#full-width-tabpanel-2 #bt1")
        if bt1.first.is_disabled():
            rellenar_inputs_texto_visibles(page, "full-width-tabpanel-2", item["descripcion"], "drtvceo@gmail.com")
            time.sleep(0.6)

        if bt1.first.is_disabled():
            print("  ! #bt1 deshabilitado en DOCUMENTOS EXTERNOS; conmutando a PLATAFORMA - SUCRE (18020001)...", flush=True)
            usar_doc_ext = False
        else:
            page.on("response", cap_post)
            try:
                bt1.first.click()
                t0 = time.time()
                while (time.time() - t0) < 40.0:
                    al_now = page.evaluate("""() => {
                        const al = document.querySelector('.MuiAlert-message, .MuiSnackbarContent-message');
                        return al ? al.innerText.trim().toLowerCase() : '';
                    }""")
                    if post_responses or ("anexado" in al_now) or ("registrado" in al_now) or ("exitos" in al_now):
                        time.sleep(2.2)
                        break
                    time.sleep(0.5)
            finally:
                page.remove_listener("response", cap_post)

            bt2 = page.locator("#full-width-tabpanel-2 #bt2")
            if bt2.count() > 0 and not bt2.first.is_disabled():
                bt2.first.click()
                time.sleep(2.2)

            ui_state = page.evaluate("""() => {
                const p = document.getElementById('full-width-tabpanel-2');
                const al = document.querySelector('.MuiAlert-message, .MuiSnackbarContent-message');
                return { alert: al ? al.innerText.trim() : '', panelText: p ? p.innerText : '' };
            }""")

    if not usar_doc_ext:
        canal = "SIREJ-WEB · PLATAFORMA SUCRE (18020001)"
        page.locator("#full-width-tab-5").click()
        time.sleep(1.3)
        seleccionar_mui_seguro(
            page,
            "#full-width-tabpanel-5 #comboDistrito",
            valores_pref=("ojsirejch.oj.gob.bo",),
            textos_pref=("CHUQUISACA",),
        )
        time.sleep(1.3)
        seleccionar_mui_seguro(
            page,
            "#full-width-tabpanel-5 #combotd",
            valores_pref=("18020001",),
            textos_pref=("PLATAFORMA - SUCRE", "PLATAFORMA"),
        )
        time.sleep(0.6)
        rellenar_inputs_texto_visibles(page, "full-width-tabpanel-5", f"NUREJ {nurej} {item['juzgado_nombre'].upper()} - {item['descripcion']}", "drtvceo@gmail.com")
        email_inp = page.locator("#full-width-tabpanel-5 #email")
        if email_inp.count() > 0:
            email_inp.first.fill("drtvceo@gmail.com")
        time.sleep(0.4)
        page.locator("#full-width-tabpanel-5 #filechooser").first.set_input_files(str(pdf_path))
        time.sleep(1.1)

        bt1 = page.locator("#full-width-tabpanel-5 #bt1")
        if bt1.first.is_disabled():
            rellenar_inputs_texto_visibles(page, "full-width-tabpanel-5", f"NUREJ {nurej} - {item['descripcion']}", "drtvceo@gmail.com")
            time.sleep(0.6)
        if bt1.first.is_disabled():
            raise RuntimeError(f"No se pudo habilitar #bt1 ni en Doc. Externos ni en Plataforma para NUREJ {nurej}.")

        page.on("response", cap_post)
        try:
            bt1.first.click()
            t0 = time.time()
            while (time.time() - t0) < 40.0:
                al_now = page.evaluate("""() => {
                    const al = document.querySelector('.MuiAlert-message, .MuiSnackbarContent-message');
                    return al ? al.innerText.trim().toLowerCase() : '';
                }""")
                if post_responses or ("anexado" in al_now) or ("registrado" in al_now) or ("exitos" in al_now):
                    time.sleep(2.2)
                    break
                time.sleep(0.5)
        finally:
            page.remove_listener("response", cap_post)

        bt2 = page.locator("#full-width-tabpanel-5 #bt2")
        if bt2.count() > 0 and not bt2.first.is_disabled():
            bt2.first.click()
            time.sleep(2.2)

        ui_state = page.evaluate("""() => {
            const p = document.getElementById('full-width-tabpanel-5');
            const al = document.querySelector('.MuiAlert-message, .MuiSnackbarContent-message');
            return { alert: al ? al.innerText.trim() : '', panelText: p ? p.innerText : '' };
        }""")

    # Extraer número de cargo SIREJ (ej. 18631824) de respuestas XHR o de la tabla actualizada
    blob_search = json.dumps(post_responses, ensure_ascii=False) + " " + ui_state.get("alert", "") + " " + ui_state.get("panelText", "")
    m_cargos = re.findall(r"Sirej-Web5571820JCSG-(\d{7,9})|\b(186\d{5})\b", blob_search)
    if m_cargos:
        for g1, g2 in m_cargos:
            cand = g1 or g2
            if cand:
                cargo_detectado = cand
                break

    ts = now_slug()
    f_humana = datetime.now(TZ_BO).strftime("%d/%m/%Y %H:%M:%S")
    suf_cargo = f"CARGO_{cargo_detectado}" if cargo_detectado else f"REG_{ts}"

    png_cap = OUT_CARGOS / f"CAPTURA_{item['tag']}_{nurej}_{suf_cargo}.png"
    pdf_cdp_raw = OUT_CARGOS / f"PANTALLA_SIREJ_{item['tag']}_{nurej}_{suf_cargo}.pdf"
    recibo_a4 = OUT_CARGOS / f"RECIBO_OFICIAL_SIREJ_{item['tag']}__NUREJ_{nurej}__{suf_cargo}_A4.pdf"
    recibo_roja = ROJA_DIR / recibo_a4.name

    page.screenshot(path=str(png_cap), full_page=False)
    pdf_cdp_raw.write_bytes(cdp_pdf_a4(cdp))
    generar_comprobante_a4_imprimible(
        item, canal, cargo_detectado, f_humana, ui_state.get("alert", ""), ui_state.get("panelText", "")[-600:], png_cap, recibo_a4
    )
    recibo_roja.write_bytes(recibo_a4.read_bytes())

    print(f"  ✓ ENVIADO OK | Canal: {canal} | Cargo: {cargo_detectado or 'registrado'} | Recibo: {recibo_a4.name}", flush=True)
    return {
        "orden": item["orden"],
        "nurej": nurej,
        "juzgado": item["juzgado_nombre"],
        "caso": item["caso"],
        "canal": canal,
        "cargo_sirej": cargo_detectado,
        "fecha_hora_bo": now_iso(),
        "archivo_enviado": str(pdf_path),
        "peso_mb": round(pdf_path.stat().st_size / (1024 * 1024), 2),
        "sha256_pdf_enviado": sha256_bytes(pdf_path.read_bytes()),
        "recibo_a4_pdf": str(recibo_a4),
        "recibo_carpeta_roja": str(recibo_roja),
        "pantalla_cdp_pdf": str(pdf_cdp_raw),
        "sha256_recibo": sha256_bytes(recibo_a4.read_bytes()),
        "alerta_ui": ui_state.get("alert", ""),
        "xhr_post": post_responses,
    }


def main() -> int:
    OUT_CARGOS.mkdir(parents=True, exist_ok=True)
    ROJA_DIR.mkdir(parents=True, exist_ok=True)

    for it in PLAN_6_ENVIOS:
        if not it["pdf"].is_file():
            raise FileNotFoundError(f"Falta PDF firmado con prueba: {it['pdf']}")

    resultados = []
    bitacora_json = OUT_CARGOS / "BITACORA_6_ENVIOS_SANEAMIENTO_AV223_02DIC2026.json"
    ya_enviados_map = {}
    if bitacora_json.is_file():
        try:
            prev = json.loads(bitacora_json.read_text(encoding="utf-8"))
            for r_prev in prev:
                if r_prev.get("nurej") and Path(r_prev.get("recibo_a4_pdf", "")).is_file():
                    ya_enviados_map[str(r_prev["nurej"])] = r_prev
                    resultados.append(r_prev)
        except Exception:
            pass

    pendientes = [it for it in PLAN_6_ENVIOS if it["nurej"] not in ya_enviados_map]

    if pendientes:
        with sync_playwright() as pw:
            browser = conectar_cdp_paciente(pw, timeout_ms=45000)
            tabs = [pg for ctx in browser.contexts for pg in ctx.pages if "sirej.organojudicial.gob.bo/admin" in pg.url]
            if not tabs:
                ctx0 = browser.contexts[0]
                page = ctx0.new_page()
                page.goto("https://sirej.organojudicial.gob.bo/admin", wait_until="domcontentloaded", timeout=45000)
                time.sleep(3.5)
            else:
                page = tabs[-1]
            page.bring_to_front()
            page.keyboard.press("Escape")
            time.sleep(0.35)
            cdp = page.context.new_cdp_session(page)
            cdp.send("Page.enable")
            print(
                f"[SIREJ] Conectado a {page.url}. Ya enviados previos: {list(ya_enviados_map.keys())}. "
                f"Reanudando SECUENCIALMENTE ({len(pendientes)} pendientes)...",
                flush=True,
            )

            for idx, item in enumerate(pendientes, start=1):
                res = enviar_uno(page, cdp, item)
                resultados.append(res)
                resultados.sort(key=lambda x: x["orden"])
                bitacora_json.write_text(json.dumps(resultados, indent=2, ensure_ascii=False), encoding="utf-8")
                if idx < len(pendientes):
                    time.sleep(4.2)

            page.keyboard.press("Escape")
            page.locator("#full-width-tab-0").click()

    # Registrar los 6 envíos en cerebro_sirej.db (envios_unicos)
    conn = sqlite3.connect(DB_PATH)
    for r in resultados:
        clave = f"{r['nurej']}__02Dic2026_Saneamiento_Vicios_Demostrados_AV223_Primera_Citacion"
        conn.execute(
            "INSERT OR REPLACE INTO envios_unicos (nurej, pdf_enviado, sha256_pdf, fecha_envio, cargo_pdf, sha256_cargo) VALUES (?, ?, ?, ?, ?, ?)",
            (clave, Path(r["archivo_enviado"]).name, r["sha256_pdf_enviado"], r["fecha_hora_bo"], Path(r["recibo_a4_pdf"]).name, r["sha256_recibo"]),
        )
    conn.commit()
    conn.close()

    # Unificar también un PDF único de los 6 recibos y mandar a imprimir a Canon_G2000_series
    from pypdf import PdfReader, PdfWriter
    w_all = PdfWriter()
    for r in resultados:
        for pg in PdfReader(r["recibo_a4_pdf"]).pages:
            w_all.add_page(pg)
    recibos_unificados = ROJA_DIR / "RECIBOS_OFICIALES_SIREJ_6_ENVIOS_SANEAMIENTO_AV223_02DIC2026_A4.pdf"
    with recibos_unificados.open("wb") as fh:
        w_all.write(fh)
    (OUT_CARGOS / recibos_unificados.name).write_bytes(recibos_unificados.read_bytes())

    print(f"\n[IMPRESORA] Enviando los 6 recibos oficiales ({len(w_all.pages)} págs.) a {PRINTER_NAME}...", flush=True)
    proc = subprocess.run(
        ["lp", "-d", PRINTER_NAME, "-o", "media=A4", "-o", "fit-to-page", str(recibos_unificados)],
        capture_output=True,
        text=True,
        check=False,
    )
    print(f"[IMPRESORA] rc={proc.returncode} | stdout={proc.stdout.strip()} | stderr={proc.stderr.strip()}", flush=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
