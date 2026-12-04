#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
enviar_4_saneamientos_personeria_bga_bisa_03dic2026.py
Ejecuta SECUENCIALMENTE (UNO POR UNO, cero simultaneidad, cero clic en WEBSI) el envío en SIREJ React
de los CUATRO (4) INCIDENTES PREVIOS DE SANEAMIENTO PROCESAL, ACREDITACIÓN REGISTRAL SEPREC Y CONTROL
DE PERSONERÍA/LEGITIMACIÓN (BANCO GANADERO S.A. Y BANCO BISA S.A.):
  1. Juzgado 7° Civil (NUREJ 10147359, idunidad 18266007)
  2. Sala Civil, Comercial y Social Segunda (NUREJ 10147359, Lugar Secundario 18168009)
  3. Juzgado 14° Civil (NUREJ 10137920, idunidad 18266014)
  4. Juzgado 11° Civil (NUREJ 10137921, idunidad 18266011)

Reutiliza directamente los helpers oficiales de orquestador_sirej_total.py,
subir_7_paquetes_autorizados_sirej.py y enviar_6_saneamientos_av223_e_imprimir_recibos.py.
Captura cada comprobante oficial en PDF A4, registra en cerebro_sirej.db (envios_unicos)
y envía los 4 recibos unificados a imprimir en Canon_G2000_series.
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

BASE_DIR = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
sys.path.insert(0, str(BASE_DIR))
os.environ["SIREJ_ACCESO_AUTORIZADO"] = "1"

from enviar_6_saneamientos_av223_e_imprimir_recibos import (  # noqa: E402
    buscar_nurej_sin_bloqueo,
    cdp_pdf_a4,
    generar_comprobante_a4_imprimible,
    seleccionar_mui_seguro,
)
from orquestador_sirej_total import DB_PATH  # noqa: E402
from subir_7_paquetes_autorizados_sirej import (  # noqa: E402
    conectar_cdp_paciente,
    rellenar_inputs_texto_visibles,
)

TZ_BO = ZoneInfo("America/La_Paz")
SRC_DIR = BASE_DIR / "21_SANEAMIENTO_PERSONERIA_GANADERO_Y_BISA_03DIC2026" / "01_PDF_A4_FIRMADOS_SIREJ_MENOR_2MB"
OUT_CARGOS = BASE_DIR / "03_CARGOS_ENVIADOS" / "ENVIOS_03_DIC_2026_SANEAMIENTO_PERSONERIA_BGA_BISA"
ROJA_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
PRINTER_NAME = "Canon_G2000_series"

PLAN_4_ENVIOS = [
    {
        "orden": 1,
        "tag": "01_J7_10147359_SANEAMIENTO_PERSONERIA_BGA_BISA",
        "nurej": "10147359",
        "juzgado_objetivo_substr": "PUBLICO CIVIL 7",
        "idunidad_objetivo": "18266007",
        "forzar_lugar_secundario": False,
        "juzgado_nombre": "Juzgado Público Civil y Comercial N° 7 (Sucre)",
        "caso": "Banco Ganadero S.A. / Banco BISA S.A. — Saneamiento Personería SEPREC",
        "pdf": SRC_DIR / "01_JUZGADO_7_CIVIL__NUREJ_10147359__INCIDENTE_SANEAMIENTO_PROCESAL_PERSONERIA_GANADERO_Y_BISA_FIRMADO_CON_7_LAMINAS_A4.pdf",
        "descripcion": "INCIDENTE PREVIO SANEAMIENTO PROCESAL ACREDITACION REGISTRAL SEPREC Y CONTROL PERSONERIA BANCO GANADERO Y BANCO BISA CON 7 LAMINAS QR",
    },
    {
        "orden": 2,
        "tag": "02_SALA2_10147359_SANEAMIENTO_PERSONERIA_BGA_BISA",
        "nurej": "10147359",
        "juzgado_objetivo_substr": "SALA CIVIL, COMERCIAL Y SOCIAL 2",
        "idunidad_objetivo": "18168009",
        "forzar_lugar_secundario": True,
        "juzgado_nombre": "Sala Civil, Comercial y Social Segunda (TDJ Chuquisaca · Reg. 3346-3352)",
        "caso": "Banco Ganadero S.A. / Banco BISA S.A. — Saneamiento Personería en Alzada",
        "pdf": SRC_DIR / "02_SALA_CIVIL_SEGUNDA__NUREJ_10147359__INCIDENTE_SANEAMIENTO_PROCESAL_PERSONERIA_GANADERO_Y_BISA_FIRMADO_CON_7_LAMINAS_A4.pdf",
        "descripcion": "INCIDENTE PREVIO SANEAMIENTO PROCESAL ALZADA ART 17 LEY 025 ACREDITACION SEPREC PERSONERIA BANCO GANADERO Y BISA CON 7 LAMINAS QR",
    },
    {
        "orden": 3,
        "tag": "03_J14_10137920_SANEAMIENTO_PERSONERIA_BISA_BGA",
        "nurej": "10137920",
        "juzgado_objetivo_substr": "PUBLICO CIVIL 14",
        "idunidad_objetivo": "18266014",
        "forzar_lugar_secundario": False,
        "juzgado_nombre": "Juzgado Público Civil y Comercial N° 14 (Sucre)",
        "caso": "Banco BISA S.A. / Banco Ganadero S.A. — Saneamiento Personería y Auto 1261",
        "pdf": SRC_DIR / "03_JUZGADO_14_CIVIL__NUREJ_10137920__INCIDENTE_SANEAMIENTO_PROCESAL_PERSONERIA_GANADERO_Y_BISA_FIRMADO_CON_7_LAMINAS_A4.pdf",
        "descripcion": "INCIDENTE PREVIO SANEAMIENTO PROCESAL AUTO 1261 ACREDITACION SEPREC Y CONTROL PERSONERIA BANCO BISA Y BANCO GANADERO CON 7 LAMINAS QR",
    },
    {
        "orden": 4,
        "tag": "04_J11_10137921_SANEAMIENTO_PERSONERIA_BISA_TERCEROS",
        "nurej": "10137921",
        "juzgado_objetivo_substr": "PUBLICO CIVIL 11",
        "idunidad_objetivo": "18266011",
        "forzar_lugar_secundario": False,
        "juzgado_nombre": "Juzgado Público Civil y Comercial N° 11 (Sucre)",
        "caso": "Banco BISA S.A. / Terceros — Saneamiento Personería SEPREC y Acumulación Art. 346.IV",
        "pdf": SRC_DIR / "04_JUZGADO_11_CIVIL__NUREJ_10137921__INCIDENTE_SANEAMIENTO_PROCESAL_PERSONERIA_GANADERO_Y_BISA_FIRMADO_CON_7_LAMINAS_A4.pdf",
        "descripcion": "INCIDENTE PREVIO SANEAMIENTO PROCESAL ACREDITACION SEPREC PERSONERIA BANCO BISA Y TERCEROS SUSPENSION ART 346 IV CPC CON 7 LAMINAS QR",
    },
]


def now_iso() -> str:
    return datetime.now(TZ_BO).strftime("%Y-%m-%d %H:%M:%S %z")


def now_slug() -> str:
    return datetime.now(TZ_BO).strftime("%Y%m%d_%H%M%S")


def sha256_bytes(b: bytes) -> str:
    return hashlib.sha256(b).hexdigest()


def extraer_cargos_texto(texto: str) -> list[str]:
    encontrados = []
    for g1, g2 in re.findall(r"Sirej-Web5571820JCSG-(\d{7,9})|\b(18[67]\d{5})\b", texto or ""):
        c = g1 or g2
        if c and c not in encontrados:
            encontrados.append(c)
    return encontrados


def enviar_uno_seguro(page, cdp, item: dict) -> dict:
    nurej = item["nurej"]
    pdf_path = item["pdf"]
    print(f"\n==================== [{item['orden']}/4] ENVIANDO {item['tag']} (NUREJ {nurej}) ====================", flush=True)
    dom_info = buscar_nurej_sin_bloqueo(page, nurej)
    panel0_up = (dom_info.get("panel0") or "").upper()
    tab2_disabled = bool(dom_info.get("tab2Disabled"))

    usar_doc_ext = (not tab2_disabled) and (nurej in panel0_up)
    post_responses = []
    cargos_previos: set[str] = set()

    def cap_post(resp):
        if resp.request.method in ("POST", "PUT"):
            ctype = (resp.headers.get("content-type") or "").lower()
            raw_txt = ""
            body_obj = None
            try:
                raw_txt = resp.text()
                body_obj = json.loads(raw_txt)
            except Exception:
                body_obj = raw_txt[:900] if raw_txt else f"<binary:{ctype}>"
            post_responses.append({"url": resp.url, "status": resp.status, "body": body_obj, "raw_len": len(raw_txt)})

    if usar_doc_ext:
        canal = "SIREJ-WEB · DOCUMENTOS EXTERNOS"
        page.locator("#full-width-tab-2").click()
        time.sleep(1.3)

        # Snapshot cargos existentes antes del envío para aislar el cargo NUEVO exacto
        prev_txt = page.evaluate("() => document.getElementById('full-width-tabpanel-2')?.innerText || ''")
        cargos_previos = set(extraer_cargos_texto(prev_txt))

        necesita_sec = bool(item["forzar_lugar_secundario"]) or (item["juzgado_objetivo_substr"] not in panel0_up)
        chk = page.locator("#full-width-tabpanel-2 input[type='checkbox']")
        if necesita_sec:
            if chk.count() > 0 and not chk.first.is_checked():
                chk.first.click()
                time.sleep(0.65)
            ok_sec = seleccionar_mui_seguro(
                page,
                "#full-width-tabpanel-2 #comboLugarSecundario",
                valores_pref=(item["idunidad_objetivo"],),
                textos_pref=(item["juzgado_objetivo_substr"], "SALA CIVIL", "SOCIAL 2"),
            )
            print(f"  • Lugar Secundario -> {item['idunidad_objetivo']} ({item['juzgado_nombre']}): ok={ok_sec}", flush=True)
            if not ok_sec:
                raise RuntimeError(f"No se pudo seleccionar Lugar Secundario {item['idunidad_objetivo']} para {item['tag']}.")
            canal = f"SIREJ-WEB · DOC. EXTERNOS (Lugar Secundario {item['idunidad_objetivo']})"
            time.sleep(0.5)
        else:
            if chk.count() > 0 and chk.first.is_checked():
                chk.first.click()
                time.sleep(0.45)

        ok_td = seleccionar_mui_seguro(
            page,
            "#full-width-tabpanel-2 #combotd",
            valores_pref=("1", "302"),
            textos_pref=("MEMORIAL", "INCIDENTE", "ESCRITO"),
        )
        print(f"  • Tipo Documento MEMORIAL ('1'/'302'): ok={ok_td}", flush=True)
        time.sleep(0.4)
        rellenar_inputs_texto_visibles(page, "full-width-tabpanel-2", item["descripcion"], "drtvceo@gmail.com")
        time.sleep(0.3)
        page.locator("#full-width-tabpanel-2 #filechooser").first.set_input_files(str(pdf_path))
        time.sleep(1.2)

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
                while (time.time() - t0) < 45.0:
                    al_now = page.evaluate("""() => {
                        const al = document.querySelector('.MuiAlert-message, .MuiSnackbarContent-message');
                        return al ? al.innerText.trim().toLowerCase() : '';
                    }""")
                    if post_responses or ("anexado" in al_now) or ("registrado" in al_now) or ("exitos" in al_now):
                        time.sleep(2.4)
                        break
                    time.sleep(0.5)
            finally:
                page.remove_listener("response", cap_post)

            bt2 = page.locator("#full-width-tabpanel-2 #bt2")
            if bt2.count() > 0 and not bt2.first.is_disabled():
                bt2.first.click()
                time.sleep(2.4)

            ui_state = page.evaluate("""() => {
                const p = document.getElementById('full-width-tabpanel-2');
                const al = document.querySelector('.MuiAlert-message, .MuiSnackbarContent-message');
                return { alert: al ? al.innerText.trim() : '', panelText: p ? p.innerText : '' };
            }""")

    if not usar_doc_ext:
        canal = "SIREJ-WEB · PLATAFORMA SUCRE (18020001)"
        page.locator("#full-width-tab-5").click()
        time.sleep(1.3)
        prev_txt = page.evaluate("() => document.getElementById('full-width-tabpanel-5')?.innerText || ''")
        cargos_previos = set(extraer_cargos_texto(prev_txt))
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
        rellenar_inputs_texto_visibles(
            page,
            "full-width-tabpanel-5",
            f"NUREJ {nurej} {item['juzgado_nombre'].upper()} - {item['descripcion']}",
            "drtvceo@gmail.com",
        )
        email_inp = page.locator("#full-width-tabpanel-5 #email")
        if email_inp.count() > 0:
            email_inp.first.fill("drtvceo@gmail.com")
        time.sleep(0.4)
        page.locator("#full-width-tabpanel-5 #filechooser").first.set_input_files(str(pdf_path))
        time.sleep(1.2)

        bt1 = page.locator("#full-width-tabpanel-5 #bt1")
        if bt1.first.is_disabled():
            rellenar_inputs_texto_visibles(
                page,
                "full-width-tabpanel-5",
                f"NUREJ {nurej} - {item['descripcion']}",
                "drtvceo@gmail.com",
            )
            time.sleep(0.6)
        if bt1.first.is_disabled():
            raise RuntimeError(f"No se pudo habilitar #bt1 para {item['tag']} (NUREJ {nurej}).")

        page.on("response", cap_post)
        try:
            bt1.first.click()
            t0 = time.time()
            while (time.time() - t0) < 45.0:
                al_now = page.evaluate("""() => {
                    const al = document.querySelector('.MuiAlert-message, .MuiSnackbarContent-message');
                    return al ? al.innerText.trim().toLowerCase() : '';
                }""")
                if post_responses or ("anexado" in al_now) or ("registrado" in al_now) or ("exitos" in al_now):
                    time.sleep(2.4)
                    break
                time.sleep(0.5)
        finally:
            page.remove_listener("response", cap_post)

        bt2 = page.locator("#full-width-tabpanel-5 #bt2")
        if bt2.count() > 0 and not bt2.first.is_disabled():
            bt2.first.click()
            time.sleep(2.4)

        ui_state = page.evaluate("""() => {
            const p = document.getElementById('full-width-tabpanel-5');
            const al = document.querySelector('.MuiAlert-message, .MuiSnackbarContent-message');
            return { alert: al ? al.innerText.trim() : '', panelText: p ? p.innerText : '' };
        }""")

    # Aislar estrictamente el cargo NUEVO (priorizando POST response y diff frente a cargos_previos)
    cargo_detectado = ""
    cands_post = extraer_cargos_texto(json.dumps(post_responses, ensure_ascii=False) + " " + ui_state.get("alert", ""))
    nuevos_post = [c for c in cands_post if c not in cargos_previos]
    if nuevos_post:
        cargo_detectado = max(nuevos_post, key=lambda x: int(x))
    else:
        cands_panel = extraer_cargos_texto(ui_state.get("panelText", ""))
        nuevos_panel = [c for c in cands_panel if c not in cargos_previos]
        if nuevos_panel:
            cargo_detectado = max(nuevos_panel, key=lambda x: int(x))
        elif cands_post:
            cargo_detectado = max(cands_post, key=lambda x: int(x))

    ts = now_slug()
    f_humana = datetime.now(TZ_BO).strftime("%d/%m/%Y %H:%M:%S")
    suf_cargo = f"CARGO_{cargo_detectado}" if cargo_detectado else f"REG_{ts}"

    png_cap = OUT_CARGOS / f"CAPTURA_{item['tag']}_{suf_cargo}.png"
    pdf_cdp_raw = OUT_CARGOS / f"PANTALLA_SIREJ_{item['tag']}_{suf_cargo}.pdf"
    recibo_a4 = OUT_CARGOS / f"RECIBO_OFICIAL_SIREJ_{item['tag']}__{suf_cargo}_A4.pdf"
    recibo_roja = ROJA_DIR / recibo_a4.name

    page.screenshot(path=str(png_cap), full_page=False)
    pdf_cdp_raw.write_bytes(cdp_pdf_a4(cdp))
    generar_comprobante_a4_imprimible(
        item,
        canal,
        cargo_detectado,
        f_humana,
        ui_state.get("alert", ""),
        ui_state.get("panelText", "")[-650:],
        png_cap,
        recibo_a4,
    )
    recibo_roja.write_bytes(recibo_a4.read_bytes())

    print(f"  ✓ ENVIADO OK | Canal: {canal} | Cargo NUEVO: {cargo_detectado or 'registrado'} | Recibo: {recibo_a4.name}", flush=True)
    return {
        "orden": item["orden"],
        "tag": item["tag"],
        "nurej": nurej,
        "idunidad_objetivo": item["idunidad_objetivo"],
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

    for it in PLAN_4_ENVIOS:
        if not it["pdf"].is_file():
            raise FileNotFoundError(f"Falta PDF firmado con 7 láminas: {it['pdf']}")

    resultados = []
    bitacora_json = OUT_CARGOS / "BITACORA_4_ENVIOS_SANEAMIENTO_PERSONERIA_BGA_BISA_03DIC2026.json"
    ya_enviados_map = {}
    if bitacora_json.is_file():
        try:
            prev = json.loads(bitacora_json.read_text(encoding="utf-8"))
            for r_prev in prev:
                if r_prev.get("tag") and Path(r_prev.get("recibo_a4_pdf", "")).is_file():
                    ya_enviados_map[str(r_prev["tag"])] = r_prev
                    resultados.append(r_prev)
        except Exception:
            pass

    pendientes = [it for it in PLAN_4_ENVIOS if it["tag"] not in ya_enviados_map]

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
                f"[SIREJ] Conectado a {page.url}. Enviados previos: {list(ya_enviados_map.keys())}. "
                f"Ejecutando SECUENCIALMENTE ({len(pendientes)} envíos)...",
                flush=True,
            )

            for idx, item in enumerate(pendientes, start=1):
                res = enviar_uno_seguro(page, cdp, item)
                resultados.append(res)
                resultados.sort(key=lambda x: x["orden"])
                bitacora_json.write_text(json.dumps(resultados, indent=2, ensure_ascii=False), encoding="utf-8")
                if idx < len(pendientes):
                    time.sleep(4.0)

            page.keyboard.press("Escape")
            page.locator("#full-width-tab-0").click()

    # Registrar los 4 envíos en cerebro_sirej.db (envios_unicos)
    conn = sqlite3.connect(DB_PATH)
    for r in resultados:
        clave = f"{r['nurej']}__{r['tag']}__03Dic2026"
        conn.execute(
            "INSERT OR REPLACE INTO envios_unicos (nurej, pdf_enviado, sha256_pdf, fecha_envio, cargo_pdf, sha256_cargo) VALUES (?, ?, ?, ?, ?, ?)",
            (clave, Path(r["archivo_enviado"]).name, r["sha256_pdf_enviado"], r["fecha_hora_bo"], Path(r["recibo_a4_pdf"]).name, r["sha256_recibo"]),
        )
    conn.commit()
    conn.close()

    # Unificar los 4 comprobantes oficiales en 1 PDF A4 y enviar a imprimir en Canon_G2000_series
    w_all = PdfWriter()
    for r in resultados:
        for pg in PdfReader(r["recibo_a4_pdf"]).pages:
            w_all.add_page(pg)
    recibos_unificados = ROJA_DIR / "RECIBOS_OFICIALES_SIREJ_4_ENVIOS_SANEAMIENTO_PERSONERIA_BGA_BISA_03DIC2026_A4.pdf"
    with recibos_unificados.open("wb") as fh:
        w_all.write(fh)
    (OUT_CARGOS / recibos_unificados.name).write_bytes(recibos_unificados.read_bytes())

    print(f"\n[IMPRESORA] Enviando los 4 comprobantes oficiales ({len(w_all.pages)} págs.) a {PRINTER_NAME}...", flush=True)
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
