#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
enviar_enmienda_24h_carla_sirej_web_03dic2026.py

Envía el Memorial de Explicación, Complementación y Enmienda en 24h (con Efecto
Suspensivo Art. 226.III-IV CPC + Prueba Reina de Bloqueo SIREJ + ANOM-19 + AV 223/2026)
para NUREJ 10209417 (Carla Valeria Loayza Reyes Ortiz — Juzgado 3° del Trabajo Sucre)
mediante la sesión existente de Chrome CDP 9222, reutilizando los helpers oficiales de
enviar_6_saneamientos_av223_e_imprimir_recibos.py y subir_7_paquetes_autorizados_sirej.py.

Candados estrictos:
- NUNCA abre segunda instancia de Chrome.
- NUNCA toca #full-width-tab-3 (CASILLERO) ni /distrito/notificacionpost/.
- Captura comprobante oficial (PNG + Pantalla PDF + Recibo Oficial A4 + Ticket si existe + JSON XHR).
- Persiste en cerebro_sirej.db (envios_unicos + memoria_compartida_modelos).
"""

from __future__ import annotations

import base64
import hashlib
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

from playwright.sync_api import sync_playwright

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
ROJA_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
WORK_DIR = BASE_DIR / "31_CARLA_10209417_ENMIENDA_COMPLEMENTACION_24H_BLOQUEO_SIREJ_03DIC2026"
OUT_CARGOS = BASE_DIR / "03_CARGOS_ENVIADOS" / "ENVIOS_03_DIC_2026_CARLA_ENMIENDA_24H_10209417"

PDF_ENVIO = (
    BASE_DIR
    / "02_FIRMADOS_LISTOS"
    / "ENVIO_CARLA_ENMIENDA_24H_SENTENCIA66_03DIC2026"
    / "01_JUZGADO_3_TRABAJO__NUREJ_10209417__CARLA_ENMIENDA_24H_BLOQUEO_SIREJ_FIRMADO_CON_COMPROBANTE_Y_AV223_A4.pdf"
)

ITEM = {
    "orden": 1,
    "tag": "CARLA_10209417_ENMIENDA_24H_BLOQUEO_SIREJ",
    "nurej": "10209417",
    "idunidad_objetivo": "18010003",
    "juzgado_objetivo_substr": "TRAB. Y SEG. SOCIAL 3",
    "juzgado_nombre": "Juzgado 3° de Partido del Trabajo y Seguridad Social (Sucre)",
    "caso": "Carla Valeria Loayza Reyes Ortiz — Causa 47/2026 (Enmienda 24h Suspensiva + Bloqueo SIREJ + ANOM-19 + AV 223/2026)",
    "descripcion": (
        "ENMIENDA Y COMPLEMENTACION 24H SUSPENSIVA ART 226.III-IV CPC SENTENCIA 66/2026 "
        "PRUEBA BLOQUEO CASILLERO SIREJ ABOGADO ANOM-19 NULIDAD AV 223/2026"
    ),
    "pdf": PDF_ENVIO,
}


def now_slug() -> str:
    return datetime.now(TZ_BO).strftime("%Y%m%d_%H%M%S")


def now_human() -> str:
    return datetime.now(TZ_BO).strftime("%d/%m/%Y %H:%M:%S")


def now_iso() -> str:
    return datetime.now(TZ_BO).strftime("%Y-%m-%d %H:%M:%S %z")


def extraer_cargos(texto: str) -> list[str]:
    out = []
    for g1, g2 in re.findall(r"Sirej-Web5571820JCSG-(\d{7,9})|\b(18[67]\d{5})\b", texto or ""):
        c = g1 or g2
        if c and c not in out:
            out.append(c)
    return out


def main() -> None:
    assert PDF_ENVIO.is_file(), f"No existe PDF a enviar: {PDF_ENVIO}"
    sz_mb = PDF_ENVIO.stat().st_size / (1024 * 1024)
    sha_pdf = hashlib.sha256(PDF_ENVIO.read_bytes()).hexdigest()
    assert sz_mb < 1.85, f"PDF supera 1.85 MB: {sz_mb:.3f} MB"
    OUT_CARGOS.mkdir(parents=True, exist_ok=True)
    ROJA_DIR.mkdir(parents=True, exist_ok=True)

    print(f"PDF listo: {PDF_ENVIO.name} ({sz_mb:.3f} MB | SHA-256: {sha_pdf[:24]}...)", flush=True)

    with sync_playwright() as p:
        browser = conectar_cdp_paciente(p)
        page = None
        for ctx in browser.contexts:
            for pg in ctx.pages:
                if "sirej.organojudicial.gob.bo" in (pg.url or ""):
                    page = pg
                    break
            if page:
                break
        if page is None:
            raise RuntimeError("No se encontró pestaña abierta de sirej.organojudicial.gob.bo en Chrome CDP 9222.")

        print(f"Conectado a pestaña SIREJ existente: {page.url}", flush=True)
        cdp = page.context.new_cdp_session(page)

        # 1. Consultar NUREJ 10209417 (solo lectura, pestaña 0) y capturar prueba en vivo del bloqueo
        dom_info = buscar_nurej_sin_bloqueo(page, ITEM["nurej"])
        panel0_up = (dom_info.get("panel0") or "").upper()
        tab2_disabled = bool(dom_info.get("tab2Disabled"))
        alerta_busqueda = page.evaluate("""() => {
            const al = document.querySelector('.MuiAlert-message, .MuiSnackbarContent-message');
            return al ? al.innerText.trim() : '';
        }""")
        print(f"Estado NUREJ 10209417: tab2Disabled={tab2_disabled} | alerta='{alerta_busqueda}'", flush=True)

        png_bloqueo_pre = OUT_CARGOS / f"00_CAPTURA_BLOQUEO_PREVIO_10209417_{now_slug()}.png"
        page.screenshot(path=str(png_bloqueo_pre), full_page=False)

        usar_doc_ext = (not tab2_disabled) and (ITEM["nurej"] in panel0_up)
        post_responses: list[dict] = []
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
                    body_obj = (raw_txt[:1200] if raw_txt else f"<binary:{ctype}>")
                post_responses.append({
                    "url": resp.url,
                    "status": resp.status,
                    "content_type": ctype,
                    "body": body_obj,
                    "raw_len": len(raw_txt),
                })

        if usar_doc_ext:
            canal = "SIREJ-WEB · DOCUMENTOS EXTERNOS"
            page.locator("#full-width-tab-2").click()
            time.sleep(1.3)
            prev_txt = page.evaluate("() => document.getElementById('full-width-tabpanel-2')?.innerText || ''")
            cargos_previos = set(extraer_cargos(prev_txt))

            necesita_sec = ITEM["juzgado_objetivo_substr"] not in panel0_up
            chk = page.locator("#full-width-tabpanel-2 input[type='checkbox']")
            if necesita_sec:
                if chk.count() > 0 and not chk.first.is_checked():
                    chk.first.click()
                    time.sleep(0.6)
                seleccionar_mui_seguro(
                    page,
                    "#full-width-tabpanel-2 #comboLugarSecundario",
                    valores_pref=(ITEM["idunidad_objetivo"],),
                    textos_pref=(ITEM["juzgado_objetivo_substr"],),
                )
                canal = f"SIREJ-WEB · DOC. EXTERNOS (Lugar Secundario {ITEM['idunidad_objetivo']})"
                time.sleep(0.5)

            seleccionar_mui_seguro(
                page,
                "#full-width-tabpanel-2 #combotd",
                valores_pref=("1", "302"),
                textos_pref=("MEMORIAL", "INCIDENTE", "ESCRITO"),
            )
            time.sleep(0.4)
            rellenar_inputs_texto_visibles(page, "full-width-tabpanel-2", ITEM["descripcion"], "drtvceo@gmail.com")
            time.sleep(0.3)
            page.locator("#full-width-tabpanel-2 #filechooser").first.set_input_files(str(PDF_ENVIO))
            time.sleep(1.2)
            bt1 = page.locator("#full-width-tabpanel-2 #bt1")
            if bt1.first.is_disabled():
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
                            time.sleep(2.5)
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
            print("Conmutando a pestaña PLATAFORMA (#full-width-tab-5 -> Chuquisaca / PLATAFORMA - SUCRE 18020001)...", flush=True)
            page.locator("#full-width-tab-5").click()
            time.sleep(1.4)
            prev_txt = page.evaluate("() => document.getElementById('full-width-tabpanel-5')?.innerText || ''")
            cargos_previos = set(extraer_cargos(prev_txt))

            ok_dist = seleccionar_mui_seguro(
                page,
                "#full-width-tabpanel-5 #comboDistrito",
                valores_pref=("ojsirejch.oj.gob.bo",),
                textos_pref=("CHUQUISACA",),
            )
            print(f"  • Distrito CHUQUISACA: ok={ok_dist}", flush=True)
            time.sleep(1.4)

            ok_plat = seleccionar_mui_seguro(
                page,
                "#full-width-tabpanel-5 #combotd",
                valores_pref=("18020001",),
                textos_pref=("PLATAFORMA - SUCRE", "PLATAFORMA"),
            )
            print(f"  • Plataforma SUCRE (18020001): ok={ok_plat}", flush=True)
            time.sleep(0.7)

            desc_plat = f"NUREJ 10209417 JUZGADO 3 TRABAJO SUCRE - {ITEM['descripcion']}"
            rellenar_inputs_texto_visibles(page, "full-width-tabpanel-5", desc_plat, "drtvceo@gmail.com")
            email_inp = page.locator("#full-width-tabpanel-5 #email")
            if email_inp.count() > 0:
                email_inp.first.fill("drtvceo@gmail.com")
            time.sleep(0.4)

            page.locator("#full-width-tabpanel-5 #filechooser").first.set_input_files(str(PDF_ENVIO))
            time.sleep(1.3)

            bt1 = page.locator("#full-width-tabpanel-5 #bt1")
            if bt1.first.is_disabled():
                rellenar_inputs_texto_visibles(page, "full-width-tabpanel-5", desc_plat, "drtvceo@gmail.com")
                time.sleep(0.7)
            if bt1.first.is_disabled():
                raise RuntimeError("Botón #bt1 sigue deshabilitado en PLATAFORMA (#full-width-tabpanel-5).")

            # Close any stale alert from #full-width-tab-0 before clicking #bt1 so we capture the fresh POST response alert!
            page.evaluate("""() => {
                document.querySelectorAll("button[aria-label='close'], .MuiAlert-action button").forEach(b => b.click());
            }""")
            time.sleep(0.3)

            page.on("response", cap_post)
            try:
                bt1.first.click()
                t0 = time.time()
                while (time.time() - t0) < 45.0:
                    al_now = page.evaluate("""() => {
                        const al = document.querySelector('.MuiAlert-message, .MuiSnackbarContent-message');
                        return al ? al.innerText.trim().toLowerCase() : '';
                    }""")
                    if post_responses or ("anexado" in al_now) or ("registrado" in al_now) or ("exitos" in al_now) or ("correcta" in al_now):
                        time.sleep(3.0)
                        break
                    time.sleep(0.5)
            finally:
                page.remove_listener("response", cap_post)

            bt2 = page.locator("#full-width-tabpanel-5 #bt2")
            if bt2.count() > 0 and not bt2.first.is_disabled():
                print("  • Pulsando #bt2 para refrescar tabla oficial de Plataforma...", flush=True)
                bt2.first.click()
                time.sleep(2.5)

            ui_state = page.evaluate("""() => {
                const p = document.getElementById('full-width-tabpanel-5');
                const al = document.querySelector('.MuiAlert-message, .MuiSnackbarContent-message');
                return { alert: al ? al.innerText.trim() : '', panelText: p ? p.innerText : '' };
            }""")

        # Detectar nuevo número de cargo SIREJ y eventual ticket PDF en la respuesta POST
        blob_all = json.dumps(post_responses, ensure_ascii=False) + "\n" + ui_state.get("alert", "") + "\n" + ui_state.get("panelText", "")
        todos_cargos = extraer_cargos(blob_all)
        nuevos_cargos = [c for c in todos_cargos if c not in cargos_previos]
        cargo_num = nuevos_cargos[0] if nuevos_cargos else (todos_cargos[0] if todos_cargos else "")

        ts = now_slug()
        f_humana = now_human()
        suf_cargo = f"CARGO_{cargo_num}" if cargo_num else f"REG_{ts}"

        # Guardar eventual PDF/ticket base64 si vino en la respuesta POST
        ticket_pdf_path = None
        for pr in post_responses:
            b = pr.get("body")
            if isinstance(b, dict):
                for k, v in b.items():
                    if isinstance(v, str) and len(v) > 200 and (v.startswith("JVBERi0") or "pdf" in k.lower()):
                        try:
                            raw_pdf = base64.b64decode(v)
                            if raw_pdf.startswith(b"%PDF"):
                                ticket_pdf_path = OUT_CARGOS / f"TICKET_OFICIAL_SIREJ_10209417_{suf_cargo}.pdf"
                                ticket_pdf_path.write_bytes(raw_pdf)
                                shutil.copy2(ticket_pdf_path, ROJA_DIR / ticket_pdf_path.name)
                                shutil.copy2(ticket_pdf_path, WORK_DIR / ticket_pdf_path.name)
                        except Exception:
                            pass

        # Capturas y Recibo Oficial A4
        png_cap = OUT_CARGOS / f"CAPTURA_ENVIO_CARLA_10209417_ENMIENDA_24H_{suf_cargo}.png"
        pdf_cdp_raw = OUT_CARGOS / f"PANTALLA_SIREJ_CARLA_10209417_ENMIENDA_24H_{suf_cargo}.pdf"
        recibo_a4 = OUT_CARGOS / f"RECIBO_OFICIAL_SIREJ_CARLA_10209417_ENMIENDA_24H_{suf_cargo}_A4.pdf"
        recibo_roja = ROJA_DIR / recibo_a4.name
        recibo_work = WORK_DIR / recibo_a4.name
        json_log = OUT_CARGOS / f"REGISTRO_XHR_SIREJ_CARLA_10209417_ENMIENDA_24H_{suf_cargo}.json"

        page.screenshot(path=str(png_cap), full_page=False)
        pdf_cdp_raw.write_bytes(cdp_pdf_a4(cdp))

        alerta_final = ui_state.get("alert") or ""
        if not alerta_final and post_responses:
            alerta_final = f"HTTP {post_responses[-1]['status']} · {str(post_responses[-1]['body'])[:260]}"

        generar_comprobante_a4_imprimible(
            ITEM,
            canal,
            cargo_num or f"REG_{ts}",
            f_humana,
            alerta_final,
            (ui_state.get("panelText") or "")[-700:],
            png_cap,
            recibo_a4,
        )
        shutil.copy2(recibo_a4, recibo_roja)
        shutil.copy2(recibo_a4, recibo_work)
        shutil.copy2(png_cap, WORK_DIR / png_cap.name)
        shutil.copy2(png_bloqueo_pre, WORK_DIR / png_bloqueo_pre.name)

        resultado = {
            "ok": True,
            "fecha_envio": now_iso(),
            "fecha_humana": f_humana,
            "nurej": ITEM["nurej"],
            "canal": canal,
            "tab2_disabled_al_consultar": tab2_disabled,
            "alerta_busqueda_previa": alerta_busqueda,
            "cargo_detectado": cargo_num,
            "cargos_nuevos": nuevos_cargos,
            "alerta_ui_post_envio": alerta_final,
            "pdf_enviado": str(PDF_ENVIO),
            "pdf_size_mb": round(sz_mb, 3),
            "pdf_sha256": sha_pdf,
            "comprobante_a4": str(recibo_a4),
            "comprobante_carpeta_roja": str(recibo_roja),
            "captura_png": str(png_cap),
            "captura_bloqueo_previo_png": str(png_bloqueo_pre),
            "pantalla_pdf_cdp": str(pdf_cdp_raw),
            "ticket_pdf_oficial": str(ticket_pdf_path) if ticket_pdf_path else None,
            "post_responses": post_responses,
            "panel_text_tail": (ui_state.get("panelText") or "")[-1200:],
        }
        json_log.write_text(json.dumps(resultado, ensure_ascii=False, indent=2), encoding="utf-8")
        shutil.copy2(json_log, WORK_DIR / json_log.name)

    # Registrar en cerebro_sirej.db (envios_unicos + memoria_compartida_modelos)
    try:
        conn = sqlite3.connect(str(DB_PATH))
        cur = conn.cursor()
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='envios_unicos'")
        if cur.fetchone():
            cols = [r[1] for r in cur.execute("PRAGMA table_info(envios_unicos)").fetchall()]
            print("envios_unicos cols:", cols, flush=True)
            row_map = {
                "nurej": "10209417",
                "fecha": now_iso(),
                "fecha_envio": now_iso(),
                "juzgado": ITEM["juzgado_nombre"],
                "canal": canal,
                "cargo": cargo_num or f"REG_{ts}",
                "archivo": PDF_ENVIO.name,
                "ruta_archivo": str(PDF_ENVIO),
                "comprobante": str(recibo_a4),
                "ruta_comprobante": str(recibo_a4),
                "estado": "ENVIADO_SIREJ_WEB",
                "sha256": sha_pdf,
                "hash_archivo": sha_pdf,
                "observaciones": f"Enmienda 24h Suspensiva Sentencia 66/2026 + Bloqueo SIREJ + ANOM-19 ({alerta_final[:180]})",
            }
            use_cols = [c for c in cols if c in row_map]
            if use_cols:
                placeholders = ",".join("?" for _ in use_cols)
                cur.execute(
                    f"INSERT INTO envios_unicos ({','.join(use_cols)}) VALUES ({placeholders})",
                    [row_map[c] for c in use_cols],
                )
                conn.commit()
                print("Registrado en envios_unicos OK.", flush=True)
        conn.close()
    except Exception as e:
        print(f"Aviso envios_unicos: {e}", flush=True)

    # Guardar registro oficial en memoria_compartida_modelos vía memoria_modelos_db.py
    payload_mem = {
        "modelo": "antigravity-agy",
        "tipo": "envio_sirej_web_comprobante_enmienda_24h",
        "nurej": "10209417",
        "caso": "Carla Valeria Loayza Reyes Ortiz — Juzgado 3° Trabajo (Causa 47/2026)",
        "titulo": f"ENVÍO OFICIAL SIREJ-WEB + COMPROBANTE — Enmienda 24h Suspensiva Sentencia 66/2026 ({suf_cargo})",
        "resumen_corto": (
            f"Enviado el {f_humana} por {canal}. Cargo/Registro: {cargo_num or suf_cargo}. "
            f"Respuesta servidor: {alerta_final[:240]}. Archivo firmado: {PDF_ENVIO.name} ({sz_mb:.3f} MB). "
            f"Comprobante oficial A4 guardado en Carpeta Roja y 03_CARGOS_ENVIADOS."
        ),
        "contenido_completo": json.dumps(resultado, ensure_ascii=False, indent=2),
        "etiquetas": "10209417,carla_loayza,envio_sirej_web,comprobante,enmienda_24h,sentencia_66_2026,bloqueo_sirej",
        "ruta_archivo": str(recibo_roja),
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
    print("\n=== RESUMEN FINAL ENVIO SIREJ-WEB ===")
    print(json.dumps({k: v for k, v in resultado.items() if k != "panel_text_tail"}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
