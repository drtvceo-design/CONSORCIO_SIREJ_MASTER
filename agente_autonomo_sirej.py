#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
agente_autonomo_sirej.py — Agente Forense Autónomo SIREJ React (macOS M1 + SQLite + Google Drive Sync)
Ubicación: ~/CONSORCIO_SIREJ_MASTER/agente_autonomo_sirej.py

Características verificadas contra el DOM real de https://sirej.organojudicial.gob.bo/admin:
  1. Estados canónicos en cerebro_sirej.db:
     • HABILITADO            (18 NUREJs activos -> monitoreo de nuevos actuados y descarga de PDFs)
     • BLOQUEADO_SIN_ENVIO   (20 NUREJs restringidos -> espera ejemplar firmado en 02_FIRMADOS_LISTOS/)
     • ESPERANDO_SECRETARIA  (apersonamiento ya ingresado -> cero reenvíos duplicados + control 72h)
     • FUERO_PENAL_EFORO_MP  (2 códigos penales gestionados en ÉFORO / Portafolio MP)
  2. Garantía matemática de cero envíos duplicados mediante clave primaria UNIQUE en `envios_unicos(nurej)`.
  3. Selectores reales Material-UI en #full-width-tab-5 (PLATAFORMA):
     • #comboDistrito -> ul[role='listbox'] li[data-value='ojsirejch.oj.gob.bo'] (Chuquisaca)
     • #combotd       -> ul[role='listbox'] li[data-value='18020001'] (PLATAFORMA - SUCRE)
     • #email         -> drtvceo@gmail.com
     • #filechooser   -> input[type='file'] (PDF <= 10 MB)
     • #bt1           -> Presentar Documento a Plataforma | #bt2 -> Refrescar tabla de cargos
  4. Sincronización automática con Google Drive local (`Mi unidad/00_SIREJ_EXPEDIENTES_ACTUALIZADOS_VIVO/`)
     para lectura directa desde Google Colab y NotebookLM.
"""

import argparse
import hashlib
import json
import logging
import os
import random
import subprocess
import sqlite3
import sys
import time
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from dotenv import load_dotenv

from orquestador_sirej_total import (
    BASE_DIR,
    DB_PATH,
    DIR_ACTUALIZADOS,
    DIR_CARGOS,
    DIR_CONMINAT,
    DIR_FIRMADOS,
    DIR_LOGS,
    DIR_POR_FIRMAR,
    MATRIZ_MAESTRA_NUREJ,
    PALABRAS_PROPIAS,
    asegurar_directorios,
    cdp_pdf_oficio,
    click_tab_solo_lectura,
    conectar_chrome_cdp,
    seleccionar_mui_option,
)

TZ_BO = ZoneInfo("America/La_Paz")
load_dotenv(BASE_DIR / ".env")

DRIVE_MIRROR_ROOT = Path("/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/00_SIREJ_EXPEDIENTES_ACTUALIZADOS_VIVO")
LOG_FILE = DIR_LOGS / "agente_autonomo_sirej.log"
DIR_LOGS.mkdir(parents=True, exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.FileHandler(LOG_FILE, encoding="utf-8"), logging.StreamHandler(sys.stdout)],
)
log = logging.getLogger("SIREJ_AUTONOMO")


def now_bo_iso() -> str:
    return datetime.now(TZ_BO).strftime("%Y-%m-%d %H:%M:%S %z")


def now_bo_slug() -> str:
    return datetime.now(TZ_BO).strftime("%Y%m%d_%H%M%S")


def sha256_bytes(b: bytes) -> str:
    return hashlib.sha256(b).hexdigest()


def es_horario_habil_sucre() -> bool:
    ahora = datetime.now(TZ_BO)
    if ahora.weekday() >= 5:
        return False
    minutos = ahora.hour * 60 + ahora.minute
    return ((8 * 60) <= minutos <= (12 * 60 + 15)) or ((14 * 60 + 30) <= minutos <= (18 * 60 + 45))


def inicializar_esquema_db() -> None:
    conn = sqlite3.connect(DB_PATH)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS procesos (
            nurej TEXT PRIMARY KEY,
            fuero TEXT,
            etiqueta TEXT,
            estado TEXT DEFAULT 'BLOQUEADO_SIN_ENVIO',
            hash_ultimo_actuado TEXT DEFAULT '',
            fecha_apersonamiento TEXT DEFAULT '',
            cargo_archivo TEXT DEFAULT '',
            ultima_revision TEXT DEFAULT ''
        )
    """)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS envios_unicos (
            nurej TEXT PRIMARY KEY,
            pdf_enviado TEXT,
            sha256_pdf TEXT,
            fecha_envio TEXT,
            cargo_pdf TEXT,
            sha256_cargo TEXT
        )
    """)
    # Normalizar cualquier estado previo 'BLOQUEADO_SECRETARIA' al estado canónico 'BLOQUEADO_SIN_ENVIO'
    # (salvo que ya figure en envios_unicos, en cuyo caso es 'ESPERANDO_SECRETARIA')
    conn.execute("""
        UPDATE procesos
        SET estado = 'ESPERANDO_SECRETARIA'
        WHERE nurej IN (SELECT nurej FROM envios_unicos)
          AND estado IN ('BLOQUEADO_SECRETARIA', 'BLOQUEADO_SIN_ENVIO', 'APERSONAMIENTO_ENVIADO')
    """)
    conn.execute("""
        UPDATE procesos
        SET estado = 'BLOQUEADO_SIN_ENVIO'
        WHERE estado = 'BLOQUEADO_SECRETARIA'
    """)
    conn.commit()
    conn.close()


def sincronizar_google_drive() -> bool:
    """Sincroniza 04_EXPEDIENTES_ACTUALIZADOS y cerebro_sirej.db con Google Drive local (para Colab / NotebookLM)."""
    try:
        DRIVE_MIRROR_ROOT.mkdir(parents=True, exist_ok=True)
        cmd = [
            "rsync", "-a", "--delete",
            f"{DIR_ACTUALIZADOS}/",
            f"{DRIVE_MIRROR_ROOT}/04_EXPEDIENTES_ACTUALIZADOS/",
        ]
        subprocess.run(cmd, check=True)
        if DB_PATH.is_file():
            (DRIVE_MIRROR_ROOT / "cerebro_sirej.db").write_bytes(DB_PATH.read_bytes())
        log.info(f"✓ Sincronización Google Drive completada -> {DRIVE_MIRROR_ROOT}")
        return True
    except Exception as exc:
        log.error(f"Error sincronizando con Google Drive: {exc}")
        return False


def obtener_o_autenticar_pagina_sirej(pw):
    """
    Reutiliza la pestaña autenticada de Chrome CDP (/admin).
    Si está en pantalla de login y el usuario configuró SIREJ_RPA_USER / SIREJ_RPA_PASS en .env local,
    autentica respetando controles (deteniéndose si existiera CAPTCHA).
    """
    browser = conectar_chrome_cdp(pw)
    tabs = [pg for ctx in browser.contexts for pg in ctx.pages if "sirej.organojudicial.gob.bo" in pg.url]
    admin_tabs = [pg for pg in tabs if "/admin" in pg.url]
    if admin_tabs:
        return browser, admin_tabs[-1]

    rpa_user = os.getenv("SIREJ_RPA_USER", "").strip()
    rpa_pass = os.getenv("SIREJ_RPA_PASS", "").strip()
    if not tabs:
        ctx = browser.contexts[0] if browser.contexts else browser.new_context()
        page = ctx.new_page()
        page.goto("https://sirej.organojudicial.gob.bo/", wait_until="domcontentloaded", timeout=25000)
    else:
        page = tabs[-1]

    if "/admin" in page.url:
        return browser, page

    # Verificar si existe algún CAPTCHA antes de tocar login
    tiene_captcha = page.evaluate("""() => {
        const html = document.body ? document.body.innerHTML.toLowerCase() : '';
        return html.includes('recaptcha') || html.includes('hcaptcha') || html.includes('turnstile') || html.includes('captcha');
    }""")
    if tiene_captcha:
        raise RuntimeError("Se detectó control CAPTCHA en login; inicie sesión manualmente en Chrome.")

    if not rpa_user or not rpa_pass:
        raise RuntimeError("No hay pestaña autenticada en /admin y .env no contiene SIREJ_RPA_PASS. Inicie sesión en Chrome o configure .env local.")

    inp_user = page.locator("input[type='text'], input[name*='user'], #usuario, #username").first
    inp_pass = page.locator("input[type='password']").first
    inp_user.fill(rpa_user)
    time.sleep(0.3)
    inp_pass.fill(rpa_pass)
    time.sleep(0.3)
    page.locator("button[type='submit'], button:has-text('Ingresar'), button:has-text('Iniciar')").first.click()
    page.wait_for_url("**/admin**", timeout=20000)
    return browser, page


def consultar_nurej_react(page, nurej: str, xhr_cache: dict) -> tuple[bool, dict]:
    """Consulta un NUREJ en #full-width-tab-0 sincronizando _valueTracker de React 16 y XHR expedientematricula."""
    lock_p = BASE_DIR / "BLOQUEO_NUREJ_FIJO.json"
    if lock_p.is_file():
        try:
            d_lock = json.loads(lock_p.read_text(encoding="utf-8"))
            if d_lock.get("activo") and str(nurej).strip() != str(d_lock.get("nurej_fijo", "")).strip():
                raise RuntimeError(f"BLOQUEO_NUREJ_FIJO activo en {d_lock.get('nurej_fijo')}: prohibido cambiar a {nurej}.")
        except RuntimeError:
            raise
        except Exception:
            pass
    xhr_cache.clear()
    click_tab_solo_lectura(page, "full-width-tab-0")
    time.sleep(0.25)
    page.evaluate("""() => {
        const c = document.querySelector("button[aria-label='close'], .MuiAlert-action button");
        if (c) c.click();
    }""")
    time.sleep(0.2)

    page.evaluate("""(v) => {
        const el = document.getElementById('tfnurej');
        if (el) {
            el.focus();
            const last = el.value;
            el.value = v;
            const tr = el._valueTracker;
            if (tr) tr.setValue(last === v ? '' : last);
            el.dispatchEvent(new Event('input', { bubbles: true }));
            el.dispatchEvent(new Event('change', { bubbles: true }));
        }
    }""", nurej)
    time.sleep(0.3)

    mat_json = None
    with page.expect_response(
        lambda r: "expedientematricula" in r.url and r.request.method == "POST",
        timeout=14000,
    ) as resp_info:
        page.evaluate("""() => {
            const btn = Array.from(document.querySelectorAll('button[type="button"]'))
                .find(b => !b.id && b.getAttribute('role') !== 'tab' && b.textContent.trim().toLowerCase() === 'expediente');
            if (btn) btn.click();
        }""")
    try:
        mat_json = resp_info.value.json()
    except Exception:
        mat_json = None

    tw = time.time()
    while (time.time() - tw) < 4.5:
        if "partes" in xhr_cache:
            break
        time.sleep(0.3)
    time.sleep(0.6)

    habilitado = bool(isinstance(mat_json, dict) and isinstance(mat_json.get("id"), int) and mat_json.get("id") > 0)
    return habilitado, (mat_json or {})


def enviar_apersonamiento_firmado_autonomo(page, cdp, nurej: str, pdf_firmado: Path) -> bool:
    """Envía un único PDF firmado desde 02_FIRMADOS_LISTOS/ usando los selectores MUI reales de PLATAFORMA."""
    conn = sqlite3.connect(DB_PATH)
    existe = conn.execute("SELECT 1 FROM envios_unicos WHERE nurej=?", (nurej,)).fetchone()
    conn.close()
    if existe:
        log.info(f"[ANTI-DUPLICADO] {nurej} ya consta en envios_unicos. Cero reenvío.")
        return False

    sirej_email = os.getenv("SIREJ_EMAIL", "drtvceo@gmail.com").strip() or "drtvceo@gmail.com"
    plat_id = os.getenv("SIREJ_PLATAFORMA_ID", "18020001").strip() or "18020001"
    modo_autonomo = os.getenv("MODO_ENVIO_AUTONOMO", "false").strip().lower() == "true"
    if not modo_autonomo:
        log.info(f"[PENDIENTE APROBACIÓN] PDF firmado detectado para {nurej} ({pdf_firmado.name}), pero MODO_ENVIO_AUTONOMO=false en .env.")
        return False

    page.locator("#full-width-tab-5").click()
    time.sleep(1.1)
    ok_dist = seleccionar_mui_option(page, "#comboDistrito", "ojsirejch.oj.gob.bo")
    time.sleep(1.3)
    ok_plat = seleccionar_mui_option(page, "#combotd", plat_id)
    time.sleep(0.5)
    page.locator("#email").fill(sirej_email)
    page.locator("#filechooser").set_input_files(str(pdf_firmado))
    time.sleep(0.8)

    btn_bt1 = page.locator("#bt1")
    if not (ok_dist and ok_plat and btn_bt1.count() > 0 and not btn_bt1.first.is_disabled()):
        log.warning(f"Formulario PLATAFORMA incompleto o #bt1 deshabilitado para {nurej}.")
        page.locator("#full-width-tab-0").click()
        return False

    btn_bt1.first.click()
    time.sleep(3.5)
    if page.locator("#bt2").count() > 0:
        page.locator("#bt2").first.click()
        time.sleep(1.8)

    cargo_bytes = cdp_pdf_oficio(cdp)
    cargo_file = DIR_CARGOS / f"CARGO_AUTONOMO_{nurej}_{now_bo_slug()}.pdf"
    cargo_file.write_bytes(cargo_bytes)

    conn = sqlite3.connect(DB_PATH)
    conn.execute(
        "INSERT INTO envios_unicos (nurej, pdf_enviado, sha256_pdf, fecha_envio, cargo_pdf, sha256_cargo) VALUES (?, ?, ?, ?, ?, ?)",
        (nurej, pdf_firmado.name, sha256_bytes(pdf_firmado.read_bytes()), now_bo_iso(), cargo_file.name, sha256_bytes(cargo_bytes)),
    )
    conn.execute(
        "UPDATE procesos SET estado='ESPERANDO_SECRETARIA', fecha_apersonamiento=?, cargo_archivo=?, ultima_revision=? WHERE nurej=?",
        (now_bo_iso(), cargo_file.name, now_bo_iso(), nurej),
    )
    conn.commit()
    conn.close()
    page.locator("#full-width-tab-0").click()
    log.info(f"✓ ENVIADO SIN DUPLICADOS: {nurej} -> Estado ESPERANDO_SECRETARIA ({cargo_file.name})")
    return True


def ejecutar_prueba_en_vivo() -> int:
    """
    Sesión de prueba real end-to-end sobre Chrome vivo:
      1. Verifica NUREJ 10215380 -> confirma HABILITADO y extrae actuados reales.
      2. Verifica NUREJ 10171640 -> confirma BLOQUEADO_SIN_ENVIO (id == -999).
      3. Abre #full-width-tab-5 (PLATAFORMA), selecciona Chuquisaca (#comboDistrito),
         PLATAFORMA - SUCRE (#combotd = 18020001), escribe #email y verifica #filechooser y #bt1
         SIN disparar envío sin firma, devolviendo luego la vista limpia a #full-width-tab-0.
    """
    from playwright.sync_api import sync_playwright

    asegurar_directorios()
    inicializar_esquema_db()

    with sync_playwright() as pw:
        _browser, page = obtener_o_autenticar_pagina_sirej(pw)
        log.info(f"[PRUEBA VIVA] Conectado a pestaña autenticada: {page.url}")
        xhr_cache = {}

        def on_resp(resp):
            u = resp.url
            if "wsSirejWebNacional/webresources/distrito/" in u and resp.request.method == "POST":
                try:
                    xhr_cache[u.rstrip("/").split("/")[-1]] = resp.json()
                except Exception:
                    pass

        page.on("response", on_resp)

        # Test 1: 10215380 (HABILITADO)
        hab1, mat1 = consultar_nurej_react(page, "10215380", xhr_cache)
        log.info(f"[TEST 1 · HABILITADO] NUREJ 10215380 -> habilitado={hab1} | id={mat1.get('id')} | partes={len(xhr_cache.get('partes', []))}")
        if not hab1:
            raise RuntimeError("Fallo en Test 1: 10215380 debía resultar HABILITADO.")

        time.sleep(1.5)

        # Test 2: 10171640 (BLOQUEADO_SIN_ENVIO)
        hab2, mat2 = consultar_nurej_react(page, "10171640", xhr_cache)
        log.info(f"[TEST 2 · BLOQUEADO_SIN_ENVIO] NUREJ 10171640 -> habilitado={hab2} | id={mat2.get('id')}")
        if hab2:
            raise RuntimeError("Inesperado: 10171640 ya figura habilitado.")

        # Test 3: Selectores reales Material-UI en PLATAFORMA (#full-width-tab-5) en seco (sin pulsar #bt1)
        page.locator("#full-width-tab-5").click()
        time.sleep(1.0)
        ok_d = seleccionar_mui_option(page, "#comboDistrito", "ojsirejch.oj.gob.bo")
        time.sleep(1.4)
        ok_p = seleccionar_mui_option(page, "#combotd", "18020001")
        time.sleep(0.5)
        sirej_email = os.getenv("SIREJ_EMAIL", "drtvceo@gmail.com").strip() or "drtvceo@gmail.com"
        page.locator("#email").fill(sirej_email)
        existe_fc = page.locator("#filechooser").count() > 0
        existe_bt1 = page.locator("#bt1").count() > 0
        texto_plat = page.evaluate("() => (document.getElementById('combotd')?.innerText || '').trim()")
        log.info(
            f"[TEST 3 · PLATAFORMA MUI] Distrito={ok_d} | Plataforma={ok_p} ('{texto_plat}') | "
            f"#filechooser={existe_fc} | #bt1={existe_bt1}"
        )

        # Limpiar campo email y volver a pestaña 0 sin enviar nada
        page.locator("#email").fill("")
        page.locator("#full-width-tab-0").click()
        time.sleep(0.4)

        if not (ok_d and ok_p and existe_fc and existe_bt1):
            raise RuntimeError("Alguno de los selectores Material-UI de PLATAFORMA no respondió.")

    sincronizar_google_drive()
    log.info("✓ SESIÓN DE PRUEBA E2E SUPERADA AL 100 %.")
    return 0


def ejecutar_ciclo_autonomo(forzar: bool = False) -> int:
    from guardia_acceso_sirej import acceso_sirej_autorizado
    from playwright.sync_api import sync_playwright

    asegurar_directorios()
    inicializar_esquema_db()

    if not acceso_sirej_autorizado():
        log.info("[AUTOBLOQUEO SIREJ ACTIVO] Ciclo automático pausado: acceso a SIREJ permitido solo cuando el titular lo indique.")
        sincronizar_google_drive()
        return 0

    if not forzar and not es_horario_habil_sucre():
        log.info("Fuera de horario hábil judicial de Sucre; se sincroniza Google Drive y finaliza en reposo.")
        sincronizar_google_drive()
        return 0

    conn = sqlite3.connect(DB_PATH)
    filas = conn.execute("SELECT nurej, fuero, etiqueta, estado, hash_ultimo_actuado, fecha_apersonamiento FROM procesos").fetchall()
    conn.close()

    with sync_playwright() as pw:
        try:
            _browser, page = obtener_o_autenticar_pagina_sirej(pw)
        except Exception as exc:
            log.warning(f"Ciclo en espera (sesión Chrome no disponible): {exc}")
            sincronizar_google_drive()
            return 0

        cdp = page.context.new_cdp_session(page)
        cdp.send("Page.enable")
        xhr_cache = {}

        def on_resp(resp):
            u = resp.url
            if "wsSirejWebNacional/webresources/distrito/" in u and resp.request.method == "POST":
                try:
                    xhr_cache[u.rstrip("/").split("/")[-1]] = resp.json()
                except Exception:
                    pass

        page.on("response", on_resp)

        for nurej, fuero, etiqueta, estado, prev_hash, f_aper in filas:
            if estado == "FUERO_PENAL_EFORO_MP":
                continue

            if estado == "BLOQUEADO_SIN_ENVIO":
                candidatos = sorted(DIR_FIRMADOS.glob(f"APERSONAMIENTO_{nurej}_*.pdf"))
                if candidatos:
                    enviar_apersonamiento_firmado_autonomo(page, cdp, nurej, candidatos[0])
                    time.sleep(random.uniform(7.5, 11.0))
                continue

            if estado == "ESPERANDO_SECRETARIA":
                hab, _ = consultar_nurej_react(page, nurej, xhr_cache)
                if hab:
                    log.info(f"¡SECRETARÍA YA VINCULÓ {nurej} ({etiqueta})! Pasando a HABILITADO.")
                    conn = sqlite3.connect(DB_PATH)
                    conn.execute("UPDATE procesos SET estado='HABILITADO', ultima_revision=? WHERE nurej=?", (now_bo_iso(), nurej))
                    conn.commit()
                    conn.close()
                    estado = "HABILITADO"
                else:
                    time.sleep(random.uniform(6.0, 9.0))
                    continue

            if estado == "HABILITADO":
                hab, _ = consultar_nurej_react(page, nurej, xhr_cache)
                if not hab:
                    time.sleep(random.uniform(6.0, 9.0))
                    continue
                if click_tab_solo_lectura(page, "full-width-tab-1"):
                    tw = time.time()
                    while "seguimiento" not in xhr_cache and (time.time() - tw) < 6.0:
                        time.sleep(0.3)
                    seg = xhr_cache.get("seguimiento") or []
                    nuevo_hash = sha256_bytes(json.dumps(seg, ensure_ascii=False, sort_keys=True).encode("utf-8"))
                    if nuevo_hash != prev_hash and seg:
                        case_folder = DIR_ACTUALIZADOS / fuero / f"{nurej}_{etiqueta}"
                        case_folder.mkdir(parents=True, exist_ok=True)
                        (case_folder / f"03_{nurej}_ACTUADOS_VIVO.pdf").write_bytes(cdp_pdf_oficio(cdp))
                        (case_folder / f"seguimiento_{nurej}.json").write_text(json.dumps(seg, indent=2, ensure_ascii=False), encoding="utf-8")
                        conn = sqlite3.connect(DB_PATH)
                        conn.execute(
                            "UPDATE procesos SET hash_ultimo_actuado=?, ultima_revision=? WHERE nurej=?",
                            (nuevo_hash, now_bo_iso(), nurej),
                        )
                        conn.commit()
                        conn.close()
                        log.info(f"✓ Nuevo movimiento detectado y descargado en {nurej} ({etiqueta}).")
                click_tab_solo_lectura(page, "full-width-tab-0")
                time.sleep(random.uniform(7.5, 11.0))

    sincronizar_google_drive()
    return 0


def main() -> int:
    ap = argparse.ArgumentParser(description="Agente Autónomo SIREJ React — Consorcio Eleusis & Despacho Sucre")
    ap.add_argument("--init-db", action="store_true", help="Inicializa y normaliza estados en cerebro_sirej.db")
    ap.add_argument("--prueba", action="store_true", help="Ejecuta sesión de prueba real E2E en Chrome vivo")
    ap.add_argument("--ciclo", action="store_true", help="Ejecuta un ciclo autónomo completo + sync Google Drive")
    ap.add_argument("--forzar", action="store_true", help="Ejecuta el ciclo incluso fuera de horario hábil")
    ap.add_argument("--autorizado", action="store_true", help="Autoriza expresamente esta ejecución puntual en SIREJ")
    ap.add_argument("--sync-drive", action="store_true", help="Sincroniza de inmediato con Google Drive local")
    args = ap.parse_args()

    if args.init_db:
        inicializar_esquema_db()
        sincronizar_google_drive()
        return 0
    if args.prueba:
        return ejecutar_prueba_en_vivo()
    if args.sync_drive:
        inicializar_esquema_db()
        return 0 if sincronizar_google_drive() else 1
    return ejecutar_ciclo_autonomo(forzar=args.forzar)


if __name__ == "__main__":
    raise SystemExit(main())
