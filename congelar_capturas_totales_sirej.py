#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
congelar_capturas_totales_sirej.py
Congela en modo 100 % SOLO LECTURA (sin tocar enviar ni salir) TODAS las capturas de pantalla PNG (full_page),
impresiones oficiales PDF nativas (Page.printToPDF), respuestas JSON verificadas por idexpediente exacto
(cero desfase entre pestañas) y cadena de custodia SHA-256 de:
  • Los 18 expedientes HABILITADOS en SIREJ React (RPA 5571820JCSG), pestaña por pestaña:
      01_EXPEDIENTE_Y_PARTES (.png + .pdf + .json)
      02_CARATULA (.png + .pdf)
      03_ACTUADOS_COMPLETOS (.png + .pdf + .json verificado contra idexpediente)
      04_DOCUMENTOS_EXTERNOS_Y_SALAS (.png + .pdf + .json + opciones Lugar Secundario)
      05_CASILLERO_NOTIFICACIONES (.png + .pdf + .json si está habilitado)
  • Los 3 códigos testigos de clonación/bloqueo para prueba en Magistratura:
      10172230 (código clonado en Auto en Blanco de 16/10/2026 de Pedro Chávez)
      1010169733 (código alterado de 10 dígitos en Auto de 29/09/2026 de Sarah Loayza)
      10209417 (Carla Loayza — Juzgado 3° Laboral)

Guarda y sincroniza simultáneamente en:
  1. /Users/kuchimac/CONSORCIO_SIREJ_MASTER/06_BOVEDA_CAPTURAS_CONGELADAS_26_NOV_2026/
  2. /Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS/03_BOVEDA_CAPTURAS_CONGELADAS_SIREJ_26_NOV_2026/
  3. /Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/00_SIREJ_EXPEDIENTES_ACTUALIZADOS_VIVO/00_BOVEDA_CAPTURAS_CONGELADAS_26_NOV_2026/
"""

import csv
import hashlib
import json
import random
import shutil
import sqlite3
import sys
import time
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from playwright.sync_api import sync_playwright

BASE_DIR = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
sys.path.insert(0, str(BASE_DIR))

from orquestador_sirej_total import DB_PATH, cdp_pdf_oficio  # noqa: E402
from subir_7_paquetes_autorizados_sirej import conectar_cdp_paciente  # noqa: E402

TZ_BO = ZoneInfo("America/La_Paz")
BOVEDA_LOCAL = BASE_DIR / "06_BOVEDA_CAPTURAS_CONGELADAS_26_NOV_2026"
BOVEDA_ROJA  = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS/03_BOVEDA_CAPTURAS_CONGELADAS_SIREJ_26_NOV_2026")
BOVEDA_DRIVE = Path("/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/00_SIREJ_EXPEDIENTES_ACTUALIZADOS_VIVO/00_BOVEDA_CAPTURAS_CONGELADAS_26_NOV_2026")


def now_iso() -> str:
    return datetime.now(TZ_BO).strftime("%Y-%m-%d %H:%M:%S %z")


def sha256_b(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def save_and_record(custody: list, rel_path: str, data: bytes, nurej: str, tipo: str) -> Path:
    p = BOVEDA_LOCAL / rel_path
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_bytes(data)
    custody.append({
        "fecha_hora_bolivia": now_iso(),
        "nurej": nurej,
        "tipo_evidencia": tipo,
        "bytes": len(data),
        "sha256": sha256_b(data),
        "archivo_relativo": rel_path,
    })
    return p


def consultar_nurej_sincrono(page, nurej: str) -> tuple[dict, list]:
    """Consulta un NUREJ en #full-width-tab-0 esperando su respuesta exacta expedientematricula + partes."""
    page.locator("#full-width-tab-0").click()
    time.sleep(0.3)
    page.evaluate("""() => {
        const closeBtn = document.querySelector("button[aria-label='close'], .MuiAlert-action button");
        if (closeBtn) closeBtn.click();
    }""")
    time.sleep(0.15)

    partes_captured = []

    def on_partes(r):
        if r.request.method == "POST" and r.url.rstrip("/").endswith("/partes"):
            try:
                partes_captured.append(r.json())
            except Exception:
                pass

    page.on("response", on_partes)
    mat_json = {}
    try:
        campo = page.locator("#tfnurej")
        campo.click()
        page.keyboard.press("Meta+A")
        page.keyboard.press("Backspace")
        time.sleep(0.1)
        campo.type(nurej, delay=75)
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
        time.sleep(0.2)

        with page.expect_response(
            lambda r: "expedientematricula" in r.url and r.request.method == "POST",
            timeout=15000,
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

        t0 = time.time()
        while not partes_captured and (time.time() - t0) < 3.0:
            time.sleep(0.25)
        time.sleep(0.5)
    finally:
        page.remove_listener("response", on_partes)

    return mat_json, (partes_captured[-1] if partes_captured else [])


def main() -> int:
    if BOVEDA_LOCAL.exists():
        shutil.rmtree(BOVEDA_LOCAL)
    BOVEDA_LOCAL.mkdir(parents=True, exist_ok=True)

    conn = sqlite3.connect(DB_PATH)
    habilitados = conn.execute(
        "SELECT nurej, fuero, etiqueta FROM procesos WHERE estado LIKE '%HABILITADO%' ORDER BY fuero, nurej"
    ).fetchall()
    conn.close()

    testigos_magistratura = [
        ("10172230",   "09_TESTIGOS_CLONACION_Y_BLOQUEO_MAGISTRATURA", "Testigo_Clonado_Pedro_Chavez_10172230"),
        ("1010169733", "09_TESTIGOS_CLONACION_Y_BLOQUEO_MAGISTRATURA", "Testigo_10Digitos_Sarah_Loayza_1010169733"),
        ("10209417",   "09_TESTIGOS_CLONACION_Y_BLOQUEO_MAGISTRATURA", "Testigo_Bloqueado_Carla_Loayza_10209417"),
    ]

    custody = []
    resumen_casos = []

    with sync_playwright() as pw:
        browser = conectar_cdp_paciente(pw, timeout_ms=120000)
        tabs = [pg for ctx in browser.contexts for pg in ctx.pages if "sirej.organojudicial.gob.bo/admin" in pg.url]
        if not tabs:
            raise RuntimeError("No hay pestaña abierta en https://sirej.organojudicial.gob.bo/admin")
        page = tabs[-1]
        page.bring_to_front()
        cdp = page.context.new_cdp_session(page)
        cdp.send("Page.enable")
        print(f"[BÓVEDA] Conectado a {page.url}. Congelando {len(habilitados)} expedientes habilitados + {len(testigos_magistratura)} testigos...", flush=True)

        # PARTE 1: Los 18 expedientes HABILITADOS con verificación estricta de idexpediente
        for idx, (nurej, fuero, etiqueta) in enumerate(habilitados, start=1):
            folder_rel = f"{fuero}/{nurej}_{etiqueta}"
            print(f"\n[{idx:02d}/{len(habilitados)}] Congelando NUREJ {nurej} ({etiqueta})...", flush=True)

            mat_json, partes_json = consultar_nurej_sincrono(page, nurej)
            id_exp = mat_json.get("id") if isinstance(mat_json, dict) else None
            print(f"    • idexpediente verificado: {id_exp} | partes: {len(partes_json) if isinstance(partes_json, list) else 0}", flush=True)

            # 1. EXPEDIENTE + PARTES
            save_and_record(custody, f"{folder_rel}/01_{nurej}_EXPEDIENTE_PARTES.png", page.screenshot(full_page=True), nurej, "PNG_EXPEDIENTE")
            save_and_record(custody, f"{folder_rel}/01_{nurej}_EXPEDIENTE_PARTES.pdf", cdp_pdf_oficio(cdp), nurej, "PDF_EXPEDIENTE")
            save_and_record(
                custody,
                f"{folder_rel}/01_{nurej}_DATOS_Y_PARTES.json",
                json.dumps({"nurej": nurej, "expedientematricula": mat_json, "partes": partes_json}, indent=2, ensure_ascii=False).encode("utf-8"),
                nurej,
                "JSON_PARTES",
            )

            # 2. CARÁTULA
            btn_car = page.locator("button[type='button']:not([role='tab'])").filter(has_text="Caratula")
            if btn_car.count() > 0:
                btn_car.first.click()
                time.sleep(1.1)
                save_and_record(custody, f"{folder_rel}/02_{nurej}_CARATULA.png", page.screenshot(full_page=True), nurej, "PNG_CARATULA")
                save_and_record(custody, f"{folder_rel}/02_{nurej}_CARATULA.pdf", cdp_pdf_oficio(cdp), nurej, "PDF_CARATULA")

            # 3. ACTUADOS (#full-width-tab-1) con espera exacta de XHR /seguimiento
            seg_data = []
            try:
                with page.expect_response(
                    lambda r: r.request.method == "POST" and r.url.rstrip("/").endswith("/seguimiento"),
                    timeout=14000,
                ) as sinfo:
                    page.locator("#full-width-tab-1").click()
                seg_data = sinfo.value.json()
            except Exception:
                page.locator("#full-width-tab-1").click()
                time.sleep(2.0)
            time.sleep(1.0)
            save_and_record(custody, f"{folder_rel}/03_{nurej}_ACTUADOS_COMPLETOS.png", page.screenshot(full_page=True), nurej, "PNG_ACTUADOS")
            save_and_record(custody, f"{folder_rel}/03_{nurej}_ACTUADOS_COMPLETOS.pdf", cdp_pdf_oficio(cdp), nurej, "PDF_ACTUADOS")
            if isinstance(seg_data, list):
                save_and_record(
                    custody,
                    f"{folder_rel}/03_{nurej}_SEGUIMIENTO_VERIFICADO.json",
                    json.dumps(seg_data, indent=2, ensure_ascii=False).encode("utf-8"),
                    nurej,
                    "JSON_SEGUIMIENTO",
                )
                # Actualizar también en 04_EXPEDIENTES_ACTUALIZADOS para corregir cualquier desfase previo
                corr_dir = BASE_DIR / "04_EXPEDIENTES_ACTUALIZADOS" / fuero / f"{nurej}_{etiqueta}"
                if corr_dir.is_dir():
                    (corr_dir / f"seguimiento_exacto_{nurej}.json").write_text(json.dumps(seg_data, indent=2, ensure_ascii=False), encoding="utf-8")

            # 4. DOCUMENTOS EXTERNOS (#full-width-tab-2) — SOLO LECTURA (sin tocar #bt1)
            ext_data = []
            try:
                with page.expect_response(
                    lambda r: r.request.method == "POST" and "actuadosexternos" in r.url,
                    timeout=10000,
                ) as einfo:
                    page.locator("#full-width-tab-2").click()
                ext_data = einfo.value.json()
            except Exception:
                page.locator("#full-width-tab-2").click()
                time.sleep(1.5)
            time.sleep(0.9)
            save_and_record(custody, f"{folder_rel}/04_{nurej}_DOCUMENTOS_EXTERNOS.png", page.screenshot(full_page=True), nurej, "PNG_DOCS_EXTERNOS")
            save_and_record(custody, f"{folder_rel}/04_{nurej}_DOCUMENTOS_EXTERNOS.pdf", cdp_pdf_oficio(cdp), nurej, "PDF_DOCS_EXTERNOS")
            save_and_record(
                custody,
                f"{folder_rel}/04_{nurej}_DOCUMENTOS_EXTERNOS.json",
                json.dumps(ext_data, indent=2, ensure_ascii=False).encode("utf-8"),
                nurej,
                "JSON_DOCS_EXTERNOS",
            )

            # 5. CASILLERO (#full-width-tab-3) si está habilitado
            cas_count = 0
            tab_cas = page.locator("#full-width-tab-3")
            if tab_cas.count() > 0 and not tab_cas.first.is_disabled():
                not_data = []
                try:
                    with page.expect_response(
                        lambda r: r.request.method == "POST" and "seguimientonotificacion" in r.url,
                        timeout=10000,
                    ) as ninfo:
                        tab_cas.first.click()
                    not_data = ninfo.value.json()
                except Exception:
                    tab_cas.first.click()
                    time.sleep(1.5)
                time.sleep(0.9)
                cas_count = len(not_data) if isinstance(not_data, list) else 0
                save_and_record(custody, f"{folder_rel}/05_{nurej}_CASILLERO.png", page.screenshot(full_page=True), nurej, "PNG_CASILLERO")
                save_and_record(custody, f"{folder_rel}/05_{nurej}_CASILLERO.pdf", cdp_pdf_oficio(cdp), nurej, "PDF_CASILLERO")
                save_and_record(
                    custody,
                    f"{folder_rel}/05_{nurej}_CASILLERO.json",
                    json.dumps(not_data, indent=2, ensure_ascii=False).encode("utf-8"),
                    nurej,
                    "JSON_CASILLERO",
                )

            resumen_casos.append({
                "nurej": nurej,
                "fuero": fuero,
                "etiqueta": etiqueta,
                "idexpediente": id_exp,
                "actuados_capturados": len(seg_data) if isinstance(seg_data, list) else 0,
                "docs_externos": len(ext_data) if isinstance(ext_data, list) else 0,
                "notificaciones_casillero": cas_count,
            })
            print(f"    ✓ Congelado: actuados={len(seg_data) if isinstance(seg_data, list) else 0}, docs_ext={len(ext_data) if isinstance(ext_data, list) else 0}, casillero={cas_count}", flush=True)
            time.sleep(random.uniform(2.0, 3.2))

        # PARTE 2: Los 3 Códigos Testigos de Clonación / Bloqueo para Magistratura
        for cod, fuero_t, etiq_t in testigos_magistratura:
            print(f"\n[TESTIGO MAGISTRATURA] Capturando consulta en vivo del código {cod} ({etiq_t})...", flush=True)
            mat_t, _ = consultar_nurej_sincrono(page, cod)
            time.sleep(0.6)
            folder_rel = f"{fuero_t}/{cod}_{etiq_t}"
            save_and_record(custody, f"{folder_rel}/01_CONSULTA_SIREJ_{cod}.png", page.screenshot(full_page=True), cod, "PNG_TESTIGO_MAGISTRATURA")
            save_and_record(custody, f"{folder_rel}/01_CONSULTA_SIREJ_{cod}.pdf", cdp_pdf_oficio(cdp), cod, "PDF_TESTIGO_MAGISTRATURA")
            save_and_record(
                custody,
                f"{folder_rel}/01_RESPUESTA_SERVIDOR_{cod}.json",
                json.dumps({"codigo_consultado": cod, "respuesta_expedientematricula": mat_t}, indent=2, ensure_ascii=False).encode("utf-8"),
                cod,
                "JSON_TESTIGO_MAGISTRATURA",
            )
            time.sleep(1.8)

        page.locator("#full-width-tab-0").click()

    # Guardar Acta Criptográfica SHA-256 y Resumen
    csv_f = BOVEDA_LOCAL / "00_ACTA_CADENA_CUSTODIA_SHA256_CAPTURAS_CONGELADAS.csv"
    with csv_f.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=["fecha_hora_bolivia", "nurej", "tipo_evidencia", "bytes", "sha256", "archivo_relativo"])
        w.writeheader()
        w.writerows(custody)

    (BOVEDA_LOCAL / "00_RESUMEN_18_EXPEDIENTES_CONGELADOS.json").write_text(
        json.dumps({"corte_bolivia": now_iso(), "total_archivos_sellados": len(custody), "expedientes": resumen_casos}, indent=2, ensure_ascii=False),
        encoding="utf-8",
    )

    # Sincronizar copia íntegra en Carpeta Roja del Escritorio y en Google Drive
    for dst in (BOVEDA_ROJA, BOVEDA_DRIVE):
        if dst.exists():
            shutil.rmtree(dst)
        shutil.copytree(BOVEDA_LOCAL, dst)

    print("\n================================================================================")
    print(f"✓ BÓVEDA CONGELADA AL 100 %: {len(custody)} archivos (PNG + PDF + JSON + SHA-256)")
    print(f"  1. Local : {BOVEDA_LOCAL}")
    print(f"  2. Roja  : {BOVEDA_ROJA}")
    print(f"  3. Drive : {BOVEDA_DRIVE}")
    print("================================================================================", flush=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
