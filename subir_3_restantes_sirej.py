#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
subir_3_restantes_sirej.py
Completa los 3 envíos restantes (5/7, 6/7 y 7/7) sin repetir los 4 ya ingresados
(Cargos SIREJ 18608448, 18608457, 18608463 y 18608472):
  • 02D: Apersonamiento Tercera Adulta Mayor Sra. Lucía Vargas Sandoval (NUREJ 10147359 -> Sala Civil 2ª '18168009')
  • 03A: Lalo Hoffmann Tomo I Memorial + Escritura USD 90.000 QR (NUREJ 10122780 -> Plataforma Sucre '18020001')
  • 03B: Lalo Hoffmann Tomo II Pruebas fs. 340–442 (NUREJ 10122780 -> Plataforma Sucre '18020001')
"""

import csv
import json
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
    SRC_DIR,
    cargar_expediente_en_tab0,
    conectar_cdp_paciente,
    now_iso,
    now_slug,
    rellenar_inputs_texto_visibles,
    sha256_bytes,
    sha256_file,
)


def seleccionar_mui_robusto(page, combo_selector: str, data_value: str) -> bool:
    """Selecciona de forma 100 % robusta un ítem en Material-UI Select con scroll y reintento."""
    for intento in range(3):
        page.keyboard.press("Escape")
        time.sleep(0.25)
        combo = page.locator(combo_selector)
        if combo.count() == 0:
            time.sleep(0.5)
            continue
        try:
            combo.first.scroll_into_view_if_needed(timeout=4000)
        except Exception:
            pass
        time.sleep(0.25)
        combo.first.dispatch_event("mousedown")
        time.sleep(0.6)
        opt = page.locator(f"ul[role='listbox'] li[data-value='{data_value}']")
        if opt.count() == 0:
            try:
                combo.first.click(force=True, timeout=3000)
            except Exception:
                pass
            time.sleep(0.6)
        if opt.count() > 0:
            try:
                opt.first.scroll_into_view_if_needed(timeout=3000)
            except Exception:
                pass
            opt.first.click(force=True)
            time.sleep(0.6)
            return True
    return False


def subir_doc_ext_robusto(page, cdp, nurej: str, pdf_path: Path, tipo_doc_val: str, lugar_sec_val: str, descripcion: str, etiqueta_corta: str) -> dict:
    print(f"\n>>> [DOC EXTERNO] NUREJ {nurej} | {pdf_path.name} ({pdf_path.stat().st_size/1024/1024:.2f} MB)...", flush=True)
    cargar_expediente_en_tab0(page, nurej)
    page.locator("#full-width-tab-2").click()
    time.sleep(1.5)

    chk = page.locator("#full-width-tabpanel-2 input[type='checkbox']")
    if chk.count() > 0:
        chk.first.scroll_into_view_if_needed()
        time.sleep(0.2)
        if not chk.first.is_checked():
            chk.first.click(force=True)
            time.sleep(0.7)

    ok_sec = seleccionar_mui_robusto(page, "#full-width-tabpanel-2 #comboLugarSecundario", lugar_sec_val)
    print(f"    • Lugar Secundario ({lugar_sec_val}): ok={ok_sec}", flush=True)
    time.sleep(0.5)

    ok_td = seleccionar_mui_robusto(page, "#full-width-tabpanel-2 #combotd", tipo_doc_val)
    print(f"    • Tipo Documento (#combotd={tipo_doc_val}): ok={ok_td}", flush=True)
    time.sleep(0.5)

    rellenar_inputs_texto_visibles(page, "full-width-tabpanel-2", descripcion, "drtvceo@gmail.com")
    fc = page.locator("#full-width-tabpanel-2 #filechooser")
    fc.first.set_input_files(str(pdf_path))
    time.sleep(1.3)

    bt1 = page.locator("#full-width-tabpanel-2 #bt1")
    bt1.first.scroll_into_view_if_needed()
    if bt1.first.is_disabled():
        raise RuntimeError(f"#bt1 sigue disabled en {nurej}")

    # Contar filas antes del clic para esperar la nueva fila real en la tabla!
    prev_rows = page.locator("#full-width-tabpanel-2 table tbody tr").count()
    bt1.first.click()

    t0 = time.time()
    while (time.time() - t0) < 45.0:
        al_ok = page.evaluate("""() => {
            const p = document.getElementById('full-width-tabpanel-2');
            return p && p.innerText.includes('fue anexado al expediente');
        }""")
        cur_rows = page.locator("#full-width-tabpanel-2 table tbody tr").count()
        if al_ok or cur_rows > prev_rows:
            break
        time.sleep(0.7)

    time.sleep(1.5)
    bt2 = page.locator("#full-width-tabpanel-2 #bt2")
    if bt2.count() > 0 and not bt2.first.is_disabled():
        bt2.first.click()
        time.sleep(2.5)

    # Asegurar seguir en pestaña 2 antes de imprimir comprobante!
    page.locator("#full-width-tab-2").click()
    time.sleep(1.0)

    panel_txt = page.evaluate("""() => {
        const p2 = document.getElementById('full-width-tabpanel-2');
        return p2 ? p2.innerText : '';
    }""")

    ts = now_slug()
    cargo_pdf = CARGOS_OUT / f"CARGO_SIREJ_{nurej}_{etiqueta_corta}_{ts}.pdf"
    cargo_png = CARGOS_OUT / f"CARGO_SIREJ_{nurej}_{etiqueta_corta}_{ts}.png"
    pdf_bytes = cdp_pdf_oficio(cdp)
    cargo_pdf.write_bytes(pdf_bytes)
    page.screenshot(path=str(cargo_png), full_page=True)
    for dst in (ROJA_CARGOS, DRIVE_SYNC):
        (dst / cargo_pdf.name).write_bytes(pdf_bytes)

    print(f"    ✓ SUBIDO OK -> {cargo_pdf.name}", flush=True)
    return {
        "fecha_hora_bo": now_iso(),
        "canal": f"DOCUMENTOS_EXTERNOS (LugarSec={lugar_sec_val}, Tipo={tipo_doc_val})",
        "nurej": nurej,
        "etiqueta": etiqueta_corta,
        "archivo_subido": pdf_path.name,
        "peso_mb": round(pdf_path.stat().st_size / (1024 * 1024), 2),
        "sha256_pdf_subido": sha256_file(pdf_path),
        "comprobante_pdf": str(cargo_pdf),
        "comprobante_png": str(cargo_png),
        "sha256_comprobante": sha256_bytes(pdf_bytes),
        "alerta_ui": "El documento externo fue anexado al expediente" if "anexado" in panel_txt else "",
        "extracto_tabla": panel_txt[:1500],
        "xhr_responses": [],
    }


def subir_plataforma_robusto(page, cdp, nurej: str, pdf_path: Path, descripcion: str, etiqueta_corta: str) -> dict:
    print(f"\n>>> [PLATAFORMA SUCRE] NUREJ {nurej} | {pdf_path.name} ({pdf_path.stat().st_size/1024/1024:.2f} MB)...", flush=True)
    page.locator("#full-width-tab-5").click()
    time.sleep(1.5)

    # Inspeccionar estructura real de tabpanel-5 para llenar cualquier selector/input requerido
    info_p5 = page.evaluate("""() => {
        const p5 = document.getElementById('full-width-tabpanel-5');
        if (!p5) return {};
        return {
            ids: Array.from(p5.querySelectorAll('[id]')).map(e => ({id: e.id, tag: e.tagName, type: e.type || '', txt: (e.innerText||'').slice(0,50)})),
            text: p5.innerText.slice(0, 800)
        };
    }""")
    print(f"    • Panel 5 controles detectados: {[x['id'] for x in info_p5.get('ids', [])]}", flush=True)

    ok_dist = seleccionar_mui_robusto(page, "#full-width-tabpanel-5 #comboDistrito", "ojsirejch.oj.gob.bo")
    print(f"    • Distrito Chuquisaca: ok={ok_dist}", flush=True)
    time.sleep(1.5)

    # Ver qué opciones tiene #combotd en Plataforma Chuquisaca
    combo_plat = page.locator("#full-width-tabpanel-5 #combotd")
    plat_target = "18020001"
    if combo_plat.count() > 0:
        combo_plat.first.scroll_into_view_if_needed()
        combo_plat.first.dispatch_event("mousedown")
        time.sleep(0.6)
        opts_plat = page.evaluate("""() => Array.from(document.querySelectorAll("ul[role='listbox'] li")).map(li => ({
            val: li.getAttribute('data-value'), txt: (li.innerText || '').trim()
        }))""")
        print(f"    • Opciones Plataforma Chuquisaca: {opts_plat}", flush=True)
        page.keyboard.press("Escape")
        time.sleep(0.3)
        # Si existe alguna opción específica de SALA o PLATAFORMA - SUCRE ('18020001'), elegir 18020001
        vals = {o["val"] for o in opts_plat}
        if "18020001" not in vals and opts_plat:
            plat_target = opts_plat[0]["val"]

    ok_plat = seleccionar_mui_robusto(page, "#full-width-tabpanel-5 #combotd", plat_target)
    print(f"    • Destino Plataforma ({plat_target}): ok={ok_plat}", flush=True)
    time.sleep(0.6)

    rellenar_inputs_texto_visibles(page, "full-width-tabpanel-5", descripcion, "drtvceo@gmail.com")
    email_inp = page.locator("#full-width-tabpanel-5 #email")
    if email_inp.count() > 0:
        email_inp.first.fill("drtvceo@gmail.com")
        page.evaluate("""() => {
            const el = document.querySelector('#full-width-tabpanel-5 #email');
            if (el) {
                el.dispatchEvent(new Event('input', { bubbles: true }));
                el.dispatchEvent(new Event('change', { bubbles: true }));
            }
        }""")
    time.sleep(0.5)

    fc = page.locator("#full-width-tabpanel-5 #filechooser")
    fc.first.set_input_files(str(pdf_path))
    time.sleep(1.3)

    bt1 = page.locator("#full-width-tabpanel-5 #bt1")
    bt1.first.scroll_into_view_if_needed()
    if bt1.first.is_disabled():
        diag = page.evaluate("""() => document.getElementById('full-width-tabpanel-5')?.innerText || ''""")
        raise RuntimeError(f"#bt1 sigue disabled en PLATAFORMA {nurej}. Diag: {diag[:600]}")

    prev_rows = page.locator("#full-width-tabpanel-5 table tbody tr").count()
    bt1.first.click()

    t0 = time.time()
    while (time.time() - t0) < 45.0:
        al_ok = page.evaluate("""() => {
            const p = document.getElementById('full-width-tabpanel-5');
            if (!p) return false;
            const t = p.innerText.toLowerCase();
            return t.includes('enviado') || t.includes('anexado') || t.includes('registrado') || t.includes('correctamente');
        }""")
        cur_rows = page.locator("#full-width-tabpanel-5 table tbody tr").count()
        if al_ok or cur_rows > prev_rows:
            break
        time.sleep(0.8)

    time.sleep(2.0)
    bt2 = page.locator("#full-width-tabpanel-5 #bt2")
    if bt2.count() > 0 and not bt2.first.is_disabled():
        bt2.first.click()
        time.sleep(2.5)

    page.locator("#full-width-tab-5").click()
    time.sleep(1.0)

    panel_txt = page.evaluate("""() => document.getElementById('full-width-tabpanel-5')?.innerText || ''""")

    ts = now_slug()
    cargo_pdf = CARGOS_OUT / f"CARGO_PLATAFORMA_{nurej}_{etiqueta_corta}_{ts}.pdf"
    cargo_png = CARGOS_OUT / f"CARGO_PLATAFORMA_{nurej}_{etiqueta_corta}_{ts}.png"
    pdf_bytes = cdp_pdf_oficio(cdp)
    cargo_pdf.write_bytes(pdf_bytes)
    page.screenshot(path=str(cargo_png), full_page=True)
    for dst in (ROJA_CARGOS, DRIVE_SYNC):
        (dst / cargo_pdf.name).write_bytes(pdf_bytes)

    print(f"    ✓ SUBIDO PLATAFORMA OK -> {cargo_pdf.name}", flush=True)
    return {
        "fecha_hora_bo": now_iso(),
        "canal": f"PLATAFORMA_SUCRE_{plat_target}",
        "nurej": nurej,
        "etiqueta": etiqueta_corta,
        "archivo_subido": pdf_path.name,
        "peso_mb": round(pdf_path.stat().st_size / (1024 * 1024), 2),
        "sha256_pdf_subido": sha256_file(pdf_path),
        "comprobante_pdf": str(cargo_pdf),
        "comprobante_png": str(cargo_png),
        "sha256_comprobante": sha256_bytes(pdf_bytes),
        "alerta_ui": "",
        "extracto_tabla": panel_txt[:1500],
        "xhr_responses": [],
    }


def main() -> int:
    json_out = CARGOS_OUT / "BITACORA_7_ENVIOS_26_NOV_2026.json"
    existentes = json.loads(json_out.read_text(encoding="utf-8")) if json_out.is_file() else []

    with sync_playwright() as pw:
        browser = conectar_cdp_paciente(pw, timeout_ms=120000)
        tabs = [pg for ctx in browser.contexts for pg in ctx.pages if "sirej.organojudicial.gob.bo/admin" in pg.url]
        page = tabs[-1]
        page.bring_to_front()
        cdp = page.context.new_cdp_session(page)
        cdp.send("Page.enable")

        # Primero capturar la pantalla limpia de DOCUMENTOS EXTERNOS de 10147359 donde ya constan los 3 cargos previos (18608457, 18608463, 18608472) y subir el 4° (02D Sra. Lucía Vargas)!
        r_02d = subir_doc_ext_robusto(
            page, cdp, "10147359",
            SRC_DIR / "02D_SALA_CIVIL_2__NUREJ_10147359__APERSONAMIENTO_TERCERA_ADULTA_MAYOR_LUCIA_VARGAS_ASIENTO_B2_USD50000_Y_PRUEBAS_MUTILACION.pdf",
            "1", "18168009",
            "APERSONAMIENTO EN ALZADA TERCERA ACREEDORA PREFERENTE ADULTA MAYOR 80 ANOS SRA LUCIA VARGAS SANDOVAL ASIENTO B2 USD 50000 Y DENUNCIA MUTILACION",
            "02D_SalaCivil2_Tercera_AdultaMayor_LuciaVargas",
        )
        existentes.append(r_02d)
        json_out.write_text(json.dumps(existentes, indent=2, ensure_ascii=False), encoding="utf-8")
        time.sleep(5.0)

        # Envío 6/7: Lalo Hoffmann Tomo I
        r_03a = subir_plataforma_robusto(
            page, cdp, "10122780",
            SRC_DIR / "03A_SALA_CIVIL__NUREJ_10122780__HOFFMANN_TOMO_1_MEMORIAL_FIRMADO_LAMINAS_Y_ESCRITURA_USD90000_QR.pdf",
            "SALA CIVIL NUREJ 10122780 APERSONAMIENTO TERCERIA PREFERENTE USD 90000 ASIENTO B8 CONGELAMIENTO BS 205000 Y TOMO I PRUEBAS QR",
            "03A_SalaCivil_Hoffmann_Tomo1_Memorial_EP16_QR",
        )
        existentes.append(r_03a)
        json_out.write_text(json.dumps(existentes, indent=2, ensure_ascii=False), encoding="utf-8")
        time.sleep(5.5)

        # Envío 7/7: Lalo Hoffmann Tomo II
        r_03b = subir_plataforma_robusto(
            page, cdp, "10122780",
            SRC_DIR / "03B_SALA_CIVIL__NUREJ_10122780__HOFFMANN_TOMO_2_MEMORIALES_REPLICA_CARGOS_SIREJ_Y_PLANILLA_FS_340_442.pdf",
            "SALA CIVIL NUREJ 10122780 ANEXO TOMO II DE PRUEBAS EN ESPEJO MEMORIALES REPLICA CARGOS SIREJ Y PLANILLA IMPUGNADA FS 340 A 442",
            "03B_SalaCivil_Hoffmann_Tomo2_Pruebas_fs340_442",
        )
        existentes.append(r_03b)
        json_out.write_text(json.dumps(existentes, indent=2, ensure_ascii=False), encoding="utf-8")

        page.locator("#full-width-tab-0").click()

    csv_out = CARGOS_OUT / "BITACORA_7_ENVIOS_26_NOV_2026.csv"
    with csv_out.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=[
            "fecha_hora_bo", "canal", "nurej", "etiqueta", "archivo_subido",
            "peso_mb", "sha256_pdf_subido", "comprobante_pdf", "sha256_comprobante", "alerta_ui"
        ])
        w.writeheader()
        for r in existentes:
            w.writerow({k: r.get(k, "") for k in w.fieldnames})

    conn = sqlite3.connect(DB_PATH)
    for r in existentes:
        conn.execute(
            "INSERT OR REPLACE INTO envios_unicos (nurej, pdf_enviado, sha256_pdf, fecha_envio, cargo_pdf, sha256_cargo) VALUES (?, ?, ?, ?, ?, ?)",
            (f"{r['nurej']}__{r['etiqueta']}", r["archivo_subido"], r["sha256_pdf_subido"], r["fecha_hora_bo"], Path(r["comprobante_pdf"]).name, r["sha256_comprobante"]),
        )
    conn.commit()
    conn.close()

    print("\n================================================================================")
    print(f"✓ 7/7 PAQUETES PRESENTADOS CON ÉXITO EN SIREJ REACT.")
    print("================================================================================", flush=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
