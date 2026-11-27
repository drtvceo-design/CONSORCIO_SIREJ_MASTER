#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import argparse
import base64
import hashlib
import logging
import os
import random
import re
import sqlite3
import time
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from dotenv import load_dotenv
from playwright.sync_api import sync_playwright

ZONA_BO = ZoneInfo("America/La_Paz")
BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
CHROME_PERFIL = Path("/Users/kuchimac/sirej_chrome_perfil_fijo")
DB_PATH = BASE / "cerebro_sirej.db"
MEMORIA_VIVA = BASE / "MEMORIA_ESTADO_ACTUAL.md"
DIR_FIRMADOS = BASE / "02_FIRMADOS_LISTOS"
DIR_CARGOS = BASE / "03_CARGOS_ENVIADOS"
DIR_EXP = BASE / "04_EXPEDIENTES_SIREJ"
LOG_PATH = BASE / "logs" / "gestor_sirej.log"

LOG_PATH.parent.mkdir(parents=True, exist_ok=True)
DIR_FIRMADOS.mkdir(parents=True, exist_ok=True)
DIR_CARGOS.mkdir(parents=True, exist_ok=True)
DIR_EXP.mkdir(parents=True, exist_ok=True)

load_dotenv(BASE / ".env")
SIREJ_URL = os.getenv("SIREJ_URL", "https://sirej.organojudicial.gob.bo/admin")
SIREJ_USER = os.getenv("SIREJ_USER", "").strip()
SIREJ_PASS = os.getenv("SIREJ_PASS", "").strip()
ENVIO_AUTONOMO = os.getenv("MODO_ENVIO_AUTONOMO", "true").lower() == "true"

PALABRAS_PROPIAS = (
    "TAPIA", "VASER", "MEDRANO", "CASA RED", "CASARED", "CENTENIAL",
    "ELEUSIS", "PANACEA", "BONGO", "BOMGO", "SALAR", "VARGAS SANDOVAL", "HOFFMANN"
)
NO_APERSONAR = {"1010169733", "10172230", "102200842"}

PROCESOS = [
    ("10147359", "01_CIVIL", "Ganadero_Principal_J7"),
    ("10151264", "01_CIVIL", "Ganadero_Segundo_Tarjetas_J14"),
    ("10137920", "01_CIVIL", "BISA_J14"),
    ("10137921", "01_CIVIL", "BISA_J11"),
    ("10172582", "01_CIVIL", "Lisandro_Raiz_J14"),
    ("10172582-1", "01_CIVIL", "Lisandro_Sub_J14"),
    ("10191502-2", "01_CIVIL", "Valentina_Gonzales_Principal_J7"),
    ("10191502", "01_CIVIL", "Valentina_Gonzales_Raiz_J7"),
    ("10191502-1", "01_CIVIL", "Valentina_Gonzales_Cautelar_J7"),
    ("10122780", "01_CIVIL", "Lalo_Hoffmann_J14"),
    ("1070782", "01_CIVIL", "Casa_Pokonas_J8"),
    ("10171640", "01_CIVIL", "Franklin_Rojas_J8"),
    ("10171639", "01_CIVIL", "Franklin_Rojas_J13"),
    ("10208118", "01_CIVIL", "Desalojo_Santiestevez_J11"),
    ("10170309", "02_LABORAL", "Daniela_Paniagua_Lab1"),
    ("10110331", "02_LABORAL", "Marcela_Vargas_Lab4"),
    ("10169733", "02_LABORAL", "Sarah_Loayza_Lab3"),
    ("1010169733", "02_LABORAL", "Auditoria_Alterado_Sarah"),
    ("10172236", "02_LABORAL", "Pedro_Chavez_Lab3"),
    ("10172230", "02_LABORAL", "Auditoria_Clonado_Pedro"),
    ("10140091", "02_LABORAL", "CNS_Coactivo_1_Lab3"),
    ("10156331", "02_LABORAL", "CNS_Coactivo_2_Lab3"),
    ("10209417", "02_LABORAL", "Carla_Loayza_Lab3"),
    ("10170321", "02_LABORAL", "Yovana_Yucra_Lab3"),
    ("10170325", "02_LABORAL", "Blanca_Soliz_Lab3"),
    ("10170498", "02_LABORAL", "Noelia_Nunez_Lab"),
    ("10121458", "03_FAMILIA", "Oposicion_Palacios_Fam3"),
    ("10215137", "04_MAGISTRATURA", "Magistratura_J7_TD40"),
    ("10214583", "04_MAGISTRATURA", "Sala_Disciplinaria_45"),
    ("10215025", "04_MAGISTRATURA", "Magistratura_J3_TD39"),
    ("10212822", "04_MAGISTRATURA", "Magistratura_J3_Conexo"),
    ("110101022600186", "05_PENAL_CONST", "Jaylin_Yayleen_Sent2"),
    ("50133091", "05_PENAL_CONST", "Nayeli_Huarachi_Penal"),
    ("102200842", "05_PENAL_CONST", "Accion_Libertad_36_2026"),
    ("11010150187335", "05_PENAL_CONST", "Penal_Conexo_Marcela"),
]

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.FileHandler(LOG_PATH, encoding="utf-8"), logging.StreamHandler()],
)


def iniciar_db() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH)
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute("""
        CREATE TABLE IF NOT EXISTS procesos (
            nurej TEXT PRIMARY KEY,
            fuero TEXT,
            caso TEXT,
            etiqueta TEXT DEFAULT '',
            estado TEXT DEFAULT 'PENDIENTE',
            hash_actuados TEXT DEFAULT '',
            hash_ultimo_actuado TEXT DEFAULT '',
            fecha_apersonamiento TEXT DEFAULT '',
            cargo_enviado TEXT DEFAULT '',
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
    cols = {row[1] for row in conn.execute("PRAGMA table_info(procesos)").fetchall()}
    for col_name, col_def in (
        ("caso", "TEXT DEFAULT ''"),
        ("etiqueta", "TEXT DEFAULT ''"),
        ("hash_actuados", "TEXT DEFAULT ''"),
        ("hash_ultimo_actuado", "TEXT DEFAULT ''"),
        ("fecha_apersonamiento", "TEXT DEFAULT ''"),
        ("cargo_enviado", "TEXT DEFAULT ''"),
        ("cargo_archivo", "TEXT DEFAULT ''"),
        ("ultima_revision", "TEXT DEFAULT ''"),
    ):
        if col_name not in cols:
            conn.execute(f"ALTER TABLE procesos ADD COLUMN {col_name} {col_def}")

    # Sincronizar columnas previas con las columnas activas sin perder datos existentes
    conn.execute("""
        UPDATE procesos
        SET caso = CASE WHEN COALESCE(caso, '') = '' THEN COALESCE(etiqueta, '') ELSE caso END,
            etiqueta = CASE WHEN COALESCE(etiqueta, '') = '' THEN COALESCE(caso, '') ELSE etiqueta END,
            hash_actuados = CASE WHEN COALESCE(hash_actuados, '') = '' THEN COALESCE(hash_ultimo_actuado, '') ELSE hash_actuados END,
            hash_ultimo_actuado = CASE WHEN COALESCE(hash_ultimo_actuado, '') = '' THEN COALESCE(hash_actuados, '') ELSE hash_ultimo_actuado END,
            cargo_enviado = CASE WHEN COALESCE(cargo_enviado, '') = '' THEN COALESCE(cargo_archivo, '') ELSE cargo_enviado END,
            cargo_archivo = CASE WHEN COALESCE(cargo_archivo, '') = '' THEN COALESCE(cargo_enviado, '') ELSE cargo_archivo END
    """)

    for n, f, c in PROCESOS:
        conn.execute(
            "INSERT OR IGNORE INTO procesos (nurej, fuero, caso, etiqueta) VALUES (?, ?, ?, ?)",
            (n, f, c, c),
        )
        conn.execute(
            "UPDATE procesos SET caso = COALESCE(NULLIF(caso, ''), ?) WHERE nurej = ?",
            (c, n),
        )
    conn.commit()
    return conn


def guardar_memoria_viva(conn: sqlite3.Connection):
    filas = conn.execute(
        "SELECT nurej, fuero, COALESCE(NULLIF(caso, ''), etiqueta), estado, COALESCE(NULLIF(cargo_enviado, ''), cargo_archivo), ultima_revision "
        "FROM procesos ORDER BY fuero, nurej"
    ).fetchall()
    envios = conn.execute(
        "SELECT nurej, pdf_enviado, cargo_pdf, fecha_envio FROM envios_unicos ORDER BY fecha_envio DESC"
    ).fetchall()
    ts = datetime.now(ZONA_BO).strftime("%Y-%m-%d %H:%M:%S")
    md = [
        "# ESTADO VIVO DE PROCESOS EN SIREJ REACT (MEMORIA AUTOMATICA)",
        f"Ultima sincronizacion real: `{ts}`\n",
        "| NUREJ | Fuero | Caso | Estado en SIREJ | Cargo / Detalle | Ultima Revision |",
        "| :--- | :--- | :--- | :--- | :--- | :--- |",
    ]
    for n, f, c, est, cargo, rev in filas:
        md.append(f"| `{n}` | {f} | {c} | **{est}** | `{cargo or '-'}` | {rev or '-'} |")

    if envios:
        md.extend([
            "",
            "## Registro Inmutable de Envios Unicos Verificados (`envios_unicos`)",
            "| Clave / NUREJ | PDF Firmado Enviado | Cargo Generado | Fecha de Envio |",
            "| :--- | :--- | :--- | :--- |",
        ])
        for clave, pdf_env, cargo_pdf, f_env in envios:
            md.append(f"| `{clave}` | `{pdf_env}` | `{cargo_pdf}` | {f_env} |")

    MEMORIA_VIVA.write_text("\n".join(md) + "\n", encoding="utf-8")


def pdf_cdp(cdp, destino: Path):
    datos = cdp.send("Page.printToPDF", {"printBackground": True, "paperWidth": 8.5, "paperHeight": 13.0})
    destino.write_bytes(base64.b64decode(datos["data"]))


def hora_habil_sucre() -> bool:
    dt = datetime.now(ZONA_BO)
    if dt.weekday() >= 5:
        return False
    m = dt.hour * 60 + dt.minute
    return (485 <= m <= 715) or (875 <= m <= 1105)


def credenciales_son_placeholder() -> bool:
    if not SIREJ_USER or not SIREJ_PASS:
        return True
    u_up = SIREJ_USER.upper()
    p_up = SIREJ_PASS.upper()
    patrones = ("PONER_AQUI", "TU_USUARIO", "USUARIO_RPA", "TU_CLAVE", "CONTRASENA")
    return any(k in u_up for k in patrones) or any(k in p_up for k in patrones)


def sesion_sirej_activa(page) -> bool:
    try:
        if page.locator("#full-width-tab-0, #tfnurej").count() > 0:
            return True
        if page.get_by_role("tab", name="CASILLERO").count() > 0:
            return True
        if page.get_by_role("tab", name="EXPEDIENTE").count() > 0:
            return True
        txt_u = page.inner_text("body").upper()
        return ("CASILLERO" in txt_u and "EXPEDIENTE" in txt_u)
    except Exception:
        return False


def asegurar_login(page, solo_login: bool = False):
    page.goto(SIREJ_URL, wait_until="domcontentloaded", timeout=45000)
    time.sleep(3.0)
    if sesion_sirej_activa(page):
        logging.info("Sesion SIREJ React ya se encuentra activa en el perfil persistente.")
        return

    clave_loc = page.locator("input[type='password']")
    if clave_loc.count() > 0 and clave_loc.first.is_visible():
        if credenciales_son_placeholder():
            espera_s = 120 if solo_login else 45
            logging.warning(
                f"Ventana Chrome abierta en SIREJ React. Inicia sesion manualmente en la ventana abierta "
                f"(esperando hasta {espera_s}s o hasta detectar ingreso al panel)..."
            )
            fin = time.time() + espera_s
            while time.time() < fin:
                if sesion_sirej_activa(page):
                    logging.info("Ingreso manual detectado exitosamente. Guardando cookies de sesion...")
                    time.sleep(5.0)
                    return
                time.sleep(2.0)
            return
        usr = page.locator("input[type='text'], input[type='email']").first
        usr.fill("")
        usr.type(SIREJ_USER, delay=90)
        clave_loc.first.fill("")
        clave_loc.first.type(SIREJ_PASS, delay=90)
        btn = page.locator("button[type='submit'], button:has-text('Ingresar'), button:has-text('Iniciar')")
        if btn.count() > 0:
            btn.first.click()
        else:
            page.keyboard.press("Enter")
        time.sleep(5.0)


def ya_enviado_unico(conn: sqlite3.Connection, nurej: str, pdf_path: Path) -> bool:
    sha_pdf = hashlib.sha256(pdf_path.read_bytes()).hexdigest()
    existe = conn.execute(
        "SELECT 1 FROM envios_unicos WHERE nurej = ? OR sha256_pdf = ? LIMIT 1",
        (nurej, sha_pdf),
    ).fetchone()
    return existe is not None


def ejecutar_sincronizacion(solo_login: bool = False, solo_memoria: bool = False):
    conn = iniciar_db()
    if solo_memoria:
        guardar_memoria_viva(conn)
        conn.close()
        logging.info(f"Memoria viva actualizada en {MEMORIA_VIVA}")
        return

    CHROME_PERFIL.mkdir(parents=True, exist_ok=True)

    with sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(
            user_data_dir=str(CHROME_PERFIL),
            channel="chrome",
            headless=False,
            accept_downloads=True,
            viewport={"width": 1440, "height": 900},
        )
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        cdp = ctx.new_cdp_session(page)
        asegurar_login(page, solo_login=solo_login)

        if solo_login:
            if sesion_sirej_activa(page):
                logging.info(f"SESION PERSISTENTE GUARDADA EXITOSAMENTE EN {CHROME_PERFIL}")
            else:
                logging.warning("Tiempo de espera concluido sin detectar ingreso al panel de SIREJ.")
            ctx.close()
            guardar_memoria_viva(conn)
            conn.close()
            return

        # Autodescubrir NUREJs propios en CASILLERO
        tab_cas = page.get_by_role("tab", name="CASILLERO")
        if tab_cas.count() > 0:
            tab_cas.first.click()
            time.sleep(2.5)
            for linea in page.inner_text("body").splitlines():
                if any(k in linea.upper() for k in PALABRAS_PROPIAS):
                    for n_nuevo in re.findall(r"\b\d{7,14}(?:-\d+)?\b", linea):
                        etq = f"Autodescubierto_{n_nuevo}"
                        conn.execute(
                            "INSERT OR IGNORE INTO procesos (nurej, fuero, caso, etiqueta) VALUES (?, '06_NUEVOS', ?, ?)",
                            (n_nuevo, etq, etq),
                        )
            conn.commit()

        filas = conn.execute(
            "SELECT nurej, fuero, COALESCE(NULLIF(caso, ''), etiqueta), estado, COALESCE(NULLIF(hash_actuados, ''), hash_ultimo_actuado) FROM procesos"
        ).fetchall()
        for nurej, fuero, caso, est_prev, hash_prev in filas:
            ahora = datetime.now(ZONA_BO).strftime("%Y-%m-%d %H:%M")
            sello = datetime.now(ZONA_BO).strftime("%Y%m%d_%H%M")
            logging.info(f"Revisando {nurej} ({caso})...")
            try:
                t_exp = page.get_by_role("tab", name="EXPEDIENTE")
                if t_exp.count() > 0:
                    t_exp.first.click()
                    time.sleep(0.8)

                inp = page.get_by_placeholder("Nurej")
                if inp.count() == 0:
                    inp = page.locator("input[type='text']").first
                inp.click()
                page.keyboard.press("Meta+A")
                page.keyboard.press("Backspace")
                inp.type(nurej, delay=105)
                page.keyboard.press("Enter")
                time.sleep(1.2)

                b_exp = page.get_by_role("button", name="EXPEDIENTE")
                if b_exp.count() > 0:
                    b_exp.first.click()
                time.sleep(3.0)

                txt = page.inner_text("body")
                bloqueado = "no esta registrado como" in txt.lower() or "no está registrado como" in txt.lower()

                if not bloqueado:
                    if fuero == "06_NUEVOS" and not any(k in txt.upper() for k in PALABRAS_PROPIAS):
                        continue
                    carpeta = DIR_EXP / fuero / f"{nurej}_{caso}"
                    carpeta.mkdir(parents=True, exist_ok=True)

                    t_act = page.get_by_role("tab", name="ACTUADOS")
                    if t_act.count() > 0:
                        t_act.first.click()
                        time.sleep(2.4)
                    txt_act = page.inner_text("body")
                    h_nuevo = hashlib.sha256(txt_act.encode("utf-8")).hexdigest()

                    if h_nuevo != hash_prev:
                        logging.info(f"   -> Novedades en {nurej}. Guardando PDFs y extracto...")
                        pdf_cdp(cdp, carpeta / f"{sello}_{nurej}_ACTUADOS.pdf")
                        (carpeta / f"{sello}_{nurej}_ACTUADOS.txt").write_text(txt_act, encoding="utf-8")
                        for nom in ("EXPEDIENTE", "DOCUMENTOS EXTERNOS", "CASILLERO"):
                            tb = page.get_by_role("tab", name=nom)
                            if tb.count() > 0:
                                tb.first.click()
                                time.sleep(2.0)
                                pdf_cdp(cdp, carpeta / f"{sello}_{nurej}_{nom.replace(' ', '_')}.pdf")

                    conn.execute(
                        "UPDATE procesos SET estado='HABILITADO', hash_actuados=?, hash_ultimo_actuado=?, ultima_revision=? WHERE nurej=?",
                        (h_nuevo, h_nuevo, ahora, nurej),
                    )
                    conn.commit()
                else:
                    if nurej in NO_APERSONAR:
                        conn.execute(
                            "UPDATE procesos SET estado='SOLO_AUDITORIA_BLOQUEADO', ultima_revision=? WHERE nurej=?",
                            (ahora, nurej),
                        )
                        conn.commit()
                    elif est_prev in ("APERSONAMIENTO_ENVIADO", "ESPERANDO_SECRETARIA", "FUERO_PENAL_EFORO_MP"):
                        conn.execute("UPDATE procesos SET ultima_revision=? WHERE nurej=?", (ahora, nurej))
                        conn.commit()
                    else:
                        pdfs = [p_f for p_f in DIR_FIRMADOS.glob(f"*{nurej}*.pdf") if not ya_enviado_unico(conn, nurej, p_f)]
                        if pdfs and ENVIO_AUTONOMO and hora_habil_sucre():
                            t_plat = page.get_by_role("tab", name="PLATAFORMA")
                            if t_plat.count() > 0:
                                t_plat.first.click()
                                time.sleep(2.2)
                                c_txt = page.locator("input[type='text']")
                                if c_txt.count() > 0:
                                    c_txt.first.fill(nurej)
                                    page.keyboard.press("Enter")
                                    time.sleep(1.8)
                                f_in = page.locator("input[type='file']")
                                if f_in.count() > 0:
                                    f_in.first.set_input_files(str(pdfs[0]))
                                    areas = page.locator("textarea")
                                    if areas.count() > 0:
                                        areas.first.fill("APERSONAMIENTO CON PATROCINIO RPA 5571820JCSG Y VINCULACION SIREJ")
                                    b_env = page.locator("button:has-text('Enviar'), button:has-text('Registrar'), button[type='submit']")
                                    if b_env.count() > 0:
                                        b_env.last.click()
                                        time.sleep(3.8)
                                        cargo = DIR_CARGOS / f"CARGO_{nurej}_{sello}.pdf"
                                        pdf_cdp(cdp, cargo)
                                        sha_pdf = hashlib.sha256(pdfs[0].read_bytes()).hexdigest()
                                        sha_cargo = hashlib.sha256(cargo.read_bytes()).hexdigest()
                                        conn.execute(
                                            "INSERT OR REPLACE INTO envios_unicos (nurej, pdf_enviado, sha256_pdf, fecha_envio, cargo_pdf, sha256_cargo) "
                                            "VALUES (?, ?, ?, ?, ?, ?)",
                                            (nurej, pdfs[0].name, sha_pdf, ahora, cargo.name, sha_cargo),
                                        )
                                        conn.execute(
                                            "UPDATE procesos SET estado='APERSONAMIENTO_ENVIADO', cargo_enviado=?, cargo_archivo=?, ultima_revision=? WHERE nurej=?",
                                            (cargo.name, cargo.name, ahora, nurej),
                                        )
                                        conn.commit()
                                        continue
                        conn.execute(
                            "UPDATE procesos SET estado='BLOQUEADO_SECRETARIA', ultima_revision=? WHERE nurej=?",
                            (ahora, nurej),
                        )
                        conn.commit()
            except Exception as e:
                logging.error(f"Error en {nurej}: {e}")
            time.sleep(random.uniform(7.5, 11.0))

        ctx.close()
    guardar_memoria_viva(conn)
    conn.close()


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--login", action="store_true")
    ap.add_argument("--sincronizar", action="store_true")
    ap.add_argument("--solo-memoria", action="store_true")
    args = ap.parse_args()
    ejecutar_sincronizacion(solo_login=args.login, solo_memoria=args.solo_memoria)
