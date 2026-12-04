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

_log_handlers = [logging.StreamHandler()]
try:
    _log_handlers.insert(0, logging.FileHandler(LOG_PATH, encoding="utf-8"))
except PermissionError:
    try:
        _log_handlers.insert(0, logging.FileHandler(BASE / "logs" / "gestor_sirej_sesion.log", encoding="utf-8"))
    except Exception:
        pass
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=_log_handlers,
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
        "SELECT 1 FROM envios_unicos WHERE nurej = ? OR nurej LIKE (? || '__%') OR sha256_pdf = ? LIMIT 1",
        (nurej, nurej, sha_pdf),
    ).fetchone()
    return existe is not None


def ejecutar_sincronizacion(solo_login: bool = False, solo_memoria: bool = False, solo_escanear: bool = False):
    import json
    import subprocess
    from guardia_acceso_sirej import acceso_sirej_autorizado

    if not solo_memoria and not acceso_sirej_autorizado():
        logging.info("[AUTOBLOQUEO SIREJ ACTIVO] Sincronización automática bloqueada: acceso a SIREJ permitido solo cuando el titular lo indique.")
        return

    lock_p = BASE / "BLOQUEO_NUREJ_FIJO.json"
    if lock_p.is_file() and not solo_memoria:
        try:
            d_lock = json.loads(lock_p.read_text(encoding="utf-8"))
            if d_lock.get("activo"):
                logging.warning(
                    f"ORDEN ACTIVA BLOQUEO_NUREJ_FIJO={d_lock.get('nurej_fijo')}: "
                    "Rotacion automatica detenida para no cambiar el NUREJ de Marcela Vargas."
                )
                return
        except Exception:
            pass

    conn = iniciar_db()
    if solo_memoria:
        guardar_memoria_viva(conn)
        conn.close()
        logging.info(f"Memoria viva actualizada en {MEMORIA_VIVA}")
        return

    CHROME_PERFIL.mkdir(parents=True, exist_ok=True)
    reporte_escaneo = {
        "fecha_escaneo": datetime.now(ZONA_BO).strftime("%Y-%m-%d %H:%M:%S"),
        "nurej_10171640_detalle": {},
        "habilitados": [],
        "con_novedades_hoy": [],
        "siguen_bloqueados_secretaria": [],
        "fuero_penal_o_auditoria": [],
    }

    with sync_playwright() as p:
        ctx = None
        browser_cdp = None
        usar_cdp = (not solo_login and credenciales_son_placeholder())

        # 1) Probar perfil persistente fijo solo si hay credenciales o --login; si no, ir directo al Chrome autenticado (CDP 9222)
        if not usar_cdp:
            try:
                ctx = p.chromium.launch_persistent_context(
                    user_data_dir=str(CHROME_PERFIL),
                    channel="chrome",
                    headless=False,
                    accept_downloads=True,
                    viewport={"width": 1440, "height": 900},
                )
                page = ctx.pages[0] if ctx.pages else ctx.new_page()
                page.goto(SIREJ_URL, wait_until="domcontentloaded", timeout=30000)
                time.sleep(2.5)
                if not sesion_sirej_activa(page) and not solo_login and credenciales_son_placeholder():
                    ctx.close()
                    ctx = None
                    usar_cdp = True
            except Exception as e_pf:
                logging.warning(f"No se pudo abrir perfil fijo ({e_pf}); intentando Chrome CDP 9222...")
                ctx = None
                usar_cdp = True

        if usar_cdp:
            from subir_7_paquetes_autorizados_sirej import conectar_cdp_paciente
            subprocess.run(["osascript", "-e", 'tell application "Google Chrome" to activate'], check=False)
            browser_cdp = conectar_cdp_paciente(p, timeout_ms=45000)
            tabs = [pg for c_i in browser_cdp.contexts for pg in c_i.pages if "sirej.organojudicial.gob.bo/admin" in pg.url]
            if not tabs:
                c0 = browser_cdp.contexts[0]
                page = c0.new_page()
                page.goto(SIREJ_URL, wait_until="domcontentloaded", timeout=30000)
                time.sleep(2.5)
            else:
                page = tabs[-1]
            page.bring_to_front()
            cdp = page.context.new_cdp_session(page)
        else:
            cdp = ctx.new_cdp_session(page)
            if not sesion_sirej_activa(page):
                asegurar_login(page, solo_login=solo_login)

        if solo_login:
            if sesion_sirej_activa(page):
                logging.info(f"SESION PERSISTENTE GUARDADA EXITOSAMENTE EN {CHROME_PERFIL}")
            else:
                logging.warning("Tiempo de espera concluido sin detectar ingreso al panel de SIREJ.")
            if ctx:
                ctx.close()
            guardar_memoria_viva(conn)
            conn.close()
            return

        if not sesion_sirej_activa(page):
            raise RuntimeError("No se detecto sesion autenticada activa en SIREJ React.")

        # Autodescubrir NUREJs propios en CASILLERO
        tab_cas = page.get_by_role("tab", name="CASILLERO")
        if tab_cas.count() > 0:
            tab_cas.first.click()
            time.sleep(2.2)
            txt_casillero_global = page.inner_text("body")
            (BASE / "logs" / "casillero_vivo_27_nov_2026.txt").write_text(txt_casillero_global, encoding="utf-8")
            for linea in txt_casillero_global.splitlines():
                if any(k in linea.upper() for k in PALABRAS_PROPIAS):
                    for n_nuevo in re.findall(r"\b\d{7,14}(?:-\d+)?\b", linea):
                        etq = f"Autodescubierto_{n_nuevo}"
                        conn.execute(
                            "INSERT OR IGNORE INTO procesos (nurej, fuero, caso, etiqueta) VALUES (?, '06_NUEVOS', ?, ?)",
                            (n_nuevo, etq, etq),
                        )
            conn.commit()

        filas_raw = conn.execute(
            "SELECT nurej, fuero, COALESCE(NULLIF(caso, ''), etiqueta), estado, COALESCE(NULLIF(hash_actuados, ''), hash_ultimo_actuado) FROM procesos"
        ).fetchall()

        # Priorizar 10171640 y 1070782 en primerisimo lugar para responder al instante sobre el Juzgado 8o
        prioritarios = ("10171640", "1070782")
        filas = sorted(filas_raw, key=lambda r: (0 if r[0] == "10171640" else (1 if r[0] == "1070782" else 2), r[1], r[0]))

        from subir_7_paquetes_autorizados_sirej import cargar_expediente_en_tab0

        for idx_p, (nurej, fuero, caso, est_prev, hash_prev) in enumerate(filas, start=1):
            if est_prev == "FUERO_PENAL_EFORO_MP" or nurej in ("110101022600186", "11010150187335", "50133091"):
                reporte_escaneo["fuero_penal_o_auditoria"].append({"nurej": nurej, "caso": caso, "estado": est_prev})
                continue

            ahora = datetime.now(ZONA_BO).strftime("%Y-%m-%d %H:%M")
            sello = datetime.now(ZONA_BO).strftime("%Y%m%d_%H%M")
            logging.info(f"[{idx_p}/{len(filas)}] Escaneando {nurej} ({caso})...")
            try:
                try:
                    mat_json = cargar_expediente_en_tab0(page, nurej)
                except Exception:
                    mat_json = {}
                time.sleep(0.6)

                txt = page.inner_text("body")
                txt_low = txt.lower()
                m_exp_mostrado = re.search(r"Descripción\s+Item\s+Expediente\s+(\d{6,14}(?:-\d+)?)", txt)
                exp_mostrado = m_exp_mostrado.group(1) if m_exp_mostrado else ""
                bloqueado = (
                    "no esta registrado como" in txt_low
                    or "no está registrado como" in txt_low
                    or "no tiene acceso" in txt_low
                    or (exp_mostrado != nurej and not bool(mat_json))
                )

                if nurej == "10171640":
                    carp_j8 = BASE / "06_BOVEDA_CAPTURAS_CONGELADAS_26_NOV_2026" / "05_NOTIFICACION_JUZGADO_8_27_NOV_2026"
                    carp_j8.mkdir(parents=True, exist_ok=True)
                    pdf_cdp(cdp, carp_j8 / f"SIREJ_VIVO_10171640_EXPEDIENTE_{sello}.pdf")
                    (carp_j8 / f"SIREJ_VIVO_10171640_EXPEDIENTE_{sello}.txt").write_text(txt, encoding="utf-8")
                    # Tambien consultar CARATULA (#btcar) que a veces responde aunque EXPEDIENTE este restringido
                    b_car = page.locator("#btcar")
                    txt_car = ""
                    if b_car.count() > 0:
                        b_car.first.click()
                        time.sleep(1.8)
                        txt_car = page.inner_text("body")
                        pdf_cdp(cdp, carp_j8 / f"SIREJ_VIVO_10171640_CARATULA_{sello}.pdf")
                        (carp_j8 / f"SIREJ_VIVO_10171640_CARATULA_{sello}.txt").write_text(txt_car, encoding="utf-8")
                    reporte_escaneo["nurej_10171640_detalle"] = {
                        "bloqueado_por_secretaria": bloqueado,
                        "expediente_mostrado_en_tabla": exp_mostrado,
                        "extracto_expediente": txt[:1200],
                        "extracto_caratula": txt_car[:1200],
                    }

                if not bloqueado:
                    if fuero == "06_NUEVOS" and not any(k in txt.upper() for k in PALABRAS_PROPIAS):
                        continue
                    carpeta = DIR_EXP / fuero / f"{nurej}_{caso}"
                    carpeta.mkdir(parents=True, exist_ok=True)

                    t_act = page.get_by_role("tab", name="ACTUADOS")
                    if t_act.count() > 0:
                        t_act.first.click()
                        time.sleep(2.0)
                    txt_act = page.inner_text("body")
                    h_nuevo = hashlib.sha256(txt_act.encode("utf-8")).hexdigest()

                    ultimas_lineas = [ln.strip() for ln in txt_act.splitlines() if re.search(r"\b202[56]\b", ln)][-8:]
                    hubo_cambio = (h_nuevo != hash_prev) or (nurej in prioritarios)
                    if hubo_cambio:
                        logging.info(f"   -> Novedades / captura actualizada en {nurej}. Guardando PDFs y extracto...")
                        pdf_cdp(cdp, carpeta / f"{sello}_{nurej}_ACTUADOS.pdf")
                        (carpeta / f"{sello}_{nurej}_ACTUADOS.txt").write_text(txt_act, encoding="utf-8")
                        for nom in ("EXPEDIENTE", "DOCUMENTOS EXTERNOS"):
                            tb = page.get_by_role("tab", name=nom)
                            if tb.count() > 0:
                                tb.first.click()
                                time.sleep(1.2)
                                pdf_cdp(cdp, carpeta / f"{sello}_{nurej}_{nom.replace(' ', '_')}.pdf")
                        if h_nuevo != hash_prev:
                            reporte_escaneo["con_novedades_hoy"].append({
                                "nurej": nurej,
                                "caso": caso,
                                "fechas_detectadas": ultimas_lineas[-5:],
                            })

                    if nurej == "10171640":
                        esta_26nov = ("26/11/2026" in txt_act or "26-11-2026" in txt_act or "18597343" in txt_act)
                        reporte_escaneo["nurej_10171640_detalle"]["actuados_accesibles"] = True
                        reporte_escaneo["nurej_10171640_detalle"]["consta_decreto_26nov_o_cargo_18597343"] = esta_26nov
                        reporte_escaneo["nurej_10171640_detalle"]["extracto_actuados"] = txt_act[-2500:]

                    reporte_escaneo["habilitados"].append({
                        "nurej": nurej,
                        "caso": caso,
                        "fechas_recientes": ultimas_lineas[-4:],
                    })
                    conn.execute(
                        "UPDATE procesos SET estado='HABILITADO', hash_actuados=?, hash_ultimo_actuado=?, ultima_revision=? WHERE nurej=?",
                        (h_nuevo, h_nuevo, ahora, nurej),
                    )
                    conn.commit()
                else:
                    if nurej in NO_APERSONAR:
                        nuevo_est = "SOLO_AUDITORIA_BLOQUEADO"
                    elif est_prev.startswith("APERSONADO_") or est_prev.startswith("ENVIADO_") or est_prev in ("APERSONAMIENTO_ENVIADO", "ESPERANDO_SECRETARIA"):
                        nuevo_est = est_prev
                    elif not solo_escanear:
                        pdfs = [p_f for p_f in DIR_FIRMADOS.glob(f"*{nurej}*.pdf") if not ya_enviado_unico(conn, nurej, p_f)]
                        if pdfs and ENVIO_AUTONOMO and hora_habil_sucre():
                            nuevo_est = "BLOQUEADO_SECRETARIA"
                        else:
                            nuevo_est = "BLOQUEADO_SECRETARIA"
                    else:
                        nuevo_est = est_prev if est_prev and est_prev != "PENDIENTE" else "BLOQUEADO_SECRETARIA"

                    conn.execute("UPDATE procesos SET estado=?, ultima_revision=? WHERE nurej=?", (nuevo_est, ahora, nurej))
                    conn.commit()
                    reporte_escaneo["siguen_bloqueados_secretaria"].append({
                        "nurej": nurej,
                        "caso": caso,
                        "estado_conservado": nuevo_est,
                    })
            except Exception as e:
                logging.error(f"Error en {nurej}: {e}")
            time.sleep(random.uniform(0.4, 0.8))

        if ctx:
            ctx.close()

    (BASE / "logs" / "reporte_escaneo_total_27_nov_2026.json").write_text(
        json.dumps(reporte_escaneo, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    guardar_memoria_viva(conn)
    try:
        from memoria_modelos_db import sincronizar_cerebros_federados
        sincronizar_cerebros_federados(conn)
    except Exception as e_fed:
        logging.warning(f"Aviso al sincronizar cerebros federados: {e_fed}")
    conn.close()
    logging.info(
        f"ESCANEO COMPLETADO: {len(reporte_escaneo['habilitados'])} habilitados | "
        f"{len(reporte_escaneo['con_novedades_hoy'])} con novedades | "
        f"{len(reporte_escaneo['siguen_bloqueados_secretaria'])} aun restringidos por Secretaria."
    )


if __name__ == "__main__":
    import json
    ap = argparse.ArgumentParser()
    ap.add_argument("--login", action="store_true")
    ap.add_argument("--sincronizar", action="store_true")
    ap.add_argument("--solo-memoria", action="store_true")
    ap.add_argument("--solo-escanear", action="store_true")
    ap.add_argument("--autorizado", action="store_true", help="Autoriza expresamente esta sesión en SIREJ")
    # Integración oficial del módulo de interceptación XHR, PDFs 'Opciones' SHA-256 anti-WEBSI y cruce recepcionado:true
    ap.add_argument("--auditar-actuados", action="store_true", help="Intercepta seguimiento, actuadosexternos y casillero con cruce y SHA-256")
    ap.add_argument("--nurej", type=str, default="", help="NUREJ objetivo para --auditar-actuados (ej. 10140091)")
    ap.add_argument("--todos-habilitados", action="store_true", help="Barrido de todos los NUREJs propios HABILITADOS en pestaña aislada")
    ap.add_argument("--dry-run", action="store_true", help="Simulación segura sin tocar Chrome ni escribir DB/JSON")
    ap.add_argument("--ejecutar", action="store_true", help="Autoriza lectura viva en Chrome CDP (sin envíos)")
    ap.add_argument("--descargar-pdfs", action="store_true", help="Descarga PDFs nuevos del botón 'Opciones' (pdfwordpost) hacia 04_EXPEDIENTES_SIREJ y documentos_entrada/")
    ap.add_argument("--incluir-cedulas-websi", action="store_true", help="Permite Opciones sobre NOTIFICACION A PARTES (desactivado por defecto para evitar marca de lectura WEBSI)")
    ap.add_argument("--pestana-nueva", action="store_true", help="Abre pestaña efímera aislada para respetar BLOQUEO_NUREJ_FIJO.json")
    ap.add_argument("--ignorar-bloqueo-fijo", action="store_true", help="Permite cambiar NUREJ en pestaña activa pese a BLOQUEO_NUREJ_FIJO.json")
    ap.add_argument("--max-pdfs", type=int, default=25, help="Tope máximo de PDFs nuevos a descargar por NUREJ (defecto 25)")
    ap.add_argument("--armar-pre-despacho", action="store_true", help="Unifica pruebas < 9.5 MB en 01_POR_FIRMAR/PRE_REVISION_UNIFICADA_<FECHA>/<NUREJ>/")
    args = ap.parse_args()

    if args.auditar_actuados:
        if not args.todos_habilitados and not args.nurej.strip():
            ap.error("--auditar-actuados requiere --nurej <NUREJ> o --todos-habilitados")
        from sirej_sincronizador_actuados import (
            ahora_bo,
            armar_bandeja_pre_revision_unificada,
            sincronizar_nurej_actuados,
        )
        fuero_obj, caso_obj = "02_LABORAL_CNS", f"NUREJ_{args.nurej.strip()}"
        if args.nurej.strip():
            for n_p, f_p, c_p in PROCESOS:
                if n_p == args.nurej.strip():
                    fuero_obj = "02_LABORAL_CNS" if f_p == "02_LABORAL" else f_p
                    caso_obj = "CNS1_Lab3" if n_p == "10140091" else c_p
                    break
        es_dry_run = args.dry_run or (not args.ejecutar)
        resultado = sincronizar_nurej_actuados(
            nurej=args.nurej.strip(),
            todos_habilitados=args.todos_habilitados,
            dry_run=es_dry_run,
            descargar_pdfs=args.descargar_pdfs,
            incluir_cedulas_websi=args.incluir_cedulas_websi,
            pestana_nueva=args.pestana_nueva,
            ignorar_bloqueo_fijo=args.ignorar_bloqueo_fijo,
            max_pdfs=args.max_pdfs,
            fuero_carpeta=fuero_obj,
            etiqueta_caso=caso_obj,
        )
        if args.armar_pre_despacho and not es_dry_run:
            resultado["pre_despacho_unificado"] = armar_bandeja_pre_revision_unificada(
                resultado.get("resultados", []), fecha_slug=ahora_bo().strftime("%Y%m%d")
            )
        if not es_dry_run:
            try:
                from memoria_modelos_db import sincronizar_cerebros_federados
                sincronizar_cerebros_federados()
            except Exception as e_fed:
                logging.warning(f"Aviso al sincronizar cerebros federados: {e_fed}")
        print(json.dumps(resultado, indent=2, ensure_ascii=False))
    else:
        ejecutar_sincronizacion(solo_login=args.login, solo_memoria=args.solo_memoria, solo_escanear=args.solo_escanear)
