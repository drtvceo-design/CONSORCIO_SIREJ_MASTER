#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
COLECTOR Y CLASIFICADOR FORENSE DE WHATSAPP -> SIREJ (CONSORCIO_SIREJ_MASTER)
=============================================================================
Ignora enlaces simbólicos hacia carpetas aún no conectadas y cruza todas las
capturas, documentos y boletas de WhatsApp contra cerebro_sirej.db y SIREJ.
"""

import argparse
import datetime
import glob
import hashlib
import json
import os
import re
import shutil
import sqlite3
from pathlib import Path

BASE_DIR = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
DB_PATH = BASE_DIR / "cerebro_sirej.db"
INBOX_WA = BASE_DIR / "documentos_entrada" / "whatsapp_inbox"
CLASIFICADOS_WA = BASE_DIR / "00_BOVEDA_UNIFICADA_POR_FUERO_Y_NUREJ" / "09_WHATSAPP_FORENSE_CLASIFICADO"
REPORTES_DIR = BASE_DIR / "reportes_auditoria"

MAPA_CASOS = {
    "10147359": ("01_FUERO_CIVIL_BANCARIO", "Juzgado_07_Civil_y_Sala_2da", "Banco Ganadero S.A. (Ejecutivo)"),
    "10151264": ("01_FUERO_CIVIL_BANCARIO", "Juzgado_14_Civil", "Banco Ganadero S.A. (Tarjetas VIS)"),
    "10137920": ("01_FUERO_CIVIL_BANCARIO", "Juzgado_14_Civil_y_Sala_2da", "Banco BISA S.A. (J14)"),
    "10137921": ("01_FUERO_CIVIL_BANCARIO", "Juzgado_11_Civil", "Banco BISA S.A. (J11 Acumulación)"),
    "10171640": ("01_FUERO_CIVIL_PATRIMONIAL", "Juzgado_08_Civil", "Franklin Rojas / Casa Pokonas"),
    "1070782": ("01_FUERO_CIVIL_PATRIMONIAL", "Juzgado_08_Civil", "Conexo Casa Pokonas Auto 1069/2026"),
    "10199786": ("01_FUERO_CIVIL_PATRIMONIAL", "Juzgado_08_Civil", "Conexo Casa Pokonas"),
    "10171639": ("01_FUERO_CIVIL_PATRIMONIAL", "Juzgado_13_Civil", "Franklin Rojas J13"),
    "10208118": ("01_FUERO_CIVIL_PATRIMONIAL", "Juzgado_11_Civil", "Reivindicación y Desalojo Pokonas"),
    "10172582": ("01_FUERO_CIVIL_PATRIMONIAL", "Juzgado_14_Civil", "Lisandro Camacho Vargas"),
    "10110331": ("02_FUERO_LABORAL_Y_SOCIAL", "Juzgado_04_Trabajo_y_Sala_Social", "Marcela Ivonne Vargas Vargas"),
    "10172236": ("02_FUERO_LABORAL_Y_SOCIAL", "Juzgado_03_Trabajo_y_Sala_Social", "Pedro Luis Chávez Romero"),
    "10172230": ("02_FUERO_LABORAL_Y_SOCIAL", "Juzgado_03_Trabajo_NUREJ_CLONADO", "Pedro Chávez (Clonado id=-999)"),
    "10169733": ("02_FUERO_LABORAL_Y_SOCIAL", "Juzgado_03_Trabajo_y_Sala_Social", "Sarah Irma Loayza Rojas"),
    "1010169733": ("02_FUERO_LABORAL_Y_SOCIAL", "Juzgado_03_Trabajo_NUREJ_CLONADO", "Sarah Loayza (Clonado 10 dígitos)"),
    "10209417": ("02_FUERO_LABORAL_Y_SOCIAL", "Juzgado_03_Trabajo", "Carla Valeria Loayza Reyes Ortiz"),
    "10140091": ("02_FUERO_LABORAL_Y_SOCIAL", "Juzgado_03_Trabajo_CNS", "Caja Nacional de Salud - CNS"),
    "10156331": ("02_FUERO_LABORAL_Y_SOCIAL", "Juzgado_03_Trabajo_CNS", "Caja Nacional de Salud - CNS 2"),
    "10215137": ("04_CONSEJO_MAGISTRATURA_LEY_025", "Juzgado_Disciplinario_2", "Disciplinario J7 Ganadero"),
    "10214583": ("04_CONSEJO_MAGISTRATURA_LEY_025", "Sala_Disciplinaria", "Apelación Disciplinaria Ganadero"),
    "10215025": ("04_CONSEJO_MAGISTRATURA_LEY_025", "Juzgado_Disciplinario", "Disciplinario Grenny Bolling"),
    "10216352": ("04_CONSEJO_MAGISTRATURA_LEY_025", "Juzgado_Disciplinario_1", "Disciplinario Sarah Loayza J3"),
    "10215380": ("05_REGULATORIO_ASFI_SEPREC", "Juzgado_13_Civil_ASFI", "Enmienda ASFI 239514"),
}

PATRON_NUREJ = re.compile(r"\b(1010169733|10\d{5,6})\b")
PATRON_CARGO = re.compile(r"\b(18\d{6})\b")


def sha256_archivo(ruta: Path) -> str:
    h = hashlib.sha256()
    with open(ruta, "rb") as f:
        for bloque in iter(lambda: f.read(65536), b""):
            h.update(bloque)
    return h.hexdigest()


def inicializar_tablas(conn: sqlite3.Connection) -> None:
    cur = conn.cursor()
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS whatsapp_evidencias (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            archivo_nombre TEXT NOT NULL,
            ruta_origen TEXT NOT NULL,
            ruta_clasificada TEXT,
            sha256 TEXT NOT NULL,
            tamano_bytes INTEGER NOT NULL,
            fuero TEXT,
            juzgado TEXT,
            nurej_detectado TEXT,
            cargo_detectado TEXT,
            existe_en_sirej INTEGER DEFAULT 0,
            detalle_cruce_sirej TEXT,
            alerta_forense TEXT,
            fecha_ingesta TEXT NOT NULL,
            UNIQUE(sha256, ruta_origen)
        )
        """
    )
    conn.commit()


def cargar_indice_sirej() -> tuple[set[str], dict[str, list[dict]]]:
    cargos_sirej: set[str] = set()
    actuados_por_nurej: dict[str, list[dict]] = {}
    for raiz in (
        BASE_DIR / "06_BOVEDA_CAPTURAS_CONGELADAS_26_NOV_2026",
        BASE_DIR / "04_EXPEDIENTES_ACTUALIZADOS",
    ):
        if not raiz.exists():
            continue
        for ruta_str in glob.glob(str(raiz / "**" / "*.json"), recursive=True):
            ruta = Path(ruta_str)
            if ruta.name in ("seguimiento_10169733.json", "seguimiento_10172236.json"):
                continue
            m = PATRON_NUREJ.search(str(ruta))
            nurej = m.group(1) if m else "SIN_NUREJ"
            try:
                data = json.loads(ruta.read_text(encoding="utf-8", errors="ignore"))
                texto = json.dumps(data, ensure_ascii=False)
                for c in PATRON_CARGO.findall(texto):
                    cargos_sirej.add(c)
                if isinstance(data, list) and data and isinstance(data[0], dict) and "actuado" in data[0]:
                    actuados_por_nurej[nurej] = data
            except OSError:
                continue
            except Exception:
                continue
    return cargos_sirej, actuados_por_nurej


def sincronizar_whatsapp_local(conn: sqlite3.Connection) -> int:
    INBOX_WA.mkdir(parents=True, exist_ok=True)
    CLASIFICADOS_WA.mkdir(parents=True, exist_ok=True)
    cargos_sirej, actuados_por_nurej = cargar_indice_sirej()
    ahora = datetime.datetime.now().isoformat(timespec="seconds")
    cur = conn.cursor()
    procesados = 0

    for root, dirs, files in os.walk(BASE_DIR, followlinks=False):
        if any(
            skip in root
            for skip in (".venv", ".git", "__pycache__", "00_BOVEDA_UNIFICADA_POR_FUERO_Y_NUREJ", ".chrome_sirej_cdp")
        ):
            continue
        for f in files:
            low_f = f.lower()
            low_r = root.lower()
            if not (
                "whatsapp" in low_f
                or "whatsapp" in low_r
                or "wa_" in low_f
                or "ticket_ws" in low_f
                or low_f.endswith((".jpeg", ".jpg", ".png"))
            ):
                continue
            ruta = Path(root) / f
            try:
                if ruta.is_symlink() or not ruta.is_file():
                    continue
                tam = ruta.stat().st_size
                digest = sha256_archivo(ruta) if tam > 0 else "0" * 64
            except OSError:
                continue

            texto_busqueda = f"{ruta.parent.name} {ruta.name}"
            m_nurej = PATRON_NUREJ.search(texto_busqueda)
            nurej = m_nurej.group(1) if m_nurej else None
            low = texto_busqueda.lower()
            if not nurej:
                if "marcela" in low or "30_21" in low or "colon" in low:
                    nurej = "10110331"
                elif "ganadero" in low or "claudia" in low:
                    nurej = "10147359"
                elif "pedro" in low:
                    nurej = "10172236"
                elif "sarah" in low or "sara" in low:
                    nurej = "10169733"
                elif "bisa" in low and "11" in low:
                    nurej = "10137921"
                elif "bisa" in low:
                    nurej = "10137920"
                elif "franklin" in low or "pokonas" in low:
                    nurej = "10171640"
                elif "magis" in low:
                    nurej = "10215137"
                else:
                    nurej = "FIRMAS_Y_ANEXOS_TRANSVERSALES"

            fuero, juzgado, caratula = MAPA_CASOS.get(
                nurej, ("00_TRANSVERSAL_CONSORCIO", "Revision_General", "Evidencia Gráfica / WhatsApp")
            )
            m_cargo = PATRON_CARGO.search(texto_busqueda)
            cargo = m_cargo.group(1) if m_cargo else ""
            existe = 1 if (cargo and cargo in cargos_sirej) or (nurej in actuados_por_nurej) else 0
            detalle = (
                f"Cargo {cargo} verificado en SIREJ"
                if (cargo and cargo in cargos_sirej)
                else (f"Asociado a NUREJ {nurej} ({caratula})" if existe else "No figura aún en listado público SIREJ")
            )
            alerta = "AUTO EN BLANCO / SIN TOMA DE RAZON" if ("blanco" in low or "allanamiento" in low) else ""

            cur.execute(
                """
                INSERT OR REPLACE INTO whatsapp_evidencias
                (archivo_nombre, ruta_origen, ruta_clasificada, sha256, tamano_bytes,
                 fuero, juzgado, nurej_detectado, cargo_detectado, existe_en_sirej,
                 detalle_cruce_sirej, alerta_forense, fecha_ingesta)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    ruta.name,
                    str(ruta.relative_to(BASE_DIR)),
                    f"{fuero}/{juzgado}/{nurej}/{ruta.name}",
                    digest,
                    tam,
                    fuero,
                    juzgado,
                    nurej,
                    cargo,
                    existe,
                    detalle,
                    alerta,
                    ahora,
                ),
            )
            procesados += 1

    conn.commit()
    return procesados


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--sincronizar-todo", action="store_true")
    args = parser.parse_args()
    conn = sqlite3.connect(DB_PATH)
    inicializar_tablas(conn)
    n = sincronizar_whatsapp_local(conn)
    cur = conn.cursor()
    cur.execute("SELECT fuero, nurej_detectado, COUNT(*), SUM(existe_en_sirej) FROM whatsapp_evidencias GROUP BY fuero, nurej_detectado ORDER BY COUNT(*) DESC")
    print(f"WHATSAPP FORENSE: {n} evidencias procesadas en cerebro_sirej.db")
    for r in cur.fetchall():
        print(f"  {r[0]} | {r[1]}: {r[2]} archivos ({r[3]} cruzados con SIREJ)")
    conn.close()


if __name__ == "__main__":
    main()
