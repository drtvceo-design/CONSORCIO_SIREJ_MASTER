#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
COLECTOR Y CLASIFICADOR FORENSE DE WHATSAPP -> SIREJ (CONSORCIO_SIREJ_MASTER)
=============================================================================
Ingesta automática y clasificación por Fuero / Juzgado / NUREJ de fotografías,
PDFs, documentos y exportaciones de chats de WhatsApp (laborales, bancos,
juzgados, salas y Consejo de la Magistratura), verificación cruzada contra
SIREJ (cerebro_sirej.db + JSONs verificados de wssirej.organojudicial.gob.bo)
y auditoría no destructiva SHA-256 de archivos repetidos y mutilados.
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
import time
from pathlib import Path

BASE_DIR = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
DB_PATH = BASE_DIR / "cerebro_sirej.db"
INBOX_WA = BASE_DIR / "documentos_entrada" / "whatsapp_inbox"
CLASIFICADOS_WA = BASE_DIR / "BOVEDA_AUDITORIA_SIREJ" / "WHATSAPP_CLASIFICADO_POR_CASO"
REPORTES_DIR = BASE_DIR / "reportes_auditoria"

MAPA_CASOS = {
    "10147359": ("CIVIL_BANCARIO", "Juzgado 7° Civil / Sala Civil 2da", "Banco Ganadero S.A. (Ejecutivo Principal)"),
    "10151264": ("CIVIL_BANCARIO", "Juzgado 14° Civil", "Banco Ganadero S.A. (Tarjetas VIS)"),
    "10137920": ("CIVIL_BANCARIO", "Juzgado 14° Civil / Sala Civil 2da", "Banco BISA S.A. (Ejecutivo J14)"),
    "10137921": ("CIVIL_BANCARIO", "Juzgado 11° Civil", "Banco BISA S.A. (Ejecutivo J11 - Acumulación)"),
    "10171640": ("CIVIL_PATRIMONIAL", "Juzgado 8° Civil", "Franklin Rojas / Casa Pokonas"),
    "1070782": ("CIVIL_PATRIMONIAL", "Juzgado 8° Civil", "Conexo Casa Pokonas Auto 1069/2026"),
    "10199786": ("CIVIL_PATRIMONIAL", "Juzgado 8° Civil", "Conexo Casa Pokonas"),
    "10171639": ("CIVIL_PATRIMONIAL", "Juzgado 13° Civil", "Franklin Rojas J13"),
    "10208118": ("CIVIL_PATRIMONIAL", "Juzgado 11° Civil", "Reivindicación y Desalojo Casa Pokonas"),
    "10172582": ("CIVIL_PATRIMONIAL", "Juzgado 14° Civil", "Lisandro Camacho Vargas"),
    "10110331": ("LABORAL_SOCIAL", "Juzgado 4° del Trabajo / Sala Social 1ª", "Marcela Ivonne Vargas Vargas (Causa 30/21)"),
    "10172236": ("LABORAL_SOCIAL", "Juzgado 3° del Trabajo / Sala Social 1ª", "Pedro Luis Chávez Romero (Original)"),
    "10172230": ("LABORAL_SOCIAL", "Juzgado 3° del Trabajo (NUREJ CLONADO INEXISTENTE)", "Pedro Luis Chávez Romero (Clonado id=-999)"),
    "10169733": ("LABORAL_SOCIAL", "Juzgado 3° del Trabajo / Sala Social 1ª", "Sarah Irma Loayza Rojas (Original)"),
    "1010169733": ("LABORAL_SOCIAL", "Juzgado 3° del Trabajo (NUREJ ALTERADO)", "Sarah Irma Loayza Rojas (Clonado 10 dígitos)"),
    "10209417": ("LABORAL_SOCIAL", "Juzgado 3° del Trabajo", "Carla Valeria Loayza Reyes Ortiz (Causa 47/2026)"),
    "10140091": ("COACTIVO_SOCIAL", "Juzgado 3° del Trabajo / Sala Social 1ª", "Caja Nacional de Salud - CNS"),
    "10156331": ("COACTIVO_SOCIAL", "Juzgado 3° del Trabajo / Sala Social 1ª", "Caja Nacional de Salud - CNS (2)"),
    "10215137": ("MAGISTRATURA_025", "Juzgado Disciplinario 2°", "Disciplinario J7 Banco Ganadero (T.D. 40/2026)"),
    "10214583": ("MAGISTRATURA_025", "Sala Disciplinaria", "Apelación Disciplinaria Ganadero (Exp. 45/2026)"),
    "10215025": ("MAGISTRATURA_025", "Juzgado Disciplinario", "Disciplinario Dra. Grenny Bolling (T.D. 39/2026)"),
    "10216352": ("MAGISTRATURA_025", "Juzgado Disciplinario 1°", "Disciplinario Sarah Loayza J3"),
    "10215380": ("CIVIL_REGULATORIO", "Juzgado 13° Civil / ASFI", "Enmienda ASFI 239514"),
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
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS auditoria_archivos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nurej TEXT,
            ruta_relativa TEXT NOT NULL UNIQUE,
            tamano_bytes INTEGER NOT NULL,
            sha256 TEXT NOT NULL,
            estado_integridad TEXT NOT NULL,
            grupo_duplicado TEXT,
            observacion_forense TEXT,
            eliminado INTEGER DEFAULT 0,
            fecha_auditoria TEXT NOT NULL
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
            except Exception:
                continue

    if DB_PATH.exists():
        conn = sqlite3.connect(DB_PATH)
        cur = conn.cursor()
        try:
            cur.execute("SELECT nurej, pdf_enviado, cargo_pdf FROM envios_unicos")
            for row in cur.fetchall():
                for c in PATRON_CARGO.findall(" ".join(str(x) for x in row if x)):
                    cargos_sirej.add(c)
        except Exception:
            pass
        conn.close()

    return cargos_sirej, actuados_por_nurej


def detectar_caso_y_cruce(ruta: Path, cargos_sirej: set[str], actuados_por_nurej: dict[str, list[dict]]) -> dict:
    texto_busqueda = f"{ruta.parent.name} {ruta.name}"
    m_nurej = PATRON_NUREJ.search(texto_busqueda)
    nurej = m_nurej.group(1) if m_nurej else None

    low = texto_busqueda.lower()
    if not nurej:
        if "marcela" in low or "30_21" in low or "colon_2056" in low:
            nurej = "10110331"
        elif "ganadero" in low or "diez_canseco" in low or "claudia" in low:
            nurej = "10147359"
        elif "pedro" in low or "10172230" in low:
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
            nurej = "PENDIENTE_CLASIFICACION"

    fuero, juzgado, caratula = MAPA_CASOS.get(
        nurej, ("POR_CLASIFICAR", "Revisión Manual / OCR", "Contacto Judicial / Bancario / Laboral")
    )

    m_cargo = PATRON_CARGO.search(texto_busqueda)
    cargo = m_cargo.group(1) if m_cargo else ""
    existe_sirej = 0
    detalle = "Sin cargo explícito en nombre; requiere contraste por fecha de actuado en SIREJ."
    alerta = ""

    if nurej in ("10172230", "1010169733"):
        existe_sirej = 0
        alerta = f"ALERTA FORENSE CRITICA: NUREJ clonado/alterado ({nurej}) inexistente en wssirej (id=-999)."
        detalle = "Prueba de cuaderno paralelo / alteración informática respecto al SIREJ oficial."
    elif cargo:
        if cargo in cargos_sirej:
            existe_sirej = 1
            detalle = f"Cargo/Seguimiento {cargo} VERIFICADO en base oficial SIREJ."
        else:
            existe_sirej = 0
            alerta = f"ASIMETRIA DETECTADA: Cargo {cargo} en WhatsApp/Boleta NO figura aún visible en listado público SIREJ."
            detalle = f"Cargo {cargo} ausente en seguimiento público; resguardar como prueba Art. 148.III CPC y Ley 1080."
    elif nurej in actuados_por_nurej:
        existe_sirej = 1
        detalle = f"Vinculado a expediente SIREJ {nurej} ({len(actuados_por_nurej[nurej])} actuados verificados) - {caratula}."

    if "blanco" in low or "sin_numero" in low or "s_n" in low or "allanamiento" in low:
        alerta = (alerta + " | " if alerta else "") + "AUTO EN BLANCO / SIN TOMA DE RAZON (Arts. 94.I y 95 Ley 025)."

    return {
        "nurej": nurej,
        "fuero": fuero,
        "juzgado": juzgado,
        "cargo": cargo,
        "existe_sirej": existe_sirej,
        "detalle": detalle,
        "alerta": alerta,
    }


def sincronizar_whatsapp_local(conn: sqlite3.Connection) -> int:
    INBOX_WA.mkdir(parents=True, exist_ok=True)
    CLASIFICADOS_WA.mkdir(parents=True, exist_ok=True)
    cargos_sirej, actuados_por_nurej = cargar_indice_sirej()

    candidatos: list[Path] = []
    for root, dirs, files in os.walk(BASE_DIR):
        if any(skip in root for skip in (".venv", ".git", "__pycache__", "WHATSAPP_CLASIFICADO_POR_CASO", ".chrome_sirej_cdp")):
            continue
        for f in files:
            low_f = f.lower()
            low_r = root.lower()
            if (
                "whatsapp" in low_f
                or "whatsapp" in low_r
                or "wa_" in low_f
                or "ticket_ws" in low_f
                or low_f.endswith((".jpeg", ".jpg", ".png"))
            ):
                candidatos.append(Path(root) / f)

    ahora = datetime.datetime.now().isoformat(timespec="seconds")
    cur = conn.cursor()
    procesados = 0

    for ruta in candidatos:
        if not ruta.is_file():
            continue
        tam = ruta.stat().st_size
        digest = sha256_archivo(ruta) if tam > 0 else "0" * 64
        info = detectar_caso_y_cruce(ruta, cargos_sirej, actuados_por_nurej)

        dest_dir = CLASIFICADOS_WA / info["fuero"] / f"{info['nurej']}"
        dest_dir.mkdir(parents=True, exist_ok=True)
        dest_path = dest_dir / ruta.name
        if not dest_path.exists() and tam > 0:
            shutil.copy2(ruta, dest_path)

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
                str(dest_path.relative_to(BASE_DIR)),
                digest,
                tam,
                info["fuero"],
                info["juzgado"],
                info["nurej"],
                info["cargo"],
                info["existe_sirej"],
                info["detalle"],
                info["alerta"],
                ahora,
            ),
        )
        procesados += 1

    conn.commit()
    return procesados


def registrar_auditoria_en_db(conn: sqlite3.Connection) -> dict:
    aud_json = REPORTES_DIR / "AUDITORIA_INTEGRAL_REPETIDOS_Y_MUTILADOS_28_NOV_2026.json"
    if not aud_json.exists():
        return {}
    aud = json.loads(aud_json.read_text(encoding="utf-8"))

    extra_cross = {
        "ruta": "04_EXPEDIENTES_ACTUALIZADOS/02_LABORAL_CNS/10172236_Pedro_Lab3/seguimiento_10172236.json",
        "nurej": "10172236",
        "tipo": "CAPTURA_PESTANA_CRUZADA",
        "detalle": "Contiene idexpediente=346505 (279 actuados de otro proceso J3) en vez de idexpediente=395860 (191 actuados de Pedro Chávez). Usar 03_10172236_SEGUIMIENTO_VERIFICADO.json.",
    }
    mutilados_lista = aud.get("archivos_mutilados_truncados_o_desfasados", [])
    if not any(m.get("ruta") == extra_cross["ruta"] for m in mutilados_lista):
        mutilados_lista.append(extra_cross)
        aud["archivos_mutilados_truncados_o_desfasados"] = mutilados_lista
        aud["total_mutilados_truncados_o_desfasados"] = len(mutilados_lista)
        aud_json.write_text(json.dumps(aud, ensure_ascii=False, indent=2), encoding="utf-8")

    cur = conn.cursor()
    ahora = datetime.datetime.now().isoformat(timespec="seconds")

    mapa_dup: dict[str, str] = {}
    for nurej_k, grupos in aud.get("repetidos_por_nurej", {}).items():
        for g in grupos:
            for idx, rel in enumerate(g.get("archivos", [])):
                rol = "ORIGINAL_CANONICO" if idx == 0 else f"COPIA_EXACTA_#{idx}"
                mapa_dup[rel] = f"{g.get('sha256')}:{rol}"

    mapa_mut: dict[str, str] = {}
    for m in mutilados_lista:
        rel = m.get("ruta") or m.get("archivo") or ""
        if rel:
            mapa_mut[rel] = f"{m.get('tipo', 'OBSERVADO')}: {m.get('detalle', '')}"

    for rel, obs in mapa_mut.items():
        full = BASE_DIR / rel
        tam = full.stat().st_size if full.exists() else 0
        dig = sha256_archivo(full) if (full.exists() and tam > 0) else "0" * 64
        m_n = PATRON_NUREJ.search(rel)
        nurej = m_n.group(1) if m_n else "GENERAL_CONSORCIO"
        cur.execute(
            """
            INSERT OR REPLACE INTO auditoria_archivos
            (nurej, ruta_relativa, tamano_bytes, sha256, estado_integridad,
             grupo_duplicado, observacion_forense, eliminado, fecha_auditoria)
            VALUES (?, ?, ?, ?, ?, ?, ?, 0, ?)
            """,
            (nurej, rel, tam, dig, "MUTILADO_O_DESFASADO_NO_ELIMINADO", mapa_dup.get(rel, ""), obs, ahora),
        )

    for rel, grp in mapa_dup.items():
        if rel in mapa_mut:
            continue
        full = BASE_DIR / rel
        tam = full.stat().st_size if full.exists() else 0
        dig = grp.split(":")[0]
        m_n = PATRON_NUREJ.search(rel)
        nurej = m_n.group(1) if m_n else "GENERAL_CONSORCIO"
        estado = "CANONICO_CON_COPIAS" if "ORIGINAL_CANONICO" in grp else "REPETIDO_EXACTO_NO_ELIMINADO"
        cur.execute(
            """
            INSERT OR REPLACE INTO auditoria_archivos
            (nurej, ruta_relativa, tamano_bytes, sha256, estado_integridad,
             grupo_duplicado, observacion_forense, eliminado, fecha_auditoria)
            VALUES (?, ?, ?, ?, ?, ?, ?, 0, ?)
            """,
            (nurej, rel, tam, dig, estado, grp, "Preservado intacto hasta decisión del Dr. Tapia.", ahora),
        )

    conn.commit()
    return aud


def vigilar_carpeta(carpeta: Path) -> None:
    print(f"[WHATSAPP-WATCHER] Vigilando {carpeta} cada 10s (Ctrl+C para detener)...")
    vistos: set[str] = set()
    while True:
        conn = sqlite3.connect(DB_PATH)
        inicializar_tablas(conn)
        nuevos = 0
        for p in carpeta.glob("*"):
            if p.is_file() and str(p) not in vistos:
                destino = INBOX_WA / p.name
                INBOX_WA.mkdir(parents=True, exist_ok=True)
                if not destino.exists():
                    shutil.copy2(p, destino)
                vistos.add(str(p))
                nuevos += 1
        if nuevos:
            total = sincronizar_whatsapp_local(conn)
            print(f"[WHATSAPP-WATCHER] +{nuevos} archivos nuevos clasificados y cruzados con SIREJ (Total={total}).")
        conn.close()
        time.sleep(10)


def main() -> None:
    parser = argparse.ArgumentParser(description="Colector y Clasificador Forense WhatsApp -> SIREJ")
    parser.add_argument("--sincronizar-todo", action="store_true", help="Clasifica WhatsApp local, cruza con SIREJ y registra auditoría sin borrar archivos.")
    parser.add_argument("--vigilar-carpeta", type=str, help="Vigila en vivo una carpeta de descargas de WhatsApp.")
    args = parser.parse_args()

    conn = sqlite3.connect(DB_PATH)
    inicializar_tablas(conn)

    if args.vigilar_carpeta:
        conn.close()
        vigilar_carpeta(Path(args.vigilar_carpeta))
        return

    n_wa = sincronizar_whatsapp_local(conn)
    aud = registrar_auditoria_en_db(conn)
    cur = conn.cursor()
    cur.execute("SELECT fuero, nurej_detectado, COUNT(*), SUM(existe_en_sirej) FROM whatsapp_evidencias GROUP BY fuero, nurej_detectado ORDER BY COUNT(*) DESC")
    resumen_wa = cur.fetchall()
    conn.close()

    print(f"OK: {n_wa} evidencias graficas/WhatsApp clasificadas y cruzadas en cerebro_sirej.db")
    for fila in resumen_wa:
        print(f"  - {fila[0]} | NUREJ {fila[1]}: {fila[2]} archivos ({fila[3]} verificados en SIREJ)")
    if aud:
        print(
            f"AUDITORIA REGISTRADA (0 ELIMINADOS): {aud.get('total_archivos_auditados')} archivos | "
            f"{aud.get('grupos_repetidos_sha256')} grupos repetidos ({aud.get('total_copias_repetidas_extra')} copias extra) | "
            f"{aud.get('total_mutilados_truncados_o_desfasados')} mutilados/truncados/desfasados."
        )


if __name__ == "__main__":
    main()
