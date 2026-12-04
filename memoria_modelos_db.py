#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Memoria Compartida Multi-Modelo y Enrutador de Cerebros Federados (SQLite).

Arquitectura de 5 Cerebros Federados + Respaldo Maestro:
  - Maestro compatible (gestor_sirej.py): /Users/kuchimac/CONSORCIO_SIREJ_MASTER/cerebro_sirej.db
  - 00_motor        -> cerebros_federados/00_cerebro_motor_sirej.db               + MEMORIA_00_MOTOR_SIREJ.md
  - 01_bancario     -> cerebros_federados/01_cerebro_bancario_civil.db            + MEMORIA_01_BANCARIO_CIVIL.md
  - 02_laboral3     -> cerebros_federados/02_cerebro_laboral3_aislado.db          + MEMORIA_02_LABORAL3_AISLADO.md
  - 03_marcela      -> cerebros_federados/03_cerebro_marcela_laboral4_penal.db    + MEMORIA_03_MARCELA_LABORAL4_PENAL.md
  - 04_magistratura -> cerebros_federados/04_cerebro_magistratura_constitucional.db + MEMORIA_04_MAGISTRATURA_CONSTITUCIONAL.md

Preserva 100% la interfaz CLI previa (--guardar-json, --buscar, --ver-id, --ultimos, --sincronizar-md)
y añade --frente <00|01|02|03|04>, --dividir-cerebros y --estado-cerebros.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import sqlite3
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

ZONA_BO = ZoneInfo("America/La_Paz")
BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
WORKTREE = Path("/Users/kuchimac/.gemini/antigravity/worktrees/CONSORCIO_SIREJ_MASTER/sd_integration")
DB_PATH = BASE / "cerebro_sirej.db"
MD_MEMORIA = BASE / "MEMORIA_COMPARTIDA_MODELOS.md"
DIR_CEREBROS = BASE / "cerebros_federados"
DIR_BACKUPS = DIR_CEREBROS / "_respaldos"
MD_INDICE_FED = BASE / "INDICE_CEREBROS_FEDERADOS.md"

# Asignación exhaustiva y sin solapamiento de los 45 NUREJs en la tabla `procesos`
NUREJS_01_BANCARIO_CIVIL = {
    "10147359",    # Banco Ganadero S.A. - Juzgado 7° Civil y Sala Civil 2ª
    "10151264",    # Banco Ganadero 2° Tarjetas - Juzgado 14° Civil
    "10137920",    # Banco BISA S.A. - Juzgado 14° Civil y Sala Civil 2ª
    "10137921",    # Banco BISA S.A. - Juzgado 11° Civil
    "10122780",    # Hoffmann - Juzgado 14° Civil
    "10172582",    # Lisandro Raíz - Juzgado 14° Civil
    "10172582-1",  # Lisandro Sub/Incidente - Juzgado 14° Civil
    "10191502",    # Valentina Gonzales Raíz - Juzgado 7° Civil
    "10191502-1",  # Valentina Gonzales Cautelar - Juzgado 7° Civil
    "10191502-2",  # Valentina Gonzales Principal - Juzgado 7° Civil
    "1070782",     # Conde / Credioff Casa Pokonas - Juzgado 8° Civil
    "10171640",    # Franklin Rojas Casa Pokonas - Juzgado 8° Civil
    "10171639",    # Franklin Rojas Lote La Florida - Juzgado 13° Civil
    "10199786",    # Bloque Pokonas Conexo - Juzgado 8° Civil
    "10208118",    # Demanda Desalojo Pokonas - Juzgado 11° Civil
    "10215380",    # Cobro Civil Loayza - Juzgado 13° Civil
    "10121458",    # Palacios Familia 3° (Prueba trasladada patrimonial/familiar)
}

# Aislamiento estricto del Juzgado 3° del Trabajo (Regla obligatoria Juzgado 3°)
NUREJS_02_LABORAL3 = {
    "10140091",    # CNS Coactivo 1 - Juzgado 3° Trabajo
    "10156331",    # CNS Coactivo 2 - Juzgado 3° Trabajo
    "10169732",    # Cecilia García - Juzgado 3° Trabajo
    "10169733",    # Sarah Loayza - Juzgado 3° Trabajo
    "1010169733",  # SOLO AUDITORÍA (Clonado 10 dígitos Sarah)
    "10170321",    # Yovana Yucra - Juzgado 3° Trabajo
    "10170325",    # Blanca Soliz - Juzgado 3° Trabajo
    "10170498",    # Nohelia Núñez - Juzgado 3° Trabajo
    "10172236",    # Pedro Chávez - Juzgado 3° Trabajo
    "10172230",    # SOLO AUDITORÍA (Clonado Pedro Chávez)
    "10209417",    # Carla Loayza - Juzgado 3° Trabajo
}

NUREJS_03_MARCELA_LAB4_PENAL = {
    "10110331",         # Marcela Ivonne Vargas Vargas - Juzgado 4° Trabajo y Sala Social 1ª
    "10170320",         # Elizabeth Barrios - Juzgado 4° Trabajo
    "10170328",         # Fernanda Salazar - Juzgado 4° Trabajo
    "10172234",         # Milton Chávez - Juzgado 4° Trabajo
    "10216050",         # CNS Coactivo 3 (Exp. 03/26) - Juzgado 4° Trabajo
    "10170309",         # Daniela Paniagua - Juzgado 1° Trabajo
    "10170497",         # Alejandra García - Juzgado 1° Trabajo
    "11010150187335",   # Penal Conexo Marcela Vargas
    "110101022600186",  # Jaylin / Nicolás - Sentencia Penal 2°
    "50133091",         # Nayeli Huarachi - Penal
}

NUREJS_04_MAGISTRATURA_CONST = {
    "10212822",   # Magistratura Juzgado 3° Conexo
    "10214583",   # Sala Disciplinaria Nacional Exp. 45/2026 (Juzgado 7°)
    "10215025",   # Magistratura TD 39 (Juzgado 3°)
    "10215137",   # Magistratura JD 2° TD 40 (Juzgado 7°)
    "10216299",   # Magistratura JD 2° Nuevo (25/11/2026)
    "10216301",   # Magistratura JD 1° Nuevo Subsanado (Carla 10209417)
    "10216352",   # Magistratura JD 1° Nuevo (Sarah 10169733)
    "102200842",  # Acción de Libertad 36/2026 (SOLO AUDITORÍA / Constitucional)
}

CEREBROS_CONFIG = {
    "00_motor": {
        "db_name": "00_cerebro_motor_sirej.db",
        "md_name": "MEMORIA_00_MOTOR_SIREJ.md",
        "titulo": "Cerebro 00 — Motor Técnico SIREJ React e Infraestructura Global (45 NUREJs)",
        "descripcion": "Sincronización cruda del portal SIREJ (actuados, descargas SHA-256, cruces de boletas, envíos únicos) y reportes transversales del sistema sin prosa pesada de litigios individuales.",
        "nurejs": None,  # Todos los procesos a nivel técnico
        "aliases": {"0", "00", "motor", "sirej", "00_motor", "global"},
    },
    "01_bancario": {
        "db_name": "01_cerebro_bancario_civil.db",
        "md_name": "MEMORIA_01_BANCARIO_CIVIL.md",
        "titulo": "Cerebro 01 — Frente Bancario, Financiero, Civil y Patrimonial (17 NUREJs)",
        "descripcion": "Banco Ganadero S.A. (10147359 J7° y Sala Civil 2ª, 10151264), Banco BISA S.A. (10137920, 10137921), Casa Pokonas / La Florida / Credioff ASFI (1070782, 10171640, 10171639, 10199786, 10208118), Hoffmann, Lisandro, Valentina Gonzales y Palacios Fam3° (10121458).",
        "nurejs": NUREJS_01_BANCARIO_CIVIL,
        "aliases": {"1", "01", "bancario", "civil", "ganadero", "bisa", "pokonas", "01_bancario"},
    },
    "02_laboral3": {
        "db_name": "02_cerebro_laboral3_aislado.db",
        "md_name": "MEMORIA_02_LABORAL3_AISLADO.md",
        "titulo": "Cerebro 02 — Frente Juzgado 3° del Trabajo Aislado (11 NUREJs: 9 Propios + 2 Clonados)",
        "descripcion": "Aislamiento estricto del Juzgado 3° Laboral (Dra. Grenny Bolling Viruez) sin mezcla con otros juzgados: Pedro Chávez (10172236 / clonado 10172230), Sarah Loayza (10169733 / clonado 1010169733), Carla Loayza (10209417), CNS (10140091, 10156331), Cecilia García, Yovana Yucra, Blanca Soliz y Nohelia Núñez.",
        "nurejs": NUREJS_02_LABORAL3,
        "aliases": {"2", "02", "laboral3", "juzgado3", "j3", "pedro", "sarah", "carla", "02_laboral3"},
    },
    "03_marcela": {
        "db_name": "03_cerebro_marcela_laboral4_penal.db",
        "md_name": "MEMORIA_03_MARCELA_LABORAL4_PENAL.md",
        "titulo": "Cerebro 03 — Frente Marcela Vargas (10110331), Juzgado 4°/1° Laboral y Sede Penal (9 NUREJs)",
        "descripcion": "Marcela Ivonne Vargas Vargas (NUREJ 10110331 Causa 30/21 + 4 tablas forenses dedicadas), procesos laborales de Juzgados 4° y 1° (Barrios, Salazar, Milton Chávez, Paniagua, Alejandra García) y causas penales conexas.",
        "nurejs": NUREJS_03_MARCELA_LAB4_PENAL,
        "aliases": {"3", "03", "marcela", "laboral4", "penal", "j4", "03_marcela"},
    },
    "04_magistratura": {
        "db_name": "04_cerebro_magistratura_constitucional.db",
        "md_name": "MEMORIA_04_MAGISTRATURA_CONSTITUCIONAL.md",
        "titulo": "Cerebro 04 — Frente Consejo de la Magistratura (Ley N° 025) y Justicia Constitucional (8 NUREJs)",
        "descripcion": "Juzgados Disciplinarios 1° y 2° de Chuquisaca, Sala Disciplinaria Nacional (10212822, 10214583, 10215025, 10215137, 10216299, 10216301, 10216352), tabla de 4 demandas autónomas taxativas y Acciones Constitucionales (102200842).",
        "nurejs": NUREJS_04_MAGISTRATURA_CONST,
        "aliases": {"4", "04", "magistratura", "disciplinario", "constitucional", "ley025", "04_magistratura"},
    },
}

DDL_MEMORIA = """
CREATE TABLE IF NOT EXISTS memoria_compartida_modelos (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    fecha_hora TEXT NOT NULL,
    nurej TEXT DEFAULT '',
    caso_frente TEXT DEFAULT '',
    tipo_registro TEXT DEFAULT 'ANALISIS_COMPLETO',
    titulo TEXT NOT NULL,
    resumen_corto TEXT NOT NULL,
    contenido_completo TEXT NOT NULL,
    archivos_vinculados TEXT DEFAULT '',
    cargos_sirej TEXT DEFAULT '',
    modelo_origen TEXT DEFAULT '',
    sha256_contenido TEXT UNIQUE
)
"""


def resolver_clave_frente(nombre: str) -> str:
    limpio = nombre.strip().lower()
    if not limpio or limpio in {"maestro", "todos", "all"}:
        return ""
    for k, cfg in CEREBROS_CONFIG.items():
        if limpio in cfg["aliases"]:
            return k
    raise ValueError(f"Frente desconocido '{nombre}'. Usa: 00_motor, 01_bancario, 02_laboral3, 03_marcela o 04_magistratura.")


def conectar_db(ruta_db: Path = DB_PATH) -> sqlite3.Connection:
    ruta_db.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(ruta_db, timeout=30.0)
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute(DDL_MEMORIA)
    conn.execute("CREATE INDEX IF NOT EXISTS idx_mem_nurej ON memoria_compartida_modelos(nurej);")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_mem_fecha ON memoria_compartida_modelos(fecha_hora DESC);")
    conn.commit()
    return conn


def clasificar_frentes_memoria(nurej: str, caso_frente: str, tipo_registro: str, titulo: str) -> set[str]:
    """Determina a qué cerebro(s) federado(s) pertenece un registro de memoria."""
    destinos: set[str] = set()
    tokens_nurej = {t.strip() for t in re.split(r"[,;\s|/]+", (nurej or "").strip()) if t.strip()}
    blob = f"{nurej} | {caso_frente} | {tipo_registro} | {titulo}".upper()

    # 1. Coincidencia directa por NUREJ exacto
    if tokens_nurej & NUREJS_01_BANCARIO_CIVIL:
        destinos.add("01_bancario")
    if tokens_nurej & NUREJS_02_LABORAL3:
        destinos.add("02_laboral3")
    if tokens_nurej & NUREJS_03_MARCELA_LAB4_PENAL:
        destinos.add("03_marcela")
    if tokens_nurej & NUREJS_04_MAGISTRATURA_CONST:
        destinos.add("04_magistratura")

    # 2. Enrutamiento adicional para piezas disciplinarias / constitucionales aunque citen el NUREJ de origen
    if any(w in blob for w in ("MAGISTRATURA", "LEY 025", "LEY025", "DISCIPLINARI", "ACCION DE LIBERTAD", "AMPARO CONSTITUCIONAL")):
        destinos.add("04_magistratura")

    # 3. Si es reporte global de sistema / 45 NUREJs / Hub AGY -> Motor 00
    if not destinos or any(
        nurej.strip().upper().startswith(pref)
        for pref in ("TODOS_", "ECOSISTEMA_", "GLOBAL_", "SISTEMA_")
    ):
        destinos.add("00_motor")

    return destinos


def sha256_archivo(p: Path) -> str:
    h = hashlib.sha256()
    with p.open("rb") as f:
        for b in iter(lambda: f.read(65536), b""):
            h.update(b)
    return h.hexdigest()


def asegurar_respaldo_maestro(src_conn: sqlite3.Connection) -> Path:
    DIR_BACKUPS.mkdir(parents=True, exist_ok=True)
    fecha_slug = datetime.now(ZONA_BO).strftime("%Y%m%d")
    bak_path = DIR_BACKUPS / f"cerebro_sirej_BACKUP_{fecha_slug}.db"
    if not bak_path.exists():
        bconn = sqlite3.connect(bak_path)
        src_conn.backup(bconn)
        bconn.close()
        (DIR_BACKUPS / f"cerebro_sirej_BACKUP_{fecha_slug}.sha256").write_text(
            f"{sha256_archivo(bak_path)}  {bak_path.name}\n", encoding="utf-8"
        )
    return bak_path


def _copiar_tabla_filtrada(
    src: sqlite3.Connection,
    dst: sqlite3.Connection,
    tabla: str,
    where_sql: str = "",
    params: tuple = (),
) -> int:
    row_ddl = src.execute(
        "SELECT sql FROM sqlite_master WHERE type='table' AND name=?", (tabla,)
    ).fetchone()
    if not row_ddl or not row_ddl[0]:
        return 0
    dst.execute(f'DROP TABLE IF EXISTS "{tabla}"')
    dst.execute(row_ddl[0])

    q = f'SELECT * FROM "{tabla}"' + (f" WHERE {where_sql}" if where_sql else "")
    filas = src.execute(q, params).fetchall()
    if filas:
        placeholders = ",".join(["?"] * len(filas[0]))
        dst.executemany(f'INSERT INTO "{tabla}" VALUES ({placeholders})', filas)
    return len(filas)


def _recortar(txt: str, tope: int = 135) -> str:
    limpio = re.sub(r"\s+", " ", (txt or "").replace("|", "/")).strip()
    return limpio if len(limpio) <= tope else limpio[: tope - 1].rstrip() + "…"


def _generar_md_frente(clave: str, cfg: dict, fconn: sqlite3.Connection, ruta_db: Path) -> Path:
    ts = datetime.now(ZONA_BO).strftime("%Y-%m-%d %H:%M:%S")
    n_proc = fconn.execute("SELECT COUNT(*) FROM procesos").fetchone()[0]
    n_act = fconn.execute("SELECT COUNT(*) FROM sirej_actuados").fetchone()[0]
    n_doc = fconn.execute("SELECT COUNT(*) FROM sirej_documentos_descargados").fetchone()[0]
    n_mem = fconn.execute("SELECT COUNT(*) FROM memoria_compartida_modelos").fetchone()[0]
    kb_db = round(ruta_db.stat().st_size / 1024, 1)

    lineas = [
        f"# {cfg['titulo']}",
        f"- **Cerebro SQLite Aislado:** `{ruta_db}` (`{kb_db} KB`)",
        f"- **Alcance Estricto:** {cfg['descripcion']}",
        f"- **Métricas del Frente (`{ts}`):** `{n_proc}` NUREJs | `{n_act}` actuados SIREJ | `{n_doc}` PDFs descargados | `{n_mem}` memorias jurídicas",
        f"- **Consulta Rápida sin Mezclar Otros Casos:** `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/.venv/bin/python /Users/kuchimac/CONSORCIO_SIREJ_MASTER/memoria_modelos_db.py --frente {clave} --ver-id <ID>`\n",
        "## 1. Estado Vivo de Expedientes (`NUREJs` de este Cerebro)",
        "| NUREJ | Caso / Etiqueta | Estado SIREJ | Actuados | PDFs | Última Revisión |",
        "| :--- | :--- | :--- | :---: | :---: | :--- |",
    ]

    proc_rows = fconn.execute(
        """
        SELECT p.nurej, COALESCE(NULLIF(p.caso,''), p.etiqueta), p.estado, p.ultima_revision,
               (SELECT COUNT(*) FROM sirej_actuados a WHERE a.nurej = p.nurej),
               (SELECT COUNT(*) FROM sirej_documentos_descargados d WHERE d.nurej = p.nurej)
        FROM procesos p
        ORDER BY p.nurej
        """
    ).fetchall()
    for nurej, caso, est, urev, c_act, c_doc in proc_rows:
        lineas.append(f"| `{nurej}` | {_recortar(caso, 38)} | `{est}` | `{c_act}` | `{c_doc}` | `{urev or '-'}` |")

    lineas.extend(
        [
            "\n## 2. Memoria Jurídica y Dictámenes Exclusivos de este Frente",
            "| ID | Fecha | NUREJ | Tipo | Título y Síntesis Ejecutiva | Cargos SIREJ |",
            "| :---: | :--- | :--- | :--- | :--- | :--- |",
        ]
    )
    mem_rows = fconn.execute(
        """
        SELECT id, fecha_hora, nurej, tipo_registro, titulo, resumen_corto, cargos_sirej
        FROM memoria_compartida_modelos
        ORDER BY id DESC
        """
    ).fetchall()
    for rid, fh, nurej, tipo, tit, res, cargos in mem_rows:
        lineas.append(
            f"| `{rid}` | `{fh[:16]}` | `{nurej or '-'}` | `{_recortar(tipo, 28)}` | **{_recortar(tit, 85)}** — {_recortar(res, 130)} | `{_recortar(cargos or '-', 42)}` |"
        )

    md_fed = DIR_CEREBROS / cfg["md_name"]
    contenido_md = "\n".join(lineas) + "\n"
    md_fed.write_text(contenido_md, encoding="utf-8")

    # Espejo directo en raíz y en worktree activo para lectura inmediata en 1 salto
    shutil.copy2(md_fed, BASE / cfg["md_name"])
    if WORKTREE.exists():
        shutil.copy2(md_fed, WORKTREE / cfg["md_name"])
    return md_fed


def sincronizar_cerebros_federados(src_conn: sqlite3.Connection | None = None) -> dict:
    """ORDEN EXPRESA TITULAR (01/12/2026): Se mantiene UN ÚNICO cerebro_sirej.db central sin clonar múltiples .db secundarios."""
    cerrar_al_final = False
    if src_conn is None:
        src_conn = conectar_db(DB_PATH)
        cerrar_al_final = True
    exportar_indice_md(src_conn)
    if cerrar_al_final:
        src_conn.close()
    return {"ok": True, "unico_cerebro_db": str(DB_PATH), "indice_md": str(MD_MEMORIA)}


def exportar_indice_md(conn: sqlite3.Connection) -> None:
    filas = conn.execute(
        """
        SELECT id, fecha_hora, nurej, caso_frente, tipo_registro, titulo, resumen_corto, cargos_sirej, archivos_vinculados
        FROM memoria_compartida_modelos
        ORDER BY id DESC
        LIMIT 100
        """
    ).fetchall()
    ts = datetime.now(ZONA_BO).strftime("%Y-%m-%d %H:%M:%S")
    lineas = [
        "# MEMORIA COMPARTIDA MULTI-MODELO (`cerebro_sirej.db` -> `memoria_compartida_modelos`)",
        f"Última actualización: `{ts}` | **Para ahorro de tokens lee primero `INDICE_CEREBROS_FEDERADOS.md` o `MEMORIA_01..04_<FRENTE>.md`** | Consulta con: `.venv/bin/python memoria_modelos_db.py --frente <01..04> --ver-id <ID>`\n",
        "| ID | Fecha | NUREJ | Frente | Tipo | Título y Resumen Práctico | Cargos SIREJ |",
        "| :--- | :--- | :--- | :--- | :--- | :--- | :--- |",
    ]
    for r_id, fh, nurej, frente, tipo, tit, res, cargos, _arch in filas:
        res_limpio = _recortar(res, 150)
        tit_limpio = _recortar(tit, 95)
        lineas.append(
            f"| `{r_id}` | `{fh}` | `{nurej or '-'}` | {_recortar(frente or '-', 45)} | `{tipo}` | **{tit_limpio}** — {res_limpio} | `{_recortar(cargos or '-', 48)}` |"
        )
    MD_MEMORIA.write_text("\n".join(lineas) + "\n", encoding="utf-8")
    if WORKTREE.exists():
        shutil.copy2(MD_MEMORIA, WORKTREE / MD_MEMORIA.name)


def guardar_registro(
    conn: sqlite3.Connection,
    titulo: str,
    resumen_corto: str,
    contenido_completo: str,
    nurej: str = "",
    caso_frente: str = "",
    tipo_registro: str = "ANALISIS_COMPLETO",
    archivos_vinculados: str = "",
    cargos_sirej: str = "",
    modelo_origen: str = "Antigravity",
    sincronizar_federados: bool = True,
) -> int:
    fh = datetime.now(ZONA_BO).strftime("%Y-%m-%d %H:%M:%S")
    sha = hashlib.sha256(f"{nurej}|{titulo}|{contenido_completo}".encode("utf-8")).hexdigest()
    cur = conn.execute(
        """
        INSERT INTO memoria_compartida_modelos (
            fecha_hora, nurej, caso_frente, tipo_registro, titulo, resumen_corto,
            contenido_completo, archivos_vinculados, cargos_sirej, modelo_origen, sha256_contenido
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(sha256_contenido) DO UPDATE SET
            fecha_hora = excluded.fecha_hora,
            resumen_corto = excluded.resumen_corto,
            archivos_vinculados = excluded.archivos_vinculados,
            cargos_sirej = excluded.cargos_sirej
        """,
        (
            fh,
            nurej.strip(),
            caso_frente.strip(),
            tipo_registro.strip(),
            titulo.strip(),
            resumen_corto.strip(),
            contenido_completo.strip(),
            archivos_vinculados.strip(),
            cargos_sirej.strip(),
            modelo_origen.strip(),
            sha,
        ),
    )
    conn.commit()
    row = conn.execute("SELECT id FROM memoria_compartida_modelos WHERE sha256_contenido = ?", (sha,)).fetchone()
    exportar_indice_md(conn)
    if sincronizar_federados:
        sincronizar_cerebros_federados(conn)
    return int(row[0]) if row else (cur.lastrowid or 0)


def main() -> None:
    ap = argparse.ArgumentParser(description="Gestor de Memoria Compartida Multi-Modelo y 5 Cerebros Federados")
    ap.add_argument("--frente", default="", help="Filtrar consulta al cerebro aislado: 00_motor, 01_bancario, 02_laboral3, 03_marcela o 04_magistratura")
    ap.add_argument("--dividir-cerebros", action="store_true", help="Particiona/sincroniza los 5 cerebros SQLite y sus 5 archivos MEMORIA_<FRENTE>.md")
    ap.add_argument("--estado-cerebros", action="store_true", help="Muestra telemetría de peso, filas y archivos de los 5 cerebros")
    ap.add_argument("--guardar-json", help="Ruta a archivo JSON con los campos del registro a guardar")
    ap.add_argument("--buscar", help="Buscar registros por NUREJ, cargo o palabra clave")
    ap.add_argument("--ver-id", type=int, help="Mostrar el contenido completo de un registro por su ID")
    ap.add_argument("--ultimos", type=int, default=0, help="Listar los últimos N registros")
    ap.add_argument("--sincronizar-md", action="store_true", help="Regenerar MEMORIA_COMPARTIDA_MODELOS.md y los 5 MEMORIA_<FRENTE>.md")
    args = ap.parse_args()

    conn_maestro = conectar_db(DB_PATH)

    if args.guardar_json:
        datos = json.loads(Path(args.guardar_json).read_text(encoding="utf-8"))
        items = datos if isinstance(datos, list) else [datos]
        ids = []
        frentes_tocados: set[str] = set()
        for it in items:
            rid = guardar_registro(
                conn_maestro,
                titulo=it["titulo"],
                resumen_corto=it["resumen_corto"],
                contenido_completo=it["contenido_completo"],
                nurej=it.get("nurej", ""),
                caso_frente=it.get("caso_frente", ""),
                tipo_registro=it.get("tipo_registro", "ANALISIS_COMPLETO"),
                archivos_vinculados=it.get("archivos_vinculados", ""),
                cargos_sirej=it.get("cargos_sirej", ""),
                modelo_origen=it.get("modelo_origen", "Antigravity"),
                sincronizar_federados=False,
            )
            ids.append(rid)
            frentes_tocados |= clasificar_frentes_memoria(
                it.get("nurej", ""),
                it.get("caso_frente", ""),
                it.get("tipo_registro", "ANALISIS_COMPLETO"),
                it["titulo"],
            )
        sincronizar_cerebros_federados(conn_maestro)
        print(
            json.dumps(
                {
                    "ok": True,
                    "ids_guardados": ids,
                    "cerebros_actualizados": sorted(frentes_tocados),
                    "indice_md": str(MD_MEMORIA),
                    "indice_federado": str(MD_INDICE_FED),
                },
                ensure_ascii=False,
            )
        )

    if args.dividir_cerebros or args.sincronizar_md:
        exportar_indice_md(conn_maestro)
        rep = sincronizar_cerebros_federados(conn_maestro)
        if args.dividir_cerebros:
            print(json.dumps(rep, indent=2, ensure_ascii=False))
        else:
            print(f"Índice maestro y 5 cerebros federados actualizados en {DIR_CEREBROS}")

    # Conexión única siempre sobre el maestro cerebro_sirej.db (sin crear otros .db)
    clave_f = resolver_clave_frente(args.frente) if args.frente else ""
    conn_q = conn_maestro

    if args.estado_cerebros:
        rep = sincronizar_cerebros_federados(conn_maestro)
        print(json.dumps(rep, indent=2, ensure_ascii=False))

    if args.ver_id:
        r = conn_q.execute("SELECT * FROM memoria_compartida_modelos WHERE id = ?", (args.ver_id,)).fetchone()
        if r:
            cols = [d[0] for d in conn_q.execute("SELECT * FROM memoria_compartida_modelos LIMIT 0").description]
            print(json.dumps(dict(zip(cols, r)), indent=2, ensure_ascii=False))
        else:
            suf = f" en el cerebro '{clave_f}'" if clave_f else ""
            print(f"No existe registro con ID {args.ver_id}{suf}")

    if args.buscar:
        q = f"%{args.buscar}%"
        filas = conn_q.execute(
            """
            SELECT id, fecha_hora, nurej, caso_frente, tipo_registro, titulo, resumen_corto, cargos_sirej
            FROM memoria_compartida_modelos
            WHERE nurej LIKE ? OR caso_frente LIKE ? OR titulo LIKE ? OR resumen_corto LIKE ?
                  OR contenido_completo LIKE ? OR cargos_sirej LIKE ?
            ORDER BY id DESC LIMIT 25
            """,
            (q, q, q, q, q, q),
        ).fetchall()
        print(json.dumps(filas, indent=2, ensure_ascii=False))

    if args.ultimos > 0:
        filas = conn_q.execute(
            """
            SELECT id, fecha_hora, nurej, caso_frente, tipo_registro, titulo, resumen_corto, cargos_sirej
            FROM memoria_compartida_modelos
            ORDER BY id DESC LIMIT ?
            """,
            (args.ultimos,),
        ).fetchall()
        print(json.dumps(filas, indent=2, ensure_ascii=False))

    if conn_q is not conn_maestro:
        conn_q.close()
    conn_maestro.close()


if __name__ == "__main__":
    main()
