#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Memoria Compartida Multi-Modelo en SQLite (cerebro_sirej.db).
Guarda el texto completo de análisis, hallazgos, cargos SIREJ y memoriales generados
para que todos los modelos (Gemini, Antigravity, Claude, subagentes) accedan y recuerden
el contenido íntegro aunque en el chat se responda corto, concreto y práctico.
"""
import argparse
import hashlib
import json
import sqlite3
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

ZONA_BO = ZoneInfo("America/La_Paz")
BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
DB_PATH = BASE / "cerebro_sirej.db"
MD_MEMORIA = BASE / "MEMORIA_COMPARTIDA_MODELOS.md"


def conectar_db() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH, timeout=30.0)
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute(
        """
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
    )
    conn.execute("CREATE INDEX IF NOT EXISTS idx_mem_nurej ON memoria_compartida_modelos(nurej);")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_mem_fecha ON memoria_compartida_modelos(fecha_hora DESC);")
    conn.commit()
    return conn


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
        f"Última actualización: `{ts}` | Consulta texto íntegro con: `.venv/bin/python memoria_modelos_db.py --ver-id <ID>` o `--buscar <texto>`\n",
        "| ID | Fecha | NUREJ | Frente | Tipo | Título y Resumen Práctico | Cargos SIREJ |",
        "| :--- | :--- | :--- | :--- | :--- | :--- | :--- |",
    ]
    for r_id, fh, nurej, frente, tipo, tit, res, cargos, _arch in filas:
        res_limpio = res.replace("\n", " ").replace("|", "/")
        tit_limpio = tit.replace("\n", " ").replace("|", "/")
        lineas.append(
            f"| `{r_id}` | `{fh}` | `{nurej or '-'}` | {frente or '-'} | `{tipo}` | **{tit_limpio}** — {res_limpio} | `{cargos or '-'}` |"
        )
    MD_MEMORIA.write_text("\n".join(lineas) + "\n", encoding="utf-8")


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
    return int(row[0]) if row else (cur.lastrowid or 0)


def main() -> None:
    ap = argparse.ArgumentParser(description="Gestor de Memoria Compartida Multi-Modelo en cerebro_sirej.db")
    ap.add_argument("--guardar-json", help="Ruta a archivo JSON con los campos del registro a guardar")
    ap.add_argument("--buscar", help="Buscar registros por NUREJ, cargo o palabra clave")
    ap.add_argument("--ver-id", type=int, help="Mostrar el contenido completo de un registro por su ID")
    ap.add_argument("--ultimos", type=int, default=0, help="Listar los últimos N registros")
    ap.add_argument("--sincronizar-md", action="store_true", help="Regenerar MEMORIA_COMPARTIDA_MODELOS.md")
    args = ap.parse_args()

    conn = conectar_db()
    if args.guardar_json:
        datos = json.loads(Path(args.guardar_json).read_text(encoding="utf-8"))
        items = datos if isinstance(datos, list) else [datos]
        ids = []
        for it in items:
            rid = guardar_registro(
                conn,
                titulo=it["titulo"],
                resumen_corto=it["resumen_corto"],
                contenido_completo=it["contenido_completo"],
                nurej=it.get("nurej", ""),
                caso_frente=it.get("caso_frente", ""),
                tipo_registro=it.get("tipo_registro", "ANALISIS_COMPLETO"),
                archivos_vinculados=it.get("archivos_vinculados", ""),
                cargos_sirej=it.get("cargos_sirej", ""),
                modelo_origen=it.get("modelo_origen", "Antigravity"),
            )
            ids.append(rid)
        print(json.dumps({"ok": True, "ids_guardados": ids, "indice_md": str(MD_MEMORIA)}, ensure_ascii=False))

    if args.ver_id:
        r = conn.execute("SELECT * FROM memoria_compartida_modelos WHERE id = ?", (args.ver_id,)).fetchone()
        if r:
            cols = [d[0] for d in conn.execute("SELECT * FROM memoria_compartida_modelos LIMIT 0").description]
            print(json.dumps(dict(zip(cols, r)), indent=2, ensure_ascii=False))
        else:
            print(f"No existe registro con ID {args.ver_id}")

    if args.buscar:
        q = f"%{args.buscar}%"
        filas = conn.execute(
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
        filas = conn.execute(
            """
            SELECT id, fecha_hora, nurej, caso_frente, tipo_registro, titulo, resumen_corto, cargos_sirej
            FROM memoria_compartida_modelos
            ORDER BY id DESC LIMIT ?
            """,
            (args.ultimos,),
        ).fetchall()
        print(json.dumps(filas, indent=2, ensure_ascii=False))

    if args.sincronizar_md:
        exportar_indice_md(conn)
        print(f"Índice actualizado en {MD_MEMORIA}")

    conn.close()


if __name__ == "__main__":
    main()
