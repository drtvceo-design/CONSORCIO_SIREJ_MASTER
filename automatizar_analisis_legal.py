#!/usr/bin/env python3
import csv
import json
import os
import subprocess
import sys
from pathlib import Path

BASE = Path.home() / "CONSORCIO_SIREJ_MASTER"
ENTRADA = BASE / "documentos_entrada"
SALIDA = BASE / "reportes_auditoria"
ESQUEMA = BASE / "esquema_auditoria_legal.json"
AGY_BIN = str(Path.home() / ".local/bin/agy-api")
EFFORT = os.environ.get("AGY_EFFORT", "high")
EXTENSIONES = {".pdf", ".txt", ".md", ".png", ".jpg", ".jpeg"}

def _extraer_texto_pdf(ruta: Path) -> str:
    if ruta.suffix.lower() != ".pdf":
        return ""
    try:
        from pypdf import PdfReader
        rd = PdfReader(str(ruta))
        partes = [f"--- PAGINA {i} ---\n{(pg.extract_text() or '').strip()}" for i, pg in enumerate(rd.pages, 1)]
        txt = "\n\n".join(partes).strip()
        return txt[:28000]
    except Exception:
        return ""


def auditar(ruta: Path) -> dict:
    texto_pdf = _extraer_texto_pdf(ruta)
    if len(texto_pdf) >= 30:
        prompt = (
            f"Audita íntegramente el documento '{ruta.name}' aplicando las reglas de GEMINI.md. "
            "Extrae NUREJ, juzgado o sala, fojas, fechas, plazos críticos, vicios de nulidad, "
            "contradicciones, normas bolivianas aplicables y la acción procesal inmediata. "
            "Si un dato no aparece, escribe 'NO CONSTA EN EL DOCUMENTO'. "
            "Si el texto solo contiene encabezado vacío o un punto (ej. 'Sistema de Registro Judicial SIREJ .'), "
            "repórtalo expresamente como posible AUTO/RESOLUCIÓN EN BLANCO O ESCANEO SIN OCR.\n\n"
            f"CONTENIDO EXTRAÍDO DE '{ruta.name}':\n{texto_pdf}"
        )
    else:
        prompt = (
            f"Lee y audita íntegramente el archivo '{ruta}' aplicando las reglas de GEMINI.md. "
            "Extrae NUREJ, juzgado o sala, fojas, fechas, plazos críticos, vicios de nulidad, "
            "contradicciones, normas bolivianas aplicables y la acción procesal inmediata. "
            "Si un dato no aparece, escribe 'NO CONSTA EN EL DOCUMENTO'."
        )
    cmd = [
        AGY_BIN, "-p", prompt,
        "--output-format", "json",
        "--json-schema", str(ESQUEMA),
        "--effort", EFFORT,
    ]
    env = os.environ.copy()
    env["PATH"] = f"{Path.home()}/.local/bin:{Path.home()}/.gemini/bin:{env.get('PATH', '')}"
    proc = subprocess.run(cmd, cwd=str(BASE), capture_output=True, text=True, env=env, timeout=180)
    if proc.returncode != 0:
        return {"archivo": ruta.name, "estado": "ERROR", "error": proc.stderr.strip() or proc.stdout.strip(), "resultado": {}}
    try:
        data = json.loads(proc.stdout)
        res = data.get("structured_output") or {}
        return {
            "archivo": ruta.name,
            "estado": data.get("status", "OK"),
            "tokens": data.get("usage", {}).get("total_tokens", 0),
            "resultado": res,
        }
    except Exception:
        return {"archivo": ruta.name, "estado": "TEXTO_PLANO", "tokens": 0, "resultado": {"resumen_ejecutivo": proc.stdout.strip()}}

def _puntaje_urgencia(item: dict) -> tuple:
    r = item.get("resultado") or {}
    plazo = str(r.get("plazo_critico") or "").upper()
    if any(k in plazo for k in ("24H", "24 H", "HOY", "VENC", "INMEDIAT", "1 DIA", "1 DÍA", "EXHORTO")):
        prio = 0
    elif any(k in plazo for k in ("48H", "48 H", "72H", "72 H", "2 DIA", "3 DIA", "3 DÍA", "URGENTE")):
        prio = 1
    elif plazo and "NO CONSTA" not in plazo:
        prio = 2
    else:
        prio = 3
    return (prio, plazo, item.get("archivo", ""))


def main():
    global EFFORT
    import argparse
    import re
    from concurrent.futures import ThreadPoolExecutor, as_completed

    ap = argparse.ArgumentParser(description="Auditoría Legal Automatizada sobre documentos_entrada/")
    ap.add_argument("--solo-nuevos", action="store_true", help="Analiza archivos sin *_auditoria.json exitoso previo (reintenta ERROR)")
    ap.add_argument("--workers", type=int, default=2, help="Hilos paralelos para agy-api (defecto 2)")
    ap.add_argument("--desde-fecha", type=str, default="", help="Filtra archivos SIREJ con fecha >= YYYYMMDD (ej. 20261101)")
    ap.add_argument("--limite", type=int, default=0, help="Límite opcional de archivos a analizar en esta corrida (0 = todos)")
    ap.add_argument("--effort", type=str, default="low", help="Nivel de esfuerzo agy-api (low/high)")
    args = ap.parse_args()
    EFFORT = "low" if args.effort == "medium" else args.effort

    ENTRADA.mkdir(parents=True, exist_ok=True)
    SALIDA.mkdir(parents=True, exist_ok=True)
    candidatos = sorted(p for p in ENTRADA.rglob("*") if p.is_file() and p.suffix.lower() in EXTENSIONES)

    # Deduplicar por clave SIREJ_<NUREJ>_<FUENTE>_<FECHA>_<UID8> sin borrar nada en disco
    # y priorizar los más recientes primero (noviembre 2026 al frente).
    def _clave_dedup(p: Path) -> str:
        m = re.match(r"^(SIREJ_[^_]+_[^_]+_20\d{6}_[0-9a-f]{8})_", p.stem)
        return m.group(1) if m else p.stem

    def _sha_sufijo(p: Path) -> str:
        m = re.search(r"_([0-9a-f]{8})$", p.stem)
        return m.group(1) if m else ""

    def _fecha_orden(p: Path) -> str:
        m = re.search(r"_(20\d{6})_", p.stem)
        return m.group(1) if m else "00000000"

    ya_claves_reportadas = set()
    ya_archivos_ok = set()
    if args.solo_nuevos:
        for rp in SALIDA.glob("*_auditoria.json"):
            try:
                est_prev = json.loads(rp.read_text(encoding="utf-8")).get("estado", "")
            except Exception:
                est_prev = ""
            if est_prev == "ERROR" or not est_prev:
                continue
            ya_archivos_ok.add(rp.name)
            m = re.match(r"^(SIREJ_[^_]+_[^_]+_20\d{6}_[0-9a-f]{8})_", rp.stem)
            ya_claves_reportadas.add(m.group(1) if m else rp.stem.replace("_auditoria", ""))

    archivos = []
    vistas = set()
    vistas_sha = set()
    for p in sorted(candidatos, key=lambda x: (_fecha_orden(x), x.name), reverse=True):
        if args.desde_fecha and _fecha_orden(p) < args.desde_fecha:
            continue
        ck = _clave_dedup(p)
        sh = _sha_sufijo(p)
        if ck in vistas or (sh and sh in vistas_sha):
            continue
        if args.solo_nuevos and (ck in ya_claves_reportadas or f"{p.stem}_auditoria.json" in ya_archivos_ok):
            continue
        vistas.add(ck)
        if sh:
            vistas_sha.add(sh)
        archivos.append(p)

    if args.limite > 0:
        archivos = archivos[:args.limite]

    if not archivos:
        print(f"Sin archivos nuevos por analizar en:\n{ENTRADA}")
        sys.exit(0)

    print(f"Iniciando análisis legal de {len(archivos)} PDFs nuevos (workers={args.workers}, effort={EFFORT})...", flush=True)
    consolidado = []
    if args.workers <= 1:
        for i, archivo in enumerate(archivos, 1):
            print(f"[{i}/{len(archivos)}] Analizando: {archivo.name} ...", flush=True)
            item = auditar(archivo)
            consolidado.append(item)
            (SALIDA / f"{archivo.stem}_auditoria.json").write_text(json.dumps(item, ensure_ascii=False, indent=2), encoding="utf-8")
    else:
        completados = 0
        with ThreadPoolExecutor(max_workers=args.workers) as pool:
            fut_map = {pool.submit(auditar, arch): arch for arch in archivos}
            for fut in as_completed(fut_map):
                archivo = fut_map[fut]
                completados += 1
                try:
                    item = fut.result()
                except Exception as exc:
                    item = {"archivo": archivo.name, "estado": "ERROR", "error": str(exc), "resultado": {}}
                consolidado.append(item)
                (SALIDA / f"{archivo.stem}_auditoria.json").write_text(json.dumps(item, ensure_ascii=False, indent=2), encoding="utf-8")
                r_tmp = item.get("resultado") or {}
                print(
                    f"[{completados}/{len(archivos)}] {archivo.name} -> {item.get('estado')} | "
                    f"NUREJ={r_tmp.get('nurej','?')} | Plazo={str(r_tmp.get('plazo_critico',''))[:45]}",
                    flush=True,
                )

    # Incorporar reportes previos al consolidado y ordenar por urgencia de plazo fatal
    todos_reportes = []
    for rp in sorted(SALIDA.glob("*_auditoria.json")):
        try:
            todos_reportes.append(json.loads(rp.read_text(encoding="utf-8")))
        except Exception:
            pass
    if not todos_reportes:
        todos_reportes = consolidado
    todos_reportes.sort(key=_puntaje_urgencia)

    with (SALIDA / "TABLA_CONSOLIDADA.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Archivo", "Estado", "NUREJ", "Juzgado/Sala", "Tipo", "Plazo Crítico", "Acción Inmediata", "Tokens"])
        for x in todos_reportes:
            r = x.get("resultado", {})
            w.writerow([x["archivo"], x["estado"], r.get("nurej", ""), r.get("juzgado_o_sala", ""), r.get("tipo_documento", ""), r.get("plazo_critico", ""), r.get("accion_inmediata", ""), x.get("tokens", 0)])

    md = ["# INFORME CONSOLIDADO DE AUDITORÍA LEGAL (ORDENADO POR URGENCIA DE PLAZO FATAL)\n"]
    for x in todos_reportes:
        r = x.get("resultado", {})
        md.append(f"## {x['archivo']} — NUREJ: {r.get('nurej', 'NO CONSTA')}")
        md.append(f"- **Instancia:** {r.get('juzgado_o_sala', 'NO CONSTA')}")
        md.append(f"- **Tipo:** {r.get('tipo_documento', 'NO CONSTA')}")
        md.append(f"- **Plazo crítico:** {r.get('plazo_critico', 'NO CONSTA')}")
        md.append(f"- **Acción inmediata:** {r.get('accion_inmediata', 'NO CONSTA')}")
        md.append(f"- **Resumen:** {r.get('resumen_ejecutivo', x.get('error', ''))}")
        if r.get("vicios_o_contradicciones"):
            md.append("- **Vicios / Contradicciones:**")
            for v in r["vicios_o_contradicciones"]:
                md.append(f"  - {v}")
        md.append("")
    (SALIDA / "INFORME_CONSOLIDADO.md").write_text("\n".join(md), encoding="utf-8")
    print(f"\nLISTO. {len(todos_reportes)} reportes consolidados en: {SALIDA}", flush=True)

if __name__ == "__main__":
    main()
