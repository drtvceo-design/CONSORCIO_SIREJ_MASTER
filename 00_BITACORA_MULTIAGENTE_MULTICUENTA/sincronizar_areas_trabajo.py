#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Sincroniza y coordina áreas de trabajo, repositorios, rutas, parches y saneamiento.

Solo lectura sobre repositorios ajenos (git fetch + estado). Genera:
  09_AREAS_DE_TRABAJO_Y_REPOSITORIOS.md, 10_RUTAS.md, 11_PARCHES.md (+ parches/),
  12_SANEAMIENTO.md y estado_sincronizacion.json.
No hace push ni modifica repositorios distintos de CONSORCIO_SIREJ_MASTER.
"""
from __future__ import annotations

import json
import subprocess
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

TZ = ZoneInfo("America/La_Paz")
BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
OUT = BASE / "00_BITACORA_MULTIAGENTE_MULTICUENTA"
PARCHES = OUT / "parches"

AREAS_TRABAJO = [
    "/Users/kuchimac/Desktop/00_CENTRO_AUTOMATIZADO_PROCESOS_SKILLS_Y_CONECTORES/casrpeta mixta -impresiones- capturas-notas descargadas /escritorio antiguo/frnaklin",
    "/Users/kuchimac/Desktop/00_CENTRO_AUTOMATIZADO_PROCESOS_SKILLS_Y_CONECTORES/casrpeta mixta -impresiones- capturas-notas descargadas /leyes ",
    "/Users/kuchimac/Desktop/Nueva carpeta con ítems/casos civiles no bancarios /DESALOJO JUZGADO 9",
    "/Users/kuchimac/Desktop/Nueva carpeta con ítems/casos civiles no bancarios /Franklin Rojas",
    "/Users/kuchimac/Desktop/Nueva carpeta con ítems/descargas whatsapp/descargas juzgado 9",
    "/Users/kuchimac/Desktop/Nueva carpeta con ítems/descargas whatsapp/descargas juzgado laboral 3  copia/descargas juzgado 9",
    "/Users/kuchimac/Desktop/Nueva carpeta con ítems/descargas whatsapp/juzgado 8-9",
]

REPOS = [
    "/Users/kuchimac/CONSORCIO_SIREJ_MASTER",
    "/Users/kuchimac/Desktop/Nueva carpeta con ítems/descargas whatsapp/descargas juzgado 9",
    "/Users/kuchimac/Desktop/Nueva carpeta con ítems/casos civiles no bancarios /orlando palacios ",
    "/Users/kuchimac/Desktop/Nueva carpeta con ítems/procesos laborales /milton",
    "/Users/kuchimac/.gemini/antigravity/scratch/00_PROYECTOS_POR_NUREJ/02_CUENTA_DELATAPIAEMIR_LABORALES_Y_SOCIAL",
    "/Users/kuchimac/.gemini/antigravity/scratch/00_PROYECTOS_POR_NUREJ/03_CUENTA_DRIGNACIODELATV_POKONAS_PALACIOS_CIVILES_PENALES",
    "/Users/kuchimac/.gemini/antigravity/scratch/Milton_Chavez",
    "/Users/kuchimac/.gemini/antigravity/scratch/00_ECOSISTEMA_GLOBAL_PROYECTOS_Y_BOVEDA/06_KUCHIUYAS_JABANCHO_ARTE_Y_KARAPANZA_ECOMMERCE/GitHub_Biblioteca_Kuchiuya",
    "/Users/kuchimac/GitHub/drtapia-voz",
    "/Users/kuchimac/GitHub/REPOSITORIO-codigo",
    "/Users/kuchimac/proyectos/consorcio-master",
    "/Users/kuchimac/antigravity-gemini-gateway",
]

RUTAS = [
    ("Raíz del gestor SIREJ", "/Users/kuchimac/CONSORCIO_SIREJ_MASTER"),
    ("Base de datos de estado", "/Users/kuchimac/CONSORCIO_SIREJ_MASTER/cerebro_sirej.db"),
    ("Estado vivo legible", "/Users/kuchimac/CONSORCIO_SIREJ_MASTER/MEMORIA_ESTADO_ACTUAL.md"),
    ("Memoria compartida (MD)", "/Users/kuchimac/CONSORCIO_SIREJ_MASTER/MEMORIA_COMPARTIDA_MODELOS.md"),
    ("Bitácora multiagente", str(OUT)),
    ("Agentes especialistas", "/Users/kuchimac/CONSORCIO_SIREJ_MASTER/.agent/especialistas"),
    ("Agentes por NUREJ", "/Users/kuchimac/CONSORCIO_SIREJ_MASTER/.agent/especialistas/por_nurej"),
    ("Workflows", "/Users/kuchimac/CONSORCIO_SIREJ_MASTER/.agent/workflows"),
    ("Pruebas", "/Users/kuchimac/CONSORCIO_SIREJ_MASTER/tests"),
    ("Configuración depuración", "/Users/kuchimac/CONSORCIO_SIREJ_MASTER/.vscode/launch.json"),
    ("Python del entorno", "/Users/kuchimac/CONSORCIO_SIREJ_MASTER/.venv/bin/python"),
    ("Carpeta Roja (impresión)", "/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS"),
    ("Descargas SIREJ", "/Users/kuchimac/Desktop/Sirej Descargas"),
    ("Perfil Chrome SIREJ (no versionar)", "/Users/kuchimac/sirej_chrome_perfil_fijo"),
    ("Plugins", "/Users/kuchimac/.gemini/config/plugins"),
    ("Skills de usuario", "/Users/kuchimac/.gemini/config/skills"),
    ("Proyectos por NUREJ", "/Users/kuchimac/.gemini/antigravity/scratch/00_PROYECTOS_POR_NUREJ"),
    ("Bóveda Saga Kuchiuya (separada de litigios)", "/Users/kuchimac/.gemini/antigravity/scratch/00_BOVEDA_CENTRAL_SAGA_KUCHIUYA_ARIPLANTEATER"),
    ("Voz jurídica AVA", "/Users/kuchimac/.gemini/antigravity/scratch/voz_juridica"),
]


def sh(args: list[str], cwd: str | None = None, timeout: int = 60) -> str:
    try:
        r = subprocess.run(args, cwd=cwd, capture_output=True, text=True, timeout=timeout)
        return r.stdout.strip()
    except Exception as e:
        return f"ERROR: {e}"


def estado_repo(path: str) -> dict:
    p = Path(path)
    if not (p / ".git").exists():
        return {"ruta": path, "existe": p.exists(), "git": False}
    sh(["git", "fetch", "--quiet", "--all"], cwd=path, timeout=90)
    rama = sh(["git", "rev-parse", "--abbrev-ref", "HEAD"], cwd=path)
    remoto = sh(["git", "remote", "get-url", "origin"], cwd=path)
    sb = sh(["git", "status", "-sb", "--porcelain=v1"], cwd=path).splitlines()
    cabecera = sb[0] if sb else ""
    cambios = len(sb) - 1 if sb else 0
    ult = sh(["git", "log", "-1", "--format=%h|%ci|%s"], cwd=path)
    hoy = datetime.now(TZ).strftime("%Y-%m-%d")
    commits_hoy = [l for l in sh(["git", "log", f"--since={hoy} 00:00", "--format=%h"], cwd=path).splitlines() if l]
    worktrees = [l.split()[0] for l in sh(["git", "worktree", "list"], cwd=path).splitlines()[1:]]
    return {"ruta": path, "existe": True, "git": True, "rama": rama, "remoto": remoto or "(sin remoto)",
            "sincronia": cabecera.replace("## ", ""), "cambios_pendientes": cambios,
            "ultimo_commit": ult, "commits_hoy": commits_hoy, "worktrees": worktrees}


def generar_parches(repos: list[dict]) -> list[dict]:
    PARCHES.mkdir(parents=True, exist_ok=True)
    hoy = datetime.now(TZ).strftime("%Y%m%d")
    res = []
    for r in repos:
        if not r.get("git") or not r["commits_hoy"]:
            continue
        nombre = Path(r["ruta"]).name.strip().replace(" ", "_") or "repo"
        destino = PARCHES / f"{hoy}_{nombre}"
        destino.mkdir(parents=True, exist_ok=True)
        primero = r["commits_hoy"][-1]
        base = sh(["git", "rev-parse", f"{primero}^"], cwd=r["ruta"])
        rango = f"{base}..HEAD" if base and not base.startswith(("ERROR", "fatal")) and "unknown" not in base else "--root"
        args = ["git", "format-patch", "--no-binary", "-o", str(destino)]
        args += [rango] if rango != "--root" else ["--root", "HEAD"]
        args += ["--", "*.py", "*.md", "*.ini", "*.toml", "*.yml", "*.yaml", "*.sh", ".gitignore", ".vscode/*.json"]
        sh(args, cwd=r["ruta"], timeout=180)
        archivos = sorted(destino.glob("*.patch"))
        for a in list(archivos):
            if a.stat().st_size > 3 * 1024 * 1024 or a.stat().st_size == 0:
                a.unlink()
                archivos.remove(a)
        if not archivos:
            destino.rmdir()
            continue
        res.append({"repo": r["ruta"], "carpeta": str(destino), "parches": [a.name for a in archivos],
                    "kb": round(sum(a.stat().st_size for a in archivos) / 1024, 1)})
    return res


def tabla(enc: list[str], filas: list[list]) -> str:
    out = ["| " + " | ".join(enc) + " |", "| " + " | ".join("---" for _ in enc) + " |"]
    out += ["| " + " | ".join(str(c).replace("|", "/") for c in f) + " |" for f in filas]
    return "\n".join(out)


def main() -> dict:
    sello = datetime.now(TZ).strftime("%Y-%m-%d %H:%M:%S %z")
    repos = [estado_repo(r) for r in REPOS]
    areas = [{"ruta": a, "existe": Path(a).exists(), "git": (Path(a) / ".git").exists(),
              "archivos": sum(1 for _ in Path(a).glob("*")) if Path(a).exists() else 0} for a in AREAS_TRABAJO]
    parches = generar_parches(repos)

    # 09
    md = ["# 09. Áreas de Trabajo y Repositorios", f"_Actualizado: {sello}_", "",
          "## Áreas de trabajo activas del IDE",
          tabla(["Área", "Existe", "Git", "Elementos"], [[f"`{a['ruta']}`", "sí" if a["existe"] else "NO", "sí" if a["git"] else "-", a["archivos"]] for a in areas]),
          "", "## Repositorios git",
          tabla(["Repositorio", "Rama", "Remoto", "Sincronía", "Pendientes", "Commits hoy", "Último commit"],
                [[f"`{Path(r['ruta']).name.strip()}`", r.get("rama", "-"), r.get("remoto", "-"), r.get("sincronia", "-"),
                  r.get("cambios_pendientes", "-"), len(r.get("commits_hoy", [])), r.get("ultimo_commit", "-")] for r in repos]),
          "", "## Worktrees",
          "\n".join(f"- `{w}` (de `{Path(r['ruta']).name}`)" for r in repos for w in r.get("worktrees", [])) or "_Ninguno_",
          "", "> [!NOTE]", "> La sincronización es de solo lectura (fetch + estado). El push solo se hace en repositorios autorizados por el titular."]
    (OUT / "09_AREAS_DE_TRABAJO_Y_REPOSITORIOS.md").write_text("\n".join(md) + "\n", encoding="utf-8")

    # 10
    md = ["# 10. Rutas Verificadas", f"_Actualizado: {sello}_", "",
          tabla(["Ruta", "Ubicación", "Existe"], [[n, f"`{p}`", "sí" if Path(p).exists() else "NO"] for n, p in RUTAS])]
    (OUT / "10_RUTAS.md").write_text("\n".join(md) + "\n", encoding="utf-8")

    # 11
    md = ["# 11. Parches del Día", f"_Actualizado: {sello}_", "",
          "Parches de código y configuración (`.py`, `.md`, `.ini`, `.yml`, `.sh`, `.gitignore`, `.vscode`) con `git format-patch --no-binary`; se descartan parches mayores a 3 MB. PDFs, imágenes y bases de datos viajan por git, no por parche.",
          "Aplicar en otra copia: `git am <carpeta>/*.patch`.", ""]
    md += [tabla(["Repositorio", "Carpeta", "Parches", "KB"],
                 [[f"`{Path(p['repo']).name.strip()}`", f"`parches/{Path(p['carpeta']).name}`", len(p["parches"]), p["kb"]] for p in parches])] if parches else ["_Sin commits hoy._"]
    (OUT / "11_PARCHES.md").write_text("\n".join(md) + "\n", encoding="utf-8")

    estado = {"sello": sello, "areas": areas, "repos": repos, "parches": parches}
    (OUT / "estado_sincronizacion.json").write_text(json.dumps(estado, ensure_ascii=False, indent=2), encoding="utf-8")
    return {"sello": sello, "areas_ok": sum(a["existe"] for a in areas), "areas": len(areas),
            "repos": len(repos), "repos_con_pendientes": sum(1 for r in repos if r.get("cambios_pendientes")),
            "parches": sum(len(p["parches"]) for p in parches),
            "rutas_faltantes": [n for n, p in RUTAS if not Path(p).exists()]}


if __name__ == "__main__":
    print(json.dumps(main(), ensure_ascii=False, indent=2))
