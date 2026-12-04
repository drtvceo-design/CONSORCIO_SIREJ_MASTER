#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generador de la Bitácora Multiagente y Multicuenta del Consorcio.

Escanea plugins, skills, agentes, scripts, cuentas conectadas, commits y memoria
compartida (cerebro_sirej.db) y regenera los archivos Markdown de la bitácora.
No lee ni escribe credenciales: solo nombres de cuentas y estado de conexión.

Uso:  .venv/bin/python 00_BITACORA_MULTIAGENTE_MULTICUENTA/generar_bitacora.py [--nota "texto"]
"""
from __future__ import annotations

import argparse
import html
import json
import py_compile
import re
import sqlite3
import subprocess
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

TZ = ZoneInfo("America/La_Paz")
BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
OUT = BASE / "00_BITACORA_MULTIAGENTE_MULTICUENTA"
PLUGINS = Path("/Users/kuchimac/.gemini/config/plugins")
SKILLS_USER = Path("/Users/kuchimac/.gemini/config/skills")
SKILLS_BUILTIN = Path("/Users/kuchimac/.gemini/antigravity/builtin/skills")
AGENTS_USER = Path("/Users/kuchimac/.gemini/config/agents")
DB = BASE / "cerebro_sirej.db"
ESTADO_CUENTAS = OUT / "estado_cuentas.json"

CUENTAS_GMAIL = [
    ("drtvceo@gmail.com", "Cuenta principal: Escudo Bancario, Ejecutivos Civiles, Fideicomiso, plugins Google OAuth"),
    ("drtapiavargas@gmail.com", "Ecosistema creativo y repositorios"),
    ("drignaciodelatv@gmail.com", "Ecosistema creativo / redes"),
    ("drdelatapia@gmail.com", "Ecosistema creativo / redes"),
    ("repositorios.panacea@gmail.com", "Repositorios Panacea"),
    ("delatapiaemir@gmail.com", "Cuenta familiar / Google One"),
]


def ahora() -> datetime:
    return datetime.now(TZ)


def frontmatter(path: Path) -> dict:
    try:
        txt = path.read_text(encoding="utf-8", errors="ignore")
    except Exception:
        return {}
    m = re.match(r"^---\s*\n(.*?)\n---", txt, re.S)
    if not m:
        return {}
    data = {}
    for linea in m.group(1).splitlines():
        if ":" in linea and not linea.startswith(" "):
            k, v = linea.split(":", 1)
            data[k.strip()] = v.strip().strip('"').strip("'")
    return data


def corta(texto: str, n: int = 160) -> str:
    texto = " ".join((texto or "").split())
    return texto if len(texto) <= n else texto[: n - 3] + "..."


def tabla(encabezados: list[str], filas: list[list[str]]) -> str:
    out = ["| " + " | ".join(encabezados) + " |", "| " + " | ".join("---" for _ in encabezados) + " |"]
    for f in filas:
        out.append("| " + " | ".join(str(c).replace("|", "/") for c in f) + " |")
    return "\n".join(out)


# ----------------------------- CENSOS -----------------------------

def censo_plugins() -> list[dict]:
    res = []
    for d in sorted(p for p in PLUGINS.iterdir() if p.is_dir()):
        skills = sorted(d.glob("skills/*/SKILL.md"))
        agentes = sorted(d.glob("agents/*.md"))
        reglas = sorted(d.glob("rules/*.md"))
        conectores = sorted(d.glob("connectors/*.py"))
        meta = {}
        for cand in (d / "plugin.json", d / ".plugin.json", d / "manifest.json"):
            if cand.exists():
                try:
                    meta = json.loads(cand.read_text(encoding="utf-8"))
                except Exception:
                    pass
                break
        res.append({
            "plugin": d.name,
            "descripcion": corta(meta.get("description", ""), 120),
            "skills": [s.parent.name for s in skills],
            "agentes": [a.stem for a in agentes],
            "reglas": len(reglas),
            "conectores": [c.name for c in conectores],
            "mcp": (d / "mcp.json").exists() or (d / ".mcp.json").exists(),
        })
    return res


def censo_skills() -> list[dict]:
    res = []
    fuentes = [("plugin", p) for p in PLUGINS.glob("*/skills/*/SKILL.md")]
    fuentes += [("usuario", p) for p in SKILLS_USER.glob("*/SKILL.md")]
    fuentes += [("integrada", p) for p in SKILLS_BUILTIN.glob("*/SKILL.md")]
    for origen, p in sorted(fuentes, key=lambda x: (x[0], str(x[1]))):
        fm = frontmatter(p)
        plugin = p.parts[p.parts.index("plugins") + 1] if "plugins" in p.parts else "-"
        res.append({
            "origen": origen,
            "plugin": plugin,
            "nombre": fm.get("name", p.parent.name),
            "descripcion": corta(fm.get("description", ""), 150),
            "ruta": str(p),
        })
    return res


def censo_agentes() -> list[dict]:
    res = []
    for p in sorted(PLUGINS.glob("*/agents/*.md")):
        fm = frontmatter(p)
        res.append({"tipo": "Subagente de plugin", "nombre": fm.get("name", p.stem),
                    "fuente": p.parts[p.parts.index("plugins") + 1], "descripcion": corta(fm.get("description", ""), 150), "ruta": str(p)})
    if AGENTS_USER.exists():
        for p in sorted(AGENTS_USER.glob("**/*.md")):
            fm = frontmatter(p)
            res.append({"tipo": "Subagente de usuario", "nombre": fm.get("name", p.stem), "fuente": "config/agents",
                        "descripcion": corta(fm.get("description", ""), 150), "ruta": str(p)})
    for p in sorted((BASE / ".agent/especialistas").glob("*.md")):
        fm = frontmatter(p)
        primera = next((l.strip("# ").strip() for l in p.read_text(encoding="utf-8", errors="ignore").splitlines() if l.startswith("#")), p.stem)
        res.append({"tipo": "Especialista transversal", "nombre": fm.get("name", p.stem), "fuente": ".agent/especialistas",
                    "descripcion": corta(fm.get("description", primera), 150), "ruta": str(p)})
    for p in sorted((BASE / ".agent/especialistas/por_nurej").glob("*.md")):
        fm = frontmatter(p)
        res.append({"tipo": "Agente 1 por NUREJ", "nombre": fm.get("name", p.stem), "fuente": "por_nurej",
                    "descripcion": corta(fm.get("description", ""), 150), "ruta": str(p)})
    for p in sorted((BASE / ".agent/workflows").glob("*.md")):
        fm = frontmatter(p)
        res.append({"tipo": "Workflow (/comando)", "nombre": "/" + p.stem, "fuente": ".agent/workflows",
                    "descripcion": corta(fm.get("description", ""), 150), "ruta": str(p)})
    return res


def censo_scripts() -> list[dict]:
    res = []
    for p in sorted(BASE.glob("*.py")):
        ok = True
        try:
            py_compile.compile(str(p), doraise=True)
        except Exception:
            ok = False
        doc = ""
        try:
            txt = p.read_text(encoding="utf-8", errors="ignore")
            m = re.search(r'"""(.*?)"""', txt, re.S)
            if m:
                doc = next((l.strip() for l in m.group(1).splitlines() if l.strip() and not l.strip().endswith(".py")), "")
            args = re.findall(r'add_argument\("(--[a-z0-9\-]+)"', txt)
        except Exception:
            args = []
        mtime = datetime.fromtimestamp(p.stat().st_mtime, TZ).strftime("%Y-%m-%d %H:%M")
        res.append({"script": p.name, "compila": "OK" if ok else "ERROR", "modificado": mtime,
                    "funcion": corta(doc, 120), "argumentos": " ".join(args[:8])})
    return res


def censo_cuentas() -> dict:
    estado = {}
    if ESTADO_CUENTAS.exists():
        try:
            estado = json.loads(ESTADO_CUENTAS.read_text(encoding="utf-8"))
        except Exception:
            estado = {}
    ssh_alias = []
    cfg = Path.home() / ".ssh/config"
    if cfg.exists():
        ssh_alias = re.findall(r"^Host\s+(\S+)", cfg.read_text(encoding="utf-8", errors="ignore"), re.M)
    env_vars = []
    env = BASE / ".env"
    if env.exists():
        env_vars = [l.split("=", 1)[0].strip() for l in env.read_text(encoding="utf-8").splitlines() if "=" in l and not l.startswith("#")]
    return {"oauth": estado, "ssh_alias": ssh_alias, "env_vars": env_vars}


def git_hoy() -> list[str]:
    hoy = ahora().strftime("%Y-%m-%d")
    try:
        out = subprocess.run(["git", "-C", str(BASE), "log", f"--since={hoy} 00:00", "--format=%h|%ci|%s"],
                             capture_output=True, text=True, timeout=30).stdout
        return [l for l in out.splitlines() if l.strip()]
    except Exception:
        return []


def memoria_hoy() -> list[tuple]:
    hoy = ahora().strftime("%Y-%m-%d")
    try:
        con = sqlite3.connect(f"file:{DB}?mode=ro", uri=True)
        filas = con.execute(
            "SELECT id, fecha_hora, nurej, tipo_registro, titulo, modelo_origen FROM memoria_compartida_modelos "
            "WHERE fecha_hora LIKE ? ORDER BY id", (f"{hoy}%",)).fetchall()
        total = con.execute("SELECT COUNT(*) FROM memoria_compartida_modelos").fetchone()[0]
        procesos = con.execute("SELECT COUNT(*) FROM procesos").fetchone()[0]
        con.close()
        return [("__total__", total, procesos)] + filas
    except Exception as e:
        return [("__error__", str(e), 0)]


# ----------------------------- ESCRITURA -----------------------------

def escribir(nombre: str, contenido: str) -> Path:
    p = OUT / nombre
    p.write_text(contenido.rstrip() + "\n", encoding="utf-8")
    return p


def generar(nota: str = "") -> dict:
    OUT.mkdir(parents=True, exist_ok=True)
    t = ahora()
    sello = t.strftime("%Y-%m-%d %H:%M:%S %z")
    plugins, skills, agentes, scripts = censo_plugins(), censo_skills(), censo_agentes(), censo_scripts()
    cuentas, commits, mem = censo_cuentas(), git_hoy(), memoria_hoy()
    tot = mem[0] if mem and mem[0][0] == "__total__" else ("__total__", "?", "?")
    mem_filas = [m for m in mem if m[0] not in ("__total__", "__error__")]

    # 05 CENSO AGENTES
    por_tipo: dict[str, list] = {}
    for a in agentes:
        por_tipo.setdefault(a["tipo"], []).append(a)
    md = [f"# 05. Censo de Agentes y Funciones", f"_Actualizado: {sello}_", ""]
    md.append(tabla(["Tipo", "Cantidad"], [[k, len(v)] for k, v in por_tipo.items()]))
    for tipo, lista in por_tipo.items():
        md += ["", f"## {tipo} ({len(lista)})", tabla(["Nombre", "Fuente", "Función"], [[f"`{a['nombre']}`", a["fuente"], a["descripcion"]] for a in lista])]
    escribir("05_CENSO_AGENTES_Y_FUNCIONES.md", "\n".join(md))

    # 06 CENSO PLUGINS Y SKILLS
    md = [f"# 06. Censo de Plugins y Skills", f"_Actualizado: {sello}_", "",
          f"- **Plugins instalados:** {len(plugins)}",
          f"- **Skills totales:** {len(skills)} (plugin: {sum(1 for s in skills if s['origen']=='plugin')}, usuario: {sum(1 for s in skills if s['origen']=='usuario')}, integradas: {sum(1 for s in skills if s['origen']=='integrada')})",
          "", "## Plugins",
          tabla(["Plugin", "Skills", "Agentes", "Reglas", "Conectores", "MCP"],
                [[f"`{p['plugin']}`", len(p["skills"]), len(p["agentes"]), p["reglas"], ", ".join(p["conectores"]) or "-", "sí" if p["mcp"] else "-"] for p in plugins]),
          "", "## Skills"]
    for origen in ("plugin", "usuario", "integrada"):
        lista = [s for s in skills if s["origen"] == origen]
        md += ["", f"### Origen: {origen} ({len(lista)})",
               tabla(["Skill", "Plugin", "Descripción"], [[f"`{s['nombre']}`", s["plugin"], s["descripcion"]] for s in lista])]
    escribir("06_CENSO_PLUGINS_Y_SKILLS.md", "\n".join(md))

    # 07 CENSO SCRIPTS
    err = [s for s in scripts if s["compila"] != "OK"]
    md = [f"# 07. Censo y Sincronización de Scripts", f"_Actualizado: {sello}_", "",
          f"- **Scripts raíz:** {len(scripts)} | **Compilan OK:** {len(scripts)-len(err)} | **Con error:** {len(err)}",
          "- **Regla:** no crear scripts SIREJ sueltos; usar `gestor_sirej.py` y los helpers verificados.",
          "- **Pruebas:** `.venv/bin/python -m pytest` (carpeta `tests/`).", "",
          tabla(["Script", "Compila", "Modificado", "Función", "Argumentos"],
                [[f"`{s['script']}`", s["compila"], s["modificado"], s["funcion"], s["argumentos"]] for s in scripts])]
    escribir("07_CENSO_SCRIPTS.md", "\n".join(md))

    # 08 ACCESO AGENTES Y CUENTAS
    oauth = cuentas["oauth"]
    md = [f"# 08. Acceso de Agentes y Cuentas (Multicuenta)", f"_Actualizado: {sello}_", "",
          "> [!IMPORTANT]", "> Este archivo NO contiene contraseñas, tokens ni claves. Solo nombres de cuenta, estado y ubicación del mecanismo de acceso.", "",
          "## Cuentas Gmail del ecosistema",
          tabla(["Cuenta", "Rol"], [[f"`{c}`", r] for c, r in CUENTAS_GMAIL]),
          "", "## Plugins con OAuth conectado",
          tabla(["Plugin", "Cuenta", "CLI"], [[f"`{k}`", v.get("cuenta", "-"), v.get("cli", "-")] for k, v in oauth.get("conectados", {}).items()]) if oauth.get("conectados") else "_Sin datos; ejecutar censo de cuentas desde el agente._",
          "", "## Plugins pendientes de inicio de sesión",
          "\n".join(f"- `{p}`" for p in oauth.get("pendientes", [])) or "_Ninguno_",
          "", "## Sitios WordPress en Hostinger (MCP hostinger-wordpress-sites)",
          tabla(["Sitio", "ID Hostinger"], [[f"`{k}`", v] for k, v in oauth.get("hostinger_wordpress_sitios", {}).items()]) if oauth.get("hostinger_wordpress_sitios") else "_Sin datos_",
          "", "> [!NOTE]", "> WordPress.com (drtvceo) y Hostinger son cuentas distintas con claves distintas. No se sincronizan contraseñas: los sitios se administran por el MCP de Hostinger o por `ssh hostinger-kuchiuyas` + `wp-cli`. Para verlos también desde WordPress.com, conectar cada sitio con Jetpack desde su wp-admin.",
          "", "## Accesos técnicos",
          f"- **SIREJ:** credenciales solo en `.env` (permisos 600, excluido de git). Variables: {', '.join(f'`{v}`' for v in cuentas['env_vars']) or '-'}",
          "- **SIREJ candado:** `ACCESO_SIREJ_MANUAL.json` (excluido de git); autobloqueo activo salvo orden del titular.",
          "- **Perfil Chrome SIREJ:** `/Users/kuchimac/sirej_chrome_perfil_fijo` y `.chrome_sirej_cdp/` (excluidos de git).",
          f"- **SSH (alias en ~/.ssh/config):** {', '.join(f'`{a}`' for a in cuentas['ssh_alias']) or '-'}",
          "- **Hostinger:** `ssh hostinger-kuchiuyas` + `wp-cli` (nunca por navegador para porno.kuchiuyas.com).",
          "- **Selección de cuenta en CLIs de plugins:** prefijo `AGY_ACCOUNT=<cuenta>`.",
          "", "## Acceso de agentes a la bitácora",
          "- Todo agente debe leer `00_BITACORA_MULTIAGENTE_MULTICUENTA/00_INDICE_BITACORA.md` al iniciar y registrar su trabajo con `generar_bitacora.py --nota \"...\"` y en `cerebro_sirej.db` vía `memoria_modelos_db.py`.",
          "- Ruta pública en GitHub: `https://github.com/drtvceo-design/CONSORCIO_SIREJ_MASTER/tree/main/00_BITACORA_MULTIAGENTE_MULTICUENTA`."]
    escribir("08_ACCESO_AGENTES_Y_CUENTAS.md", "\n".join(md))

    # 01 BITÁCORA DIARIA (acumulativa)
    bit = OUT / "01_BITACORA_DIARIA.md"
    previo = bit.read_text(encoding="utf-8") if bit.exists() else "# 01. Bitácora Diaria Multiagente y Multicuenta\n"
    entrada = [f"\n## {t.strftime('%Y-%m-%d %H:%M')} (America/La_Paz)",
               f"- **Censo:** {len(plugins)} plugins · {len(skills)} skills · {len(agentes)} agentes/workflows · {len(scripts)} scripts ({len(err)} con error)",
               f"- **Memoria compartida:** {tot[1]} registros totales · {tot[2]} procesos en `procesos` · {len(mem_filas)} registros hoy",
               f"- **Cuentas OAuth conectadas:** {len(oauth.get('conectados', {}))} · **Pendientes de sesión:** {len(oauth.get('pendientes', []))}"]
    if nota:
        entrada.append(f"- **Nota:** {nota}")
    if commits:
        entrada.append("- **Commits de hoy:**")
        entrada += [f"  - `{c.split('|')[0]}` {c.split('|')[2]}" for c in commits]
    if mem_filas:
        entrada.append("- **Registros de memoria de hoy:**")
        entrada += [f"  - ID `{m[0]}` · {m[2] or '-'} · {m[3]} · {corta(m[4], 110)}" for m in mem_filas]
    bit.write_text(previo.rstrip() + "\n" + "\n".join(entrada) + "\n", encoding="utf-8")

    # 02 FUNCIONES
    md = [f"# 02. Funciones del Sistema", f"_Actualizado: {sello}_", "",
          "## Funciones nucleares",
          tabla(["Función", "Responsable", "Herramienta / Archivo"], [
              ["Sincronizar SIREJ (solo lectura, con autobloqueo)", "Motor SIREJ", "`gestor_sirej.py --sincronizar`"],
              ["Memoria compartida multi-modelo", "Todos los agentes", "`memoria_modelos_db.py` → `cerebro_sirej.db`"],
              ["Cerebros federados por frente (00 a 04)", "Memoria", "`cerebros_federados/` + `INDICE_CEREBROS_FEDERADOS.md`"],
              ["Redacción y compilación A4/DOCX", "Agentes por NUREJ", "Carpeta `NN_.../` + Carpeta Roja del Escritorio"],
              ["Envío SIREJ-WEB (solo con orden expresa)", "Orquestador", "`orquestador_sirej_total.py` y helpers `enviar_*`"],
              ["Pruebas automáticas", "Control de calidad", "`tests/` + `pytest.ini`"],
              ["Bitácora y censos", "Coordinadora", "`00_BITACORA_MULTIAGENTE_MULTICUENTA/generar_bitacora.py`"],
              ["Control de versiones", "Coordinadora", "git `main` → GitHub (sin `.env`, sin perfiles Chrome)"],
          ]),
          "", "## Funciones por agente", "Ver detalle completo en `05_CENSO_AGENTES_Y_FUNCIONES.md`."]
    escribir("02_FUNCIONES.md", "\n".join(md))

    # 03 ORGANIZACIÓN
    carpetas = sorted(p.name for p in BASE.iterdir() if p.is_dir() and re.match(r"^\d{2}_", p.name))
    md = [f"# 03. Organización", f"_Actualizado: {sello}_", "",
          "## Frentes y cerebros federados",
          tabla(["Cerebro", "Frente"], [
              ["00_motor", "Motor técnico SIREJ e infraestructura global"],
              ["01_bancario", "Bancario, financiero, civil y patrimonial"],
              ["02_laboral3", "Juzgado 3° del Trabajo (aislamiento estricto)"],
              ["03_marcela", "Juzgado 4° del Trabajo, Marcela Vargas y penal (incluye CNS 10216050)"],
              ["04_magistratura", "Magistratura y constitucional"],
          ]),
          "", "## Carpetas numeradas del consorcio", "\n".join(f"- `{c}`" for c in carpetas),
          "", "## Ubicaciones clave",
          "- Raíz: `/Users/kuchimac/CONSORCIO_SIREJ_MASTER`",
          "- Carpeta Roja: `/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS`",
          "- Estado vivo: `MEMORIA_ESTADO_ACTUAL.md` · Memoria compartida: `MEMORIA_COMPARTIDA_MODELOS.md`",
          "- Agentes: `.agent/especialistas/` y `.agent/especialistas/por_nurej/` · Workflows: `.agent/workflows/`"]
    escribir("03_ORGANIZACION.md", "\n".join(md))

    # 04 COORDINACIÓN
    md = [f"# 04. Coordinación Multiagente y Multicuenta", f"_Actualizado: {sello}_", "",
          "## Protocolo de trabajo",
          "1. **Al iniciar:** leer `00_INDICE_BITACORA.md`, `MEMORIA_ESTADO_ACTUAL.md` y el agente del NUREJ.",
          "2. **Antes de SIREJ:** solo lectura; nunca activar `NOTIFICADO POR SIREJ-WEB`; una sola sesión Chrome.",
          "3. **Al producir texto:** guardar íntegro en `cerebro_sirej.db` con `memoria_modelos_db.py --guardar-json`.",
          "4. **Al terminar:** `generar_bitacora.py --nota \"qué se hizo\"` y commit sin secretos.",
          "5. **Envíos:** solo con orden expresa del titular; registrar cargo en `envios_unicos`.",
          "", "## Jerarquía",
          "- **Titular:** Dr. Ignacio P. Tapia Vargas (decide envíos y publicaciones).",
          "- **Coordinadora:** AVA / agente principal (orquesta, mantiene bitácora y memoria).",
          "- **Especialistas transversales:** recopilador, línea de tiempo, interconexión de leyes.",
          "- **Agentes 1 por NUREJ:** dominio exclusivo de su expediente.",
          "- **Subagentes de plugins:** tareas por dominio (Drive, redes, Hostinger, video, etc.).",
          "", "## Reglas de separación",
          "- Juzgado 3° aislado de otros juzgados.",
          "- Universo Los Kuchiuyas separado de litigios.",
          "- VASER LIPO CENTER S.R.L. por Marvin Medrano (C.I. 12740296); el Dr. Tapia solo ad cautelam.",
          "- NUREJ de solo auditoría: `1010169733` y `10172230`."]
    escribir("04_COORDINACION.md", "\n".join(md))

    # 00 ÍNDICE
    md = [f"# 00. Índice de la Bitácora Multiagente y Multicuenta", f"_Actualizado: {sello}_", "",
          tabla(["Indicador", "Valor"], [
              ["Plugins instalados", len(plugins)], ["Skills", len(skills)], ["Agentes y workflows", len(agentes)],
              ["Scripts raíz (compilan OK)", f"{len(scripts)} ({len(scripts)-len(err)})"],
              ["Registros en memoria compartida", tot[1]], ["Procesos (NUREJ) en DB", tot[2]],
              ["Cuentas Gmail del ecosistema", len(CUENTAS_GMAIL)],
              ["Plugins OAuth conectados", len(oauth.get("conectados", {}))],
              ["Plugins pendientes de sesión", len(oauth.get("pendientes", []))],
              ["Commits de hoy", len(commits)]]),
          "", "## Archivos",
          "- [01 Bitácora diaria](01_BITACORA_DIARIA.md)", "- [02 Funciones](02_FUNCIONES.md)",
          "- [03 Organización](03_ORGANIZACION.md)", "- [04 Coordinación](04_COORDINACION.md)",
          "- [05 Censo de agentes y funciones](05_CENSO_AGENTES_Y_FUNCIONES.md)",
          "- [06 Censo de plugins y skills](06_CENSO_PLUGINS_Y_SKILLS.md)", "- [07 Censo de scripts](07_CENSO_SCRIPTS.md)",
          "- [08 Acceso de agentes y cuentas](08_ACCESO_AGENTES_Y_CUENTAS.md)",
          "- [09 Áreas de trabajo y repositorios](09_AREAS_DE_TRABAJO_Y_REPOSITORIOS.md)", "- [10 Rutas verificadas](10_RUTAS.md)",
          "- [11 Parches del día](11_PARCHES.md)", "- [12 Saneamiento](12_SANEAMIENTO.md)",
          "- [Hoja de ruta](HOJA_DE_RUTA.md)", "- [Informe técnico de AVA](INFORME_TECNICO_AVA_04DIC2026.md)",
          "- [Tablero visual HTML](BITACORA_TABLERO.html)",
          "", "## Regenerar", "```bash",
          "/Users/kuchimac/CONSORCIO_SIREJ_MASTER/.venv/bin/python /Users/kuchimac/CONSORCIO_SIREJ_MASTER/00_BITACORA_MULTIAGENTE_MULTICUENTA/generar_bitacora.py --nota \"...\"",
          "```"]
    escribir("00_INDICE_BITACORA.md", "\n".join(md))

    # Tablero HTML (visibilidad)
    secciones = []
    for f in sorted(list(OUT.glob("[01]*.md")) + [OUT / "HOJA_DE_RUTA.md"]):
        secciones.append(f"<details{' open' if f.name.startswith(('00', '01', 'HOJA')) else ''}><summary>{html.escape(f.stem)}</summary>"
                         f"<pre>{html.escape(f.read_text(encoding='utf-8'))}</pre></details>")
    (OUT / "BITACORA_TABLERO.html").write_text(
        "<!doctype html><html lang='es'><meta charset='utf-8'><title>Bitácora Multiagente</title>"
        "<style>a{color:#036}body{font-family:-apple-system,Arial;margin:24px;background:#f6f6f6;color:#111}"
        "details{background:#fff;border:1px solid #ccc;border-radius:8px;margin:10px 0;padding:8px 14px}"
        "summary{font-weight:700;cursor:pointer;font-size:16px}pre{white-space:pre-wrap;font-size:12.5px}</style>"
        f"<h1>Bitácora Multiagente y Multicuenta</h1><p>Actualizado: {html.escape(sello)}</p>{''.join(secciones)}</html>",
        encoding="utf-8")

    return {"sello": sello, "plugins": len(plugins), "skills": len(skills), "agentes": len(agentes),
            "scripts": len(scripts), "scripts_error": [s["script"] for s in err], "memoria_total": tot[1],
            "procesos": tot[2], "memoria_hoy": len(mem_filas), "commits_hoy": len(commits)}


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--nota", default="")
    print(json.dumps(generar(ap.parse_args().nota), ensure_ascii=False, indent=2))
