#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Consultor Directo de SIREJ Chuquisaca (ojsirejch.oj.gob.bo:8012).
Consulta expedientes, actuados, partes, documentos externos y PDFs directamente
al nodo oficial de Chuquisaca a través de wssirej.organojudicial.gob.bo,
evitando el error HTTP 500 del buscador nacional (/distrito/expedientematricula/).

Por seguridad procesal:
- Las consultas de actuados y documentos externos son 100% SOLO LECTURA
  (NO activan "NOTIFICADO POR SIREJ-WEB").
- La descarga de cédulas de NOTIFICACION A PARTES solo se ejecuta bajo
  confirmación expresa del usuario.
"""

from __future__ import annotations

import argparse
import base64
import html
import json
import os
import re
import sqlite3
import ssl
import sys
import urllib.error
import urllib.request
import webbrowser
from datetime import datetime
from pathlib import Path

BASE_URL = "https://wssirej.organojudicial.gob.bo/wsSirejWebNacional/webresources"
IP_CHUQUISACA = "ojsirejch.oj.gob.bo:8012"
HOST_DB_CH = "ojsirejch.oj.gob.bo"
RPA_DEFECTO = "5571820JCSG"

DB_PATH = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER/cerebro_sirej.db")
CARPETA_DESCARGAS = Path.home() / "Desktop" / "Sirej Descargas"

# Mapa oficial verificado de unidades judiciales de Chuquisaca (respaldo ante HTTP 500 en /distrito/listaunidades/)
UNIDADES_CHUQUISACA = {
    "JUZGADO PUBLICO CIVIL 7": 18266007,
    "JUZGADO PUBLICO CIVIL 8": 18266008,
    "JUZGADO PUBLICO CIVIL 11": 18266011,
    "JUZGADO PUBLICO CIVIL 13": 18266013,
    "JUZGADO PUBLICO CIVIL 14": 18266014,
    "JUZGADO PUBLICO FAMILIA 3": 18268003,
    "JUZGADO DE PART. TRAB. Y SEG. SOCIAL 1.": 18010001,
    "JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3.": 18010003,
    "JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4.": 18010007,
    "SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1.": 18168005,
    "SECRETARIA DE SALA CIVIL, COMERCIAL Y SOCIAL 2.": 18168009,
    "JUZGADO DISCIPLINARIO 1.": 18269001,
    "JUZGADO DISCIPLINARIO 2.": 18269002,
}

# Catálogo oficial de 36 NUREJs habilitados en Chuquisaca (verificado 01/12/2026)
CATALOGO_FALLBACK = {
    "10110331": {"idexpediente": 301042, "idunidad": 18010007, "unidad": "JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4.", "caso": "Marcela Vargas — Juzgado 4° Trabajo"},
    "10121458": {"idexpediente": 318023, "idunidad": 18268003, "unidad": "JUZGADO PUBLICO FAMILIA 3", "caso": "Palacios — Juzgado 3° Familia / Sala Familia"},
    "10122780": {"idexpediente": 319919, "idunidad": 18266014, "unidad": "JUZGADO PUBLICO CIVIL 14", "caso": "Hoffmann — Juzgado 14° Civil"},
    "10137920": {"idexpediente": 343201, "idunidad": 18266014, "unidad": "JUZGADO PUBLICO CIVIL 14", "caso": "Banco BISA — Juzgado 14° Civil"},
    "10137921": {"idexpediente": 343203, "idunidad": 18266011, "unidad": "JUZGADO PUBLICO CIVIL 11", "caso": "Banco BISA — Juzgado 11° Civil"},
    "10140091": {"idexpediente": 346505, "idunidad": 18010003, "unidad": "JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3.", "caso": "CNS Coactivo 1 — Juzgado 3° Trabajo / Sala Social 1ª"},
    "10147359": {"idexpediente": 357571, "idunidad": 18266007, "unidad": "JUZGADO PUBLICO CIVIL 7", "caso": "Banco Ganadero — Juzgado 7° Civil"},
    "10151264": {"idexpediente": 363460, "idunidad": 18266014, "unidad": "JUZGADO PUBLICO CIVIL 14", "caso": "Banco Ganadero Tarjetas — Juzgado 14° Civil"},
    "10169732": {"idexpediente": 391954, "idunidad": 18168005, "unidad": "SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1.", "caso": "Cecilia García — Sala Social 1ª"},
    "10169733": {"idexpediente": 391955, "idunidad": 18010003, "unidad": "JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3.", "caso": "Sarah Loayza — Juzgado 3° Trabajo"},
    "10170309": {"idexpediente": 392884, "idunidad": 18168005, "unidad": "SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1.", "caso": "Daniela Paniagua — Sala Social 1ª"},
    "10170320": {"idexpediente": 392898, "idunidad": 18168005, "unidad": "SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1.", "caso": "Elizabeth Barrios — Sala Social 1ª"},
    "10170321": {"idexpediente": 392899, "idunidad": 18010003, "unidad": "JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3.", "caso": "Yovana Yucra — Juzgado 3° Trabajo"},
    "10170325": {"idexpediente": 392903, "idunidad": 18168005, "unidad": "SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1.", "caso": "Blanca — Sala Social 1ª"},
    "10170328": {"idexpediente": 392906, "idunidad": 18010007, "unidad": "JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4.", "caso": "Fernanda Salazar — Juzgado 4° Trabajo"},
    "10170497": {"idexpediente": 393157, "idunidad": 18168005, "unidad": "SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1.", "caso": "Alejandra García — Sala Social 1ª"},
    "10170498": {"idexpediente": 393158, "idunidad": 18168005, "unidad": "SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1.", "caso": "Nohelia Núñez — Sala Social 1ª"},
    "10171639": {"idexpediente": 394941, "idunidad": 18266013, "unidad": "JUZGADO PUBLICO CIVIL 13", "caso": "Franklin Rojas La Florida — Juzgado 13° Civil"},
    "10171640": {"idexpediente": 394943, "idunidad": 18266008, "unidad": "JUZGADO PUBLICO CIVIL 8", "caso": "Franklin Rojas Pokonas — Juzgado 8° Civil"},
    "10172234": {"idexpediente": 395855, "idunidad": 18010007, "unidad": "JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4.", "caso": "Milton Chávez — Juzgado 4° Trabajo"},
    "10172236": {"idexpediente": 395860, "idunidad": 18010003, "unidad": "JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3.", "caso": "Pedro Chávez — Juzgado 3° Trabajo / Sala Social 1ª"},
    "10172582-1": {"idexpediente": 401743, "idunidad": 18266014, "unidad": "JUZGADO PUBLICO CIVIL 14", "caso": "Lisandro Incidente — Juzgado 14° Civil"},
    "10191502-1": {"idexpediente": 429777, "idunidad": 18266007, "unidad": "JUZGADO PUBLICO CIVIL 7", "caso": "Valentina Gonzales Cautelar — Juzgado 7° Civil"},
    "10191502-2": {"idexpediente": 443550, "idunidad": 18266007, "unidad": "JUZGADO PUBLICO CIVIL 7", "caso": "Valentina Gonzales — Juzgado 7° Civil"},
    "10199786": {"idexpediente": 436481, "idunidad": 18266011, "unidad": "JUZGADO PUBLICO CIVIL 11", "caso": "Franklin Rojas 3 Pokonas — Juzgado 11° Civil"},
    "10208118": {"idexpediente": 446282, "idunidad": 18266011, "unidad": "JUZGADO PUBLICO CIVIL 11", "caso": "Desalojo Pokonas — Juzgado 11° Civil"},
    "10209417": {"idexpediente": 447836, "idunidad": 18010003, "unidad": "JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3.", "caso": "Carla Loayza — Juzgado 3° Trabajo"},
    "10212822": {"idexpediente": 451896, "idunidad": 18269002, "unidad": "JUZGADO DISCIPLINARIO 2.", "caso": "Magistratura J3° Conexo — Juzgado Disciplinario 2°"},
    "10214583": {"idexpediente": 454010, "idunidad": 18269001, "unidad": "JUZGADO DISCIPLINARIO 1.", "caso": "Magistratura Exp. 45/2026 — Juzgado Disciplinario 1°"},
    "10215025": {"idexpediente": 454525, "idunidad": 18269002, "unidad": "JUZGADO DISCIPLINARIO 2.", "caso": "Magistratura TD 39 (J3°) — Juzgado Disciplinario 2°"},
    "10215137": {"idexpediente": 454663, "idunidad": 18269002, "unidad": "JUZGADO DISCIPLINARIO 2.", "caso": "Magistratura TD 40 (J7°) — Juzgado Disciplinario 2°"},
    "10215380": {"idexpediente": 454954, "idunidad": 18266013, "unidad": "JUZGADO PUBLICO CIVIL 13", "caso": "Cobro Civil Loayza — Juzgado 13° Civil"},
    "10216299": {"idexpediente": 456053, "idunidad": 18269002, "unidad": "JUZGADO DISCIPLINARIO 2.", "caso": "Magistratura Nuevo 10216299 — Juzgado Disciplinario 2°"},
    "10216301": {"idexpediente": 456056, "idunidad": 18269001, "unidad": "JUZGADO DISCIPLINARIO 1.", "caso": "Magistratura Nuevo 10216301 — Juzgado Disciplinario 1°"},
    "10216352": {"idexpediente": 456118, "idunidad": 18269001, "unidad": "JUZGADO DISCIPLINARIO 1.", "caso": "Magistratura Sarah JD1 — Juzgado Disciplinario 1°"},
    "1070782": {"idexpediente": 243455, "idunidad": 18266008, "unidad": "JUZGADO PUBLICO CIVIL 8", "caso": "Credioff / Conde Pokonas — Juzgado 8° Civil"},
}


def crear_ssl_ctx() -> ssl.SSLContext:
    try:
        import certifi
        return ssl.create_default_context(cafile=certifi.where())
    except Exception:
        return ssl.create_default_context()


SSL_CTX = crear_ssl_ctx()


def post_api(endpoint: str, payload: dict, timeout: int = 30) -> str:
    url = BASE_URL + endpoint
    req = urllib.request.Request(
        url,
        data=json.dumps(payload).encode("utf-8"),
        headers={
            "Content-Type": "application/json",
            "Origin": "https://sirej.organojudicial.gob.bo",
            "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X)",
        },
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=timeout, context=SSL_CTX) as resp:
        return resp.read().decode("utf-8", errors="replace")


def parse_dt(s: str) -> datetime:
    for fmt in ("%d-%m-%Y %H:%M:%S", "%d-%m-%Y %H:%M", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime((s or "").strip(), fmt)
        except Exception:
            pass
    return datetime.min


def nombre_seguro(s: str, max_len: int = 75) -> str:
    limpio = re.sub(r"[^A-Za-z0-9._-]+", "_", (s or "").strip())
    return limpio.strip("_")[:max_len] or "documento"


def cargar_catalogo_db() -> dict[str, dict]:
    cat = {k: dict(v) for k, v in CATALOGO_FALLBACK.items()}
    if not DB_PATH.is_file():
        return cat
    try:
        con = sqlite3.connect(f"file:{DB_PATH}?immutable=1", uri=True)
        casos = {}
        try:
            for nurej, etiqueta, caso in con.execute("SELECT nurej, etiqueta, caso FROM procesos").fetchall():
                casos[str(nurej)] = caso or etiqueta or ""
        except Exception:
            pass
        for (nurej,) in con.execute("SELECT DISTINCT nurej FROM sirej_actuados ORDER BY nurej").fetchall():
            for (pj,) in con.execute(
                "SELECT payload_json FROM sirej_actuados WHERE nurej=? ORDER BY fecha_iso DESC LIMIT 80",
                (nurej,),
            ).fetchall():
                try:
                    d = json.loads(pj)
                    if d.get("idexpediente") and d.get("idunidad"):
                        cat[str(nurej)] = {
                            "idexpediente": int(d["idexpediente"]),
                            "idunidad": int(d["idunidad"]),
                            "unidad": d.get("unidad", ""),
                            "caso": casos.get(str(nurej), cat.get(str(nurej), {}).get("caso", "")),
                        }
                        break
                except Exception:
                    pass
        con.close()
    except Exception:
        pass
    return cat


def resolver_nurej_dinamico(nurej: str, rpa: str = RPA_DEFECTO) -> dict | None:
    """Intenta resolver cualquier NUREJ de Chuquisaca no registrado en DB local."""
    try:
        dist_raw = post_api("/cm/listadistritos/", {})
        distritos = json.loads(dist_raw)
        ch = next((d for d in distritos if "chuquisaca" in str(d.get("descripcion", "")).lower()), None)
        if not ch:
            return None
        busq = json.loads(
            post_api(
                "/distrito/busquedamatricula",
                {
                    "nurej": nurej,
                    "ip": ch.get("ip", HOST_DB_CH),
                    "nombrebase": ch.get("nombrebase", "sirej"),
                    "usuario": ch.get("usuario", "conexsirej"),
                    "clave": ch.get("clave", ""),
                    "puerto": str(ch.get("puerto", "5432")),
                    "matricula": rpa,
                },
            )
        )
        unidad_actual = (busq.get("unidadActual") or "").strip().upper() if isinstance(busq, dict) else ""
        iduni = UNIDADES_CHUQUISACA.get(unidad_actual)
        if not iduni and unidad_actual:
            for k, v in UNIDADES_CHUQUISACA.items():
                if k in unidad_actual or unidad_actual in k:
                    iduni = v
                    break
        if not iduni:
            try:
                unidades = json.loads(post_api("/distrito/listaunidades/", {"ip": ch.get("ws", IP_CHUQUISACA)}))
                for u in unidades:
                    desc = str(u.get("descripcion") or u.get("unidad") or "").strip().upper()
                    if unidad_actual and (desc == unidad_actual or unidad_actual in desc or desc in unidad_actual):
                        iduni = u.get("id") or u.get("idunidad")
                        break
            except Exception:
                pass
        if iduni:
            exp = json.loads(
                post_api(
                    "/distrito/expedientehilo/",
                    {"nurej": nurej, "idunidad": int(iduni), "despacho": "false", "ip": IP_CHUQUISACA, "matricula": rpa},
                )
            )
            if isinstance(exp, dict) and int(exp.get("id") or -999) > 0:
                return {
                    "idexpediente": int(exp["id"]),
                    "idunidad": int(exp.get("idunidad") or iduni),
                    "unidad": exp.get("unidad") or unidad_actual,
                    "caso": exp.get("tipoproceso") or unidad_actual,
                }
    except Exception:
        pass
    return None


def consultar_expediente(nurej: str, meta: dict, rpa: str = RPA_DEFECTO) -> dict:
    idexp = int(meta["idexpediente"])
    iduni = int(meta["idunidad"])
    exp = json.loads(
        post_api(
            "/distrito/expedientehilo/",
            {"nurej": nurej, "idunidad": iduni, "despacho": "false", "ip": IP_CHUQUISACA, "matricula": rpa},
        )
    )
    seg = json.loads(
        post_api("/distrito/seguimiento/", {"idexpediente": idexp, "idunidad": iduni, "direccion": IP_CHUQUISACA})
    )
    ext = json.loads(
        post_api(
            "/distrito/actuadosexternos/",
            {
                "idexpediente": idexp,
                "direccion": IP_CHUQUISACA,
                "descripcion": "Sirej-Web" + rpa,
                "idunidad": iduni,
                "sw": False,
            },
        )
    )
    partes = json.loads(post_api("/distrito/partes/", {"idexpediente": idexp, "ip": IP_CHUQUISACA}))
    return {"nurej": nurej, "meta": meta, "expediente": exp, "seguimiento": seg, "externos": ext, "partes": partes}


def listar_casillero_solo_lectura(meta: dict) -> list[dict]:
    return json.loads(
        post_api(
            "/distrito/seguimientonotificacion/",
            {"idexpediente": int(meta["idexpediente"]), "idunidad": int(meta["idunidad"]), "direccion": IP_CHUQUISACA},
        )
    )


def guardar_b64_pdf(raw_text: str, destino: Path) -> int:
    txt = raw_text.strip().strip('"')
    if len(txt) < 50:
        return 0
    data = base64.b64decode(txt)
    if len(data) < 100:
        return 0
    destino.parent.mkdir(parents=True, exist_ok=True)
    destino.write_bytes(data)
    return len(data)


def descargar_ultimos_archivos(datos: dict, cantidad: int = 5, incluir_notificaciones: bool = False, rpa: str = RPA_DEFECTO) -> list[Path]:
    nurej = datos["nurej"]
    out_dir = CARPETA_DESCARGAS / nurej
    out_dir.mkdir(parents=True, exist_ok=True)

    candidatos = []
    vistos = set()

    for x in datos["seguimiento"]:
        h = (x.get("hito") or "").strip().upper()
        idseg = x.get("idseguimientoexpediente")
        if h in ("X", "U") and idseg and idseg not in vistos:
            vistos.add(idseg)
            candidatos.append(
                {
                    "dt": parse_dt(x.get("fecha")),
                    "fecha": x.get("fecha", ""),
                    "actuado": x.get("actuado", ""),
                    "unidad": x.get("unidad", ""),
                    "hito": h,
                    "idseg": int(idseg),
                    "fuente": "ACTUADO",
                }
            )

    for x in datos["externos"]:
        h = (x.get("hito") or "U").strip().upper()
        idseg = x.get("idseguimientoexpediente") or x.get("id")
        if not idseg:
            m = re.search(r"-(\d{6,})$", str(x.get("actuado", "")))
            if m:
                idseg = int(m.group(1))
        if idseg and int(idseg) not in vistos:
            vistos.add(int(idseg))
            candidatos.append(
                {
                    "dt": parse_dt(x.get("fecha")),
                    "fecha": x.get("fecha", ""),
                    "actuado": x.get("actuado", ""),
                    "unidad": x.get("unidad", ""),
                    "hito": h,
                    "idseg": int(idseg),
                    "fuente": "EXTERNO",
                }
            )

    candidatos.sort(key=lambda c: (c["dt"], c["idseg"]), reverse=True)
    descargados: list[Path] = []
    for c in candidatos:
        if len(descargados) >= cantidad:
            break
        try:
            raw = post_api(
                "/distrito/pdfwordpost/",
                {"idseguimientoexpediente": c["idseg"], "hito": c["hito"], "ip": IP_CHUQUISACA},
            )
            dt_str = c["dt"].strftime("%Y%m%d_%H%M%S") if c["dt"] != datetime.min else "sin_fecha"
            fname = f"{len(descargados)+1:02d}_{dt_str}_{c['fuente']}_{c['idseg']}_{nombre_seguro(c['actuado'])}.pdf"
            dest = out_dir / fname
            sz = guardar_b64_pdf(raw, dest)
            if sz > 0:
                descargados.append(dest)
                print(f"  [OK] {dest.name} ({sz:,} bytes)")
        except Exception as e:
            print(f"  [OMITIDO] {c['idseg']} ({c['actuado']}): {e}")

    if incluir_notificaciones:
        casillero = listar_casillero_solo_lectura(datos["meta"])
        if casillero:
            ult = casillero[-1]
            try:
                raw = post_api(
                    "/distrito/notificacionpost/",
                    {
                        "idexpediente": int(datos["meta"]["idexpediente"]),
                        "idseguimientoexpediente": ult.get("idseguimientoexpediente"),
                        "idnotificacion": ult.get("idnotificacion", -999),
                        "nronotificacion": ult.get("nronotificacion", ""),
                        "rpa": rpa,
                        "ip": IP_CHUQUISACA,
                        "opcion": 1,
                    },
                )
                dest = out_dir / f"00_NOTIFICACION_{nombre_seguro(str(ult.get('fecha', '')))}_{nombre_seguro(str(ult.get('nronotificacion') or ult.get('idseguimientoexpediente')))}.pdf"
                sz = guardar_b64_pdf(raw, dest)
                if sz > 0:
                    descargados.insert(0, dest)
                    print(f"  [OK NOTIF] {dest.name} ({sz:,} bytes)")
            except Exception as e:
                print(f"  [ERR NOTIF] {e}")

    return descargados


def descargar_caratula(datos: dict) -> Path | None:
    nurej = datos["nurej"]
    out_dir = CARPETA_DESCARGAS / nurej
    out_dir.mkdir(parents=True, exist_ok=True)
    raw = post_api(
        "/distrito/caratulapost/",
        {"idexpediente": int(datos["meta"]["idexpediente"]), "direccion": IP_CHUQUISACA},
    )
    dest = out_dir / f"CARATULA_OFICIAL_{nurej}.pdf"
    sz = guardar_b64_pdf(raw, dest)
    return dest if sz > 0 else None


def generar_html_reporte(datos: dict) -> Path:
    nurej = datos["nurej"]
    out_dir = CARPETA_DESCARGAS / nurej
    out_dir.mkdir(parents=True, exist_ok=True)
    out_html = out_dir / f"REPORTE_VIVO_{nurej}.html"
    exp = datos["expediente"]
    seg = list(reversed(datos["seguimiento"][-40:]))
    ext = [x for x in reversed(datos["externos"]) if int(x.get("idseguimiento") or x.get("idseguimientoexpediente") or x.get("idactuado") or 0) != 0]
    partes = datos["partes"]

    filas_partes = "".join(
        f"<tr><td>{html.escape(str(p.get('tipo','')))}</td><td>{html.escape(str(p.get('nombre','')))}</td></tr>"
        for p in partes
    )
    filas_ext = "".join(
        f"<tr><td>{html.escape(str(e.get('fecha','')))}</td><td>{html.escape(str(e.get('actuado','')))}</td>"
        f"<td>{'SI' if e.get('recepcionado') else 'NO'}</td><td>{html.escape(str(e.get('unidad','')))}</td></tr>"
        for e in ext
    )
    filas_seg = "".join(
        f"<tr><td>{html.escape(str(s.get('fecha','')))}</td><td><b>{html.escape(str(s.get('actuado','')))}</b></td>"
        f"<td>{html.escape(str(s.get('hito','')))}</td><td>{html.escape(str(s.get('unidad','')))}</td>"
        f"<td>{html.escape(str(s.get('codigousuario','')))}</td></tr>"
        for s in seg
    )

    doc = f"""<!doctype html>
<html lang="es"><head><meta charset="utf-8"><title>SIREJ Chuquisaca — NUREJ {nurej}</title>
<style>
body{{font-family:-apple-system,BlinkMacSystemFont,Segoe UI,Roboto,sans-serif;max-width:1100px;margin:24px auto;padding:0 16px;color:#111}}
h1{{margin:0 0 8px}} .meta{{background:#f3f4f6;padding:12px 16px;border-radius:8px;margin-bottom:18px}}
table{{width:100%;border-collapse:collapse;margin-bottom:22px;font-size:13px}}
th,td{{border:1px solid #d1d5db;padding:6px 8px;text-align:left}} th{{background:#1f2937;color:#fff}}
tr:nth-child(even){{background:#f9fafb}}
</style></head><body>
<h1>Consultor Directo SIREJ Chuquisaca — NUREJ {html.escape(nurej)}</h1>
<div class="meta">
  <b>Estado:</b> {html.escape(str(exp.get('estado','')))} &nbsp;|&nbsp;
  <b>Unidad:</b> {html.escape(str(exp.get('unidad','')))} &nbsp;|&nbsp;
  <b>En despacho:</b> {'Sí' if exp.get('despacho') else 'No'} &nbsp;|&nbsp;
  <b>Total actuados:</b> {len(datos['seguimiento'])} &nbsp;|&nbsp;
  <b>Consultado:</b> {datetime.now().strftime('%d-%m-%Y %H:%M:%S')} (Solo lectura — sin activar WEBSI)
</div>
<h2>Partes ({len(partes)})</h2>
<table><tr><th>Rol</th><th>Nombre</th></tr>{filas_partes}</table>
<h2>Documentos Externos SIREJ-WEB ({len(ext)})</h2>
<table><tr><th>Fecha</th><th>Cargo / Descripción</th><th>Recepcionado</th><th>Unidad</th></tr>{filas_ext}</table>
<h2>Últimos 40 Actuados (de {len(datos['seguimiento'])})</h2>
<table><tr><th>Fecha</th><th>Actuado</th><th>Tipo</th><th>Unidad</th><th>Usuario</th></tr>{filas_seg}</table>
</body></html>"""
    out_html.write_text(doc, encoding="utf-8")
    return out_html


def imprimir_resumen(datos: dict, ultimos: int = 12) -> None:
    exp = datos["expediente"]
    seg = datos["seguimiento"]
    ext = datos["externos"]
    print("\n" + "=" * 78)
    print(f" NUREJ {datos['nurej']} — {datos['meta'].get('caso', '')}")
    print(f" Estado: {exp.get('estado')} | Unidad: {exp.get('unidad')} | En despacho: {'Sí' if exp.get('despacho') else 'No'}")
    print(f" Total actuados: {len(seg)} | Documentos externos SIREJ-WEB: {len(ext)}")
    print("=" * 78)
    print(" PARTES:")
    for p in datos["partes"]:
        print(f"   • [{p.get('tipo')}] {p.get('nombre')}")
    print(f"\n ÚLTIMOS {ultimos} ACTUADOS (más reciente abajo):")
    for s in seg[-ultimos:]:
        marca = " [PDF]" if (s.get("hito") or "").upper() in ("X", "U") else (" [NOTIF]" if (s.get("hito") or "").upper() == "NOTIFICACION" else "")
        print(f"   - {s.get('fecha')} | {s.get('actuado')}{marca} | {s.get('unidad')} | usr={s.get('codigousuario')}")
    if ext:
        print("\n ÚLTIMOS DOCUMENTOS EXTERNOS (SIREJ-WEB):")
        for e in ext[-6:]:
            rec = "RECEPCIONADO" if e.get("recepcionado") else "PENDIENTE"
            print(f"   - {e.get('fecha')} | {e.get('actuado')} | {rec} | {e.get('unidad')}")


def menu_interactivo() -> int:
    cat_extra: dict[str, dict] = {}
    while True:
        cat = cargar_catalogo_db()
        cat.update(cat_extra)
        print("\n" + "=" * 78)
        print(f"  CONSULTOR DIRECTO SIREJ CHUQUISACA (ojsirejch.oj.gob.bo:8012) — {len(cat)} NUREJs")
        print("  Modo seguro solo lectura · Carpeta: ~/Desktop/Sirej Descargas/<NUREJ>")
        print("=" * 78)
        print("  [1] Consultar 10110331 (Marcela Vargas) y 10147359 (Banco Ganadero)")
        print("  [2] Consultar cualquier expediente (elegir de lista o escribir NUREJ)")
        print("  [3] Descargar últimos 5 archivos (autos/decretos/memoriales) de un NUREJ")
        print("  [4] Ver casillero de notificaciones (SOLO LECTURA) y descargar cédula si ordena")
        print("  [5] Descargar Carátula oficial PDF de un NUREJ")
        print("  [6] Generar y abrir reporte visual completo en el navegador")
        print("  [7] Abrir Portal Maestro de los 36 NUREJs en el navegador")
        print("  [8] Recargar / Actualizar lista y código del Consultor")
        print("  [0] Salir")
        op = input("\nElige una opción: ").strip()

        if op == "0":
            print("Hasta luego.")
            return 0

        if op == "7":
            portal = CARPETA_DESCARGAS / "00_LINEA_DE_TIEMPO_MAESTRA_36_NUREJS_SIREJ.html"
            if not portal.is_file():
                portal = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER/00_LINEA_DE_TIEMPO_MAESTRA_36_NUREJS_SIREJ.html")
            if portal.is_file():
                print(f"Abriendo Portal Maestro: {portal}")
                webbrowser.open(portal.as_uri())
            else:
                print("No se encontró el Portal Maestro HTML de los 36 NUREJs.")
            continue

        if op == "8":
            print("Recargando Consultor Directo SIREJ Chuquisaca...")
            os.execv(sys.executable, [sys.executable, str(Path(__file__).resolve())])

        if op == "1":
            for n in ("10110331", "10147359"):
                try:
                    datos = consultar_expediente(n, cat[n])
                    imprimir_resumen(datos, ultimos=10)
                except Exception as e:
                    print(f"[ERROR {n}] {e}")
            continue

        if op in ("2", "3", "4", "5", "6"):
            print(f"\nExpedientes guardados de Chuquisaca ({len(cat)}):")
            nurejs_ord = sorted(cat.keys())
            for i, n in enumerate(nurejs_ord, 1):
                print(f"  {i:2d}) {n} — {cat[n].get('caso') or cat[n].get('unidad', '')}")
            sel = input("\nEscribe el número de la lista o el NUREJ exacto: ").strip()
            if sel.isdigit() and 1 <= int(sel) <= len(nurejs_ord):
                nurej = nurejs_ord[int(sel) - 1]
            else:
                nurej = sel

            meta = cat.get(nurej)
            if not meta:
                print(f"Buscando NUREJ {nurej} dinámicamente en Chuquisaca...")
                meta = resolver_nurej_dinamico(nurej)
                if not meta:
                    print(f"No se pudo resolver el NUREJ {nurej} en Chuquisaca.")
                    continue
                cat[nurej] = meta
                cat_extra[nurej] = meta

            try:
                datos = consultar_expediente(nurej, meta)
            except Exception as e:
                print(f"[ERROR consultando {nurej}] {e}")
                continue

            if op == "2":
                imprimir_resumen(datos, ultimos=15)
            elif op == "3":
                cant_txt = input("¿Cuántos últimos archivos descargar? [Enter = 5]: ").strip()
                cant = int(cant_txt) if cant_txt.isdigit() and int(cant_txt) > 0 else 5
                archivos = descargar_ultimos_archivos(datos, cantidad=cant, incluir_notificaciones=False)
                print(f"\nListo: {len(archivos)} archivo(s) guardados en: {CARPETA_DESCARGAS / nurej}")
            elif op == "4":
                cas = listar_casillero_solo_lectura(meta)
                print(f"\nÚltimas 10 notificaciones en casillero de {nurej} (SOLO LECTURA):")
                ult10 = cas[-10:]
                for idx, c in enumerate(ult10, 1):
                    print(f"  {idx:2d}) {c.get('fecha')} | Nro: {c.get('nronotificacion')} | {c.get('actuado')} | {c.get('unidad')}")
                conf = input("\n¿Descargar una cédula? ATENCIÓN: esto puede registrar notificación electrónica. Escribe el número (1-10) o Enter para cancelar: ").strip()
                if conf.isdigit() and 1 <= int(conf) <= len(ult10):
                    c = ult10[int(conf) - 1]
                    raw = post_api(
                        "/distrito/notificacionpost/",
                        {
                            "idexpediente": int(meta["idexpediente"]),
                            "idseguimientoexpediente": c.get("idseguimientoexpediente"),
                            "idnotificacion": c.get("idnotificacion", -999),
                            "nronotificacion": c.get("nronotificacion", ""),
                            "rpa": RPA_DEFECTO,
                            "ip": IP_CHUQUISACA,
                            "opcion": 1,
                        },
                    )
                    dest = CARPETA_DESCARGAS / nurej / f"NOTIFICACION_{nombre_seguro(str(c.get('fecha','')))}_{nombre_seguro(str(c.get('nronotificacion') or c.get('idseguimientoexpediente')))}.pdf"
                    sz = guardar_b64_pdf(raw, dest)
                    print(f"Descargada ({sz:,} bytes): {dest}")
            elif op == "5":
                dest = descargar_caratula(datos)
                print(f"Carátula guardada en: {dest}" if dest else "No se pudo obtener la carátula.")
            elif op == "6":
                html_path = generar_html_reporte(datos)
                print(f"Reporte generado: {html_path}")
                webbrowser.open(html_path.as_uri())


def main() -> int:
    ap = argparse.ArgumentParser(description="Consultor Directo SIREJ Chuquisaca")
    ap.add_argument("--nurej", help="NUREJ específico a consultar")
    ap.add_argument("--descargar", type=int, default=0, help="Descargar los últimos N archivos del NUREJ")
    ap.add_argument("--html", action="store_true", help="Generar y abrir reporte HTML")
    args = ap.parse_args()

    if not args.nurej:
        return menu_interactivo()

    cat = cargar_catalogo_db()
    meta = cat.get(args.nurej) or resolver_nurej_dinamico(args.nurej)
    if not meta:
        print(f"No se encontró el NUREJ {args.nurej} en Chuquisaca.")
        return 1
    datos = consultar_expediente(args.nurej, meta)
    imprimir_resumen(datos, ultimos=15)
    if args.descargar > 0:
        descargar_ultimos_archivos(datos, cantidad=args.descargar)
    if args.html:
        p = generar_html_reporte(datos)
        webbrowser.open(p.as_uri())
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
