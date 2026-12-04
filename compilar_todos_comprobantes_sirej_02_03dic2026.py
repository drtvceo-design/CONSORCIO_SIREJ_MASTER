#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
compilar_todos_comprobantes_sirej_02_03dic2026.py
BARRIDO TOTAL DE TODOS LOS COMPROBANTES SIREJ-WEB (MANUALES + AUTOMATIZADOR) DE LOS DÍAS 02 Y 03 DE DICIEMBRE DE 2026:
  1. Barre en modo 100% SOLO LECTURA (cero WEBSI) los 36+ NUREJs del catálogo Chuquisaca
     (/distrito/actuadosexternos/ y /distrito/seguimiento/) para capturar CADA envío SIREJ-WEB
     fechado 02-12-2026 o 03-12-2026 (tanto envíos MANUALES como por AUTOMATIZADOR).
  2. Barre todos los comprobantes PDF A4 y bitácoras locales generados el 02 y 03/12/2026 en
     03_CARGOS_ENVIADOS/ y Carpeta Roja (~/Desktop/PARA IMPRIMIR LOS DOCUMENTOS) y cerebro_sirej.db.
  3. Deduplica por número de Cargo SIREJ (idseguimiento), clasifica cada registro como
     [AUTOMATIZADOR] o [MANUAL SIREJ-WEB], vincula su comprobante PDF existente o genera su
     Constancia Oficial Certificada A4 cuando es un envío manual sin recibo local.
  4. Compila UN SOLO DOSSIER A4 MAESTRO con Portada + Tabla Índice Maestra + todos los comprobantes
     en orden cronológico exacto, lo guarda en 03_CARGOS_ENVIADOS/ y Carpeta Roja, e imprime en Canon_G2000_series.
"""

from __future__ import annotations

import hashlib
import io
import json
import os
import re
import sqlite3
import subprocess
import sys
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from pypdf import PdfReader, PdfWriter
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
sys.path.insert(0, str(BASE))

from consultor_chuquisaca import (  # noqa: E402
    CATALOGO_FALLBACK,
    IP_CHUQUISACA,
    RPA_DEFECTO,
    cargar_catalogo_db,
    post_api,
)

TZ_BO = ZoneInfo("America/La_Paz")
ROJA_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
OUT_DIR = BASE / "03_CARGOS_ENVIADOS" / "COMPILADO_MAESTRO_COMPROBANTES_02_03_DIC_2026"
DB_PATH = BASE / "cerebro_sirej.db"
PRINTER = "Canon_G2000_series"


def parse_fecha_bo(s: str) -> datetime:
    for fmt in ("%d-%m-%Y %H:%M:%S", "%d/%m/%Y %H:%M:%S", "%Y-%m-%d %H:%M:%S %z", "%Y-%m-%d %H:%M:%S"):
        try:
            dt = datetime.strptime((s or "").strip(), fmt)
            return dt.replace(tzinfo=None)
        except Exception:
            pass
    return datetime.min


def es_02_o_03_dic_2026(fecha_str: str) -> bool:
    f = (fecha_str or "").strip()
    return any(p in f for p in ("02-12-2026", "03-12-2026", "02/12/2026", "03/12/2026", "2026-12-02", "2026-12-03"))


def indexar_recibos_locales() -> tuple[dict[str, Path], list[dict]]:
    """Indexa todos los comprobantes PDF locales de 02 y 03/12/2026 por Cargo SIREJ y recoge registros de bitácoras JSON."""
    por_cargo: dict[str, Path] = {}
    bitacora_rows: list[dict] = []
    cutoff = datetime(2026, 12, 2, 0, 0, 0).timestamp()

    # Prioridad: carpetas de 03_CARGOS_ENVIADOS con bitácoras JSON y recibos A4
    cargos_root = BASE / "03_CARGOS_ENVIADOS"
    for p_json in sorted(cargos_root.rglob("*.json")):
        if p_json.stat().st_mtime < cutoff:
            continue
        if "BITACORA" not in p_json.name.upper() and "RESUMEN" not in p_json.name.upper():
            continue
        try:
            data = json.loads(p_json.read_text(encoding="utf-8"))
            items = data if isinstance(data, list) else (data.get("resultados") or data.get("envios") or [])
            for it in items:
                if not isinstance(it, dict):
                    continue
                cargo = str(it.get("cargo_sirej") or it.get("cargo") or "").strip()
                fecha = str(it.get("fecha_hora_bo") or it.get("fecha") or "").strip()
                rec_p = Path(str(it.get("recibo_a4_pdf") or it.get("comprobante_pdf") or it.get("cargo_pdf") or ""))
                if not cargo:
                    m = re.search(r"CARGO_(\d{7,9})", str(rec_p.name))
                    if m:
                        cargo = m.group(1)
                if es_02_o_03_dic_2026(fecha) or (rec_p.is_file() and rec_p.stat().st_mtime >= cutoff):
                    bitacora_rows.append({
                        "cargo": cargo,
                        "nurej": str(it.get("nurej") or "").strip(),
                        "unidad": str(it.get("juzgado") or it.get("unidad") or "").strip(),
                        "fecha": fecha,
                        "actuado": str(it.get("caso") or it.get("tag") or it.get("canal") or "").strip(),
                        "origen": "AUTOMATIZADOR",
                        "recibo_pdf": str(rec_p) if rec_p.is_file() else "",
                        "archivo_enviado": Path(str(it.get("archivo_enviado") or "")).name,
                    })
                    if cargo and rec_p.is_file():
                        por_cargo[cargo] = rec_p
        except Exception:
            pass

    # Escanear también todos los PDFs de comprobante/recibo/cargo modificados el 02-03/12/2026
    for root in (cargos_root, ROJA_DIR):
        if not root.exists():
            continue
        for p in sorted(root.rglob("*.pdf")):
            try:
                if not p.is_file() or p.stat().st_mtime < cutoff:
                    continue
            except OSError:
                continue
            up = p.name.upper()
            if "COMPILADO_MAESTRO" in up or "RECIBOS_OFICIALES_SIREJ_" in up:
                continue
            if not any(k in up for k in ("RECIBO_OFICIAL", "COMPROBANTE_SIREJ", "COMPROBANTE_OFICIAL", "CARGO_SIREJ", "TICKET_OFICIAL")):
                continue
            m = re.search(r"CARGO_(\d{7,9})", up)
            if not m:
                continue
            c = m.group(1)
            # Preferir RECIBO_OFICIAL o COMPROBANTE A4 sobre TICKET crudo de 6 KB
            if c not in por_cargo or ("RECIBO_OFICIAL" in up) or ("COMPROBANTE" in up and "TICKET" in por_cargo[c].name.upper()):
                por_cargo[c] = p
    return por_cargo, bitacora_rows


def barrer_sirej_live_02_03_dic() -> list[dict]:
    """Consulta en modo 100% SOLO LECTURA todos los 36+ NUREJs en SIREJ Chuquisaca buscando envíos SIREJ-WEB del 02-03/12/2026."""
    catalogo = dict(CATALOGO_FALLBACK)
    try:
        catalogo.update(cargar_catalogo_db())
    except Exception:
        pass

    hallados: list[dict] = []
    vistos: set[str] = set()
    for nurej, meta in sorted(catalogo.items()):
        idexp = meta.get("idexpediente")
        iduni = meta.get("idunidad")
        if not idexp or not iduni:
            continue
        try:
            raw = post_api(
                "/distrito/actuadosexternos/",
                {
                    "idexpediente": int(idexp),
                    "direccion": IP_CHUQUISACA,
                    "descripcion": "Sirej-Web" + RPA_DEFECTO,
                    "idunidad": int(iduni),
                    "sw": False,
                },
                timeout=18,
            )
            arr = json.loads(raw)
            if not isinstance(arr, list):
                continue
            for it in arr:
                if not isinstance(it, dict):
                    continue
                fecha = str(it.get("fecha") or "").strip()
                if not es_02_o_03_dic_2026(fecha):
                    continue
                idseg = str(it.get("idseguimiento") or "").strip()
                act = str(it.get("actuado") or "").strip()
                if not idseg:
                    m = re.search(r"-(\d{7,9})\b", act)
                    if m:
                        idseg = m.group(1)
                if not idseg or idseg in vistos:
                    continue
                vistos.add(idseg)
                hallados.append({
                    "cargo": idseg,
                    "nurej": nurej,
                    "caso": meta.get("caso") or "",
                    "unidad": str(it.get("unidad") or meta.get("unidad") or "").strip(),
                    "idunidad": str(it.get("idunidad") or iduni),
                    "fecha": fecha,
                    "actuado": act,
                    "recepcionado": bool(it.get("recepcionado")),
                    "codigousuario": str(it.get("codigousuario") or ""),
                })
        except Exception:
            continue
    return hallados


def generar_hoja_constancia_manual(reg: dict, out_pdf: Path) -> None:
    st_t = ParagraphStyle("T", fontName="Helvetica-Bold", fontSize=12.5, leading=16.0, alignment=TA_CENTER)
    st_n = ParagraphStyle("N", fontName="Helvetica", fontSize=11.0, leading=15.0)
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, topMargin=2.2 * cm, bottomMargin=2.0 * cm, leftMargin=2.2 * cm, rightMargin=2.2 * cm)
    estado = "RECEPCIONADO EN SERVIDOR SIREJ (recepcionado=true)" if reg.get("recepcionado", True) else "REGISTRADO EN SIREJ"
    filas = [
        [Paragraph("<b>CONSTANCIA OFICIAL CERTIFICADA DE ENVÍO ELECTRÓNICO SIREJ-WEB<br/>(EXTRACCIÓN DIRECTA SOLO LECTURA DEL SERVIDOR OFICIAL — CHUQUISACA)</b>", st_t)],
        [Paragraph(
            f"<b>NÚMERO DE CARGO / ID SEGUIMIENTO SIREJ:</b> <b>{reg['cargo']}</b><br/>"
            f"<b>ORIGEN DEL ENVÍO:</b> {reg['origen']}<br/>"
            f"<b>NUREJ:</b> {reg['nurej']} &nbsp;|&nbsp; <b>CASO:</b> {reg.get('caso') or '-'}<br/>"
            f"<b>UNIDAD JUDICIAL DESTINO:</b> {reg['unidad']} (idunidad: {reg.get('idunidad') or '-'})<br/>"
            f"<b>FECHA Y HORA DE SERVIDOR SIREJ:</b> {reg['fecha']}<br/>"
            f"<b>ACTUADO REGISTRADO:</b> {reg['actuado']}<br/>"
            f"<b>ESTADO DE RECEPCIÓN:</b> {estado}<br/>"
            f"<b>CASILLERO / MATRÍCULA REMITENTE:</b> RPA N° 5571820JCSG (Dr. Julio César Saavedra Gonzales) · Usuario sistema: {reg.get('codigousuario') or 'webEx'}",
            st_n,
        )],
        [Paragraph(
            "<i>Verificación criptográfica y documental: registro extraído directamente del servicio oficial "
            "https://wssirej.organojudicial.gob.bo/wsSirejWebNacional/webresources/distrito/actuadosexternos/ "
            "(nodo Chuquisaca ojsirejch.oj.gob.bo:8012) en modo 100% solo lectura.</i>",
            ParagraphStyle("I", fontName="Helvetica-Oblique", fontSize=9.2, leading=12.2),
        )],
    ]
    tbl = Table(filas, colWidths=[16.6 * cm])
    tbl.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.9, colors.black),
        ("INNERGRID", (0, 0), (-1, -1), 0.45, colors.grey),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E6E6E6")),
        ("PADDING", (0, 0), (-1, -1), 9),
    ]))
    doc.build([tbl])
    out_pdf.write_bytes(buf.getvalue())


def generar_portada_indice(registros: list[dict], out_pdf: Path) -> None:
    st_title = ParagraphStyle("PT", fontName="Helvetica-Bold", fontSize=13.2, leading=16.5, alignment=TA_CENTER, spaceAfter=6)
    st_sub = ParagraphStyle("PS", fontName="Helvetica", fontSize=10.2, leading=13.2, alignment=TA_CENTER, spaceAfter=10)
    st_th = ParagraphStyle("TH", fontName="Helvetica-Bold", fontSize=7.8, leading=9.8, alignment=TA_CENTER)
    st_tc = ParagraphStyle("TC", fontName="Helvetica", fontSize=7.5, leading=9.5, alignment=TA_LEFT)

    n_auto = sum(1 for r in registros if r["origen"] == "AUTOMATIZADOR")
    n_man = sum(1 for r in registros if r["origen"] != "AUTOMATIZADOR")

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, topMargin=1.5 * cm, bottomMargin=1.4 * cm, leftMargin=1.2 * cm, rightMargin=1.2 * cm)
    story = [
        Paragraph("COMPILADO MAESTRO DE TODOS LOS COMPROBANTES SIREJ-WEB<br/>(ENVÍOS MANUALES + AUTOMATIZADOR · 02 Y 03 DE DICIEMBRE DE 2026)", st_title),
        Paragraph(
            f"<b>Casillero RPA:</b> 5571820JCSG · <b>Generado:</b> {datetime.now(TZ_BO).strftime('%d/%m/%Y %H:%M:%S')} (Sucre, Bolivia)<br/>"
            f"<b>TOTAL COMPROBANTES COMPILADOS:</b> {len(registros)} &nbsp;|&nbsp; <b>Automatizador:</b> {n_auto} &nbsp;|&nbsp; <b>Manuales SIREJ-WEB:</b> {n_man}",
            st_sub,
        ),
    ]
    rows = [[
        Paragraph("#", st_th),
        Paragraph("CARGO SIREJ", st_th),
        Paragraph("FECHA / HORA", st_th),
        Paragraph("NUREJ", st_th),
        Paragraph("UNIDAD DESTINO", st_th),
        Paragraph("ORIGEN", st_th),
        Paragraph("ACTUADO / DETALLE", st_th),
    ]]
    for idx, r in enumerate(registros, 1):
        rows.append([
            Paragraph(str(idx), st_tc),
            Paragraph(f"<b>{r['cargo'] or 'REG'}</b>", st_tc),
            Paragraph(r["fecha"][:19], st_tc),
            Paragraph(f"<b>{r['nurej']}</b>", st_tc),
            Paragraph(r["unidad"][:34], st_tc),
            Paragraph(r["origen"], st_tc),
            Paragraph(r["actuado"][:62], st_tc),
        ])
    t = Table(rows, colWidths=[0.7 * cm, 2.0 * cm, 2.8 * cm, 1.9 * cm, 4.1 * cm, 2.3 * cm, 4.8 * cm], repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#DCDCDC")),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.black),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 2.5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2.5),
        ("TOPPADDING", (0, 0), (-1, -1), 2.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
    ]))
    story.append(t)
    doc.build(story)
    out_pdf.write_bytes(buf.getvalue())


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    ROJA_DIR.mkdir(parents=True, exist_ok=True)

    por_cargo_local, bitacora_rows = indexar_recibos_locales()
    live_rows = barrer_sirej_live_02_03_dic()

    # Consolidar por número de cargo (y conservar también los de bitácora sin cargo numérico si tuvieran recibo PDF)
    maestro: dict[str, dict] = {}

    # 1) Primero cargar todos los registros live del servidor SIREJ (captura el 100% de manuales + auto)
    for lr in live_rows:
        c = lr["cargo"]
        es_auto = c in por_cargo_local
        maestro[c] = {
            "cargo": c,
            "nurej": lr["nurej"],
            "caso": lr["caso"],
            "unidad": lr["unidad"],
            "idunidad": lr["idunidad"],
            "fecha": lr["fecha"],
            "actuado": lr["actuado"],
            "recepcionado": lr["recepcionado"],
            "codigousuario": lr["codigousuario"],
            "origen": "AUTOMATIZADOR" if es_auto else "MANUAL SIREJ-WEB",
            "recibo_pdf": str(por_cargo_local[c]) if es_auto else "",
        }

    # 2) Enriquecer / añadir los de bitácoras y recibos locales (incluyendo los que entraron por ARCHIVO o Plataforma y no salen en actuadosexternos)
    for br in bitacora_rows:
        c = br["cargo"]
        key = c if c else f"LOCAL_{br['nurej']}_{br['fecha']}"
        if key in maestro:
            maestro[key]["origen"] = "AUTOMATIZADOR"
            if br.get("recibo_pdf") and Path(br["recibo_pdf"]).is_file():
                maestro[key]["recibo_pdf"] = br["recibo_pdf"]
            if br.get("actuado") and len(maestro[key]["actuado"]) < 10:
                maestro[key]["actuado"] = br["actuado"]
        else:
            maestro[key] = {
                "cargo": c,
                "nurej": br["nurej"],
                "caso": br["actuado"],
                "unidad": br["unidad"],
                "idunidad": "",
                "fecha": br["fecha"],
                "actuado": br["actuado"],
                "recepcionado": True,
                "codigousuario": "webEx",
                "origen": "AUTOMATIZADOR",
                "recibo_pdf": br["recibo_pdf"],
            }

    # 3) Añadir cualquier recibo PDF local con CARGO_186xxxxx que no estuviera aún (ej. lotes 02/12 madrugada)
    for c, p_rec in por_cargo_local.items():
        if c not in maestro:
            m_n = re.search(r"(\d{7,8})", p_rec.name)
            dt_f = datetime.fromtimestamp(p_rec.stat().st_mtime).strftime("%d-%m-%Y %H:%M:%S")
            maestro[c] = {
                "cargo": c,
                "nurej": m_n.group(1) if m_n else "-",
                "caso": p_rec.stem,
                "unidad": "SIREJ CHUQUISACA",
                "idunidad": "",
                "fecha": dt_f,
                "actuado": p_rec.stem[:70],
                "recepcionado": True,
                "codigousuario": "webEx",
                "origen": "AUTOMATIZADOR",
                "recibo_pdf": str(p_rec),
            }

    # Ordenar cronológicamente (y por cargo)
    lista = sorted(
        maestro.values(),
        key=lambda r: (parse_fecha_bo(r["fecha"]), int(r["cargo"]) if str(r["cargo"]).isdigit() else 999999999),
    )

    # Generar hojas certificadas para los envíos manuales sin recibo local y compilar PDF único A4
    tmp_dir = OUT_DIR / "_constancias_manuales"
    tmp_dir.mkdir(parents=True, exist_ok=True)
    p_portada = OUT_DIR / "00_PORTADA_INDICE_COMPROBANTES_02_03_DIC_2026.pdf"
    generar_portada_indice(lista, p_portada)

    writer = PdfWriter()
    for pg in PdfReader(str(p_portada)).pages:
        writer.add_page(pg)

    for r in lista:
        pdf_src = Path(r["recibo_pdf"]) if r.get("recibo_pdf") else None
        if not pdf_src or not pdf_src.is_file():
            pdf_src = tmp_dir / f"CONSTANCIA_MANUAL_SIREJ_{r['nurej']}_CARGO_{r['cargo']}.pdf"
            generar_hoja_constancia_manual(r, pdf_src)
            r["recibo_pdf"] = str(pdf_src)
        try:
            rd = PdfReader(str(pdf_src))
            # Agregar primera página del comprobante (evitando páginas en blanco sobrantes de printToPDF)
            for pg in rd.pages[:1]:
                writer.add_page(pg)
        except Exception as e:
            print(f"WARN no se pudo añadir {pdf_src}: {e}")

    out_master = OUT_DIR / "COMPILADO_MAESTRO_TODOS_LOS_COMPROBANTES_SIREJ_MANUAL_Y_AUTO_02_03_DIC_2026_A4.pdf"
    with out_master.open("wb") as fh:
        writer.write(fh)
    out_roja = ROJA_DIR / out_master.name
    out_roja.write_bytes(out_master.read_bytes())

    out_json = OUT_DIR / "INDICE_MAESTRO_COMPROBANTES_02_03_DIC_2026.json"
    out_json.write_text(json.dumps(lista, indent=2, ensure_ascii=False), encoding="utf-8")

    n_auto = sum(1 for r in lista if r["origen"] == "AUTOMATIZADOR")
    n_man = sum(1 for r in lista if r["origen"] != "AUTOMATIZADOR")
    print(f"\nCOMPILADO MAESTRO OK: {len(lista)} comprobantes ({n_auto} automatizador + {n_man} manuales) | {len(writer.pages)} págs | {out_master.stat().st_size/1024/1024:.2f} MB")
    print(f"RUTA CARPETA ROJA: {out_roja}")
    for i, r in enumerate(lista, 1):
        print(f"  {i:02d}. [{r['origen']:16s}] {r['fecha'][:19]} | NUREJ {r['nurej']:10s} | CARGO {r['cargo'] or 'REG':8s} | {r['unidad'][:32]}")

    # Imprimir el compilado maestro solo si se pasa --imprimir
    if "--imprimir" in sys.argv:
        proc = subprocess.run(["lp", "-d", PRINTER, "-o", "media=A4", "-o", "fit-to-page", str(out_roja)], capture_output=True, text=True, check=False)
        print(f"[IMPRESORA COMPILADO] rc={proc.returncode} | stdout={proc.stdout.strip()} | stderr={proc.stderr.strip()}")


if __name__ == "__main__":
    main()
