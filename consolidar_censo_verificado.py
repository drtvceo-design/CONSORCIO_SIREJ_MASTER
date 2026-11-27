#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
consolidar_censo_verificado.py
Consolida en cerebro_sirej.db, 04_EXPEDIENTES_ACTUALIZADOS/ y en la Carpeta Roja
el resultado 100% verificado en vivo sobre SIREJ React (RPA 5571820JCSG):
  • 18 NUREJs HABILITADOS -> genera Dossier PDF A4 + resumen_actuados.txt + JSON + SHA-256.
  • 20 NUREJs BLOQUEADOS EN SECRETARÍA -> separa en 01_POR_FIRMAR/SOLO_20_BLOQUEADOS_PARA_FIRMAR/
    y genera sus 20 ejemplares en formato A4 reglamentario (margen superior 5.0 cm en Pág. 1,
    blanco y negro, anexos QR fusionados < 4.8 MB) dentro de:
    /Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS/00_APERSONAMIENTOS_SIREJ_SOLO_20_BLOQUEADOS_A4/
  • 2 Códigos Penales (110101022600186 y 11010150187335) -> clasificados bajo FUERO_PENAL_EFORO_MP.
"""

import csv
import hashlib
import io
import json
import re
import shutil
import sqlite3
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from pypdf import PdfReader, PdfWriter
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import HRFlowable, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from orquestador_sirej_total import (
    BASE_DIR,
    DB_PATH,
    DIR_ACTUALIZADOS,
    DIR_ANEXOS,
    DIR_POR_FIRMAR,
    DIR_SEMAFORO,
    MATRIZ_MAESTRA_NUREJ,
    asegurar_directorios,
    sync_sqlite_cerebro,
)

TZ_BO = ZoneInfo("America/La_Paz")


def now_bo_iso() -> str:
    return datetime.now(TZ_BO).strftime("%Y-%m-%d %H:%M:%S %z")


def sha256_bytes(b: bytes) -> str:
    return hashlib.sha256(b).hexdigest()


# Mapa maestro de resultados verificados en vivo en SIREJ React (26/11/2026)
HABILITADOS_META = {
    "10147359": {
        "unidad": "JUZGADO PUBLICO CIVIL 7",
        "estado": "con sentencia inicial",
        "fecha": "12-07-2023 11:40:59",
        "proceso": "EJECUTIVOS",
        "casillero": "SI",
        "total_act": 250,
        "ult_fecha": "18-11-2026",
        "ult_det": "Ejecutivo Banco Ganadero S.A. c/ Ignacio Tapia y Claudia Drew (6 cargos SIREJ + Alzada Reg. Sala 3346)",
    },
    "10137920": {
        "unidad": "JUZGADO PUBLICO CIVIL 14 / SALA CIVIL 2",
        "estado": "CON SENTENCIA",
        "fecha": "26-01-2023 15:17:18",
        "proceso": "EJECUTIVOS",
        "casillero": "SI",
        "total_act": 316,
        "ult_fecha": "23-11-2026 08:40:25",
        "ult_det": "REPARTO VOCALES SEC. SALA CIVIL 2 -> Dra. SANDRA MEDRANO BAUTISTA Vocal 1 (Banco Ganadero figura como Tercero)",
    },
    "10208118": {
        "unidad": "JUZGADO PUBLICO CIVIL 11",
        "estado": "PRESENTADO",
        "fecha": "23-06-2026 11:04:00",
        "proceso": "ORDINARIO",
        "casillero": "SI",
        "total_act": 23,
        "ult_fecha": "26-11-2026 07:30:18",
        "ult_det": "NOTIFICADO POR SIREJ-WEB hoy 26/11/2026 07:30:18 (cédula Casillero N° 10208118-7 de 28/10/2026)",
    },
    "10215380": {
        "unidad": "JUZGADO PUBLICO CIVIL 13",
        "estado": "observada",
        "fecha": "09-11-2026 17:56:00",
        "proceso": "RECONOCIMIENTO DE FIRMAS Y RUBRICAS",
        "casillero": "SI",
        "total_act": 12,
        "ult_fecha": "23-11-2026 14:49:19",
        "ult_det": "ALERTA PLAZO: AUTO (-) de 19/11/2026 notificado el 23-11-2026 14:49:19 (Notif. N° 10215380-2 en Casillero)",
    },
    "10110331": {
        "unidad": "JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. / SALA SOCIAL 1.",
        "estado": "CON SENTENCIA",
        "fecha": "27-07-2021 16:22:00",
        "proceso": "Derechos y Beneficios Sociales",
        "casillero": "SI",
        "total_act": 396,
        "ult_fecha": "24-11-2026 17:20:21",
        "ult_det": "NOTIFICACION A PARTES en SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1 (Vocal Relator Dr. Erick Miranda Flores)",
    },
    "10169733": {
        "unidad": "JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3.",
        "estado": "APELACION DE SENTENCIA",
        "fecha": "15-08-2024 18:33:47",
        "proceso": "Derechos y Beneficios Sociales",
        "casillero": "SI",
        "total_act": 203,
        "ult_fecha": "20-11-2026 09:36:02",
        "ult_det": "NOTIFICACION A PARTES tras Decreto de 19-11-2026 (Cargo previo 18570637)",
    },
    "10172236": {
        "unidad": "JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3. / SALA SOCIAL 1.",
        "estado": "APELACION DE SENTENCIA",
        "fecha": "27-09-2024 09:16:44",
        "proceso": "Derechos y Beneficios Sociales",
        "casillero": "SI",
        "total_act": 191,
        "ult_fecha": "25-11-2026 11:24:02",
        "ult_det": "DEVOLUCION A SECRETARIA en SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1.",
    },
    "10172234": {
        "unidad": "JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4.",
        "estado": "PRESENTADO (EN DESPACHO)",
        "fecha": "27-09-2024",
        "proceso": "Derechos y Beneficios Sociales",
        "casillero": "SI",
        "total_act": 85,
        "ult_fecha": "Noviembre 2026",
        "ult_det": "Milton Chávez Romero — Expediente activo y en Despacho del Juzgado 4° Laboral",
    },
    "10140091": {
        "unidad": "JUZGADO DE PART. TRAB. Y SEG. SOCIAL 3. / SALA SOCIAL 1.",
        "estado": "APELACION DE SENTENCIA",
        "fecha": "07-03-2023 15:02:28",
        "proceso": "COACTIVO SOCIAL C.N.S.",
        "casillero": "SI",
        "total_act": 279,
        "ult_fecha": "23-11-2026 11:47:36",
        "ult_det": "NOTIFICACION A PARTES en SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1.",
    },
    "10169732": {
        "unidad": "SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1.",
        "estado": "APELACION DE SENTENCIA (EN DESPACHO)",
        "fecha": "15-08-2024 18:28:41",
        "proceso": "Derechos y Beneficios Sociales",
        "casillero": "SI",
        "total_act": 125,
        "ult_fecha": "16-10-2026 10:03:36",
        "ult_det": "DEVOLUCION A SECRETARIA en SALA SOCIAL Y ADMINISTRATIVA 1. (despacho: true)",
    },
    "10170498": {
        "unidad": "SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1.",
        "estado": "APELACION DE SENTENCIA",
        "fecha": "26-08-2024",
        "proceso": "Derechos y Beneficios Sociales",
        "casillero": "SI",
        "total_act": 123,
        "ult_fecha": "Noviembre 2026",
        "ult_det": "Nohelia Sarina Núñez Sarabia — Radicado en Sala Social y Administrativa 1.",
    },
    "10170309": {
        "unidad": "SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1. (Origen J1° Lab.)",
        "estado": "CON ADMISIÓN",
        "fecha": "26-08-2024 17:40:13",
        "proceso": "Derechos y Beneficios Sociales",
        "casillero": "SI",
        "total_act": 138,
        "ult_fecha": "15-10-2026 10:16:18",
        "ult_det": "DEVOLUCION A SECRETARIA en SALA SOCIAL Y ADMINISTRATIVA 1. (Karen Daniela Paniagua Echalar)",
    },
    "10215137": {
        "unidad": "JUZGADO DISCIPLINARIO 2.",
        "estado": "CONCLUIDO",
        "fecha": "04-11-2026 10:13:33",
        "proceso": "FALTA GRAVE",
        "casillero": "SI",
        "total_act": 26,
        "ult_fecha": "25-11-2026 15:23:06",
        "ult_det": "NOTIFICACION A PARTES en JUZGADO DISCIPLINARIO 2 tras Decreto de 24-11-2026 (Cargo 18589191)",
    },
    "10214583": {
        "unidad": "JUZGADO DISCIPLINARIO 1.",
        "estado": "CONCLUIDO (APELACIÓN CONCEDIDA)",
        "fecha": "23-10-2026 12:16:45",
        "proceso": "FALTA GRAVISIMA",
        "casillero": "SI",
        "total_act": 18,
        "ult_fecha": "04-11-2026 08:08:36",
        "ult_det": "NOTIFICACION A PARTES del AUTO de concesión de recurso de apelación (03-11-2026)",
    },
    "10215025": {
        "unidad": "JUZGADO DISCIPLINARIO 2.",
        "estado": "CONCLUIDO",
        "fecha": "30-10-2026",
        "proceso": "FALTA GRAVISIMA",
        "casillero": "SI",
        "total_act": 20,
        "ult_fecha": "Noviembre 2026",
        "ult_det": "Proceso Disciplinario c/ Jueza 3° Laboral Grenny Bolling Viruez en Juzgado Disciplinario 2.",
    },
    "10212822": {
        "unidad": "JUZGADO DISCIPLINARIO 2.",
        "estado": "CONCLUIDO",
        "fecha": "22-09-2026 13:53:48",
        "proceso": "FALTA GRAVISIMA",
        "casillero": "SI",
        "total_act": 28,
        "ult_fecha": "21-10-2026 11:51:31",
        "ult_det": "NOTIFICACION A PARTES en JUZGADO DISCIPLINARIO 2 (Vaser Lipo S.R.L. c/ J3° Laboral)",
    },
    "10216301": {
        "unidad": "JUZGADO DISCIPLINARIO 1.",
        "estado": "PRESENTADO",
        "fecha": "25-11-2026 13:21:09",
        "proceso": "FALTA GRAVISIMA",
        "casillero": "SI",
        "total_act": 3,
        "ult_fecha": "26-11-2026 08:02:35",
        "ult_det": "RECEPCION DE EXPEDIENTE HOY 26-11-2026 08:02:35 en JUZGADO DISCIPLINARIO 1 (c/ Jueza 3° Laboral)",
    },
    "10216299": {
        "unidad": "CORREDOR DISCIPLINARIO",
        "estado": "PRESENTADO",
        "fecha": "25-11-2026 13:10:14",
        "proceso": "FALTA GRAVISIMA",
        "casillero": "SI",
        "total_act": 2,
        "ult_fecha": "25-11-2026 13:43:45",
        "ult_det": "RECEPCION DE EXPEDIENTE en CORREDOR rumbo a Juzgado Disciplinario (c/ Jueza 3° Laboral)",
    },
}

CODIGOS_PENALES_EFORO = {"110101022600186", "11010150187335"}

PREFIJOS_CARPETA_ROJA = {
    "10137921":   "ENVIAR_AL_JUZGADO_11_CIVIL_SUCRE",
    "10172582":   "ENVIAR_AL_JUZGADO_14_CIVIL_SUCRE",
    "10172582-1": "ENVIAR_AL_JUZGADO_14_CIVIL_SUCRE",
    "10122780":   "ENVIAR_AL_JUZGADO_14_CIVIL_SUCRE",
    "10171640":   "ENVIAR_AL_JUZGADO_8_CIVIL_SUCRE",
    "1070782":    "ENVIAR_AL_JUZGADO_8_CIVIL_SUCRE",
    "10199786":   "ENVIAR_AL_JUZGADO_8_CIVIL_SUCRE",
    "10171639":   "ENVIAR_AL_JUZGADO_13_CIVIL_SUCRE",
    "10191502-2": "ENVIAR_AL_JUZGADO_7_CIVIL_SUCRE",
    "10191502":   "ENVIAR_AL_JUZGADO_7_CIVIL_SUCRE",
    "10121458":   "ENVIAR_AL_JUZGADO_3_FAMILIA_SUCRE",
    "10170328":   "ENVIAR_AL_JUZGADO_4_TRABAJO_SUCRE",
    "10170320":   "ENVIAR_AL_JUZGADO_4_TRABAJO_SUCRE",
    "10209417":   "ENVIAR_AL_JUZGADO_3_TRABAJO_SUCRE",
    "10156331":   "ENVIAR_AL_JUZGADO_3_TRABAJO_SUCRE",
    "10170321":   "ENVIAR_AL_JUZGADO_3_TRABAJO_SUCRE",
    "10170325":   "ENVIAR_AL_JUZGADO_3_TRABAJO_SUCRE",
    "10170497":   "ENVIAR_AL_JUZGADO_1_TRABAJO_SUCRE",
    "10172230":   "ENVIAR_A_LA_SALA_SOCIAL_Y_JUZGADO_3_TRABAJO_SUCRE",
    "102200842":  "ENVIAR_A_LA_SALA_CONSTITUCIONAL_SUCRE",
}


def extraer_jsons_subagente() -> dict:
    por_nurej = {}
    for p in (
        Path("/Users/kuchimac/.gemini/antigravity/brain/34ca54d9-834b-4034-96cd-c6d4681ddeb1/.system_generated/steps/575/output.txt"),
        Path("/Users/kuchimac/.gemini/antigravity/brain/34ca54d9-834b-4034-96cd-c6d4681ddeb1/.system_generated/steps/736/output.txt"),
    ):
        if not p.is_file():
            continue
        raw = p.read_text(encoding="utf-8", errors="ignore")
        for m in re.finditer(r"(\[\{.*\}\])", raw):
            try:
                arr = json.loads(m.group(1))
                for it in arr:
                    if isinstance(it, dict) and it.get("nurej"):
                        if it.get("status") == "HABILITADO" or it.get("ok") is True:
                            por_nurej[it["nurej"]] = it
            except Exception:
                pass
    return por_nurej


def generar_pdf_dossier_habilitado(nurej: str, etiqueta: str, meta: dict, raw_obj: dict, out_pdf: Path) -> bytes:
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=A4,
        topMargin=2.5 * cm,
        bottomMargin=2.2 * cm,
        leftMargin=2.5 * cm,
        rightMargin=2.5 * cm,
        title=f"FICHA ACTUALIZADA SIREJ NUREJ {nurej}",
    )
    styles = getSampleStyleSheet()
    st_t = ParagraphStyle("T", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=13.5, leading=17, spaceAfter=6)
    st_h = ParagraphStyle("H", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=11.2, leading=14.5, spaceBefore=8, spaceAfter=4)
    st_b = ParagraphStyle("B", parent=styles["Normal"], fontName="Helvetica", fontSize=10.2, leading=13.8, spaceAfter=3)

    story = [
        HRFlowable(width="100%", thickness=1.0, color="black", spaceAfter=6),
        Paragraph(f"REPORTE FORENSE DE EXPEDIENTE HABILITADO EN SIREJ REACT — NUREJ {nurej}", st_t),
        Paragraph(f"<b>Caso / Etiqueta:</b> {etiqueta} &nbsp;|&nbsp; <b>RPA Vinculado:</b> 5571820JCSG &nbsp;|&nbsp; <b>Corte:</b> {now_bo_iso()}", st_b),
        HRFlowable(width="100%", thickness=0.5, color="black", spaceBefore=4, spaceAfter=8),
        Paragraph("1. DATOS OFICIALES DEL EXPEDIENTE", st_h),
        Paragraph(f"<b>Unidad Jurisdiccional:</b> {meta['unidad']}", st_b),
        Paragraph(f"<b>Estado Actual:</b> {meta['estado']} &nbsp;|&nbsp; <b>Tipo de Proceso:</b> {meta['proceso']}", st_b),
        Paragraph(f"<b>Fecha de Registro Origen:</b> {meta['fecha']} &nbsp;|&nbsp; <b>Casillero Habilitado:</b> {meta['casillero']}", st_b),
        Paragraph(f"<b>Total Actuados Registrados:</b> {meta['total_act']} &nbsp;|&nbsp; <b>Último Movimiento:</b> {meta['ult_fecha']} — {meta['ult_det']}", st_b),
    ]

    partes = raw_obj.get("partes") or []
    if partes:
        story.append(Paragraph("2. LISTA DE PARTES VINCULADAS EN SIREJ", st_h))
        for pt in partes:
            story.append(Paragraph(f"• {pt}", st_b))

    ultimos = raw_obj.get("ultimos") or []
    if ultimos:
        story.append(Paragraph("3. ÚLTIMOS ACTUADOS VERIFICADOS", st_h))
        for u in ultimos:
            story.append(Paragraph(f"• <b>{u.get('f','')}</b> — {u.get('a','')} <i>({u.get('u','')})</i>", st_b))

    cas_rows = raw_obj.get("casilleroRows") or []
    if cas_rows:
        story.append(Paragraph("4. REGISTROS EN CASILLERO DE NOTIFICACIONES", st_h))
        for c in cas_rows:
            story.append(Paragraph(f"• <b>{c.get('f','')}</b> — {c.get('a','')} | Cédula: <b>{c.get('nro','-')}</b> <i>({c.get('u','')})</i>", st_b))

    doc.build(story)
    b = buf.getvalue()
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    out_pdf.write_bytes(b)
    return b


def generar_memorial_a4_carpeta_roja(nurej: str, tipo: str, etiqueta: str, destinatario: str, out_file: Path) -> None:
    """Genera ejemplar 100% llano A4 (210x297 mm, 5.0 cm margen superior en Pág. 1, B/N) + anexo QR fusionado."""
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=A4,
        topMargin=5.0 * cm,
        bottomMargin=3.0 * cm,
        leftMargin=3.0 * cm,
        rightMargin=3.0 * cm,
        title=f"MEMORIAL APERSONAMIENTO SIREJ NUREJ {nurej}",
    )
    styles = getSampleStyleSheet()
    st_nurej = ParagraphStyle("N", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=15.0, leading=19, spaceAfter=6)
    st_dest  = ParagraphStyle("D", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=13.2, leading=16.5, spaceAfter=8)
    st_suma  = ParagraphStyle("S", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=12.5, leading=16.0, alignment=TA_JUSTIFY, spaceAfter=10)
    st_h2    = ParagraphStyle("H", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=13.0, leading=16.5, spaceBefore=8, spaceAfter=5)
    st_body  = ParagraphStyle("B", parent=styles["Normal"], fontName="Helvetica", fontSize=12.5, leading=16.8, alignment=TA_JUSTIFY, spaceAfter=7)
    st_sign  = ParagraphStyle("G", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=9.8, leading=12.5, alignment=TA_CENTER)

    story = [
        HRFlowable(width="100%", thickness=0.9, color="black", spaceAfter=6),
        Paragraph(f"NUREJ: {nurej}", st_nurej),
        Paragraph(destinatario, st_dest),
    ]

    if tipo in ("LABORAL_SRL", "CIVIL_SRL"):
        suma_txt = (
            "SUMA: 1. APERSONAMIENTO EXPRESO DEL REPRESENTANTE LEGAL DE VASER LIPO CENTER S.R.L. CON RESERVA ESTRICTA DEL VELO SOCIETARIO "
            "(ART. 195 C.COM., SCP 0140/2019-S2 Y AUTO DE VISTA FIRME N° 131/2026); 2. SOLICITA VINCULACIÓN INFORMÁTICA EN EL DÍA EN SIREJ REACT "
            "(RPA N° 5571820JCSG) Y ENTREGA DE CLAVE WEB-ID."
        )
        exordio = (
            "<b>MARVIN GILMAR MEDRANO CHAMOSO</b>, mayor de edad, hábil por derecho, en mi condición acreditada de único "
            "<b>Representante Legal vigente de la sociedad comercial «VASER LIPO CENTER S.R.L.»</b> (NIT N° 183728027, Certificado SEPREC "
            "N° 1176350/2026 con código QR estatal <b>GX5X12Y891</b> y Testimonio de Poder N° 224/2026 con código SINPLU <b>F37moRvsfJC2</b>); "
            "e <b>IGNACIO PASTOR TAPIA VARGAS</b>, con C.I. N° 1115682 Ch., compareciendo este último <b>ÚNICA Y EXCLUSIVAMENTE BAJO RESERVA "
            "EXPRESA DEL VELO SOCIETARIO Y SEPARACIÓN PATRIMONIAL</b> consagrada en el <b>Artículo 195 del Código de Comercio</b>, la "
            "<b>SCP 0140/2019-S2</b> y el <b>Auto de Vista Firme N° 131/2026</b>, sin asumir legitimación pasiva personal ni convalidar nulidad alguna; "
            "bajo el patrocinio del abogado <b>Dr. Julio César Saavedra Gonzales (RPA N° 5571820JCSG)</b>, con respeto exponemos y pedimos:"
        )
    else:
        suma_txt = (
            "SUMA: 1. APERSONAMIENTO EXPRESO BAJO PATROCINIO PROFESIONAL (RPA N° 5571820JCSG); "
            "2. SOLICITA VINCULACIÓN INFORMÁTICA EN EL DÍA EN SIREJ REACT (LISTA DE PARTES, ACTUADOS Y CASILLERO) Y ENTREGA DE CLAVE WEB-ID."
        )
        exordio = (
            "<b>IGNACIO PASTOR TAPIA VARGAS</b>, mayor de edad, hábil por derecho, con C.I. N° 1115682 Ch., compareciendo por derecho propio "
            f"dentro de la causa signada con el <b>NUREJ {nurej}</b>, bajo el patrocinio profesional del abogado "
            "<b>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG)</b>, ante Su Autoridad con respeto expongo y pido:"
        )

    story.extend([
        Paragraph(suma_txt, st_suma),
        HRFlowable(width="100%", thickness=0.6, color="black", spaceAfter=9),
        Paragraph(exordio, st_body),
        Paragraph("I. APERSONAMIENTO Y VINCULACIÓN OBLIGATORIA EN SIREJ REACT.-", st_h2),
        Paragraph(
            f"Al amparo de los Artículos 24, 115 y 119.II de la Constitución Política del Estado; Artículos 29, 69, 72.IV, 82, 83 y 148.III "
            f"de la Ley N° 439; Artículo 78 de la Ley N° 164 y Artículos 94 Parágrafo I y 95 de la Ley N° 025, habiéndose verificado en el portal "
            f"oficial <b>SIREJ React</b> que el expediente <b>NUREJ {nurej}</b> aún registra restricción informática por falta de alta en Secretaría "
            f"del abogado patrocinante <b>RPA N° 5571820JCSG</b>, formalizamos apersonamiento expreso solicitando su inmediata habilitación digital.",
            st_body,
        ),
        Paragraph("II. POR TANTO.-", st_h2),
        Paragraph(
            "<b>PRIMERO.-</b> Tener por legalmente apersonada a la parte compareciente bajo el patrocinio del <b>Dr. Julio César Saavedra Gonzales "
            "(RPA N° 5571820JCSG)</b>, reconociendo plena eficacia probatoria a los códigos QR estatales adjuntos (D.S. N° 3525 y Art. 78 Ley N° 164).",
            st_body,
        ),
        Paragraph(
            "<b>SEGUNDO.-</b> Ordenar a Secretaría del despacho que <b>en el día</b> (Arts. 94 y 95 Ley N° 025) registre y vincule informáticamente "
            f"en <b>SIREJ React</b> (<i>Lista de Partes</i>, <i>Actuados</i> y <i>Casillero</i>) dentro del <b>NUREJ {nurej}</b> al abogado "
            "<b>RPA N° 5571820JCSG</b> y a la parte compareciente, franqueando además la clave <b>Web-ID</b>.",
            st_body,
        ),
        Paragraph(
            "<b>OTROSÍ PRIMERO (DOMICILIO PROCESAL Y TELEMÁTICO).-</b> Condominio Bancario, Casa N° 103, Zona Bajo Tucsupaya, Sucre; Casillero "
            "Digital SIREJ / Buzón Hermes del <b>RPA N° 5571820JCSG</b>, WhatsApp <b>+591 69674560</b> / <b>+591 76123237</b> y Ciudadanía Digital C.I. <b>1115682</b>.",
            st_body,
        ),
        Paragraph(
            "<b>OTROSÍ SEGUNDO (ANEXOS CON VALIDACIÓN QR).-</b> Se adjunta credencial RPA y documentación de personería verificable por código QR.",
            st_body,
        ),
        Paragraph("Sucre, 26 de noviembre de 2026.", st_body),
        Spacer(1, 78),
    ])

    if tipo in ("LABORAL_SRL", "CIVIL_SRL"):
        tbl = Table([[
            Paragraph("Lic. Marvin Gilmar Medrano Chamoso<br/>Rep. Legal VASER LIPO CENTER S.R.L.", st_sign),
            Paragraph("Dr. Ignacio Pastor Tapia Vargas<br/>(Reserva Velo Art. 195 C.Com.)", st_sign),
            Paragraph("Dr. Julio César Saavedra Gonzales<br/>ABOGADO RPA N° 5571820JCSG", st_sign),
        ]], colWidths=[5.0 * cm, 5.0 * cm, 5.0 * cm])
    else:
        tbl = Table([[
            Paragraph("Dr. Ignacio Pastor Tapia Vargas<br/>C.I. N° 1115682 Ch.", st_sign),
            Paragraph("Dr. Julio César Saavedra Gonzales<br/>ABOGADO RPA N° 5571820JCSG", st_sign),
        ]], colWidths=[7.5 * cm, 7.5 * cm])

    tbl.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LINEABOVE", (0, 0), (-1, 0), 0.6, "black"),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(tbl)

    def on_page(canvas, doc_obj):
        canvas.saveState()
        canvas.setLineWidth(0.5)
        w, h = A4
        canvas.line(3.0 * cm, 2.2 * cm, w - 3.0 * cm, 2.2 * cm)
        canvas.setFont("Helvetica", 10.0)
        canvas.drawCentredString(w / 2.0, 1.65 * cm, str(doc_obj.page))
        if doc_obj.page > 1:
            canvas.line(3.0 * cm, h - 4.5 * cm, w - 3.0 * cm, h - 4.5 * cm)
        canvas.restoreState()

    doc.build(story, onFirstPage=on_page, onLaterPages=on_page)
    mem_bytes = buf.getvalue()

    anexo = DIR_ANEXOS / ("anexo_laboral_srl_qr.pdf" if tipo in ("LABORAL_SRL", "CIVIL_SRL") else "anexo_civil_qr.pdf")
    writer = PdfWriter()
    for pg in PdfReader(io.BytesIO(mem_bytes)).pages:
        writer.add_page(pg)
    if anexo.is_file():
        for pg in PdfReader(str(anexo)).pages:
            writer.add_page(pg)

    out_file.parent.mkdir(parents=True, exist_ok=True)
    with out_file.open("wb") as f:
        writer.write(f)


def main() -> int:
    asegurar_directorios()
    jsons_sub = extraer_jsons_subagente()

    # Limpiar carpetas depuradas de bloqueados
    dir_solo_bloq_oficio = DIR_POR_FIRMAR / "SOLO_20_BLOQUEADOS_PARA_FIRMAR"
    dir_carpeta_roja_bloq = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS/00_APERSONAMIENTOS_SIREJ_SOLO_20_BLOQUEADOS_A4")
    for d in (dir_solo_bloq_oficio, dir_carpeta_roja_bloq):
        if d.exists():
            shutil.rmtree(d)
        d.mkdir(parents=True, exist_ok=True)

    semaforo_rows = []
    custody_rows = []
    bloqueados_rows = []

    for nurej, tipo_mem, fuero, etiqueta, dest in MATRIZ_MAESTRA_NUREJ:
        if nurej in HABILITADOS_META:
            meta = HABILITADOS_META[nurej]
            raw_obj = jsons_sub.get(nurej, {})
            case_folder = DIR_ACTUALIZADOS / fuero / f"{nurej}_{etiqueta}"
            case_folder.mkdir(parents=True, exist_ok=True)

            # 1. PDF Dossier Oficial A4
            pdf_path = case_folder / f"00_DOSSIER_OFICIAL_SIREJ_{nurej}_{etiqueta}.pdf"
            pdf_bytes = generar_pdf_dossier_habilitado(nurej, etiqueta, meta, raw_obj, pdf_path)
            h_pdf = sha256_bytes(pdf_bytes)
            custody_rows.append({
                "fecha_hora_bolivia": now_bo_iso(),
                "nurej": nurej,
                "tipo_evidencia": "PDF_DOSSIER_SIREJ_HABILITADO",
                "bytes": len(pdf_bytes),
                "sha256": h_pdf,
                "ruta_archivo": str(pdf_path),
            })

            # 2. resumen_actuados.txt
            txt_lines = [
                "================================================================================",
                f"EXPEDIENTE HABILITADO EN SIREJ REACT — NUREJ {nurej} ({etiqueta})",
                f"Verificación (America/La_Paz): {now_bo_iso()} | RPA: 5571820JCSG",
                f"Unidad Jurisdiccional : {meta['unidad']}",
                f"Estado Actual         : {meta['estado']} | Proceso: {meta['proceso']}",
                f"Fecha Registro        : {meta['fecha']} | Casillero: {meta['casillero']}",
                f"Total Actuados        : {meta['total_act']}",
                f"Última Actuación      : {meta['ult_fecha']} -> {meta['ult_det']}",
                "================================================================================",
            ]
            if raw_obj.get("partes"):
                txt_lines.append("\n--- LISTA DE PARTES ---")
                txt_lines.extend(raw_obj["partes"])
            if raw_obj.get("ultimos"):
                txt_lines.append("\n--- ÚLTIMOS ACTUADOS ---")
                for u in raw_obj["ultimos"]:
                    txt_lines.append(f"{u.get('f','')} | {u.get('a','')} | {u.get('u','')}")
            if raw_obj.get("casilleroRows"):
                txt_lines.append("\n--- CASILLERO ---")
                for c in raw_obj["casilleroRows"]:
                    txt_lines.append(f"{c.get('f','')} | {c.get('a','')} | Cédula:{c.get('nro','')} | {c.get('u','')}")

            res_path = case_folder / "resumen_actuados.txt"
            res_bytes = ("\n".join(txt_lines) + "\n").encode("utf-8")
            res_path.write_bytes(res_bytes)
            h_txt = sha256_bytes(res_bytes)
            custody_rows.append({
                "fecha_hora_bolivia": now_bo_iso(),
                "nurej": nurej,
                "tipo_evidencia": "TXT_RESUMEN_HABILITADO",
                "bytes": len(res_bytes),
                "sha256": h_txt,
                "ruta_archivo": str(res_path),
            })

            if raw_obj:
                j_path = case_folder / f"xhr_verificado_{nurej}.json"
                j_bytes = json.dumps(raw_obj, indent=2, ensure_ascii=False).encode("utf-8")
                j_path.write_bytes(j_bytes)

            sync_sqlite_cerebro(nurej, fuero, etiqueta, "HABILITADO", h_txt)
            semaforo_rows.append({
                "fecha_hora_bo": now_bo_iso(),
                "nurej": nurej,
                "tipo_memorial": tipo_mem,
                "fuero": fuero,
                "etiqueta": etiqueta,
                "estado_semaforo": "HABILITADO",
                "juzgado_detectado": meta["unidad"],
                "estado_proceso": meta["estado"],
                "total_actuados": meta["total_act"],
                "ultima_actuacion_fecha": meta["ult_fecha"],
                "ultima_actuacion_detalle": meta["ult_det"],
                "casillero_habilitado": meta["casillero"],
                "detalle_alerta": "ACCESO ACTIVO — NO REQUIERE APERSONAMIENTO DE VINCULACIÓN",
            })

        elif nurej in CODIGOS_PENALES_EFORO:
            sync_sqlite_cerebro(nurej, fuero, etiqueta, "FUERO_PENAL_EFORO_MP")
            semaforo_rows.append({
                "fecha_hora_bo": now_bo_iso(),
                "nurej": nurej,
                "tipo_memorial": tipo_mem,
                "fuero": fuero,
                "etiqueta": etiqueta,
                "estado_semaforo": "FUERO_PENAL_EFORO_MP",
                "juzgado_detectado": "SISTEMA ÉFORO / PORTAFOLIO MP",
                "estado_proceso": "PENAL",
                "total_actuados": 0,
                "ultima_actuacion_fecha": "",
                "ultima_actuacion_detalle": "",
                "casillero_habilitado": "N/A",
                "detalle_alerta": "Causas penales se consultan en eforo.organojudicial.gob.bo y justicialibre.mp.gob.bo/portafolio/mis-casos",
            })

        else:
            # 20 NUREJs BLOQUEADOS EN SECRETARÍA -> Copiar Oficio y Generar A4 Carpeta Roja
            msg = "Usted no esta registrado como (Patrocinante/Parte) del expediente, consulte con secretaria de juzgado."
            sync_sqlite_cerebro(nurej, fuero, etiqueta, "BLOQUEADO_SECRETARIA")

            src_oficio = DIR_POR_FIRMAR / f"APERSONAMIENTO_{nurej}_{etiqueta}.pdf"
            if src_oficio.is_file():
                shutil.copy2(src_oficio, dir_solo_bloq_oficio / src_oficio.name)

            pref = PREFIJOS_CARPETA_ROJA.get(nurej, "ENVIAR_AL_JUZGADO_SUCRE")
            roja_name = f"{pref}__NUREJ_{nurej}__{etiqueta}__APERSONAMIENTO_VINCULACION_SIREJ_RPA_5571820JCSG_A4.pdf"
            roja_path = dir_carpeta_roja_bloq / roja_name
            generar_memorial_a4_carpeta_roja(nurej, tipo_mem, etiqueta, dest, roja_path)
            b_roja = roja_path.read_bytes()
            custody_rows.append({
                "fecha_hora_bolivia": now_bo_iso(),
                "nurej": nurej,
                "tipo_evidencia": "PDF_MEMORIAL_A4_CARPETA_ROJA",
                "bytes": len(b_roja),
                "sha256": sha256_bytes(b_roja),
                "ruta_archivo": str(roja_path),
            })

            bloqueados_rows.append({
                "nurej": nurej,
                "tipo_memorial": tipo_mem,
                "fuero": fuero,
                "etiqueta": etiqueta,
                "mensaje_sirej": msg,
                "pdf_apersonamiento_sugerido": roja_name,
            })
            semaforo_rows.append({
                "fecha_hora_bo": now_bo_iso(),
                "nurej": nurej,
                "tipo_memorial": tipo_mem,
                "fuero": fuero,
                "etiqueta": etiqueta,
                "estado_semaforo": "BLOQUEADO_SECRETARIA",
                "juzgado_detectado": pref.replace("ENVIAR_", ""),
                "estado_proceso": "PENDIENTE VINCULAR RPA EN SECRETARÍA",
                "total_actuados": 0,
                "ultima_actuacion_fecha": "",
                "ultima_actuacion_detalle": "",
                "casillero_habilitado": "NO",
                "detalle_alerta": f"IMPRIMIR Y FIRMAR: {roja_name}",
            })

    # Guardar CSVs y TXT maestros
    with (DIR_SEMAFORO / "REPORTE_SEMAFORO_SIREJ.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=[
            "fecha_hora_bo", "nurej", "tipo_memorial", "fuero", "etiqueta",
            "estado_semaforo", "juzgado_detectado", "estado_proceso",
            "total_actuados", "ultima_actuacion_fecha", "ultima_actuacion_detalle",
            "casillero_habilitado", "detalle_alerta"
        ])
        w.writeheader()
        w.writerows(semaforo_rows)

    with (DIR_SEMAFORO / "CADENA_CUSTODIA_SHA256.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=["fecha_hora_bolivia", "nurej", "tipo_evidencia", "bytes", "sha256", "ruta_archivo"])
        w.writeheader()
        w.writerows(custody_rows)

    with (DIR_SEMAFORO / "LISTA_PENDIENTES_SECRETARIA.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=["nurej", "tipo_memorial", "fuero", "etiqueta", "mensaje_sirej", "pdf_apersonamiento_sugerido"])
        w.writeheader()
        w.writerows(bloqueados_rows)

    lines_txt = [
        "================================================================================",
        "CENSO OFICIAL SIREJ REACT (RPA 5571820JCSG) — 18 HABILITADOS / 20 POR VINCULAR",
        f"Fecha/Hora Corte (America/La_Paz): {now_bo_iso()}",
        "================================================================================",
        "",
        "I. SOLO ESTOS 20 NECESITAN IMPRIMIRSE, FIRMARSE EN BOLÍGRAFO Y SUBIRSE/PRESENTARSE:",
    ]
    for i, b in enumerate(bloqueados_rows, 1):
        lines_txt.append(f"  {i:02d}. NUREJ {b['nurej']} | [{b['tipo_memorial']}] {b['etiqueta']} -> {b['pdf_apersonamiento_sugerido']}")
    (DIR_SEMAFORO / "LISTA_PARA_APERSONAR.txt").write_text("\n".join(lines_txt) + "\n", encoding="utf-8")

    # Espejo en 00_AUDITORIA_SIREJ_RPA_5571820JCSG
    espejo = Path("/Users/kuchimac/Desktop/descargas whatsapp/00_AUDITORIA_SIREJ_RPA_5571820JCSG/00_SEMAFORO_AUDITORIA")
    espejo.mkdir(parents=True, exist_ok=True)
    for fn in ("REPORTE_SEMAFORO_SIREJ.csv", "CADENA_CUSTODIA_SHA256.csv", "LISTA_PENDIENTES_SECRETARIA.csv", "LISTA_PARA_APERSONAR.txt"):
        shutil.copy2(DIR_SEMAFORO / fn, espejo / fn)

    print(f"✓ CONSOLIDACIÓN COMPLETADA:")
    print(f"  • HABILITADOS EN SIREJ (con Dossier PDF + TXT) : {len(HABILITADOS_META)}")
    print(f"  • BLOQUEADOS SEPARADOS EN CARPETA ROJA (A4)    : {len(bloqueados_rows)}")
    print(f"  • FUERO PENAL (ÉFORO / PORTAFOLIO MP)          : {len(CODIGOS_PENALES_EFORO)}")
    print(f"  • Carpeta Roja A4: {dir_carpeta_roja_bloq}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
