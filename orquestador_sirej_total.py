#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
orquestador_sirej_total.py — Arquitecto de Automatización Legal Forense en macOS M1 (SIREJ React)
Ubicación Maestra: ~/CONSORCIO_SIREJ_MASTER/orquestador_sirej_total.py

Incluye:
  • Cláusula expresa de Firma Digital Certificada ADSIB / Jacobitus Total (Art. 78 Ley N° 164, D.S. N° 1793,
    Arts. 7 y 8.II Ley N° 1080 y SCP 0114/2025-S2) + espacio limpio de ~95 pt para estampar sellos QR Jacobitus.
  • Filtro de Secreto Profesional (PALABRAS_PROPIAS) para proteger expedientes de terceros ajenos al Consorcio.
  • Sincronización exacta con la respuesta XHR real de wssirej (/expedientematricula/) evitando falsos bloqueos
    por alertas residuales en el DOM de React.
"""

import argparse
import base64
import csv
import hashlib
import io
import json
import os
import random
import sqlite3
import sys
import time
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from dotenv import load_dotenv
from pypdf import PdfReader, PdfWriter
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import HRFlowable, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

TZ_BO = ZoneInfo("America/La_Paz")
BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")

DIR_ANEXOS       = BASE_DIR / "00_ANEXOS_QR"
DIR_POR_FIRMAR   = BASE_DIR / "01_POR_FIRMAR"
DIR_FIRMADOS     = BASE_DIR / "02_FIRMADOS_LISTOS"
DIR_CARGOS       = BASE_DIR / "03_CARGOS_ENVIADOS"
DIR_ACTUALIZADOS = BASE_DIR / "04_EXPEDIENTES_ACTUALIZADOS"
DIR_CONMINAT     = BASE_DIR / "05_CONMINATORIAS_72H"
DIR_LOGS         = BASE_DIR / "logs"
DIR_SEMAFORO     = DIR_ACTUALIZADOS / "00_SEMAFORO_AUDITORIA"
DIR_BLOQUEADOS   = DIR_SEMAFORO / "BLOQUEADOS"
DB_PATH          = BASE_DIR / "cerebro_sirej.db"

# Hoja Oficio Boliviano: 612 x 936 pt (21.59 x 33.02 cm)
OFICIO_BO = (612.0, 936.0)

FORBIDDEN_TAB_IDS_READONLY = {"full-width-tab-4", "full-width-tab-5", "full-width-tab-6"}
ALLOWED_TAB_IDS_READONLY   = {"full-width-tab-0", "full-width-tab-1", "full-width-tab-2", "full-width-tab-3"}

# Filtro de Secreto Profesional (solo causas propias del titular, familia protegida y empresas del Consorcio)
PALABRAS_PROPIAS = (
    "TAPIA", "VASER", "MEDRANO", "CASA RED", "CASARED", "CENTENIAL",
    "ELEUSIS", "PANACEA", "BONGO", "BOMGO", "SALAR", "VARGAS SANDOVAL",
    "DREW", "ROSALES", "GANADERO", "GANDERO", "BISA", "PALACIOS", "LOAYZA",
    "VARGAS VARGAS", "CHAVEZ", "YUCRA", "SALAZAR", "BARRIOS", "NUNEZ", "NUÑEZ",
    "SOLIZ", "GARCIA", "ROJAS", "CONDE", "PACHECO", "HOFFMANN", "CAMACHO",
    "PANIAGUA", "GONZALES", "GONZALEZ", "SANTIESTEVEZ", "SANTIESTEBAN",
    "NICOLAS", "BOLLING", "NOGALES",
)

# Matriz Maestra Unificada de 39 NUREJs / Códigos Judiciales
MATRIZ_MAESTRA_NUREJ = [
    # ==================== 01 · CIVILES, BANCARIOS Y FAMILIA ====================
    ("10147359",   "CIVIL",     "01_CIVIL_BANCARIO", "Ganadero_J7",
     "SEÑORA JUEZA PÚBLICO CIVIL Y COMERCIAL N° 7 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10191502-2", "CIVIL_SRL", "01_CIVIL_BANCARIO", "Valentina_Gonzales_J7",
     "SEÑORA JUEZA PÚBLICO CIVIL Y COMERCIAL N° 7 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10191502",   "CIVIL_SRL", "01_CIVIL_BANCARIO", "Valentina_Gonzales_Base_J7",
     "SEÑORA JUEZA PÚBLICO CIVIL Y COMERCIAL N° 7 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10137920",   "CIVIL",     "01_CIVIL_BANCARIO", "BISA_J14",
     "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 14 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10137921",   "CIVIL",     "01_CIVIL_BANCARIO", "BISA_J11",
     "SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 11 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10172582",   "CIVIL",     "01_CIVIL_BANCARIO", "Lisandro_J14",
     "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 14 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10172582-1", "CIVIL",     "01_CIVIL_BANCARIO", "Lisandro_J14_Inc",
     "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 14 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10122780",   "CIVIL",     "01_CIVIL_BANCARIO", "Hoffmann_J14",
     "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 14 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10171640",   "CIVIL",     "01_CIVIL_BANCARIO", "Rojas_Pokonas_J8",
     "SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("1070782",    "CIVIL",     "01_CIVIL_BANCARIO", "Conde_Pokonas_J8",
     "SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10199786",   "CIVIL",     "01_CIVIL_BANCARIO", "Rojas3_Pokonas_J8",
     "SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10208118",   "CIVIL",     "01_CIVIL_BANCARIO", "Desalojo_Pokonas_Santiestevez_J11",
     "SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 11 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10171639",   "CIVIL",     "01_CIVIL_BANCARIO", "Rojas_Florida_J13",
     "SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 13 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10215380",   "CIVIL_SRL", "01_CIVIL_BANCARIO", "Cobro_Civil_Loayza_J13",
     "SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 13 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10121458",   "CIVIL",     "03_FAMILIA",        "Palacios_Fam3",
     "SEÑOR(A) JUEZ PÚBLICO DE FAMILIA N° 3 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),

    # ==================== 02 · LABORALES SRL / COACTIVOS CNS (VASER LIPO CENTER S.R.L.) ====================
    ("10110331", "LABORAL_SRL", "02_LABORAL_CNS", "Marcela_Lab4",
     "SEÑOR(A) JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 4 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10209417", "LABORAL_SRL", "02_LABORAL_CNS", "Carla_Lab3",
     "SEÑORA JUEZA DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10169733", "LABORAL_SRL", "02_LABORAL_CNS", "Sarah_Lab3",
     "SEÑORA JUEZA DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10140091", "LABORAL_SRL", "02_LABORAL_CNS", "CNS1_Lab3",
     "SEÑORA JUEZA DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10156331", "LABORAL_SRL", "02_LABORAL_CNS", "CNS2_Lab3",
     "SEÑORA JUEZA DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10170321", "LABORAL_SRL", "02_LABORAL_CNS", "Yovana_Lab3",
     "SEÑORA JUEZA DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10170325", "LABORAL_SRL", "02_LABORAL_CNS", "Blanca_Lab3",
     "SEÑORA JUEZA DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10172236", "LABORAL_SRL", "02_LABORAL_CNS", "Pedro_Lab3",
     "SEÑORA JUEZA DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10172230", "LABORAL_SRL", "02_LABORAL_CNS", "Pedro_Compulsa_SalaSoc",
     "SEÑORES VOCALES DE LA SALA SOCIAL, ADMINISTRATIVA, CONTENCIOSA Y CONTENCIOSA ADMINISTRATIVA DEL TDJ DE CHUQUISACA.-"),
    ("10172234", "LABORAL_SRL", "02_LABORAL_CNS", "Milton_Chavez_Lab4",
     "SEÑOR(A) JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 4 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10169732", "LABORAL_SRL", "02_LABORAL_CNS", "Cecilia_Garcia_Lab3",
     "SEÑORA JUEZA DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10170497", "LABORAL_SRL", "02_LABORAL_CNS", "Alejandra_Garcia_Lab1",
     "SEÑOR(A) JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 1 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10170309", "LABORAL_SRL", "02_LABORAL_CNS", "Daniela_Paniagua_Lab1",
     "SEÑOR(A) JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 1 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10170498", "LABORAL_SRL", "02_LABORAL_CNS", "Nohelia_Nunez_Lab3",
     "SEÑORA JUEZA DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10170328", "LABORAL_SRL", "02_LABORAL_CNS", "Fernanda_Salazar_Lab4",
     "SEÑOR(A) JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 4 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("10170320", "LABORAL_SRL", "02_LABORAL_CNS", "Elizabeth_Barrios_Lab4",
     "SEÑOR(A) JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 4 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),

    # ==================== 04 · DISCIPLINARIOS MAGISTRATURA ====================
    ("10214583", "DISCIPLINARIO", "04_MAGISTRATURA_DISCIPLINARIO", "SalaDisc_45",
     "SEÑOR(A) JUEZ DISCIPLINARIO N° 1 DEL DISTRITO DE CHUQUISACA / SALA DISCIPLINARIA DEL CONSEJO DE LA MAGISTRATURA.-"),
    ("10215137", "DISCIPLINARIO", "04_MAGISTRATURA_DISCIPLINARIO", "Magis_J7_TD40",
     "SEÑOR(A) JUEZ DISCIPLINARIO N° 2 DEL DISTRITO DE CHUQUISACA (CONSEJO DE LA MAGISTRATURA).-"),
    ("10215025", "DISCIPLINARIO", "04_MAGISTRATURA_DISCIPLINARIO", "Magis_J3_TD39",
     "SEÑORES MIEMBROS DEL TRIBUNAL / JUZGADO DISCIPLINARIO DEL DISTRITO DE CHUQUISACA.-"),
    ("10212822", "DISCIPLINARIO", "04_MAGISTRATURA_DISCIPLINARIO", "Magis_J3_Conexo",
     "SEÑORES MIEMBROS DEL TRIBUNAL / JUZGADO DISCIPLINARIO DEL DISTRITO DE CHUQUISACA.-"),
    ("10216301", "DISCIPLINARIO", "04_MAGISTRATURA_DISCIPLINARIO", "Magis_Nuevo_10216301",
     "SEÑOR(A) JUEZ DISCIPLINARIO DEL DISTRITO DE CHUQUISACA (CONSEJO DE LA MAGISTRATURA).-"),
    ("10216299", "DISCIPLINARIO", "04_MAGISTRATURA_DISCIPLINARIO", "Magis_Nuevo_10216299",
     "SEÑOR(A) JUEZ DISCIPLINARIO DEL DISTRITO DE CHUQUISACA (CONSEJO DE LA MAGISTRATURA).-"),

    # ==================== 05 · CONSTITUCIONAL Y PENAL CONEXO ====================
    ("102200842",      "CIVIL", "05_CONSTITUCIONAL_PENAL", "Accion_Libertad_36",
     "SEÑORES VOCALES DE LA SALA CONSTITUCIONAL / TRIBUNAL DE GARANTÍAS DE CHUQUISACA.-"),
    ("110101022600186","CIVIL", "05_CONSTITUCIONAL_PENAL", "Jaylin_Nicolas_SP2",
     "SEÑOR(A) JUEZ DE SENTENCIA PENAL, ANTICORRUPCIÓN Y VIOLENCIA N° 2 DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
    ("11010150187335", "CIVIL", "05_CONSTITUCIONAL_PENAL", "Penal_Conexo_Palacios",
     "SEÑOR(A) JUEZ DE INSTRUCCIÓN / SENTENCIA PENAL DE LA CAPITAL (SUCRE - CHUQUISACA).-"),
]


def asegurar_directorios() -> None:
    for d in (
        DIR_ANEXOS, DIR_POR_FIRMAR, DIR_FIRMADOS, DIR_CARGOS,
        DIR_ACTUALIZADOS, DIR_CONMINAT, DIR_LOGS, DIR_SEMAFORO, DIR_BLOQUEADOS,
        DIR_ACTUALIZADOS / "01_CIVIL_BANCARIO",
        DIR_ACTUALIZADOS / "02_LABORAL_CNS",
        DIR_ACTUALIZADOS / "03_FAMILIA",
        DIR_ACTUALIZADOS / "04_MAGISTRATURA_DISCIPLINARIO",
        DIR_ACTUALIZADOS / "05_CONSTITUCIONAL_PENAL",
    ):
        d.mkdir(parents=True, exist_ok=True)


def sync_sqlite_cerebro(nurej: str, fuero: str, etiqueta: str, estado: str, hash_act: str = "") -> None:
    conn = sqlite3.connect(DB_PATH)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS procesos (
            nurej TEXT PRIMARY KEY,
            fuero TEXT,
            etiqueta TEXT,
            estado TEXT DEFAULT 'PENDIENTE',
            hash_ultimo_actuado TEXT DEFAULT '',
            fecha_apersonamiento TEXT DEFAULT '',
            cargo_archivo TEXT DEFAULT '',
            ultima_revision TEXT DEFAULT ''
        )
    """)
    conn.execute(
        """INSERT INTO procesos (nurej, fuero, etiqueta, estado, hash_ultimo_actuado, ultima_revision)
           VALUES (?, ?, ?, ?, ?, ?)
           ON CONFLICT(nurej) DO UPDATE SET
               estado=excluded.estado,
               hash_ultimo_actuado=CASE WHEN excluded.hash_ultimo_actuado != '' THEN excluded.hash_ultimo_actuado ELSE procesos.hash_ultimo_actuado END,
               ultima_revision=excluded.ultima_revision""",
        (nurej, fuero, etiqueta, estado, hash_act, now_bo_iso()),
    )
    conn.commit()
    conn.close()


def now_bo_iso() -> str:
    return datetime.now(TZ_BO).strftime("%Y-%m-%d %H:%M:%S %z")


def now_bo_slug() -> str:
    return datetime.now(TZ_BO).strftime("%Y%m%d_%H%M%S")


def sha256_bytes(b: bytes) -> str:
    return hashlib.sha256(b).hexdigest()


# ==============================================================================
# MODO 1: GENERACIÓN CON ESPACIO PARA 3 FIRMAS DIGITALES ADSIB / JACOBITUS TOTAL
# ==============================================================================
def construir_pdf_memorial(nurej: str, tipo: str, etiqueta: str, destinatario: str, es_conminatoria: bool = False) -> Path:
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=OFICIO_BO,
        topMargin=5.0 * cm,
        bottomMargin=3.2 * cm,
        leftMargin=3.0 * cm,
        rightMargin=3.0 * cm,
        title=f"MEMORIAL NUREJ {nurej}",
    )

    styles = getSampleStyleSheet()
    st_nurej = ParagraphStyle("Nurej", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=14.5, leading=18, spaceAfter=6)
    st_dest  = ParagraphStyle("Dest", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=12.2, leading=15.5, spaceAfter=8)
    st_suma  = ParagraphStyle("Suma", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=11.5, leading=14.8, alignment=TA_JUSTIFY, spaceAfter=10)
    st_h2    = ParagraphStyle("H2", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=12.0, leading=15.5, spaceBefore=8, spaceAfter=5)
    st_body  = ParagraphStyle("Body", parent=styles["Normal"], fontName="Helvetica", fontSize=11.8, leading=16.0, alignment=TA_JUSTIFY, spaceAfter=7)
    st_sign  = ParagraphStyle("Sign", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=9.8, leading=12.5, alignment=TA_CENTER)

    story = []
    story.append(HRFlowable(width="100%", thickness=1.0, color="black", spaceAfter=6))
    story.append(Paragraph(f"NUREJ: {nurej}", st_nurej))
    story.append(Paragraph(destinatario, st_dest))

    if es_conminatoria:
        suma_txt = (
            "SUMA: 1. DENUNCIA OMISIÓN DE VINCULACIÓN INFORMÁTICA PESE A APERSONAMIENTO CON FIRMA DIGITAL ADSIB; "
            "2. SOLICITA CONMINATORIA EN EL DÍA A SECRETARÍA BAJO RESPONSABILIDAD DISCIPLINARIA Y PENAL (ARTS. 94, 95 Y 187 LEY N° 025; ART. 202 CP)."
        )
    elif tipo in ("LABORAL_SRL", "CIVIL_SRL"):
        suma_txt = (
            "SUMA: 1. APERSONAMIENTO EXPRESO DEL REPRESENTANTE LEGAL DE VASER LIPO CENTER S.R.L. CON RESERVA ESTRICTA DEL VELO SOCIETARIO "
            "(ART. 195 C.COM., SCP 0140/2019-S2 Y AUTO DE VISTA FIRME N° 131/2026); 2. EXIGE VINCULACIÓN INFORMÁTICA INMEDIATA EN SIREJ REACT "
            "(RPA N° 5571820JCSG) Y ENTREGA DE WEB-ID; 3. PRESENTACIÓN CON PLENA VALIDEZ PROBATORIA Y ANEXOS QR ESTATALES (ART. 78 LEY N° 164)."
        )
    else:
        suma_txt = (
            "SUMA: 1. APERSONAMIENTO EXPRESO BAJO PATROCINIO PROFESIONAL (RPA N° 5571820JCSG); "
            "2. EXIGE VINCULACIÓN INFORMÁTICA INMEDIATA EN SIREJ REACT (LISTA DE PARTES, ACTUADOS Y CASILLERO) Y ENTREGA DE WEB-ID; "
            "3. PRESENTACIÓN CON PLENA VALIDEZ PROBATORIA Y ANEXOS QR ESTATALES (ART. 78 LEY N° 164, LEY N° 1080 Y SCP 0114/2025-S2)."
        )
    story.append(Paragraph(suma_txt, st_suma))
    story.append(HRFlowable(width="100%", thickness=0.6, color="black", spaceAfter=10))

    if tipo in ("LABORAL_SRL", "CIVIL_SRL"):
        exordio = (
            "<b>MARVIN GILMAR MEDRANO CHAMOSO</b>, mayor de edad, hábil por derecho, en mi condición acreditada de único "
            "<b>Representante Legal vigente de la sociedad comercial «VASER LIPO CENTER S.R.L.»</b> (Matrícula de Comercio SEPREC y "
            "NIT N° 183728027, conforme Certificado SEPREC N° 1176350/2026 con código QR estatal <b>GX5X12Y891</b> y Testimonio de Poder "
            "Notarial N° 224/2026 con código SINPLU <b>F37moRvsfJC2</b>); e <b>IGNACIO PASTOR TAPIA VARGAS</b>, con C.I. N° 1115682 Ch., "
            "compareciendo este último <b>ÚNICA Y EXCLUSIVAMENTE BAJO RESERVA EXPRESA DEL VELO SOCIETARIO Y SEPARACIÓN PATRIMONIAL</b> "
            "consagrada en el <b>Artículo 195 del Código de Comercio</b>, la <b>Sentencia Constitucional Plurinacional 0140/2019-S2</b> y la "
            "Cosa Juzgada del <b>Auto de Vista Firme N° 131/2026 de 02 de septiembre de 2026</b>, sin asumir legitimación pasiva personal "
            "ni convalidar nulidad procesal alguna; ambos bajo el patrocinio profesional del abogado <b>Dr. Julio César Saavedra Gonzales "
            "(Matrícula RPA N° 5571820JCSG)</b>, ante Su Autoridad con todo respeto exponemos y pedimos:"
        )
    elif tipo == "DISCIPLINARIO":
        exordio = (
            "<b>IGNACIO PASTOR TAPIA VARGAS</b>, mayor de edad, hábil por derecho, con C.I. N° 1115682 Ch., dentro del proceso disciplinario "
            f"signado con el <b>NUREJ {nurej}</b>, habilitando expresamente el patrocinio profesional y casillero electrónico del abogado "
            "<b>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG)</b>, ante Su Autoridad con respeto expongo y pido:"
        )
    else:
        exordio = (
            "<b>IGNACIO PASTOR TAPIA VARGAS</b>, mayor de edad, hábil por derecho, con C.I. N° 1115682 Ch., compareciendo por derecho propio "
            f"dentro de la causa signada con el <b>NUREJ {nurej}</b>, bajo el patrocinio profesional del abogado "
            "<b>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG)</b>, ante Su Autoridad con respeto expongo y pido:"
        )
    story.append(Paragraph(exordio, st_body))

    story.append(Paragraph("I. APERSONAMIENTO Y HABILITACIÓN INFORMÁTICA OBLIGATORIA EN SIREJ REACT.-", st_h2))
    story.append(Paragraph(
        "Al amparo de los Artículos 14.II, 24, 115.I–II, 119.II y 180.I de la Constitución Política del Estado; Artículos 29, 69, 72.IV, "
        "82, 83, 100 y 148.III de la Ley N° 439; Artículos 8 y 9 de la Ley N° 387; <b>Artículo 78 de la Ley N° 164</b>, <b>Decreto Supremo N° 1793</b>, "
        "<b>Decreto Supremo N° 3525</b>, <b>Artículos 4, 7 y 8 Parágrafo II de la Ley N° 1080 de Ciudadanía Digital</b> y la doctrina vinculante de la "
        "<b>Sentencia Constitucional Plurinacional 0114/2025-S2</b>, formalizamos apersonamiento expreso bajo el patrocinio del "
        "<b>Dr. Julio César Saavedra Gonzales (RPA N° 5571820JCSG)</b>, con plena eficacia tanto en presentación telemática por Plataforma SIREJ "
        "(con Firma Digital certificada ADSIB o ratificación documental) como en barandilla.",
        st_body,
    ))
    story.append(Paragraph(
        f"Habiéndose constatado en el portal oficial del Sistema Integrado de Registro Judicial (<b>SIREJ React</b>) que respecto al expediente "
        f"<b>NUREJ {nurej}</b> Secretaría aún no vinculó informáticamente en <i>Lista de Partes</i> y <i>Casillero</i> al abogado patrocinante "
        "<b>RPA N° 5571820JCSG</b> ni a la parte compareciente, corresponde que Su Autoridad ordene a Secretaría cumplir en el día con su deber "
        "legal previsto en los <b>Artículos 94 Parágrafo I y 95 de la Ley N° 025</b>, habilitando el acceso íntegro digital y franqueando la clave <b>Web-ID</b>.",
        st_body,
    ))

    story.append(Paragraph("II. POR TANTO (PETITORIO CONCRETO).-", st_h2))
    story.append(Paragraph(
        "<b>PRIMERO.-</b> Tener por legalmente apersonada a la parte compareciente bajo el patrocinio del <b>Dr. Julio César Saavedra Gonzales "
        "(RPA N° 5571820JCSG)</b>, reconociendo plena validez probatoria a la suscripción del presente escrito (Art. 69 CPC; Art. 78 Ley N° 164; "
        "Ley N° 1080 y SCP 0114/2025-S2) y a los códigos QR estatales adjuntos verificables en línea en tres segundos (D.S. N° 3525 y Art. 148.III CPC).",
        st_body,
    ))
    story.append(Paragraph(
        "<b>SEGUNDO.-</b> Conminar a Secretaría del despacho a que <b>en el día</b> y bajo responsabilidad disciplinaria (Arts. 94, 95, 128 y 187 "
        "Ley N° 025) registre y vincule informáticamente en <b>SIREJ React</b> (módulos <i>Lista de Partes</i>, <i>Actuados</i> y <i>Casillero</i>) "
        "a la parte compareciente y al abogado patrocinante <b>RPA N° 5571820JCSG</b>, otorgando además la clave <b>Web-ID</b>.",
        st_body,
    ))
    story.append(Paragraph(
        "<b>OTROSÍ PRIMERO (DOMICILIO PROCESAL FÍSICO Y TELEMÁTICO OBLIGATORIO).-</b> Domicilio físico en Condominio Bancario, Casa N° 103, Zona "
        "Bajo Tucsupaya, Sucre; y <b>DOMICILIO TELEMÁTICO OBLIGATORIO</b> en el Casillero Digital SIREJ / Buzón Hermes del <b>RPA N° 5571820JCSG</b>, "
        "WhatsApp <b>+591 69674560</b> / <b>+591 76123237</b> y Ciudadanía Digital C.I. <b>1115682</b> (Arts. 72.IV, 82, 83 y 105.II CPC).",
        st_body,
    ))
    story.append(Paragraph(
        "<b>OTROSÍ SEGUNDO (ACOMPAÑA DOCUMENTACIÓN CON VALIDACIÓN QR).-</b> Adjuntamos anexo unificado con credencial RPA y certificados/testimonios "
        "verificables en línea mediante lectura óptica QR en tres segundos.",
        st_body,
    ))
    story.append(Paragraph("Sucre, 26 de noviembre de 2026.", st_body))

    # Espacio limpio de 95 pt (~3.35 cm) apto tanto para firma/sello en bolígrafo como para sello QR de Jacobitus Total (ADSIB)
    story.append(Spacer(1, 95))
    if tipo in ("LABORAL_SRL", "CIVIL_SRL"):
        row_labels = [[
            Paragraph("Lic. Marvin Gilmar Medrano Chamoso<br/>Rep. Legal VASER LIPO CENTER S.R.L.", st_sign),
            Paragraph("Dr. Ignacio Pastor Tapia Vargas<br/>(Reserva Velo Art. 195 C.Com.)", st_sign),
            Paragraph("Dr. Julio César Saavedra Gonzales<br/>ABOGADO RPA N° 5571820JCSG", st_sign),
        ]]
        tbl = Table(row_labels, colWidths=[5.1 * cm, 5.1 * cm, 5.1 * cm])
    else:
        row_labels = [[
            Paragraph("Dr. Ignacio Pastor Tapia Vargas<br/>C.I. N° 1115682 Ch.", st_sign),
            Paragraph("Dr. Julio César Saavedra Gonzales<br/>ABOGADO RPA N° 5571820JCSG", st_sign),
        ]]
        tbl = Table(row_labels, colWidths=[7.6 * cm, 7.6 * cm])

    tbl.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LINEABOVE", (0, 0), (-1, 0), 0.6, "black"),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(tbl)

    def on_page(canvas, doc_obj):
        canvas.saveState()
        canvas.setLineWidth(0.5)
        canvas.line(3.0 * cm, 2.2 * cm, OFICIO_BO[0] - 3.0 * cm, 2.2 * cm)
        canvas.setFont("Helvetica", 9.5)
        canvas.drawCentredString(OFICIO_BO[0] / 2.0, 1.7 * cm, str(doc_obj.page))
        if doc_obj.page > 1:
            canvas.line(3.0 * cm, OFICIO_BO[1] - 4.4 * cm, OFICIO_BO[0] - 3.0 * cm, OFICIO_BO[1] - 4.4 * cm)
        canvas.restoreState()

    doc.build(story, onFirstPage=on_page, onLaterPages=on_page)
    memorial_bytes = buf.getvalue()

    anexo_path = DIR_ANEXOS / ("anexo_laboral_srl_qr.pdf" if tipo in ("LABORAL_SRL", "CIVIL_SRL") else "anexo_civil_qr.pdf")
    writer = PdfWriter()
    for pg in PdfReader(io.BytesIO(memorial_bytes)).pages:
        writer.add_page(pg)
    if anexo_path.is_file():
        for pg in PdfReader(str(anexo_path)).pages:
            writer.add_page(pg)

    prefix = "CONMINATORIA_72H" if es_conminatoria else "APERSONAMIENTO"
    out_dir = DIR_CONMINAT if es_conminatoria else DIR_POR_FIRMAR
    out_file = out_dir / f"{prefix}_{nurej}_{etiqueta}.pdf"
    with out_file.open("wb") as f:
        writer.write(f)

    size_mb = out_file.stat().st_size / (1024.0 * 1024.0)
    if size_mb > 4.8:
        raise ValueError(f"ALERTA: {out_file.name} pesa {size_mb:.2f} MB (> 4.8 MB).")
    return out_file


def ejecutar_modo_generar(solo_bloqueados: bool = False) -> int:
    asegurar_directorios()
    filtro_set = None
    pend_csv = DIR_SEMAFORO / "LISTA_PENDIENTES_SECRETARIA.csv"
    if solo_bloqueados and pend_csv.is_file():
        with pend_csv.open("r", encoding="utf-8") as f:
            filtro_set = {row["nurej"] for row in csv.DictReader(f)}

    generados = []
    for nurej, tipo, _fuero, etiqueta, dest in MATRIZ_MAESTRA_NUREJ:
        if filtro_set is not None and nurej not in filtro_set:
            continue
        out_pdf = construir_pdf_memorial(nurej, tipo, etiqueta, dest, es_conminatoria=False)
        mb = out_pdf.stat().st_size / (1024 * 1024)
        generados.append((nurej, tipo, out_pdf.name, mb))
        print(f"  [GENERADO ADSIB/JACOBITUS] {out_pdf.name} ({mb:.2f} MB < 4.8 MB) [{tipo}]", flush=True)

    print(f"\n✓ MODO GENERAR COMPLETADO: {len(generados)} memoriales listos para Jacobitus Total en {DIR_POR_FIRMAR}")
    return 0


# ==============================================================================
# CONEXIÓN CDP Y MODO 2 (--modo actualizar CON ESPERA XHR EXACTA)
# ==============================================================================
def conectar_chrome_cdp(playwright):
    from guardia_acceso_sirej import exigir_acceso_sirej
    exigir_acceso_sirej("orquestador_sirej_total")
    try:
        return playwright.chromium.connect_over_cdp("http://localhost:9222", timeout=4500)
    except Exception:
        pass
    port_file = Path.home() / "Library/Application Support/Google/Chrome/DevToolsActivePort"
    if not port_file.is_file():
        raise RuntimeError("No se encontró Chrome con depuración activa.")
    lines = port_file.read_text(encoding="utf-8").strip().splitlines()
    ws_url = f"ws://127.0.0.1:{lines[0].strip()}{lines[1].strip()}"
    print(f"[CDP] Conectado vía DevToolsActivePort: {ws_url}", flush=True)
    return playwright.chromium.connect_over_cdp(ws_url, timeout=20000)


def click_tab_solo_lectura(page, tab_id: str) -> bool:
    if tab_id in FORBIDDEN_TAB_IDS_READONLY or tab_id not in ALLOWED_TAB_IDS_READONLY:
        raise PermissionError(f"BLOQUEO FORENSE: Prohibido tocar {tab_id} en modo actualizar.")
    return bool(page.evaluate(
        """(tid) => {
            const el = document.getElementById(tid);
            if (!el || el.disabled || el.getAttribute('aria-disabled') === 'true') return false;
            const txt = (el.textContent || '').toLowerCase();
            if (txt.includes('plataforma') || txt.includes('contrase')) return false;
            el.click();
            return true;
        }""",
        tab_id,
    ))


def cdp_pdf_oficio(cdp) -> bytes:
    res = cdp.send("Page.printToPDF", {
        "printBackground": True,
        "paperWidth": 8.5,
        "paperHeight": 13.0,
        "marginTop": 0.4,
        "marginBottom": 0.4,
        "marginLeft": 0.4,
        "marginRight": 0.4,
        "preferCSSPageSize": False,
    })
    return base64.b64decode(res["data"])


def guardar_reportes_semaforo(semaforo_rows: list, custody_rows: list, bloqueados_rows: list) -> None:
    DIR_SEMAFORO.mkdir(parents=True, exist_ok=True)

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
        w = csv.DictWriter(f, fieldnames=[
            "fecha_hora_bolivia", "nurej", "tipo_evidencia", "bytes", "sha256", "ruta_archivo"
        ])
        w.writeheader()
        w.writerows(custody_rows)

    with (DIR_SEMAFORO / "LISTA_PENDIENTES_SECRETARIA.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=["nurej", "tipo_memorial", "fuero", "etiqueta", "mensaje_sirej", "pdf_apersonamiento_sugerido"])
        w.writeheader()
        w.writerows(bloqueados_rows)

    lines_txt = [
        "================================================================================",
        "LISTA PARA APERSONAR Y VINCULAR RPA 5571820JCSG EN SIREJ REACT (FIRMA ADSIB)",
        f"Corte (Zona America/La_Paz): {now_bo_iso()}",
        f"Total NUREJs con restricción de Secretaría: {len(bloqueados_rows)}",
        "================================================================================",
        "",
    ]
    for idx, b in enumerate(bloqueados_rows, start=1):
        lines_txt.append(
            f"{idx:02d}. NUREJ {b['nurej']} | [{b['tipo_memorial']}] {b['etiqueta']} | PDF listo para Jacobitus: 01_POR_FIRMAR/{b['pdf_apersonamiento_sugerido']}"
        )
    (DIR_SEMAFORO / "LISTA_PARA_APERSONAR.txt").write_text("\n".join(lines_txt) + "\n", encoding="utf-8")


def registrar_evidencia(custody_rows: list, ruta: Path, contenido: bytes, nurej: str, tipo_ev: str) -> str:
    ruta.parent.mkdir(parents=True, exist_ok=True)
    ruta.write_bytes(contenido)
    h = sha256_bytes(contenido)
    custody_rows.append({
        "fecha_hora_bolivia": now_bo_iso(),
        "nurej": nurej,
        "tipo_evidencia": tipo_ev,
        "bytes": len(contenido),
        "sha256": h,
        "ruta_archivo": str(ruta),
    })
    return h


def ejecutar_modo_actualizar() -> int:
    from playwright.sync_api import sync_playwright

    asegurar_directorios()
    semaforo_rows = []
    custody_rows = []
    bloqueados_rows = []

    with sync_playwright() as pw:
        browser = conectar_chrome_cdp(pw)
        # Preferir la pestaña limpia /admin? o cualquiera en sirej.organojudicial.gob.bo/admin
        sirej_tabs = [
            pg for ctx in browser.contexts for pg in ctx.pages
            if "sirej.organojudicial.gob.bo/admin" in pg.url
        ]
        if not sirej_tabs:
            print("ERROR: No hay ninguna pestaña autenticada abierta en https://sirej.organojudicial.gob.bo/admin", file=sys.stderr)
            return 2

        page = sirej_tabs[-1]  # Pestaña limpia verificada en el piloto
        print(f"[SIREJ] Operando en modo SOLO LECTURA sobre pestaña activa: {page.url}", flush=True)
        cdp = page.context.new_cdp_session(page)
        cdp.send("Page.enable")

        xhr_cache = {}

        def on_resp(resp):
            u = resp.url
            if "wsSirejWebNacional/webresources/distrito/" in u and resp.request.method == "POST":
                try:
                    k = u.rstrip("/").split("/")[-1]
                    xhr_cache[k] = resp.json()
                except Exception:
                    xhr_cache[k] = {"_raw_text": resp.text()}

        page.on("response", on_resp)
        total = len(MATRIZ_MAESTRA_NUREJ)

        for idx, (nurej, tipo_mem, fuero, etiqueta, _dest) in enumerate(MATRIZ_MAESTRA_NUREJ, start=1):
            print(f"\n[{idx:02d}/{total}] Consultando NUREJ {nurej} ({etiqueta})...", flush=True)
            xhr_cache.clear()

            click_tab_solo_lectura(page, "full-width-tab-0")
            time.sleep(0.25)

            # Cerrar o limpiar cualquier alerta residual de la consulta previa
            page.evaluate("""() => {
                const closeBtn = document.querySelector("button[aria-label='close'], .MuiAlert-action button");
                if (closeBtn) closeBtn.click();
            }""")
            time.sleep(0.2)

            # Limpiar #tfnurej y escribir respetando el _valueTracker interno de React 16+
            campo = page.locator("#tfnurej")
            campo.click()
            page.keyboard.press("Meta+A")
            page.keyboard.press("Backspace")
            time.sleep(0.15)
            campo.type(nurej, delay=115)
            page.evaluate("""(v) => {
                const el = document.getElementById('tfnurej');
                if (el) {
                    const last = el.value;
                    el.value = v;
                    const tr = el._valueTracker;
                    if (tr) tr.setValue(last === v ? '' : last);
                    el.dispatchEvent(new Event('input', { bubbles: true }));
                    el.dispatchEvent(new Event('change', { bubbles: true }));
                }
            }""", nurej)
            time.sleep(0.25)

            # Disparar búsqueda haciendo clic exacto en el botón "EXPEDIENTE" (no en la pestaña) y esperar XHR real
            mat_json = None
            try:
                with page.expect_response(
                    lambda r: "expedientematricula" in r.url and r.request.method == "POST",
                    timeout=14000,
                ) as resp_info:
                    page.evaluate("""() => {
                        const btn = Array.from(document.querySelectorAll('button[type="button"]'))
                            .find(b => !b.id && b.getAttribute('role') !== 'tab' && b.textContent.trim().toLowerCase() === 'expediente');
                        if (btn) btn.click();
                    }""")
                resp_obj = resp_info.value
                try:
                    mat_json = resp_obj.json()
                except Exception:
                    mat_json = None
            except Exception as exc:
                print(f"   [Aviso XHR] Timeout esperando expedientematricula: {exc}", flush=True)

            # Dar tiempo a que encadenen expedientehilo + partes y React actualice el DOM
            t_wait = time.time()
            while (time.time() - t_wait) < 5.0:
                if "partes" in xhr_cache:
                    break
                time.sleep(0.35)
            time.sleep(0.8)

            dom_state = page.evaluate("""() => {
                const al = document.querySelector('.MuiAlert-message');
                const alertMsg = al ? al.textContent.trim() : '';
                const p0 = document.getElementById('full-width-tabpanel-0');
                const rows = p0 ? Array.from(p0.querySelectorAll('table tr')).map(r =>
                    Array.from(r.querySelectorAll('th,td')).map(c => c.textContent.trim())
                ) : [];
                let loadedExp = '', unidad = '', fecha = '', estado = '', proceso = '';
                for (const r of rows) {
                    if (r.length >= 2) {
                        const k = r[0].toLowerCase();
                        if (k === 'expediente') loadedExp = r[1];
                        else if (k === 'unidad') unidad = r[1];
                        else if (k === 'fecha') fecha = r[1];
                        else if (k === 'estado') estado = r[1];
                        else if (k === 'proceso') proceso = r[1];
                    }
                }
                return { alertMsg, loadedExp, unidad, fecha, estado, proceso, rows, fullText: p0 ? p0.innerText : '' };
            }""")

            # Determinación exacta: en SIREJ React expedientematricula devuelve {"id": <int>, "tokenx": "...", "nurej": "..."} con id > 0 cuando está HABILITADO (y -999 o vacío cuando está bloqueado)
            is_enabled = False
            if isinstance(mat_json, dict) and isinstance(mat_json.get("id"), int) and mat_json.get("id") > 0:
                is_enabled = True
            elif isinstance(mat_json, dict) and mat_json.get("idexpediente"):
                is_enabled = True
            elif "partes" in xhr_cache and isinstance(xhr_cache.get("partes"), list) and len(xhr_cache.get("partes")) > 0:
                is_enabled = True
            elif dom_state["loadedExp"] and (nurej.split("-")[0] in dom_state["loadedExp"]) and not dom_state["alertMsg"]:
                is_enabled = True

            ts_now = now_bo_slug()

            if not is_enabled:
                msg = dom_state["alertMsg"] or "Usted no esta registrado como (Patrocinante/Parte) del expediente o código sin registro."
                sem = "BLOQUEADO_SECRETARIA" if ("registrado" in msg.lower() or "secretaria" in msg.lower()) else "NO_ENCONTRADO_O_RESTRINGIDO"
                print(f"   -> [{sem}] {msg}", flush=True)

                png = page.screenshot(full_page=True, type="png")
                png_file = DIR_BLOQUEADOS / f"NUREJ_{nurej}_{etiqueta}_{sem}_{ts_now}.png"
                registrar_evidencia(custody_rows, png_file, png, nurej, f"PNG_{sem}")
                sync_sqlite_cerebro(nurej, fuero, etiqueta, sem)

                bloqueados_rows.append({
                    "nurej": nurej,
                    "tipo_memorial": tipo_mem,
                    "fuero": fuero,
                    "etiqueta": etiqueta,
                    "mensaje_sirej": msg,
                    "pdf_apersonamiento_sugerido": f"APERSONAMIENTO_{nurej}_{etiqueta}.pdf",
                })

                semaforo_rows.append({
                    "fecha_hora_bo": now_bo_iso(),
                    "nurej": nurej,
                    "tipo_memorial": tipo_mem,
                    "fuero": fuero,
                    "etiqueta": etiqueta,
                    "estado_semaforo": sem,
                    "juzgado_detectado": "",
                    "estado_proceso": "",
                    "total_actuados": 0,
                    "ultima_actuacion_fecha": "",
                    "ultima_actuacion_detalle": "",
                    "casillero_habilitado": "NO",
                    "detalle_alerta": msg,
                })
            else:
                # Filtro de Secreto Profesional sobre Lista Partes
                upper_panel = (dom_state.get("fullText") or "").upper() + " " + json.dumps(xhr_cache.get("partes", ""), ensure_ascii=False).upper()
                if not any(p in upper_panel for p in PALABRAS_PROPIAS):
                    print(f"   -> [SECRETO_PROFESIONAL_OMITIDO] El NUREJ {nurej} no contiene partes del Consorcio; no se descarga.", flush=True)
                    continue

                case_folder = DIR_ACTUALIZADOS / fuero / f"{nurej}_{etiqueta}"
                case_folder.mkdir(parents=True, exist_ok=True)
                print(f"   -> [HABILITADO] {dom_state['unidad']} | Estado: {dom_state['estado']}", flush=True)

                txt_lines = [
                    "================================================================================",
                    f"EXPEDIENTE ACTUALIZADO SIREJ REACT — NUREJ {nurej} ({etiqueta})",
                    f"Extracción (America/La_Paz): {now_bo_iso()}",
                    f"Unidad Detectada: {dom_state['unidad']}",
                    f"Estado Proceso  : {dom_state['estado']} | Tipo: {dom_state['proceso']} | Fecha Origen: {dom_state['fecha']}",
                    "================================================================================",
                    "",
                    "--- [1] DATOS EXPEDIENTE Y LISTA DE PARTES ---",
                ]
                for r in dom_state.get("rows", []):
                    txt_lines.append(" | ".join(r))

                registrar_evidencia(custody_rows, case_folder / f"01_{nurej}_EXPEDIENTE_PARTES.pdf", cdp_pdf_oficio(cdp), nurej, "PDF_EXPEDIENTE")

                # 2. Visor CARATULA
                btn_car = page.locator("button[type='button']:not([role='tab'])").filter(has_text="Caratula")
                if btn_car.count() > 0:
                    btn_car.first.click()
                    time.sleep(1.3)
                    registrar_evidencia(custody_rows, case_folder / f"02_{nurej}_CARATULA.pdf", cdp_pdf_oficio(cdp), nurej, "PDF_CARATULA")

                # 3. Pestaña ACTUADOS (#full-width-tab-1)
                ult_fecha, ult_det, tot_act = "", "", 0
                if click_tab_solo_lectura(page, "full-width-tab-1"):
                    tw = time.time()
                    while "seguimiento" not in xhr_cache and (time.time() - tw) < 6.5:
                        time.sleep(0.35)
                    time.sleep(0.9)
                    registrar_evidencia(custody_rows, case_folder / f"03_{nurej}_ACTUADOS.pdf", cdp_pdf_oficio(cdp), nurej, "PDF_ACTUADOS")
                    seg = xhr_cache.get("seguimiento")
                    txt_lines.extend(["", "--- [2] HISTORIAL COMPLETO DE ACTUADOS ---"])
                    if isinstance(seg, list) and seg:
                        tot_act = len(seg)
                        for it in seg:
                            txt_lines.append(f"{it.get('fecha','')} | {it.get('actuado','')} | {it.get('unidad','')} | Usr:{it.get('codigousuario','')}")
                        last = seg[-1]
                        ult_fecha = str(last.get("fecha", ""))
                        ult_det = f"{last.get('actuado', '')} ({last.get('unidad', '')})"

                # 4. Pestaña DOCUMENTOS EXTERNOS (#full-width-tab-2) — SOLO LECTURA
                if click_tab_solo_lectura(page, "full-width-tab-2"):
                    tw = time.time()
                    while "actuadosexternos" not in xhr_cache and (time.time() - tw) < 5.5:
                        time.sleep(0.35)
                    time.sleep(0.8)
                    registrar_evidencia(custody_rows, case_folder / f"04_{nurej}_DOCUMENTOS_EXTERNOS.pdf", cdp_pdf_oficio(cdp), nurej, "PDF_DOCS_EXTERNOS")
                    ext = xhr_cache.get("actuadosexternos")
                    txt_lines.extend(["", "--- [3] DOCUMENTOS EXTERNOS ---"])
                    if isinstance(ext, list) and ext:
                        for it in ext:
                            txt_lines.append(json.dumps(it, ensure_ascii=False))

                # 5. Pestaña CASILLERO (#full-width-tab-3) si no está disabled
                cas_hab = "NO"
                tab_cas = page.locator("#full-width-tab-3")
                if tab_cas.count() > 0 and not tab_cas.is_disabled():
                    if click_tab_solo_lectura(page, "full-width-tab-3"):
                        cas_hab = "SI"
                        tw = time.time()
                        while "seguimientonotificacion" not in xhr_cache and (time.time() - tw) < 5.5:
                            time.sleep(0.35)
                        time.sleep(0.8)
                        registrar_evidencia(custody_rows, case_folder / f"05_{nurej}_CASILLERO.pdf", cdp_pdf_oficio(cdp), nurej, "PDF_CASILLERO")
                        notifs = xhr_cache.get("seguimientonotificacion")
                        txt_lines.extend(["", "--- [4] CASILLERO DE NOTIFICACIONES ---"])
                        if isinstance(notifs, list) and notifs:
                            for it in notifs:
                                txt_lines.append(f"{it.get('fecha','')} | Notif:{it.get('nronotificacion','')} | {it.get('actuado','')} | {it.get('unidad','')}")

                res_bytes = ("\n".join(txt_lines) + "\n").encode("utf-8")
                h_res = registrar_evidencia(custody_rows, case_folder / "resumen_actuados.txt", res_bytes, nurej, "TXT_RESUMEN")
                registrar_evidencia(custody_rows, case_folder / f"xhr_completo_{nurej}.json", json.dumps(xhr_cache, indent=2, ensure_ascii=False).encode("utf-8"), nurej, "JSON_XHR")
                sync_sqlite_cerebro(nurej, fuero, etiqueta, "HABILITADO", h_res)

                semaforo_rows.append({
                    "fecha_hora_bo": now_bo_iso(),
                    "nurej": nurej,
                    "tipo_memorial": tipo_mem,
                    "fuero": fuero,
                    "etiqueta": etiqueta,
                    "estado_semaforo": "HABILITADO",
                    "juzgado_detectado": dom_state.get("unidad", ""),
                    "estado_proceso": dom_state.get("estado", ""),
                    "total_actuados": tot_act,
                    "ultima_actuacion_fecha": ult_fecha,
                    "ultima_actuacion_detalle": ult_det,
                    "casillero_habilitado": cas_hab,
                    "detalle_alerta": "Actualización completa con PDFs y SHA-256",
                })

            guardar_reportes_semaforo(semaforo_rows, custody_rows, bloqueados_rows)
            click_tab_solo_lectura(page, "full-width-tab-0")

            if idx < total:
                pausa = random.uniform(7.5, 11.5)
                print(f"   [Pausa humana anti-bloqueo: {pausa:.2f} s]...", flush=True)
                time.sleep(pausa)

        espejo = Path("/Users/kuchimac/Desktop/descargas whatsapp/00_AUDITORIA_SIREJ_RPA_5571820JCSG/00_SEMAFORO_AUDITORIA")
        espejo.mkdir(parents=True, exist_ok=True)
        for fn in ("REPORTE_SEMAFORO_SIREJ.csv", "CADENA_CUSTODIA_SHA256.csv", "LISTA_PENDIENTES_SECRETARIA.csv", "LISTA_PARA_APERSONAR.txt"):
            src_f = DIR_SEMAFORO / fn
            if src_f.is_file():
                (espejo / fn).write_bytes(src_f.read_bytes())

        print("\n================================================================================")
        print(f"✓ AUDITORÍA SIREJ FINALIZADA: {len(semaforo_rows)} NUREJs procesados.")
        print(f"  • HABILITADOS : {sum(1 for x in semaforo_rows if x['estado_semaforo'] == 'HABILITADO')}")
        print(f"  • BLOQUEADOS  : {len(bloqueados_rows)}")
        print(f"  • Evidencias SHA-256 registradas: {len(custody_rows)}")
        print("================================================================================", flush=True)
    return 0


def seleccionar_mui_option(page, combo_selector: str, data_value: str) -> bool:
    """Abre un Material-UI Select (role='button') y selecciona el <li data-value='...'> real."""
    combo = page.locator(combo_selector)
    if combo.count() == 0:
        return False
    combo.first.dispatch_event("mousedown")
    time.sleep(0.45)
    opt = page.locator(f"ul[role='listbox'] li[data-value='{data_value}']")
    if opt.count() == 0:
        combo.first.click()
        time.sleep(0.45)
    if opt.count() > 0:
        opt.first.click()
        time.sleep(0.55)
        return True
    return False


def ejecutar_modo_apersonar() -> int:
    from playwright.sync_api import sync_playwright

    asegurar_directorios()
    firmados = sorted(DIR_FIRMADOS.glob("APERSONAMIENTO_*.pdf"))
    if not firmados:
        print(f"No hay PDFs firmados en {DIR_FIRMADOS}. Coloque primero los ejemplares firmados en 02_FIRMADOS_LISTOS/.")
        return 0

    sirej_email = os.getenv("SIREJ_EMAIL", "drtvceo@gmail.com").strip() or "drtvceo@gmail.com"
    plataforma_id = os.getenv("SIREJ_PLATAFORMA_ID", "18020001").strip() or "18020001"  # 18020001 = PLATAFORMA - SUCRE
    modo_autonomo = os.getenv("MODO_ENVIO_AUTONOMO", "false").strip().lower() == "true"

    conn = sqlite3.connect(DB_PATH)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS envios_unicos (
            nurej TEXT PRIMARY KEY,
            pdf_enviado TEXT,
            sha256_pdf TEXT,
            fecha_envio TEXT,
            cargo_pdf TEXT,
            sha256_cargo TEXT
        )
    """)
    ya_enviados = {r[0] for r in conn.execute("SELECT nurej FROM envios_unicos").fetchall()}
    conn.close()

    with sync_playwright() as pw:
        browser = conectar_chrome_cdp(pw)
        sirej_tabs = [pg for ctx in browser.contexts for pg in ctx.pages if "sirej.organojudicial.gob.bo/admin" in pg.url]
        if not sirej_tabs:
            raise SystemExit("Abra https://sirej.organojudicial.gob.bo/admin con sesión iniciada en Chrome.")
        page = sirej_tabs[-1]
        cdp = page.context.new_cdp_session(page)
        bitacora = DIR_CARGOS / "bitacora_envios.csv"

        for idx, pdf_file in enumerate(firmados, start=1):
            partes = pdf_file.stem.split("_")
            nurej = partes[1] if len(partes) > 1 else ""
            if nurej in ya_enviados:
                print(f"  [ANTI-DUPLICADO] NUREJ {nurej} ya figura enviado en envios_unicos (ESPERANDO_SECRETARIA). Se omite.")
                continue

            size_mb = pdf_file.stat().st_size / (1024 * 1024)
            if size_mb > 9.8:
                print(f"  [ALERTA] {pdf_file.name} pesa {size_mb:.2f} MB (> 10 MB límite SIREJ). Se omite.")
                continue

            page.bring_to_front()
            page.locator("#full-width-tab-5").click()
            time.sleep(1.2)

            # Paso 0: Distrito Chuquisaca (ojsirejch.oj.gob.bo)
            seleccionar_mui_option(page, "#comboDistrito", "ojsirejch.oj.gob.bo")
            time.sleep(1.3)
            # Paso 1: PLATAFORMA - SUCRE (18020001) o GESTORA (18373001)
            seleccionar_mui_option(page, "#combotd", plataforma_id)
            time.sleep(0.5)
            # Paso 2: Email (#email)
            email_inp = page.locator("#email")
            if email_inp.count() > 0:
                email_inp.first.fill(sirej_email)
            # Paso 3: Archivo PDF (#filechooser)
            fc = page.locator("#filechooser")
            if fc.count() > 0:
                fc.first.set_input_files(str(pdf_file))
            time.sleep(0.8)

            print("\n================================================================================")
            print(f"[{idx}/{len(firmados)}] FORMULARIO REAL DE PLATAFORMA CARGADO")
            print(f"  • NUREJ      : {nurej}")
            print(f"  • Destino    : Chuquisaca -> Código Plataforma {plataforma_id} ({sirej_email})")
            print(f"  • Archivo    : {pdf_file.name} ({size_mb:.2f} MB)")

            if modo_autonomo:
                btn_enviar = page.locator("#bt1")
                if btn_enviar.count() > 0 and not btn_enviar.first.is_disabled():
                    btn_enviar.first.click()
                    time.sleep(3.5)
                    btn_ref = page.locator("#bt2")
                    if btn_ref.count() > 0:
                        btn_ref.first.click()
                        time.sleep(1.8)
                else:
                    print("  [AVISO] #bt1 permanece deshabilitado; revise los campos en pantalla.")
                    continue
            else:
                resp = input(">>> Verifique en Chrome, pulse 'Presentar Documento a Plataforma' (#bt1) y presione ENTER aquí (o 'saltar'): ").strip().lower()
                if resp == "saltar":
                    continue

            ts = now_bo_slug()
            cargo_pdf = DIR_CARGOS / f"CARGO_PLATAFORMA_{nurej}_{ts}.pdf"
            pdf_bytes = cdp_pdf_oficio(cdp)
            cargo_pdf.write_bytes(pdf_bytes)
            h_cargo = sha256_bytes(pdf_bytes)
            h_pdf = sha256_bytes(pdf_file.read_bytes())

            nuevo = not bitacora.exists()
            with bitacora.open("a", newline="", encoding="utf-8") as f:
                w = csv.writer(f)
                if nuevo:
                    w.writerow(["fecha_hora_bolivia", "nurej", "pdf_enviado", "cargo_guardado", "sha256_cargo"])
                w.writerow([now_bo_iso(), nurej, pdf_file.name, cargo_pdf.name, h_cargo])

            conn = sqlite3.connect(DB_PATH)
            conn.execute(
                "INSERT OR IGNORE INTO envios_unicos (nurej, pdf_enviado, sha256_pdf, fecha_envio, cargo_pdf, sha256_cargo) VALUES (?, ?, ?, ?, ?, ?)",
                (nurej, pdf_file.name, h_pdf, now_bo_iso(), cargo_pdf.name, h_cargo),
            )
            conn.execute(
                "UPDATE procesos SET estado='ESPERANDO_SECRETARIA', fecha_apersonamiento=?, cargo_archivo=?, ultima_revision=? WHERE nurej=?",
                (now_bo_iso(), cargo_pdf.name, now_bo_iso(), nurej),
            )
            conn.commit()
            conn.close()
            ya_enviados.add(nurej)
            print(f"  ✓ Estado -> ESPERANDO_SECRETARIA | Cargo sellado SHA-256: {cargo_pdf.name}")
            if idx < len(firmados):
                time.sleep(random.uniform(9.0, 14.0))

        page.locator("#full-width-tab-0").click()
    return 0


def ejecutar_modo_conminatorias() -> int:
    asegurar_directorios()
    for nurej, tipo, _fuero, etiqueta, dest in MATRIZ_MAESTRA_NUREJ:
        construir_pdf_memorial(nurej, tipo, etiqueta, dest, es_conminatoria=True)
    print(f"✓ {len(MATRIZ_MAESTRA_NUREJ)} memoriales de Conminatoria 72h listos en {DIR_CONMINAT}")
    return 0


def main() -> int:
    ap = argparse.ArgumentParser(description="Orquestador Forense SIREJ React — Consorcio Eleusis & Despacho Sucre")
    ap.add_argument("--modo", required=True, choices=["generar", "actualizar", "apersonar", "conminatorias"])
    ap.add_argument("--solo-bloqueados", action="store_true")
    ap.add_argument("--autorizado", action="store_true", help="Autoriza expresamente el acceso a SIREJ")
    args = ap.parse_args()

    if args.modo == "generar":
        return ejecutar_modo_generar(solo_bloqueados=args.solo_bloqueados)
    if args.modo == "actualizar":
        return ejecutar_modo_actualizar()
    if args.modo == "apersonar":
        return ejecutar_modo_apersonar()
    if args.modo == "conminatorias":
        return ejecutar_modo_conminatorias()
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
