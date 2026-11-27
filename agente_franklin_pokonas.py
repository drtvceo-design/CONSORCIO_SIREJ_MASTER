#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
MOTOR FORENSE VERIFICADO: CASA POKONAS, DEMANDA DE DESALOJO JUZGADO 11° (10208118),
JUZGADO 8° (10171640, 1070782, 10199786), LOTE LA FLORIDA JUZGADO 13° (10171639)
Y SEDE PENAL CREDIOFF F & M (JUSTICIA LIBRE) — ESTÁNDAR A4 ESCALA DE GRISES
===================================================================================
Cumple al 100% las Reglas Globales del Despacho (Sucre, Bolivia):
1. Cero alucinación fáctica/normativa: consume `boveda_pokonas.json` verificada contra las 243 piezas.
2. Compila en PDF tamaño A4 (210 x 297 mm) estrictamente en blanco, negro y escala de grises:
   - Página 1: 5,0 cm (50 mm) de margen superior libre en blanco para código de barras SIREJ,
     3,0 cm de márgenes laterales simétricos y 3,0 cm inferior.
   - Páginas 2+: 4,6 cm de margen superior con cintilla sobria del NUREJ (vertical-align: bottom),
     3,0 cm laterales simétricos y 3,0 cm inferior con numeración simple centrada (1, 2, 3...).
   - Cuerpo justificado en 12,5 pt, Suma simétrica numerada 1-a-1 y recuadros en escala de grises.
3. Deposita:
   - Ejemplar A4 limpio para impresión y firma azul en `/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS/`.
   - Ejemplar A4 firmado con firmas escaneadas + `anexo_civil_qr.pdf` (< 3 MB) en
     `02_FIRMADOS_LISTOS/LOTE_BLOQUEADOS_26_NOV_2026/` y copia limpia en `01_POR_FIRMAR/`.
   - Editable `.docx` A4 en `10_FRANKLIN_ROJAS_POKONAS/02_SALIDAS_OFICIO_Y_DOCX/`.
"""

import argparse
import html
import io
import json
import shutil
import sqlite3
import subprocess
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import pypdfium2 as pdfium
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt
from PIL import Image, ImageOps
from pypdf import PdfReader, PdfWriter
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.pdfgen import canvas as rl_canvas

ZONA_BO = ZoneInfo("America/La_Paz")
BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
DB_PATH = BASE / "cerebro_sirej.db"
DIR_POR_FIRMAR = BASE / "01_POR_FIRMAR"
DIR_FIRMADOS_LOTE = BASE / "02_FIRMADOS_LISTOS" / "LOTE_BLOQUEADOS_26_NOV_2026"
CARPETA_ROJA = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")

DIR_POKONAS = BASE / "10_FRANKLIN_ROJAS_POKONAS"
DIR_BOVEDA = DIR_POKONAS / "00_BOVEDA_VERDAD_MATERIAL"
DIR_INGESTA = DIR_POKONAS / "01_INGESTA_BARANDILLA_Y_JL"
DIR_SALIDAS = DIR_POKONAS / "02_SALIDAS_OFICIO_Y_DOCX"
BOVEDA_JSON = DIR_BOVEDA / "boveda_pokonas.json"

SIG_DIR = BASE / "00_ANEXOS_QR" / "firmas_escaneadas"
ANEXO_CIVIL_QR = BASE / "00_ANEXOS_QR" / "anexo_civil_qr.pdf"
CHROME_BIN = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
SCRATCH_RENDER = Path("/tmp/agy_pokonas_a4_render")

ORDEN_CODIGOS = ("10208118", "10171640", "1070782", "10199786", "10171639", "PENAL_JL")

FRENTES_SQL = [
    (
        "10208118",
        "CIVIL_ORDINARIO_DESALOJO_J11",
        "SEÑOR(A) JUEZ DEL JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 11 DE LA CAPITAL (SUCRE — CHUQUISACA)",
        "HABILITADO_ROTULO_ERRONEO_PRESENTADO",
        "Apersonamiento Pleno Propietario 100% Alodial (Asiento A-10) + Poder 186/2026 QR, Rectificación Lista Partes SIREJ (Demandante/Demandado) e Impulso de Auto de Admisión y Citación c/ Santiestévez",
    ),
    (
        "10171640",
        "CIVIL_COACTIVO_POKONAS_J8",
        "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL (DR. FREDDY PANOZO GALARZA)",
        "BLOQUEADO_ID_MENOS_999",
        "Apersonamiento Quirúrgico Coactivado (Matrícula 1.01.1.99.0003004), Vinculación RPA 5571820JCSG + Web-ID en 24h y Resguardo Cargo SIREJ 18576744 y AI 1069/2026",
    ),
    (
        "1070782",
        "CIVIL_EJECUTIVO_CONDE_POKONAS_J8",
        "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL (DR. FREDDY PANOZO GALARZA)",
        "BLOQUEADO_ID_MENOS_999",
        "Apersonamiento Adjudicatario Asiento A-5 y Propietario 100% Asiento A-10, Vinculación RPA 5571820JCSG + Web-ID, Resguardo Alzada AI 1089 y Entrega Fotocopias AI 1069/2026 (Al Otrosí 1)",
    ),
    (
        "10199786",
        "CIVIL_CONEXO_POKONAS_J8",
        "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL (DR. FREDDY PANOZO GALARZA)",
        "BLOQUEADO_ID_MENOS_999",
        "Apersonamiento Expreso sin Convalidar Nulidades (Arts. 105.II y 106.I CPC), Personería QR Consorcio y Vinculación RPA 5571820JCSG + Web-ID en SIREJ React",
    ),
    (
        "10171639",
        "CIVIL_COACTIVO_LA_FLORIDA_J13",
        "SEÑORA JUEZA PÚBLICO CIVIL Y COMERCIAL N° 13 DE LA CAPITAL (DRA. PATRICIA S. SALGUEIRO)",
        "BLOQUEADO_ID_MENOS_999",
        "Apersonamiento Conjunto Coactivado + Apoderado SEPREC Poder 186/2026 QR (Lote La Florida Matrícula 1.01.1.99.0086067), Alta SIREJ + Web-ID y Resguardo Alzada Auto 12/11/2026 y CDJ 0113670/0113669",
    ),
    (
        "PENAL_JL",
        "MINISTERIO_PUBLICO_JUSTICIA_LIBRE",
        "SEÑOR FISCAL DEPARTAMENTAL DE CHUQUISACA / UNIDAD DE ANÁLISIS Y DELITOS PATRIMONIALES",
        "PORTAFOLIO_JUSTICIA_LIBRE_CUD",
        "Apersonamiento y Constitución en Víctima Directa, Querellante y Actor Civil c/ CREDIOFF F & M (Art. 363 quáter CP / Ley 393 ASFI, Arts. 337, 346 bis, 199, 203, 335 CP) + Certificación Art. 400.II CPC",
    ),
]

NOMBRES_CARPETA_ROJA = {
    "10208118": "ENVIAR_AL_JUZGADO_11_CIVIL_SUCRE__NUREJ_10208118__DEMANDA_DESALOJO_POKONAS_APERSONAMIENTO_RECTIFICACION_PARTES_SIREJ_Y_ADMISION_INMEDIATA_26_NOV_2026_A4.pdf",
    "10171640": "ENVIAR_AL_JUZGADO_8_CIVIL_SUCRE__NUREJ_10171640__CASA_POKONAS_APERSONAMIENTO_ALTA_SIREJ_RPA_5571820JCSG_Y_RESGUARDO_CARGO_18576744_26_NOV_2026_A4.pdf",
    "1070782": "ENVIAR_AL_JUZGADO_8_CIVIL_SUCRE__NUREJ_1070782__CONDE_POKONAS_APERSONAMIENTO_PROPIETARIO_100_ALTA_SIREJ_Y_FOTOCOPIAS_AI_1069_26_NOV_2026_A4.pdf",
    "10199786": "ENVIAR_AL_JUZGADO_8_CIVIL_SUCRE__NUREJ_10199786__BLOQUE_POKONAS_APERSONAMIENTO_SIN_CONVALIDAR_Y_ALTA_SIREJ_RPA_5571820JCSG_26_NOV_2026_A4.pdf",
    "10171639": "ENVIAR_AL_JUZGADO_13_CIVIL_SUCRE__NUREJ_10171639__LOTE_LA_FLORIDA_APERSONAMIENTO_CONJUNTO_PODER_186_ALTA_SIREJ_Y_RESGUARDO_CDJ_26_NOV_2026_A4.pdf",
    "PENAL_JL": "ENVIAR_A_LA_FISCALIA_DEPARTAMENTAL_CHUQUISACA__JUSTICIA_LIBRE__CREDIOFF_FM_APERSONAMIENTO_VICTIMA_QUERELLANTE_ACTOR_CIVIL_Y_CERTIFICACION_ART400_26_NOV_2026_A4.pdf",
}

NOMBRES_FIRMADOS_SIREJ = {
    "10208118": "FIRMADO_APERSONAMIENTO_SIREJ__NUREJ_10208118__Desalojo_Pokonas_Santiestevez_J11_A4.pdf",
    "10171640": "FIRMADO_APERSONAMIENTO_SIREJ__NUREJ_10171640__Franklin_Rojas_Pokonas_J8_A4.pdf",
    "1070782": "FIRMADO_APERSONAMIENTO_SIREJ__NUREJ_1070782__Credioff_Conde_Pokonas_J8_A4.pdf",
    "10199786": "FIRMADO_APERSONAMIENTO_SIREJ__NUREJ_10199786__Franklin_Rojas3_Pokonas_J8_A4.pdf",
    "10171639": "FIRMADO_APERSONAMIENTO_SIREJ__NUREJ_10171639__Franklin_Rojas_Florida_J13_A4.pdf",
    "PENAL_JL": "FIRMADO_APERSONAMIENTO_JL__PENAL_JL__Credioff_FM_Fiscalia_A4.pdf",
}


def inicializar_pokonas() -> sqlite3.Connection:
    for d in (DIR_BOVEDA, DIR_INGESTA, DIR_SALIDAS, DIR_POR_FIRMAR, DIR_FIRMADOS_LOTE, CARPETA_ROJA):
        d.mkdir(parents=True, exist_ok=True)

    conn = sqlite3.connect(DB_PATH)
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute("""
        CREATE TABLE IF NOT EXISTS franklin_frentes (
            codigo TEXT PRIMARY KEY,
            tipo_frente TEXT,
            autoridad TEXT,
            motivo_sin_sirej TEXT,
            accion_maestra TEXT,
            ultimo_archivo TEXT DEFAULT '',
            actualizado_en TEXT DEFAULT ''
        )
    """)
    codigos_validos = tuple(f[0] for f in FRENTES_SQL)
    placeholders = ",".join("?" for _ in codigos_validos)
    conn.execute(f"DELETE FROM franklin_frentes WHERE codigo NOT IN ({placeholders})", codigos_validos)
    for f in FRENTES_SQL:
        conn.execute(
            """
            INSERT INTO franklin_frentes (codigo, tipo_frente, autoridad, motivo_sin_sirej, accion_maestra)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(codigo) DO UPDATE SET
                tipo_frente=excluded.tipo_frente,
                autoridad=excluded.autoridad,
                motivo_sin_sirej=excluded.motivo_sin_sirej,
                accion_maestra=excluded.accion_maestra
            """,
            f,
        )
    conn.commit()
    return conn


def leer_ingesta_local() -> str:
    notas = []
    for arch in sorted(DIR_INGESTA.iterdir()):
        if arch.name.startswith("."):
            continue
        if arch.suffix.lower() == ".txt":
            notas.append(f"[{arch.name}]: {arch.read_text(encoding='utf-8')[:900]}")
        elif arch.suffix.lower() == ".pdf":
            try:
                r = PdfReader(str(arch))
                txt = " ".join((pg.extract_text() or "") for pg in r.pages[:3])
                notas.append(f"[{arch.name} ({len(r.pages)} págs.)]: {' '.join(txt.split())[:900]}")
            except Exception as exc:
                notas.append(f"[{arch.name}]: PDF adjunto ({exc})")
        elif arch.suffix.lower() in {".jpg", ".jpeg", ".png"}:
            notas.append(f"[Evidencia gráfica en bandeja]: {arch.name}")
    return " ".join(notas).strip()


def obtener_datos_memorial(codigo: str, nota_ingesta: str = "") -> dict:
    fecha_lit = f"Sucre, {datetime.now(ZONA_BO).strftime('%d de noviembre de %Y')}."
    nota_html = (
        f"<p><strong>Constancia documental complementaria de bandeja local:</strong> {html.escape(nota_ingesta)}</p>"
        if nota_ingesta
        else ""
    )

    exordio_consorcio = (
        "con el auxilio técnico-pericial de las Asociaciones Accidentales "
        "<strong>«ELEUSIS ÍCONO»</strong> (Escritura Pública N° 116/2026, Certificado SEPREC N° 1167778/2026, Código QR: <code>901A4BUK1U</code>) y "
        "<strong>«PANACEA ÍCONO»</strong> (Escritura Pública N° 117/2026, Certificado SEPREC N° 1167791/2026, Código QR: <code>7UX1K2IF0A</code>), "
        "<strong>CASARED S.R.L.</strong> (NIT y Matrícula SEPREC N° 474366027, Código QR: <code>RGYC7EFWG7</code>, Poder Especial N° 186/2026 QR: <code>DF8UK6GZOG</code>) y "
        "<strong>EL CENTENIAL S.R.L.</strong> (NIT y Matrícula SEPREC N° 471860025, Certificado SEPREC N° 1136039/2026, Código QR: <code>KTAA2YCNIA</code>), "
        "bajo el patrocinio profesional titular del abogado <strong>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG — HABILITADO · ICACH N° 4582)</strong>"
    )

    if codigo == "10208118":
        return {
            "nurej_cintilla": "NUREJ: 10208118 | JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 11 DE SUCRE | ORDINARIO REIVINDICACIÓN Y DESALOJO CASA POKONAS",
            "box_titulo": "NUREJ: 10208118",
            "box_sub": "PROCESO ORDINARIO CIVIL: REIVINDICACIÓN DE PROPIEDAD (100% MATRÍCULA DD.RR. N° 1.01.1.99.0003004 — CASA POKONAS), DESALOJO, ACCIÓN NEGATORIA, COMPENSACIÓN Y DAÑOS · APERSONAMIENTO CONJUNTO, RECTIFICACIÓN DE LISTA DE PARTES SIREJ E IMPULSO DE AUTO DE ADMISIÓN",
            "destinatario": "SEÑOR(A) JUEZ DEL JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 11 DE LA CAPITAL (SUCRE — CHUQUISACA).—",
            "ficha_partes": (
                "<strong>PARTE DEMANDANTE:</strong> DR. IGNACIO PASTOR TAPIA VARGAS (C.I. N° 1115682 CH.), Único Propietario Registral Consolidado del 100% del dominio alodial (Asientos A-5, A-6, A-7 y A-10 de la Matrícula N° 1.01.1.99.0003004 — Vivienda N° 14 Tipo B, Urbanización Pokonas, Calle Teresa Vda. de Kolle N° 162), conjuntamente con el Apoderado SEPREC LIC. MARVIN GILMAR MEDRANO CHAMOSO (C.I. N° 12740296, Poder N° 186/2026 QR: <code>DF8UK6GZOG</code> y Poder N° 372/2023 SINPLU: <code>FyPew9ZoY5H5</code>).<br/>"
                "<strong>PARTE DEMANDADA:</strong> JAIME EDUARDO SANTIESTÉVEZ PADILLA (C.I. N° 1113100-1V CH.)."
            ),
            "suma": [
                "FORMALIZA Y RATIFICA APERSONAMIENTO PLENO DEL PROPIETARIO REGISTRAL CONSOLIDADO DEL CIEN POR CIENTO (100%) ALODIAL DE CASA POKONAS (ASIENTOS A-5, A-6, A-7 Y A-10 DE LA MATRÍCULA N° 1.01.1.99.0003004), DEL APODERADO INSCRITO EN SEPREC (PODER N° 186/2026 QR: DF8UK6GZOG) Y DEL PATROCINIO LETRADO TITULAR (MATRÍCULA RPA N° 5571820JCSG), CON VALIDACIÓN CRIPTOGRÁFICA EN LÍNEA EN TRES SEGUNDOS (ARTS. 24, 56 Y 115.I-II CPE; ARTS. 69 Y 148.III LEY N° 439; ART. 78.I LEY N° 164; LEY N° 1080 Y SCP 0114/2025-S2).",
                "TOMANDO CONOCIMIENTO DE LOS REGISTROS TELEMÁTICOS DE HOY 26/11/2026 HRS. 07:30:18 (SEG. SIREJ N° 18605645 Y 18605646) EN EL PORTAL SIREJ REACT (ID EXPEDIENTE 446282), EXIGE A SECRETARÍA RECTIFICAR EN EL MÓDULO LISTA DE PARTES EL RÓTULO INFORMÁTICO ERRÓNEO DE «DENUNCIANTE / DENUNCIADO» POR «DEMANDANTE / DEMANDADO», INCORPORAR AL APODERADO CON CÓDIGO QR Y ENTREGAR LA CLAVE WEB-ID (ARTS. 94.I, 95 Y 121 LEY N° 025).",
                "RATIFICANDO ÍNTEGRAMENTE EL MEMORIAL CON CARGO SIREJ N° 18449446 (20/10/2026) Y LA PLENA FE PÚBLICA DE LOS TRES TÍTULOS CONSOLIDADOS CORROBORADOS POR EL AUTO INTERLOCUTORIO N° 1069/2026 DE 26/10/2026 (JUZGADO 8° CIVIL, FOJAS 669–670 DEL NUREJ 1070782), SOLICITA PRONUNCIAR EN EL DÍA AUTO DE ADMISIÓN DEFINITIVO DE LA DEMANDA ORDINARIA DE REIVINDICACIÓN Y DESALOJO, MEDIDAS CAUTELARES Y CITACIÓN CON HABILITACIÓN DE DÍAS Y HORAS INHÁBILES SIN FALSA PREJUDICIALIDAD PENAL (ARTS. 105, 1453, 1455 Y 1538 CC; ARTS. 121, 210, 310, 326 Y 363 CPC).— OTROSÍES 1° AL 3°.",
            ],
            "exordio": (
                f"<p><strong>DR. IGNACIO PASTOR TAPIA VARGAS</strong>, mayor de edad, hábil por derecho, con C.I. N° <strong>1115682 CH.</strong>, Médico Cirujano Plástico (Matrícula Profesional N° T-677), con domicilio real en Condominio Bancario Casa N° 103 (Zona Bajo Tucsupaya) y domicilio procesal físico en Calle Colón N° 526, Planta Baja, Oficina N° 1 de esta ciudad de Sucre, compareciendo por derecho propio en mi condición acreditada de <strong>único y legítimo propietario registral consolidado del cien por ciento (100%) del inmueble inscrito bajo la Matrícula Computarizada DD.RR. N° 1.01.1.99.0003004</strong> (Asientos A-5, A-6, A-7 y A-10 — Vivienda N° 14 Tipo B, Urbanización Pokonas, Calle Teresa Vda. de Kolle N° 162), conjuntamente con el Apoderado Legal inscrito en el SEPREC <strong>LIC. MARVIN GILMAR MEDRANO CHAMOSO</strong> (C.I. N° 12740296, según <strong>Testimonio de Poder Especial N° 186/2026 QR: <code>DF8UK6GZOG</code></strong> y <strong>Poder N° 372/2023 SINPLU: <code>FyPew9ZoY5H5</code></strong>), {exordio_consorcio}, dentro del proceso ordinario signado con el <strong>NUREJ: 10208118</strong> seguido contra <strong>Jaime Eduardo Santiestévez Padilla</strong>; ante Su Probidad con el mayor respeto institucional comparecemos, fundamentamos y solicitamos:</p>"
            ),
            "capitulos": [
                (
                    "I. APERSONAMIENTO CONJUNTO, EFICACIA CRIPTOGRÁFICA QR Y RECTIFICACIÓN OBLIGATORIA DE LA LISTA DE PARTES EN SIREJ REACT (ARTS. 24 Y 115.II CPE; ARTS. 94.I, 95 Y 121 LEY N° 025; ART. 78.I LEY N° 164; SCP 0114/2025-S2)",
                    "<p><strong>1.1.</strong> Al amparo de los <strong>Artículos 14 Parágrafo IV, 24, 56, 115 Parágrafos I y II, 119 Parágrafo II y 180 Parágrafo I de la Constitución Política del Estado</strong>; <strong>Artículos 29, 42, 69, 72.IV, 82, 83 y 148 Parágrafo III de la Ley N° 439</strong>; <strong>Artículo 78 Parágrafo I de la Ley N° 164</strong>, <strong>Decreto Supremo N° 3525</strong>, <strong>Ley N° 1080 de Ciudadanía Digital</strong> y la jurisprudencia vinculante de la <strong>Sentencia Constitucional Plurinacional 0114/2025-S2</strong>, formalizamos y consolidamos en obrados nuestro apersonamiento expreso como parte demandante propietaria del cien por ciento (100%) del inmueble objeto de litigio, junto al apoderado legal acreditado con código QR verificable en tres segundos y bajo el patrocinio profesional titular de la matrícula <strong>RPA N° 5571820JCSG</strong>.</p>"
                    "<p><strong>1.2.</strong> De la auditoría practicada en fecha <strong>26 de noviembre de 2026</strong> sobre la ficha electrónica de este expediente en el portal oficial <code>SIREJ React</code> (<code>id: 446282</code>, <code>idunidad: 18266011 JUZGADO PUBLICO CIVIL 11</code>, donde hoy a horas <code>07:30:18</code> se asentaron los eventos <code>NOTIFICADO POR SIREJ-WEB N° 18605645 y 18605646</code> relativos al proveído de 27/10/2026 y Cédula N° 10208118-7), se advierte que en la tabla informática <em>Lista Partes</em> se consignó erróneamente a los sujetos de este proceso civil ordinario como <em>«IGNACIO PASTOR TAPIA VARGAS — DENUNCIANTE»</em> y <em>«JAIME EDUARDO SANTIESTEVEZ PADILLA — DENUNCIADO»</em>, omitiendo además registrar al apoderado con mandato QR vigente para el seguimiento presencial y telemático, y manteniendo el estado informático estancado como <em>«PRESENTADO»</em> desde el 23 de junio de 2026. Corresponde, por deber funcional reglado en los <strong>Artículos 94 Parágrafo I, 95 y 121 de la Ley N° 025</strong>, ordenar a Secretaría rectificar de inmediato el rol procesal a <strong>DEMANDANTE</strong> y <strong>DEMANDADO</strong>, registrar al apoderado acreditado con código QR, asegurar la vinculación íntegra de la matrícula <strong>RPA N° 5571820JCSG</strong> en todos los módulos (<em>Expediente, Actuados, Documentos Externos y Casillero</em>) y franquear el código <strong>Web-ID</strong>.</p>",
                ),
                (
                    "II. TITULARIDAD ALODIAL CONSOLIDADA DEL 100% (CORROBORADA POR EL AUTO INTERLOCUTORIO N° 1069/2026 DEL JUZGADO 8° CIVIL) E IMPROCEDENCIA ABSOLUTA DE DILACIÓN POR FALSA PREJUDICIALIDAD PENAL",
                    "<p><strong>2.1.</strong> Ratificando en todos sus extremos nuestro memorial ingresado bajo <strong>Cargo SIREJ N° 18449446 de 20 de octubre de 2026</strong> (hrs. 15:44:01, F:17 D:34) y su redirección procesal con lealtad institucional (Artículo 62 CPC), dejamos plenamente acreditado ante Su Probidad que el derecho propietario exclusivo del suscrito sobre el <strong>cien por ciento (100%) de Casa Pokonas (Matrícula DD.RR. N° 1.01.1.99.0003004, Calle Teresa Vda. de Kolle N° 162)</strong> se halla consolidado en el <strong>Asiento A-10</strong> mediante tres instrumentos públicos intachables: <strong>(i) Testimonio Judicial N° 182/2023 de 21/03/2023</strong> (inscrito en el <strong>Asiento A-5</strong> el 28/04/2023 por 1/3 pro-indiviso); <strong>(ii) Escritura Pública N° 227/2023</strong> (Código <code>SINPLU: myEPDJN6hsWs</code>, inscrita en el <strong>Asiento A-6</strong> por 1/3 libre y alodial); y <strong>(iii) Escritura Pública N° 762/2023 de 08/05/2023</strong> (inscrita en el <strong>Asiento A-7</strong> el 11/05/2023 por el 1/3 restante libre y alodial). Más aún, el <strong>Auto Interlocutorio N° 1069/2026 de 26 de octubre de 2026</strong> dictado por el Juzgado Público Civil y Comercial N° 8 de Sucre (fojas 669–670 del NUREJ 1070782) certifica judicialmente que las alícuotas adquiridas en los Asientos A-6 y A-7 (dos tercios equivalentes al 66,66% del bien) son completamente ajenas a cualquier gravamen originado sobre el Asiento A-5, despejando cualquier duda registral para la admisión inmediata de esta demanda reivindicatoria conforme a los <strong>Artículos 105, 160 Parágrafo I numeral 2, 1453, 1455 y 1538 del Código Civil</strong>.</p>"
                    "<p><strong>2.2.</strong> Asimismo, no existe causal alguna de prejudicialidad penal que impida admitir hoy mismo la demanda y citar al detentador precario <strong>Jaime Eduardo Santiestévez Padilla</strong>: el proceso penal <strong>NUREJ 101102012300275</strong> (en el cual se dictó la <strong>Sentencia Penal Absolutoria N° 42/2026 de 16 de octubre de 2026</strong>, Acta N° 31/2026, verificable mediante código oficial <code>UUID: 3266df96-9844-4cfa-b3fd-a6614bfe885b</code>, hoy apelada por dicho ocupante) es <em>res inter alios acta</em> sustanciado entre terceros sin cuestionar jamás la fe pública de nuestros Asientos A-5, A-6, A-7 y A-10; mientras que sus actas públicas judiciales prueban con eficacia autónoma inmediata (Artículos 148.I-III, 150 y 157 CPC) el domicilio real confesado del demandado en <strong>Calle Teresa Kolle N° 162</strong> y su ocupación gratuita sin pago de alquiler (página 25), el cobro judicial previo del 61% por USD 49.230,92 en el remate del NUREJ 1070782 (página 35), el desconocimiento jurado de firma respecto al papel privado <code>PDWP7</code> (página 36, impugnado de nulidad en el NUREJ 10199790) y la nulidad absoluta de pleno derecho del supuesto documento privado de anticrético <code>PDWP2</code> por carecer de Escritura Pública e inscripción en Derechos Reales exigidas <em>ad solemnitatem</em> por los <strong>Artículos 491 inciso 3, 493 Parágrafo I, 549 inciso 1, 1429 y 1430 del Código Civil</strong> (además de encontrarse extinguido al 100% por compensación líquida conforme a los Dictámenes Periciales N° 048 al 056/2026 de CASARED S.R.L.).</p>"
                    + nota_html,
                ),
            ],
            "petitorio": [
                "<strong>PRIMERO (ADMISIÓN DE APERSONAMIENTO CONJUNTO Y EFICACIA PROBATORIA QR).—</strong> Tener por formalmente apersonados al propietario demandante <strong>Dr. Ignacio Pastor Tapia Vargas</strong> (titular del 100% alodial de la Matrícula DD.RR. N° 1.01.1.99.0003004) y al Apoderado SEPREC <strong>Lic. Marvin Gilmar Medrano Chamoso</strong> (Poder Especial N° 186/2026 QR: <code>DF8UK6GZOG</code> y Poder N° 372/2023 SINPLU: <code>FyPew9ZoY5H5</code>), con el auxilio técnico-pericial del Consorcio acreditado y bajo el patrocinio profesional titular del <strong>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG)</strong>, reconociendo plena validez jurídica en línea a las instrumentales con código QR adjuntas (Art. 78.I Ley N° 164, D.S. N° 3525 y Art. 148.III CPC).",
                "<strong>SEGUNDO (RECTIFICACIÓN EN EL DÍA DE LA LISTA DE PARTES EN SIREJ REACT Y ENTREGA DE WEB-ID).—</strong> Ordenar por Secretaría que en el día y dentro de las veinticuatro (24) horas (Art. 212.I CPC y Arts. 94.I, 95 y 121 Ley N° 025) se rectifique en el módulo <em>Lista de Partes</em> de <code>SIREJ React</code> el rótulo erróneo de <em>«Denunciante / Denunciado»</em> por el de <strong>DEMANDANTE</strong> y <strong>DEMANDADO</strong>, se registre al apoderado con mandato QR, se consolide la vinculación informática de la matrícula <strong>RPA N° 5571820JCSG</strong> en todos los módulos del <strong>NUREJ 10208118</strong> y se entregue la clave <strong>Web-ID</strong>.",
                "<strong>TERCERO (AUTO DE ADMISIÓN MOTIVADO, MEDIDAS CAUTELARES Y CITACIÓN INMEDIATA).—</strong> Ratificando el memorial con <strong>Cargo SIREJ N° 18449446</strong> y teniendo presente el <strong>Auto Interlocutorio N° 1069/2026 de 26/10/2026</strong> (Juzgado 8° Civil), pronunciar en el día y sin aguardar ejecutoria penal ajena el <strong>AUTO DE ADMISIÓN DEFINITIVO Y MOTIVADO</strong> de la demanda ordinaria de Reivindicación, Desalojo, Acción Negatoria, Compensación y Daños contra <strong>Jaime Eduardo Santiestévez Padilla</strong> (Arts. 210 y 363 CPC), disponiendo simultáneamente las medidas cautelares de <strong>Anotación Preventiva de Demanda</strong> y <strong>Prohibición de Innovar y Contratar</strong> sobre la Matrícula N° 1.01.1.99.0003004 (Arts. 310 y 326 CPC) y ordenando su <strong>Citación personal o por cédula con habilitación expresa de días y horas inhábiles (Art. 121 CPC)</strong> en su domicilio real confesado de <strong>Calle Teresa Vda. de Kolle N° 162 (Vivienda N° 14, Urbanización Pokonas)</strong>.",
            ],
            "otrosies": [
                "<strong>OTROSÍ PRIMERO (ACREDITACIÓN CRIPTOGRÁFICA EN LÍNEA EN 3 SEGUNDOS — ART. 78.I LEY N° 164).—</strong> Adjuntamos en anexo digital integrado credenciales y certificados públicos con validación óptica QR (<code>RPA 5571820JCSG</code>, <code>DF8UK6GZOG</code>, <code>FyPew9ZoY5H5</code>, <code>myEPDJN6hsWs</code>, <code>901A4BUK1U</code>, <code>7UX1K2IF0A</code>, <code>RGYC7EFWG7</code>, <code>KTAA2YCNIA</code> y <code>UUID: 3266df96-9844-4cfa-b3fd-a6614bfe885b</code>), manteniendo el ejemplar autógrafo en tinta azul a disposición inmediata de Secretaría.",
                "<strong>OTROSÍ SEGUNDO (REDIRECCIÓN DE OFICIOS SIN EFECTO SUSPENSIVO — ART. 150 Y ART. 296.VII CPC).—</strong> Sin condicionar ni postergar por un solo día la emisión del Auto de Admisión y la orden de citación, solicitamos que cualquier oficio informativo al Juzgado Público Civil N° 8 (NUREJ 1070782, sobre el Auto Interlocutorio N° 1069/2026) o al Juzgado de Sentencia Penal N° 1 (NUREJ 101102012300275) se diligencie en cuerda paralela sin efecto suspensivo.",
                "<strong>OTROSÍ TERCERO (DOMICILIO PROCESAL FÍSICO Y TELEMÁTICO PRINCIPAL Y OBLIGATORIO — ARTS. 72.IV, 82 Y 83 CPC).—</strong> Señalamos domicilio procesal físico en <strong>Calle Colón N° 526, Planta Baja, Oficina N° 1</strong> / Condominio Bancario Casa N° 103 (Zona Bajo Tucsupaya), Sucre; y constituimos <strong>DOMICILIO TELEMÁTICO PRINCIPAL Y OBLIGATORIO</strong> en el <strong>Casillero Digital SIREJ / Buzón Hermes RPA N° 5571820JCSG</strong>, WhatsApp <strong>+591 69674560</strong> y <strong>+591 76123237</strong>, y Ciudadanía Digital <strong>C.I. N° 1115682 CH.</strong>",
            ],
            "fecha_lit": fecha_lit,
            "con_marvin": True,
            "rol_tapia": "PROPIETARIO DEMANDANTE (100% MATRÍCULA 1.01.1.99.0003004)",
        }

    if codigo == "10171640":
        return {
            "nurej_cintilla": "APERSONAMIENTO, ALTA SIREJ REACT (RPA 5571820JCSG) Y RESGUARDO CARGO 18576744 | NUREJ: 10171640",
            "box_titulo": "NUREJ: 10171640",
            "box_sub": "APERSONAMIENTO FORMAL EN EL JUZGADO 8° CIVIL, EXIGENCIA DE VINCULACIÓN INMEDIATA EN SIREJ REACT (RPA N° 5571820JCSG · WEB-ID · ARTS. 94.I, 95 Y 121 LEY N° 025) Y RESGUARDO EXPRESO DEL CARGO SIREJ N° 18576744 Y AUTO INTERLOCUTORIO N° 1069/2026",
            "destinatario": "SEÑOR JUEZ DEL JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL (SUCRE — CHUQUISACA).—",
            "ficha_partes": (
                "<strong>PROCESO:</strong> Monitorio Coactivo Civil (Casa Pokonas — Matrícula DD.RR. N° 1.01.1.99.0003004, Calle Teresa Vda. de Kolle N° 162).<br/>"
                "<strong>PARTE COACTIVANTE:</strong> Franklin Pascual Rojas Castellón († Certificado de Defunción a fs. 139) y Miriam Holga Cabrera Verduguez Vda. de Rojas.<br/>"
                "<strong>COACTIVADO RECURRENTE:</strong> Dr. Ignacio Pastor Tapia Vargas (C.I. N° 1115682 CH.)."
            ),
            "suma": [
                "FORMALIZA APERSONAMIENTO EXPRESO CON PERSONERÍA CRIPTOGRÁFICA QR DEL CONSORCIO Y PATROCINIO LETRADO (DR. JULIO CÉSAR SAAVEDRA GONZALES — MATRÍCULA RPA N° 5571820JCSG), SIN CONVALIDAR NULIDADES NI ACTUACIONES POST-MORTEM (ARTS. 24, 115.I-II Y 119.II CPE; ARTS. 31.I.1, 69, 105.II, 106.I Y 148.III LEY N° 439; ART. 78.I LEY N° 164 Y SCP 0114/2025-S2).",
                "DENUNCIA RESTRICCIÓN INFORMÁTICA EN EL PORTAL OFICIAL SIREJ REACT (ALERTA ID: -999 «USTED NO ESTÁ REGISTRADO COMO PATROCINANTE/PARTE DEL EXPEDIENTE») Y EXIGE ORDEN EN EL DÍA A SECRETARÍA PARA VINCULAR LA MATRÍCULA RPA N° 5571820JCSG Y AL COMPARECIENTE EN LISTA DE PARTES, ACTUADOS, DOCUMENTOS EXTERNOS Y CASILLERO, MÁS ENTREGA DE CLAVE WEB-ID (ARTS. 94.I, 95 Y 121 LEY N° 025).",
                "DEJA EXPRESAMENTE RESGUARDADOS Y VIGENTES EL RECURSO TEMPESTIVO INGRESADO BAJO CARGO SIREJ N° 18576744 (19/11/2026 HRS. 11:33:28) CONTRA EL AUTO INTERLOCUTORIO N° 1086/2026 (FS. 771–772), LA APLICACIÓN INTERPROCESAL DEL AUTO INTERLOCUTORIO N° 1069/2026 (1/3 ASIENTO A-5), EL INCIDENTE PENDIENTE DE PLUS PETITIO Y EL FRANQUEO DE COPIAS DEL AL OTROSÍ 2 DEL AI N° 1086/2026.— OTROSÍES 1° AL 2°.",
            ],
            "exordio": (
                f"<p><strong>DR. IGNACIO PASTOR TAPIA VARGAS</strong>, mayor de edad, hábil por derecho, con C.I. N° <strong>1115682 CH.</strong>, Médico Cirujano Plástico (Mat. Prof. T-677), con domicilio real en Condominio Bancario Casa N° 103 (Zona Bajo Tucsupaya) y domicilio procesal en Calle Colón N° 526, Planta Baja, Oficina N° 1 de Sucre, compareciendo por derecho propio como demandado recurrente y propietario registral consolidado de la Matrícula DD.RR. N° <strong>1.01.1.99.0003004</strong> (Asientos A-5, A-6, A-7 y A-10), sin convalidar nulidad procesal ni actuación post-mortem alguna (Arts. 31.I.1, 105.II y 106.I CPC), {exordio_consorcio}, dentro del proceso Monitorio Coactivo Civil signado únicamente con el <strong>NUREJ: 10171640</strong>; ante Su Autoridad con el debido respeto comparezco, expongo y solicito:</p>"
            ),
            "capitulos": [
                (
                    "I. APERSONAMIENTO EXPRESO Y OBLIGACIÓN REGLADA DE VINCULACIÓN INFORMÁTICA EN SIREJ REACT DENTRO DE LAS 24 HORAS (ARTS. 94.I, 95 Y 121 LEY N° 025; SCP 0114/2025-S2)",
                    "<p><strong>1.1.</strong> Habiéndose verificado en fecha <strong>26 de noviembre de 2026</strong> en el portal oficial del Sistema Integrado de Registro Judicial (<code>https://sirej.organojudicial.gob.bo/admin</code>) que al consultar el expediente <strong>NUREJ 10171640</strong> bajo la sesión autenticada <code>RPA N° 5571820JCSG</code> el servidor devuelve el bloqueo informático <code>id: -999</code> (<em>«Usted no esta registrado como (Patrocinante/Parte) del expediente, consulte con secretaria de juzgado»</em>), impidiendo ejercer el control digital de actuados, casillero y remisión directa por la pestaña <em>Documentos Externos</em>, al amparo de los <strong>Artículos 24, 115.II y 119.II de la CPE</strong>, <strong>Artículos 69, 72.IV, 82, 83 y 148.III de la Ley N° 439</strong>, <strong>Artículo 78.I de la Ley N° 164</strong>, <strong>Ley N° 1080</strong> y la <strong>SCP 0114/2025-S2</strong>, formalizo apersonamiento expreso exigiendo instruir a Secretaría vincular en el día la matrícula <strong>RPA N° 5571820JCSG</strong> y al compareciente en todos los módulos de <code>SIREJ React</code> y franquear el código <strong>Web-ID</strong>.</p>",
                ),
                (
                    "II. RESERVA EXPRESA E INTANGIBILIDAD DE LOS RECURSOS E INCIDENTES EN TRÁMITE (CARGO SIREJ N° 18576744, AUTO INTERLOCUTORIO N° 1069/2026 Y PLUS PETITIO)",
                    "<p><strong>2.1.</strong> Se deja expresa constancia procesal de que el presente apersonamiento informático ratifica y mantiene en plena vigencia —sin enervar ni sustituir en modo alguno— nuestro <strong>Recurso de Reposición por Contrario Imperio y Apelación Directa en Ejecución de Sentencia ingresado tempestivamente el 19/11/2026 a hrs. 11:33:28 bajo Cargo SIREJ N° 18576744</strong> contra el <strong>Auto Interlocutorio N° 1086 de 13/11/2026 (fojas 771–772)</strong> (cuya incorporación íntegra por error de ruteo de ventanilla se ha reclamado dentro de las 24 horas de la notificación de 25/11/2026), así como la reducción y limitación al tercio ideal del <strong>Asiento A-5</strong> certificada por Su propia Autoridad en el <strong>Auto Interlocutorio N° 1069/2026 de 26/10/2026 (fojas 669–670 del NUREJ 1070782)</strong> (Arts. 1363.I, 1369, 1372.I y 1374 CC), la sucesión procesal obligatoria vía SERECI de Franklin Pascual Rojas Castellón († fs. 139, Art. 31.I.1 CPC), el incidente pendiente de <em>Plus Petitio</em> (Art. 213.II.3 CPC) y la activación de la vía penal y regulatoria conforme al <strong>Auto de Vista S.C.C. II N° 611/2026</strong> (Art. 400.II CPC).</p>"
                    + nota_html,
                ),
            ],
            "petitorio": [
                "<strong>PRIMERO (ADMISIÓN DE APERSONAMIENTO Y EFICACIA QR).—</strong> Tenerme por legalmente apersonado bajo el patrocinio profesional del <strong>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG)</strong> y auxilio técnico-pericial con validación QR en tres segundos (Art. 78.I Ley N° 164 y Art. 148.III CPC).",
                "<strong>SEGUNDO (VINCULACIÓN EN EL DÍA EN SIREJ REACT Y ENTREGA DE WEB-ID).—</strong> Conminar a Secretaría a vincular en el día y dentro de las veinticuatro (24) horas (Art. 212.I CPC; Arts. 94.I, 95 y 121 Ley N° 025) al suscrito y a la matrícula <strong>RPA N° 5571820JCSG</strong> en <em>Lista de Partes, Actuados, Documentos Externos y Casillero</em> del <strong>NUREJ 10171640</strong>, entregando el código <strong>Web-ID</strong>.",
                "<strong>TERCERO (RESGUARDO PROCESAL Y COPIAS DEL AL OTROSÍ 2 DEL AI N° 1086/2026).—</strong> Tener por expresamente resguardados el <strong>Cargo SIREJ N° 18576744 (19/11/2026 hrs. 11:33:28)</strong> y los incidentes pendientes sin falsa ejecutoria (Arts. 216 y 398 CPC), disponiendo la entrega inmediata por Secretaría de las copias ya ordenadas en el <em>Al otrosí 2</em> del Auto Interlocutorio N° 1086/2026 (incluido el anverso íntegro de foja 663).",
            ],
            "otrosies": [
                "<strong>OTROSÍ PRIMERO (DOMICILIO PROCESAL FÍSICO Y TELEMÁTICO OBLIGATORIO — ARTS. 72.IV, 82 Y 83 CPC).—</strong> Señalo domicilio físico en <strong>Calle Colón N° 526, Planta Baja, Oficina N° 1</strong> / Condominio Bancario Casa N° 103 (Bajo Tucsupaya), Sucre; y domicilio telemático obligatorio en el <strong>Casillero SIREJ RPA N° 5571820JCSG</strong>, WhatsApp <strong>+591 69674560</strong> y <strong>+591 76123237</strong>, y Ciudadanía Digital <strong>C.I. N° 1115682 CH.</strong>",
                "<strong>OTROSÍ SEGUNDO (INSTRUMENTALES CON VALIDACIÓN ÓPTICA QR).—</strong> Adjunto en anexo digital integrado credencial <code>RPA 5571820JCSG</code> y certificados públicos verificables mediante código QR, manteniendo el ejemplar autógrafo en tinta azul a disposición de Secretaría.",
            ],
            "fecha_lit": fecha_lit,
            "con_marvin": False,
            "rol_tapia": "COACTIVADO RECURRENTE · MATRÍCULA 1.01.1.99.0003004",
        }

    if codigo == "1070782":
        return {
            "nurej_cintilla": "APERSONAMIENTO PROPIETARIO CONSOLIDADO, ALTA SIREJ Y FOTOCOPIAS AI 1069/2026 | NUREJ: 1070782",
            "box_titulo": "NUREJ: 1070782",
            "box_sub": "APERSONAMIENTO FORMAL DEL ADJUDICATARIO JUDICIAL (ASIENTO A-5) Y PROPIETARIO CONSOLIDADO AL 100% (ASIENTO A-10), VINCULACIÓN EN SIREJ REACT (RPA 5571820JCSG) Y ENTREGA DE FOTOCOPIAS LEGALIZADAS DEL AUTO INTERLOCUTORIO N° 1069/2026 YA ORDENADAS",
            "destinatario": "SEÑOR JUEZ DEL JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL (SUCRE — CHUQUISACA).—",
            "ficha_partes": (
                "<strong>PROCESO DE ORIGEN:</strong> Monitorio Ejecutivo — Juan Félix Conde Angulo (†) c/ Walter Julio Pacheco Zárate y Mary Deissy Orosco Venegas de Pacheco.<br/>"
                "<strong>ADJUDICATARIO JUDICIAL Y PROPIETARIO REGISTRAL CONSOLIDADO (100% ASIENTO A-10, MATRÍCULA 1.01.1.99.0003004):</strong> Dr. Ignacio Pastor Tapia Vargas (C.I. N° 1115682 CH.)."
            ),
            "suma": [
                "FORMALIZA APERSONAMIENTO EXPRESO EN CALIDAD ACREDITADA DE ADJUDICATARIO JUDICIAL (ASIENTO A-5, TESTIMONIO JUDICIAL N° 182/2023) Y PROPIETARIO REGISTRAL CONSOLIDADO DEL 100% DE CASA POKONAS (ASIENTO A-10, MATRÍCULA N° 1.01.1.99.0003004), BAJO PATROCINIO LETRADO MATRÍCULA RPA N° 5571820JCSG (ARTS. 24, 56 Y 115.II CPE; ART. 69 LEY N° 439; ART. 78.I LEY N° 164 Y SCP 0114/2025-S2).",
                "DENUNCIA BLOQUEO DE ACCESO EN EL PORTAL SIREJ REACT (ID: -999 «USTED NO ESTÁ REGISTRADO COMO PATROCINANTE/PARTE») Y EXIGE VINCULAR EN EL DÍA LA MATRÍCULA RPA N° 5571820JCSG Y AL ADJUDICATARIO EN LISTA DE PARTES, ACTUADOS, DOCUMENTOS EXTERNOS Y CASILLERO, MÁS ENTREGA DE WEB-ID (ARTS. 94.I, 95 Y 121 LEY N° 025).",
                "RESGUARDANDO ÍNTEGRAMENTE EL RECURSO EN TRÁMITE DE FOJAS 647–653 Y LA APELACIÓN CONTRA EL AUTO INTERLOCUTORIO N° 1089/2026 (LTR FS. 707–709), EXIGE QUE SECRETARÍA ENTREGUE EN EL DÍA LAS FOTOCOPIAS LEGALIZADAS YA CONCEDIDAS EN EL «AL OTROSÍ 1» DEL PROPIO AI N° 1089/2026 (INCLUIDO EL AUTO INTERLOCUTORIO N° 1069/2026 DE FOJAS 669–670) PARA PRUEBA TRASLADADA EN EL PROCESO DE DESALOJO NUREJ 10208118.— OTROSÍES 1° AL 2°.",
            ],
            "exordio": (
                f"<p><strong>DR. IGNACIO PASTOR TAPIA VARGAS</strong>, mayor de edad, hábil por derecho, con C.I. N° <strong>1115682 CH.</strong>, Médico Cirujano Plástico (Mat. Prof. T-677), con domicilio procesal en Calle Colón N° 526, Planta Baja, Oficina N° 1 de Sucre, compareciendo en mi condición acreditada en obrados de <strong>Adjudicatario Judicial (Asiento A-5) y actual Propietario Registral Consolidado del cien por ciento (100%, Asiento A-10)</strong> del inmueble Casa Pokonas (Matrícula DD.RR. N° <strong>1.01.1.99.0003004</strong>, Calle Teresa Vda. de Kolle N° 162), {exordio_consorcio}, dentro del proceso <strong>NUREJ: 1070782</strong>; ante Su Autoridad con respeto comparezco, expongo y solicito:</p>"
            ),
            "capitulos": [
                (
                    "I. LEGITIMACIÓN DIRECTA EN AUTOS Y VINCULACIÓN OBLIGATORIA EN SIREJ REACT (ARTS. 94.I, 95 Y 121 LEY N° 025)",
                    "<p><strong>1.1.</strong> Pese a haber sido notificado y ser sujeto directo de las determinaciones dictadas en este expediente (incluyendo el <strong>Auto Interlocutorio N° 1069/2026 de 26/10/2026 a fojas 669–670</strong> y el <strong>Auto Interlocutorio N° 1089/2026 de 16/11/2026, LTR fojas 707–709</strong>), en fecha <strong>26 de noviembre de 2026</strong> el portal oficial <code>SIREJ React</code> continúa bloqueando la consulta bajo el código <code>id: -999</code> por falta de asociación informática de nuestra matrícula patrocinante <strong>RPA N° 5571820JCSG</strong>. Al amparo de los Artículos 24 y 115.II de la CPE, Artículos 94.I, 95 y 121 de la Ley N° 025 y la SCP 0114/2025-S2, formalizo apersonamiento exigiendo habilitar en el día dicha vinculación en <em>Lista de Partes, Actuados, Documentos Externos y Casillero</em> y entregar la clave <strong>Web-ID</strong>.</p>",
                ),
                (
                    "II. RESGUARDO DE RECURSOS EN TRÁMITE Y FRANQUEO INMEDIATO DE LAS FOTOCOPIAS LEGALIZADAS YA ORDENADAS EN EL «AL OTROSÍ 1» DEL AI N° 1089/2026",
                    "<p><strong>2.1.</strong> Dejando incólumes y en pleno trámite tanto nuestro primer Recurso de Reposición con Apelación Alternativa de <strong>fojas 647 a 653</strong> (reconocido en el Considerando 6 del AI N° 1089/2026) como el Recurso de Reposición y Apelación Directa en Efecto Devolutivo contra el <strong>Auto Interlocutorio N° 1089/2026</strong> y los oficios al SERECI y SEGIP dispuestos a foja 656 vuelta, exigimos que por Secretaría se dé cumplimiento material inmediato a lo ya ordenado expresamente por Su Autoridad en el <strong><em>«Al otrosí 1, como se pide por Secretaría»</em> del Auto Interlocutorio N° 1089/2026 (LTR foja 709)</strong>, entregándonos en el día tres (3) juegos de fotocopias legalizadas del <strong>Auto Interlocutorio N° 1069/2026 de 26/10/2026 (fojas 669–670)</strong> y actuados conexos para su presentación como prueba trasladada (Arts. 143 y 150 CPC) dentro de la demanda ordinaria de reivindicación y desalojo <strong>NUREJ 10208118</strong> del Juzgado 11° Civil, el <strong>NUREJ 10171640</strong>, el <strong>NUREJ 10171639</strong> y el Ministerio Público.</p>"
                    + nota_html,
                ),
            ],
            "petitorio": [
                "<strong>PRIMERO (APERSONAMIENTO Y ALTA EN SIREJ REACT).—</strong> Tenerme por apersonado en mi calidad acreditada de Adjudicatario Judicial (Asiento A-5) y Propietario Consolidado (Asiento A-10) bajo el patrocinio del <strong>Dr. Julio César Saavedra Gonzales (RPA N° 5571820JCSG)</strong>, ordenando a Secretaría vincular en el día dicho RPA en todos los módulos de <code>SIREJ React</code> del <strong>NUREJ 1070782</strong> y entregar el código <strong>Web-ID</strong>.",
                "<strong>SEGUNDO (ENTREGA INMEDIATA DE FOTOCOPIAS LEGALIZADAS YA CONCEDIDAS E INTANGIBILIDAD RECURSIVA).—</strong> Sin perjuicio del trámite regular del recurso de fojas 647–653 y de la alzada devolutiva contra el AI N° 1089/2026, instruir a Secretaría franquear y entregar en el día las <strong>fotocopias legalizadas del Auto Interlocutorio N° 1069/2026 (fojas 669–670) y actuados conexos</strong> ya autorizadas en el <em>Al otrosí 1</em> del AI N° 1089/2026.",
            ],
            "otrosies": [
                "<strong>OTROSÍ PRIMERO (DOMICILIO FÍSICO Y TELEMÁTICO OBLIGATORIO).—</strong> Señalo domicilio físico en <strong>Calle Colón N° 526, Planta Baja, Oficina N° 1</strong> / Condominio Bancario Casa N° 103, Sucre, y domicilio telemático principal en el <strong>Casillero SIREJ RPA N° 5571820JCSG</strong>, WhatsApp <strong>+591 69674560</strong> y <strong>+591 76123237</strong>, y Ciudadanía Digital <strong>C.I. N° 1115682 CH.</strong>",
                "<strong>OTROSÍ SEGUNDO (ANEXO CON VALIDACIÓN ÓPTICA QR).—</strong> Adjunto credencial profesional y certificados públicos verificables mediante código QR (Art. 78.I Ley N° 164 y Art. 148.III CPC).",
            ],
            "fecha_lit": fecha_lit,
            "con_marvin": False,
            "rol_tapia": "ADJUDICATARIO (A-5) Y PROPIETARIO CONSOLIDADO (100% A-10)",
        }

    if codigo == "10199786":
        return {
            "nurej_cintilla": "APERSONAMIENTO EXPRESO SIN CONVALIDAR Y ALTA EN SIREJ REACT (RPA 5571820JCSG) | NUREJ: 10199786",
            "box_titulo": "NUREJ: 10199786",
            "box_sub": "APERSONAMIENTO FORMAL EN EL JUZGADO 8° CIVIL SIN CONVALIDAR NULIDAD PROCESAL PREVIA, ACREDITACIÓN QR Y EXIGENCIA DE VINCULACIÓN INMEDIATA EN SIREJ REACT (RPA N° 5571820JCSG · WEB-ID · ARTS. 94.I, 95 Y 121 LEY N° 025)",
            "destinatario": "SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL (SUCRE — CHUQUISACA).—",
            "ficha_partes": (
                "<strong>REFERENCIA PATRIMONIAL CONEXA:</strong> Bloque Casa Pokonas — Matrícula Computarizada DD.RR. N° 1.01.1.99.0003004 (Calle Teresa Vda. de Kolle N° 162, Sucre).<br/>"
                "<strong>COMPARECIENTE:</strong> Dr. Ignacio Pastor Tapia Vargas (C.I. N° 1115682 CH.)."
            ),
            "suma": [
                "FORMALIZA APERSONAMIENTO EXPRESO BAJO PATROCINIO LETRADO (DR. JULIO CÉSAR SAAVEDRA GONZALES — MATRÍCULA RPA N° 5571820JCSG) SIN CONVALIDAR NULIDAD PROCESAL NI VULNERACIÓN DEFENSIVA PREVIA ALGUNA (ARTS. 24, 115.I-II Y 119.II CPE; ARTS. 69, 105.II, 106.I Y 148.III LEY N° 439; ART. 78.I LEY N° 164 Y SCP 0114/2025-S2).",
                "DENUNCIA RESTRICCIÓN DE ACCESO EN EL PORTAL OFICIAL SIREJ REACT (ID: -999 «USTED NO ESTÁ REGISTRADO COMO PATROCINANTE/PARTE DEL EXPEDIENTE») Y EXIGE CONMINATORIA EN EL DÍA A SECRETARÍA PARA VINCULAR LA MATRÍCULA RPA N° 5571820JCSG Y AL COMPARECIENTE EN LISTA DE PARTES, ACTUADOS, DOCUMENTOS EXTERNOS Y CASILLERO, MÁS ENTREGA DE WEB-ID Y FRANQUEO DE ACCESO ÍNTEGRO A OBRADOS (ARTS. 94.I, 95 Y 121 LEY N° 025).— OTROSÍES 1° AL 2°.",
            ],
            "exordio": (
                f"<p><strong>DR. IGNACIO PASTOR TAPIA VARGAS</strong>, mayor de edad, hábil por derecho, con C.I. N° <strong>1115682 CH.</strong>, Médico Cirujano Plástico (Mat. Prof. T-677), con domicilio real en Condominio Bancario Casa N° 103 (Zona Bajo Tucsupaya) y domicilio procesal en Calle Colón N° 526, Planta Baja, Oficina N° 1 de Sucre, compareciendo por derecho propio en resguardo de mis derechos civiles y registrales sobre la Matrícula DD.RR. N° <strong>1.01.1.99.0003004</strong> y <strong>sin convalidar nulidad procesal ni indefensión previa alguna (Art. 105.II y Art. 106.I de la Ley N° 439)</strong>, {exordio_consorcio}, dentro de la causa signada con el <strong>NUREJ: 10199786</strong>; ante Su Autoridad con el debido respeto me presento, expongo y solicito:</p>"
            ),
            "capitulos": [
                (
                    "I. APERSONAMIENTO EXPRESO BAJO RESERVA DE SANEAMIENTO PROCESAL Y OBLIGACIÓN DE HABILITACIÓN EN SIREJ REACT",
                    "<p><strong>1.1.</strong> Al amparo directo de los <strong>Artículos 14.IV, 24, 115.I-II, 119.II y 180.I de la Constitución Política del Estado</strong>; <strong>Artículos 29, 69, 72.IV, 82, 83, 100, 105.II, 106.I y 148.III de la Ley N° 439</strong>; <strong>Artículo 78.I de la Ley N° 164</strong>, <strong>D.S. N° 3525</strong>, <strong>Ley N° 1080</strong> y la <strong>Sentencia Constitucional Plurinacional 0114/2025-S2</strong>, formalizo apersonamiento expreso en el expediente <strong>NUREJ 10199786</strong> bajo el patrocinio profesional del <strong>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG)</strong>.</p>"
                    "<p><strong>1.2.</strong> Constatándose en fecha <strong>26 de noviembre de 2026</strong> en el portal oficial <code>SIREJ React</code> el mensaje restrictivo <code>id: -999</code> (<em>«Usted no esta registrado como (Patrocinante/Parte) del expediente, consulte con secretaria de juzgado»</em>), corresponde que Su Autoridad instruya a Secretaría cumplir en el día y dentro del plazo de veinticuatro (24) horas con su deber reglado en los <strong>Artículos 94 Parágrafo I, 95 y 121 de la Ley N° 025</strong>, vinculando a esta parte y a la matrícula <strong>RPA N° 5571820JCSG</strong> en <em>Lista de Partes, Actuados, Documentos Externos y Casillero</em>, entregando el código <strong>Web-ID</strong> y garantizando la exhibición física irrestricta del expediente en barandilla a nuestros apoderados con código QR.</p>"
                    + nota_html,
                ),
            ],
            "petitorio": [
                "<strong>PRIMERO (ADMISIÓN DE APERSONAMIENTO Y VALIDEZ QR).—</strong> Tenerme por legalmente apersonado sin convalidar nulidades previas, bajo el patrocinio del <strong>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG)</strong>, reconociendo plena eficacia probatoria a las credenciales e instrumentales con código QR adjuntas (Art. 78.I Ley N° 164 y Art. 148.III CPC).",
                "<strong>SEGUNDO (VINCULACIÓN EN EL DÍA EN SIREJ REACT Y ENTREGA DE WEB-ID).—</strong> Ordenar por Secretaría que en el día y dentro de las veinticuatro (24) horas (Art. 212.I CPC y Arts. 94.I, 95 y 121 Ley N° 025) se registre y vincule en <code>SIREJ React</code> al compareciente y a la matrícula <strong>RPA N° 5571820JCSG</strong> en todos los módulos del <strong>NUREJ 10199786</strong>, entregando simultáneamente la clave <strong>Web-ID</strong>.",
            ],
            "otrosies": [
                "<strong>OTROSÍ PRIMERO (DOMICILIO PROCESAL FÍSICO Y TELEMÁTICO OBLIGATORIO).—</strong> Señalo domicilio físico en <strong>Calle Colón N° 526, Planta Baja, Oficina N° 1</strong> / Condominio Bancario Casa N° 103, Sucre, y domicilio telemático principal en el <strong>Casillero SIREJ RPA N° 5571820JCSG</strong>, WhatsApp <strong>+591 69674560</strong> y <strong>+591 76123237</strong>, y Ciudadanía Digital <strong>C.I. N° 1115682 CH.</strong>",
                "<strong>OTROSÍ SEGUNDO (ACREDITACIÓN ÓPTICA QR).—</strong> Adjunto en anexo digital integrado credencial <code>RPA 5571820JCSG</code> e instrumentos públicos con validación QR en tres segundos.",
            ],
            "fecha_lit": fecha_lit,
            "con_marvin": False,
            "rol_tapia": "COMPARECIENTE EN DEFENSA MATERIAL",
        }

    if codigo == "10171639":
        return {
            "nurej_cintilla": "APERSONAMIENTO CONJUNTO, ALTA SIREJ Y RESGUARDO CDJ LOTE LA FLORIDA | NUREJ: 10171639",
            "box_titulo": "NUREJ: 10171639",
            "box_sub": "APERSONAMIENTO FORMAL CONJUNTO EN EL JUZGADO 13° CIVIL (LOTE LA FLORIDA — MATRÍCULA DD.RR. N° 1.01.1.99.0086067), EXIGENCIA DE ALTA EN SIREJ REACT (RPA 5571820JCSG · WEB-ID) Y RESGUARDO DE ALZADA ACUMULADA Y DEPÓSITOS JUDICIALES N° 0113670 Y 0113669",
            "destinatario": "SEÑORA JUEZA DEL JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 13 DE LA CAPITAL (SUCRE — CHUQUISACA).—",
            "ficha_partes": (
                "<strong>PROCESO:</strong> Ejecución Coactiva Civil de Sumas de Dinero (Lote Zona Bajo Aranjuez – La Florida, Matrícula DD.RR. N° 1.01.1.99.0086067).<br/>"
                "<strong>PARTE COACTIVANTE:</strong> Sucesión de Franklin Pascual Rojas Castellón († fallecido el 29/30-10-2025) y Miriam Holga Cabrera Verduguez Vda. de Rojas.<br/>"
                "<strong>COACTIVADO RECURRENTE Y APODERADO SEPREC:</strong> Dr. Ignacio Pastor Tapia Vargas (C.I. N° 1115682 CH.) y Lic. Marvin Gilmar Medrano Chamoso (Poder N° 186/2026 QR: <code>DF8UK6GZOG</code>)."
            ),
            "suma": [
                "RATIFICA Y FORMALIZA APERSONAMIENTO EXPRESO DEL COACTIVADO Y DEL APODERADO INSCRITO EN SEPREC (LIC. MARVIN GILMAR MEDRANO CHAMOSO, PODER N° 186/2026 QR: DF8UK6GZOG) BAJO PATROCINIO LETRADO MATRÍCULA RPA N° 5571820JCSG, SIN CONVALIDAR NULIDADES EN RECLUSIÓN ILEGÍTIMA NI AUSENCIA DE SUCESIÓN PROCESAL (ARTS. 24, 115.II Y 119.II CPE; ARTS. 31.I.1, 69, 106.I, 113.I Y 148.III LEY N° 439; ART. 78.I LEY N° 164 Y SCP 0114/2025-S2).",
                "DENUNCIA BLOQUEO INFORMÁTICO EN EL PORTAL OFICIAL SIREJ REACT (ID: -999 «USTED NO ESTÁ REGISTRADO COMO PATROCINANTE/PARTE DEL EXPEDIENTE») Y EXIGE VINCULAR EN EL DÍA LA MATRÍCULA RPA N° 5571820JCSG Y A LOS COMPARECIENTES EN LISTA DE PARTES, ACTUADOS, DOCUMENTOS EXTERNOS Y CASILLERO, MÁS ENTREGA DE WEB-ID (ARTS. 94.I, 95 Y 121 LEY N° 025).",
                "DEJA EXPRESAMENTE RESGUARDADOS LA APELACIÓN DIRECTA CONTRA EL AUTO DE 12/11/2026 ACUMULADA A LA DEL AUTO DE 29/10/2026 Y EL RESGUARDO SIN ENDOSO DE LOS CERTIFICADOS DE DEPÓSITO JUDICIAL N° 0113670 (BS. 77.363,20) Y N° 0113669 (BS. 13.090,80) CONFORME AL DECRETO REVOCATORIO DE 12/11/2026 (FOJA 869 REVERSO).— OTROSÍES 1° AL 2°.",
            ],
            "exordio": (
                f"<p><strong>DR. IGNACIO PASTOR TAPIA VARGAS</strong>, mayor de edad, hábil por derecho, con C.I. N° <strong>1115682 CH.</strong>, Médico Cirujano Plástico (Mat. Prof. T-677), domiciliado en Condominio Bancario Casa N° 103 (Bajo Tucsupaya), compareciendo en ejercicio de mi defensa material sobre el inmueble Lote Zona Bajo Aranjuez – La Florida (Matrícula DD.RR. N° <strong>1.01.1.99.0086067</strong>), conjuntamente con el Apoderado Legal inscrito en el SEPREC <strong>LIC. MARVIN GILMAR MEDRANO CHAMOSO</strong> (C.I. N° 12740296, <strong>Poder Especial N° 186/2026 QR: <code>DF8UK6GZOG</code></strong> ya cursante en obrados), {exordio_consorcio}, dentro del proceso coactivo <strong>NUREJ: 10171639</strong>; ante Su Autoridad con el mayor respeto y mesura forense exponemos y pedimos:</p>"
            ),
            "capitulos": [
                (
                    "I. APERSONAMIENTO CONJUNTO Y HABILITACIÓN OBLIGATORIA EN EL SISTEMA SIREJ REACT DENTRO DE LAS 24 HORAS (ARTS. 94.I, 95 Y 121 LEY N° 025)",
                    "<p><strong>1.1.</strong> Pese a actuar formalmente en obrados y contar con domicilio telemático admitido en el <em>Al Otrosí 1°</em> del decreto de 5 de noviembre de 2026, en fecha <strong>26 de noviembre de 2026</strong> el portal oficial <code>SIREJ React</code> arroja la restricción <code>id: -999</code> (<em>«Usted no esta registrado como (Patrocinante/Parte) del expediente»</em>) por omisión de registro informático de la matrícula <strong>RPA N° 5571820JCSG</strong> en el módulo <em>Lista de Partes</em>. En resguardo de la igualdad procesal y tutela judicial efectiva (Arts. 24, 115.II y 119.II CPE; Arts. 94.I, 95 y 121 Ley N° 025; SCP 0114/2025-S2), solicitamos ordenar en el día a Secretaría vincular al coactivado, al apoderado con QR y a la matrícula <strong>RPA N° 5571820JCSG</strong> en todos los módulos digitales del <strong>NUREJ 10171639</strong> y entregar la clave <strong>Web-ID</strong>.</p>",
                ),
                (
                    "II. RESERVA EXPRESA DE LA ALZADA EN TRÁMITE Y DEL RESGUARDO CONSERVATORIO DE LOS DEPÓSITOS JUDICIALES N° 0113670 Y N° 0113669 (FOJA 869 REVERSO)",
                    "<p><strong>2.1.</strong> El presente apersonamiento mantiene íntegramente firmes y vigentes: <strong>(a)</strong> nuestro Recurso de Apelación Directa en Ejecución de Sentencia contra el Auto Interlocutorio de 12 de noviembre de 2026 acumulado a la Apelación Alternativa contra el Auto de 29 de octubre de 2026 (con incorporación de las piezas recientes del NUREJ 10121458 y del Auto de Vista N° 131/2026 de 02/09/2026 que declaró ilegítimos los 22 días de reclusión sufridos del 12/02 al 05/03/2026 durante los cuales se ejecutó la subasta de 20/02/2026); <strong>(b)</strong> la vigencia del <strong>Decreto revocatorio de 12 de noviembre de 2026 (foja 869 reverso)</strong> que dejó sin efecto la orden de restitución de fojas 858, debiendo mantenerse sin endoso ni entrega los <strong>Certificados de Depósito Judicial N° 0113670 (Bs. 77.363,20) y N° 0113669 (Bs. 13.090,80)</strong> en tanto se sustancie la sucesión procesal obligatoria de Franklin Pascual Rojas Castellón († Art. 31.I.1 CPC y Art. 295 CC) y se respete el saldo de capital fijado por el <strong>Auto firme de 5 de noviembre de 2024 (USD 7.696,95)</strong>; y <strong>(c)</strong> el acatamiento del fuero civil con activación directa de la acción penal pública ante el Ministerio Público y entes reguladores conforme al <em>Considerando 4</em> y <em>Al Otrosí 7°</em> del Auto de 12/11/2026 y al Auto de Vista S.C.C. II N° 611/2026.</p>"
                    + nota_html,
                ),
            ],
            "petitorio": [
                "<strong>PRIMERO (APERSONAMIENTO CONJUNTO Y EFICACIA QR).—</strong> Tener por ratificado y formalizado el apersonamiento conjunto del coactivado <strong>Dr. Ignacio Pastor Tapia Vargas</strong> y del Apoderado SEPREC <strong>Lic. Marvin Gilmar Medrano Chamoso</strong> (Poder Especial N° 186/2026 QR: <code>DF8UK6GZOG</code>) bajo el patrocinio del <strong>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG)</strong>.",
                "<strong>SEGUNDO (HABILITACIÓN EN EL DÍA EN SIREJ REACT Y ENTREGA DE WEB-ID).—</strong> Ordenar a Secretaría registrar y vincular en el día y dentro de las veinticuatro (24) horas (Art. 212.I CPC y Arts. 94.I, 95 y 121 Ley N° 025) a los comparecientes y a la matrícula <strong>RPA N° 5571820JCSG</strong> en <em>Lista de Partes, Actuados, Documentos Externos y Casillero</em> del <strong>NUREJ 10171639</strong>, franqueando el código <strong>Web-ID</strong>.",
                "<strong>TERCERO (RESGUARDO DE ALZADA Y CUSTODIA DE LOS CDJ 0113670 Y 0113669).—</strong> Tener por expresamente resguardados los recursos de apelación en trámite y mantener bajo estricta custodia de Secretaría, sin endoso ni entrega, los <strong>Certificados de Depósito Judicial N° 0113670 y N° 0113669</strong> conforme al Decreto de 12 de noviembre de 2026 (foja 869 reverso).",
            ],
            "otrosies": [
                "<strong>OTROSÍ PRIMERO (DOMICILIO PROCESAL FÍSICO Y TELEMÁTICO ADMITIDO EN AUTOS).—</strong> Ratificamos domicilio físico en <strong>Calle Colón N° 526, Planta Baja, Oficina N° 1</strong> / Condominio Bancario Casa N° 103, Sucre, y domicilio telemático obligatorio en el <strong>Casillero SIREJ RPA N° 5571820JCSG</strong>, WhatsApp <strong>+591 69674560</strong> y <strong>+591 76123237</strong>, y Ciudadanía Digital <strong>C.I. N° 1115682 CH.</strong>",
                "<strong>OTROSÍ SEGUNDO (ANEXO CON VALIDACIÓN ÓPTICA QR).—</strong> Adjuntamos en anexo digital integrado credencial <code>RPA 5571820JCSG</code> e instrumentos públicos con validación QR en tres segundos.",
            ],
            "fecha_lit": fecha_lit,
            "con_marvin": True,
            "rol_tapia": "COACTIVADO RECURRENTE · MATRÍCULA 1.01.1.99.0086067",
        }

    return {
        "nurej_cintilla": "APERSONAMIENTO VÍCTIMA, QUERELLANTE Y ACTOR CIVIL — CREDIOFF F & M | ECOSISTEMA JUSTICIA LIBRE",
        "box_titulo": "MINISTERIO PÚBLICO — ECOSISTEMA JUSTICIA LIBRE (SUCRE)",
        "box_sub": "APERSONAMIENTO FORMAL, CONSTITUCIÓN SIMULTÁNEA EN VÍCTIMA DIRECTA, QUERELLANTE Y ACTOR CIVIL CONTRA «CREDIOFF F & M» (ART. 363 QUÁTER CP / LEY N° 393 ASFI; ARTS. 337, 346 BIS, 199, 203 Y 335 CP), HABILITACIÓN EN PORTAFOLIO DIGITAL JL Y SOLICITUD DE CERTIFICACIÓN ART. 400.II CPC",
        "destinatario": "SEÑOR FISCAL DEPARTAMENTAL DE CHUQUISACA / SEÑOR(A) FISCAL DE MATERIA DE LA UNIDAD DE ANÁLISIS Y DELITOS PATRIMONIALES, ECONÓMICOS Y FINANCIEROS (SUCRE).—",
        "ficha_partes": (
            "<strong>VÍCTIMA DIRECTA, QUERELLANTE Y ACTOR CIVIL:</strong> Dr. Ignacio Pastor Tapia Vargas (C.I. N° 1115682 CH.) y Apoderado SEPREC Lic. Marvin Gilmar Medrano Chamoso (Poder N° 186/2026 QR: <code>DF8UK6GZOG</code>), más intervención institucional obligatoria de la ASFI (Art. 492.I Ley N° 393).<br/>"
            "<strong>SINDICADOS / QUERELLADOS («CREDIOFF F & M»):</strong> Miriam Holga Cabrera Verduguez Vda. de Rojas (C.I. 1060339 CH. / NIT 703457033), Lic. Fernando Rodrigo Rojas Cabrera y coherederos convalidantes Juan Pablo Rojas Cabrera y Franz Orlando Rojas Cabrera."
        ),
        "suma": [
            "EN CUMPLIMIENTO DE LA HABILITACIÓN EXPRESA DE LA VÍA PENAL DISPUESTA POR LOS JUZGADOS CIVILES 8° Y 13° Y LAS SALAS CIVILES PRIMERA Y SEGUNDA DE CHUQUISACA (AUTO DE VISTA S.C.C. II N° 611/2026 DE 26/10/2026 Y AUTOS DE VISTA SCCI N° 482/2026 Y 487/2026), FORMALIZA APERSONAMIENTO Y CONSTITUCIÓN SIMULTÁNEA EN VÍCTIMA DIRECTA, QUERELLANTE Y ACTOR CIVIL BAJO PATROCINIO MATRÍCULA RPA N° 5571820JCSG Y HABILITACIÓN EN EL PORTAFOLIO DIGITAL JUSTICIA LIBRE (CIUDADANÍA DIGITAL C.I. N° 1115682 CH.).",
            "RATIFICA LOS DOS EJES TRONCALES DE ORDEN PÚBLICO ACREDITADOS CON PRUEBA PRECONSTITUIDA: (1) INTERMEDIACIÓN FINANCIERA SIN AUTORIZACIÓN O LICENCIA AGRAVADA DE «CREDIOFF F & M» (ART. 363 QUÁTER INC. A Y AGRAVANTE CP; ARTS. 486, 487, 488, 491, 492.I Y 494.I LEY N° 393, CONFESADA EN FACTURAS SIAT N° 6 Y N° 7 Y MEMORIAL DE 05/10/2026); Y (2) ESTELIONATO AGRAVADO, FALSEDAD IDEOLÓGICA, USO DE INSTRUMENTO FALSIFICADO Y ESTAFA PROCESAL (ARTS. 337, 346 BIS, 199, 203 Y 335 CP), CERTIFICADOS POR EL AUTO INTERLOCUTORIO N° 1069/2026 DE 26/10/2026 (FOJAS 669–670 DEL NUREJ 1070782).",
            "SOLICITA NOTIFICACIÓN INSTITUCIONAL A LA ASFI COMO VÍCTIMA DE ORDEN PÚBLICO (ART. 492.I LEY N° 393) Y EXPEDICIÓN EN EL DÍA DE CERTIFICACIÓN Y OFICIO FISCAL DIRECTO A LOS JUZGADOS CIVILES N° 8 (NUREJ 10171640) Y N° 13 (NUREJ 10171639) A EFECTOS DE LA SUSPENSIÓN COACTIVA POR PREJUDICIALIDAD PENAL (ART. 400.II CPC Y PÁGS. 4 Y 10 DEL AV S.C.C. II N° 611/2026).— OTROSÍES 1° AL 2°.",
        ],
        "exordio": (
            f"<p><strong>DR. IGNACIO PASTOR TAPIA VARGAS</strong>, mayor de edad, hábil por derecho, con C.I. N° <strong>1115682 CH.</strong>, Médico Cirujano Plástico (Mat. Prof. T-677), con domicilio real en Condominio Bancario Casa N° 103 (Bajo Tucsupaya) y domicilio procesal en Calle Colón N° 526, Planta Baja, Oficina N° 1 de Sucre, constituyéndome simultáneamente en <strong>Víctima Directa, Querellante y Actor Civil</strong> (Arts. 11, 36, 76, 78, 79 y 290 de la Ley N° 1970 modificada por Ley N° 1173), conjuntamente con el Apoderado SEPREC <strong>LIC. MARVIN GILMAR MEDRANO CHAMOSO</strong> (C.I. N° 12740296, <strong>Poder Especial N° 186/2026 QR: <code>DF8UK6GZOG</code></strong>), {exordio_consorcio}; ante el Ministerio Público con el mayor respeto comparecemos, exponemos y solicitamos:</p>"
        ),
        "capitulos": [
            (
                "I. APERSONAMIENTO EN EL ECOSISTEMA JUSTICIA LIBRE Y MANDATO JUDICIAL EJECUTORIADO QUE REMITE EL JUZGAMIENTO DE ESTOS ILÍCITOS AL MINISTERIO PÚBLICO",
                "<p><strong>1.1.</strong> Tanto el Juzgado Público Civil N° 8 (Auto N° 904/2026 de 18/09/2026, NUREJ 10171640) como el Juzgado Público Civil N° 13 (Autos de 06/07, 13/07, 08/10 y 12/11/2026, NUREJ 10171639), ratificados por la Sala Civil Primera (<strong>Autos de Vista SCCI N° 482/2026 y N° 487/2026 de 17 y 18/09/2026</strong>) y por la Sala Civil Segunda (<strong>Auto de Vista S.C.C. II N° 611/2026 de 26/10/2026, páginas 4 y 10</strong>), han determinado con autoridad judicial firme que la jurisdicción civil carece de competencia para calificar operaciones de banca clandestina, estelionato, falsedad ideológica, usura o defraudación tributaria, instruyendo expresamente que sea esta víctima quien promueva la persecución penal pública ante el Ministerio Público, la ASFI, la UIF y el SIN. Formalizamos, en consecuencia, apersonamiento pleno solicitando vincular en el <strong>Portafolio Digital del Ecosistema Justicia Libre</strong> la <strong>Ciudadanía Digital C.I. N° 1115682 CH.</strong> y al abogado patrocinante <strong>RPA N° 5571820JCSG</strong>.</p>",
            ),
            (
                "II. PRUEBA PÚBLICA PRECONSTITUIDA DE BANCA CLANDESTINA («CREDIOFF F & M») Y ESTELIONATO AGRAVADO (AUTO INTERLOCUTORIO N° 1069/2026) QUE ACTIVA EL ARTÍCULO 400.II DEL CPC",
                "<p><strong>2.1.</strong> Conforme a la Querella y Denuncia Penal de Orden Público y sus veinte (20) pruebas preconstituidas, se halla objetivamente acreditado: <strong>(i)</strong> que <strong>Miriam Holga Cabrera Verduguez Vda. de Rojas</strong> (C.I. 1060339 CH. / NIT 703457033) y su coautor liquidador <strong>Lic. Fernando Rodrigo Rojas Cabrera</strong> (convalidados por Juan Pablo y Franz Orlando Rojas Cabrera) operan en Plaza 25 de Mayo N° 25, Edificio Multicentro Céspedes, Oficina N° 204, la casa de préstamos no autorizada <strong>«CREDIOFF F & M»</strong>, emitiendo el 01/06/2026 las Facturas Digitales SIAT N° 6 (Bs. 74.648,70) y N° 7 (Bs. 45.337,60) por <em>«PAGO DE INTERES SOBRE PRESTAMO»</em> y confesando por escrito el 05/10/2026 en el Juzgado 13° Civil operar una <em>«empresa particular»</em> no regulada por la ASFI (<strong>Art. 363 quáter inc. a y agravante CP; Arts. 486.II, 488, 491, 492.I y 494.I Ley N° 393</strong>, en concurso con Defraudación Tributaria Art. 177 Ley N° 2492, Enriquecimiento Ilícito de Particulares Art. 28 Ley N° 004, Legitimación de Ganancias Ilícitas Art. 185 bis CP y Usura Agravada Arts. 360 y 361 CP); y <strong>(ii)</strong> que el 05/05/2023 hicieron insertar falsamente en la Cláusula Quinta del <strong>Testimonio EP N° 894/2023</strong> (Notaría N° 2) el gravamen sobre el 100% de Casa Pokonas (Matrícula N° 1.01.1.99.0003004, USD 405.000,00) invocando únicamente el <strong>Asiento A-5</strong> que solo amparaba <strong>1/3 en lo pro-indiviso</strong>, materialidad delictiva certificada por el <strong>Auto Interlocutorio N° 1069/2026 de 26/10/2026 (fojas 669–670 del NUREJ 1070782, Juzgado 8° Civil)</strong>, además del fraude procesal y remate en reclusión ilegítima (AV N° 131/2026) del Lote La Florida (Matrícula N° 1.01.1.99.0086067, USD 45.000,00) y el doble uso cruzado de ambas facturas el 19/06/2026 y 30/06/2026 (<strong>Arts. 337, 346 bis, 199, 203 y 335 CP</strong>).</p>"
                + nota_html,
            ),
        ],
        "petitorio": [
            "<strong>PRIMERO (APERSONAMIENTO Y HABILITACIÓN EN JUSTICIA LIBRE).—</strong> Tenernos por legalmente apersonados y constituidos en <strong>Víctima Directa, Querellante y Actor Civil</strong> bajo el patrocinio del <strong>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG)</strong>, habilitando de inmediato el acceso íntegro al cuaderno digital en el <strong>Ecosistema Justicia Libre</strong> mediante Ciudadanía Digital <strong>C.I. N° 1115682 CH.</strong> (Ley N° 1173 y Ley N° 1080).",
            "<strong>SEGUNDO (INTERVENCIÓN OBLIGATORIA DE LA ASFI, SIN Y UIF).—</strong> Disponer la notificación e intervención institucional de la <strong>Autoridad de Supervisión del Sistema Financiero (ASFI)</strong> como víctima de orden público y ejecutora de clausura e incautación documental en la Oficina N° 204 del Edificio Multicentro Céspedes (Arts. 488, 492.I y 494.I de la Ley N° 393), oficiando simultáneamente al SIN y a la UIF.",
            "<strong>TERCERO (CERTIFICACIÓN Y OFICIO FISCAL INMEDIATO A EFECTOS DEL ART. 400.II CPC).—</strong> En mérito a las páginas 4 y 10 del <strong>Auto de Vista S.C.C. II N° 611/2026 de 26/10/2026</strong> y al <strong>Auto Interlocutorio N° 1069/2026</strong>, expedir en el día <strong>Certificación Fiscal y Oficio Directo</strong> a los Juzgados Públicos Civiles N° 8 (<strong>NUREJ 10171640</strong>) y N° 13 (<strong>NUREJ 10171639</strong>) acreditando la apertura y procesamiento penal por Falsedad Ideológica (Art. 199 CP), Uso de Instrumento Falsificado (Art. 203 CP), Estelionato Agravado (Arts. 337 y 346 bis CP) y Banca Clandestina (Art. 363 quáter CP) sobre los Testimonios N° 894/2023 y N° 8/2023 para activar la suspensión forzosa del <strong>Artículo 400 Parágrafo II de la Ley N° 439</strong>.",
        ],
        "otrosies": [
            "<strong>OTROSÍ PRIMERO (BUZÓN DIGITAL JUSTICIA LIBRE Y DOMICILIO TELEMÁTICO).—</strong> Señalamos Buzón Digital en el Ecosistema Justicia Libre vinculado a Ciudadanía Digital <strong>C.I. N° 1115682 CH.</strong>, <strong>RPA N° 5571820JCSG</strong>, WhatsApp <strong>+591 69674560</strong> y <strong>+591 76123237</strong>, y domicilio procesal físico en <strong>Calle Colón N° 526, Planta Baja, Oficina N° 1</strong>, Sucre.",
            "<strong>OTROSÍ SEGUNDO (ACREDITACIÓN CRIPTOGRÁFICA QR).—</strong> Adjuntamos en anexo digital integrado credenciales e instrumentos públicos con validación óptica QR en tres segundos (Art. 78.I Ley N° 164).",
        ],
        "fecha_lit": fecha_lit,
        "con_marvin": True,
        "rol_tapia": "VÍCTIMA DIRECTA, QUERELLANTE Y ACTOR CIVIL",
    }


def construir_html_a4(datos: dict, firmado: bool) -> str:
    sig_m = SIG_DIR / "clean_marvin_rubrica.png"
    sig_t = SIG_DIR / "clean_tapia_firma_huella_26nov.png"
    if not sig_t.exists():
        sig_t = SIG_DIR / "clean_tapia_firma_huella.png"
    sig_a = SIG_DIR / "clean_saavedra_sello_huella_26nov.png"
    if not sig_a.exists():
        sig_a = SIG_DIR / "clean_abogado_saavedra_sello.png"

    im_m = f'<img class="sig-img" src="file://{sig_m}" />' if (firmado and sig_m.exists()) else ""
    im_t = f'<img class="sig-img" src="file://{sig_t}" />' if (firmado and sig_t.exists()) else ""
    im_a = f'<img class="sig-img" src="file://{sig_a}" />' if (firmado and sig_a.exists()) else ""

    if datos["con_marvin"]:
        firmas_html = f"""
        <table class="firmas-grid">
          <tr>
            <td style="width:34%;">
              <div class="sig-space">{im_t}</div>
              <div class="sig-line"></div>
              <strong>DR. IGNACIO PASTOR TAPIA VARGAS</strong><br/>
              C.I. N° 1115682 CH. · Mat. Prof. T-677<br/>
              <strong>{datos["rol_tapia"]}</strong>
            </td>
            <td style="width:33%;">
              <div class="sig-space">{im_m}</div>
              <div class="sig-line"></div>
              <strong>LIC. MARVIN GILMAR MEDRANO CHAMOSO</strong><br/>
              C.I. N° 12740296 · APODERADO SEPREC<br/>
              <strong>PODER N° 186/2026 (QR: DF8UK6GZOG)</strong>
            </td>
            <td style="width:33%;">
              <div class="sig-space">{im_a}</div>
              <div class="sig-line"></div>
              <strong>DR. JULIO CÉSAR SAAVEDRA GONZALES</strong><br/>
              ABOGADO PATROCINANTE<br/>
              <strong>MATRÍCULA RPA N° 5571820JCSG — ICACH N° 4582</strong>
            </td>
          </tr>
        </table>
        """
    else:
        firmas_html = f"""
        <table class="firmas-grid">
          <tr>
            <td style="width:50%;">
              <div class="sig-space">{im_t}</div>
              <div class="sig-line"></div>
              <strong>DR. IGNACIO PASTOR TAPIA VARGAS</strong><br/>
              C.I. N° 1115682 CH. · Mat. Prof. T-677<br/>
              <strong>{datos["rol_tapia"]}</strong>
            </td>
            <td style="width:50%;">
              <div class="sig-space">{im_a}</div>
              <div class="sig-line"></div>
              <strong>DR. JULIO CÉSAR SAAVEDRA GONZALES</strong><br/>
              ABOGADO PATROCINANTE<br/>
              <strong>MATRÍCULA RPA N° 5571820JCSG — ICACH N° 4582</strong>
            </td>
          </tr>
        </table>
        """

    suma_li = "\n".join(f"<li>{item}</li>" for item in datos["suma"])
    caps_html = "\n".join(
        f'<div class="chap">{titulo}</div>\n{cuerpo}'
        for titulo, cuerpo in datos["capitulos"]
    )
    pet_html = "\n".join(f"<p>{p}</p>" for p in datos["petitorio"])
    otr_html = "\n".join(f"<p>{o}</p>" for o in datos["otrosies"])
    cintilla = datos["nurej_cintilla"].replace('"', "'")

    return f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8" />
<style>
  @page {{
    size: 210mm 297mm;
    margin-top: 46mm;
    margin-bottom: 30mm;
    margin-left: 30mm;
    margin-right: 30mm;
    @top-center {{
      content: "{cintilla}";
      font-family: "Times New Roman", Times, Georgia, serif;
      font-size: 8.4pt;
      font-weight: bold;
      color: #111111;
      vertical-align: bottom;
      border-bottom: 0.7pt solid #555555;
      padding-bottom: 3pt;
      margin-bottom: 4mm;
      width: 100%;
    }}
    @bottom-center {{
      content: counter(page);
      font-family: "Times New Roman", Times, Georgia, serif;
      font-size: 11.5pt;
      color: #000000;
      vertical-align: top;
      border-top: 0.6pt solid #777777;
      padding-top: 2.5mm;
      width: 100%;
    }}
  }}
  @page :first {{
    margin-top: 50mm;
    margin-bottom: 30mm;
    margin-left: 30mm;
    margin-right: 30mm;
    @top-center {{ content: none; }}
  }}
  * {{ box-sizing: border-box; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
  body {{
    margin: 0;
    padding: 0;
    font-family: "Times New Roman", Times, Georgia, serif;
    font-size: 12.5pt;
    line-height: 1.37;
    color: #000000;
    background: #FFFFFF;
    text-align: justify;
  }}
  .nurej-box {{
    border: 1.6pt solid #000000;
    background: #EFEFEF;
    padding: 6pt 9pt;
    text-align: center;
    margin-bottom: 7pt;
    break-inside: avoid;
  }}
  .nurej-title {{ font-size: 13pt; font-weight: bold; text-transform: uppercase; }}
  .nurej-sub {{ font-size: 9.6pt; font-weight: bold; margin-top: 2pt; line-height: 1.22; }}
  .ficha-box {{
    border: 0.9pt solid #333333;
    background: #F8F8F8;
    padding: 5pt 8pt;
    font-size: 10.6pt;
    line-height: 1.26;
    margin-bottom: 7pt;
  }}
  .dest {{
    font-size: 12.5pt;
    font-weight: bold;
    text-transform: uppercase;
    text-align: left;
    margin: 7pt 0;
  }}
  .suma-box {{
    border: 1.3pt solid #000000;
    border-left: 4.5pt solid #000000;
    background: #F2F2F2;
    padding: 6pt 9pt;
    margin: 7pt 0 9pt 0;
    font-size: 10.8pt;
    font-weight: bold;
    line-height: 1.25;
  }}
  .suma-box ol {{ margin: 4pt 0 0 18pt; padding: 0; }}
  .suma-box li {{ margin-bottom: 3.5pt; }}
  .chap {{
    background: #DFDFDF;
    border: 1pt solid #000000;
    border-left: 4pt solid #000000;
    padding: 4.5pt 8pt;
    margin: 9pt 0 5pt 0;
    font-size: 11.3pt;
    font-weight: bold;
    text-transform: uppercase;
    text-align: left;
    break-inside: avoid;
    break-after: avoid;
  }}
  p {{ margin: 0 0 6.5pt 0; }}
  code {{ font-family: "Courier New", Courier, monospace; font-size: 11pt; font-weight: bold; }}
  .firmas-wrap {{ margin-top: 10pt; break-inside: avoid; }}
  .firmas-grid {{ width: 100%; border-collapse: collapse; margin-top: 4pt; }}
  .firmas-grid td {{ vertical-align: bottom; text-align: center; padding: 3pt; font-size: 9.1pt; line-height: 1.18; }}
  .sig-space {{ height: 24mm; display: flex; align-items: flex-end; justify-content: center; }}
  .sig-img {{ max-height: 23mm; max-width: 52mm; filter: grayscale(100%) contrast(125%); }}
  .sig-line {{ border-top: 0.9pt solid #000000; width: 92%; margin: 2pt auto 4pt auto; }}
</style>
</head>
<body>

<div class="nurej-box">
  <div class="nurej-title">{datos["box_titulo"]}</div>
  <div class="nurej-sub">{datos["box_sub"]}</div>
</div>

<div class="ficha-box">{datos["ficha_partes"]}</div>

<div class="dest">{datos["destinatario"]}</div>

<div class="suma-box">
  SUMA SIMÉTRICA NUMERADA (ART. 69 DE LA LEY N° 439):
  <ol>{suma_li}</ol>
</div>

{datos["exordio"]}

{caps_html}

<div class="chap">POR TANTO: PETITORIO SIMÉTRICO Y EXIGENCIA DE RESOLUCIÓN MOTIVADA (ARTS. 210 Y 211 CPC)</div>
<p>En mérito a los fundamentos fácticos, registrales y constitucionales expuestos, solicitamos respetuosamente:</p>
{pet_html}

<div class="chap">OTROSÍES</div>
{otr_html}

<p style="text-align:right; font-weight:bold; margin-top:6pt;">Será Estricta Justicia. &nbsp;&nbsp; {datos["fecha_lit"]}</p>

<div class="firmas-wrap">
  {firmas_html}
</div>

</body>
</html>
"""


def render_html_a_pdf_a4(html_str: str, out_pdf: Path, slug: str) -> Path:
    SCRATCH_RENDER.mkdir(parents=True, exist_ok=True)
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    html_file = SCRATCH_RENDER / f"{slug}.html"
    html_file.write_text(html_str, encoding="utf-8")
    prof_dir = SCRATCH_RENDER / f"prof_{slug}"
    prof_dir.mkdir(parents=True, exist_ok=True)
    subprocess.run(
        [
            CHROME_BIN,
            "--headless=new",
            "--disable-gpu",
            f"--user-data-dir={prof_dir}",
            "--no-pdf-header-footer",
            f"--print-to-pdf={out_pdf}",
            f"file://{html_file.resolve()}",
        ],
        check=True,
    )
    return out_pdf


def anexar_qr_gris_compacto(writer: PdfWriter, anexo_pdf: Path, etiqueta_pie: str):
    if not anexo_pdf.is_file():
        return
    doc = pdfium.PdfDocument(str(anexo_pdf))
    for idx in range(len(doc)):
        gray = doc[idx].render(scale=1.18).to_pil().convert("L")
        gray = ImageOps.autocontrast(gray, cutoff=0.5)
        jb = io.BytesIO()
        gray.save(jb, format="JPEG", quality=54, optimize=True)
        jb.seek(0)

        pb = io.BytesIO()
        c = rl_canvas.Canvas(pb, pagesize=A4)
        w, h = A4
        iw, ih = gray.size
        mw, mh = w - 6.0 * cm, h - 6.0 * cm
        r = min(mw / iw, mh / ih)
        dw, dh = iw * r, ih * r
        c.drawInlineImage(Image.open(jb), (w - dw) / 2.0, (h - dh) / 2.0, width=dw, height=dh)
        c.setFont("Times-Roman", 8.5)
        c.setFillColorRGB(0.15, 0.15, 0.15)
        c.drawCentredString(
            w / 2.0,
            1.6 * cm,
            f"ANEXO CRIPTOGRÁFICO QR VERIFICABLE EN LÍNEA (ART. 78.I LEY 164) · {etiqueta_pie} — Anexo {idx + 1}",
        )
        c.showPage()
        c.save()
        pb.seek(0)
        writer.add_page(PdfReader(pb).pages[0])
    doc.close()


def limpiar_etiquetas(html_frag: str) -> str:
    import re
    t = re.sub(r"<br\s*/?>", "\n", html_frag)
    t = re.sub(r"<[^>]+>", "", t)
    return html.unescape(t).strip()


def exportar_docx_a4(datos: dict, docx_path: Path):
    doc = Document()
    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Cm(5.0)
        sec.bottom_margin = Cm(3.0)
        sec.left_margin = Cm(3.0)
        sec.right_margin = Cm(3.0)

    est = doc.styles["Normal"]
    est.font.name = "Times New Roman"
    est.font.size = Pt(12.5)

    p_tit = doc.add_paragraph()
    p_tit.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_tit = p_tit.add_run(f"{datos['box_titulo']}\n{datos['box_sub']}")
    r_tit.bold = True

    p_ficha = doc.add_paragraph(limpiar_etiquetas(datos["ficha_partes"]))
    p_ficha.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    p_dest = doc.add_paragraph()
    r_dest = p_dest.add_run(datos["destinatario"])
    r_dest.bold = True

    p_suma_h = doc.add_paragraph()
    p_suma_h.add_run("SUMA SIMÉTRICA NUMERADA (ART. 69 DE LA LEY N° 439):").bold = True
    for i, item in enumerate(datos["suma"], start=1):
        ps = doc.add_paragraph(f"{i}. {limpiar_etiquetas(item)}")
        ps.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    pe = doc.add_paragraph(limpiar_etiquetas(datos["exordio"]))
    pe.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    for cap_t, cap_b in datos["capitulos"]:
        pc = doc.add_paragraph()
        pc.add_run(cap_t).bold = True
        for sub_p in cap_b.split("</p>"):
            limp = limpiar_etiquetas(sub_p)
            if limp:
                pp = doc.add_paragraph(limp)
                pp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    pp_h = doc.add_paragraph()
    pp_h.add_run("POR TANTO: PETITORIO SIMÉTRICO").bold = True
    for pet in datos["petitorio"]:
        pp = doc.add_paragraph(limpiar_etiquetas(pet))
        pp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    po_h = doc.add_paragraph()
    po_h.add_run("OTROSÍES").bold = True
    for otr in datos["otrosies"]:
        po = doc.add_paragraph(limpiar_etiquetas(otr))
        po.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    pf = doc.add_paragraph(f"Será Estricta Justicia.   {datos['fecha_lit']}")
    pf.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    docx_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(docx_path))


def compilar_frente(codigo: str, nota_ingesta: str = "") -> dict:
    datos = obtener_datos_memorial(codigo, nota_ingesta)

    # 1. PDF A4 limpio (sin firmas estampadas) para impresión y firma azul en Carpeta Roja + 01_POR_FIRMAR + 02_SALIDAS
    pdf_roja = CARPETA_ROJA / NOMBRES_CARPETA_ROJA[codigo]
    html_limpio = construir_html_a4(datos, firmado=False)
    render_html_a_pdf_a4(html_limpio, pdf_roja, f"limpio_{codigo}")

    pdf_por_firmar = DIR_POR_FIRMAR / f"APERSONAMIENTO_A4_{codigo}_26_NOV_2026.pdf"
    pdf_salida_local = DIR_SALIDAS / NOMBRES_CARPETA_ROJA[codigo]
    shutil.copy2(pdf_roja, pdf_por_firmar)
    shutil.copy2(pdf_roja, pdf_salida_local)

    # 2. PDF A4 firmado con firmas escaneadas + Anexo QR compacto (< 3 MB) listo para SIREJ React / Justicia Libre
    cuerpo_firmado = SCRATCH_RENDER / f"cuerpo_firmado_{codigo}.pdf"
    html_firmado = construir_html_a4(datos, firmado=True)
    render_html_a_pdf_a4(html_firmado, cuerpo_firmado, f"firmado_{codigo}")

    writer = PdfWriter()
    for pg in PdfReader(str(cuerpo_firmado)).pages:
        writer.add_page(pg)
    anexar_qr_gris_compacto(writer, ANEXO_CIVIL_QR, codigo)

    pdf_firmado_sirej = DIR_FIRMADOS_LOTE / NOMBRES_FIRMADOS_SIREJ[codigo]
    with open(pdf_firmado_sirej, "wb") as fh:
        writer.write(fh)

    # 3. DOCX A4 editable
    docx_salida = DIR_SALIDAS / NOMBRES_CARPETA_ROJA[codigo].replace(".pdf", ".docx")
    exportar_docx_a4(datos, docx_salida)

    pags_roja = len(PdfReader(str(pdf_roja)).pages)
    pags_firmado = len(PdfReader(str(pdf_firmado_sirej)).pages)
    mb_firmado = pdf_firmado_sirej.stat().st_size / (1024 * 1024)

    return {
        "codigo": codigo,
        "pdf_carpeta_roja": pdf_roja,
        "pdf_firmado_sirej": pdf_firmado_sirej,
        "docx_editable": docx_salida,
        "pags_limpio": pags_roja,
        "pags_firmado": pags_firmado,
        "mb_firmado": round(mb_firmado, 2),
    }


def main():
    ap = argparse.ArgumentParser(description="Motor Forense A4 Casa Pokonas / Desalojo Juzgado 11° / Lote La Florida / CREDIOFF")
    ap.add_argument("--tablero", action="store_true", help="Muestra el tablero actualizado de los 6 frentes")
    ap.add_argument(
        "--generar",
        choices=[*ORDEN_CODIGOS, "TODOS"],
        help="Compila en A4 + DOCX el frente indicado o TODOS los 6 frentes",
    )
    args = ap.parse_args()

    conn = inicializar_pokonas()
    nota_ingesta = leer_ingesta_local()

    if args.generar:
        objetivos = list(ORDEN_CODIGOS) if args.generar == "TODOS" else [args.generar]
        for cod in objetivos:
            res = compilar_frente(cod, nota_ingesta)
            conn.execute(
                "UPDATE franklin_frentes SET ultimo_archivo=?, actualizado_en=? WHERE codigo=?",
                (res["pdf_carpeta_roja"].name, datetime.now(ZONA_BO).strftime("%Y-%m-%d %H:%M"), cod),
            )
            conn.commit()
            print(
                f"[OK A4 {cod:<10}] Carpeta Roja ({res['pags_limpio']} págs.): {res['pdf_carpeta_roja'].name} | "
                f"Firmado SIREJ ({res['pags_firmado']} págs., {res['mb_firmado']:.2f} MB): {res['pdf_firmado_sirej'].name}"
            )

    if args.tablero or not args.generar:
        filas = conn.execute(
            "SELECT codigo, tipo_frente, motivo_sin_sirej, ultimo_archivo FROM franklin_frentes"
        ).fetchall()
        print("\n" + "=" * 124)
        print("ECOSISTEMA CASA POKONAS (1.01.1.99.0003004), DESALOJO J11° (10208118), LA FLORIDA J13° Y PENAL CREDIOFF — A4 FORENSE")
        print("-" * 124)
        for cod, tf, mot, ult in filas:
            print(f"[{cod:<10}] {tf:<34} | Estado SIREJ: {mot:<36} | Salida: {ult or 'Pendiente'}")
        print("=" * 124 + "\n")

    conn.close()


if __name__ == "__main__":
    main()
