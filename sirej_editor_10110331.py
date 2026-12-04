#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
AUTOMATIZADOR DEL EDITOR DE SIREJ WEB + GENERADOR OFICIO + PAQUETE WHATSAPP
Caso prioritario: NUREJ 10110331 (Causa 30/21 - Juzgado 4to del Trabajo Sucre)
Impugnación en doble vía (sin reposición) contra el Auto en Blanco S/N de 27/11/2026.
"""

import argparse
import base64
import csv
import hashlib
import random
import shutil
import subprocess
import sys
import time
from datetime import datetime
from io import BytesIO
from pathlib import Path

from playwright.sync_api import sync_playwright
from pypdf import PdfReader, PdfWriter
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas
from reportlab.platypus import HRFlowable, Paragraph, SimpleDocTemplate, Spacer

CDP_URL = "http://127.0.0.1:9222"
NUREJ_OBJETIVO = "10110331"
ETIQUETA_OBJETIVO = "Marcela_Lab4_Auto27Nov2026"

BASE = Path.home() / "CONSORCIO_SIREJ_MASTER"
DIR_ANEXOS = BASE / "00_ANEXOS_QR"
DIR_ANEXOS_10110331 = DIR_ANEXOS / NUREJ_OBJETIVO
DIR_POR_FIRMAR = BASE / "01_POR_FIRMAR"
DIR_FIRMADOS = BASE / "02_FIRMADOS_LISTOS"
DIR_CARGOS = BASE / "03_CARGOS_ENVIADOS"
DIR_ACTUALIZADOS = BASE / "04_EXPEDIENTES_ACTUALIZADOS"
DIR_WHATSAPP = BASE / f"05_PAQUETE_WHATSAPP_{NUREJ_OBJETIVO}"

OFICIO_BO = (612.0, 936.0)  # Hoja Oficio Boliviano: 21.59 x 33.02 cm

SUMA_CORTA_SIREJ = (
    "1. INTERPONE APELACION DIRECTA EN EJECUCION (ART. 206 CPT Y ART. 262.1 CPC) CONTRA AUTO S/N DE 27/11/2026.- "
    "2. INCIDENTE AUTONOMO DE NULIDAD POR ALLANAMIENTO SIN LEY, DIRECCION INEXISTENTE (COLON 2056) Y AUTO EN BLANCO.- "
    "3. OPOSICION EJECUTIVA POR INEJECUTABILIDAD SOCIETARIA (ART. 400.II CPC Y ART. 195 C.COM.) Y RECOJO DE MANDAMIENTO.-"
)

PROCESOS = [
    ("10110331", "LABORAL_SRL", "SEÑORA JUEZ DE PARTIDO CUARTO DEL TRABAJO Y SEGURIDAD SOCIAL DE LA CAPITAL", "Marcela_Lab4"),
    ("10147359", "CIVIL", "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 7 DE LA CAPITAL", "Ganadero_J7"),
    ("10137920", "CIVIL", "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 14 DE LA CAPITAL", "BISA_J14"),
    ("10137921", "CIVIL", "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 11 DE LA CAPITAL", "BISA_J11"),
    ("10172582", "CIVIL", "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 14 DE LA CAPITAL", "Lisandro_J14"),
    ("10171640", "CIVIL", "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL", "Rojas_J8"),
    ("10171639", "CIVIL", "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 13 DE LA CAPITAL", "Rojas_J13"),
    ("10208118", "CIVIL", "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 11 DE LA CAPITAL", "Desalojo_J11"),
    ("10121458", "CIVIL", "SEÑOR JUEZ PÚBLICO DE FAMILIA N° 3 DE LA CAPITAL", "Palacios_Fam3"),
    ("10169733", "LABORAL_SRL", "SEÑORA JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL", "Sarah_Lab3"),
    ("10172236", "LABORAL_SRL", "SEÑORA JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL", "Pedro_Lab3"),
    ("10140091", "LABORAL_SRL", "SEÑORA JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL", "CNS1_Lab3"),
    ("10156331", "LABORAL_SRL", "SEÑORA JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL", "CNS2_Lab3"),
    ("10209417", "LABORAL_SRL", "SEÑORA JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL", "Carla_Lab3"),
    ("10170321", "LABORAL_SRL", "SEÑORA JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL", "Yovana_Lab3"),
    ("10170325", "LABORAL_SRL", "SEÑORA JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL", "Blanca_Lab3"),
    ("10215137", "DISCIPLINARIO", "SEÑOR JUEZ DISCIPLINARIO N° 2 DEL CONSEJO DE LA MAGISTRATURA", "Magis_J7_TD40"),
    ("10214583", "DISCIPLINARIO", "SALA DISCIPLINARIA DEL CONSEJO DE LA MAGISTRATURA", "SalaDisc_45"),
    ("10215025", "DISCIPLINARIO", "JUZGADO DISCIPLINARIO COMPETENTE DEL CONSEJO DE LA MAGISTRATURA", "Magis_J3_TD39"),
    ("10212822", "DISCIPLINARIO", "JUZGADO DISCIPLINARIO COMPETENTE DEL CONSEJO DE LA MAGISTRATURA", "Magis_J3_Conexo"),
]


def inicializar_directorios():
    for d in [DIR_ANEXOS, DIR_ANEXOS_10110331, DIR_POR_FIRMAR, DIR_FIRMADOS, DIR_CARGOS, DIR_ACTUALIZADOS, DIR_WHATSAPP]:
        d.mkdir(parents=True, exist_ok=True)


def sha256_archivo(ruta: Path) -> str:
    h = hashlib.sha256()
    with open(ruta, "rb") as f:
        for bloque in iter(lambda: f.read(8192), b""):
            h.update(bloque)
    return h.hexdigest()


def bloques_memorial_10110331() -> list[str]:
    """Devuelve los párrafos limpios (compatibles con ReportLab y HTML del editor SIREJ Web)."""
    return [
        "<b>SEÑORA JUEZ DE PARTIDO CUARTO DEL TRABAJO Y SEGURIDAD SOCIAL, ADMINISTRATIVO, COACTIVO FISCAL Y TRIBUTARIO DE LA CAPITAL (SUCRE - CHUQUISACA).-</b>",
        "<b>REGISTRO:</b> NUREJ N° 10110331 | CAUSA N° 30/21 (CUERPO 8VO).<br/>"
        "<b>PROCESO:</b> Social Ordinario sobre supuesto Pago de Beneficios Sociales (En Ejecución).<br/>"
        "<b>DEMANDANTE:</b> Marcela Ivonne Vargas Vargas.<br/>"
        "<b>ENTE EN CARÁTULA:</b> \"Clínica Vaser Lipo Center\" (Rótulo sin tipo societario ni NIT).<br/>"
        "<b>REFERENCIA PROCESAL:</b> Impugnación en doble vía autónoma (sin reposición) contra el Auto en Blanco S/N (\"Auto N°: /2026\") de fecha 27 de noviembre de 2026.",
        "<b>SUMA:</b><br/>"
        "<b>1. INTERPONE RECURSO DE APELACIÓN DIRECTA EN EJECUCIÓN DE SENTENCIA (ART. 206 DEL C.P.T., ARTS. 256, 260.II Y 262 NUM. 1 DE LA LEY N° 439 POR SUPLETORIEDAD DEL ART. 252 DEL C.P.T., ART. 180.II DE LA C.P.E. Y SCP 0281/2013) CONTRA EL AUTO EN BLANCO S/N DE 27 DE NOVIEMBRE DE 2026, SOLICITANDO EFECTO SUSPENSIVO CONSTITUCIONAL O ACUMULACIÓN A LAS ALZADAS CON RECAUDOS YA PAGADOS EL 12 DE NOVIEMBRE DE 2026.-</b><br/>"
        "<b>2. PLANTEA INCIDENTE AUTÓNOMO DE NULIDAD CONSTITUCIONAL Y PROCESAL POR ORDEN DE ALLANAMIENTO SIN LEY HABILITANTE, DIRECCIÓN INEXISTENTE (\"CALLE COLÓN N° 2056\") Y EMISIÓN DE AUTO EN BLANCO SIN REGISTRO EN LIBRO DE TOMAS DE RAZÓN (ARTS. 25.I, 109.II, 115.II Y 122 DE LA C.P.E.; ARTS. 17.I, 94.I Y 95 DE LA LEY N° 025; ARTS. 105 Y 106.I DE LA LEY N° 439).-</b><br/>"
        "<b>3. FORMALIZA OPOSICIÓN EJECUTIVA POR INEJECUTABILIDAD SOCIETARIA E IMPOSIBILIDAD MATERIAL (ART. 400.II DE LA LEY N° 439; ARTS. 125, 133, 161 Y 195 DEL CÓDIGO DE COMERCIO; LEY N° 1398; AUTO DE VISTA N° 131/2026 Y SCP 0140/2019-S2), SOLICITANDO MEDIDA PRECAUTORIA DE NO INNOVAR SIN CONTRACAUTELA REAL Y RECOJO DE MANDAMIENTO (ART. 100 DEL C.P.T.), EXIGIENDO AUTO INTERLOCUTORIO MOTIVADO (ARTS. 210 Y 211 DE LA LEY N° 439).-</b><br/>"
        "<b>OTROSÍES.-</b> Su contenido.-",
        "<b>I. EXORDIO, COMPARECENCIA DIFERENCIADA Y RESGUARDO DE VELO SOCIETARIO.-</b>",
        "<b>IGNACIO PASTOR TAPIA VARGAS</b>, ciudadano boliviano, mayor de edad, hábil por derecho, Médico Cirujano Plástico, con C.I. N° 1115682 CH., domiciliado en Condominio Bancario Casa N° 103, Zona Bajo Tucsupaya de Sucre, compareciendo estrictamente como persona natural y socio cuotista no administrador (cesado irrevocablemente en la representación legal desde abril de 2019 según registro público del SEPREC), bajo reserva expresa del velo societario del Artículo 195 del Código de Comercio, sin asumir legitimación pasiva personal ni convalidar la inexistente razón social de carátula; con el patrocinio profesional del <b>Dr. Julio César Saavedra Gonzales (RPA N° 5571820JCSG)</b> y auxilio del Consorcio Legal Eleusis &amp; Panacea, dejando constancia de que la única persona jurídica real que opera el centro médico de Calle Colón N° 526 es <b>VASER LIPO CENTER S.R.L.</b> (Matrícula SEPREC y NIT N° 183728027), representada exclusivamente por el Lic. <b>MARVIN GILMAR MEDRANO CHAMOSO</b> (C.I. N° 12740296, Poder N° 224/2026 QR SINPLU F37moRvsfJC2 y Certificado SEPREC N° 1176350/2026 QR GX5X12Y891); ante su autoridad con respeto expongo y pido:",
        "<b>II. RELACIÓN CRONOLÓGICA DE HECHOS VERIFICABLES EN EL CUERPO 8VO.-</b>",
        "<b>1. Ejecución prematura del Mandamiento N° 32/2026 en pleno plazo recursivo y con recaudos ya pagados:</b> Notificado el 11 de noviembre de 2026 a hrs. 17:49 con el Auto sin número de 10 de noviembre de 2026, el 12 de noviembre de 2026 cumplí en término hábil con el pago de recaudos de ley para las alzadas acumuladas (sumados a los Timbres Electrónicos N° 17740213 y N° 17935763 de foja 978 y copias de fojas 1313 a 1315) e interpuse apelación directa y oposición ejecutiva. Sin embargo, el Auto hoy impugnado confiesa documentalmente que el Sgto. 2° Sergio Cuéllar Téllez ya ejecutaba el Mandamiento de Apremio N° 32/2026 los días 12, 13 y 16 de noviembre de 2026 (foja 1462 vuelta), cuando aún corría el plazo de tres días hábiles para impugnar.",
        "<b>2. Desmentido policial al memorial adverso de 17 de noviembre de 2026:</b> El 18 de noviembre de 2026 a hrs. 08:30 (pasado a despacho el 20 de noviembre), los abogados Edwin Tárraga Gutiérrez y Humberto Cueto presentaron memorial sin firma de la actora, citando un inexistente \"C.P.L.\" y afirmando falsamente que las instalaciones de la clínica serían mi domicilio particular y que \"se presume que estaría dentro y no quiere abrir\". No obstante, las tres representaciones oficiales del Sgto. 2° Sergio Cuéllar Téllez de 12, 13 y 16 de noviembre de 2026 (foja 1462 vuelta), transcritas en el propio Auto, desmienten tal extremo: el efectivo policial jamás informó que mi persona estuviera dentro ni que rehusara abrir, sino únicamente que en la Clínica Vaser Lipo Center \"no fue habido el obligado\", hecho obvio porque no resido en ese centro quirúrgico ni ejerzo la administración legal de VASER LIPO CENTER S.R.L.",
        "<b>3. Auto en Blanco de 27 de noviembre de 2026 sin ley habilitante y con dirección falsa (\"Calle Colón N° 2056\"):</b> En fecha 27 de noviembre de 2026 su autoridad emitió un nuevo Auto con numeración en blanco (\"Auto N°: /2026\"), declarando \"ocultamiento malicioso\" sin sustento probatorio y ordenando Mandamiento de Apremio con habilitación de días y horas inhábiles y facultad de allanamiento para recluirme en el Penal de San Roque por Bs. 111.426,31, sin citar un solo artículo constitucional o legal que autorice el allanamiento y ordenando irrumpir en \"calle Colón N.° 2056\", numeración inexistente dado que VASER LIPO CENTER S.R.L. funciona legalmente en Calle Colón N° 526.",
        "<b>III. FUNDAMENTACIÓN JURÍDICA Y JURISPRUDENCIAL VINCULANTE (SIN REPOSICIÓN).-</b>",
        "En observancia del Artículo 1 numerales 6 y 14 de la Ley N° 439 (por supletoriedad del Artículo 252 del Código Procesal del Trabajo), NO interpongo reposición contra el Auto de 27 de noviembre de 2026, sino tres vías directas y autónomas:",
        "<b>CAPÍTULO I (PUNTO 1 DE LA SUMA): RECURSO DE APELACIÓN DIRECTA EN EJECUCIÓN DE SENTENCIA.-</b> Dentro de los tres (3) días hábiles previstos por el Artículo 206 del Código Procesal del Trabajo y los Artículos 256, 260.II y 262 numeral 1 de la Ley N° 439, interpongo Apelación Directa en Ejecución contra el Auto en blanco S/N de 27 de noviembre de 2026 (Artículo 180.II de la CPE y Sentencias Constitucionales Plurinacionales 0281/2013 y 0015/2018-S2), denunciando ante la Sala Social y Administrativa: a) La orden de allanamiento y habilitación de horas inhábiles dictada sin norma habilitante; b) La falsa deducción de ocultamiento malicioso contra las propias actas policiales de foja 1462 vuelta; c) La persecución de apremio contra un socio cuotista no administrador quebrantando los Artículos 161 y 195 del Código de Comercio, la SCP 0140/2019-S2 y el Auto de Vista N° 131/2026 de 2 de septiembre de 2026; y d) El riesgo mortal en el Penal de San Roque tras el colapso de faringo-laringoespasmo hipóxico agudo de 27 de febrero de 2026. Solicito concesión en efecto suspensivo constitucional (SCP 0275/2012, SCP 0901/2017-S2 y SCP 0140/2019-S2) o acumulación directa a los testimonios con recaudos cubiertos el 12 de noviembre de 2026.",
        "<b>CAPÍTULO II (PUNTO 2 DE LA SUMA): INCIDENTE AUTÓNOMO DE NULIDAD POR ALLANAMIENTO SIN LEY, DIRECCIÓN INEXISTENTE Y AUTO EN BLANCO.-</b> El Artículo 25 parágrafo I y el Artículo 109 parágrafo II de la Constitución Política del Estado prohíben todo allanamiento fuera de delito flagrante o ley expresa con orden judicial motivada. El Artículo 216 del Código Procesal del Trabajo no faculta al juez laboral a ordenar allanamientos domiciliarios ni policiales en centros quirúrgicos. Conforme a las Sentencias Constitucionales 0910/2005-R, 1420/2004-R y 1365/2005-R y las SCP 2221/2012 y 0014/2018-S2, es nulo de pleno derecho (Artículo 122 de la CPE) ordenar un allanamiento sin citar norma legal alguna y sobre una dirección inexistente (\"calle Colón N.° 2056\" en lugar de Calle Colón N° 526), dejando además en blanco el número correlativo del Libro de Tomas de Razón en infracción directa de los Artículos 17.I, 94.I y 95 de la Ley N° 025 y Artículos 105 y 106.I de la Ley N° 439.",
        "<b>CAPÍTULO III (PUNTO 3 DE LA SUMA): OPOSICIÓN EJECUTIVA POR INEJECUTABILIDAD COMERCIAL E IMPOSIBILIDAD MATERIAL (ART. 400.II CPC).-</b> Al amparo del Artículo 400 parágrafo II numeral 2 de la Ley N° 439, Artículo 100 del Código Procesal del Trabajo y Artículos 549, 551 al 553 y 1451 del Código Civil, formulo oposición ejecutiva por tres causales de orden público: 1) Inejecutabilidad personal e incontabilidad tributaria contra socio cuotista no administrador (Artículos 29.5, 31, 36 al 52, 125, 133, 161, 195 y 1493 del Código de Comercio; Ley N° 1398; Artículo 7.7 de la CADH; SCP 0140/2019-S2, SCP 0718/2015-S2, SCP 0499/2023-S3 y Auto de Vista N° 131/2026); 2) Cosa juzgada aparente (SCP 0450/2012 y SCP 1414/2013; Artículo 180.I de la CPE) por imposibilidad biológica acreditada mediante el ingreso de la actora a fines de 2018 como paciente quirúrgica con necrosis abdominal conectada a Terapia VAC, viajes al exterior (2019), cierre COVID-19 (2020), Dirección SEDES (2021), confesión jurada de su testigo Dra. Carla Valeria Loayza Reyes Ortiz, sobreseimiento ejecutoriado el 12 de octubre de 2026 en el CUD 101102012300920 y la Declaración Jurada Voluntaria con huella dactilar de Fernanda Salazar Serrano de 10 de julio de 2024 sobre la inexistencia laboral de Marcela Vargas y la infiltración informativa de Noelia Sarina Núñez (NUREJ 10170498); y 3) Procedencia de Medida Precautoria de Abstención y No Innovar sin contracautela real (Artículos 320 inciso 4, 324 y 336 de la Ley N° 439 y SCP 0632/2014).",
        "<b>IV. PETITORIO SIMÉTRICO Y EJECUTABLE.-</b>",
        "<b>POR TANTO:</b> Solicito a su autoridad pronunciarse mediante <b>AUTO INTERLOCUTORIO EXPRESO Y MOTIVADO</b> (Artículos 210 y 211 de la Ley N° 439 y Artículo 128.II de la Ley N° 025), disponiendo:<br/>"
        "<b>PRIMERO.-</b> Conceder el <b>RECURSO DE APELACIÓN DIRECTA EN EJECUCIÓN DE SENTENCIA</b> contra el Auto en blanco S/N de 27 de noviembre de 2026 ante la Sala Social y Administrativa de Chuquisaca en efecto suspensivo constitucional, o en subsidio en efecto devolutivo acumulado a las tres alzadas con recaudos ya pagados el 12 de noviembre de 2026.<br/>"
        "<b>SEGUNDO.-</b> Declarar <b>PROBADO EL INCIDENTE AUTÓNOMO DE NULIDAD CONSTITUCIONAL Y PROCESAL</b>, anulando el Auto en blanco S/N de 27 de noviembre de 2026 por ordenar allanamiento sin ley habilitante, señalar dirección inexistente (\"calle Colón N.° 2056\") y carecer de registro en el Libro de Tomas de Razón.<br/>"
        "<b>TERCERO.-</b> Declarar <b>PROBADA LA OPOSICIÓN EJECUTIVA POR INEJECUTABILIDAD SOCIETARIA (ART. 400.II CPC)</b>, ordenando como Medida Precautoria de No Innovar sin contracautela real (Art. 320 inc. 4 CPC y Art. 100 CPT) la abstención inmediata o el <b>RECOJO Y DEVOLUCIÓN EN EL DÍA</b> por Secretaría de cualquier mandamiento de apremio y allanamiento contra Ignacio Pastor Tapia Vargas.",
        "<b>OTROSÍ PRIMERO (CERTIFICACIÓN DEL LIBRO DE TOMAS DE RAZÓN).-</b> Por Secretaría certifíquese en 24 horas (Arts. 24 CPE y 94-95 Ley N° 025) por qué los Autos de 26/10/2026, 10/11/2026 y 27/11/2026 carecen de número de registro, qué asientos los anteceden y suceden, y la fecha/hora exacta de entrega del Mandamiento N° 32/2026.",
        "<b>OTROSÍ SEGUNDO (PRUEBA CON VALIDACIÓN QR, VINCULACIÓN SIREJ REACT Y PRUEBA TRASLADADA).-</b> Ratifico con fe probatoria plena verificable por código QR sin copias legalizadas (Art. 78 Ley N° 164, Ley N° 1080, D.S. N° 3525 y Art. 148.III CPC) el Certificado SEPREC N° 1176350/2026 (QR GX5X12Y891), Poder N° 224/2026 (QR F37moRvsfJC2), actas policiales de foja 1462 vuelta y Declaración Jurada de Fernanda Salazar Serrano de 10/07/2024, solicitando franquear copias legalizadas de esta última como prueba trasladada saliente (Art. 147 CPC) para el NUREJ 10170498 y Ministerio Público (Art. 166 CP), así como vincular en el día al abogado patrocinante Dr. Julio César Saavedra Gonzales (RPA N° 5571820JCSG) en la Lista de Partes del sistema SIREJ React.",
        "<b>OTROSÍ TERCERO (DOMICILIO PROCESAL, TELEMÁTICO Y RESERVA CONVENCIONAL).-</b> Ratifico domicilio físico en Condominio Bancario Casa N° 103 (Bajo Tucsupaya) y domicilio telemático obligatorio en el Casillero SIREJ / Hermes del RPA N° 5571820JCSG, WhatsApp +591 69674560 y +591 76123237, y Ciudadanía Digital C.I. 1115682 (Ley N° 1080; SCP 0318/2019-S2 y SCP 0114/2025-S2), dejando expresa reserva de responsabilidad bajo Control de Convencionalidad (Arts. 113.II, 256 y 410.II CPE; Art. 7.7 CADH; Arts. 153, 154, 173 y 299 CP).",
        "Será Justicia.-<br/>Sucre, 27 de noviembre de 2026.",
    ]


def generar_html_editor_sirej(bloques: list[str]) -> str:
    """Convierte los párrafos en HTML limpio listo para el editor enriquecido de SIREJ Web."""
    html_partes = [
        '<div style="font-family: Arial, Helvetica, sans-serif; font-size: 11pt; line-height: 1.45; text-align: justify;">',
        '<p style="text-align: center; font-weight: bold; margin-bottom: 4px;">CONSORCIO LEGAL ELEUSIS &amp; PANACEA</p>',
        '<p style="text-align: center; font-size: 9pt; margin-top: 0; margin-bottom: 12px;">CASARED S.R.L. (SEPREC/NIT: 474366027) | EL CENTENIAL S.R.L. (SEPREC/NIT: 471860025)</p>',
        '<hr/>',
    ]
    for b in bloques:
        html_partes.append(f'<p style="text-align: justify; margin-bottom: 10px;">{b}</p>')
    html_partes.append(
        '<p style="text-align: center; margin-top: 36px; font-weight: bold;">'
        'Dr. Ignacio Pastor Tapia Vargas (C.I. N° 1115682 CH.) &nbsp;&nbsp;|&nbsp;&nbsp; '
        'Dr. Julio César Saavedra Gonzales (Abogado - RPA N° 5571820JCSG)'
        '</p></div>'
    )
    return "\n".join(html_partes)


def convertir_imagen_a_pdf_bytes(ruta_img: Path) -> BytesIO:
    """Convierte JPG/JPEG/PNG (ej. capturas de WhatsApp del auto) en página PDF Hoja Oficio."""
    buf = BytesIO()
    c = canvas.Canvas(buf, pagesize=OFICIO_BO)
    img = ImageReader(str(ruta_img))
    iw, ih = img.getSize()
    margen = 36.0
    max_w = OFICIO_BO[0] - (2 * margen)
    max_h = OFICIO_BO[1] - (2 * margen)
    escala = min(max_w / iw, max_h / ih)
    nw, nh = iw * escala, ih * escala
    x = (OFICIO_BO[0] - nw) / 2.0
    y = (OFICIO_BO[1] - nh) / 2.0
    c.drawImage(img, x, y, width=nw, height=nh, preserveAspectRatio=True, mask="auto")
    c.showPage()
    c.save()
    buf.seek(0)
    return buf


def compilar_pruebas_10110331() -> Path | None:
    """Une todos los PDFs e imágenes colocados en 00_ANEXOS_QR/10110331 o anexo_laboral_srl_qr.pdf."""
    writer = PdfWriter()
    fuentes = []

    anexo_base = DIR_ANEXOS / "anexo_laboral_srl_qr.pdf"
    if anexo_base.exists():
        fuentes.append(anexo_base)

    if DIR_ANEXOS_10110331.exists():
        for archivo in sorted(DIR_ANEXOS_10110331.iterdir()):
            if archivo.suffix.lower() in {".pdf", ".jpg", ".jpeg", ".png"}:
                fuentes.append(archivo)

    if not fuentes:
        return None

    for src in fuentes:
        if src.suffix.lower() == ".pdf":
            writer.append(PdfReader(str(src)))
        else:
            writer.append(PdfReader(convertir_imagen_a_pdf_bytes(src)))

    ruta_pruebas = DIR_WHATSAPP / f"03_PRUEBAS_QR_SEPREC_PODER_{NUREJ_OBJETIVO}.pdf"
    with open(ruta_pruebas, "wb") as f_out:
        writer.write(f_out)
    return ruta_pruebas


def construir_archivos_caso_10110331() -> tuple[Path, Path, Path | None]:
    """Genera el PDF Hoja Oficio del memorial, el HTML para el editor SIREJ y el PDF consolidado."""
    inicializar_directorios()
    estilos = getSampleStyleSheet()

    est_titulo = ParagraphStyle(
        "MembreteTitulo", parent=estilos["Normal"], fontName="Helvetica-Bold", fontSize=11, leading=13, alignment=TA_CENTER
    )
    est_sub = ParagraphStyle(
        "MembreteSub", parent=estilos["Normal"], fontName="Helvetica", fontSize=8.5, leading=11, alignment=TA_CENTER, spaceAfter=6
    )
    est_cuerpo = ParagraphStyle(
        "CuerpoForense", parent=estilos["Normal"], fontName="Helvetica", fontSize=10, leading=14, alignment=TA_JUSTIFY, spaceAfter=8
    )
    est_firma = ParagraphStyle(
        "FirmaForense", parent=estilos["Normal"], fontName="Helvetica-Bold", fontSize=9.5, leading=13, alignment=TA_CENTER
    )

    bloques = bloques_memorial_10110331()
    html_editor = generar_html_editor_sirej(bloques)
    ruta_html = DIR_POR_FIRMAR / f"EDITOR_SIREJ_{NUREJ_OBJETIVO}.html"
    ruta_html.write_text(html_editor, encoding="utf-8")

    buffer_mem = BytesIO()
    doc = SimpleDocTemplate(
        buffer_mem, pagesize=OFICIO_BO, leftMargin=62, rightMargin=48, topMargin=48, bottomMargin=48
    )
    historia = [
        Paragraph("CONSORCIO LEGAL ELEUSIS &amp; PANACEA", est_titulo),
        Paragraph(
            "CASARED S.R.L. | Matrícula SEPREC y NIT: 474366027 &nbsp;&bull;&nbsp; "
            "EL CENTENIAL S.R.L. | Matrícula SEPREC y NIT: 471860025",
            est_sub,
        ),
        HRFlowable(width="100%", thickness=1, color="black", spaceBefore=2, spaceAfter=10),
    ]
    for par in bloques:
        historia.append(Paragraph(par, est_cuerpo))

    historia.append(Spacer(1, 38))
    historia.append(
        Paragraph(
            "_____________________________________________&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
            "_____________________________________________<br/>"
            "Dr. Ignacio Pastor Tapia Vargas (C.I. 1115682 CH.)&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
            "Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG)",
            est_firma,
        )
    )
    doc.build(historia)
    buffer_mem.seek(0)

    # 1) Guardar memorial limpio individual
    ruta_mem_solo = DIR_POR_FIRMAR / f"MEMORIAL_{NUREJ_OBJETIVO}_{ETIQUETA_OBJETIVO}.pdf"
    with open(ruta_mem_solo, "wb") as f:
        f.write(buffer_mem.getvalue())

    # 2) Compilar pruebas y crear también versión unificada (Memorial + Pruebas) por si SIREJ pide 1 solo PDF
    ruta_pruebas = compilar_pruebas_10110331()
    ruta_unificado = DIR_FIRMADOS / f"MEMORIAL_UNIFICADO_{NUREJ_OBJETIVO}.pdf"

    # Si el usuario ya colocó un PDF firmado manualmente en 02_FIRMADOS_LISTOS, respetarlo
    firmados_manuales = sorted(DIR_FIRMADOS.glob(f"*{NUREJ_OBJETIVO}*.pdf"))
    firmados_manuales = [p for p in firmados_manuales if p.name != ruta_unificado.name]

    if firmados_manuales:
        ruta_para_subir = firmados_manuales[-1]
        print(f"[FIRMADO DETECTADO] Se usará tu PDF ya firmado: {ruta_para_subir.name}")
    else:
        writer = PdfWriter()
        buffer_mem.seek(0)
        writer.append(PdfReader(buffer_mem))
        if ruta_pruebas and ruta_pruebas.exists():
            writer.append(PdfReader(str(ruta_pruebas)))
        with open(ruta_unificado, "wb") as f_uni:
            writer.write(f_uni)
        ruta_para_subir = ruta_unificado

    shutil.copy2(ruta_para_subir, DIR_WHATSAPP / f"02_MEMORIAL_APELACION_NULIDAD_{NUREJ_OBJETIVO}.pdf")

    msg_wa = (
        "Buenas tardes, estimado(a) funcionario(a) judicial del Juzgado de Partido Cuarto del Trabajo y Seguridad Social de la Capital (Sucre).\n\n"
        "Dentro del proceso laboral NUREJ N° 10110331 (Causa 30/21, Marcela Ivonne Vargas Vargas), por principio de lealtad, buena fe y bilateralidad telemática "
        "(Arts. 82 y 83.II de la Ley N° 439, Ley N° 164 y Ley N° 1080), cumplo con poner en conocimiento inmediato y formal del Despacho por este mismo medio "
        "telemático habilitado que en la fecha, dentro del plazo legal, se ha ingresado oficialmente por plataforma SIREJ (según Boleta/Cargo de Recepción SIREJ adjunto) "
        "el MEMORIAL DE RECURSO DE APELACIÓN DIRECTA EN EJECUCIÓN DE SENTENCIA, INCIDENTE AUTÓNOMO DE NULIDAD CONSTITUCIONAL Y PROCESAL Y OPOSICIÓN EJECUTIVA "
        "(ART. 400.II CPC) contra el Auto sin número de fecha 27 de noviembre de 2026.\n\n"
        "Remito adjuntos para constancia inmediata de Secretaría y archivo digital:\n"
        "1. Boleta oficial de recepción del sistema SIREJ en formato PDF.\n"
        "2. Memorial íntegro presentado en formato PDF.\n"
        "3. Prueba documental pública con códigos de validación óptica QR estatal (SEPREC N° 1176350/2026 de VASER LIPO CENTER S.R.L. ubicada en Calle Colón N° 526, "
        "Poder N° 224/2026 y documental adjunta) en formato PDF.\n\n"
        "Encontrándose oportunamente impugnada la referida resolución y pendiente de pronunciamiento jurisdiccional sin ejecutoria, solicito respetuosamente pasar "
        "a conocimiento inmediato de Secretaría y de la Sra. Juez a los fines de ley (Art. 100 del C.P.T. y Arts. 210 y 400.II de la Ley N° 439).\n\n"
        "Atentamente,\n"
        "Dr. Ignacio Pastor Tapia Vargas\n"
        "C.I. N° 1115682 CH.\n"
        "Domicilio Telemático: +591 69674560"
    )
    (DIR_WHATSAPP / "MENSAJE_WHATSAPP_LISTO.txt").write_text(msg_wa, encoding="utf-8")

    print(f"[OK] Memorial PDF Hoja Oficio: {ruta_mem_solo}")
    print(f"[OK] HTML para Editor SIREJ:   {ruta_html}")
    print(f"[OK] PDF listo para cargar:    {ruta_para_subir}")
    return ruta_para_subir, ruta_html, ruta_pruebas


def asegurar_chrome_cdp():
    """Verifica conexión al puerto 9222 en macOS; si está cerrado, lanza Chrome con perfil persistente."""
    from guardia_acceso_sirej import exigir_acceso_sirej
    exigir_acceso_sirej("sirej_editor_10110331")
    import urllib.request

    try:
        urllib.request.urlopen(f"{CDP_URL}/json/version", timeout=1.5)
        return
    except Exception:
        chrome_bin = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
        perfil = BASE / "chrome_sirej_profile"
        perfil.mkdir(parents=True, exist_ok=True)
        if Path(chrome_bin).exists():
            print("[CHROME] Abriendo Google Chrome en puerto 9222 para SIREJ Web...")
            subprocess.Popen(
                [
                    chrome_bin,
                    "--remote-debugging-port=9222",
                    f"--user-data-dir={perfil}",
                    "https://sirej.organojudicial.gob.bo/admin",
                ],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
            time.sleep(4.0)


def conectar_chrome_cdp(playwright_ctx):
    """Conecta con Chrome v158 por CDP HTTP o WebSocket DevToolsActivePort."""
    from guardia_acceso_sirej import exigir_acceso_sirej
    exigir_acceso_sirej("sirej_editor_10110331")
    try:
        return playwright_ctx.chromium.connect_over_cdp(CDP_URL, timeout=3500)
    except Exception:
        pass

    port_file = Path.home() / "Library/Application Support/Google/Chrome/DevToolsActivePort"
    if port_file.is_file():
        subprocess.run(["osascript", "-e", 'tell application "Google Chrome" to activate'], check=False)
        lines = port_file.read_text(encoding="utf-8").strip().splitlines()
        if len(lines) >= 2:
            ws_url = f"ws://127.0.0.1:{lines[0].strip()}{lines[1].strip()}"
            print(f"[CDP] Conectando a Chrome vía DevToolsActivePort ({ws_url})...", flush=True)
            return playwright_ctx.chromium.connect_over_cdp(ws_url, timeout=60000)

    asegurar_chrome_cdp()
    return playwright_ctx.chromium.connect_over_cdp(CDP_URL, timeout=30000)


def obtener_pagina_sirej(playwright_ctx):
    browser = conectar_chrome_cdp(playwright_ctx)
    context = browser.contexts[0]
    for pg in context.pages:
        if "sirej.organojudicial.gob.bo" in pg.url:
            pg.bring_to_front()
            return context, pg
    pg = context.new_page()
    pg.goto("https://sirej.organojudicial.gob.bo/admin", wait_until="domcontentloaded")
    return context, pg


def guardar_vista_pdf(cdp_session, ruta_pdf: Path):
    data = cdp_session.send(
        "Page.printToPDF",
        {"printBackground": True, "paperWidth": 8.5, "paperHeight": 13.0},
    )
    with open(ruta_pdf, "wb") as f:
        f.write(base64.b64decode(data["data"]))


def seleccionar_mui_opcion_local(page, combo_selector: str, data_value: str, texto_fallback: str = "MEMORIAL") -> bool:
    """Abre un Material-UI Select (role='button') y selecciona por data-value o texto exacto."""
    combo = page.locator(combo_selector)
    if combo.count() == 0:
        return False
    page.keyboard.press("Escape")
    time.sleep(0.15)
    combo.first.dispatch_event("mousedown")
    time.sleep(0.5)
    opt = page.locator(f"ul[role='listbox'] li[data-value='{data_value}']")
    if opt.count() > 0:
        opt.first.click()
        time.sleep(0.55)
        return True
    if texto_fallback:
        opts = page.locator("ul[role='listbox'] li")
        for i in range(opts.count()):
            if opts.nth(i).inner_text().strip().upper() == texto_fallback.upper():
                opts.nth(i).click()
                time.sleep(0.55)
                return True
    page.keyboard.press("Escape")
    return False


def rellenar_inputs_react_panel(page, panel_id: str, descripcion: str, email: str) -> bool:
    """Rellena inputs/textareas visibles dentro de un panel MUI sincronizando React _valueTracker."""
    return bool(
        page.evaluate(
            """({panelId, desc, mail}) => {
                const panel = document.getElementById(panelId);
                if (!panel) return false;
                const setReactVal = (el, val) => {
                    const proto = el.tagName === 'TEXTAREA' ? window.HTMLTextAreaElement.prototype : window.HTMLInputElement.prototype;
                    const setter = Object.getOwnPropertyDescriptor(proto, 'value')?.set;
                    const last = el.value;
                    if (setter) setter.call(el, val);
                    else el.value = val;
                    if (el._valueTracker) el._valueTracker.setValue(last === val ? '' : last);
                    el.dispatchEvent(new Event('input', { bubbles: true }));
                    el.dispatchEvent(new Event('change', { bubbles: true }));
                    el.dispatchEvent(new Event('blur', { bubbles: true }));
                };
                let llenado = false;
                const inputs = Array.from(panel.querySelectorAll("input[type='text'], input[type='email'], textarea"));
                for (const inp of inputs) {
                    if (inp.disabled || inp.readOnly || inp.offsetParent === null) continue;
                    const id = (inp.id || '').toLowerCase();
                    const lbl = ((inp.closest('.MuiFormControl-root')?.innerText || '') + ' ' + (inp.placeholder || '')).toLowerCase();
                    if (id.includes('mail') || lbl.includes('correo') || lbl.includes('email') || inp.type === 'email') {
                        setReactVal(inp, mail);
                        llenado = true;
                    } else if (lbl.includes('suma') || lbl.includes('descrip') || lbl.includes('referencia') || lbl.includes('detalle') || lbl.includes('observ') || !inp.value) {
                        setReactVal(inp, desc);
                        llenado = true;
                    }
                }
                return llenado;
            }""",
            {"panelId": panel_id, "desc": descripcion, "mail": email},
        )
    )


def inyectar_en_editor_sirej_web(page, html_memorial: str, suma_corta: str) -> dict:
    """
    Detecta e inyecta automáticamente el memorial en el Editor Web de SIREJ React:
    Soporta Quill (.ql-editor), CKEditor (.ck-editor__editable), TinyMCE (iframe),
    ContentEditable genérico y Textareas de Suma/Referencia sincronizando el estado de React.
    """
    resultado = {"editor_rico": False, "iframe_tinymce": False, "suma_llenada": False}

    # 1. Revisar si existe un iframe de TinyMCE / editor embebido
    for frame in page.frames:
        if frame == page.main_frame:
            continue
        try:
            body_editable = frame.locator("body[contenteditable='true']")
            if body_editable.count() > 0:
                body_editable.first.click()
                frame.evaluate(
                    """(html) => {
                        document.body.focus();
                        document.execCommand('selectAll', false, null);
                        const ok = document.execCommand('insertHTML', false, html);
                        if (!ok || document.body.innerText.trim().length < 50) {
                            document.body.innerHTML = html;
                        }
                        document.body.dispatchEvent(new Event('input', { bubbles: true }));
                        document.body.dispatchEvent(new Event('change', { bubbles: true }));
                    }""",
                    html_memorial,
                )
                resultado["iframe_tinymce"] = True
                break
        except Exception:
            continue

    # 2. Editor rico en el DOM principal (Quill / CKEditor / DraftJS / ContentEditable)
    if not resultado["iframe_tinymce"]:
        inyectado = page.evaluate(
            """(html) => {
                const selectores = [
                    '.ql-editor',
                    '.ck-editor__editable',
                    '.ProseMirror',
                    'div[contenteditable="true"]',
                    '[role="textbox"][contenteditable="true"]'
                ];
                for (const sel of selectores) {
                    const el = document.querySelector(sel);
                    if (el && el.offsetParent !== null) {
                        el.focus();
                        document.execCommand('selectAll', false, null);
                        const ok = document.execCommand('insertHTML', false, html);
                        if (!ok || el.innerText.trim().length < 50) {
                            el.innerHTML = html;
                        }
                        el.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertFromPaste' }));
                        el.dispatchEvent(new Event('change', { bubbles: true }));
                        el.dispatchEvent(new Event('blur', { bubbles: true }));
                        return sel;
                    }
                }
                return null;
            }""",
            html_memorial,
        )
        if inyectado:
            resultado["editor_rico"] = True
            print(f"[EDITOR SIREJ] Memorial inyectado con formato en selector: {inyectado}")

    # 3. Llenar casilla de SUMA / Referencia / Síntesis respetando setters nativos de React
    lleno_suma = page.evaluate(
        """( payloads ) => {
            const { suma, textoPlano, yaHayEditorRico } = payloads;
            const areas = Array.from(document.querySelectorAll('textarea, input[type="text"]'));
            let llenado = false;

            const setReactValue = (el, val) => {
                const proto = el.tagName === 'TEXTAREA' ? window.HTMLTextAreaElement.prototype : window.HTMLInputElement.prototype;
                const setter = Object.getOwnPropertyDescriptor(proto, 'value')?.set;
                const last = el.value;
                if (setter) setter.call(el, val);
                else el.value = val;
                if (el._valueTracker) el._valueTracker.setValue(last === val ? '' : last);
                el.dispatchEvent(new Event('input', { bubbles: true }));
                el.dispatchEvent(new Event('change', { bubbles: true }));
            };

            for (const el of areas) {
                if (el.offsetParent === null) continue;
                const meta = ((el.placeholder || '') + ' ' + (el.name || '') + ' ' + (el.id || '')).toLowerCase();
                if (meta.includes('suma') || meta.includes('referencia') || meta.includes('sintesis') || meta.includes('síntesis') || meta.includes('descripcion') || meta.includes('asunto')) {
                    setReactValue(el, suma);
                    llenado = true;
                } else if (!yaHayEditorRico && el.tagName === 'TEXTAREA' && !llenado) {
                    setReactValue(el, textoPlano.length > 1500 ? suma : textoPlano);
                    llenado = true;
                }
            }
            return llenado;
        }""",
        {
            "suma": suma_corta,
            "textoPlano": "\n\n".join(bloques_memorial_10110331()),
            "yaHayEditorRico": resultado["editor_rico"] or resultado["iframe_tinymce"],
        },
    )
    resultado["suma_llenada"] = bool(lleno_suma)
    return resultado


def modo_editor_10110331(esperar_confirmacion: bool = False):
    """Abre SIREJ Web, busca el NUREJ 10110331, inyecta en el editor/formulario y adjunta los PDFs (sin enviar)."""
    ruta_pdf, ruta_html, ruta_pruebas = construir_archivos_caso_10110331()
    html_memorial = ruta_html.read_text(encoding="utf-8")

    with sync_playwright() as p:
        context, page = obtener_pagina_sirej(p)
        cdp = context.new_cdp_session(page)

        tab0 = page.locator("#full-width-tab-0")
        tab2 = page.locator("#full-width-tab-2")

        if tab0.count() > 0 and tab2.count() > 0:
            print(f"[SIREJ REACT] Consultando NUREJ {NUREJ_OBJETIVO} en #full-width-tab-0...")
            tab0.first.click()
            time.sleep(0.5)
            page.evaluate("""() => {
                const closeBtn = document.querySelector("button[aria-label='close'], .MuiAlert-action button");
                if (closeBtn) closeBtn.click();
            }""")
            time.sleep(0.2)

            campo_nurej = page.locator("#tfnurej")
            if campo_nurej.count() > 0:
                campo_nurej.first.click()
                page.keyboard.press("Meta+A")
                page.keyboard.press("Backspace")
                time.sleep(0.15)
                campo_nurej.first.type(NUREJ_OBJETIVO, delay=95)
                page.evaluate("""(v) => {
                    const el = document.getElementById('tfnurej');
                    if (el) {
                        const last = el.value;
                        el.value = v;
                        if (el._valueTracker) el._valueTracker.setValue(last === v ? '' : last);
                        el.dispatchEvent(new Event('input', { bubbles: true }));
                        el.dispatchEvent(new Event('change', { bubbles: true }));
                    }
                }""", NUREJ_OBJETIVO)
                time.sleep(0.3)
                try:
                    with page.expect_response(
                        lambda r: "expedientematricula" in r.url and r.request.method == "POST",
                        timeout=18000,
                    ):
                        page.evaluate("""() => {
                            const btn = Array.from(document.querySelectorAll('button[type="button"]'))
                                .find(b => !b.id && b.getAttribute('role') !== 'tab' && b.textContent.trim().toLowerCase() === 'expediente');
                            if (btn) btn.click();
                        }""")
                except Exception as e_mat:
                    print(f"[AVISO] Esperando respuesta expedientematricula: {e_mat}")
                time.sleep(1.5)

            print("[SIREJ REACT] Abriendo DOCUMENTOS EXTERNOS (#full-width-tab-2)...")
            tab2.first.click()
            time.sleep(1.3)

            chk = page.locator("#full-width-tabpanel-2 input[type='checkbox']")
            if chk.count() > 0 and chk.first.is_checked():
                chk.first.click()
                time.sleep(0.4)

            ok_td = seleccionar_mui_opcion_local(page, "#full-width-tabpanel-2 #combotd", "302", "MEMORIAL")
            print(f"[SIREJ REACT] Tipo Documento (#combotd='302' MEMORIAL): ok={ok_td}")
            time.sleep(0.5)

            estado_editor = inyectar_en_editor_sirej_web(page, html_memorial, SUMA_CORTA_SIREJ)
            if rellenar_inputs_react_panel(page, "full-width-tabpanel-2", SUMA_CORTA_SIREJ, "drtvceo@gmail.com"):
                estado_editor["suma_llenada"] = True
            print(f"[ESTADO INYECCIÓN] {estado_editor}")

            fc = page.locator("#full-width-tabpanel-2 #filechooser")
            if fc.count() == 0:
                fc = page.locator("#full-width-tabpanel-2 input[type='file']")
            if fc.count() > 0:
                fc.first.set_input_files(str(ruta_pdf))
                print(f"[ADJUNTO] Cargado PDF en #full-width-tabpanel-2: {ruta_pdf.name}")
                time.sleep(1.2)

            bt1 = page.locator("#full-width-tabpanel-2 #bt1")
            if bt1.count() > 0:
                print(f"[BOTÓN ENVIAR #bt1] disabled={bt1.first.is_disabled()} (NO se pulsó Enviar)")

            subprocess.run(["osascript", "-e", 'tell application "Google Chrome" to activate'], check=False)
        else:
            print(f"[SIREJ WEB] Posicionando PLATAFORMA para NUREJ {NUREJ_OBJETIVO}...")
            for nombre_pestana in ["PLATAFORMA", "MEMORIALES", "PRESENTACIÓN"]:
                tab = page.get_by_role("tab", name=nombre_pestana)
                if tab.count() > 0:
                    tab.first.click()
                    time.sleep(1.8)
                    break

            # Buscar campo NUREJ y disparar consulta
            campo_nurej = page.get_by_placeholder("Nurej")
            if campo_nurej.count() == 0:
                campo_nurej = page.locator("input[type='text']").first

            if campo_nurej.count() > 0:
                campo_nurej.click()
                page.keyboard.press("Meta+A")
                page.keyboard.press("Backspace")
                campo_nurej.type(NUREJ_OBJETIVO, delay=95)
                page.keyboard.press("Enter")
                time.sleep(2.5)

            # Si hay botón de Buscar o Nuevo Memorial / Redactar, abrirlo si el editor aún no está visible
            for texto_btn in ["BUSCAR", "REDACTAR", "NUEVO MEMORIAL", "AGREGAR"]:
                btn = page.get_by_role("button", name=texto_btn)
                if btn.count() > 0 and btn.first.is_visible():
                    try:
                        btn.first.click()
                        time.sleep(1.8)
                    except Exception:
                        pass

            estado_editor = inyectar_en_editor_sirej_web(page, html_memorial, SUMA_CORTA_SIREJ)
            print(f"[ESTADO INYECCIÓN] {estado_editor}")

            # Cargar archivos PDF en los selectores input[type='file']
            inputs_file = page.locator("input[type='file']")
            total_inputs = inputs_file.count()
            if total_inputs == 1:
                inputs_file.nth(0).set_input_files(str(ruta_pdf))
                print(f"[ADJUNTO] Cargado PDF unificado en selector único: {ruta_pdf.name}")
            elif total_inputs >= 2:
                inputs_file.nth(0).set_input_files(str(ruta_pdf))
                print(f"[ADJUNTO 1] Memorial cargado: {ruta_pdf.name}")
                if ruta_pruebas and ruta_pruebas.exists():
                    inputs_file.nth(1).set_input_files(str(ruta_pruebas))
                    print(f"[ADJUNTO 2] Pruebas QR cargadas: {ruta_pruebas.name}")

        # Copiar el mensaje de WhatsApp al portapapeles de macOS para envío inmediato
        msg_txt = (DIR_WHATSAPP / "MENSAJE_WHATSAPP_LISTO.txt").read_text(encoding="utf-8")
        try:
            subprocess.run(["pbcopy"], input=msg_txt.encode("utf-8"), check=True)
            print("[PORTAPAPELES MAC] Mensaje formal para el WhatsApp del notificador copiado en memoria (Cmd+V).")
        except Exception:
            pass

        if esperar_confirmacion and sys.stdin.isatty():
            resp = input(
                f"\n>>> Revisa Chrome (NUREJ {NUREJ_OBJETIVO} pre-cargado en Editor + PDF).\n"
                f">>> Haz clic en ENVIAR en SIREJ y presiona ENTER aquí para capturar la Boleta SIREJ (o 's' para salir): "
            ).strip().lower()
            if resp != "s":
                registrar_boleta_sirej(cdp, ruta_pdf)
        else:
            print(
                f"\n[LISTO EN CHROME] Revisa y pulsa ENVIAR en SIREJ Web.\n"
                f"Apenas aparezca la Boleta de Recepción SIREJ en pantalla, ejecuta:\n"
                f"   python3 {Path(__file__).name} --modo boleta"
            )


def registrar_boleta_sirej(cdp_session, ruta_pdf_enviado: Path):
    inicializar_directorios()
    ts = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    cargo_pdf = DIR_CARGOS / f"BOLETA_SIREJ_{NUREJ_OBJETIVO}_{ts}.pdf"
    guardar_vista_pdf(cdp_session, cargo_pdf)

    destino_wa = DIR_WHATSAPP / f"01_BOLETA_RECEPCION_SIREJ_{NUREJ_OBJETIVO}.pdf"
    shutil.copy2(cargo_pdf, destino_wa)

    sha_mem = sha256_archivo(ruta_pdf_enviado) if ruta_pdf_enviado.exists() else "N/A"
    sha_cargo = sha256_archivo(cargo_pdf)

    bitacora = DIR_CARGOS / "bitacora_envios.csv"
    existe = bitacora.exists()
    with open(bitacora, "a", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        if not existe:
            w.writerow(["fecha_hora", "nurej", "pdf_enviado", "sha256_memorial", "boleta_sirej_pdf", "sha256_boleta"])
        w.writerow([ts, NUREJ_OBJETIVO, ruta_pdf_enviado.name, sha_mem, cargo_pdf.name, sha_cargo])

    print(f"[BOLETA CAPTURADA] {cargo_pdf}")
    print(f"[SHA-256 BOLETA]   {sha_cargo}")
    print(f"[PAQUETE WHATSAPP COMPLETO EN] {DIR_WHATSAPP}")
    subprocess.run(["open", str(DIR_WHATSAPP)], check=False)


def modo_boleta_10110331():
    """Captura en PDF la Boleta de Recepción SIREJ visible en Chrome y abre la carpeta con los 3 PDFs para WhatsApp."""
    ruta_pdf = DIR_WHATSAPP / f"02_MEMORIAL_APELACION_NULIDAD_{NUREJ_OBJETIVO}.pdf"
    with sync_playwright() as p:
        context, page = obtener_pagina_sirej(p)
        cdp = context.new_cdp_session(page)
        registrar_boleta_sirej(cdp, ruta_pdf)


def modo_actualizar_todos():
    inicializar_directorios()
    pendientes_csv = DIR_ACTUALIZADOS / "LISTA_PENDIENTES_SECRETARIA.csv"
    filas_estado = []

    with sync_playwright() as p:
        context, page = obtener_pagina_sirej(p)
        cdp = context.new_cdp_session(page)

        for nurej, tipo, _, etiqueta in PROCESOS:
            hoy = datetime.now().strftime("%Y-%m-%d_%H%M")
            print(f"[ACTUALIZANDO] NUREJ {nurej} ({etiqueta})...")
            tab_exp = page.get_by_role("tab", name="EXPEDIENTE")
            if tab_exp.count() > 0:
                tab_exp.first.click()
                time.sleep(0.7)

            campo = page.get_by_placeholder("Nurej")
            if campo.count() == 0:
                campo = page.locator("input[type='text']").first
            campo.click()
            page.keyboard.press("Meta+A")
            page.keyboard.press("Backspace")
            campo.type(nurej, delay=110)
            page.keyboard.press("Enter")
            time.sleep(2.8)

            cuerpo_txt = page.inner_text("body").lower()
            if "no esta registrado como" in cuerpo_txt or "no está registrado como" in cuerpo_txt:
                filas_estado.append([hoy, nurej, tipo, etiqueta, "BLOQUEADO_SECRETARIA"])
            else:
                carpeta = DIR_ACTUALIZADOS / tipo / f"{nurej}_{etiqueta}"
                carpeta.mkdir(parents=True, exist_ok=True)
                guardar_vista_pdf(cdp, carpeta / f"{hoy}_{nurej}_01_EXPEDIENTE.pdf")
                filas_estado.append([hoy, nurej, tipo, etiqueta, "HABILITADO_ACTUALIZADO"])
            time.sleep(random.uniform(6.0, 9.5))

    with open(pendientes_csv, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["fecha_hora", "nurej", "fuero", "caso", "estado"])
        w.writerows(filas_estado)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Automatizador Editor SIREJ Web - Caso 10110331")
    parser.add_argument(
        "--modo",
        choices=["preparar", "editor", "interactivo", "boleta", "actualizar"],
        default="editor",
        help="preparar: crea PDFs/HTML | editor: inyecta en SIREJ Web sin bloquear terminal | interactivo: espera ENTER y guarda boleta | boleta: captura cargo SIREJ y abre carpeta WhatsApp",
    )
    args = parser.parse_args()

    if args.modo == "preparar":
        construir_archivos_caso_10110331()
    elif args.modo == "editor":
        modo_editor_10110331(esperar_confirmacion=False)
    elif args.modo == "interactivo":
        modo_editor_10110331(esperar_confirmacion=True)
    elif args.modo == "boleta":
        modo_boleta_10110331()
    elif args.modo == "actualizar":
        modo_actualizar_todos()
