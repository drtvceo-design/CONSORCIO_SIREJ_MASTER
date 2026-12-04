#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
MOTOR CERRADO PARA CARBON (ANTI-FUGA DE TOKENS / CERO BUCLE)
TRACE_UUID: 2572dcdb-4f95-42fb-88d4-8bd1e1f76094 | Caso: NUREJ 10110331
Modo por defecto: Genera todos los PDFs Hoja Oficio + Particiona < 9.5 MB + Espeja a Drive + sys.exit(0)
"""

import argparse
import hashlib
import json
import shutil
import subprocess
import sys
import time
import urllib.request
from datetime import datetime, timezone
from io import BytesIO
from pathlib import Path

from pypdf import PdfReader, PdfWriter
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas
from reportlab.platypus import HRFlowable, Paragraph, SimpleDocTemplate, Spacer

TRACE_UUID = "2572dcdb-4f95-42fb-88d4-8bd1e1f76094"
NUREJ = "10110331"
MAX_MB_SIREJ = 9.4  # Margen seguro bajo el tope de 10 MB de SIREJ Web
OFICIO_BO = (612.0, 936.0)  # 21.59 x 33.02 cm

HOME = Path.home()
BASE = HOME / "CONSORCIO_SIREJ_MASTER"
DIR_ANEXOS = BASE / "00_ANEXOS_QR"
DIR_ANEXOS_CASO = DIR_ANEXOS / NUREJ
DIR_OUT = BASE / "10_PAQUETE_CARBON_10110331"

CLAUSULA_10MB = (
    "<b>JUSTIFICACIÓN TÉCNICA DE FRACCIONAMIENTO EN UNIDAD DE ACTO (LÍMITE DE 10 MB SIREJ WEB Y LECTURA QR).-</b> "
    "Al amparo de los Artículos 24, 115.II y 180.I de la CPE; Artículo 1 numerales 6, 14 y 16 y Artículo 148.III de la Ley N° 439; "
    "Artículo 78 de la Ley N° 164; Artículos 8.II y 9 de la Ley N° 1080 de 11 de julio de 2018; D.S. N° 3525 y SCP 0114/2025-S2, "
    "el presente envío integra una sola UNIDAD DE ACTO PROCESAL, fraccionándose sus tomos probatorios por debajo de diez megabytes (10 MB) "
    "únicamente por restricción técnica de carga del servidor SIREJ Web para preservar la resolución óptica de los códigos QR estatales."
)


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(8192), b""):
            h.update(chunk)
    return h.hexdigest()


def detectar_puente_drive() -> Path | None:
    cloud = HOME / "Library" / "CloudStorage"
    if cloud.exists():
        for cta in sorted(cloud.glob("GoogleDrive-*")):
            for sub in ("Mi unidad", "My Drive"):
                cand = cta / sub
                if cand.exists() and cand.is_dir():
                    return cand / "00_PUENTE_VIVO_GEMINI" / "10_PAQUETE_CARBON_10110331"
    return None


def renderizar_pdf_oficio(ruta_destino: Path, parrafos: list[str], pie_firma: str, con_membrete: bool = True):
    estilos = getSampleStyleSheet()
    est_tit = ParagraphStyle("Tit", parent=estilos["Normal"], fontName="Helvetica-Bold", fontSize=11, leading=13, alignment=TA_CENTER)
    est_sub = ParagraphStyle("Sub", parent=estilos["Normal"], fontName="Helvetica", fontSize=8.5, leading=11, alignment=TA_CENTER, spaceAfter=6)
    est_par = ParagraphStyle("Par", parent=estilos["Normal"], fontName="Helvetica", fontSize=10, leading=13.8, alignment=TA_JUSTIFY, spaceAfter=8)
    est_fir = ParagraphStyle("Fir", parent=estilos["Normal"], fontName="Helvetica-Bold", fontSize=9.2, leading=13, alignment=TA_CENTER)

    buf = BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=OFICIO_BO, leftMargin=62, rightMargin=48, topMargin=46, bottomMargin=46)
    story = []
    if con_membrete:
        story.extend([
            Paragraph("CONSORCIO LEGAL ELEUSIS &amp; PANACEA", est_tit),
            Paragraph("CASARED S.R.L. (SEPREC/NIT: 474366027) &nbsp;&bull;&nbsp; EL CENTENIAL S.R.L. (SEPREC/NIT: 471860025)", est_sub),
            HRFlowable(width="100%", thickness=1, color="black", spaceBefore=2, spaceAfter=10),
        ])
    for p in parrafos:
        story.append(Paragraph(p, est_par))
    story.append(Spacer(1, 36))
    story.append(Paragraph(pie_firma, est_fir))
    doc.build(story)
    ruta_destino.write_bytes(buf.getvalue())


def textos_paquete_10110331() -> dict[str, tuple[list[str], str, bool]]:
    firma_unipersonal = (
        "_____________________________________________<br/>"
        "Dr. Ignacio Pastor Tapia Vargas — C.I. N° 1115682 CH.<br/>"
        "DENUNCIANTE POR SÍ SOLO Y POR DERECHO PROPIO (Art. 195.I Ley N° 025)"
    )
    firma_patrocinio = (
        "_____________________________________________&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
        "_____________________________________________<br/>"
        "Dr. Ignacio Pastor Tapia Vargas (C.I. 1115682 CH.)&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
        "Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG)"
    )

    magis_jueza = [
        "<b>SEÑOR(A) JUEZ(A) DISCIPLINARIO(A) DE TURNO DEL DISTRITO DE CHUQUISACA DEL CONSEJO DE LA MAGISTRATURA.-</b>",
        "<b>PROCESO DISCIPLINARIO:</b> DENUNCIA AUTÓNOMA POR DERECHO PROPIO (Art. 195.I Ley N° 025 y Art. 43 Acuerdo N° 020/2018).<br/>"
        "<b>DENUNCIADA EXCLUSIVA:</b> Dra. Olga Valda Guzmán — Jueza Titular del Juzgado de Partido 4° del Trabajo y S.S. de Sucre.<br/>"
        "<b>REFERENCIA:</b> Expediente Laboral NUREJ N° 10110331 (Causa 30/21, Cuerpos 5to al 8vo).",
        "<b>SUMA: 1. INTERPONE DENUNCIA DISCIPLINARIA AUTÓNOMA «POR SÍ SOLO» ÚNICA Y EXCLUSIVAMENTE CONTRA LA DRA. OLGA VALDA GUZMÁN POR ACTOS FUNCIONALES PROPIOS ENCUADRADOS EN EL ARTÍCULO 188.I NUMERAL 12 (FALTA GRAVÍSIMA), ARTÍCULO 187 NUMERALES 2, 9 Y 14 (FALTAS GRAVES) Y ARTÍCULO 186 NUMERALES 6 Y 7 (FALTAS LEVES) DE LA LEY N° 025.- 2. SOLICITA MEDIDA PRECAUTORIA DE INVENTARIO IN SITU DE LIBROS Y REGISTROS SIREJ Y SUSPENSIÓN PROVISIONAL (ART. 197.I Y II LEY N° 025).-</b>",
        "<b>IGNACIO PASTOR TAPIA VARGAS</b>, boliviano, mayor de edad, hábil por derecho, Médico Cirujano Plástico, C.I. N° 1115682 CH., domiciliado en Condominio Bancario Casa N° 103 (Bajo Tucsupaya, Sucre), señalando conforme al Artículo 44.I párrafo tercero del Acuerdo N° 020/2018 <b>Domicilio Procesal Físico</b> en Calle Colón N° 526, Planta Baja, Oficina N° 1 (Sucre) y <b>Domicilio Telemático Obligatorio</b> en WhatsApp +591 69674560, Ciudadanía Digital C.I. 1115682 CH. (Ley N° 1080) y correo drtapiavargas@gmail.com; compareciendo por sí solo y por derecho propio, expongo y denuncio:",
        "<b>I. INDIVIDUALIZACIÓN INTUITU PERSONAE Y SALVAGUARDA JURISDICCIONAL (ARTS. 184.III Y 195 LEY N° 025; ART. 107.1 ACUERDO N° 020/2018).-</b> Dirijo acción exclusivamente contra la <b>Dra. Olga Valda Guzmán</b>, Jueza del Juzgado de Partido 4° del Trabajo y S.S. de Sucre (Domicilio laboral: Edificio TDJ Chuquisaca, Calle Ladislao Cabrera esq. Av. Venezuela s/n, Sucre). Respetando la independencia jurisdiccional (SCP 1840/2013), no pido anular fallos laborales sino sancionar infracciones orgánicas regladas:",
        "<b>II. HECHOS PROPIOS Y NEXO CONGRUENTE DE CAUSALIDAD.-</b><br/>"
        "<b>1) Falta Gravísima (Art. 188.I num. 12 Ley N° 025 — Actuar sin competencia legal y con potestad limitada):</b> El viernes 27/11/2026 en el NUREJ 10110331 suscribió Auto con número en blanco (\"Auto N°: /2026\") ordenando ALLANAMIENTO DOMICILIARIO en horas inhábiles sobre una dirección inexistente (\"calle Colón N° 2056\" cuando VASER LIPO CENTER S.R.L. opera en Calle Colón N° 526), invadiendo atribuciones ajenas al Artículo 69 de la Ley N° 025 y sin citar ni un solo artículo legal; además habilitó ejecución anticipada del Mandamiento N° 32/2026 los días 12, 13 y 16/11/2026 (fs. 1462 vlta.) cuando aún corría el plazo recursivo desde la notificación de 11/11/2026 (17:49) y pese a la exclusión societaria firme del Auto de Vista N° 131/2026.<br/>"
        "<b>2) Faltas Graves (Art. 187 nums. 9 y 14 conc. Art. 128.I Ley N° 025):</b> Retuvo por meses la remisión a Sala Social de tres apelaciones con recaudos pagados (Timbre 17740213 de 20/05/2026, Timbre 17935763 de 23/06/2026 más copias de fs. 1313-1315, y Cargo SIREJ 18545685 de 12/11/2026), silenció el memorial de 05/10/2026 y el Cargo SIREJ 18551905 de 13/11/2026, y omitió en el Por Tanto del Auto de 26/10/2026 resolver fs. 1384-1389, mientras despachó con asimetría el escrito adverso sin firma de la actora ingresado el 18/11/2026.<br/>"
        "<b>3) Falta Grave de omisión disciplinaria y Faltas Leves de libros (Art. 187 num. 2 y Art. 186 nums. 6 y 7 conc. Arts. 97 y 211 Ley N° 025):</b> Suscribió personalmente cuatro Autos con número de Toma de Razón en blanco (03/09/2026, 26/10/2026, 10/11/2026 y 27/11/2026), consintiendo carátula anacrónica del Cuerpo 8vo (28/08/2024) y mutilación/colisión del NUREJ 10110331 en SIREJ Web sin promover acción disciplinaria contra su Secretaría.",
        "<b>III. PRUEBA Y UBICACIÓN DE ORIGINALES (ART. 195.II LEY N° 025).-</b> Adjunto en PDF (y tomos menores a 10 MB): C.I. 1115682 CH.; Auto en blanco de 27/11/2026, memorial adverso de 17-18/11/2026 y carátula Cuerpo 8vo; constancia de Autos en blanco previos, Cargos SIREJ (18545685, 18551905, 18611738, 18611749) y Timbres 17740213 y 17935763; Certificado SEPREC N° 1176350/2026 (QR GX5X12Y891), Poder 224/2026 (QR F37moRvsfJC2), Revocatoria 173/2022 y Auto de Vista N° 131/2026 (Originales en Secretaría del Juzgado 4° Laboral, servidor SIREJ y Sala Social Chuquisaca).",
        "<b>POR TANTO:</b> Solicito: <b>PRIMERO.-</b> ADMITIR la denuncia exclusiva contra la Dra. Olga Valda Guzmán, disponer Auto de Inicio de Sumario y conformación de Tribunal Disciplinario por el Art. 188.I num. 12 en concurso con el Art. 187 nums. 2, 9 y 14 y Art. 186 nums. 6 y 7 de la Ley N° 025 (sanciones del Art. 208.I-III y remisiones de oficio del Art. 188.II). <b>SEGUNDO.-</b> Decretar como <b>MEDIDA PRECAUTORIA (Art. 197.I-II Ley N° 025)</b> el inventario y verificación directa in situ del Libro de Tomas de Razón 2026, Libro de Altas y Bajas y sistema SIREJ del Juzgado 4° del Trabajo sobre el NUREJ 10110331, y considerar la suspensión provisional del cargo.",
        CLAUSULA_10MB,
        "<b>OTROSÍ ÚNICO.-</b> Ratifico Domicilio Físico en Calle Colón N° 526 Of. 1 y Telemático Obligatorio en WhatsApp +591 69674560 y Ciudadanía Digital C.I. 1115682 CH. (Art. 44.I párrafo 3 Acuerdo N° 020/2018), pidiendo oficiar a Jefatura Informática TDJ Chuquisaca por logs SIREJ del NUREJ 10110331.<br/>Será Justicia.- Sucre, 27 de noviembre de 2026.",
    ]

    magis_secretaria = [
        "<b>SEÑOR(A) JUEZ(A) DISCIPLINARIO(A) DE TURNO DEL DISTRITO DE CHUQUISACA DEL CONSEJO DE LA MAGISTRATURA.-</b>",
        "<b>PROCESO DISCIPLINARIO:</b> DENUNCIA AUTÓNOMA POR DERECHO PROPIO (Art. 195.I Ley N° 025 y Art. 43 Acuerdo N° 020/2018).<br/>"
        "<b>DENUNCIADA EXCLUSIVA:</b> Lic. María Luz Álvarez Martínez — Secretaria Abogada del Juzgado de Partido 4° del Trabajo y S.S. de Sucre.<br/>"
        "<b>REFERENCIA:</b> Expediente Laboral NUREJ N° 10110331 (Causa 30/21, Cuerpos 5to al 8vo).",
        "<b>SUMA: 1. INTERPONE DENUNCIA DISCIPLINARIA AUTÓNOMA «POR SÍ SOLO» ÚNICA Y EXCLUSIVAMENTE CONTRA LA LIC. MARÍA LUZ ÁLVAREZ MARTÍNEZ POR HECHOS PROPIOS DE APOYO JUDICIAL TIPIFICADOS EN EL ARTÍCULO 187 NUMERALES 10, 14 Y 16 (FALTAS GRAVES) Y ARTÍCULO 186 NUMERALES 6 Y 7 (FALTAS LEVES) CONC. ARTÍCULOS 94.I Y 95.I DE LA LEY N° 025.- 2. SOLICITA MEDIDA PRECAUTORIA DE ARQUEO IN SITU DE LIBROS Y SIREJ WEB (ART. 197.I LEY N° 025).-</b>",
        "<b>IGNACIO PASTOR TAPIA VARGAS</b>, C.I. N° 1115682 CH., mayor de edad, hábil por derecho, con <b>Domicilio Procesal Físico</b> en Calle Colón N° 526, Planta Baja, Oficina N° 1 (Sucre) y <b>Domicilio Telemático Obligatorio</b> en WhatsApp +591 69674560, Ciudadanía Digital C.I. 1115682 CH. y correo drtapiavargas@gmail.com (Art. 44.I párrafo 3 Acuerdo N° 020/2018); compareciendo por derecho propio contra la <b>Lic. María Luz Álvarez Martínez</b> (Domicilio laboral: Secretaría del Juzgado 4° del Trabajo, Edificio TDJ Chuquisaca, Calle Ladislao Cabrera esq. Av. Venezuela s/n, Sucre), expongo y denuncio:",
        "<b>I. HECHOS PROPIOS DE SECRETARÍA Y SUBSUNCIÓN CONGRUENTE (ARTS. 94, 95, 186 Y 187 LEY N° 025).-</b><br/>"
        "<b>1) Omisión reiterada de registro en Toma de Razón en 4 Autos en blanco y carátula anacrónica (Art. 187 nums. 10 y 16 y Art. 186 nums. 6 y 7):</b> Autorizó y puso en circulación cuatro Autos con numeración en blanco (\"Auto N°: /2026\") el 03/09/2026, 26/10/2026, 10/11/2026 y 27/11/2026, y aperturó el Cuerpo 8vo con fecha impresa \"28 DE AGOSTO DE 2024 / 2021\" para actuados de noviembre de 2026 (Arts. 94.I nums. 5, 11 y 14 y 95.I nums. 1, 3 y 5 Ley N° 025).<br/>"
        "<b>2) Entrega prematura del Mandamiento N° 32/2026 en pleno plazo recursivo y retención de 3 testimonios pagados (Art. 187 nums. 10, 14 y 16):</b> Notificado el Auto de 10/11/2026 recién el 11/11/2026 (17:49), entregó prematuramente el Mandamiento N° 32/2026 ejecutado el 12, 13 y 16/11/2026 (fs. 1462 vlta.) en pleno término hábil y el mismo 12/11/2026 en que se cubrieron recaudos (Cargo 18545685), reteniendo además sin elevar tres alzadas pagadas (Timbres 17740213, 17935763 y copias de fs. 1313-1315) y remitiendo anteriormente testimonios mutilados sin anexos QR.<br/>"
        "<b>3) Mutilación de SIREJ Web, bloqueo de Lista de Partes y arrastre de dirección falsa \"Calle Colón N° 2056\" (Art. 187 num. 14 y Art. 186 nums. 6 y 7):</b> Mantuvo mutilado el portal SIREJ Web del NUREJ 10110331 (forzando ingresos vía pestaña Desarchivo en Cargos 18611738 y 18611749), bloqueó la vinculación del RPA 5571820JCSG y arrastró sin depurar el dato falso \"Calle Colón N° 2056\" (desde Cédula 10110331-62) cuando el registro SEPREC acredita Calle Colón N° 526.",
        "<b>POR TANTO:</b> Solicito: <b>PRIMERO.-</b> ADMITIR la denuncia exclusiva contra la Lic. María Luz Álvarez Martínez e iniciar proceso disciplinario por el Art. 187 nums. 10, 14 y 16 y Art. 186 nums. 6 y 7 de la Ley N° 025 (Art. 208.I-II). <b>SEGUNDO.-</b> Ordenar como <b>MEDIDA PRECAUTORIA (Art. 197.I Ley N° 025)</b> el arqueo e inventario inmediato in situ del Libro de Tomas de Razón, Libro de Altas y Bajas, cuaderno de mandamientos y SIREJ Web del Juzgado 4° del Trabajo.",
        CLAUSULA_10MB,
        "<b>OTROSÍ ÚNICO.-</b> Ratifico Domicilio Físico en Calle Colón N° 526 Of. 1 y Telemático Obligatorio en WhatsApp +591 69674560 y Ciudadanía Digital C.I. 1115682 CH.<br/>Será Justicia.- Sucre, 27 de noviembre de 2026.",
    ]

    juzgado4 = [
        "<b>SEÑORA JUEZ DE PARTIDO CUARTO DEL TRABAJO Y SEGURIDAD SOCIAL, ADMINISTRATIVO, COACTIVO FISCAL Y TRIBUTARIO DE LA CAPITAL (SUCRE).-</b>",
        "<b>REGISTRO:</b> NUREJ N° 10110331 | CAUSA N° 30/21 (CUERPO 8VO) — Impugnación contra Auto en Blanco S/N de 27/11/2026.",
        "<b>SUMA: 1. INTERPONE RECURSO DE APELACIÓN DIRECTA EN EJECUCIÓN DE SENTENCIA (ART. 206 C.P.T., ARTS. 256, 260.II Y 262.1 LEY N° 439 POR ART. 252 C.P.T., ART. 180.II C.P.E. Y SCP 0281/2013) CONTRA EL AUTO EN BLANCO S/N DE 27/11/2026.- 2. PLANTEA INCIDENTE CONCENTRADO Y AUTÓNOMO DE NULIDAD POR ORDEN DE ALLANAMIENTO SIN LEY HABILITANTE, FALTA DE FIRMA Y PODER EN MEMORIAL ADVERSO DE 17/11/2026 (ARTS. 35, 38 Y 42 CPC), DIRECCIÓN INEXISTENTE (\"CALLE COLÓN N° 2056\") Y CUARTO AUTO EN BLANCO (ARTS. 25.I, 109.II, 115.II Y 122 C.P.E.; ARTS. 17.I, 94 Y 95 LEY N° 025).- 3. FORMALIZA OPOSICIÓN EJECUTIVA POR INEJECUTABILIDAD SOCIETARIA E IMPOSIBILIDAD MATERIAL (ART. 400.II CPC; ARTS. 125, 161 Y 195 C.COM.; AUTO DE VISTA N° 131/2026 Y N° 157/2026; SCP 0140/2019-S2) Y RECOJO DE MANDAMIENTO (ART. 100 C.P.T.), EXIGIENDO AUTO INTERLOCUTORIO MOTIVADO (ARTS. 210 Y 211 CPC).-</b>",
        "<b>IGNACIO PASTOR TAPIA VARGAS</b>, C.I. N° 1115682 CH., domiciliado en Condominio Bancario Casa N° 103 (Bajo Tucsupaya), compareciendo estrictamente como socio cuotista excluido de representación desde abril de 2019 (Poder 149/2019 y Revocatoria 173/2022) bajo reserva del Artículo 195 del Código de Comercio y patrocinio del <b>Dr. Julio César Saavedra Gonzales (RPA N° 5571820JCSG)</b>, dejando constancia de que en Calle Colón N° 526 opera únicamente <b>VASER LIPO CENTER S.R.L.</b> (Matrícula SEPREC y NIT 183728027, Rep. Legal Lic. Marvin Gilmar Medrano Chamoso, Cert. SEPREC N° 1176350/2026 QR GX5X12Y891 y Poder 224/2026 QR F37moRvsfJC2); con respeto expongo y pido:",
        "<b>I. VÍA DOBLE AUTÓNOMA SIN REPOSICIÓN (ART. 1 NUMS. 6 Y 14 CPC).-</b> Sin interponer reposición, activo en plazo de 3 días hábiles: <b>1) Apelación Directa en Ejecución:</b> Contra el Auto en blanco de 27/11/2026 que ordena allanamiento y reclusión en San Roque (con riesgo mortal tras mi colapso de laringoespasmo hipóxico de 27/02/2026), pese a que el Mandamiento N° 32/2026 se ejecutó prematuramente el 12, 13 y 16/11/2026 en pleno plazo recursivo y habiéndose cubierto recaudos el 12/11/2026 (Cargo 18545685, sumado a Timbres 17740213 y 17935763) y silenciado el Cargo 18551905 de 13/11/2026. <b>2) Nulidad Constitucional y Procesal:</b> Por carecer el memorial adverso de 17/11/2026 de firma de Marcela Vargas y de poder notariado especial de los abogados Tárraga y Cueto (Arts. 35, 38 y 42 CPC), contradecir las 3 actas del Sgto. 2° Sergio Cuéllar Téllez (fs. 1462 vlta., que jamás refieren negativa a abrir), ordenar allanamiento sin ley habilitante (Art. 25.I y 122 CPE; SC 0910/2005-R y SC 1365/2005-R) sobre la dirección falsa \"calle Colón N° 2056\" y omitir número en Toma de Razón. <b>3) Oposición Ejecutiva (Art. 400.II CPC):</b> Por inmunidad societaria (Art. 195 C.Com., Art. 7.7 CADH, SCP 0140/2019-S2, Autos de Vista N° 131/2026 y N° 157/2026), imposibilidad contable SIN/ASFI de bancarizar Bs. 111.426,31 sin NIT, e imposibilidad biológica (Terapia VAC, ejecutoria penal 12/10/2026 CUD 101102012300920 y Declaración Jurada de Fernanda Salazar de 10/07/2024).",
        "<b>POR TANTO:</b> Solicito mediante <b>AUTO INTERLOCUTORIO MOTIVADO (Arts. 210-211 CPC)</b>: <b>PRIMERO.-</b> Conceder la <b>APELACIÓN DIRECTA</b> ante la Sala Social en efecto suspensivo constitucional o acumulada a las alzadas con recaudos pagados. <b>SEGUNDO.-</b> Declarar <b>PROBADO EL INCIDENTE DE NULIDAD</b> dejando sin efecto el Auto en blanco de 27/11/2026. <b>TERCERO.-</b> Declarar <b>PROBADA LA OPOSICIÓN EJECUTIVA (Art. 400.II CPC)</b> y ordenar como Medida Precautoria sin contracautela (Art. 320.4 CPC y Art. 100 CPT) la abstención o <b>RECOJO EN EL DÍA</b> de todo mandamiento.",
        CLAUSULA_10MB,
        "<b>OTROSÍES.-</b> <b>1ro:</b> Certifíquese en 24h el Libro de Tomas de Razón sobre los 4 Autos en blanco y si los abogados adversos poseen poder especial para pedir allanamientos. <b>2do:</b> Dejo constancia de depósito simultáneo de Dossier Espejo con todas las pruebas QR ante la Sala Social y Administrativa y denuncias ante el Consejo de la Magistratura, vinculándose en el día el RPA 5571820JCSG en SIREJ Web. <b>3ro:</b> Domicilio telemático obligatorio en Casillero RPA 5571820JCSG, WhatsApp +591 69674560 y +591 76123237, y Ciudadanía Digital C.I. 1115682 CH.<br/>Será Justicia.- Sucre, 27 de noviembre de 2026.",
    ]

    sala_social = [
        "<b>SEÑORES PRESIDENTE Y VOCALES DE LA SALA SOCIAL Y ADMINISTRATIVA DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA.-</b>",
        "<b>ORIGEN:</b> Juzgado 4° del Trabajo y S.S. de Sucre | <b>NUREJ:</b> 10110331 (Causa 30/21) | <b>VÍA DIRECTA:</b> Arts. 279, 280, 281.II y 262.2 Ley N° 439 y Art. 17.I-II Ley N° 025.",
        "<b>SUMA: 1. INTERPONE DIRECTAMENTE RECURSO DE COMPULSA Y CONMINATORIA DE ELEVACIÓN POR RETENCIÓN Y BLOQUEO DE ALZADAS CON RECAUDOS PAGADOS (ARTS. 279-281.II Y 263 CPC).- 2. DENUNCIA INDUCCIÓN EN ERROR INVOLUNTARIO A LA SALA SOCIAL POR ANTERIOR REMISIÓN DE TESTIMONIOS MUTILADOS SIN ANEXOS DE FE PÚBLICA QR Y BLOQUEO EN SIREJ WEB.- 3. DEPOSITA EN RESGUARDO ESPEJO RESUMEN DE MEMORIALES SIREJ SALTADOS Y PRUEBAS QR (FRACCIONADAS BAJO 10 MB), PIDIENDO SANEAMIENTO DE OFICIO (ART. 17.I LEY N° 025; SCP 0450/2012; AUTOS DE VISTA N° 131/2026 Y N° 157/2026) Y ABSTENCIÓN EJECUTIVA.-</b>",
        "<b>IGNACIO PASTOR TAPIA VARGAS</b>, C.I. N° 1115682 CH., como socio cuotista excluido desde abril de 2019 bajo reserva del Artículo 195 del Código de Comercio y patrocinio del <b>Dr. Julio César Saavedra Gonzales (RPA N° 5571820JCSG)</b>, ante Vuestras Autoridades con respeto expongo y pido:",
        "<b>I. ESCLARECIMIENTO LEAL DE LA MUTILACIÓN DE TESTIMONIOS Y BLOQUEO DE RECURSOS DOCUMENTADOS.-</b> Conforme se denunció hoy ante el Consejo de la Magistratura (bajo inventario precautorio Art. 197.I Ley N° 025), en gestiones previas Secretaría del Juzgado 4° indujo en error a esta Sala elevando textos breves de mis incidentes DESPOJADOS de sus anexos de fe pública QR (razón por la cual mis escritos previos parecían carecer de respaldo). Posteriormente, cuando incorporé la prueba plena QR (Cert. SEPREC 1176350/2026 QR GX5X12Y891, Poderes 149/2019 y 224/2026, Revocatoria 173/2022 y Autos de Vista N° 131/2026 y N° 157/2026), el Juzgado 4° bloqueó la subida de TODAS mis alzadas pese a estar pagados los recaudos (Timbres 17740213 y 17935763, copias fs. 1313-1315 y Cargo 18545685 de 12/11/2026), silenció el Cargo 18551905 de 13/11/2026, colisionó/mutiló el NUREJ 10110331 en SIREJ Web (obligando a ingresar Cargos 18611738 y 18611749 por Desarchivo) y emitió hoy viernes un cuarto Auto en blanco ordenando ALLANAMIENTO sin ley habilitante sobre \"calle Colón N° 2056\" (dirección falsa frente a Calle Colón N° 526).",
        "<b>POR TANTO:</b> Solicito a Vuestras Autoridades: <b>PRIMERO.-</b> Conminar en 24 horas (Art. 281.II CPC) a la Jueza 4° del Trabajo a elevar el expediente original íntegro NUREJ 10110331 con todas las alzadas pagadas. <b>SEGUNDO.-</b> Disponer la abstención provisional inmediata de todo mandamiento de apremio y allanamiento emergente del Auto en blanco de 27/11/2026 en tanto se revise el cuaderno completo con el Dossier Espejo QR hoy depositado. <b>TERCERO.-</b> Ejercer saneamiento de oficio (Art. 17.I Ley N° 025, SCP 0450/2012, SCP 0140/2019-S2 y Autos de Vista N° 131/2026 y N° 157/2026), anulando los autos en blanco y excluyendo de coerción personal al socio cuotista.",
        CLAUSULA_10MB,
        "<b>OTROSÍ ÚNICO.-</b> Adjunto Dossier Espejo de Cargos SIREJ, Boletas Disciplinarias y Pruebas QR en tomos menores a 10 MB, señalando domicilio telemático en Casillero RPA 5571820JCSG, WhatsApp +591 69674560 y +591 76123237, y Ciudadanía Digital C.I. 1115682 CH.<br/>Será Justicia.- Sucre, 27 de noviembre de 2026.",
    ]

    return {
        "01_MAGISTRATURA_JUEZA_OLGA_VALDA_10110331.pdf": (magis_jueza, firma_unipersonal, False),
        "02_MAGISTRATURA_SECRETARIA_MARIA_LUZ_10110331.pdf": (magis_secretaria, firma_unipersonal, False),
        "03_JUZGADO4_APELACION_NULIDAD_OPOSICION_10110331.pdf": (juzgado4, firma_patrocinio, True),
        "04_SALA_SOCIAL_COMPULSA_ESPEJO_10110331.pdf": (sala_social, firma_patrocinio, True),
    }


def imagen_a_pdf_bytes(img_path: Path) -> bytes:
    buf = BytesIO()
    c = canvas.Canvas(buf, pagesize=OFICIO_BO)
    img = ImageReader(str(img_path))
    iw, ih = img.getSize()
    escala = min((OFICIO_BO[0] - 64.0) / iw, (OFICIO_BO[1] - 64.0) / ih)
    nw, nh = iw * escala, ih * escala
    c.drawImage(img, (OFICIO_BO[0] - nw) / 2.0, (OFICIO_BO[1] - nh) / 2.0, width=nw, height=nh, preserveAspectRatio=True, mask="auto")
    c.showPage()
    c.save()
    return buf.getvalue()


def particionar_anexos_bajo_9_5mb() -> list[Path]:
    """Toma todos los PDFs/JPGs de 00_ANEXOS_QR/10110331 y los divide automáticamente en tomos < 9.4 MB."""
    fuentes = []
    base_qr = DIR_ANEXOS / "anexo_laboral_srl_qr.pdf"
    if base_qr.exists():
        fuentes.append(base_qr)
    if DIR_ANEXOS_CASO.exists():
        for f in sorted(DIR_ANEXOS_CASO.iterdir()):
            if f.is_file() and f.suffix.lower() in {".pdf", ".jpg", ".jpeg", ".png"}:
                fuentes.append(f)

    if not fuentes:
        return []

    paginas_unitarias: list[bytes] = []
    for src in fuentes:
        if src.suffix.lower() == ".pdf":
            reader = PdfReader(str(src))
            for pg in reader.pages:
                w = PdfWriter()
                w.add_page(pg)
                b = BytesIO()
                w.write(b)
                paginas_unitarias.append(b.getvalue())
        else:
            paginas_unitarias.append(imagen_a_pdf_bytes(src))

    tomos_creados: list[Path] = []
    writer_actual = PdfWriter()
    num_tomo = 1
    max_bytes = int(MAX_MB_SIREJ * 1024 * 1024)

    for pg_bytes in paginas_unitarias:
        prueba = PdfWriter()
        for p_prev in writer_actual.pages:
            prueba.add_page(p_prev)
        prueba.append(PdfReader(BytesIO(pg_bytes)))
        buf_test = BytesIO()
        prueba.write(buf_test)

        if buf_test.tell() > max_bytes and len(writer_actual.pages) > 0:
            ruta_t = DIR_OUT / f"05_ANEXO_QR_TOMO_{num_tomo:02d}_BAJO_10MB.pdf"
            with open(ruta_t, "wb") as fo:
                writer_actual.write(fo)
            tomos_creados.append(ruta_t)
            num_tomo += 1
            writer_actual = PdfWriter()
            writer_actual.append(PdfReader(BytesIO(pg_bytes)))
        else:
            writer_actual = prueba

    if len(writer_actual.pages) > 0:
        ruta_t = DIR_OUT / f"05_ANEXO_QR_TOMO_{num_tomo:02d}_BAJO_10MB.pdf"
        with open(ruta_t, "wb") as fo:
            writer_actual.write(fo)
        tomos_creados.append(ruta_t)

    return tomos_creados


def ejecutar_relevo_carbon():
    print("# >>> INICIO [CARBON | RELEVO_CONTROLADO_10110331]")
    DIR_OUT.mkdir(parents=True, exist_ok=True)
    generados = []

    for nombre_pdf, (parrafos, firma, membrete) in textos_paquete_10110331().items():
        ruta = DIR_OUT / nombre_pdf
        renderizar_pdf_oficio(ruta, parrafos, firma, con_membrete=membrete)
        generados.append(ruta)

    tomos_qr = particionar_anexos_bajo_9_5mb()
    generados.extend(tomos_qr)

    msg_wa = (
        "Estimado(a) funcionario(a) judicial del Juzgado 4° del Trabajo de Sucre (NUREJ 10110331 - Causa 30/21):\n"
        "Por igualdad y bilateralidad telemática (Arts. 72.IV, 82 y 83.II Ley N° 439; Ley N° 164; Ley N° 1080 y SCP 0114/2025-S2), "
        "remito por este canal oficial de notificación el cotejo y Boletas SIREJ de las actuaciones ingresadas en plazo legal contra "
        "el Auto en blanco de 27/11/2026 (fraccionadas bajo 10 MB para lectura óptica QR) ante este Juzgado, ante la Sala Social "
        "(Compulsa y Dossier Espejo QR) y ante el Consejo de la Magistratura (Art. 197.I Ley N° 025). Estando impugnado sin ejecutoria "
        "el referido Auto frente a un SIREJ Web mutilado, solicito pasar a conocimiento inmediato de Secretaría y Despacho.\n"
        "Atte. Dr. Ignacio Pastor Tapia Vargas (C.I. 1115682 CH.) | Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG)"
    )
    ruta_wa = DIR_OUT / "06_MENSAJE_CORTO_WHATSAPP_COTEJO.txt"
    ruta_wa.write_text(msg_wa, encoding="utf-8")
    subprocess.run(["pbcopy"], input=msg_wa.encode("utf-8"), check=False)

    resumen_archivos = []
    for g in generados:
        mb = g.stat().st_size / (1024 * 1024)
        resumen_archivos.append({"archivo": g.name, "peso_mb": round(mb, 3), "sha256": sha256_file(g)})
        print(f"  [OK <10MB] {g.name} ({mb:.2f} MB)")

    manifiesto = {
        "trace_uuid": TRACE_UUID,
        "orquestador_activo": "CARBON_CON_FRENO_MECANICO",
        "relevo_desde": "CLAUDE",
        "neon_ultra_high_tocado": False,
        "timestamp_utc": datetime.now(timezone.utc).isoformat(),
        "archivos_listos": resumen_archivos,
    }
    ruta_json = DIR_OUT / "HANDOFF_CARBON_2572dcdb.json"
    ruta_json.write_text(json.dumps(manifiesto, indent=2, ensure_ascii=False), encoding="utf-8")

    # Espejar a Google Drive si está montado para mantener sincronizado a Gemini Web
    puente_drive = detectar_puente_drive()
    if puente_drive:
        puente_drive.mkdir(parents=True, exist_ok=True)
        for item in DIR_OUT.iterdir():
            if item.is_file():
                shutil.copy2(item, puente_drive / item.name)
        print(f"  [SINCRONIZADO EN GOOGLE DRIVE] {puente_drive}")

    ag_brain = HOME / ".gemini" / "antigravity" / "brain" / TRACE_UUID
    if ag_brain.exists():
        shutil.copy2(ruta_json, ag_brain / "HANDOFF_CARBON_2572dcdb.json")

    print(f"  [CARPETA LISTA] {DIR_OUT}")
    print("# <<< FIN [CARBON | RELEVO_CONTROLADO_10110331]")
    sys.exit(0)  # CORTE DURO ANTI-FORREST GUMP


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--abrir-finder", action="store_true", help="Abre la carpeta generada al terminar")
    args = parser.parse_args()
    if args.abrir_finder:
        DIR_OUT.mkdir(parents=True, exist_ok=True)
        subprocess.Popen(["open", str(DIR_OUT)])
    ejecutar_relevo_carbon()
