#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
compilar_enmienda_24h_carla_03dic2026.py

Compila el Memorial Maestro Dual (Físico OGP A4 Arial 13 pt + DOCX editable +
SIREJ-WEB Firmado < 1.85 MB con Anexos AV 223/2026, SEPREC, AV 131/2026 y
Comprobante de Bloqueo SIREJ) para:
  NUREJ 10209417 — Carla Valeria Loayza Reyes Ortiz (Causa N° 47/2026)
  Juzgado 3° de Partido del Trabajo y Seguridad Social de Sucre

Cumple estrictamente:
- Genuine macOS Arial 13 pt (/System/Library/Fonts/Supplemental/Arial*.ttf)
- A4 (210 x 297 mm) blanco, negro y escala de grises
- Margen superior Página 1: 5,0 cm libre para sello/adhesivo SIREJ
- Margen superior Páginas 2+: 4,6 cm (cintillo NUREJ debajo de ~3,7 cm blanco)
- Márgenes laterales e inferior simétricos: 3,0 cm; número de página centrado abajo
- Incrusta la captura oficial de pantalla del bloqueo SIREJ del abogado (03/12/2026)
  en escala de grises de alto contraste + 4 códigos QR verificables en 3 segundos
- Genera además el .docx editable en Arial 13 pt y el Markdown completo para cerebro_sirej.db
"""

from __future__ import annotations

import hashlib
import json
import shutil
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from PIL import Image, ImageEnhance, ImageOps
from pypdf import PdfReader, PdfWriter
import qrcode
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.pdfmetrics import registerFontFamily
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    BaseDocTemplate,
    Frame,
    Image as RLImage,
    KeepTogether,
    NextPageTemplate,
    PageTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
)

TZ_BO = ZoneInfo("America/La_Paz")
W, H = A4

BASE_DIR = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
ROJA_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
OUT_DIR = BASE_DIR / "31_CARLA_10209417_ENMIENDA_COMPLEMENTACION_24H_BLOQUEO_SIREJ_03DIC2026"
SIREJ_OUT_DIR = BASE_DIR / "02_FIRMADOS_LISTOS" / "ENVIO_CARLA_ENMIENDA_24H_SENTENCIA66_03DIC2026"
ASSETS_TMP = OUT_DIR / "_assets_tmp"

SCREENSHOT_SRC = Path(
    "/Users/kuchimac/.gemini/antigravity/brain/ed003785-207e-4215-a01a-99e6344f163a/.user_uploaded/media_1796313074439_71b8b0f1.jpg"
)
RECIBO_BLOQUEO_02DIC = Path(
    "/Users/kuchimac/CONSORCIO_SIREJ_MASTER/03_CARGOS_ENVIADOS/ENVIOS_02_DIC_2026_SANEAMIENTO_AV223_6_LABORALES/"
    "RECIBO_OFICIAL_SIREJ_06_J3_CARLA_LOAYZA_SANEAMIENTO_AV223__NUREJ_10209417__REG_20261202_150947_A4.pdf"
)
ANEXO_AV223 = BASE_DIR / "20_VICTORIA_AV223_SANEAMIENTO_6_LABORALES_02DIC2026/_tmp_build/anexo_compacto_av223_seprec_av131.pdf"

SIG_MARVIN_SRC = BASE_DIR / "16_DOSSIER_NULIDAD_CUADERNO_PARALELO_SARAH_LOAYZA_10169733_01DIC2026/04_FIRMAS_NITIDAS_SOCIETARIAS/sig_marvin_spotless.png"
SIG_TAPIA_SRC = BASE_DIR / "00_ANEXOS_QR/firmas_escaneadas/clean_tapia_firma_huella.png"
SIG_ABOG_SRC = BASE_DIR / "00_ANEXOS_QR/firmas_escaneadas/clean_abogado_saavedra_sello.png"

FONT_DIR = Path("/System/Library/Fonts/Supplemental")
pdfmetrics.registerFont(TTFont("Arial", str(FONT_DIR / "Arial.ttf")))
pdfmetrics.registerFont(TTFont("Arial-Bold", str(FONT_DIR / "Arial Bold.ttf")))
pdfmetrics.registerFont(TTFont("Arial-Italic", str(FONT_DIR / "Arial Italic.ttf")))
pdfmetrics.registerFont(TTFont("Arial-BoldItalic", str(FONT_DIR / "Arial Bold Italic.ttf")))
registerFontFamily("Arial", normal="Arial", bold="Arial-Bold", italic="Arial-Italic", boldItalic="Arial-BoldItalic")

# Styles — Genuine Arial 13 pt (A4 B/N/grises)
st_nurej_box = ParagraphStyle(
    "NB",
    fontName="Arial-Bold",
    fontSize=12.6,
    leading=15.6,
    alignment=TA_LEFT,
    backColor=colors.HexColor("#EFEFEF"),
    borderColor=colors.black,
    borderWidth=0.8,
    borderPadding=(5, 7, 5, 7),
    spaceAfter=6,
)
st_dest = ParagraphStyle("D", fontName="Arial-Bold", fontSize=13.0, leading=16.2, alignment=TA_LEFT, spaceAfter=5)
st_suma = ParagraphStyle(
    "S",
    fontName="Arial-Bold",
    fontSize=11.4,
    leading=13.9,
    alignment=TA_JUSTIFY,
    backColor=colors.HexColor("#F3F3F3"),
    borderColor=colors.HexColor("#222222"),
    borderWidth=0.6,
    borderPadding=(4.5, 6.5, 4.5, 6.5),
    spaceBefore=2,
    spaceAfter=5,
)
st_h = ParagraphStyle(
    "H",
    fontName="Arial-Bold",
    fontSize=12.8,
    leading=15.8,
    alignment=TA_LEFT,
    backColor=colors.HexColor("#E7E7E7"),
    borderColor=colors.HexColor("#555555"),
    borderWidth=0.4,
    borderPadding=(3.5, 6, 3.5, 6),
    spaceBefore=7,
    spaceAfter=4,
    keepWithNext=True,
)
st_sub = ParagraphStyle(
    "SUB",
    fontName="Arial-Bold",
    fontSize=12.8,
    leading=15.8,
    alignment=TA_LEFT,
    spaceBefore=5,
    spaceAfter=3,
    keepWithNext=True,
)
st_p = ParagraphStyle("P", fontName="Arial", fontSize=13.0, leading=16.2, alignment=TA_JUSTIFY, spaceAfter=4.5)
st_bullet = ParagraphStyle(
    "B",
    fontName="Arial",
    fontSize=12.8,
    leading=15.8,
    alignment=TA_JUSTIFY,
    leftIndent=14,
    firstLineIndent=-10,
    spaceAfter=3.8,
)
st_cap = ParagraphStyle(
    "CAP",
    fontName="Arial-Italic",
    fontSize=10.2,
    leading=13.0,
    alignment=TA_CENTER,
    textColor=colors.HexColor("#222222"),
    spaceBefore=2,
    spaceAfter=6,
)
st_tbl_h = ParagraphStyle("TH", fontName="Arial-Bold", fontSize=9.6, leading=11.8, alignment=TA_CENTER)
st_tbl_c = ParagraphStyle("TC", fontName="Arial", fontSize=9.3, leading=11.6, alignment=TA_LEFT)
st_qr_lbl = ParagraphStyle("QL", fontName="Arial", fontSize=8.4, leading=10.4, alignment=TA_CENTER)
st_fecha = ParagraphStyle("F", fontName="Arial-Bold", fontSize=13.0, leading=16.0, alignment=TA_CENTER, spaceBefore=8, spaceAfter=8)
st_sig = ParagraphStyle("SG", fontName="Arial", fontSize=9.2, leading=11.3, alignment=TA_CENTER)


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def optimizar_firma(src: Path, dst: Path) -> Path:
    im = Image.open(src)
    if im.mode in ("RGBA", "LA"):
        bg = Image.new("RGB", im.size, (255, 255, 255))
        bg.paste(im, mask=im.split()[-1])
        im = bg
    im = ImageOps.grayscale(im)
    im.thumbnail((360, 180), Image.Resampling.LANCZOS)
    im.save(dst, format="PNG", optimize=True)
    return dst


def preparar_captura_bloqueo(src: Path, dst: Path) -> Path:
    im = Image.open(src).convert("RGB")
    gray = ImageOps.grayscale(im)
    gray = ImageEnhance.Contrast(gray).enhance(1.22)
    gray = ImageEnhance.Sharpness(gray).enhance(1.30)
    # Add crisp thin black border for clean B/N print framing
    bordered = ImageOps.expand(gray, border=3, fill=20)
    bordered.save(dst, format="JPEG", quality=88, optimize=True)
    return dst


def crear_qr(url: str, dst: Path) -> Path:
    qr = qrcode.QRCode(
        version=None,
        error_correction=qrcode.constants.ERROR_CORRECT_M,
        box_size=8,
        border=2,
    )
    qr.add_data(url)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white").convert("L")
    img.save(dst, format="PNG", optimize=True)
    return dst


# =============================================================================
# CONTENIDO FORENSE COMPLETO DEL MEMORIAL (100% VERIFICADO G1-G4)
# =============================================================================
NUREJ_BOX = (
    "NUREJ: 10209417  |  CAUSA N° 47/2026 (citada erróneamente como «EXP. 62/2024» en Sentencia 66/2026)  |  "
    "BENEFICIOS SOCIALES — CARLA VALERIA LOAYZA REYES ORTIZ"
)

DESTINATARIO = (
    "SEÑORA JUEZ DEL JUZGADO DE PARTIDO TERCERO DEL TRABAJO, SEGURIDAD SOCIAL, "
    "ADMINISTRATIVO, COACTIVO FISCAL Y TRIBUTARIO DE LA CAPITAL (SUCRE — CHUQUISACA)"
)

SUMA = (
    "SUMA: 1) INTERPONE EN TÉRMINO FATAL DE 24 HORAS SOLICITUD DE EXPLICACIÓN, COMPLEMENTACIÓN Y ENMIENDA "
    "CONTRA LA SENTENCIA N° 66/2026 (NOTIFICADA HOY 03/12/2026 A HRS. 11:24:10, CÉDULA N° 10209417-52) CON "
    "EFECTO SUSPENSIVO AUTOMÁTICO DEL PLAZO DE APELACIÓN (ART. 226.III–IV LEY N° 439 Y ART. 204 CPT) SOBRE DIEZ "
    "(10) PUNTOS OBJETIVOS, ARITMÉTICOS Y PROCESALES; "
    "2) ADJUNTA E INCRUSTA CAPTURA EN VIVO (03/12/2026) Y COMPROBANTE OFICIAL DE BLOQUEO DEL SISTEMA SIREJ-WEB "
    "(02/12/2026 HRS. 15:09:47) QUE ACREDITAN QUE EL ABOGADO PATROCINANTE (RPA 5571820JCSG) CARECE DE ACCESO AL "
    "CASILLERO (CASILLERO: FALSE — «USTED NO ESTA REGISTRADO COMO PATROCINANTE/PARTE»), EXIGIENDO SU HABILITACIÓN "
    "INMEDIATA Y NOTIFICACIÓN TELEMÁTICA EFECTIVA (ART. 84 CPC, WHATSAPP Y CIUDADANÍA DIGITAL); "
    "3) DENUNCIA MANIPULACIÓN E INSERCIÓN RETROACTIVA EN SIREJ EN FLAGRANCIA HOY 03/12/2026 (10:29 VS 11:52 — "
    "INYECCIÓN 22 DÍAS DESPUÉS DE 18541055 SIN PDF Y 18541943 DE LA ACTORA, MÁS EDITAR DIRECCIONES 11:29:41 SIN "
    "HABILITAR CASILLERO, FRENTE A 7 MEMORIALES SIREJ-WEB INVISIBLES Y CARGO 18563088 HTTP 500); "
    "4) ARTICULA INCIDENTE DE NULIDAD ABSOLUTA DE OBRADOS Y REPOSICIÓN ATEMPORAL EN CUALQUIER ESTADO (ARTS. 95, "
    "105–106, 226.II, 227 Y 253.II CPC; ART. 17.I LEY N° 025; SCP 0450/2012) POR DESACATO AL AUTO DE VISTA N° "
    "223/2026 (27/11/2026, SALA SOCIAL 1ª), AUTO DE VISTA FIRME N° 131/2026, 22 ACTUADOS MUTILADOS O SIN NÚMERO "
    "(«NUREJ: 10»), DOBLE CONFESIÓN DE LA ACTORA EN 18541943 Y 18529351, E INEJECUTABILIDAD DE LA «NADA JURÍDICA»; "
    "5) DESPLIEGA VERIFICACIÓN CRIPTOGRÁFICA QR EN 3 SEGUNDOS (ART. 78 LEY N° 164 Y LEY N° 1080) CON BÓVEDA "
    "ÍNTEGRA EN HTTPS://APPLE-TECHNOLOGY.COM/10209417.HTML Y PERSONERÍA REGISTRAL SEPREC; "
    "6) EXIGE AUTO INTERLOCUTORIO MOTIVADO Y NUMERADO EN LIBRO DE TOMAS DE RAZÓN (ARTS. 210–211 CPC; ART. 94.I "
    "LEY N° 025), CON RESERVA EXPRESA DE APELACIÓN EN EFECTO SUSPENSIVO (ART. 205 CPT), EXPRESIÓN DE AGRAVIOS DE "
    "LAS TRES (3) APELACIONES EN EFECTO DIFERIDO (ART. 264.II CPC) Y REMISIÓN DE COMPULSA RETENIDA (10/11/2026)."
)

EXORDIO = (
    "<b>VASER LIPO CENTER S.R.L.</b>, sociedad comercial legalmente constituida e inscrita ante el Servicio "
    "Plurinacional de Registro de Comercio (SEPREC) con Matrícula de Comercio y NIT N° <b>183728027</b>, Capital "
    "Social de Bs. 1.355.200,00 y domicilio legal en Calle Colón N° 526 de esta ciudad de Sucre, representada "
    "legalmente por el <b>Lic. Marvin Gilmar Medrano Chamoso</b> (C.I. N° 12740296, hábil por derecho), conforme "
    "al <b>Testimonio de Poder N° 224/2026</b> (Código QR DIRNOPLU: <b>F37moRvsfJC2</b>) y al <b>Certificado "
    "Específico SEPREC N° 1176350/2026</b> (Código QR: <b>GX5X12Y891</b>), en sucesión registral del anterior "
    "representante Rolando Germán Tapia Vargas (Poder N° 149/2019, Cert. SEPREC N° 1063112/2026 QR: "
    "<b>P06LR4CPOY</b>); conjuntamente y <i>ad cautelam</i>, bajo expresa, formal e irrestricta reserva del velo "
    "societario y de la limitación legal de responsabilidad patrimonial del socio cuotista no administrador "
    "(<b>Art. 195 del Código de Comercio</b>, <b>SCP 0140/2019-S2</b>, <b>Auto de Vista Firme N° 131/2026</b> de "
    "02/09/2026 y <b>Auto de Vista N° 223/2026</b> de 27/11/2026 de la Sala Social Primera de Chuquisaca, Tomo XXXI, "
    "fs. 133–136), el <b>Dr. Ignacio Pastor Tapia Vargas</b> (C.I. N° 1115682 CH.), sin convalidar en modo alguno "
    "legitimación pasiva personal ni defecto alguno de citación, notificación o bloqueo telemático, patrocinados por "
    "el <b>Dr. Julio César Saavedra Gonzales</b> (RPA N° <b>5571820JCSG</b>, ICACH N° 4582), ante Su Autoridad con "
    "el debido respeto exponemos, probamos y pedimos:"
)

CAP1_INTRO = (
    "Hoy jueves <b>03 de diciembre de 2026 a horas 11:24:10</b>, conforme consta en el registro del sistema SIREJ "
    "(actuado <b>id=18640736</b>, usuario <b>RFA00</b>, <b>Cédula de Notificación N° 10209417-52</b>, "
    "<b>idnotificacion=4450841</b>), recién se ha practicado la primera notificación formal con la <b>Sentencia N° "
    "66/2026</b> (18 páginas, sin firmas ni sellos en su archivo digital), pese a que dicho fallo fue cargado en el "
    "sistema el 17/11/2026 a hrs. 10:51:36, fechado 01/12/2026 y remitido preliminarmente en hoja de carátula "
    "incompleta sin acceso al casillero SIREJ del abogado patrocinante. En consecuencia, encontrándonos dentro del "
    "<b>plazo perentorio de veinticuatro (24) horas</b> previsto por el <b>Art. 226 Parágrafo III de la Ley N° 439</b> "
    "(aplicable por remisión expresa del <b>Art. 252 del Código Procesal del Trabajo</b>) y el <b>Art. 204 CPT</b> "
    "—término que vence el día viernes <b>04 de diciembre de 2026 a horas 11:24</b>—, interponemos formal "
    "<b>SOLICITUD DE EXPLICACIÓN, COMPLEMENTACIÓN Y ENMIENDA</b>, dejando constancia expresa de que su presentación "
    "oportuna produce de pleno derecho el <b>EFECTO SUSPENSIVO AUTOMÁTICO DEL PLAZO PARA INTERPONER RECURSO DE "
    "APELACIÓN</b> (<b>Art. 226 Parágrafo IV de la Ley N° 439</b>), el cual recién volverá a computarse a partir "
    "de la notificación íntegra, válida y con casillero SIREJ habilitado del Auto Complementario motivado que "
    "resuelva los siguientes <b>DIEZ (10) PUNTOS OBJETIVOS, ARITMÉTICOS Y PROCESALES</b>:"
)

PUNTOS_10 = [
    (
        "<b>1. Anacronismo de 14,43 días entre registro SIREJ (17/11/2026) y fecha impresa (01/12/2026), más "
        "ausencia absoluta de firmas y sellos:</b> En el historial SIREJ la <b>SENTENCIA (-)</b> figura cargada el "
        "<b>17/11/2026 a horas 10:51:36</b> (<b>id=18563659</b>, usuario <b>BVG00</b>), exactamente <b>51 minutos "
        "después</b> del ingreso físico de nuestro memorial <b>Cargo SIREJ N° 18563088</b> (17/11/2026 a hrs. "
        "10:00:18); sin embargo, en la <b>Página 18</b> del PDF se consigna como fecha de emisión <i>«el primer día "
        "del mes de diciembre del año dos mil veintiséis»</i> (<b>01/12/2026</b>), fue devuelta de despacho a "
        "Secretaría recién el <b>01/12/2026 a horas 18:27:43</b> (<b>id=18631409</b>, fuera de horario judicial), "
        "recién apareció en casillero hoy 03/12/2026 y el archivo digital carece de firma y sello de la Juez y del "
        "Secretario. <b>Solicitamos explicación expresa</b> sobre cuál es la fecha auténtica de pronunciamiento y "
        "por qué el sistema refleja una emisión del 17/11/2026 con texto datado el 01/12/2026."
    ),
    (
        "<b>2. Copia-pega de expediente ajeno («EXP. 62/2024») y errores materiales en las 18 páginas:</b> La "
        "<b>Página 1</b> consigna <b>«EXP. 62/2024»</b> (número de expediente extraño; la causa real es <b>47/2026</b>) "
        "y <b>«COACTVO»</b>; asimismo, el encabezado repetido en las <b>18 páginas</b> reza <i>«PARTES: CARLA "
        "VALERIA REYES ORTIZ C/ CLINA VASER LIPO CENTER»</i>, suprimiendo el apellido paterno <b>LOAYZA</b>, "
        "adulterando el sustantivo como <b>«CLINA»</b> y omitiendo la razón social real <b>VASER LIPO CENTER S.R.L.</b> "
        "(NIT/SEPREC 183728027). <b>Solicitamos enmienda material</b> y aclaración de estos datos identificativos."
    ),
    (
        "<b>3. Dos decretos rotos sin firma pegados al pie de la Página 18 y omisión de resolver el Cargo 18563088 "
        "(17/11/2026) y los 7 memoriales SIREJ-WEB:</b> Debajo de <i>«Regístrese.-»</i> en la <b>Página 18</b> "
        "aparecen adheridos dos proveídos anómalos sin firma, sin individualización de memorial y sin asiento propio "
        "en SIREJ: a) <i>«Sucre, 01 de diciembre de 2026 — De la revisión del cuaderno procesal y constatado que los "
        "hechos señalados ya fueron, ser rechaza el mismo.»</i> (frase gramaticalmente amputada y con error <i>«ser "
        "rechaza»</i>); y b) <i>«Sucre, 01 de diciembre de 2026 — Estese al estado del proceso.»</i>. "
        "<b>Solicitamos explicación y complementación expresa</b> indicando: (i) a qué memoriales exactos pretenden "
        "corresponder esos dos decretos pegados dentro de la Sentencia; (ii) por qué jamás se resolvió el memorial "
        "<b>Cargo SIREJ N° 18563088</b> (17/11/2026 hrs. 10:00:18, Enmienda 24h suspensiva contra el Auto N° 639 y "
        "multa de Bs. 1.000, hoy roto con error <b>HTTP 500</b> en SIREJ) antes de dictar sentencia; y (iii) por qué "
        "se omitió pronunciamiento sobre los <b>7 memoriales remitidos vía SIREJ-WEB</b> entre el 26/11 y el 02/12/2026."
    ),
    (
        "<b>4. Incongruencia subjetiva absoluta entre el Auto de Admisión s/n de 22/07/2026 (#04) y el POR TANTO "
        "de la Sentencia (#58), en contradicción con el Auto de 26/08/2026 (#14), las confesiones de Carla Loayza "
        "y el Auto de Vista N° 223/2026:</b> El <b>Auto de Admisión s/n de 22/07/2026</b> (fs. 9 vta.) admitió la "
        "demanda <b>únicamente contra la persona natural IGNACIO PASTOR TAPIA VARGAS</b>. En su propio memorial "
        "<b>Cargo 18541943</b> (11/11/2026, Pág. 1 —inyectado hoy 03/12 al SIREJ—), la actora vuelve a confesar que "
        "su demanda fue <i>«instaurada en contra de IGNACIO PASTOR TAPIA VARGAS»</i> (y en <b>Cargo 18529351</b> de "
        "09/11/2026 reiteró que nunca demandó a la S.R.L.). Pese a ello —y pese a haber expulsado expresamente al "
        "representante legal <b>Lic. Marvin Gilmar Medrano Chamoso</b> mediante los decretos mutilados <b>«NUREJ: 10»</b> "
        "de <b>22/10/2026 (#39)</b> y <b>04/11/2026 (#47)</b> declarando que <i>«no es parte del presente proceso»</i>—, "
        "el <b>POR TANTO (Pág. 18)</b> condena sorpresivamente a <b>«CLINICA VASER LIPO CENTER, REP. POR IGNACIO "
        "PASTOR TAPIA VARGAS»</b>, nombre de fantasía sin personalidad jurídica y representación legalmente falsa "
        "(<b>SEPREC 1176350/2026</b>, <b>Poder 224/2026</b>, <b>AV N° 131/2026</b> y <b>AV N° 223/2026</b> de "
        "27/11/2026). <b>Solicitamos explicación y enmienda</b> sobre cómo puede condenarse a un ente jamás admitido "
        "ni citado y atribuirse una representación legal extinguida y desmentida por el Registro de Comercio."
    ),
    (
        "<b>5. Contradicción de fojas de la demanda (fs. 2–9 vs. fs. 9–18) y cita de fojas fantasma inexistentes "
        "(«Fs. 72-770» y «Fs. 771-781»):</b> En el <b>VISTOS (Pág. 1)</b> la Sentencia ubica la demanda en <b>fs. 2–9</b>, "
        "pero en el <b>POR TANTO (Pág. 17)</b> declara probada la demanda de <b>fs. 9–18</b>. Asimismo, en el "
        "<b>CONSIDERANDO I (Pág. 6)</b> —titulado con error tipográfico <i>«Laterales.-»</i> en lugar de <i>Literales</i>— "
        "desestima supuesta prueba de descargo atribuida a <b>«Fs. 72-770»</b> (un salto imposible de 700 fojas en un "
        "cuaderno inferior a 400 fojas) y <b>«Fs. 771-781»</b>, mientras omite completamente mencionar y valorar "
        "el <b>Certificado SEPREC 1176350/2026</b>, la <b>Escritura N° 653/2011</b>, el <b>Testimonio N° 149/2019</b> "
        "(fs. 25–31), el <b>Poder N° 224/2026</b> y el <b>Oficio del Hospital Cristo de las Américas</b> (Cargo 18359662). "
        "<b>Solicitamos enmienda y complementación</b> de la foliación real y de la prueba documental omitida."
    ),
    (
        "<b>6. Contradicción en la fecha de conclusión (02/02/2023 vs. 28/02/2023) y omisión de las propias boletas "
        "y extracto AFP de la demandante:</b> En <b>HECHOS PROBADOS (Pág. 17)</b> se consigna el periodo del "
        "<b>01/12/2015 al 2/02/2023</b> (7 años y 2 meses), pero en el <b>POR TANTO (Pág. 18)</b> se fija del "
        "<b>01/12/2015 al 28/02/2023</b> (que matemáticamente son <b>7 años y 3 meses</b>, no 7 años y 2 meses). "
        "Además, el fallo ignora sin motivación las propias pruebas literales de la actora: sus <b>4 boletas de "
        "fs. 98–101</b> registran fecha de ingreso <b>19/11/2018</b> (3 años después de diciembre 2015) y salario "
        "de <b>Bs. 4.582</b>, y su <b>extracto AFP de fs. 106–107</b> (citado como <i>«106-107m»</i>) acredita aportes "
        "únicamente entre <b>noviembre de 2018 y marzo de 2020</b>. <b>Solicitamos explicación y corrección</b> "
        "de esta contradicción de fechas y de antigüedad."
    ),
    (
        "<b>7. Cláusula condicional borrador no cumplida en la Página 14 respecto al salario promedio de Bs. 18.000:</b> "
        "En el último párrafo del numeral 3 de la <b>Página 14</b>, Su Autoridad condiciona expresamente la base "
        "salarial de <b>Bs. 18.000,00</b> al señalar literalmente: <i>«siempre que los elementos probatorios "
        "incorporados al proceso permitan tenerla por acreditada como remuneración habitual y no meramente como una "
        "estimación de sus ingresos»</i>. Sin embargo, no existe en todo el expediente <b>ninguna</b> boleta, planilla "
        "ni transferencia bancaria de los últimos tres (3) meses (<b>Art. 19 LGT</b>) que acredite Bs. 18.000 "
        "(las boletas de fs. 98–101 registran Bs. 4.582; las transferencias de fs. 103–104 son de enero 2022 por "
        "Bs. 10.000 y Bs. 5.000; los finiquitos de fs. 177–179 fijan Bs. 4.765,28; y la propia testigo de cargo "
        "<b>Viviana Nelly Abuawad Inclán</b> a fs. 378 confesó que el porcentaje duró <i>«un periodo pequeño»</i> "
        "y se volvió al sueldo fijo de Bs. 10.000). <b>Solicitamos explicación concreta</b> sobre cuál elemento "
        "probatorio habría satisfecho la condición literal estampada en la Página 14."
    ),
    (
        "<b>8. Triple error aritmético y lógico en Aguinaldos (Pág. 16 vs. Pág. 18) y error literal evidente en "
        "Vacaciones (Pág. 17):</b> a) En <b>Aguinaldos (Pág. 16)</b>, la Sentencia declara probadas <b>cinco (5) "
        "gestiones</b> (descontando 2018 y 2021) y ordena expresamente que se calculen <i>«sobre la base salarial "
        "que corresponda a cada gestión»</i> (cuando la propia actora declaró en su demanda haber ganado Bs. 6.000, "
        "Bs. 4.000 y Bs. 10.000 en gestiones anteriores); sin embargo, en la <b>Página 18</b> liquida <b>Bs. 72.000,00</b>, "
        "cifra que resulta de multiplicar <b>4 × Bs. 18.000</b> (lo cual contradice simultáneamente las 5 gestiones "
        "declaradas, la regla del salario histórico de cada gestión y la prohibición de aplicar retroactivamente "
        "un salario estimado de 2022–2023 a gestiones de 2016–2020); y b) En <b>Vacaciones (Pág. 17)</b>, tras "
        "limitarlas a las dos últimas gestiones, redacta textualmente <i>«40 días de vacaciones no gozadas, "
        "equivalentes a dos periodos anuales de 40 días»</i> (cuando 2 × 40 son 80 días, no 40), liquidando "
        "<b>Bs. 24.000,00</b>. <b>Solicitamos enmienda aritmética y aclaración expresa</b> (Art. 226.III CPC)."
    ),
    (
        "<b>9. Contradicción frontal entre «HECHOS NO PROBADOS: Ninguno» (Pág. 17) y «PROBADA en parte» (POR TANTO), "
        "con omisión infra petita sobre salarios devengados (Bs. 16.000), pandemia COVID-19 y prima anual:</b> En "
        "<b>CONSIDERANDO III (Pág. 17)</b> se declara <b>«HECHOS NO PROBADOS: Ninguno»</b>, pero acto seguido el "
        "<b>POR TANTO</b> resuelve <b>«PROBADA en parte»</b> sin analizar ni pronunciarse sobre los <b>Bs. 16.000 "
        "de salarios devengados</b>, los salarios de pandemia COVID-19 ni la <b>prima anual de utilidades</b> "
        "demandados por la actora (incurriendo además en la Pág. 18 en los errores <i>«al demandante»</i> en masculino "
        "y <i>«DESAHUCION»</i>). <b>Solicitamos complementación expresa</b> sobre las pretensiones omitidas y la "
        "contradicción señalada."
    ),
    (
        "<b>10. Omisión de tres (3) meses de trámite procesal en VISTOS, oficio SIMES ordenado el 10/09/2026 y jamás "
        "producido, inspección del 16/10/2026 inexistente en SIREJ y testigos inhabilitadas (Art. 169 CPT):</b> "
        "El <b>VISTOS</b> salta del 26/08/2026 directo a sentencia silenciando: (i) el oficio al <b>SIES/SIMES</b> "
        "ordenado por Su Autoridad el <b>10/09/2026 (#17)</b> y jamás diligenciado antes de fallar; (ii) el pedido "
        "de pericia informática IDIF de WhatsApp y enlace <b>Zoom</b> ingresado un mes antes (<b>Cargo 18297950</b>, "
        "15/09/2026), rechazado con decreto mutilado <b>«NUREJ: 10»</b> para fabricar luego dos audiencias de 3 "
        "minutos el 15/10/2026; (iii) la supuesta inspección ocular de <b>16/10/2026 (fs. 286–287)</b>, fecha en que "
        "SIREJ registra <b>CERO (0) actuaciones</b> entre el 15/10 11:37 y el 19/10 11:13; (iv) la inhabilidad legal "
        "de orden público (<b>Art. 169 CPT</b>) de las testigos <b>Blanca Reynalda Soliz</b> (litigante activa en el "
        "mismo Juzgado 3°, <b>NUREJ 10170325</b>) y <b>Sarah Irma Loayza Rojas</b> (litigante activa en el mismo "
        "Juzgado 3°, <b>NUREJ 10169733</b>, y proceso civil <b>10215380</b>); y (v) las <b>3 apelaciones en efecto "
        "diferido</b> (28/10, 10/11 y 13/11/2026) y la <b>Compulsa ordenada el 10/11/2026 (#52)</b> retenida más de "
        "23 días sin elevarse a Sala Social Primera (donde el sistema arroja <b>id = -999</b>). <b>Solicitamos "
        "complementación y pronunciamiento motivado</b> sobre todas estas actuaciones pendientes."
    ),
]

CAP2_P1 = (
    "En reiterados decretos del Juzgado (7 proveídos) y nuevamente en el memorial <b>Cargo 18541943</b> de la parte "
    "actora (11/11/2026, recién inyectado hoy al SIREJ), se pretende atribuir a esta defensa una supuesta omisión de "
    "seguimiento al cuaderno procesal o incumplimiento del <b>Art. 84 de la Ley N° 439</b>. <b>TAL IMPUTACIÓN ES "
    "OBJETIVA Y DOCUMENTALMENTE FALSA</b>, porque es la propia Secretaría del Juzgado Tercero del Trabajo la que "
    "mantiene <b>BLOQUEADO E INHABILITADO EL ACCESO AL CASILLERO ELECTRÓNICO SIREJ-WEB</b> del abogado patrocinante "
    "<b>Dr. Julio César Saavedra Gonzales (RPA N° 5571820JCSG)</b> y de la empleadora registral <b>VASER LIPO CENTER "
    "S.R.L.</b> (<b>casillero: false</b> en la API oficial de consulta de Chuquisaca)."
)

CAP2_P2 = (
    "Como <b>PRUEBA REINA EN FLAGRANCIA DE HOY 03 DE DICIEMBRE DE 2026</b>, incrustamos a continuación la captura "
    "real de pantalla del portal oficial <b>Sistema Integrado de Registro Judicial (SIREJ)</b> al consultar el "
    "<b>NUREJ 10209417</b> desde la cuenta oficial del abogado patrocinante, obtenida <b>DESPUÉS</b> de que el "
    "Juzgado emitiera la notificación <b>10209417-52</b> (hrs. 11:24:10) y ejecutara la actuación <b>EDITAR "
    "DIRECCIONES</b> (hrs. 11:29:41, usuario <b>RFA00</b>). El sistema continúa arrojando el bloqueo literal: "
    "<b>«(!) Usted no esta registrado como (Patrocinante/Parte) del expediente, consulte con secretaria de "
    "juzgado.»</b> y mantiene la pestaña <b>CASILLERO completamente deshabilitada en gris</b>:"
)

CAP2_P3 = (
    "Esta captura de hoy 03/12/2026 se suma al <b>Comprobante Oficial de Rechazo del Servidor SIREJ-WEB de fecha "
    "02 de diciembre de 2026 a horas 15:09:47</b> (Recibo Oficial N° 06 adjunto, archivo PDF con huella "
    "<b>SHA-256: 5d0a7827e18f0ac7...</b>), ocasión en que al intentar remitir el memorial de saneamiento "
    "con el <b>Auto de Vista N° 223/2026</b>, el servidor respondió exactamente el mismo bloqueo: <i>«Usted no esta "
    "registrado como (Patrocinante/Parte) del expediente, consulte con secretaria de juzgado.»</i>. Resulta "
    "constitucionalmente inadmisible exigir cumplimiento del <b>Art. 84 CPC</b> y notificar una sentencia condenatoria "
    "por Bs. 279.000 + 30% multa mientras el propio órgano judicial bloquea el casillero electrónico del abogado "
    "patrocinante (<b>Arts. 115.II, 119.I y 180.I CPE</b>; <b>SCP 0427/2010-R</b>). Exigimos en consecuencia "
    "<b>ORDEN EXPRESA EN EL DÍA A SECRETARÍA</b> para dar de alta y habilitar de inmediato (<b>casillero: true</b>) "
    "al patrocinante <b>Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG)</b> y a <b>VASER LIPO CENTER S.R.L.</b>, "
    "dejando constancia de que ningún plazo procesal perjudicial puede correr válidamente mientras subsista este "
    "bloqueo informático atribuible al Juzgado."
)

CAP3_P1 = (
    "Mediante auditoría forense automatizada de solo lectura ejecutada hoy <b>03 de diciembre de 2026</b> sobre el "
    "servidor oficial de consulta judicial (comparando las instantáneas digitales tomadas a horas <b>10:29</b> y "
    "horas <b>11:52</b> del mismo día, íntegramente preservadas con huella <b>SHA-256</b> en el portal QR), hemos "
    "detectado en flagrancia una <b>DECIMONOVENA ANORMALIDAD GRAVE (ANOM-19): INSERCIÓN RETROACTIVA DE ACTUADOS "
    "CON 22 DÍAS DE DESFASE Y ASIMETRÍA MANIFIESTA EN EL REGISTRO SIREJ</b>:"
)

CAP3_P2 = (
    "La tabla precedente acredita de manera irrebatible dos hechos de gravedad disciplinaria y constitucional "
    "(<b>Arts. 119.I CPE</b> y <b>187–188 Ley N° 025</b>): <b>primero</b>, que el memorial de la actora <b>Cargo "
    "18541943</b> (11/11/2026) —que el Juzgado ya había utilizado el 12/11 para fundar el Auto N° 638— permaneció "
    "<b>oculto fuera del SIREJ durante 22 días</b> y recién fue inyectado hoy 03/12 junto con el registro "
    "<b>18541055</b> (cuyo PDF está vacío en el servidor); y <b>segundo</b>, que mientras se inyectan retroactivamente "
    "actuados favorables a la demandante y se ejecuta <b>EDITAR DIRECCIONES</b> a las 11:29:41 sin habilitar al "
    "abogado de la defensa, <b>continúan 100% invisibles (externos = 0) los SIETE (7) memoriales remitidos por esta "
    "defensa vía SIREJ-WEB entre el 26/11 y el 02/12/2026</b> (incluidos los cargos verificados <b>18611718</b>, "
    "<b>18631803</b>, <b>18631804</b>, <b>18631810</b> y <b>18631811</b>), continúa con error <b>HTTP 500</b> "
    "nuestro memorial suspensivo <b>Cargo 18563088</b> (17/11/2026 hrs. 10:00:18), figura <b>SIN_PDF</b> nuestro "
    "memorial <b>#10 (18176859)</b> y corrupto el archivo de 93,3 MB <b>#16 (18273036)</b>."
)

CAP4_P1 = (
    "Con amparo en la supremacía constitucional y legal (<b>Arts. 410.II, 115.II, 119.I, 122, 180.I y 203 CPE</b>; "
    "<b>Arts. 15, 16, 17.I y 94.I de la Ley N° 025</b>; <b>Arts. 125, 127, 133 y 195 del Código de Comercio</b>; "
    "<b>Ley N° 1398 SEPREC</b>) y en el principio de <b>anti-preclusión, reposición atemporal en cualquier estado "
    "y saneamiento oficioso de nulidades insubsanables</b> (<b>Arts. 5, 95.I, 105.II, 106.I, 226.II, 227 y 253.II "
    "de la Ley N° 439</b>; <b>SCP 0450/2012</b> sobre cosa juzgada aparente), articulamos formal <b>INCIDENTE DE "
    "NULIDAD ABSOLUTA DE OBRADOS HASTA EL VICIO MÁS ANTIGUO Y REPOSICIÓN ATEMPORAL</b> sustentado en cuatro "
    "pilares irrefutables:"
)

CAP4_BULLETS = [
    (
        "<b>A) Desacato abierto al hecho nuevo vinculante Auto de Vista N° 223/2026 (27/11/2026) y al Auto de Vista "
        "Firme N° 131/2026 (02/09/2026):</b> La <b>Sala Social y Administrativa Primera del TDJ de Chuquisaca</b> "
        "(superior jerárquico directo de Su Autoridad) acaba de dictar el <b>Auto de Vista N° 223/2026 de 27 de "
        "noviembre de 2026</b> (Tomo XXXI, fs. 133–136), ratificando la línea firme del <b>Auto de Vista N° 131/2026</b> "
        "sobre la separación absoluta entre la persona jurídica empleadora <b>VASER LIPO CENTER S.R.L.</b> "
        "(NIT/SEPREC 183728027, representada únicamente por el <b>Lic. Marvin Gilmar Medrano Chamoso</b> bajo Poder "
        "N° 224/2026) y el socio cuotista no administrador <b>Dr. Ignacio Pastor Tapia Vargas</b> (<b>Art. 195 C.Com.</b>, "
        "<b>SCP 0140/2019-S2</b>). Condenar a la «Nada Jurídica» <i>«CLINICA VASER LIPO CENTER, REP. POR IGNACIO "
        "PASTOR TAPIA VARGAS»</i> constituye un desacato frontal a la jurisprudencia vinculante del Tribunal de Alzada."
    ),
    (
        "<b>B) Siete (7) rechazos ilegales al representante legal Lic. Marvin Medrano y doble confesión de la actora:</b> "
        "Desde el apersonamiento con Certificado SEPREC 1176350/2026 y Poder 224/2026, Su Autoridad rechazó al "
        "representante legal en <b>siete (7) actuaciones</b>, incluyendo <b>dos (2) exclusiones expresas con nombre "
        "propio en decretos mutilados «NUREJ: 10»</b> —el <b>22/10/2026 (#39, id=18461182)</b> y el <b>04/11/2026 "
        "(#47, id=18507729)</b> afirmando que <i>«no es parte del presente proceso»</i>—. A ello se suma que en el "
        "propio memorial <b>Cargo 18541943</b> (11/11/2026, Pág. 1) inyectado hoy al SIREJ y en su escrito "
        "<b>Cargo 18529351</b> (09/11/2026), la actora <b>confiesa expresamente</b> haber demandado exclusivamente a "
        "la persona natural <b>IGNACIO PASTOR TAPIA VARGAS</b>, tornando absolutamente incongruente y nula la "
        "condena dirigida contra la sociedad o contra un rótulo comercial inexistente."
    ),
    (
        "<b>C) Veintidós (22) actuaciones judiciales mutiladas o sin número correlativo en el Libro de Tomas de Razón:</b> "
        "De las 29 resoluciones y actas del expediente en SIREJ, <b>dieciséis (16)</b> exhiben el encabezado amputado "
        "<b>«NUREJ: 10»</b> y <b>«CAUSA:» en blanco</b>; <b>un (1) decreto (#19 de 14/09/2026</b>, que señaló la "
        "inspección ocular del 16/10) exhibe tanto <b>«JUZGADO:»</b> como <b>«NUREJ:» vacíos</b>; y <b>cinco (5) "
        "Autos carecen de número correlativo</b> en infracción directa del <b>Art. 94.I de la Ley N° 025</b> "
        "(Admisión 22/07, Excepciones 26/08, Relación Procesal 26/08, Diferido 28/10 y Diferido/Compulsa 10/11), "
        "a lo que se suman copias-pega patológicos (Decreto #22 de 15/09 aludiendo a <i>«etapa de ejecución»</i> "
        "en pleno periodo probatorio, y Acta #53 con fecha calendario imposible <i>«martes 11 de noviembre de 2026»</i>)."
    ),
    (
        "<b>D) Ilegalidad y autocontradicción de la multa de Bs. 1.000 (Auto N° 639, Punto SEXTO):</b> Mantenemos "
        "íntegro nuestro reclamo de nulidad absoluta contra la multa retroactiva de Bs. 1.000 impuesta el 12–13/11/2026 "
        "(con doble numeral QUINTO, recorte tipográfico de la palabra «no», falsa cita del Art. 128 Ley N° 025 y "
        "autocontradicción con el Auto s/n de 10/11 y el Auto N° 638 del mismo día), cuya enmienda 24h "
        "(<b>Cargo 18563088</b>) fue ilegalmente silenciada antes de sentenciar."
    ),
]

CAP5_P1 = (
    "Al amparo de los <b>Arts. 78.I de la Ley N° 164</b> (plena validez jurídica y probatoria de documentos digitales "
    "y verificaciones electrónicas), <b>Ley N° 1080</b> y <b>Arts. 144.II y 148.III de la Ley N° 439</b>, ponemos "
    "a disposición inmediata de Su Autoridad, de Secretaría y del Tribunal de Alzada la <b>Bóveda Probatoria "
    "Cripto-Forense en Vivo del NUREJ 10209417</b> (<b>https://apple-technology.com/10209417.html</b>), donde obran "
    "con huella <b>SHA-256</b> verificable en tres (3) segundos desde cualquier teléfono celular los 55 actuados "
    "SIREJ reparados en línea de tiempo, la instantánea comparativa 10:29 vs. 11:52 de hoy 03/12/2026, el "
    "<b>Auto de Vista N° 223/2026</b>, el <b>Auto de Vista N° 131/2026</b>, los certificados registrales vigentes "
    "<b>SEPREC 1176350/2026 (QR: GX5X12Y891)</b> y <b>Poder 224/2026 (QR: F37moRvsfJC2)</b> y los comprobantes de "
    "bloqueo SIREJ:"
)

CAP6_P1 = (
    "Exigimos que las presentes solicitudes de Explicación, Complementación y Enmienda, Habilitación Inmediata de "
    "Casillero SIREJ, Denuncia de Inserción Retroactiva (ANOM-19) e Incidente de Nulidad/Reposición Atemporal sean "
    "resueltas mediante <b>AUTO INTERLOCUTORIO EXPRESAMENTE MOTIVADO, CONGRUENTE Y NUMERADO EN EL LIBRO DE TOMAS DE "
    "RAZÓN</b> (<b>Arts. 210 y 211 de la Ley N° 439</b>; <b>Art. 94.I de la Ley N° 025</b>; <b>Art. 115.II CPE</b>), "
    "rechazando cualquier proveído evasivo tipo <i>«estese al estado del proceso»</i> o carente de número/encabezado "
    "completo."
)

CAP6_P2 = (
    "Finalmente, dejamos formulada <b>RESERVA EXPRESA, FORMAL E IRRESTRICTA</b> de interponer —una vez habilitado "
    "el casillero SIREJ-WEB del abogado patrocinante (<b>casillero: true</b>) y notificado válidamente el Auto "
    "Complementario que ponga fin a la suspensión legal del <b>Art. 226.IV CPC</b>—: "
    "<b>(1) RECURSO DE APELACIÓN CONTRA LA SENTENCIA N° 66/2026 EN EFECTO SUSPENSIVO (Art. 205 CPT)</b> ante la "
    "Sala Social y Administrativa Primera de Chuquisaca; "
    "<b>(2) EXPRESIÓN CONJUNTA DE AGRAVIOS (Art. 264.II CPC)</b> de las <b>TRES (3) APELACIONES CONCEDIDAS EN EFECTO "
    "DIFERIDO</b> (Auto s/n de 28/10/2026, Auto s/n de 10/11/2026 y Auto N° 639 de 13/11/2026, incluida la nulidad "
    "de la multa de Bs. 1.000); y "
    "<b>(3) REMISIÓN INMEDIATA DE LA COMPULSA ORDENADA EL 10/11/2026 (#52)</b>, ilegalmente retenida hace más de "
    "veintitrés (23) días sin haber subido a la Sala Superior."
)

PETITORIO = [
    "<b>1. (ADMISIÓN DE ENMIENDA 24H CON EFECTO SUSPENSIVO AUTOMÁTICO):</b> Tener por interpuesta en término fatal "
    "de 24 horas (Art. 226.III CPC y Art. 204 CPT, computado desde hoy 03/12/2026 hrs. 11:24:10, Cédula 10209417-52) "
    "la presente <b>EXPLICACIÓN, COMPLEMENTACIÓN Y ENMIENDA</b> contra la Sentencia N° 66/2026, dejando constancia "
    "expresa del <b>EFECTO SUSPENSIVO AUTOMÁTICO DEL PLAZO DE APELACIÓN (Art. 226.IV CPC)</b> y pronunciándose "
    "puntualmente sobre los <b>DIEZ (10) PUNTOS OBJETIVOS Y ARITMÉTICOS</b> detallados en el Capítulo I.",
    "<b>2. (HABILITACIÓN INMEDIATA DE CASILLERO SIREJ DEL ABOGADO Y RECONOCIMIENTO DEL BLOQUEO):</b> Tener por "
    "acreditado documental y gráficamente (captura oficial de hoy 03/12/2026 y comprobante de rechazo del 02/12/2026 "
    "hrs. 15:09:47) que el abogado patrocinante <b>Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG)</b> figura "
    "bloqueado (<b>casillero: false</b>), y <b>ORDENAR A SECRETARÍA EN EL DÍA</b> su registro y habilitación plena "
    "(<b>casillero: true</b>) junto a <b>VASER LIPO CENTER S.R.L. (Lic. Marvin Medrano)</b>, suspendiendo todo "
    "cómputo perjudicial mientras subsista la restricción informática.",
    "<b>3. (AUDITORÍA E INCORPORACIÓN DE MEMORIALES INVISIBLES Y ACLARACIÓN DE ANOM-19):</b> Ordenar informe "
    "circunstanciado de Secretaría sobre la inserción retroactiva hoy 03/12/2026 (entre 10:29 y 11:52) de los "
    "actuados <b>18541055 (SIN_PDF)</b> y <b>18541943</b> fechados 11/11/2026, disponiendo la inmediata incorporación "
    "física y digital a obrados de nuestro <b>Cargo 18563088 (17/11/2026, HTTP 500)</b>, de los archivos dañados "
    "<b>#10 (18176859)</b> y <b>#16 (18273036)</b> y de los <b>SIETE (7) memoriales SIREJ-WEB (26/11–02/12/2026)</b>.",
    "<b>4. (NULIDAD ABSOLUTA DE OBRADOS, REPOSICIÓN ATEMPORAL Y ACATAMIENTO DEL AV N° 223/2026):</b> Ejercer "
    "saneamiento oficioso (<b>Art. 17.I Ley N° 025</b>, <b>Arts. 105–106, 226.II, 227 y 253.II CPC</b>, "
    "<b>SCP 0450/2012</b>) declarando la <b>NULIDAD DE OBRADOS HASTA EL VICIO MÁS ANTIGUO</b> por desacato al "
    "<b>Auto de Vista N° 223/2026 (27/11/2026)</b> y <b>Auto de Vista Firme N° 131/2026</b>, por los 22 actuados "
    "mutilados/sin número («NUREJ: 10»), por la exclusión ilegal del representante legal <b>Lic. Marvin Medrano</b> "
    "(Poder 224/2026) y por la inejecutabilidad contra la «Nada Jurídica» y contra el socio cuotista <b>Dr. Ignacio "
    "Pastor Tapia Vargas (Art. 195 C.Com.)</b>.",
    "<b>5. (PLENA FE PROBATORIA QR):</b> Tener por incorporados con plena eficacia probatoria (<b>Art. 78 Ley N° 164</b>) "
    "los documentos verificables mediante los <b>4 Códigos QR</b> insertos en el Capítulo V y la bóveda íntegra "
    "<b>https://apple-technology.com/10209417.html</b>.",
    "<b>6. (AUTO INTERLOCUTORIO MOTIVADO, NUMERADO Y RESERVA DE ALZADA SUSPENSIVA Y DIFERIDAS):</b> Resolver "
    "mediante <b>Auto Interlocutorio motivado y numerado en el Libro de Tomas de Razón (Art. 94.I Ley N° 025)</b>, "
    "conminando a Secretaría la remisión en 24 horas de la <b>Compulsa ordenada el 10/11/2026 (#52)</b>, y teniendo "
    "presente la <b>reserva expresa de Apelación en Efecto Suspensivo (Art. 205 CPT)</b> y de las <b>3 Apelaciones "
    "en Efecto Diferido (Art. 264.II CPC)</b>.",
]

OTROSIES = [
    (
        "Otrosí 1° (Prueba Documental y Gráfica Adjunta con Plena Fe QR — Art. 78 Ley N° 164):",
        "Se adjunta e incorpora al presente memorial: <b>a)</b> Captura en vivo de pantalla del sistema SIREJ de hoy "
        "03/12/2026 acreditando el bloqueo <i>«Usted no esta registrado como (Patrocinante/Parte)»</i> (incrustada en "
        "el Capítulo II); <b>b)</b> Comprobante oficial de rechazo del servidor SIREJ-WEB de 02/12/2026 a hrs. 15:09:47 "
        "(SHA-256: 5d0a7827e18f0ac7745323ac...); <b>c)</b> <b>Auto de Vista N° 223/2026</b> de 27/11/2026 (Sala Social "
        "1ª, Tomo XXXI, fs. 133–136); <b>d)</b> <b>Auto de Vista Firme N° 131/2026</b> de 02/09/2026; y <b>e)</b> "
        "<b>Certificado Específico SEPREC N° 1176350/2026 (QR: GX5X12Y891)</b> y <b>Testimonio de Poder N° 224/2026 "
        "(QR: F37moRvsfJC2)</b> del Lic. Marvin Gilmar Medrano Chamoso.",
    ),
    (
        "Otrosí 2° (Domicilio Procesal, Habilitación Telemática y Notificación Simultánea Obligatoria):",
        "Ratificamos domicilio procesal físico en <b>Calle Colón N° 526, Oficina 1</b> de la ciudad de Sucre, y "
        "domicilios telemáticos habilitados para notificación simultánea obligatoria: <b>WhatsApp +591 69674560</b> y "
        "<b>+591 76123237</b>, <b>Ciudadanía Digital C.I. 1115682</b>, correo electrónico <b>drtvceo@gmail.com</b> y "
        "casillero <b>SIREJ-WEB RPA N° 5571820JCSG</b> (Dr. Julio César Saavedra Gonzales), reiterando la exigencia "
        "de su inmediata habilitación (<b>casillero: true</b>).",
    ),
    (
        "Otrosí 3° (Reserva de Acciones Constitucionales y Disciplinarias — Ley N° 025 y Art. 125 CPE):",
        "Ante la persistencia de bloqueos informáticos al abogado patrocinante, la inserción retroactiva de actuados "
        "(ANOM-19), la omisión de 14 memoriales defensivos y el desacato al Auto de Vista N° 223/2026, formulamos "
        "expresa reserva de elevar antecedentes ante la <b>Sala Social Primera</b>, el <b>Consejo de la Magistratura "
        "(Arts. 187–188 Ley N° 025)</b> y la jurisdicción constitucional (<b>Acción de Amparo y Acción de Libertad "
        "preventiva, Arts. 125 y 128 CPE</b>).",
    ),
]

ANOM19_ROWS = [
    ["Corte / Evento SIREJ", "Snapshot 10:29\n(03/12/2026)", "Snapshot 11:52\n(03/12/2026)", "Irregularidad Verificada"],
    [
        "Totales SIREJ\n(Seguimiento / Casillero)",
        "147 eventos /\n108 casillero",
        "151 eventos /\n112 casillero",
        "+4 registros nuevos en 83 min; 2 de ellos inyectados con fecha retroactiva 11/11/2026.",
    ],
    [
        "18541055 (PFRG1)\n11/11/2026 15:58:36",
        "NO EXISTÍA",
        "INYECTADO\n(seg#140 / cas#104)",
        "Insertado 22 días después y devuelve PDF VACÍO (SIN_PDF) en el servidor.",
    ],
    [
        "18541943 (CMSR0)\n11/11/2026 17:15:38",
        "NO EXISTÍA",
        "INYECTADO\n(seg#141 / cas#105)",
        "Memorial de Carla (4 págs., usado en Auto 638 el 12/11) oculto 22 días; confiesa demanda contra persona natural.",
    ],
    [
        "SENTENCIA (-) 18563659\n17/11/2026 10:51:36",
        "Ausente en\ncasillero",
        "PUBLICADA HOY\n(cas#111)",
        "Cargada el 17/11 pero fechada 01/12/2026 (14,43 días), sin firmas ni sellos en SIREJ.",
    ],
    [
        "NOTIFICACION A PARTES\n18640736 (RFA00)",
        "0 notificaciones\nde sentencia",
        "03/12/2026 11:24:10\nCédula 10209417-52",
        "Primera notificación oficial -> activa plazo fatal de 24h (vence 04/12 hrs. 11:24) con efecto suspensivo.",
    ],
    [
        "EDITAR DIRECCIONES\n18640819 (RFA00)",
        "NO EXISTÍA",
        "03/12/2026 11:29:41\n(5 min después)",
        "Editó direcciones después de notificar, PERO dejó casillero: false y al abogado RPA 5571820JCSG bloqueado.",
    ],
    [
        "7 Memoriales SIREJ-WEB\ndefensa (26/11–02/12)",
        "externos = 0\n(Invisibles)",
        "externos = 0\n(Siguen invisibles)",
        "Asimetría flagrante (Art. 119.I CPE): además Cargo 18563088 (17/11) sigue roto con HTTP 500.",
    ],
]

QR_ITEMS = [
    (
        "qr_portal.png",
        "https://apple-technology.com/10209417.html",
        "<b>QR 1 · PORTAL NUREJ 10209417</b><br/>55+ Actuados Reparados, 19 Anormalidades y Captura 03/12",
    ),
    (
        "qr_av223.png",
        "https://apple-technology.com/assets/evidencia_10209417/documentos_clave/00_AUTO_DE_VISTA_223_2026_27NOV2026_SALA_SOCIAL_1RA.pdf",
        "<b>QR 2 · AUTO DE VISTA 223/2026</b><br/>27/11/2026 · Sala Social 1ª<br/>Tomo XXXI, fs. 133–136",
    ),
    (
        "qr_seprec.png",
        "https://apple-technology.com/assets/evidencia_10209417/documentos_clave/02_DOSSIER_SEPREC_Y_PODER_224_2026_MARVIN_MEDRANO.pdf",
        "<b>QR 3 · SEPREC 1176350/2026</b><br/>QR GX5X12Y891 · Poder 224/2026<br/>QR F37moRvsfJC2 (Marvin M.)",
    ),
    (
        "qr_bloqueo.png",
        "https://apple-technology.com/assets/evidencia_10209417/documentos_clave/11_RECIBO_BLOQUEO_SERVIDOR_SIREJ_02DIC2026_150947.pdf",
        "<b>QR 4 · BLOQUEO SIREJ-WEB</b><br/>Recibo Oficial 02/12 15:09:47<br/>+ Cargo 18563088 (HTTP 500)",
    ),
]


def build_pdf(
    out_path: Path,
    con_firmas: bool,
    captura_img: Path,
    qr_paths: list[tuple[Path, str]],
    sig_imgs: tuple[Path, Path, Path],
) -> None:
    s_marvin, s_tapia, s_abog = sig_imgs

    def on_p1(canvas, doc):
        canvas.saveState()
        canvas.setStrokeColor(colors.HexColor("#555555"))
        canvas.setLineWidth(0.5)
        canvas.line(3.0 * cm, 2.35 * cm, W - 3.0 * cm, 2.35 * cm)
        canvas.setFont("Arial", 10.5)
        canvas.setFillColor(colors.black)
        canvas.drawCentredString(W / 2.0, 1.80 * cm, str(canvas.getPageNumber()))
        canvas.restoreState()

    def on_p2(canvas, doc):
        canvas.saveState()
        y_c = H - 4.05 * cm
        canvas.setFont("Arial-Bold", 8.8)
        canvas.setFillColor(colors.HexColor("#222222"))
        canvas.drawString(
            3.0 * cm,
            y_c,
            "NUREJ: 10209417  |  JUZGADO 3° DEL TRABAJO (SUCRE)  |  ENMIENDA 24H Y BLOQUEO SIREJ",
        )
        canvas.setStrokeColor(colors.HexColor("#666666"))
        canvas.setLineWidth(0.5)
        canvas.line(3.0 * cm, y_c - 0.14 * cm, W - 3.0 * cm, y_c - 0.14 * cm)
        canvas.line(3.0 * cm, 2.35 * cm, W - 3.0 * cm, 2.35 * cm)
        canvas.setFont("Arial", 10.5)
        canvas.setFillColor(colors.black)
        canvas.drawCentredString(W / 2.0, 1.80 * cm, str(canvas.getPageNumber()))
        canvas.restoreState()

    doc = BaseDocTemplate(str(out_path), pagesize=A4)
    # Page 1: 5.0 cm top margin free, 3.0 cm bottom, 3.0 cm left/right -> height = H - 8.0 cm
    f1 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 8.0 * cm, leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0, id="f1")
    # Pages 2+: 4.6 cm top margin (3.7 cm pure white above cintillo), 3.0 cm bottom -> height = H - 7.6 cm
    f2 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 7.6 * cm, leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0, id="f2")
    doc.addPageTemplates([
        PageTemplate(id="First", frames=[f1], onPage=on_p1),
        PageTemplate(id="Later", frames=[f2], onPage=on_p2),
    ])

    story = [NextPageTemplate("Later")]
    story.append(Paragraph(NUREJ_BOX, st_nurej_box))
    story.append(Paragraph(DESTINATARIO, st_dest))
    story.append(Paragraph(SUMA, st_suma))
    story.append(Paragraph(EXORDIO, st_p))

    # CAPITULO I
    story.append(Paragraph("I. EXPLICACIÓN, COMPLEMENTACIÓN Y ENMIENDA EN TÉRMINO DE 24 HORAS CON EFECTO SUSPENSIVO AUTOMÁTICO (ART. 226.III–IV CPC Y ART. 204 CPT)", st_h))
    story.append(Paragraph(CAP1_INTRO, st_p))
    for pt in PUNTOS_10:
        story.append(Paragraph(pt, st_bullet))

    # CAPITULO II + CAPTURA INCRUSTADA
    story.append(Paragraph("II. PRUEBA REINA DEL BLOQUEO DEL CASILLERO SIREJ-WEB DEL ABOGADO PATROCINANTE (CAPTURA EN VIVO 03/12/2026 Y RECIBO 02/12/2026)", st_h))
    story.append(Paragraph(CAP2_P1, st_p))
    story.append(Paragraph(CAP2_P2, st_p))

    im_w = W - 6.0 * cm  # 15.0 cm
    im_h = im_w * (487.0 / 1024.0)  # preserve exact aspect ratio (~7.13 cm)
    lamina_block = KeepTogether([
        Spacer(1, 3),
        RLImage(str(captura_img), width=im_w, height=im_h),
        Paragraph(
            "<b>Lámina Probatoria N° 1 (Captura Oficial en Vivo — 03/12/2026):</b> Consulta del NUREJ 10209417 en el "
            "portal SIREJ del abogado patrocinante Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG). Consta el "
            "bloqueo literal <i>«(!) Usted no esta registrado como (Patrocinante/Parte) del expediente, consulte con "
            "secretaria de juzgado.»</i> y la pestaña <b>CASILLERO</b> deshabilitada en gris, persistente incluso "
            "tras EDITAR DIRECCIONES (03/12/2026 hrs. 11:29:41).",
            st_cap,
        ),
    ])
    story.append(lamina_block)
    story.append(Paragraph(CAP2_P3, st_p))

    # CAPITULO III + TABLA ANOM-19
    story.append(Paragraph("III. DENUNCIA DE INSERCIÓN RETROACTIVA EN SIREJ EN FLAGRANCIA HOY 03/12/2026 (10:29 VS. 11:52 — ANOM-19) Y ASIMETRÍA DE PARTES", st_h))
    story.append(Paragraph(CAP3_P1, st_p))

    tbl_data = []
    for r_idx, row in enumerate(ANOM19_ROWS):
        style_use = st_tbl_h if r_idx == 0 else st_tbl_c
        tbl_data.append([Paragraph(c.replace("\n", "<br/>"), style_use) for c in row])

    t_anom = Table(tbl_data, colWidths=[3.5 * cm, 2.7 * cm, 3.1 * cm, 5.7 * cm], repeatRows=1)
    t_anom.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E0E0E0")),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#444444")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING", (0, 0), (-1, -1), 3.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(Spacer(1, 2))
    story.append(t_anom)
    story.append(Spacer(1, 5))
    story.append(Paragraph(CAP3_P2, st_p))

    # CAPITULO IV
    story.append(Paragraph("IV. INCIDENTE DE NULIDAD ABSOLUTA Y REPOSICIÓN ATEMPORAL EN CUALQUIER ESTADO (DESACATO AL AUTO DE VISTA N° 223/2026, 22 ACTUADOS MUTILADOS E INEJECUTABILIDAD)", st_h))
    story.append(Paragraph(CAP4_P1, st_p))
    for b in CAP4_BULLETS:
        story.append(Paragraph(b, st_bullet))

    # CAPITULO V + PANEL 4 QRs
    story.append(Paragraph("V. VERIFICACIÓN CRIPTOGRÁFICA QR EN 3 SEGUNDOS (ART. 78 LEY N° 164) — BÓVEDA APPLE-TECHNOLOGY.COM Y PERSONERÍA REGISTRAL", st_h))
    story.append(Paragraph(CAP5_P1, st_p))

    qr_cells = []
    for qp, lbl in qr_paths:
        qr_cells.append([
            RLImage(str(qp), width=2.85 * cm, height=2.85 * cm),
            Spacer(1, 2),
            Paragraph(lbl, st_qr_lbl),
        ])
    t_qr = Table([qr_cells], colWidths=[3.75 * cm] * 4)
    t_qr.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#444444")),
        ("INNERGRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#888888")),
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#FAFAFA")),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("LEFTPADDING", (0, 0), (-1, -1), 3),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
    ]))
    story.append(KeepTogether([Spacer(1, 3), t_qr, Spacer(1, 5)]))

    # CAPITULO VI
    story.append(Paragraph("VI. EXIGENCIA DE AUTO INTERLOCUTORIO MOTIVADO Y NUMERADO, Y RESERVA EXPRESA DE APELACIÓN SUSPENSIVA Y TRES (3) DIFERIDAS", st_h))
    story.append(Paragraph(CAP6_P1, st_p))
    story.append(Paragraph(CAP6_P2, st_p))

    # PETITORIO
    story.append(Paragraph("VII. PETITORIO CONCRETO", st_h))
    for p_item in PETITORIO:
        story.append(Paragraph(p_item, st_bullet))

    # OTROSIES
    story.append(Spacer(1, 3))
    for ot_t, ot_body in OTROSIES:
        story.append(Paragraph(f"<b>{ot_t}</b> {ot_body}", st_p))

    # FIRMAS
    def sig_cell(img: Path, l1: str, l2: str):
        items = [RLImage(str(img), width=3.5 * cm, height=1.35 * cm, kind="proportional")] if con_firmas else [Spacer(1, 1.55 * cm)]
        items.append(Paragraph(f"<b>{l1}</b><br/>{l2}", st_sig))
        return items

    t_sig = Table(
        [[
            sig_cell(s_marvin, "Lic. Marvin G. Medrano Ch.", "Rep. Legal VASER LIPO CENTER S.R.L.<br/>Poder 224/2026 · SEPREC 183728027"),
            sig_cell(s_tapia, "Dr. Ignacio P. Tapia Vargas", "Socio Cuotista (Ad Cautelam)<br/>Reserva Art. 195 C.Com. · C.I. 1115682"),
            sig_cell(s_abog, "Dr. Julio César Saavedra G.", "Abogado Patrocinante<br/>RPA N° 5571820JCSG · ICACH 4582"),
        ]],
        colWidths=[5.0 * cm, 5.0 * cm, 5.0 * cm],
    )
    t_sig.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "BOTTOM"), ("ALIGN", (0, 0), (-1, -1), "CENTER")]))

    story.append(KeepTogether([
        Paragraph("Será justicia. — Sucre, 03 de diciembre de 2026.", st_fecha),
        Spacer(1, 4),
        t_sig,
    ]))

    doc.build(story)


def strip_tags(s: str) -> str:
    import re
    s = s.replace("<br/>", "\n").replace("<br>", "\n")
    return re.sub(r"<[^>]+>", "", s)


def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tcPr.append(shd)


def build_docx(out_path: Path, captura_img: Path, qr_paths: list[tuple[Path, str]]) -> None:
    d = docx.Document()
    sec = d.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(5.0)
    sec.bottom_margin = Cm(3.0)
    sec.left_margin = Cm(3.0)
    sec.right_margin = Cm(3.0)

    normal = d.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(13)
    normal.font.color.rgb = RGBColor(0, 0, 0)

    def add_para(text: str, bold: bool = False, italic: bool = False, align=WD_ALIGN_PARAGRAPH.JUSTIFY, size: float = 13.0, space_after: float = 5.0, shade: str | None = None):
        p = d.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(space_after)
        run = p.add_run(strip_tags(text))
        run.font.name = "Arial"
        run.font.size = Pt(size)
        run.bold = bold
        run.italic = italic
        run.font.color.rgb = RGBColor(0, 0, 0)
        if shade:
            pPr = p._p.get_or_add_pPr()
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear")
            shd.set(qn("w:color"), "auto")
            shd.set(qn("w:fill"), shade)
            pPr.append(shd)
        return p

    add_para(NUREJ_BOX, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, size=12.5, shade="EFEFEF")
    add_para(DESTINATARIO, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, size=13.0)
    add_para(SUMA, bold=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY, size=12.0, shade="F3F3F3")
    add_para(EXORDIO)

    add_para("I. EXPLICACIÓN, COMPLEMENTACIÓN Y ENMIENDA EN TÉRMINO DE 24 HORAS CON EFECTO SUSPENSIVO AUTOMÁTICO (ART. 226.III–IV CPC Y ART. 204 CPT)", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, size=12.5, shade="E7E7E7")
    add_para(CAP1_INTRO)
    for pt in PUNTOS_10:
        add_para(pt, size=12.5)

    add_para("II. PRUEBA REINA DEL BLOQUEO DEL CASILLERO SIREJ-WEB DEL ABOGADO PATROCINANTE (CAPTURA EN VIVO 03/12/2026 Y RECIBO 02/12/2026)", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, size=12.5, shade="E7E7E7")
    add_para(CAP2_P1)
    add_para(CAP2_P2)
    p_img = d.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.add_run().add_picture(str(captura_img), width=Cm(14.8))
    add_para(
        "Lámina Probatoria N° 1 (Captura Oficial en Vivo — 03/12/2026): Bloqueo SIREJ-WEB del abogado patrocinante RPA 5571820JCSG en NUREJ 10209417 («Usted no esta registrado como Patrocinante/Parte» y pestaña CASILLERO deshabilitada).",
        italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, size=10.0,
    )
    add_para(CAP2_P3)

    add_para("III. DENUNCIA DE INSERCIÓN RETROACTIVA EN SIREJ EN FLAGRANCIA HOY 03/12/2026 (10:29 VS. 11:52 — ANOM-19) Y ASIMETRÍA DE PARTES", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, size=12.5, shade="E7E7E7")
    add_para(CAP3_P1)
    tbl = d.add_table(rows=len(ANOM19_ROWS), cols=4)
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    for r_i, row in enumerate(ANOM19_ROWS):
        for c_i, val in enumerate(row):
            cell = tbl.cell(r_i, c_i)
            cell.text = ""
            p = cell.paragraphs[0]
            run = p.add_run(val)
            run.font.name = "Arial"
            run.font.size = Pt(9.5)
            run.bold = (r_i == 0)
            if r_i == 0:
                set_cell_shading(cell, "E0E0E0")
    add_para(CAP3_P2)

    add_para("IV. INCIDENTE DE NULIDAD ABSOLUTA Y REPOSICIÓN ATEMPORAL EN CUALQUIER ESTADO (DESACATO AL AUTO DE VISTA N° 223/2026, 22 ACTUADOS MUTILADOS E INEJECUTABILIDAD)", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, size=12.5, shade="E7E7E7")
    add_para(CAP4_P1)
    for b in CAP4_BULLETS:
        add_para(b, size=12.5)

    add_para("V. VERIFICACIÓN CRIPTOGRÁFICA QR EN 3 SEGUNDOS (ART. 78 LEY N° 164) — BÓVEDA APPLE-TECHNOLOGY.COM Y PERSONERÍA REGISTRAL", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, size=12.5, shade="E7E7E7")
    add_para(CAP5_P1)
    t_qr = d.add_table(rows=1, cols=4)
    t_qr.style = "Table Grid"
    for i, (qp, lbl) in enumerate(qr_paths):
        c = t_qr.cell(0, i)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(str(qp), width=Cm(2.7))
        p2 = c.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r2 = p2.add_run(strip_tags(lbl))
        r2.font.name = "Arial"
        r2.font.size = Pt(8.5)

    add_para("VI. EXIGENCIA DE AUTO INTERLOCUTORIO MOTIVADO Y NUMERADO, Y RESERVA EXPRESA DE APELACIÓN SUSPENSIVA Y TRES (3) DIFERIDAS", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, size=12.5, shade="E7E7E7")
    add_para(CAP6_P1)
    add_para(CAP6_P2)

    add_para("VII. PETITORIO CONCRETO", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, size=12.5, shade="E7E7E7")
    for p_item in PETITORIO:
        add_para(p_item, size=12.5)
    for ot_t, ot_body in OTROSIES:
        add_para(f"{ot_t} {ot_body}", size=12.5)

    add_para("Será justicia. — Sucre, 03 de diciembre de 2026.", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size=13.0)
    t_sig = d.add_table(rows=1, cols=3)
    t_sig.alignment = WD_TABLE_ALIGNMENT.CENTER
    sigs = [
        "\n\n\nLic. Marvin G. Medrano Ch.\nRep. Legal VASER LIPO CENTER S.R.L.\nPoder 224/2026 · SEPREC 183728027",
        "\n\n\nDr. Ignacio P. Tapia Vargas\nSocio Cuotista (Ad Cautelam)\nReserva Art. 195 C.Com. · C.I. 1115682",
        "\n\n\nDr. Julio César Saavedra G.\nAbogado Patrocinante\nRPA N° 5571820JCSG · ICACH 4582",
    ]
    for i, txt in enumerate(sigs):
        p = t_sig.cell(0, i).paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(txt)
        r.font.name = "Arial"
        r.font.size = Pt(9.5)

    d.save(str(out_path))


def build_markdown() -> str:
    lines = [
        f"# {DESTINATARIO}",
        "",
        f"> **{NUREJ_BOX}**",
        "",
        f"**{SUMA}**",
        "",
        strip_tags(EXORDIO),
        "",
        "## I. EXPLICACIÓN, COMPLEMENTACIÓN Y ENMIENDA EN TÉRMINO DE 24 HORAS CON EFECTO SUSPENSIVO AUTOMÁTICO (ART. 226.III–IV CPC Y ART. 204 CPT)",
        "",
        strip_tags(CAP1_INTRO),
        "",
    ]
    for pt in PUNTOS_10:
        lines.extend([f"- {strip_tags(pt)}", ""])
    lines.extend([
        "## II. PRUEBA REINA DEL BLOQUEO DEL CASILLERO SIREJ-WEB DEL ABOGADO PATROCINANTE (CAPTURA EN VIVO 03/12/2026 Y RECIBO 02/12/2026)",
        "",
        strip_tags(CAP2_P1),
        "",
        strip_tags(CAP2_P2),
        "",
        "*[Lámina Probatoria N° 1 incrustada: captura oficial SIREJ 03/12/2026 «(!) Usted no esta registrado como (Patrocinante/Parte) del expediente, consulte con secretaria de juzgado.» + pestaña CASILLERO deshabilitada]*",
        "",
        strip_tags(CAP2_P3),
        "",
        "## III. DENUNCIA DE INSERCIÓN RETROACTIVA EN SIREJ EN FLAGRANCIA HOY 03/12/2026 (10:29 VS. 11:52 — ANOM-19) Y ASIMETRÍA DE PARTES",
        "",
        strip_tags(CAP3_P1),
        "",
        "| Corte / Evento SIREJ | Snapshot 10:29 (03/12/2026) | Snapshot 11:52 (03/12/2026) | Irregularidad Verificada |",
        "| :--- | :--- | :--- | :--- |",
    ])
    for row in ANOM19_ROWS[1:]:
        clean_row = [c.replace("\n", " ") for c in row]
        lines.append(f"| {clean_row[0]} | {clean_row[1]} | {clean_row[2]} | {clean_row[3]} |")
    lines.extend([
        "",
        strip_tags(CAP3_P2),
        "",
        "## IV. INCIDENTE DE NULIDAD ABSOLUTA Y REPOSICIÓN ATEMPORAL EN CUALQUIER ESTADO (DESACATO AL AUTO DE VISTA N° 223/2026, 22 ACTUADOS MUTILADOS E INEJECUTABILIDAD)",
        "",
        strip_tags(CAP4_P1),
        "",
    ])
    for b in CAP4_BULLETS:
        lines.extend([f"- {strip_tags(b)}", ""])
    lines.extend([
        "## V. VERIFICACIÓN CRIPTOGRÁFICA QR EN 3 SEGUNDOS (ART. 78 LEY N° 164)",
        "",
        strip_tags(CAP5_P1),
        "",
    ])
    for _, url, lbl in QR_ITEMS:
        lines.append(f"- **{strip_tags(lbl).replace(chr(10), ' ')}:** {url}")
    lines.extend([
        "",
        "## VI. EXIGENCIA DE AUTO INTERLOCUTORIO MOTIVADO Y NUMERADO, Y RESERVA EXPRESA DE APELACIÓN SUSPENSIVA Y TRES (3) DIFERIDAS",
        "",
        strip_tags(CAP6_P1),
        "",
        strip_tags(CAP6_P2),
        "",
        "## VII. PETITORIO CONCRETO",
        "",
    ])
    for p_item in PETITORIO:
        lines.extend([f"- {strip_tags(p_item)}", ""])
    lines.append("## OTROSÍES")
    lines.append("")
    for ot_t, ot_body in OTROSIES:
        lines.extend([f"**{ot_t}** {strip_tags(ot_body)}", ""])
    lines.extend([
        "**Será justicia. — Sucre, 03 de diciembre de 2026.**",
        "",
        "- Lic. Marvin G. Medrano Chamoso — Rep. Legal VASER LIPO CENTER S.R.L. (Poder 224/2026 · SEPREC 183728027)",
        "- Dr. Ignacio Pastor Tapia Vargas — Socio Cuotista (Ad Cautelam · Reserva Art. 195 C.Com. · C.I. 1115682)",
        "- Dr. Julio César Saavedra Gonzales — Abogado Patrocinante (RPA N° 5571820JCSG · ICACH 4582)",
    ])
    return "\n".join(lines)


def main() -> None:
    for d in (OUT_DIR, SIREJ_OUT_DIR, ASSETS_TMP, ROJA_DIR):
        d.mkdir(parents=True, exist_ok=True)

    # 1. Prepare grayscale high-contrast screenshot, signatures, and 4 QR codes
    captura_gris = preparar_captura_bloqueo(SCREENSHOT_SRC, ASSETS_TMP / "lamina_01_bloqueo_sirej_03dic2026_gris.jpg")
    s_marvin = optimizar_firma(SIG_MARVIN_SRC, ASSETS_TMP / "sig_marvin.png")
    s_tapia = optimizar_firma(SIG_TAPIA_SRC, ASSETS_TMP / "sig_tapia.png")
    s_abog = optimizar_firma(SIG_ABOG_SRC, ASSETS_TMP / "sig_abog.png")
    qr_paths = [(crear_qr(url, ASSETS_TMP / fn), lbl) for fn, url, lbl in QR_ITEMS]

    # 2. Build Clean A4 Physical PDF (Arial 13 pt, NO scanned signatures — for handwritten signature & OGP filing)
    pdf_fisico_nombre = (
        "ENVIAR_AL_JUZGADO_3_DEL_TRABAJO_SUCRE__NUREJ_10209417__"
        "CARLA_LOAYZA_ENMIENDA_COMPLEMENTACION_24H_BLOQUEO_SIREJ_AV223_Y_QR_ARIAL13_A4.pdf"
    )
    pdf_fisico_local = OUT_DIR / pdf_fisico_nombre
    pdf_fisico_roja = ROJA_DIR / pdf_fisico_nombre
    build_pdf(pdf_fisico_local, False, captura_gris, qr_paths, (s_marvin, s_tapia, s_abog))
    shutil.copy2(pdf_fisico_local, pdf_fisico_roja)

    # Also copy the 1-page official 02/12 SIREJ rejection receipt right alongside in OUT_DIR & ROJA_DIR as Annex
    anexo_bloqueo_nombre = (
        "ANEXO_01_AL_JUZGADO_3_DEL_TRABAJO_SUCRE__NUREJ_10209417__"
        "COMPROBANTE_OFICIAL_BLOQUEO_SIREJ_02DIC2026_150947_A4.pdf"
    )
    if RECIBO_BLOQUEO_02DIC.exists():
        shutil.copy2(RECIBO_BLOQUEO_02DIC, OUT_DIR / anexo_bloqueo_nombre)
        shutil.copy2(RECIBO_BLOQUEO_02DIC, ROJA_DIR / anexo_bloqueo_nombre)

    # 3. Build Editable .DOCX (Arial 13 pt)
    docx_nombre = (
        "ENVIAR_AL_JUZGADO_3_DEL_TRABAJO_SUCRE__NUREJ_10209417__"
        "CARLA_LOAYZA_ENMIENDA_COMPLEMENTACION_24H_BLOQUEO_SIREJ_AV223_Y_QR_ARIAL13.docx"
    )
    docx_local = OUT_DIR / docx_nombre
    build_docx(docx_local, captura_gris, qr_paths)

    # 4. Build Signed SIREJ-WEB PDF (< 1.85 MB) with 3 crisp signatures + 02/12 receipt + AV223/SEPREC/AV131 compact annex
    tmp_firmado = ASSETS_TMP / "_tmp_memorial_firmado.pdf"
    build_pdf(tmp_firmado, True, captura_gris, qr_paths, (s_marvin, s_tapia, s_abog))

    pdf_sirej_nombre = (
        "01_JUZGADO_3_TRABAJO__NUREJ_10209417__"
        "CARLA_ENMIENDA_24H_BLOQUEO_SIREJ_FIRMADO_CON_COMPROBANTE_Y_AV223_A4.pdf"
    )
    pdf_sirej_out = SIREJ_OUT_DIR / pdf_sirej_nombre
    pdf_sirej_copy = OUT_DIR / pdf_sirej_nombre

    writer = PdfWriter()
    for pg in PdfReader(str(tmp_firmado)).pages:
        writer.add_page(pg)
    if RECIBO_BLOQUEO_02DIC.exists():
        for pg in PdfReader(str(RECIBO_BLOQUEO_02DIC)).pages:
            writer.add_page(pg)
    if ANEXO_AV223.exists():
        for pg in PdfReader(str(ANEXO_AV223)).pages:
            writer.add_page(pg)
    with open(pdf_sirej_out, "wb") as f:
        writer.write(f)
    shutil.copy2(pdf_sirej_out, pdf_sirej_copy)

    # Also save pure signed memorial (without annexes, ultra-light ~250 KB) in case user wants single-file upload
    pdf_sirej_solo = SIREJ_OUT_DIR / (
        "02_JUZGADO_3_TRABAJO__NUREJ_10209417__"
        "CARLA_ENMIENDA_24H_BLOQUEO_SIREJ_SOLO_MEMORIAL_FIRMADO_A4.pdf"
    )
    shutil.copy2(tmp_firmado, pdf_sirej_solo)

    # 5. Save complete Markdown text
    md_path = OUT_DIR / "00_MEMORIAL_COMPLETO_ENMIENDA_24H_BLOQUEO_SIREJ_CARLA_10209417_03DIC2026.md"
    md_path.write_text(build_markdown(), encoding="utf-8")

    # 6. Verify page counts, file sizes, and SHA-256
    pags_fis = len(PdfReader(str(pdf_fisico_local)).pages)
    pags_sirej = len(PdfReader(str(pdf_sirej_out)).pages)
    sz_fis_mb = pdf_fisico_local.stat().st_size / (1024 * 1024)
    sz_sirej_mb = pdf_sirej_out.stat().st_size / (1024 * 1024)
    sz_solo_mb = pdf_sirej_solo.stat().st_size / (1024 * 1024)

    manifest = {
        "generado_en": datetime.now(TZ_BO).strftime("%Y-%m-%d %H:%M:%S %z"),
        "nurej": "10209417",
        "causa": "47/2026",
        "notificacion_oficial": "03/12/2026 11:24:10 · Cédula 10209417-52 · id=18640736 · RFA00",
        "vencimiento_enmienda_24h": "04/12/2026 11:24:10 (Art. 226.III-IV CPC suspende plazo apelación 5 días)",
        "archivos": {
            "pdf_fisico_carpeta_roja": {
                "path": str(pdf_fisico_roja),
                "pages": pags_fis,
                "size_mb": round(sz_fis_mb, 3),
                "sha256": sha256_file(pdf_fisico_roja),
            },
            "docx_editable": {
                "path": str(docx_local),
                "size_kb": round(docx_local.stat().st_size / 1024, 1),
                "sha256": sha256_file(docx_local),
            },
            "pdf_sirej_firmado_completo": {
                "path": str(pdf_sirej_out),
                "pages": pags_sirej,
                "size_mb": round(sz_sirej_mb, 3),
                "under_1_85_mb": sz_sirej_mb < 1.85,
                "sha256": sha256_file(pdf_sirej_out),
            },
            "pdf_sirej_firmado_solo_memorial": {
                "path": str(pdf_sirej_solo),
                "pages": len(PdfReader(str(pdf_sirej_solo)).pages),
                "size_mb": round(sz_solo_mb, 3),
                "sha256": sha256_file(pdf_sirej_solo),
            },
            "markdown_completo": str(md_path),
        },
    }
    (OUT_DIR / "manifiesto_enmienda_24h_10209417_03dic2026.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    print(json.dumps(manifest, ensure_ascii=False, indent=2))
    if sz_sirej_mb >= 1.85:
        raise RuntimeError(f"ALERTA: PDF SIREJ-WEB supera 1.85 MB ({sz_sirej_mb:.3f} MB)")


if __name__ == "__main__":
    main()
