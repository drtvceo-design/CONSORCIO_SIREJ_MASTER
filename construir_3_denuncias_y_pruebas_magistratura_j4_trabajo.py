#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
construir_3_denuncias_y_pruebas_magistratura_j4_trabajo.py

Construye las 3 DENUNCIAS DISCIPLINARIAS AUTÓNOMAS Y SEPARADAS CON TODAS SUS PRUEBAS
DOCUMENTALES INTEGRADAS EN A4 BLANCO/NEGRO Y ESCALA DE GRISES PURA, excluyendo por
completo cualquier denuncia o reproche contra las Vocales de la Sala Social 1ª:

  1. DENUNCIA 01 -> JUEZ(A) DISCIPLINARIO(A) — Abg. Carla A. Ramírez Sánchez
     (Secretaria Juzgado 4° del Trabajo, usuaria SIREJ RCC00)
     Tipo único: Falta Grave — Art. 187 numeral 16 Ley N° 025.
     Pruebas integradas: Pruebas 01 a 09 completas en A4 escala de grises.

  2. DENUNCIA 02 -> TRIBUNAL DISCIPLINARIO — Dra. Olga Valda Guzmán
     (Jueza de Partido 4° del Trabajo, usuaria SIREJ OVG00)
     Tipo único: Falta Gravísima — Art. 188 Parágrafo I numeral 12 Ley N° 025
     (Suspensión Provisional Art. 197.II + Destitución Definitiva Art. 208.III).
     Pruebas integradas: Pruebas 01 a 06 completas en A4 escala de grises.

  3. DENUNCIA 03 -> JUEZ(A) DISCIPLINARIO(A) — Dra. Olga Valda Guzmán
     (Jueza de Partido 4° del Trabajo, usuaria SIREJ OVG00)
     Tipo único: Falta Grave — Art. 187 numeral 14 Ley N° 025
     (Asimetría procesal extrema y retardo/obstrucción de la defensa).
     Pruebas integradas: Pruebas 01 a 06 completas en A4 escala de grises.

Reglas cumplidas y verificadas automáticamente:
- CERO denuncia ni reproche contra las Vocales de la Sala Social 1ª.
- CERO mención del código '10110331' en nombres de archivo, encabezados, SUMA,
  títulos, índice de pruebas, separadores ni PETITORIO.
- Tamaño A4 exacto (210 x 297 mm) y escala de grises pura (max_chroma_diff == 0)
  en el 100 % de las páginas (memoriales + índice + separadores + pruebas).
- Salidas:
  * /Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS/ -> 3 PDFs A4 integrados
    (memorial limpio para firma física + pruebas completas).
  * /Users/kuchimac/CONSORCIO_SIREJ_MASTER/07_PAQUETES_MAGISTRATURA_SEPARADOS_30_21_27_NOV_2026/:
    - Copia espejo de los 3 PDFs A4 integrados con pruebas.
    - 01_SOLO_MEMORIALES_Y_DOCX/: 3 memoriales .pdf y .docx editables.
    - 02_VIRTUALES_FIRMADOS_CON_PRUEBAS_MENOR_9MB/: 3 PDFs firmados digitalmente < 9 MB.
"""

from __future__ import annotations

import io
import shutil
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm as DocxCm, Pt as DocxPt, RGBColor
import numpy as np
import pypdfium2 as pdfium
from PIL import Image, ImageOps
from pypdf import PdfReader, PdfWriter
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.pdfgen import canvas as rl_canvas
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

# ---------------------------------------------------------------------------
# Rutas maestras y fuentes probatorias verificadas
# ---------------------------------------------------------------------------
BASE_MASTER = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
EXP_DIR = BASE_MASTER / "04_EXPEDIENTES_SIREJ" / "02_LABORAL_CNS" / "10110331_Marcela_Lab4"
ACTS_DIR = EXP_DIR / "AUTOS_DE_VISTA_Y_APELACIONES_20261127"
MAPEO_DIR = EXP_DIR / "MAPEO_MILIMETRICO"
DOSSIER_DIR = EXP_DIR / "DOSSIER_PRUEBAS_MAGISTRATURA_MANIPULACION_SIREJ_Y_PRUEBAS_NO_SUBIDAS"
CAP_1232_DIR = DOSSIER_DIR / "02_CORTE_SIREJ_27_NOV_12H32"
CAP_1911_DIR = DOSSIER_DIR / "03_CORTE_SIREJ_27_NOV_19H11"
CAP_NOCHE_DIR = EXP_DIR / "CAPTURAS_CONGELADAS_27_NOV_2026_NOCHE_SHA256"
ANEX_DIR = BASE_MASTER / "00_ANEXOS_QR" / "10110331"
SIG_DIR = BASE_MASTER / "00_ANEXOS_QR" / "firmas_escaneadas"
AV_DIR = (
    BASE_MASTER
    / "04_EXPEDIENTES_ACTUALIZADOS"
    / "02_LABORAL_CNS"
    / "00_AUTOS_DE_VISTA_SALA_SOCIAL_2026"
    / "01_PDFS_ORIGINALES"
)

ROJA_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
OUT_DIR = BASE_MASTER / "07_PAQUETES_MAGISTRATURA_SEPARADOS_30_21_27_NOV_2026"
OUT_MEM_DOCX = OUT_DIR / "01_SOLO_MEMORIALES_Y_DOCX"
OUT_VIRT_9MB = OUT_DIR / "02_VIRTUALES_FIRMADOS_CON_PRUEBAS_MENOR_9MB"
TMP_DIR = OUT_DIR / "_tmp_build_j4"

# Archivos de evidencia verificados
F_SEPREC_CERT = ANEX_DIR / "11__CERTIFICADO_MATRICULA_COMERCIO_SEPREC_1176350_2026_VASER_LIPO_CENTER_SRL_MARVIN_MEDRANO_QR_GX5X12Y891.pdf"
F_SEPREC_DOSSIER = ANEX_DIR / "12__DOSSIER_SEPREC_QR_VASER_LIPO_CENTER_SRL_REPRESENTANTE_LEGAL_MARVIN_GILMAR_MEDRANO_CHAMOSO_PODER_224_2026_QR_F37moRvsfJC2.pdf"
F_ACT_370 = ACTS_DIR / "ACT_370_10-11-2026_18_56_21_AUTO_-__Sirej-AUTO_-_10-11-2026_18_56_21.pdf"
F_ACT_377 = ACTS_DIR / "ACT_377_13-11-2026_16_55_36_DECRETO_-__Sirej-DECRETO_-_13-11-2026_16_55_36.pdf"
F_ACT_386 = ACTS_DIR / "ACT_386_18-11-2026_09_20_28_DECRETO_-__Sirej-DECRETO_-_18-11-2026_09_20_28.pdf"
F_ACT_291 = ACTS_DIR / "ACT_291_20-07-2026_10_45_24_AUTO_-__Sirej-AUTO_-_20-07-2026_10_45_24.pdf"
F_ACT_361 = ACTS_DIR / "ACT_361_26-10-2026_19_34_44_AUTO_-__Sirej-AUTO_-_26-10-2026_19_34_44.pdf"

F_SELLO_18449421 = DOSSIER_DIR / "05_CARGOS_SIREJ_Y_SELLOS_FOTOGRAFICOS/SELLO_CARGO_SIREJ_18449421_20_OCT_2026_15H40_F6_D0_REBELDIA_MARCELA_FS_1384_1389.jpg"
F_SELLO_18489943 = DOSSIER_DIR / "05_CARGOS_SIREJ_Y_SELLOS_FOTOGRAFICOS/SELLO_CARGO_SIREJ_18489943_29_OCT_2026_10H08_F11_D0_1RA_APELACION_CONCEDIDA_FS_1393_1403.jpg"
F_SELLO_18545685 = DOSSIER_DIR / "05_CARGOS_SIREJ_Y_SELLOS_FOTOGRAFICOS/SELLO_CARGO_SIREJ_18545685_12_NOV_2026_11H13_F1_D0_CUMPLIMIENTO_RECAUDOS_1RA_APELACION.jpg"
F_SELLO_18551905 = DOSSIER_DIR / "05_CARGOS_SIREJ_Y_SELLOS_FOTOGRAFICOS/SELLO_CARGO_SIREJ_18551905_13_NOV_2026_11H40_F12_D31_2DA_APELACION_PENDIENTE_CONCESION.jpg"
F_CARGO_10B = DOSSIER_DIR / "05_CARGOS_SIREJ_Y_SELLOS_FOTOGRAFICOS/CARGO_SIREJ_10110331_10B_Juzgado4Lab_Marcela_DobleAlzada_QR_20261127_064914_A4.pdf"

F_MEM_18545685 = MAPEO_DIR / "MEMORIAL_18545685.pdf"
F_MEM_18551905 = MAPEO_DIR / "MEMORIAL_18551905.pdf"
F_MEM_18567312 = MAPEO_DIR / "MEMORIAL_18567312.pdf"

F_CAS_258 = MAPEO_DIR / "CAS_258_19-11-2026_18_18_57_NOTIFICACION_A_PARTES__notificacion-10110331-129.pdf"
F_CAS_263 = CAP_1911_DIR / "CAS_263_27-11-2026_15_44_10_NOTIFICACION_A_PARTES__notificacion-10110331-134.pdf"
F_CAS_264 = CAP_1911_DIR / "CAS_264_27-11-2026_15_44_10_NOTIFICACION_A_PARTES__notificacion-10110331-133.pdf"

F_AUTO_27_NOV_JPG = ANEX_DIR / "04_AUTO_EN_BLANCO_27_NOV_2026_ORDENA_ALLANAMIENTO_EN_CALLE_COLON_2056_Y_DIAS_INHABILES.jpg"
F_TARRAGA_P1_JPG = ANEX_DIR / "02_MEMORIAL_TARRAGA_Y_CUETO_PAG1_SOLICITA_ALLANAMIENTO_Y_DIAS_INHABILES.jpg"
F_TARRAGA_P2_JPG = ANEX_DIR / "03_MEMORIAL_TARRAGA_Y_CUETO_PAG2_SIN_FIRMA_DE_MARCELA_VARGAS_RECIBIDO_18_NOV_2026.jpg"

F_ACTUADOS_1232 = CAP_1232_DIR / "20261127_1232_10110331_ACTUADOS.pdf"
F_ACTUADOS_NOCHE = CAP_NOCHE_DIR / "03_10110331_ACTUADOS_COMPLETOS.pdf"
F_DOC_EXT_PDF = CAP_NOCHE_DIR / "04_10110331_DOCUMENTOS_EXTERNOS.pdf"
F_DOC_EXT_PNG = CAP_NOCHE_DIR / "04_10110331_DOCUMENTOS_EXTERNOS.png"
F_PARTES_PDF = CAP_NOCHE_DIR / "01_10110331_EXPEDIENTE_PARTES.pdf"

F_AV_131 = AV_DIR / "01__AV_131_2026__02_SEP_2026__NUREJ_10140091_CNS1.pdf"
F_AV_157 = AV_DIR / "03__AV_157_2026_CCF_002485__11_SEP_2026__NUREJ_10110331_MARCELA_VARGAS.pdf"

SIG_TAPIA_RAW = SIG_DIR / "clean_tapia_firma_huella.png"
SIG_ABOG_RAW = SIG_DIR / "clean_abogado_saavedra_sello.png"

# ---------------------------------------------------------------------------
# Estilos ReportLab A4 estrictos B/N y Escala de Grises
# ---------------------------------------------------------------------------
_BASE = getSampleStyleSheet()
FONT_REG = "Times-Roman"
FONT_BOLD = "Times-Bold"
FONT_ITAL = "Times-Italic"

ST_DEST = ParagraphStyle("dest", parent=_BASE["Normal"], fontName=FONT_BOLD, fontSize=12.5, leading=16, alignment=TA_LEFT, textColor=colors.black, spaceAfter=6)
ST_META = ParagraphStyle("meta", parent=_BASE["Normal"], fontName=FONT_BOLD, fontSize=10.5, leading=14, alignment=TA_LEFT, textColor=colors.black)
ST_SUMA = ParagraphStyle("suma", parent=_BASE["Normal"], fontName=FONT_BOLD, fontSize=12.0, leading=15.5, alignment=TA_JUSTIFY, textColor=colors.black)
ST_H = ParagraphStyle("heading", parent=_BASE["Normal"], fontName=FONT_BOLD, fontSize=12.2, leading=15.5, alignment=TA_LEFT, textColor=colors.black)
ST_B = ParagraphStyle("body", parent=_BASE["Normal"], fontName=FONT_REG, fontSize=12.5, leading=16.5, alignment=TA_JUSTIFY, textColor=colors.black, spaceAfter=7)
ST_Q = ParagraphStyle("quote", parent=_BASE["Normal"], fontName=FONT_ITAL, fontSize=11.5, leading=15.0, alignment=TA_JUSTIFY, leftIndent=14, rightIndent=10, textColor=colors.black, spaceAfter=7)
ST_CAP = ParagraphStyle("caption", parent=_BASE["Normal"], fontName=FONT_BOLD, fontSize=9.5, leading=12.0, alignment=TA_CENTER, textColor=colors.black, spaceBefore=3, spaceAfter=6)
ST_CELL_H = ParagraphStyle("cell_h", parent=_BASE["Normal"], fontName=FONT_BOLD, fontSize=10.2, leading=12.8, alignment=TA_LEFT, textColor=colors.black)
ST_CELL = ParagraphStyle("cell", parent=_BASE["Normal"], fontName=FONT_REG, fontSize=10.2, leading=13.2, alignment=TA_JUSTIFY, textColor=colors.black)
ST_SIG = ParagraphStyle("sig", parent=_BASE["Normal"], fontName=FONT_BOLD, fontSize=10.5, leading=13.5, alignment=TA_CENTER, textColor=colors.black)


# ---------------------------------------------------------------------------
# Utilidades de imagen y PDF en escala de grises pura ('L')
# ---------------------------------------------------------------------------
def make_gray_transparent_sig(src_png: Path, out_png: Path, white_thresh: int = 238) -> Path:
    """Convierte firma escaneada a RGBA estricto en escala de grises pura (R=G=B)."""
    im = Image.open(src_png).convert("RGBA")
    out_pixels = []
    for r, g, b, a in im.getdata():
        lum = int(0.299 * r + 0.587 * g + 0.114 * b)
        if lum >= white_thresh or a < 20:
            out_pixels.append((255, 255, 255, 0))
        else:
            out_pixels.append((lum, lum, lum, a))
    im.putdata(out_pixels)
    out_png.parent.mkdir(parents=True, exist_ok=True)
    im.save(out_png, format="PNG")
    return out_png


def to_gray_png(src_path: Path, out_name: str, max_w: int = 1400) -> Path:
    TMP_DIR.mkdir(parents=True, exist_ok=True)
    out = TMP_DIR / f"{out_name}.png"
    im = Image.open(src_path)
    im = ImageOps.exif_transpose(im).convert("L")
    im = ImageOps.autocontrast(im, cutoff=1)
    if im.width > max_w:
        im = im.resize((max_w, int(im.height * max_w / float(im.width))), Image.Resampling.LANCZOS)
    im.save(out, format="PNG", optimize=True)
    return out


def render_pdf_gray_png(pdf_path: Path, page_1idx: int, out_name: str, scale: float = 2.0) -> Path:
    TMP_DIR.mkdir(parents=True, exist_ok=True)
    out = TMP_DIR / f"{out_name}.png"
    doc = pdfium.PdfDocument(str(pdf_path))
    idx = max(0, min(len(doc) - 1, page_1idx - 1))
    pil_im = doc[idx].render(scale=scale).to_pil()
    doc.close()
    pil_im = ImageOps.autocontrast(pil_im.convert("L"), cutoff=1)
    pil_im.save(out, format="PNG", optimize=True)
    return out


def rl_fit_image(img_path: Path, max_w: float, max_h: float) -> RLImage:
    with Image.open(img_path) as im:
        w, h = im.size
    ratio = min(max_w / float(w), max_h / float(h))
    return RLImage(str(img_path), width=w * ratio, height=h * ratio)


def make_gray_pair_plate(img1: Path, cap1: str, img2: Path, cap2: str, placa_title: str) -> list:
    col_w = 7.35 * cm
    max_h = 8.4 * cm
    t = Table(
        [
            [rl_fit_image(img1, col_w - 6, max_h), rl_fit_image(img2, col_w - 6, max_h)],
            [Paragraph(cap1, ST_CAP), Paragraph(cap2, ST_CAP)],
        ],
        colWidths=[col_w, col_w],
    )
    t.setStyle(
        TableStyle(
            [
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, 0), "MIDDLE"),
                ("VALIGN", (0, 1), (-1, 1), "TOP"),
                ("BOX", (0, 0), (0, 0), 0.7, colors.black),
                ("BOX", (1, 0), (1, 0), 0.7, colors.black),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#F2F2F2")),
            ]
        )
    )
    return [KeepTogether([Paragraph(f"<b>{placa_title}</b>", ST_CAP), t, Spacer(1, 6)])]


# ---------------------------------------------------------------------------
# Plantillas ReportLab A4 para Memoriales, Índice de Pruebas y Fojas Anexas
# ---------------------------------------------------------------------------
def seccion_titulo(txt: str) -> list:
    tbl = Table([[Paragraph(txt, ST_H)]], colWidths=[15.0 * cm])
    tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#EDEDED")),
                ("LINEABOVE", (0, 0), (-1, -1), 0.8, colors.black),
                ("LINEBELOW", (0, 0), (-1, -1), 0.8, colors.black),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ("LEFTPADDING", (0, 0), (-1, -1), 7),
                ("RIGHTPADDING", (0, 0), (-1, -1), 7),
            ]
        )
    )
    return [Spacer(1, 6), tbl, Spacer(1, 5)]


def box_suma_y_cabecera(ref_box: str, suma_txt: str) -> list:
    ref_tbl = Table([[Paragraph(ref_box, ST_META)]], colWidths=[15.0 * cm])
    ref_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F3F3F3")),
                ("BOX", (0, 0), (-1, -1), 1.0, colors.black),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ("LEFTPADDING", (0, 0), (-1, -1), 8),
                ("RIGHTPADDING", (0, 0), (-1, -1), 8),
            ]
        )
    )
    suma_tbl = Table([[Paragraph(suma_txt, ST_SUMA)]], colWidths=[15.0 * cm])
    suma_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F7F7F7")),
                ("LINEABOVE", (0, 0), (-1, -1), 0.9, colors.black),
                ("LINEBELOW", (0, 0), (-1, -1), 0.9, colors.black),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ]
        )
    )
    return [ref_tbl, Spacer(1, 6), suma_tbl, Spacer(1, 8)]


def matriz_hexagonal_table(filas: list[tuple[str, str]]) -> Table:
    rows = [[Paragraph("ELEMENTO EXIGIDO (ACUERDO N° 020/2018)", ST_CELL_H), Paragraph("PRECISIÓN FÁCTICA Y NORMATIVA VERIFICADA", ST_CELL_H)]]
    for k, v in filas:
        rows.append([Paragraph(f"<b>{k}</b>", ST_CELL), Paragraph(v, ST_CELL)])
    t = Table(rows, colWidths=[4.2 * cm, 10.8 * cm], repeatRows=1)
    t.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E5E5E5")),
                ("GRID", (0, 0), (-1, -1), 0.6, colors.black),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ]
        )
    )
    return t


def bloque_firmas(sig_t: Path | None, sig_a: Path | None) -> Table:
    def make_col(sig_img: Path | None, lines_html: str) -> list:
        cell_items = []
        if sig_img is not None:
            cell_items.append(rl_fit_image(sig_img, 4.8 * cm, 2.2 * cm))
        else:
            cell_items.append(Spacer(1, 1.5 * cm))
        cell_items.append(Paragraph(f"_____________________________<br/>{lines_html}", ST_SIG))
        return cell_items

    left = make_col(
        sig_t,
        "<b>Dr. Ignacio Pastor Tapia Vargas</b><br/>C.I. N° 1115682 CH. — Mat. Prof. T-677<br/>DENUNCIANTE EN DEFENSA MATERIAL Y TÉCNICA",
    )
    right = make_col(
        sig_a,
        "<b>Dr. Julio César Saavedra Gonzales</b><br/>ABOGADO PATROCINANTE<br/>RPA N° 5571820JCSG — ICACH N° 4582",
    )
    t = Table([[left, right]], colWidths=[7.5 * cm, 7.5 * cm])
    t.setStyle(TableStyle([("ALIGN", (0, 0), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "BOTTOM")]))
    return t


def build_memorial_pdf_bytes(flowables: list, doc_title: str, cintilla_p2: str) -> bytes:
    buf = io.BytesIO()
    W, H = A4

    def draw_p1(canv, doc):
        canv.saveState()
        canv.setStrokeColor(colors.black)
        canv.setLineWidth(0.5)
        canv.line(3.0 * cm, 2.35 * cm, W - 3.0 * cm, 2.35 * cm)
        canv.setFont(FONT_REG, 10)
        canv.setFillColor(colors.black)
        canv.drawCentredString(W / 2.0, 1.75 * cm, f"{doc.page}")
        canv.restoreState()

    def draw_p2(canv, doc):
        canv.saveState()
        canv.setFont(FONT_BOLD, 8.8)
        canv.setFillColor(colors.black)
        canv.drawCentredString(W / 2.0, H - 4.15 * cm, cintilla_p2)
        canv.setStrokeColor(colors.black)
        canv.setLineWidth(0.5)
        canv.line(3.0 * cm, H - 4.35 * cm, W - 3.0 * cm, H - 4.35 * cm)
        canv.line(3.0 * cm, 2.35 * cm, W - 3.0 * cm, 2.35 * cm)
        canv.setFont(FONT_REG, 10)
        canv.drawCentredString(W / 2.0, 1.75 * cm, f"{doc.page}")
        canv.restoreState()

    doc = BaseDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=3.0 * cm,
        rightMargin=3.0 * cm,
        topMargin=5.0 * cm,
        bottomMargin=3.0 * cm,
        title=doc_title,
        author="Dr. Ignacio Pastor Tapia Vargas / Dr. Julio César Saavedra Gonzales",
    )
    frame1 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 8.0 * cm, leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0, id="f1")
    frame2 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 7.6 * cm, leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0, id="f2")
    doc.addPageTemplates(
        [
            PageTemplate(id="First", frames=[frame1], onPage=draw_p1),
            PageTemplate(id="Later", frames=[frame2], onPage=draw_p2),
        ]
    )
    doc.build([NextPageTemplate("Later")] + list(flowables))
    return buf.getvalue()


# ---------------------------------------------------------------------------
# Construcción de Cuaderno A4 de Pruebas en Escala de Grises Pura ('L')
# ---------------------------------------------------------------------------
def build_indice_pruebas_pdf_bytes(spec: dict) -> bytes:
    """Genera la carátula + Índice Forense de Pruebas en A4 estricto B/N."""
    buf = io.BytesIO()
    W, H = A4

    def on_pg(canv, doc):
        canv.saveState()
        canv.setStrokeColor(colors.black)
        canv.setLineWidth(0.5)
        canv.line(3.0 * cm, 2.35 * cm, W - 3.0 * cm, 2.35 * cm)
        canv.setFont(FONT_REG, 10)
        canv.setFillColor(colors.black)
        canv.drawCentredString(W / 2.0, 1.75 * cm, f"Índice Pág. {doc.page}")
        canv.restoreState()

    doc = BaseDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=3.0 * cm,
        rightMargin=3.0 * cm,
        topMargin=4.6 * cm,
        bottomMargin=3.0 * cm,
        title=f"INDICE PRUEBAS {spec['slug']}",
    )
    f = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 7.6 * cm, leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
    doc.addPageTemplates([PageTemplate(id="Idx", frames=[f], onPage=on_pg)])

    flow = []
    hdr_tbl = Table(
        [[Paragraph(spec["pruebas_header"], ST_H)]],
        colWidths=[15.0 * cm],
    )
    hdr_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#EAEAEA")),
                ("BOX", (0, 0), (-1, -1), 1.0, colors.black),
                ("TOPPADDING", (0, 0), (-1, -1), 7),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
                ("LEFTPADDING", (0, 0), (-1, -1), 8),
                ("RIGHTPADDING", (0, 0), (-1, -1), 8),
            ]
        )
    )
    flow.append(hdr_tbl)
    flow.append(Spacer(1, 6))
    flow.append(
        Paragraph(
            f"<b>DENUNCIANTE:</b> Ignacio Pastor Tapia Vargas (Por sí solo — C.I. 1115682 CH.)<br/>"
            f"<b>{spec['denunciada_label']}</b><br/>"
            f"<b>TIPO DISCIPLINARIO ÚNICO:</b> {spec['tipo_label']}",
            ST_META,
        )
    )
    flow.append(Spacer(1, 8))

    rows = [
        [
            Paragraph("N°", ST_CELL_H),
            Paragraph("PIEZA PROBATORIA INTEGRADA", ST_CELL_H),
            Paragraph("FINALIDAD PROBATORIA EN ESTA DENUNCIA", ST_CELL_H),
        ]
    ]
    for pnum, ptitle, ppurp, _sources in spec["pruebas_plan"]:
        rows.append([Paragraph(f"<b>{pnum}</b>", ST_CELL), Paragraph(f"<b>{ptitle}</b>", ST_CELL), Paragraph(ppurp, ST_CELL)])

    t = Table(rows, colWidths=[1.4 * cm, 6.2 * cm, 7.4 * cm], repeatRows=1)
    t.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E2E2E2")),
                ("GRID", (0, 0), (-1, -1), 0.6, colors.black),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ("LEFTPADDING", (0, 0), (-1, -1), 5),
                ("RIGHTPADDING", (0, 0), (-1, -1), 5),
            ]
        )
    )
    flow.append(t)
    doc.build(flow)
    return buf.getvalue()


def make_separator_page_bytes(pnum: str, ptitle: str, ppurp: str, sub_ref: str) -> bytes:
    """Separador A4 sobrio en escala de grises pura, SIN '10110331'."""
    assert "10110331" not in ptitle and "10110331" not in ppurp and "10110331" not in sub_ref
    buf = io.BytesIO()
    W, H = A4
    doc = BaseDocTemplate(buf, pagesize=A4, leftMargin=3.0 * cm, rightMargin=3.0 * cm, topMargin=6.0 * cm, bottomMargin=3.0 * cm)
    f = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 9.0 * cm, leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
    doc.addPageTemplates([PageTemplate(id="Sep", frames=[f])])

    box = Table(
        [
            [Paragraph(f"PRUEBA DOCUMENTAL {pnum}", ParagraphStyle("sp1", fontName=FONT_BOLD, fontSize=15, leading=19, alignment=TA_CENTER, textColor=colors.black))],
            [Paragraph(ptitle, ParagraphStyle("sp2", fontName=FONT_BOLD, fontSize=13, leading=17, alignment=TA_CENTER, textColor=colors.black))],
            [Paragraph(f"<b>Objeto probatorio:</b> {ppurp}", ParagraphStyle("sp3", fontName=FONT_REG, fontSize=11.5, leading=15, alignment=TA_JUSTIFY, textColor=colors.black))],
            [Paragraph(sub_ref, ParagraphStyle("sp4", fontName=FONT_ITAL, fontSize=10, leading=13, alignment=TA_CENTER, textColor=colors.black))],
        ],
        colWidths=[15.0 * cm],
    )
    box.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E2E2E2")),
                ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#F4F4F4")),
                ("BOX", (0, 0), (-1, -1), 1.2, colors.black),
                ("LINEBELOW", (0, 0), (-1, 0), 0.8, colors.black),
                ("LINEBELOW", (0, 1), (-1, 1), 0.6, colors.black),
                ("TOPPADDING", (0, 0), (-1, -1), 10),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 10),
                ("LEFTPADDING", (0, 0), (-1, -1), 12),
                ("RIGHTPADDING", (0, 0), (-1, -1), 12),
            ]
        )
    )
    doc.build([Spacer(1, 3.0 * cm), box])
    return buf.getvalue()


def render_pil_to_a4_gray_pdf_page(
    pil_im: Image.Image, cintilla_top: str, footer_label: str, jpeg_q: int = 68, max_px: int = 1650
) -> bytes:
    """Empaqueta una imagen en una página A4 estrictamente en escala de grises ('L')."""
    gray = ImageOps.exif_transpose(pil_im).convert("L")
    gray = ImageOps.autocontrast(gray, cutoff=0.8)
    if max(gray.width, gray.height) > max_px:
        ratio = max_px / float(max(gray.width, gray.height))
        gray = gray.resize((int(gray.width * ratio), int(gray.height * ratio)), Image.Resampling.LANCZOS)

    jpg_buf = io.BytesIO()
    gray.save(jpg_buf, format="JPEG", quality=jpeg_q, optimize=True)
    jpg_buf.seek(0)

    W, H = A4
    pg_buf = io.BytesIO()
    c = rl_canvas.Canvas(pg_buf, pagesize=A4)
    c.setFont(FONT_BOLD, 8.5)
    c.setFillColor(colors.black)
    c.drawCentredString(W / 2.0, H - 1.35 * cm, cintilla_top[:102])
    c.setStrokeColor(colors.black)
    c.setLineWidth(0.5)
    c.line(1.8 * cm, H - 1.55 * cm, W - 1.8 * cm, H - 1.55 * cm)

    avail_w = W - 3.2 * cm
    avail_h = H - 3.6 * cm
    iw, ih = gray.size
    ratio = min(avail_w / float(iw), avail_h / float(ih))
    dw, dh = iw * ratio, ih * ratio
    x = (W - dw) / 2.0
    y = 1.65 * cm + (avail_h - dh) / 2.0
    c.drawImage(rl_canvas.ImageReader(jpg_buf), x, y, width=dw, height=dh)

    c.line(1.8 * cm, 1.45 * cm, W - 1.8 * cm, 1.45 * cm)
    c.setFont(FONT_REG, 8.5)
    c.drawCentredString(W / 2.0, 0.95 * cm, footer_label)
    c.showPage()
    c.save()
    return pg_buf.getvalue()


def append_prueba_sources(
    writer: PdfWriter,
    pnum: str,
    ptitle: str,
    ppurp: str,
    sub_ref: str,
    sources: list[tuple[Path, list[int] | None]],
    scale: float,
    jpeg_q: int,
    max_px: int,
) -> int:
    sep_bytes = make_separator_page_bytes(pnum, ptitle, ppurp, sub_ref)
    for sp in PdfReader(io.BytesIO(sep_bytes)).pages:
        writer.add_page(sp)

    added_pages = 0
    cintilla = f"PRUEBA DOCUMENTAL {pnum} — {ptitle}"
    for src_path, page_list in sources:
        assert src_path.exists(), f"Archivo fuente no encontrado: {src_path}"
        if src_path.suffix.lower() in (".jpg", ".jpeg", ".png"):
            with Image.open(src_path) as im:
                added_pages += 1
                pg_b = render_pil_to_a4_gray_pdf_page(
                    im, cintilla, f"Prueba {pnum} · Foja anexa {added_pages}", jpeg_q=jpeg_q, max_px=max_px
                )
                writer.add_page(PdfReader(io.BytesIO(pg_b)).pages[0])
        elif src_path.suffix.lower() == ".pdf":
            doc = pdfium.PdfDocument(str(src_path))
            total = len(doc)
            indices = [p - 1 for p in page_list if 1 <= p <= total] if page_list else list(range(total))
            for idx in indices:
                pil_im = doc[idx].render(scale=scale).to_pil()
                added_pages += 1
                pg_b = render_pil_to_a4_gray_pdf_page(
                    pil_im, cintilla, f"Prueba {pnum} · Foja anexa {added_pages}", jpeg_q=jpeg_q, max_px=max_px
                )
                writer.add_page(PdfReader(io.BytesIO(pg_b)).pages[0])
            doc.close()
        else:
            raise ValueError(f"Extensión no soportada: {src_path}")
    return added_pages


# ---------------------------------------------------------------------------
# Generador paralelo .DOCX editable en blanco y negro
# ---------------------------------------------------------------------------
def build_docx_file(spec: dict, out_docx: Path) -> None:
    d = docx.Document()
    sec = d.sections[0]
    sec.page_width = DocxCm(21.0)
    sec.page_height = DocxCm(29.7)
    sec.top_margin = DocxCm(5.0)
    sec.bottom_margin = DocxCm(3.0)
    sec.left_margin = DocxCm(3.0)
    sec.right_margin = DocxCm(3.0)
    sec.different_first_page_header_footer = True

    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_h = hdr.add_run(spec["cintilla_p2"])
    r_h.bold = True
    r_h.font.name = "Times New Roman"
    r_h.font.size = DocxPt(9.0)
    r_h.font.color.rgb = RGBColor(0, 0, 0)

    def add_p(txt: str, bold: bool = False, italic: bool = False, size: float = 12.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
        p = d.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_after = DocxPt(6)
        r = p.add_run(txt)
        r.bold = bold
        r.italic = italic
        r.font.name = "Times New Roman"
        r.font.size = DocxPt(size)
        r.font.color.rgb = RGBColor(0, 0, 0)
        return p

    add_p(spec["destinatario"].replace("<br/>", "\n"), bold=True, size=12.5, align=WD_ALIGN_PARAGRAPH.LEFT)
    add_p(spec["ref_box"].replace("<br/>", "\n").replace("<b>", "").replace("</b>", ""), bold=True, size=10.5, align=WD_ALIGN_PARAGRAPH.LEFT)
    add_p(spec["suma"].replace("<br/>", "\n").replace("<b>", "").replace("</b>", ""), bold=True, size=12.0)

    for block in spec["sections"]:
        add_p(block["title"], bold=True, size=12.2, align=WD_ALIGN_PARAGRAPH.LEFT)
        for kind, content in block["items"]:
            if kind in ("p", "q"):
                clean = content.replace("<br/>", "\n").replace("<b>", "").replace("</b>", "").replace("<i>", "").replace("</i>", "")
                add_p(clean, italic=(kind == "q"), size=11.5 if kind == "q" else 12.5)
            elif kind == "matrix":
                tbl = d.add_table(rows=1, cols=2)
                tbl.style = "Table Grid"
                tbl.rows[0].cells[0].text = "ELEMENTO EXIGIDO (ACUERDO N° 020/2018)"
                tbl.rows[0].cells[1].text = "PRECISIÓN FÁCTICA Y NORMATIVA"
                for k, v in content:
                    row = tbl.add_row().cells
                    row[0].text = k
                    row[1].text = v.replace("<b>", "").replace("</b>", "")
            elif kind == "pair":
                i1, c1, i2, c2, title = content
                add_p(title, bold=True, size=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)
                t_img = d.add_table(rows=2, cols=2)
                t_img.style = "Table Grid"
                t_img.rows[0].cells[0].paragraphs[0].add_run().add_picture(str(i1), width=DocxCm(7.0))
                t_img.rows[0].cells[1].paragraphs[0].add_run().add_picture(str(i2), width=DocxCm(7.0))
                t_img.rows[1].cells[0].text = c1
                t_img.rows[1].cells[1].text = c2

    add_p(spec["petitorio_title"], bold=True, size=12.2, align=WD_ALIGN_PARAGRAPH.LEFT)
    for pt in spec["petitorio_items"]:
        add_p(pt.replace("<br/>", "\n").replace("<b>", "").replace("</b>", ""), size=12.5)
    for ox in (spec["otrosi_1"], spec["otrosi_2"], spec["otrosi_3"]):
        add_p(ox.replace("<br/>", "\n").replace("<b>", "").replace("</b>", ""), size=12.5)
    add_p("Será Justicia.\nSucre, 27 de noviembre de 2026.", size=12.5, align=WD_ALIGN_PARAGRAPH.LEFT)
    add_p(
        "\n\n_____________________________          _____________________________\n"
        "Dr. Ignacio Pastor Tapia Vargas          Dr. Julio César Saavedra Gonzales\n"
        "C.I. N° 1115682 CH. — Mat. T-677          ABOGADO — RPA N° 5571820JCSG",
        bold=True,
        size=10.5,
        align=WD_ALIGN_PARAGRAPH.CENTER,
    )
    out_docx.parent.mkdir(parents=True, exist_ok=True)
    d.save(str(out_docx))


# ---------------------------------------------------------------------------
# Textos comunes verificados (CERO reproche a Vocales; 100% Juzgado 4° Trabajo)
# ---------------------------------------------------------------------------
APERSONAMIENTO_COMUN = (
    "<b>IGNACIO PASTOR TAPIA VARGAS</b>, mayor de edad, hábil por derecho, de profesión Médico Cirujano "
    "(<b>Matrícula Profesional N° T-677</b>), con <b>C.I. N° 1115682 CH.</b>, con domicilio procesal en Calle Colón "
    "N° 526, Planta Baja, Oficina N° 1 de esta ciudad de Sucre; compareciendo ante Su Autoridad <b>POR SÍ SOLO Y POR "
    "DERECHO PROPIO</b> en defensa directa de mis garantías constitucionales del debido proceso y la seguridad jurídica "
    "(Artículo 184 Parágrafo I de la Ley N° 025 y Artículos 24 y 115 Parágrafo II de la CPE) —dejando constancia registral "
    "mediante <b>Certificado de Matrícula de Comercio SEPREC N° 1176350/2026 (QR: GX5X12Y891)</b> y <b>Testimonio de Poder "
    "N° 224/2026 (QR: F37moRvsfJC2)</b> de que la persona jurídica <b>VASER LIPO CENTER S.R.L.</b> (Matrícula SEPREC "
    "183728027) posee personalidad propia representada exclusivamente por su Gerente Sr. Marvin Gilmar Medrano Chamoso—, "
    "asistido por mi abogado patrocinante <b>Dr. Julio César Saavedra Gonzales</b> (RPA N° 5571820JCSG, ICACH N° 4582), "
    "con absoluto respeto expongo, denuncio y solicito:"
)

CANDADO_COMPETENCIA = (
    "Dejo expresa y formal constancia procesal de que la presente denuncia disciplinaria <b>NO pretende la revisión, "
    "modificación ni revocatoria de criterios jurisdiccionales de fondo</b> en materia laboral (límite competencial fijado "
    "en los Artículos 178 Parágrafo I y 179 de la CPE, así como en las Sentencias Constitucionales Plurinacionales "
    "<b>SCP N° 1840/2013</b> y <b>SCP N° 0475/2025-S4</b>). El objeto estricto de esta acción consiste exclusivamente en "
    "investigar y sancionar la <b>conducta administrativa, funcional y procesal objetivamente verificable</b> de la "
    "servidora denunciada (<i>intuitu personae</i>), más aún cuando la obstaculización de los registros del sistema y la "
    "mutilación de piezas procesales impiden inclusive el ejercicio normal de los recursos ordinarios ante el tribunal "
    "superior."
)


def build_specs(imgs: dict[str, Path]) -> list[dict]:
    # -----------------------------------------------------------------------
    # DENUNCIA 01: SECRETARIA J4 TRABAJO — ART. 187 NUM. 16 LEY N° 025
    # -----------------------------------------------------------------------
    d1_pruebas = [
        ("01", "PERSONERÍA AUTÓNOMA SEPREC Y SEPARACIÓN SOCIETARIA (QR GX5X12Y891 / F37moRvsfJC2)",
         "Acredita la calidad personal del denunciante (por sí solo) y autonomía de Vaser Lipo Center S.R.L. (Art. 195 C.Com.).",
         [(F_SEPREC_CERT, None), (F_SEPREC_DOSSIER, [1, 2])]),
        ("02", "AUTO DE 10 DE NOVIEMBRE DE 2026 (ORDEN EXPRESA DE TESTIMONIO CON >415 FOJAS)",
         "Ordena a Secretaría fraccionar testimonio de fs. 3-18, 88-97, 265-270, 709-722, 1297-1300 y 1035-1406.",
         [(F_ACT_370, None)]),
        ("03", "CARGO SIREJ N° 18545685 Y MEMORIAL DE 12/11/2026 (RECAUDOS EN 17H Y ENMIENDAS)",
         "Prueba pago oportuno en 17h, observación de contradicción de fojas y solicitud de certificación de Tomas de Razón.",
         [(F_SELLO_18545685, None), (F_MEM_18545685, None)]),
        ("04", "DECRETO DE 13 DE NOVIEMBRE DE 2026 (ORDEN INCUMPLIDA DE CERTIFICACIÓN)",
         "Ordena a Secretaría certificar lo solicitado y niega de modo inexacto la adjunción de documental.",
         [(F_ACT_377, None)]),
        ("05", "CERTIFICACIÓN DE RECEPCIÓN DE TESTIMONIO AMPUTADO A FS. 131 (18/11/2026)",
         "Acredita que Secretaría del Juzgado 4° remitió solo Fs. 131 frente a las >415 fojas ordenadas (~285 fs. cercenadas).",
         [(F_ACT_386, None)]),
        ("06", "AUTO DE 27/11/2026 QUE CONFIESA REPRESENTACIÓN POLICIAL DEL 12/11/2026 (<24 HORAS)",
         "Numeral 1.- acredita entrega y ejecución policial de Mandamiento N° 32/2026 el 12/11 tras notificarse el 11/11 16:06.",
         [(F_AUTO_27_NOV_JPG, None)]),
        ("07", "BOLETAS SIREJ DE RESOLUCIONES INEXISTENTES EN TABLA DE ACTUADOS (19/11 Y 27/11)",
         "Notifican «DECRETO 18-11-2026» y «AUTO 27-11-2026» que no figuran en los 406 actuados del portal SIREJ.",
         [(F_CAS_258, None), (F_CAS_263, None), (F_CAS_264, None)]),
        ("08", "CONTRASTE DE EXPORTACIONES SIREJ DEL 27/11/2026 (CORTE 12:32 VS. CORTE NOCHE)",
         "Acredita desaparición temporal del memorial 18567312 a hrs. 12:32 e inexistencia de decreto 18/11 y auto 27/11.",
         [(F_ACTUADOS_1232, [14, 15, 16]), (F_ACTUADOS_NOCHE, [14, 15, 16])]),
        ("09", "REGISTROS INCOMPLETOS DE DOCUMENTOS EXTERNOS (SIN ENVÍO 10B 06:49:14) Y PARTES",
         "Prueba la exclusión del envío SIREJ-WEB 10B dirigido al Juzgado y la falta de registro societario en Partes.",
         [(F_DOC_EXT_PDF, None), (F_CARGO_10B, None), (F_PARTES_PDF, None)]),
    ]
    d1 = {
        "slug": "01_SECRETARIA_J4_TRABAJO",
        "filename": "ENVIAR_AL_CONSEJO_MAGISTRATURA_SUCRE__01_SECRETARIA_J4_TRABAJO__ART_187_16_CON_PRUEBAS_A4",
        "cintilla_p2": "DENUNCIA DISCIPLINARIA AUTÓNOMA N° 01 — ART. 187 NUM. 16 LEY N° 025 (SECRETARÍA JUZGADO 4° DEL TRABAJO)",
        "pruebas_header": "ÍNDICE FORENSE DE PRUEBAS DOCUMENTALES — DENUNCIA 01 (SECRETARÍA JUZGADO 4° DEL TRABAJO — ART. 187 NUM. 16 LEY N° 025)",
        "denunciada_label": "DENUNCIADA ÚNICA (INTUITU PERSONAE): Abg. Carla A. Ramírez Sánchez — Secretaria Juzgado 4° del Trabajo de Sucre (RCC00)",
        "tipo_label": "Falta Grave — Artículo 187 numeral 16 de la Ley N° 025",
        "destinatario": "SEÑOR(A) JUEZ(A) DISCIPLINARIO(A) DEL CONSEJO DE LA MAGISTRATURA DE CHUQUISACA (EN TURNO — VÍA PLATAFORMA)",
        "ref_box": (
            "<b>DENUNCIANTE:</b> Ignacio Pastor Tapia Vargas (Por sí solo y por derecho propio — C.I. 1115682 CH.)<br/>"
            "<b>DENUNCIADA ÚNICA (INTUITU PERSONAE):</b> Abg. Carla A. Ramírez Sánchez — Secretaria del Juzgado de Partido 4° del Trabajo y Seguridad Social de Sucre (Usuaria SIREJ: <b>RCC00</b>)<br/>"
            "<b>ÚNICO TIPO DISCIPLINARIO:</b> <b>Falta Grave — Artículo 187 numeral 16 de la Ley N° 025</b>"
        ),
        "suma": (
            "<b>SUMA.- FORMULA DENUNCIA DISCIPLINARIA AUTÓNOMA CONTRA LA SECRETARIA DEL JUZGADO CUARTO DEL TRABAJO DE SUCRE "
            "POR FALTA GRAVE TIPIFICADA EN EL ARTÍCULO 187 NUMERAL 16 DE LA LEY N° 025 (CUATRO INCUMPLIMIENTOS EN UN MISMO MES: "
            "CERCENAMIENTO DE ~285 FOJAS EN TESTIMONIO DE APELACIÓN, ENTREGA PREMATURA DE MANDAMIENTO EN MENOS DE 24 HORAS, "
            "OMISIÓN DE CERTIFICACIÓN DE TOMAS DE RAZÓN Y MUTILACIÓN/DESINCRONIZACIÓN DEL SISTEMA SIREJ EN NOVIEMBRE DE 2026); "
            "ACOMPAÑA NUEVE (9) PRUEBAS DOCUMENTALES ÍNTEGRAS; SOLICITA AUDITORÍA INFORMÁTICA DE LOGS (ART. 183.IV.4 LEY 025), "
            "INSPECCIÓN IN SITU Y REMISIÓN AL MINISTERIO PÚBLICO CONFORME AL ARTÍCULO 188 PARÁGRAFO II DE LA LEY N° 025.</b>"
        ),
        "sections": [
            {
                "title": "I. APERSONAMIENTO, LEGITIMACIÓN Y DELIMITACIÓN COMPETENCIAL",
                "items": [("p", APERSONAMIENTO_COMUN), ("p", CANDADO_COMPETENCIA)],
            },
            {
                "title": "II. ANTECEDENTES DEL DESPACHO DE ORIGEN Y RELACIÓN DE HECHOS DE SECRETARÍA",
                "items": [
                    (
                        "p",
                        "Ante el Juzgado de Partido Cuarto de Trabajo, Seguridad Social, Administrativo, Coactivo Fiscal y "
                        "Tributario de la Capital (Sucre), se tramita en fase de ejecución de sentencia la denominada "
                        "<b>Causa Social N° 30/21</b> (registro informático interno 10110331), seguida por Marcela Ivonne "
                        "Vargas Vargas. En dicha unidad judicial ejerce como Secretaria y custodia directa del expediente "
                        "físico, de los libros de registro y del módulo local del Sistema Integrado de Registro Judicial (SIREJ) "
                        "la servidora denunciada <b>Abg. Carla A. Ramírez Sánchez</b> (operadora SIREJ identificada con el "
                        "código de usuario <b>RCC00</b>).",
                    ),
                    (
                        "p",
                        "Conforme a los <b>Artículos 94 Parágrafo I y 95 Parágrafo I de la Ley N° 025</b>, corresponde de manera "
                        "personal, directa e indelegable a Secretaría la custodia íntegra de los expedientes, la formación fiel "
                        "y completa de los testimonios de apelación, el registro correlativo en el Libro de Tomas de Razón, "
                        "la sujeción estricta a los plazos procesales antes de librar mandamientos y la integridad fiel de los "
                        "asientos informáticos en el sistema SIREJ. Sin embargo, únicamente durante el mes de <b>noviembre de 2026</b>, "
                        "la denunciada ha acumulado <b>cuatro (4) incumplimientos funcionales graves verificables</b>:",
                    ),
                    (
                        "p",
                        "<b>HECHO 1 — Cercenamiento de aproximadamente 285 fojas en el Testimonio de Apelación remitido por el "
                        "Juzgado de origen (entre el 10 y el 16 de noviembre de 2026):</b> Mediante Auto en blanco de 10 de "
                        "noviembre de 2026 (Prueba 02, página 2), al concederse la apelación alternativa en efecto devolutivo "
                        "se ordenó expresamente a Secretaría del Juzgado 4° fraccionar el Testimonio con las piezas procesales "
                        "de <i>«fs. 3-18, 88-97, 265-270, 709-722, 1297-1300, 1035-1406, incluida la presente resolución y las "
                        "diligencias de notificación»</i>, sumando más de <b>415 fojas útiles</b>. El suscrito cumplió los "
                        "recaudos de ley en apenas 17 horas mediante <b>Cargo SIREJ N° 18545685 de 12/11/2026 (hrs. 11:13:46)</b> "
                        "(Prueba 03). Empero, el 16/11/2026 a hrs. 16:53, Secretaría del Juzgado 4° remitió al tribunal superior "
                        "un Testimonio amputado de apenas <b>Fs. 131 (ciento treinta y un fojas)</b>, conforme consta acreditado "
                        "objetivamente en la nota actuarial de recepción de <b>18 de noviembre de 2026 (hrs. 09:20:28)</b> (Prueba 05), "
                        "habiendo suprimido ~285 fojas que incluyen la prueba registral SEPREC y las observaciones procesales.",
                    ),
                    (
                        "p",
                        "<b>HECHO 2 — Entrega policial prematura del Mandamiento de Apremio N° 32/2026 antes de 24 horas "
                        "(12 de noviembre de 2026):</b> El Auto de 10 de noviembre de 2026 fue recién notificado en buzón SIREJ "
                        "el miércoles <b>11 de noviembre de 2026 a hrs. 16:06:04</b>. Sin embargo, según se lee en el propio Auto "
                        "de 27 de noviembre de 2026 en su numeral 1.- (Prueba 06), la representación policial del Mandamiento de Apremio "
                        "N° 32/2026 por el Sgto. 2° Sergio Cuéllar Téllez se practicó el <b>jueves 12 de noviembre de 2026</b>, "
                        "esto es, antes de cumplirse veinticuatro (24) horas de la notificación y en abierta infracción del "
                        "término de 3 días hábiles para impugnar y del efecto pendiente de los recursos interpuestos.",
                    ),
                    (
                        "p",
                        "<b>HECHO 3 — Negativa inexacta de adjunción documental y omisión de certificación ordenada del Libro de "
                        "Tomas de Razón (13 de noviembre de 2026):</b> Ante el memorial ingresado bajo <b>Cargo SIREJ N° 18545685 "
                        "(12/11/2026)</b> —donde se advirtieron contradicciones de fojas (fs. 1306 vs. fs. 1036) y se pidió "
                        "certificación del número omitido en el Libro de Tomas de Razón—, el Decreto de <b>13 de noviembre de 2026 "
                        "(hrs. 16:55:36)</b> (Prueba 04) ordenó expresamente: <i>«Por Secretaría, procédase con la certificación conforme "
                        "a lo solicitado»</i> y afirmó de forma inexacta que <i>«no se evidencia la adjunción de documentación alguna»</i>. "
                        "A la fecha, la Secretaria denunciada ha incumplido expedir la certificación ordenada, permitiendo la "
                        "reiteración de autos sin numeración correlativa.",
                    ),
                    (
                        "p",
                        "<b>HECHO 4 — Mutilación, borrado y desincronización de actuados e ingresos externos en el sistema SIREJ "
                        "(cortes del 18 al 27 de noviembre de 2026):</b> La auditoría comparativa de copias descargadas del portal "
                        "oficial <i>sirej.organojudicial.gob.bo</i> en cortes horarios distintos (12:32 h y noche del 27/11/2026, "
                        "Pruebas 07, 08 y 09) demuestra objetivamente bajo custodia secretarial: "
                        "(a) la Boleta de Notificación <b>*10110331-129*</b> de <b>19/11/2026 (hrs. 18:18:57)</b> notifica un "
                        "supuesto <i>«DECRETO 18-11-2026»</i> recaído sobre el <b>MEMORIAL-18551905 (13/11/2026)</b>, decreto que "
                        "<b>NO EXISTE</b> en la tabla de actuados del SIREJ; (b) las Boletas <b>133 y 134</b> de <b>27/11/2026 "
                        "(hrs. 15:44:10)</b> notifican un supuesto <i>«AUTO 27-11-2026»</i> recaído sobre el <b>MEMORIAL-18567312</b>, "
                        "resolución que igualmente <b>NO EXISTE</b> en los 406 actuados registrados en SIREJ; (c) el memorial "
                        "<b>18567312 (17/11/2026 18:24:07)</b> fue omitido en la exportación SIREJ de hrs. 12:32 del 27/11/2026 y "
                        "apareció posteriormente en el corte nocturno; (d) en la pestaña <i>DOCUMENTOS EXTERNOS</i> de SIREJ "
                        "(Prueba 09) se omitió el envío <b>SIREJ-WEB 10B de 27/11/2026 hrs. 06:49:14</b> dirigido al Juzgado; y "
                        "(e) la tabla oficial de <i>PARTES</i> omitió actualizar la personería de VASER LIPO CENTER S.R.L. y su Gerente.",
                    ),
                ],
            },
            {
                "title": "III. SÍNTESIS GRÁFICA EN ESCALA DE GRISES (DETALLE ÍNTEGRO EN PRUEBAS 01 A 09 ADJUNTAS)",
                "items": [
                    (
                        "pair",
                        (
                            imgs["act370"],
                            "Prueba 02: Auto 10/11/2026 pág. 2 ordenando Testimonio con >415 fojas (fs. 3-18, 88-97, 265-270, 709-722, 1297-1300, 1035-1406).",
                            imgs["act386"],
                            "Prueba 05: Nota de recepción 18/11/2026 certificando que Secretaría del Juzgado 4° remitió solo Fs. 131 (~285 fs. menos).",
                            "MUESTRA VISUAL 01 — MUTILACIÓN DE ~285 FOJAS EN EL TESTIMONIO DE APELACIÓN",
                        ),
                    ),
                    (
                        "pair",
                        (
                            imgs["cas258"],
                            "Prueba 07: Boleta 19/11/2026 18:18 notificando un «DECRETO 18-11-2026» inexistente en ACTUADOS SIREJ.",
                            imgs["docext"],
                            "Prueba 09: Captura SIREJ Web 27/11/2026 noche mostrando DOCUMENTOS EXTERNOS incompleto (omite envío 10B 06:49:14).",
                            "MUESTRA VISUAL 02 — DECRETO OCULTO DE 18/11/2026 Y DESINCRONIZACIÓN DEL PORTAL SIREJ",
                        ),
                    ),
                ],
            },
            {
                "title": "IV. MATRIZ HEXAGONAL DE ADMISIBILIDAD (ACUERDO N° 020/2018 ART. 44) Y SUBSUNCIÓN TAXATIVA",
                "items": [
                    (
                        "matrix",
                        [
                            ("QUÉ (Hecho exacto)", "Cuatro incumplimientos funcionales de Secretaría en noviembre de 2026: amputación de ~285 fs. del testimonio, entrega de apremio en <24h, inejecución de certificación ordenada e inconsistencias/ocultamientos en registros SIREJ."),
                            ("CÓMO (Modalidad)", "Remitiendo testimonio reducido a Fs. 131 pese a mandato expreso de >415 fs.; entregando Mandamiento N° 32/2026 el 12/11/2026 tras notificarse el 11/11 16:06; omitiendo certificar el Libro de Tomas de Razón; y notificando resoluciones ausentes en la tabla ACTUADOS de SIREJ."),
                            ("CUÁNDO (Fechas exactas)", "Noviembre de 2026: 10/11 (Auto), 11/11 16:06 (notificación), 12/11 (entrega/recaudos 18545685), 13/11 (Decreto certificación), 16/11 16:53 (ingreso Fs. 131), 19/11 18:18 (Boleta decreto 18/11) y 27/11 12:32 / 15:44 / noche (Boletas 133-134 y cortes SIREJ)."),
                            ("DÓNDE (Lugar físico y digital)", "Secretaría del Juzgado 4° de Partido del Trabajo y Seguridad Social de Sucre (TDJ Chuquisaca) y módulo local del servidor SIREJ (Sucre-Gestora, idunidad 18010007, operador RCC00)."),
                            ("POR QUÉ (Nexo y perjuicio)", "Porque la omisión de registro, la supresión de piezas probatorias esenciales en el testimonio y la entrega prematura de mandamientos generan indefensión material e impiden el control completo por el tribunal superior."),
                            ("ÚNICO NUMERAL TAXATIVO", "Artículo 187 numeral 16 de la Ley N° 025 del Órgano Judicial (Falta Grave: incumplir por tres o más veces durante un mes las obligaciones inherentes a sus funciones de Secretaría), con sanción de Suspensión del Artículo 208 Parágrafo II de la Ley N° 025."),
                        ],
                    ),
                ],
            },
        ],
        "petitorio_title": "V. PETITORIO DISCIPLINARIO CONCRETO",
        "petitorio_items": [
            (
                "Por lo expuesto, al amparo de los Artículos 24, 115 Parágrafo II y 193 de la CPE y los Artículos 184, 187 "
                "numeral 16, 189 numeral 1, 195, 196 y 208 Parágrafo II de la Ley N° 025, pido a Su Autoridad:<br/>"
                "<b>PRIMERO.- ADMITIR</b> la presente denuncia disciplinaria autónoma <i>intuitu personae</i> contra la "
                "<b>Abg. Carla A. Ramírez Sánchez</b>, Secretaria del Juzgado 4° del Trabajo y Seguridad Social de Sucre, "
                "abriendo proceso disciplinario por la <b>Falta Grave prevista en el Artículo 187 numeral 16 de la Ley N° 025</b>.<br/>"
                "<b>SEGUNDO.- DICTAR RESOLUCIÓN FINAL SANCIONATORIA</b> imponiendo la sanción de <b>suspensión del ejercicio "
                "de funciones sin goce de haberes (Art. 208 Parágrafo II de la Ley N° 025)</b>."
            )
        ],
        "otrosi_1": (
            "<b>OTROSÍ 1° (AUDITORÍA DE LOGS INMUTABLES SIREJ E INSPECCIÓN IN SITU — ARTS. 183.IV.4 Y 197.I LEY N° 025).-</b> "
            "Solicito requerir a Servicios Informáticos del Consejo de la Magistratura (servidor <i>ojsirejch.oj.gob.bo</i>) "
            "la extracción íntegra de logs de auditoría del usuario <b>RCC00</b> y operadores del Juzgado 4° del Trabajo entre "
            "el <b>01/09/2026 y el 27/11/2026</b>, así como inspección ocular <i>in situ</i> en Secretaría del Juzgado 4° para "
            "verificar las fojas físicas del expediente y el Libro de Tomas de Razón."
        ),
        "otrosi_2": (
            "<b>OTROSÍ 2° (REMISIÓN OBLIGATORIA AL MINISTERIO PÚBLICO POR CONDUCTA DELICTIVA — ART. 188.II LEY N° 025).-</b> "
            "Conforme ordena el <b>Artículo 188 Parágrafo II</b> y Artículo 205 de la Ley N° 025, habiéndose advertido indicios "
            "graves de alteración o supresión de datos informáticos, supresión de documentos públicos y falsedad documental, "
            "solicito disponer la <b>remisión de antecedentes legalizados al Ministerio Público</b>."
        ),
        "otrosi_3": (
            "<b>OTROSÍ 3° (DETALLE NUMERADO DE LAS 9 PRUEBAS DOCUMENTALES ADJUNTAS Y DOMICILIO PROCESAL).-</b> Adjunto al "
            "presente memorial las nueve (9) piezas probatorias ordenadas e identificadas: <b>Prueba 01:</b> Certificado SEPREC "
            "N° 1176350/2026 (QR: GX5X12Y891) y Poder N° 224/2026 (QR: F37moRvsfJC2); <b>Prueba 02:</b> Auto s/n de 10/11/2026 "
            "ordenando testimonio de >415 fojas; <b>Prueba 03:</b> Cargo SIREJ N° 18545685 y memorial de 12/11/2026; "
            "<b>Prueba 04:</b> Decreto de 13/11/2026 ordenando certificación; <b>Prueba 05:</b> Acta de recepción de testimonio "
            "amputado a Fs. 131 (18/11/2026); <b>Prueba 06:</b> Auto de 27/11/2026 confesando representación policial de 12/11/2026; "
            "<b>Prueba 07:</b> Boletas SIREJ 129 (19/11), 133 y 134 (27/11); <b>Prueba 08:</b> Contraste exportaciones SIREJ "
            "12:32 vs. noche del 27/11/2026; y <b>Prueba 09:</b> Reporte DOCUMENTOS EXTERNOS, Cargo SIREJ-WEB 10B (06:49:14) y "
            "PARTES. Domicilio procesal en Calle Colón N° 526, P.B., Of. N° 1; Buzón SIREJ RPA N° 5571820JCSG; Ciudadanía Digital "
            "C.I. 1115682 CH. y WhatsApp +591 69674560."
        ),
        "pruebas_plan": d1_pruebas,
    }

    # -----------------------------------------------------------------------
    # DENUNCIA 02: JUEZA J4 TRABAJO — ART. 188.I NUM. 12 LEY N° 025 (DESTITUCIÓN)
    # -----------------------------------------------------------------------
    d2_pruebas = [
        ("01", "PERSONERÍA SEPREC (QR GX5X12Y891) Y AUTO DE VISTA FIRME N° 131/2026",
         "Acredita defensa personal, separación societaria (Art. 195 C.Com.) e inejecutabilidad contra persona ajena.",
         [(F_SEPREC_CERT, None), (F_SEPREC_DOSSIER, [1, 2]), (F_AV_131, None)]),
        ("02", "AUTO EN BLANCO (S/N) DE 27 DE NOVIEMBRE DE 2026 (ORDEN DE ALLANAMIENTO Y DÍAS INHÁBILES)",
         "Prueba directa del acto dictado sin competencia sobre Calle Colón N° 2056 y sin numeración correlativa.",
         [(F_AUTO_27_NOV_JPG, None)]),
        ("03", "CARGO SIREJ N° 18551905 Y MEMORIAL DE REPOSICIÓN Y APELACIÓN DE 13/11/2026 (PÁGS. 1 A 12)",
         "Prueba recurso pendiente sin resolver desde 13/11/2026 que suspende ejecución ipso jure bajo Art. 254.III CPC.",
         [(F_SELLO_18551905, None), (F_MEM_18551905, list(range(1, 13)))]),
        ("04", "CONCESIÓN DE ALZADA (10/11), PAGO DE RECAUDOS (12/11) Y RADICATORIA EN SALA SOCIAL (18/11)",
         "Acredita desapoderamiento y alzada elevada ante el tribunal superior antes de la orden de 27/11/2026.",
         [(F_ACT_370, None), (F_SELLO_18545685, None), (F_ACT_386, None)]),
        ("05", "AUTO N° 491/2026 (20/07), AUTO S/N 26/10/2026 Y AUTO DE VISTA N° 157/2026 (PRUEBA CONTRA JUZGADO 4°)",
         "Prueba que en julio la Jueza 4ª sí numeraba sus autos y que AV 157/2026 acotó ejecutoria solo a Fs. 973-975.",
         [(F_ACT_291, None), (F_ACT_361, None), (F_AV_157, None)]),
        ("06", "ACTUADOS SIREJ NOCHE 27/11/2026 (SORTEO 20/11 Y AUSENCIA DEL AUTO 27/11) + BOLETAS 133 Y 134",
         "Prueba sorteo del testimonio el 20/11/2026 11:55:19 e inexistencia del Auto de allanamiento de 27/11 en SIREJ.",
         [(F_ACTUADOS_NOCHE, [14, 15, 16]), (F_CAS_263, None), (F_CAS_264, None)]),
    ]
    d2 = {
        "slug": "02_JUEZA_J4_TRABAJO_DESTITUCION_188_I_12",
        "filename": "ENVIAR_AL_CONSEJO_MAGISTRATURA_SUCRE__02_JUEZA_J4_TRABAJO__DESTITUCION_ART_188_I_12_CON_PRUEBAS_A4",
        "cintilla_p2": "DENUNCIA DISCIPLINARIA AUTÓNOMA N° 02 — ART. 188.I NUM. 12 LEY N° 025 (FALTA GRAVÍSIMA — JUEZA JUZGADO 4° TRABAJO)",
        "pruebas_header": "ÍNDICE FORENSE DE PRUEBAS DOCUMENTALES — DENUNCIA 02 (JUEZA 4ª DEL TRABAJO — ART. 188.I NUM. 12 LEY N° 025)",
        "denunciada_label": "DENUNCIADA ÚNICA (INTUITU PERSONAE): Dra. Olga Valda Guzmán — Jueza 4ª del Trabajo y Seguridad Social de Sucre (OVG00)",
        "tipo_label": "Falta Gravísima — Artículo 188 Parágrafo I numeral 12 Ley N° 025 (Destitución Art. 208.III + Suspensión Provisional Art. 197.II)",
        "destinatario": "SEÑORES MIEMBROS DEL TRIBUNAL DISCIPLINARIO DEL CONSEJO DE LA MAGISTRATURA DE CHUQUISACA (EN TURNO — VÍA PLATAFORMA)",
        "ref_box": (
            "<b>DENUNCIANTE:</b> Ignacio Pastor Tapia Vargas (Por sí solo y por derecho propio — C.I. 1115682 CH.)<br/>"
            "<b>DENUNCIADA ÚNICA (INTUITU PERSONAE):</b> Dra. Olga Valda Guzmán — Jueza de Partido Cuarto de Trabajo y Seguridad Social de Sucre (Usuaria SIREJ: <b>OVG00</b>)<br/>"
            "<b>ÚNICO TIPO DISCIPLINARIO:</b> <b>Falta Gravísima — Artículo 188 Parágrafo I numeral 12 de la Ley N° 025</b> (Sanción: Destitución Art. 208.III + Suspensión Provisional Art. 197.II)"
        ),
        "suma": (
            "<b>SUMA.- FORMULA DENUNCIA DISCIPLINARIA AUTÓNOMA POR FALTA GRAVÍSIMA CONTRA LA JUEZA CUARTA DEL TRABAJO DE SUCRE "
            "TIPIFICADA EN EL ARTÍCULO 188 PARÁGRAFO I NUMERAL 12 DE LA LEY N° 025 (ACTUAR CON COMPETENCIA SUSPENDIDA Y PERDIDA AL "
            "DICTAR AUTO EN BLANCO S/N DE 27 DE NOVIEMBRE DE 2026 ORDENANDO MANDAMIENTO DE APREMIO CON ALLANAMIENTO Y DÍAS INHÁBILES "
            "EN CALLE COLÓN N° 2056 PESE A RECURSO PENDIENTE BAJO ARTÍCULO 254.III CPC Y ALZADA YA RADICADA Y SORTEADA ANTE EL "
            "TRIBUNAL SUPERIOR); ACOMPAÑA SEIS (6) PRUEBAS DOCUMENTALES ÍNTEGRAS; SOLICITA SUSPENSIÓN PROVISIONAL INMEDIATA "
            "(ART. 197.II LEY 025), DESTITUCIÓN DEFINITIVA (ART. 208.III LEY 025) Y REMISIÓN AL MINISTERIO PÚBLICO (ART. 188.II).</b>"
        ),
        "sections": [
            {
                "title": "I. APERSONAMIENTO, COMPETENCIA DEL TRIBUNAL DISCIPLINARIO Y RESGUARDO JURISDICCIONAL",
                "items": [
                    ("p", APERSONAMIENTO_COMUN),
                    ("p", CANDADO_COMPETENCIA),
                    (
                        "p",
                        "<b>Homogeneidad procesal estricta (Artículo 189 numeral 2 de la Ley N° 025):</b> La presente acción se "
                        "interpone exclusivamente ante el Tribunal Disciplinario por tratarse de una única <b>Falta Gravísima "
                        "(Art. 188 Parágrafo I numeral 12)</b>, sin acumular faltas graves ni leves dentro de este proceso.",
                    ),
                ],
            },
            {
                "title": "II. RELACIÓN DE HECHOS: ACTUACIÓN SIN COMPETENCIA Y CON RESOLUCIÓN EN BLANCO OCULTA",
                "items": [
                    (
                        "p",
                        "Dentro de la <b>Causa Social N° 30/21</b> (registro informático interno 10110331) tramitada ante el Juzgado "
                        "de Partido Cuarto de Trabajo y Seguridad Social de Sucre, la Jueza denunciada <b>Dra. Olga Valda Guzmán</b> "
                        "(usuaria SIREJ <b>OVG00</b>) dictó el Auto de <b>27 de noviembre de 2026</b> (Prueba 02), sin número "
                        "correlativo de resolución (Auto en blanco — en contraste con el Auto N° 491/2026 de 20/07/2026 que sí "
                        "numeraba, Prueba 05) y <b>totalmente ausente del sistema SIREJ Web</b> hasta la noche del mismo día "
                        "(Prueba 06).",
                    ),
                    (
                        "p",
                        "En dicha resolución de <b>27 de noviembre de 2026</b>, la autoridad denunciada dispuso textualmente librar "
                        "nuevo <b>Mandamiento de Apremio</b> con <b>facultad de allanamiento de domicilio</b> respecto al inmueble "
                        "ubicado en <b>Calle Colón N° 2056</b> y habilitación de <b>días y horas inhábiles</b>, validando además "
                        "en su numeral 1.- una representación policial practicada por el Sgto. 2° Sergio Cuéllar Téllez el día "
                        "<b>12 de noviembre de 2026</b> (menos de 24 horas después de notificado el Auto de 10/11/2026 el 11/11/2026 "
                        "a hrs. 16:06). Al suscribir tal orden coercitiva de allanamiento, la Jueza denunciada tenía <b>suspendida "
                        "de pleno derecho y perdida su competencia</b> por dos causas legales concurrentes:",
                    ),
                    (
                        "p",
                        "<b>1. Suspensión legal ipso jure de la resolución impugnada (Art. 254.III CPC aplicable por Art. 252 CPT):</b> "
                        "En fecha <b>13 de noviembre de 2026 a hrs. 11:40:05</b>, bajo el <b>Cargo SIREJ N° 18551905 (F:12 D:31)</b> "
                        "(Prueba 03), se interpuso formalmente <b>Recurso de Reposición con Alternativa de Apelación</b> e Incidente "
                        "de Nulidad e Inejecutabilidad acompañando treinta y un (31) anexos con código QR, solicitando expresamente "
                        "abstenerse de librar mandamiento mientras penda la impugnación. Hasta el día 27/11/2026, dicho recurso jamás "
                        "fue resuelto mediante Auto Interlocutorio, permaneciendo suspendida la eficacia ejecutiva conforme al "
                        "<b>Artículo 254 Parágrafo III del Código Procesal Civil</b> (<i>«La interposición del recurso suspenderá la "
                        "ejecución de la resolución impugnada mientras penda su resolución»</i>).",
                    ),
                    (
                        "p",
                        "<b>2. Desapoderamiento por Alzada ya radicada y sorteada ante el tribunal superior:</b> Además, la apelación "
                        "alternativa contra el Auto de 26/10/2026 ya había sido concedida el 10/11/2026, provista de recaudos el "
                        "12/11/2026 (Cargo 18545685), <b>radicada en segunda instancia el 18 de noviembre de 2026</b> (Prueba 04) "
                        "y <b>sorteada a Vocal Relator el 20 de noviembre de 2026 a hrs. 11:55:19</b> (Prueba 06). Asimismo, el Auto "
                        "de Vista N° 157/2026 previo (Prueba 05) confirma que en esa instancia anterior solo se trató el decreto de "
                        "01/07/2026 respecto a fs. 973-975, sin juzgar el apremio ni la nulidad societaria pendientes. Pese a saber "
                        "que la alzada pendía de resolución superior, la Jueza denunciada dictó el allanamiento el 27/11/2026.",
                    ),
                ],
            },
            {
                "title": "III. SÍNTESIS GRÁFICA EN ESCALA DE GRISES (DETALLE ÍNTEGRO EN PRUEBAS 01 A 06 ADJUNTAS)",
                "items": [
                    (
                        "pair",
                        (
                            imgs["auto27"],
                            "Prueba 02: Auto en blanco (s/n) de 27/11/2026 ordenando Mandamiento de Apremio, allanamiento en Calle Colón N° 2056 y días inhábiles.",
                            imgs["cargo18551905"],
                            "Prueba 03: Cargo SIREJ N° 18551905 (13/11/2026 11:40:05, F:12 D:31) con Reposición/Apelación pendiente bajo Art. 254.III CPC.",
                            "MUESTRA VISUAL — ORDEN DE ALLANAMIENTO DE 27/11/2026 CON RECURSO PENDIENTE DESDE EL 13/11/2026",
                        ),
                    ),
                ],
            },
            {
                "title": "IV. MATRIZ HEXAGONAL (ACUERDO N° 020/2018) Y SUBSUNCIÓN EN EL ARTÍCULO 188.I NUM. 12 LEY N° 025",
                "items": [
                    (
                        "matrix",
                        [
                            ("QUÉ (Hecho exacto)", "Dictar resolución coercitiva (Auto sin número de 27/11/2026) ordenando apremio, allanamiento de domicilio en Calle Colón N° 2056 y habilitación de días inhábiles cuando la competencia ejecutoria estaba suspendida."),
                            ("CÓMO (Modalidad)", "Emitiendo un Auto en blanco ausente en la tabla ACTUADOS de SIREJ, ignorando el Cargo SIREJ N° 18551905 de 13/11/2026 sin resolver (Art. 254.III CPC) y actuando pese a la apelación radicada (18/11) y sorteada (20/11) en alzada."),
                            ("CUÁNDO (Fechas exactas)", "27 de noviembre de 2026 (Auto de allanamiento), existiendo recurso pendiente desde el 13/11/2026 (hrs. 11:40) y radicatoria/sorteo en alzada de 18/11 y 20/11/2026."),
                            ("DÓNDE (Lugar)", "Juzgado de Partido Cuarto de Trabajo y Seguridad Social de Sucre, Tribunal Departamental de Justicia de Chuquisaca."),
                            ("POR QUÉ (Nexo)", "Porque el Art. 254.III CPC suspende ope legis la resolución recurrida y el Art. 122 CPE nulifica actos dictados sin competencia o cuando ésta ha sido suspendida, poniendo en riesgo inminente la libertad e inviolabilidad domiciliaria."),
                            ("ÚNICO NUMERAL TAXATIVO", "Artículo 188 Parágrafo I numeral 12 de la Ley N° 025 (Falta Gravísima: actuar cuando la competencia hubiere sido suspendida o la hubiere perdido), sancionable con Destitución (Art. 208.III) y Suspensión Provisional (Art. 197.II)."),
                        ],
                    ),
                ],
            },
        ],
        "petitorio_title": "V. PETITORIO DISCIPLINARIO CONCRETO",
        "petitorio_items": [
            (
                "Por lo expuesto, al amparo del Artículo 122 de la CPE y los Artículos 184, 188 Parágrafo I numeral 12, "
                "189 numeral 2, 197 Parágrafo II y 208 Parágrafo III de la Ley N° 025, solicito al Tribunal Disciplinario:<br/>"
                "<b>PRIMERO.- ADMITIR</b> la presente denuncia disciplinaria por Falta Gravísima contra la <b>Dra. Olga Valda "
                "Guzmán</b>, Jueza Cuarta del Trabajo y Seguridad Social de Sucre, disponiendo conforme al <b>Artículo 197 "
                "Parágrafo II de la Ley N° 025</b> su <b>SUSPENSIÓN PROVISIONAL INMEDIATA</b> del cargo durante el proceso.<br/>"
                "<b>SEGUNDO.- DICTAR RESOLUCIÓN SANCIONATORIA DEFINITIVA</b> declarando probada la Falta Gravísima del "
                "<b>Artículo 188 Parágrafo I numeral 12 de la Ley N° 025</b> e imponiendo la sanción de <b>DESTITUCIÓN DEFINITIVA</b> "
                "(Artículo 208 Parágrafo III de la Ley N° 025)."
            )
        ],
        "otrosi_1": (
            "<b>OTROSÍ 1° (AUDITORÍA INFORMÁTICA SIREJ E INSPECCIÓN OCULAR — ART. 183.IV.4 LEY 025).-</b> Solicito oficiar "
            "a Servicios Informáticos del Consejo de la Magistratura para certificar la inexistencia del Auto de 27/11/2026 "
            "en la tabla de actuados SIREJ, contrastando las boletas 133 y 134, y practicar inspección del Libro de Tomas de Razón."
        ),
        "otrosi_2": (
            "<b>OTROSÍ 2° (REMISIÓN OBLIGATORIA AL MINISTERIO PÚBLICO — ART. 188.II LEY 025).-</b> Conforme ordena el "
            "<b>Artículo 188 Parágrafo II</b> y Artículo 205 de la Ley N° 025, ante la emisión de orden de allanamiento "
            "domiciliario contra texto expreso de la ley, solicito la remisión de copias al Ministerio Público."
        ),
        "otrosi_3": (
            "<b>OTROSÍ 3° (DETALLE NUMERADO DE LAS 6 PRUEBAS DOCUMENTALES ADJUNTAS Y DOMICILIO).-</b> Adjunto al presente "
            "memorial las seis (6) pruebas documentales ordenadas e identificadas: <b>Prueba 01:</b> Certificado SEPREC N° "
            "1176350/2026 (QR: GX5X12Y891), Poder N° 224/2026 y Auto de Vista Firme N° 131/2026 (02/09/2026); <b>Prueba 02:</b> "
            "Auto s/n de 27/11/2026 (orden de allanamiento); <b>Prueba 03:</b> Cargo SIREJ N° 18551905 y Memorial de 13/11/2026 "
            "(págs. 1 a 12, recurso pendiente bajo Art. 254.III CPC); <b>Prueba 04:</b> Auto de concesión 10/11/2026, Cargo "
            "18545685 y Decreto de radicatoria de 18/11/2026; <b>Prueba 05:</b> Auto N° 491/2026 (20/07/2026), Auto s/n de "
            "26/10/2026 y Auto de Vista N° 157/2026; y <b>Prueba 06:</b> Actuados SIREJ 27/11/2026 (sorteo 20/11) y Boletas 133 y "
            "134. Domicilio en Calle Colón N° 526, P.B., Of. N° 1; Buzón SIREJ RPA N° 5571820JCSG; C.I. 1115682 CH.; WhatsApp +591 69674560."
        ),
        "pruebas_plan": d2_pruebas,
    }

    # -----------------------------------------------------------------------
    # DENUNCIA 03: JUEZA J4 TRABAJO — ART. 187 NUM. 14 LEY N° 025 (ASIMETRÍA)
    # -----------------------------------------------------------------------
    d3_pruebas = [
        ("01", "PERSONERÍA AUTÓNOMA SEPREC N° 1176350/2026 (QR GX5X12Y891)",
         "Acredita legitimación personal del denunciante y autonomía de Vaser Lipo Center S.R.L.",
         [(F_SEPREC_CERT, None)]),
        ("02", "MEMORIAL DE 18/11/2026 SIN FIRMA DE MARCELA VARGAS (18567312) ACELERADO AL 27/11/2026",
         "Prueba que la contraparte impulsó escrito sin firma de la actora y en 9 días obtuvo allanamiento.",
         [(F_TARRAGA_P1_JPG, None), (F_TARRAGA_P2_JPG, None), (F_MEM_18567312, None), (F_AUTO_27_NOV_JPG, None)]),
        ("03", "ESCRITOS PREVIOS DE DEFENSA Y 1RA APELACIÓN (CARGOS 18449421 Y 18489943)",
         "Acredita rebeldía acusada y apelación contra autos en blanco en la secuencia obstructiva.",
         [(F_SELLO_18449421, None), (F_SELLO_18489943, None)]),
        ("04", "OBSTRUCCIÓN DEL MEMORIAL DE RECTIFICACIÓN Y ENMIENDA (CARGO 18545685 + DECRETO 13/11 + FS. 131)",
         "Prueba negativa inexacta de documental el 13/11/2026, omisión de enmiendas y subida mutilada a Fs. 131.",
         [(F_SELLO_18545685, None), (F_MEM_18545685, None), (F_ACT_377, None), (F_ACT_386, None)]),
        ("05", "RETARDO DE 14 DÍAS SOBRE CARGO 18551905 (13/11) Y DECRETO OCULTO DE 18/11 EN BOLETA 129",
         "Prueba silencio resolutivo de 14 días y emisión de un «DECRETO 18-11-2026» ausente en tabla ACTUADOS.",
         [(F_SELLO_18551905, None), (F_MEM_18551905, [1, 2, 12]), (F_CAS_258, None)]),
        ("06", "EXCLUSIÓN DEL ENVÍO SIREJ-WEB 10B (27/11/2026 06:49:14) EN DOCUMENTOS EXTERNOS Y ACTUADOS",
         "Prueba la omisión del resguardo telemático de defensa mientras ese día se dictaba orden de allanamiento.",
         [(F_CARGO_10B, None), (F_DOC_EXT_PDF, None), (F_ACTUADOS_NOCHE, [15, 16])]),
    ]
    d3 = {
        "slug": "03_JUEZA_J4_TRABAJO_ASIMETRIA_187_14",
        "filename": "ENVIAR_AL_CONSEJO_MAGISTRATURA_SUCRE__03_JUEZA_J4_TRABAJO__ASIMETRIA_ART_187_14_CON_PRUEBAS_A4",
        "cintilla_p2": "DENUNCIA DISCIPLINARIA AUTÓNOMA N° 03 — ART. 187 NUM. 14 LEY N° 025 (ASIMETRÍA PROCESAL — JUEZA JUZGADO 4° TRABAJO)",
        "pruebas_header": "ÍNDICE FORENSE DE PRUEBAS DOCUMENTALES — DENUNCIA 03 (JUEZA 4ª DEL TRABAJO — ART. 187 NUM. 14 LEY N° 025)",
        "denunciada_label": "DENUNCIADA ÚNICA (INTUITU PERSONAE): Dra. Olga Valda Guzmán — Jueza 4ª del Trabajo y Seguridad Social de Sucre (OVG00)",
        "tipo_label": "Falta Grave — Artículo 187 numeral 14 Ley N° 025 (Asimetría procesal y retardo/obstrucción de la defensa)",
        "destinatario": "SEÑOR(A) JUEZ(A) DISCIPLINARIO(A) DEL CONSEJO DE LA MAGISTRATURA DE CHUQUISACA (EN TURNO — VÍA PLATAFORMA)",
        "ref_box": (
            "<b>DENUNCIANTE:</b> Ignacio Pastor Tapia Vargas (Por sí solo y por derecho propio — C.I. 1115682 CH.)<br/>"
            "<b>DENUNCIADA ÚNICA (INTUITU PERSONAE):</b> Dra. Olga Valda Guzmán — Jueza de Partido Cuarto de Trabajo y Seguridad Social de Sucre (Usuaria SIREJ: <b>OVG00</b>)<br/>"
            "<b>ÚNICO TIPO DISCIPLINARIO:</b> <b>Falta Grave — Artículo 187 numeral 14 de la Ley N° 025</b> (Objeto autónomo: Asimetría procesal y retardo omisivo)"
        ),
        "suma": (
            "<b>SUMA.- FORMULA DENUNCIA DISCIPLINARIA AUTÓNOMA POR FALTA GRAVE CONTRA LA JUEZA CUARTA DEL TRABAJO DE SUCRE "
            "TIPIFICADA EN EL ARTÍCULO 187 NUMERAL 14 DE LA LEY N° 025 (OMISIÓN Y RETARDO INDEBIDO DE TRAMITACIÓN DE LOS "
            "MEMORIALES DE DEFENSA — CARGOS SIREJ 18545685 DE 12/11 Y 18551905 DE 13/11 Y ENVÍO SIREJ-WEB 10B — CON ASIMETRÍA "
            "PROCESAL EXTREMA RESPECTO AL MEMORIAL SIN FIRMA DE LA ACTORA RECIBIDO EL 18/11/2026 Y ACELERADO HASTA EL 27/11/2026); "
            "ACOMPAÑA SEIS (6) PRUEBAS DOCUMENTALES ÍNTEGRAS; SOLICITA SANCIÓN DE SUSPENSIÓN (ART. 208.II LEY 025) Y REMISIÓN "
            "AL MINISTERIO PÚBLICO (ART. 188.II LEY 025).</b>"
        ),
        "sections": [
            {
                "title": "I. APERSONAMIENTO, AUTONOMÍA OBJETIVA DE LA DENUNCIA Y RESGUARDO",
                "items": [
                    ("p", APERSONAMIENTO_COMUN),
                    ("p", CANDADO_COMPETENCIA),
                    (
                        "p",
                        "<b>Autonomía estricta de hecho y tipo disciplinario:</b> La presente denuncia recae ante el Juez "
                        "Disciplinario competente conforme al <b>Artículo 189 numeral 1 de la Ley N° 025</b> por la conducta "
                        "objetiva autónoma de <b>retardo, omisión y asimetría de tramitación de escritos de la defensa (Art. 187 "
                        "numeral 14 de la Ley N° 025)</b>, diferenciada de cualquier otro proceso disciplinario.",
                    ),
                ],
            },
            {
                "title": "II. HECHOS VERIFICADOS DE OMISIÓN, RETARDO Y ASIMETRÍA PROCESAL EN NOVIEMBRE DE 2026",
                "items": [
                    (
                        "p",
                        "En la tramitación de los escritos ingresados dentro de la <b>Causa Social N° 30/21</b> (registro "
                        "informático interno 10110331) ante el Juzgado de Partido Cuarto de Trabajo y Seguridad Social de Sucre, "
                        "la Jueza denunciada <b>Dra. Olga Valda Guzmán</b> ha incurrido en un patrón contrastado e injustificado "
                        "de <b>doble estándar y obstrucción tramitatoria</b> en perjuicio de la parte denunciante:",
                    ),
                    (
                        "p",
                        "<b>1. Aprobación y celeridad extraordinaria respecto a escrito sin firma de la parte demandante (18/11 -> 27/11):</b> "
                        "Con fecha <b>18 de noviembre de 2026</b> (recepcionado por plataforma SIREJ el 17/11/2026 18:24:07 bajo "
                        "registro <b>18567312</b>, de 4 páginas, Prueba 02), ingresó un memorial de impulso de apremio y allanamiento "
                        "<b>carente de firma de la demandante Marcela Ivonne Vargas Vargas</b> (página 2 exhibe únicamente firmas "
                        "de los abogados Edwin Tárraga Gutiérrez y Humberto Cueto, en contravención del Art. 72 CPC). Pese a esa "
                        "omisión manifiesta, la autoridad denunciada impulsó dicho escrito en 9 días hasta la orden de 27/11/2026.",
                    ),
                    (
                        "p",
                        "<b>2. Bloqueo, negativa inexacta y retardo omisivo simultáneo sobre los escritos de la defensa (Pruebas 03 a 06):</b> "
                        "En contraste absoluto con la celeridad otorgada al escrito sin firma de la contraparte, la autoridad "
                        "denunciada omitió y retardó indebidamente la tramitación de la defensa:<br/>"
                        "• <b>Memorial de rectificación y observación de fojas (Cargo SIREJ N° 18545685 de 12/11/2026, Prueba 04):</b> "
                        "Se advirtió incoherencia entre las fojas citadas (fs. 1306 vs. fs. 1036), se pidió testimonio íntegro y "
                        "certificación de Tomas de Razón. Por Decreto de <b>13/11/2026 (hrs. 16:55:36)</b>, la Jueza afirmó "
                        "inexactamente <i>«no se evidencia la adjunción de documentación alguna»</i>, omitió resolver las "
                        "enmiendas y permitió subir un testimonio mutilado a Fs. 131.<br/>"
                        "• <b>Memorial de Reposición con Alternativa de Apelación e Incidente (Cargo SIREJ N° 18551905 de 13/11/2026, "
                        "F:12 D:31, Prueba 05):</b> Transcurridos <b>catorce (14) días</b> desde su ingreso —y tras emitirse un "
                        "oscuro Decreto de 18/11/2026 no publicado en la tabla de actuados SIREJ sino únicamente referido en boleta "
                        "129 de 19/11/2026—, dicho recurso permanece <b>sin resolución hasta la fecha</b>.<br/>"
                        "• <b>Envío telemático SIREJ-WEB de 27/11/2026 (hrs. 06:49:14, código 10B, Prueba 06):</b> Remitido para "
                        "resguardo procesal, quedó invisibilizado en la vista de documentos externos del juzgado.",
                    ),
                ],
            },
            {
                "title": "III. SÍNTESIS GRÁFICA EN ESCALA DE GRISES (DETALLE ÍNTEGRO EN PRUEBAS 01 A 06 ADJUNTAS)",
                "items": [
                    (
                        "pair",
                        (
                            imgs["tarragap2"],
                            "Prueba 02: Página 2 del memorial de 18/11/2026 SIN firma de Marcela Vargas (acelerado sin observación hasta allanamiento 27/11).",
                            imgs["act377"],
                            "Prueba 04: Decreto 13/11/2026 rechazando documental de Cargo 18545685 y omitiendo resolver las observaciones de rectificación.",
                            "MUESTRA VISUAL — DOBLE ESTÁNDAR: IMPULSO SIN FIRMA DE PARTE VS. BLOQUEO DE RECURSOS",
                        ),
                    ),
                ],
            },
            {
                "title": "IV. MATRIZ HEXAGONAL (ACUERDO N° 020/2018) Y SUBSUNCIÓN EN EL ARTÍCULO 187 NUM. 14 LEY N° 025",
                "items": [
                    (
                        "matrix",
                        [
                            ("QUÉ (Hecho exacto)", "Omitir y retardar indebidamente la tramitación y resolución de los escritos de rectificación y recurso de reposición con apelación (Cargos 18545685 y 18551905), otorgando trámite preferente a un memorial de la actora sin su firma."),
                            ("CÓMO (Modalidad)", "Negando la adjunción de documental el 13/11/2026, manteniendo sin auto resolutorio por 14 días el Cargo 18551905 con decreto oculto de 18/11 fuera de ACTUADOS, y tramitando el escrito de 18/11 sin observar ausencia de firma de parte."),
                            ("CUÁNDO (Fechas exactas)", "Entre el 12 de noviembre de 2026 y el 27 de noviembre de 2026 (12/11 Cargo 18545685; 13/11 Decreto evasivo y Cargo 18551905; 18/11 escrito sin firma y decreto oculto; 27/11 omisión de resolución y envío 10B)."),
                            ("DÓNDE (Lugar)", "Juzgado de Partido Cuarto del Trabajo y Seguridad Social de Sucre, TDJ Chuquisaca."),
                            ("POR QUÉ (Nexo)", "Porque el trato procesal asimétrico —celeridad extrema sin requisitos para una parte y retardo/silencio de 14 días para los recursos de la otra— viola la igualdad procesal (Art. 119.I CPE) y configura retardo e inobservancia de deberes de tramitación."),
                            ("ÚNICO NUMERAL TAXATIVO", "Artículo 187 numeral 14 de la Ley N° 025 del Órgano Judicial (Falta Grave: «Omitir, negar o retardar indebidamente la tramitación de los asuntos a su cargo o la prestación del servicio a que están obligados»)."),
                        ],
                    ),
                ],
            },
        ],
        "petitorio_title": "V. PETITORIO DISCIPLINARIO CONCRETO",
        "petitorio_items": [
            (
                "Por lo expuesto, al amparo de los Artículos 24, 115 Parágrafo II y 119 Parágrafo I de la CPE y los Artículos "
                "184, 187 numeral 14, 189 numeral 1, 195, 196 y 208 Parágrafo II de la Ley N° 025, pido a Su Autoridad:<br/>"
                "<b>PRIMERO.- ADMITIR</b> la presente denuncia disciplinaria autónoma contra la <b>Dra. Olga Valda Guzmán</b>, "
                "Jueza Cuarta del Trabajo de Sucre, por la <b>Falta Grave tipificada en el Artículo 187 numeral 14 de la Ley N° 025</b>.<br/>"
                "<b>SEGUNDO.- SANCIONAR</b> a la denunciada con la medida de <b>suspensión de funciones sin goce de haberes "
                "de uno a seis meses (Artículo 208 Parágrafo II de la Ley N° 025)</b>."
            )
        ],
        "otrosi_1": (
            "<b>OTROSÍ 1° (CERTIFICACIÓN INFORMÁTICA Y REMISIÓN DE CUADERNO DE CONTROL — ARTS. 183.IV.4 Y 197.I LEY 025).-</b> "
            "Solicito oficiar a Servicios Informáticos para certificar las fechas exactas de ingreso y falta de resolución "
            "de los Cargos SIREJ N° 18545685 (12/11/2026), N° 18551905 (13/11/2026) y envío SIREJ-WEB 10B (27/11/2026 06:49:14), "
            "así como el registro del escrito 18567312."
        ),
        "otrosi_2": (
            "<b>OTROSÍ 2° (REMISIÓN AL MINISTERIO PÚBLICO — ART. 188.II LEY 025).-</b> De verificarse dolo en la "
            "ocultación de resoluciones (Decreto de 18/11/2026 ausente en ACTUADOS) y retardo selectivo para favorecer la "
            "ejecución sin resolver recursos pendientes, solicito remitir antecedentes al Ministerio Público conforme al "
            "<b>Artículo 188 Parágrafo II de la Ley N° 025</b>."
        ),
        "otrosi_3": (
            "<b>OTROSÍ 3° (DETALLE NUMERADO DE LAS 6 PRUEBAS DOCUMENTALES ADJUNTAS Y DOMICILIO).-</b> Adjunto al presente "
            "memorial las seis (6) pruebas documentales ordenadas e identificadas: <b>Prueba 01:</b> Certificado SEPREC N° "
            "1176350/2026 (QR: GX5X12Y891); <b>Prueba 02:</b> Memorial de 18/11/2026 sin firma de la actora (págs. 1-2 foto + "
            "4 págs. SIREJ) y Auto de 27/11/2026; <b>Prueba 03:</b> Cargos previos N° 18449421 (20/10) y N° 18489943 (29/10); "
            "<b>Prueba 04:</b> Cargo N° 18545685, memorial de rectificación (12/11), Decreto de 13/11/2026 y recepción "
            "mutilada a Fs. 131 (18/11); <b>Prueba 05:</b> Cargo N° 18551905, págs. 1, 2 y 12 del memorial de 13/11/2026 y "
            "Boleta 129 con Decreto oculto 18/11/2026; y <b>Prueba 06:</b> Cargo SIREJ-WEB 10B (27/11 06:49:14), DOCUMENTOS "
            "EXTERNOS y Actuados noche 27/11. Domicilio en Calle Colón N° 526, P.B., Of. N° 1; Buzón SIREJ RPA N° 5571820JCSG; "
            "C.I. 1115682 CH. y WhatsApp +591 69674560."
        ),
        "pruebas_plan": d3_pruebas,
    }

    return [d1, d2, d3]


def render_story(spec: dict, sig_t: Path | None, sig_a: Path | None) -> list:
    flow: list = []
    flow.append(Paragraph(spec["destinatario"], ST_DEST))
    flow.append(Spacer(1, 4))
    flow += box_suma_y_cabecera(spec["ref_box"], spec["suma"])

    for sec in spec["sections"]:
        sec_head = seccion_titulo(sec["title"])
        items = sec["items"]
        if items and items[0][0] == "pair":
            i1, c1, i2, c2, title = items[0][1]
            first_plate = make_gray_pair_plate(i1, c1, i2, c2, title)
            flow.append(KeepTogether(sec_head + first_plate))
            rem = items[1:]
        else:
            flow += sec_head
            rem = items

        for kind, payload in rem:
            if kind == "p":
                flow.append(Paragraph(payload, ST_B))
            elif kind == "q":
                flow.append(Paragraph(payload, ST_Q))
            elif kind == "matrix":
                flow.append(matriz_hexagonal_table(payload))
                flow.append(Spacer(1, 6))
            elif kind == "pair":
                i1, c1, i2, c2, title = payload
                flow += make_gray_pair_plate(i1, c1, i2, c2, title)

    flow += seccion_titulo(spec["petitorio_title"])
    for pt in spec["petitorio_items"]:
        flow.append(Paragraph(pt, ST_B))

    cierre = [
        Paragraph(spec["otrosi_1"], ST_B),
        Paragraph(spec["otrosi_2"], ST_B),
        Paragraph(spec["otrosi_3"], ST_B),
        Paragraph("Será Justicia.<br/>Sucre, 27 de noviembre de 2026.", ST_B),
        Spacer(1, 4),
        bloque_firmas(sig_t, sig_a),
    ]
    flow.append(KeepTogether(cierre))
    return flow


def assemble_integrated_pdf(
    mem_bytes: bytes, spec: dict, scale: float, jpeg_q: int, max_px: int
) -> tuple[bytes, int, int]:
    w = PdfWriter()
    for p in PdfReader(io.BytesIO(mem_bytes)).pages:
        w.add_page(p)
    idx_b = build_indice_pruebas_pdf_bytes(spec)
    for p in PdfReader(io.BytesIO(idx_b)).pages:
        w.add_page(p)
    sub_ref = f"Cuaderno Probatorio — {spec['denunciada_label'].replace('DENUNCIADA ÚNICA (INTUITU PERSONAE): ', '')}"
    total_annex_pages = 0
    for pnum, ptitle, ppurp, sources in spec["pruebas_plan"]:
        total_annex_pages += append_prueba_sources(
            w, pnum, ptitle, ppurp, sub_ref, sources, scale=scale, jpeg_q=jpeg_q, max_px=max_px
        )
    out_buf = io.BytesIO()
    w.write(out_buf)
    data = out_buf.getvalue()
    return data, len(PdfReader(io.BytesIO(data)).pages), total_annex_pages


def verify_spec_and_outputs(spec: dict, mem_pdf: Path, full_pdf: Path, virt_pdf: Path) -> None:
    """Verificación anti-rebote, cero Vocales, tamaño A4 y límite < 9 MB en copia virtual."""
    for p in (mem_pdf, full_pdf, virt_pdf):
        assert "10110331" not in p.name, f"10110331 en nombre de archivo: {p.name}"
        assert "vocal" not in p.name.lower(), f"Referencia a vocal en archivo: {p.name}"

    assert "10110331" not in spec["destinatario"]
    assert "10110331" not in spec["ref_box"]
    assert "10110331" not in spec["suma"]
    assert "10110331" not in spec["petitorio_title"]
    assert "10110331" not in spec["pruebas_header"]
    for p in spec["petitorio_items"]:
        assert "10110331" not in p
    for s in spec["sections"]:
        assert "10110331" not in s["title"]

    mem_txt = " ".join(" ".join((pg.extract_text() or "") for pg in PdfReader(str(mem_pdf)).pages).split())
    assert mem_txt.count("interno 10110331") == 1, f"Mención inesperada en memorial {mem_pdf.name}"
    for forbidden in ("ruiz hassenteufel", "rhmi1", "miranda flores", "vocal denunciada"):
        assert forbidden not in mem_txt.lower(), f"Prohibido '{forbidden}' hallado en {mem_pdf.name}"

    for label, p in (("FINAL", full_pdf), ("VIRTUAL_9MB", virt_pdf)):
        r = PdfReader(str(p))
        for idx, pg in enumerate(r.pages, 1):
            w = float(pg.mediabox.width)
            h = float(pg.mediabox.height)
            assert abs(w - 595.28) < 2.5 and abs(h - 841.89) < 2.5, f"{label} {p.name} P{idx} no es A4: {w}x{h}"

    mb_virt = virt_pdf.stat().st_size / (1024 * 1024)
    assert mb_virt < 9.0, f"{virt_pdf.name} excede 9 MB: {mb_virt:.2f} MB"


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    OUT_MEM_DOCX.mkdir(parents=True, exist_ok=True)
    OUT_VIRT_9MB.mkdir(parents=True, exist_ok=True)
    ROJA_DIR.mkdir(parents=True, exist_ok=True)
    TMP_DIR.mkdir(parents=True, exist_ok=True)

    # Limpieza de cualquier archivo previo de la tanda anterior (incluida Denuncia 04 Vocales)
    for d in (ROJA_DIR, OUT_DIR, OUT_MEM_DOCX, OUT_VIRT_9MB):
        for old in d.glob("ENVIAR_AL_CONSEJO_MAGISTRATURA_SUCRE__*"):
            if old.is_file():
                old.unlink()
        for old_v in d.glob("*04_VOCAL*"):
            if old_v.is_file():
                old_v.unlink()

    sig_t = make_gray_transparent_sig(SIG_TAPIA_RAW, TMP_DIR / "gray_sig_tapia.png")
    sig_a = make_gray_transparent_sig(SIG_ABOG_RAW, TMP_DIR / "gray_sig_abog.png")

    imgs = {
        "act370": render_pdf_gray_png(F_ACT_370, 2, "01_act370_p2", scale=2.0),
        "act386": render_pdf_gray_png(F_ACT_386, 1, "02_act386_p1", scale=2.0),
        "cas258": render_pdf_gray_png(F_CAS_258, 1, "03_cas258_p1", scale=2.0),
        "docext": to_gray_png(F_DOC_EXT_PNG, "04_doc_ext_sirej", max_w=1450),
        "auto27": to_gray_png(F_AUTO_27_NOV_JPG, "05_auto_27_nov", max_w=1400),
        "cargo18551905": to_gray_png(F_SELLO_18551905, "06_cargo18551905", max_w=1400),
        "tarragap2": to_gray_png(F_TARRAGA_P2_JPG, "07_tarraga_p2", max_w=1400),
        "act377": render_pdf_gray_png(F_ACT_377, 1, "08_act377_p1", scale=2.0),
    }
    for k, p in imgs.items():
        with Image.open(p) as im:
            assert im.mode == "L", f"Muestra {k} no está en escala de grises: {im.mode}"

    specs = build_specs(imgs)
    for spec in specs:
        fname = spec["filename"]
        # 1. Solo memorial limpio (PDF + DOCX)
        mem_clean_bytes = build_memorial_pdf_bytes(render_story(spec, None, None), fname, spec["cintilla_p2"])
        p_mem_only = OUT_MEM_DOCX / f"{fname}__SOLO_MEMORIAL.pdf"
        p_mem_only.write_bytes(mem_clean_bytes)
        build_docx_file(spec, OUT_MEM_DOCX / f"{fname}__SOLO_MEMORIAL.docx")

        # 2. Paquete A4 completo para Carpeta Roja (Memorial limpio p/ firma física + TODAS sus pruebas integradas)
        full_bytes, n_total, n_anex = assemble_integrated_pdf(
            mem_clean_bytes, spec, scale=1.65, jpeg_q=68, max_px=1650
        )
        p_roja = ROJA_DIR / f"{fname}.pdf"
        p_out = OUT_DIR / f"{fname}.pdf"
        p_roja.write_bytes(full_bytes)
        p_out.write_bytes(full_bytes)

        # 3. Paquete virtual firmado (< 9.0 MB) con ajuste adaptativo de compresión en escala de grises
        mem_signed_bytes = build_memorial_pdf_bytes(render_story(spec, sig_t, sig_a), fname, spec["cintilla_p2"])
        virt_bytes, n_virt, _ = assemble_integrated_pdf(
            mem_signed_bytes, spec, scale=1.45, jpeg_q=56, max_px=1420
        )
        if len(virt_bytes) / (1024 * 1024) >= 8.9:
            virt_bytes, n_virt, _ = assemble_integrated_pdf(
                mem_signed_bytes, spec, scale=1.22, jpeg_q=46, max_px=1250
            )
        if len(virt_bytes) / (1024 * 1024) >= 8.9:
            virt_bytes, n_virt, _ = assemble_integrated_pdf(
                mem_signed_bytes, spec, scale=1.05, jpeg_q=38, max_px=1120
            )
        p_virt = OUT_VIRT_9MB / f"{fname}__FIRMADO_VIRTUAL.pdf"
        p_virt.write_bytes(virt_bytes)

        verify_spec_and_outputs(spec, p_mem_only, p_roja, p_virt)

        n_mem = len(PdfReader(io.BytesIO(mem_clean_bytes)).pages)
        print(
            f"[OK] {fname}.pdf -> memorial={n_mem}p + índice + separadores + {n_anex} fojas prueba = {n_total} págs A4 "
            f"| Impresión: {p_roja.stat().st_size/1024/1024:.2f} MB | Virtual firmado: {p_virt.stat().st_size/1024/1024:.2f} MB"
        )

    shutil.rmtree(TMP_DIR, ignore_errors=True)


if __name__ == "__main__":
    main()
