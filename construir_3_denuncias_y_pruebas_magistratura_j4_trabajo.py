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

F_CARGO_18597483_JPG = ANEX_DIR / "15_BOLETA_CARGO_SIREJ_18597483_24_NOV_2026_SALA_SOCIAL_1RA_F4_D97.jpg"
F_CARGO_18316833_JPG = ANEX_DIR / "16_BOLETA_CARGO_SIREJ_18316833_18_SEP_2026_FISICO_PFRG1_VS_WEB_0BYTES.jpg"
F_DEC_27_1248_PDF = ANEX_DIR / "17_SIREJ_DECRETO_27_NOV_2026_12_48_02_JUZGADO_Y_NUREJ_EN_BLANCO.pdf"
F_DEC_24_09_PDF = ANEX_DIR / "18_SIREJ_DECRETO_24_SEP_2026_SALTO_FOJAS_1829_1840_NIEGA_ANEXOS.pdf"
F_AUTO_16_06_PDF = ANEX_DIR / "19_SIREJ_AUTO_16_JUN_2026_BLANCO_FERNANDA_SALZAR_SERRANO.pdf"
F_AUTO_18_09_PDF = ANEX_DIR / "20_SIREJ_AUTO_18_SEP_2026_BLANCO_FECHADO_FUTURO_21_SEP.pdf"
F_SHOT_VOLCADO_PNG = ANEX_DIR / "21_SCREENSHOT_FORENSE_VOLCADO_SIREJ_0BYTES_Y_AUSENTES.png"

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
    """Convierte firma escaneada a RGBA estricto en escala de grises pura de alto contraste (tinta negra nítida)."""
    im = Image.open(src_png).convert("RGBA")
    out_pixels = []
    for r, g, b, a in im.getdata():
        lum = int(0.299 * r + 0.587 * g + 0.114 * b)
        if lum >= white_thresh or a < 20:
            out_pixels.append((255, 255, 255, 0))
        else:
            dark_lum = max(0, int(lum * 0.42))
            strong_a = min(255, int(a * 1.35))
            out_pixels.append((dark_lum, dark_lum, dark_lum, strong_a))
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
def build_docx_file(spec: dict, out_docx: Path, sig_t: Path, sig_a: Path) -> None:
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
    for ox in (spec["otrosi_1"], spec["otrosi_2"], spec["otrosi_3"], OTROSI_4_COMUNICACION):
        add_p(ox.replace("<br/>", "\n").replace("<b>", "").replace("</b>", "").replace("<i>", "").replace("</i>", ""), size=12.5)
    add_p("Será Justicia.\nSucre, 28 de noviembre de 2026.", size=12.5, align=WD_ALIGN_PARAGRAPH.LEFT)

    # Tabla con firmas gráficas incrustadas en Word
    t_sig = d.add_table(rows=2, cols=2)
    p_s0 = t_sig.rows[0].cells[0].paragraphs[0]
    p_s0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_s0.add_run().add_picture(str(sig_t), width=DocxCm(4.6))
    p_s1 = t_sig.rows[0].cells[1].paragraphs[0]
    p_s1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_s1.add_run().add_picture(str(sig_a), width=DocxCm(4.8))

    for col_i, lbl in enumerate([
        "Dr. Ignacio Pastor Tapia Vargas\nC.I. N° 1115682 CH. — Mat. T-677\nDENUNCIANTE EN DEFENSA MATERIAL Y TÉCNICA",
        "Dr. Julio César Saavedra Gonzales\nABOGADO PATROCINANTE\nRPA N° 5571820JCSG — ICACH N° 4582",
    ]):
        pc = t_sig.rows[1].cells[col_i].paragraphs[0]
        pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rc = pc.add_run(lbl)
        rc.bold = True
        rc.font.name = "Times New Roman"
        rc.font.size = DocxPt(10.0)

    # Integrar TODAS las pruebas documentales en escala de grises dentro del propio .DOCX
    d.add_page_break()
    add_p(spec["pruebas_header"], bold=True, size=13.0, align=WD_ALIGN_PARAGRAPH.CENTER)
    t_idx = d.add_table(rows=1, cols=3)
    t_idx.style = "Table Grid"
    t_idx.rows[0].cells[0].text = "N°"
    t_idx.rows[0].cells[1].text = "PIEZA PROBATORIA"
    t_idx.rows[0].cells[2].text = "FINALIDAD PROBATORIA"
    for pnum, ptitle, ppurp, _srcs in spec["pruebas_plan"]:
        rw = t_idx.add_row().cells
        rw[0].text = pnum
        rw[1].text = ptitle
        rw[2].text = ppurp

    for pnum, ptitle, ppurp, sources in spec["pruebas_plan"]:
        d.add_page_break()
        add_p(f"PRUEBA DOCUMENTAL {pnum} — {ptitle}", bold=True, size=13.0, align=WD_ALIGN_PARAGRAPH.CENTER)
        add_p(f"Objeto probatorio: {ppurp}", italic=True, size=11.0, align=WD_ALIGN_PARAGRAPH.JUSTIFY)
        for src_path, page_list in sources:
            if src_path.suffix.lower() in (".jpg", ".jpeg", ".png"):
                im_g = ImageOps.autocontrast(ImageOps.exif_transpose(Image.open(src_path)).convert("L"), cutoff=0.8)
                if max(im_g.size) > 1300:
                    sc = 1300.0 / max(im_g.size)
                    im_g = im_g.resize((int(im_g.width * sc), int(im_g.height * sc)), Image.Resampling.LANCZOS)
                jb = io.BytesIO()
                im_g.save(jb, format="JPEG", quality=62, optimize=True)
                jb.seek(0)
                pi = d.add_paragraph()
                pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
                pi.add_run().add_picture(jb, width=DocxCm(14.5))
            elif src_path.suffix.lower() == ".pdf":
                pdf_d = pdfium.PdfDocument(str(src_path))
                total = len(pdf_d)
                indices = [p - 1 for p in page_list if 1 <= p <= total] if page_list else list(range(total))
                for idx_p in indices:
                    im_g = ImageOps.autocontrast(pdf_d[idx_p].render(scale=1.35).to_pil().convert("L"), cutoff=0.8)
                    jb = io.BytesIO()
                    im_g.save(jb, format="JPEG", quality=58, optimize=True)
                    jb.seek(0)
                    pi = d.add_paragraph()
                    pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    pi.add_run().add_picture(jb, width=DocxCm(14.5))
                pdf_d.close()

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

OTROSI_4_COMUNICACION = (
    "<b>OTROSÍ 4° (COMUNICACIÓN FORMAL RECÍPROCA Y CONOCIMIENTO CON COPIA DE ENVIADO).-</b> Por lealtad institucional "
    "y coordinación documental —sin desnaturalizar jamás la autonomía disciplinaria (SCP 1840/2013 y SCP 0475/2025-S4)—, "
    "se deja constancia de que copia de conocimiento de la presente acción disciplinaria y de las capturas periciales de "
    "los «Dos Cuadernos» se pone simultáneamente en conocimiento formal tanto de la Sala Superior de segunda instancia como "
    "del Juzgado Cuarto del Trabajo mediante incidente autónomo de saneamiento procesal."
)

BLOQUE_INFORMALISMO = (
    "<b>Aplicación imperativa del Principio Constitucional de Informalismo, Pro Actione, Verdad Material y Eficacia "
    "Probatoria Directa de Screenshots y Códigos QR (Arts. 13.I, 14.IV, 24, 109.I, 115.I–II y 180.I CPE; Art. 7.VII "
    "Acuerdo N° 020/2018; Art. 4 inc. l Ley N° 2341; SC 0642/2003-R, SC 0998/2012 y SCP 0114/2025-S2):</b> "
    "Por mandato expreso del <b>Artículo 7 Parágrafo VII del Reglamento de Procesos Disciplinarios (Acuerdo N° 020/2018)</b> "
    "y del <b>Artículo 195 Parágrafo I de la Ley N° 025</b> —que habilita a todo litigante agraviado a formular denuncia "
    "<i>«por sí solo»</i> sin formalismos sacramentales—, rige de manera vinculante el <b>Principio de Informalismo</b>: "
    "la inobservancia de exigencias meramente formales jamás enerva la admisión ni la investigación de fondo, debiendo "
    "la autoridad disciplinaria interpretar siempre a favor de la acción (<i>pro actione</i>) y prevalecer la <b>Verdad "
    "Material (Art. 180.I CPE y Art. 30 num. 11 Ley N° 025)</b>. Asimismo, conforme al <b>Artículo 78 Parágrafo I de la "
    "Ley N° 164</b> y a los <b>Artículos 4, 7, 8 Parágrafo II y 9 de la Ley N° 1080 de Ciudadanía Digital</b> (D.S. N° 3525), "
    "las <b>capturas periciales de pantalla (<i>screenshots</i>) del portal oficial SIREJ</b>, los sellos físicos de "
    "recepción con código de barras y los certificados públicos con Código QR gozan de plena fe probatoria y verificación "
    "inmediata en tres segundos."
)

FUNDAMENTACION_D1 = [
    (
        "p",
        "<b>1. Anatomía probatoria de los «Dos Cuadernos» bajo custodia de Secretaría y nexo directo de indefensión:</b> "
        "La prueba documental preconstituida (Pruebas 01 a 10) demuestra que en el despacho de origen no existió un simple "
        "error aislado de foliación, sino la conformación material de <b>dos cuadernos paralelos e incompatibles entre sí</b>: "
        "(i) un <b>cuaderno físico real</b> donde esta parte presentó oportuna y legalmente sus recursos, incidentes, recaudos "
        "en 17 horas y pruebas estatales con código QR (Cargos SIREJ 18316833 recibido en Plataforma por PFRG1 F:6 D:1, "
        "18334605, 18383489, 18449421, 18489943, 18545685, 18551905 F:12 D:31 y 18597483 F:4 D:97); y (ii) un <b>cuaderno "
        "informático SIREJ y un Testimonio de apelación unilateralmente mutilados</b> por Secretaría (operadora RCC00 y módulo "
        "Secretaria-AICM0), donde el <b>100 % de los doce (12) memoriales adversos carentes de firma de la actora</b> fueron "
        "escaneados íntegros, mientras <b>cinco (5) memoriales de la defensa figuran con peso exacto de CERO BYTES (0 B)</b>, "
        "nueve (9) PDFs carecen de texto (0 caracteres), los recursos suspensivos fueron borrados/omitidos de la vista web y "
        "el Testimonio elevado a segunda instancia fue amputado de más de <b>415 fojas ordenadas a solo Fs. 131 (~285 fojas "
        "suprimidas)</b>. Esta asimetría explica por qué nuestras apelaciones y reposiciones llegaban ante el tribunal superior "
        "desprovistas de sus anexos y cargos («hablar al aire»), lesionando directamente la tutela judicial efectiva y la "
        "igualdad de las partes (Arts. 115.I–II y 119.I CPE).",
    ),
    (
        "p",
        "<b>2. Violación específica de obligaciones regladas e inexcusables de Secretaría (Arts. 94.I y 95 Ley N° 025):</b> "
        "El <b>Artículo 94 Parágrafo I de la Ley N° 025</b> impone como obligaciones directas e indelegables de las y los "
        "Secretarios: <i>«1. Pasar en el día, a despacho, los expedientes en los que se hubiera presentado escritos...; "
        "3. Custodiar, bajo responsabilidad, los expedientes y archivos de la oficina judicial; 5. Franquear testimonios, "
        "certificados, copias y fotocopias legalizadas que hubieran solicitado las partes; 8. Llevar y supervisar el registro "
        "de la información contenida en los libros y otros registros computarizados; 11. Cumplir todas las obligaciones que "
        "les imponga la ley»</i>; prohibiendo el <b>Artículo 95</b> dar curso a diligencias fuera de marco legal o alterar la "
        "fidelidad de los asientos. Cada uno de los cinco hechos acreditados quebranta un deber reglado específico: "
        "(a) incumplir el mandato judicial expreso del Auto de 10/11/2026 (>415 fs.) entregando apenas Fs. 131 (Art. 94.I.5); "
        "(b) franquear a la policía el Mandamiento N° 32/2026 el 12/11/2026 antes de cumplirse 24 horas de la notificación "
        "del 11/11/2026 hrs. 16:06; (c) desobedecer desde el 13/11/2026 la orden expresa de certificar el Libro de Tomas de "
        "Razón; (d) notificar en boletas 129, 133 y 134 resoluciones de 18/11 y 27/11 inexistentes en la tabla oficial de "
        "ACTUADOS; y (e) mantener cinco (5) archivos defensivos en 0 bytes, alterar el asiento de Plataforma PFRG1 a "
        "Secretaria-AICM0 en el Cargo 18316833 y subir el Decreto de 27/11/2026 12:48:02 con JUZGADO y registro en blanco (Art. 94.I.3 y 8).",
    ),
    (
        "p",
        "<b>3. Subsunción típica estricta en el Artículo 187 numeral 16 de la Ley N° 025 y deslinde jurisdiccional (SCP 1840/2013 "
        "y SCP 0475/2025-S4):</b> El <b>Artículo 187 numeral 16 de la Ley N° 025</b> tipifica como Falta Grave: <i>«Incumplir, "
        "por tres (3) o más veces durante un (1) mes, las obligaciones inherentes a sus funciones»</i>. En la especie se hallan "
        "documentalmente probados <b>cinco (5) incumplimientos consumados dentro del mismo mes de noviembre de 2026</b> "
        "(superando ampliamente el umbral mínimo legal de tres veces), todos ellos de naturaleza estrictamente administrativa, "
        "actuarial e informática (verificables en tres segundos sin ingresar a valorar criterio jurisdiccional alguno conforme "
        "a las SCP 1840/2013 y SCP 0475/2025-S4), con concurrencia fáctica objetiva del Art. 187 num. 10 y Art. 186 nums. 6 y 7 "
        "de la Ley N° 025 y obligación de remisión al Ministerio Público conforme al Art. 188 Parágrafo II de la misma Ley.",
    ),
]

FUNDAMENTACION_D2 = [
    (
        "p",
        "<b>1. Naturaleza constitucional de la pérdida y suspensión de competencia (Art. 122 CPE y Art. 12 Ley N° 025):</b> "
        "Por mandato imperativo del <b>Artículo 122 de la Constitución Política del Estado</b>, <i>«Son nulos los actos de las "
        "personas que usurpen funciones que no les competen, así como los actos de las que ejercen jurisdicción o potestad que "
        "no emane de la ley»</i>. El <b>Artículo 188 Parágrafo I numeral 12 de la Ley N° 025</b> sanciona como <b>Falta "
        "Gravísima con Destitución</b> el hecho objetivo de <i>«Actuar en proceso que no sea de su competencia o cuando ésta "
        "hubiere sido suspendida o la hubiere perdido»</i>. No se cuestiona aquí una interpretación opinable del derecho "
        "sustantivo laboral (respetando escrupulosamente las SCP 1840/2013 y SCP 0475/2025-S4), sino la <b>emisión material "
        "de una orden coercitiva de apremio personal y allanamiento domiciliario con habilitación de días y horas inhábiles "
        "el 27 de noviembre de 2026</b> cuando la potestad ejecutoria de la Jueza denunciada se hallaba legalmente suspendida "
        "y desapoderada.",
    ),
    (
        "p",
        "<b>2. Doble causal objetiva y simultánea de suspensión/pérdida de competencia verificada al 27 de noviembre de 2026:</b> "
        "(a) <b>Suspensión ope legis por recurso de reposición con apelación pendiente de resolución (Art. 254.III CPC por "
        "remisión del Art. 252 CPT):</b> Presentado el <b>13 de noviembre de 2026 a hrs. 11:40:05</b> nuestro Recurso de "
        "Reposición bajo Alternativa de Apelación e Incidente de Inejecutabilidad con 31 pruebas QR (<b>Cargo SIREJ N° 18551905, "
        "Prueba 03</b>), el <b>Artículo 254 Parágrafo III de la Ley N° 439</b> dispone imperativamente y sin margen discrecional: "
        "<i>«La interposición del recurso suspenderá la ejecución de la resolución impugnada mientras penda su resolución»</i>. "
        "Habiendo omitido la Jueza resolver dicho recurso durante catorce (14) días (ocultándolo además del volcado SIREJ Web, "
        "Prueba 07), su competencia para ejecutar el apremio e irrumpir en un domicilio estaba suspendida por ministerio de la ley; y "
        "(b) <b>Prevención abierta y sorteo consumado ante el Tribunal de Segunda Instancia:</b> Concedida la alzada el 10/11/2026, "
        "pagados los recaudos en 17 horas (12/11/2026, Cargo 18545685), <b>radicada la causa en segunda instancia el 18/11/2026</b>, "
        "<b>sorteada a Vocal Relator el 20/11/2026 (hrs. 11:55:19)</b> e ingresado el Dossier Espejo de <b>97 anexos el 24/11/2026 "
        "(Cargo SIREJ N° 18597483 F:4 D:97, Prueba 04)</b>, la Jueza inferior carecía de competencia para agravar e innovar la "
        "coerción personal sobre el objeto mismo sometido al control del tribunal superior.",
    ),
    (
        "p",
        "<b>3. Gravedad extrema y clandestinidad del acto usurpado (inviolabilidad de domicilio Art. 25.I CPE, dirección falsa "
        "Calle Colón N° 2056 y persona ajena al empleador societario Art. 195 C.Com.):</b> La conducta reviste máxima gravedad "
        "institucional porque el Auto de 27/11/2026: (i) fue dictado <b>sin número de Toma de Razón</b> (precedido horas antes por "
        "el Decreto de 27/11/2026 hrs. 12:48:02 con los campos JUZGADO y registro en blanco) y <b>mantenido oculto fuera de la "
        "tabla ACTUADOS del sistema SIREJ</b>; (ii) fue impulsado por un escrito de 18/11/2026 <b>carente de la firma de la "
        "demandante Marcela Ivonne Vargas Vargas (Arts. 35, 38 y 42 CPC)</b>; (iii) convalidó la ejecución policial prematura "
        "practicada el 12/11/2026 antes de cumplirse 24 horas de la notificación del 11/11/2026 (hrs. 16:06); y (iv) ordenó "
        "<b>allanar por la fuerza pública en días y horas inhábiles un inmueble de numeración inexistente («Calle Colón N° 2056», "
        "siendo el domicilio real SEPREC de Vaser Lipo Center S.R.L. la Calle Colón N° 526 Of. 1, QR: GX5X12Y891)</b> contra quien "
        "se halla amparado por la separación patrimonial del <b>Artículo 195 del Código de Comercio</b> y la Cosa Juzgada del "
        "<b>Auto de Vista Firme N° 131/2026 (Prueba 01)</b>, lesionando los Artículos 23.I y 25.I de la CPE y haciendo imperativa "
        "la <b>Suspensión Provisional Inmediata del Artículo 197 Parágrafo II de la Ley N° 025</b>.",
    ),
]

FUNDAMENTACION_D3 = [
    (
        "p",
        "<b>1. Configuración objetiva de la asimetría procesal extrema y el fenómeno de los «Dos Cuadernos» (violación de los "
        "Arts. 115.II, 119.I y 180.I CPE):</b> El deber primordial de toda autoridad judicial es garantizar la <b>igualdad "
        "procesal de las partes (Art. 119.I CPE)</b> y despachar los escritos y recursos en el orden y plazos de ley sin "
        "privilegios ni bloqueos selectivos. Sin embargo, la auditoría completa de los <b>303 archivos PDF del expediente digital "
        "(184 piezas únicas, Prueba 07)</b> acredita con certeza matemática un doble estándar absoluto: de un lado, los "
        "<b>doce (12) memoriales presentados por los abogados adversos durante todo el año 2026 (Cargos 17319971 al 18567312)</b> "
        "—pese a carecer todos ellos de la firma de la actora Marcela Ivonne Vargas Vargas y de mandato notarial adjunto (Arts. "
        "35, 38, 42 y 72 CPC)— fueron escaneados al <b>100 %</b> y proveídos con celeridad extraordinaria hasta librar orden de "
        "allanamiento en apenas nueve días (18/11 al 27/11/2026); del otro lado, las apelaciones, oposiciones y reposiciones de "
        "la defensa fueron sistemáticamente silenciadas, subidas en <b>0 bytes</b> o ni siquiera mencionadas.",
    ),
    (
        "p",
        "<b>2. Catálogo verificado de recursos y defensas omitidos, retardados o negados contra evidencia material («hablar al "
        "aire»):</b> La conducta omisiva y retardatoria imputada bajo el <b>Artículo 187 numeral 14 de la Ley N° 025</b> se "
        "prueba en una secuencia ininterrumpida de hechos objetivos: "
        "(i) la <b>Apelación Fundamentada de 07/05/2026 (Cargo SIREJ 17662089, 10 págs.)</b> contra la liquidación de Bs. "
        "111.426,31 —contestada el 12/05/2026 bajo Cargo 17685480— <b>jamás fue concedida ni citada</b> en el Auto de 22/05/2026 "
        "(que solo resolvió la reposición adversa sobre honorarios de Bs. 3.563); "
        "(ii) la <b>Oposición Ejecutiva de 17/09/2026 (Cargo SIREJ 18311141, 4 págs.)</b> jamás mereció resolución; "
        "(iii) en el <b>Decreto de 24/09/2026 (Prueba 07)</b>, la Jueza consignó una foliación paralela inexistente (<i>«fs. "
        "1829, 1830-1833 y 1835-1840»</i>, saltando 500 fojas adelante respecto al expediente que en octubre volvió a fs. 1353) "
        "y denegó la personería societaria afirmando falsamente <i>«no se adjunta ninguna documentación»</i> cuando en el propio "
        "sistema obran escaneados los certificados QR de SEPREC (Cargo 18334605) y el Testimonio de Poder N° 224/2026 (Cargo "
        "18383489); "
        "(iv) ante el <b>Cargo SIREJ 18545685 de 12/11/2026</b>, repitió el 13/11/2026 la falsa negativa documental, omitió "
        "pronunciarse sobre las enmiendas y toleró el envío de un Testimonio amputado a Fs. 131; y "
        "(v) mantuvo en <b>silencio resolutivo por más de catorce (14) días el Cargo SIREJ 18551905 de 13/11/2026 (56 págs. con "
        "31 anexos QR)</b>, emitiendo un decreto fantasma de 18/11/2026 ausente en ACTUADOS SIREJ e invisibilizando el resguardo "
        "telemático 10B de 27/11/2026.",
    ),
    (
        "p",
        "<b>3. Subsunción típica autónoma en el Artículo 187 numeral 14 (en concurrencia fáctica con los numerales 2 y 9 y Art. "
        "186 nums. 6 y 7 de la Ley N° 025):</b> El <b>Artículo 187 numeral 14 de la Ley N° 025</b> sanciona como Falta Grave: "
        "<i>«Omitir, negar o retardar indebidamente la tramitación de los asuntos a su cargo o la prestación del servicio a que "
        "están obligados»</i>. La omisión de pronunciamiento sobre los Cargos 17662089, 18311141, 18545685, 18551905 y 10B, "
        "sumada a la suscripción reiterada de <b>diez (10) Autos en blanco sin numeración</b> —incluyendo carátula ajena "
        "<i>«Fernanda Salzar Serrano»</i> (16/06/2026), fechas futuras (18->21/09) y el Decreto sin Juzgado ni registro de "
        "27/11/2026 12:48:02— sin promover acción disciplinaria contra su personal dependiente (Art. 187 num. 2 Ley N° 025), "
        "configura plenamente el tipo disciplinario autónomo verificable de modo objetivo (SCP 1840/2013 y SCP 0475/2025-S4).",
    ),
]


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
        ("10", "SCREENSHOTS DE AUDITORÍA DE LOS «DOS CUADERNOS» EN SIREJ WEB (0 BYTES, CARGOS SUPRIMIDOS Y DECRETO EN BLANCO)",
         "Acredita 5 archivos en 0 bytes (Cargo 18316833 PFRG1 vs AICM0), 9 PDFs vacíos, Cargo 18597483 (D:97) y Decreto 27/11 12:48 sin Juzgado ni registro.",
         [(F_SHOT_VOLCADO_PNG, None), (F_CARGO_18316833_JPG, None), (F_CARGO_18597483_JPG, None), (F_DEC_27_1248_PDF, None), (F_DEC_24_09_PDF, None)]),
    ]
    d1 = {
        "slug": "01_SECRETARIA_J4_TRABAJO",
        "filename": "ENVIAR_AL_CONSEJO_MAGISTRATURA_SUCRE__01_SECRETARIA_J4_TRABAJO__ART_187_16_CON_PRUEBAS_A4",
        "cintilla_p2": "DENUNCIA DISCIPLINARIA AUTÓNOMA N° 01 — ART. 187 NUM. 16 LEY N° 025 (SECRETARÍA JUZGADO 4° DEL TRABAJO)",
        "pruebas_header": "ÍNDICE FORENSE DE PRUEBAS DOCUMENTALES — DENUNCIA 01 (SECRETARÍA JUZGADO 4° DEL TRABAJO — ART. 187 NUM. 16 LEY N° 025)",
        "denunciada_label": "DENUNCIADA ÚNICA (INTUITU PERSONAE): Abg. Carla A. Ramírez Sánchez — Secretaria Juzgado 4° del Trabajo de Sucre (RCC00)",
        "tipo_label": "Falta Grave — Artículo 187 numeral 16 de la Ley N° 025 (en concurrencia con Art. 187 num. 10 y Art. 186 nums. 6 y 7)",
        "destinatario": "SEÑOR(A) JUEZ(A) DISCIPLINARIO(A) DEL CONSEJO DE LA MAGISTRATURA DE CHUQUISACA (EN TURNO — VÍA PLATAFORMA)",
        "ref_box": (
            "<b>DENUNCIANTE:</b> Ignacio Pastor Tapia Vargas (Por sí solo y por derecho propio — C.I. 1115682 CH.)<br/>"
            "<b>DENUNCIADA ÚNICA (INTUITU PERSONAE):</b> Abg. Carla A. Ramírez Sánchez — Secretaria del Juzgado de Partido 4° del Trabajo y Seguridad Social de Sucre (Usuaria SIREJ: <b>RCC00</b>)<br/>"
            "<b>ÚNICO TIPO DISCIPLINARIO:</b> <b>Falta Grave — Artículo 187 numeral 16 de la Ley N° 025</b> (Principio de Informalismo Art. 7.VII Acuerdo N° 020/2018)"
        ),
        "suma": (
            "<b>SUMA.- AL AMPARO DEL PRINCIPIO DE INFORMALISMO (ART. 7.VII ACUERDO N° 020/2018 Y ART. 4.L LEY N° 2341), "
            "FORMULA Y COMPLEMENTA DENUNCIA DISCIPLINARIA AUTÓNOMA CONTRA LA SECRETARIA DEL JUZGADO CUARTO DEL TRABAJO DE SUCRE "
            "POR FALTA GRAVE TIPIFICADA EN EL ARTÍCULO 187 NUMERAL 16 DE LA LEY N° 025 (CON CONCURRENCIA FÁCTICA DE LOS ARTÍCULOS "
            "187 NUMERAL 10 Y 186 NUMERALES 6 Y 7: CINCO INCUMPLIMIENTOS VERIFICADOS CON SCREENSHOTS — CERCENAMIENTO DE ~285 FOJAS "
            "EN TESTIMONIO, ENTREGA DE MANDAMIENTO EN <24H, OMISIÓN DE CERTIFICACIÓN DE TOMAS DE RAZÓN, MANEJO DE «DOS CUADERNOS» "
            "UNILATERALES EN SIREJ WEB CON 100% DE ESCRITOS DE LA ACTORA VS. ARCHIVOS DE DEFENSA EN 0 BYTES Y CARGOS BORRADOS, Y "
            "SUBIDA DE DECRETO DE 27/11/2026 12:48 CON JUZGADO Y REGISTRO EN BLANCO); ACOMPAÑA DIEZ (10) PRUEBAS Y CAPTURAS "
            "FORENSES; SOLICITA AUDITORÍA DE LOGS (ART. 183.IV.4), INSPECCIÓN IN SITU (ART. 197.I) Y REMISIÓN DE OFICIO (ART. 188.II).</b>"
        ),
        "sections": [
            {
                "title": "I. APERSONAMIENTO, PRINCIPIO DE INFORMALISMO Y DELIMITACIÓN COMPETENCIAL",
                "items": [("p", APERSONAMIENTO_COMUN), ("p", BLOQUE_INFORMALISMO), ("p", CANDADO_COMPETENCIA)],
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
                    (
                        "p",
                        "<b>HECHO 5 — Cinco (5) memoriales de la defensa subidos en cero bytes (0 B), alteración del operador del "
                        "Cargo SIREJ 18316833, ocultamiento del Cargo SIREJ 18597483 y 9 PDFs en blanco (Prueba 10):</b> La pericia "
                        "sobre los 303 archivos descargados del módulo SIREJ del despacho (Prueba 10) acredita adicionalmente que "
                        "cinco (5) archivos de la defensa (<b>Cargos 17529462, 17706840, 18304673 y 18316833</b>) pesan literalmente "
                        "<b>0 bytes</b> en el servidor (mientras el 100% de los 12 memoriales adversos sin firma de Marcela Vargas "
                        "fueron digitalizados íntegros); que en el <b>Cargo 18316833 (18/09/2026)</b> la boleta física recibida por "
                        "Plataforma (<b>operador PFRG1 F:6 D:1</b>) fue alterada en SIREJ Web a <i>«Secretaria - AICM0»</i> con "
                        "archivo de 0 bytes; que se omitió sincronizar el <b>Cargo SIREJ N° 18597483 de 24/11/2026 (Sala Social 1ª "
                        "CMSR0 F:4 D:97)</b>; y que el <b>Decreto de 27/11/2026 hrs. 12:48:02</b> se subió con <b>JUZGADO y NUREJ en "
                        "blanco</b> junto a 9 archivos PDF de 0 caracteres (un decreto de 789 B y 8 boletas vacías de 912 B).",
                    ),
                ],
            },
            {
                "title": "III. FUNDAMENTACIÓN CONSTITUCIONAL, REGLAMENTARIA Y SUBSUNCIÓN TÍPICA EXHAUSTIVA (ART. 187 NUM. 16 LEY N° 025)",
                "items": FUNDAMENTACION_D1,
            },
            {
                "title": "IV. SÍNTESIS GRÁFICA EN ESCALA DE GRISES (DETALLE ÍNTEGRO EN PRUEBAS 01 A 10 ADJUNTAS)",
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
                    (
                        "pair",
                        (
                            imgs["shot_volcado"],
                            "Prueba 10: Screenshot forense del volcado SIREJ probando 5 archivos de la defensa en 0 bytes vs. 100% memoriales adversos íntegros.",
                            imgs["dec27_1248"],
                            "Prueba 10: Decreto oficial SIREJ de 27/11/2026 hrs. 12:48:02 emitido con campos JUZGADO y NUREJ en blanco.",
                            "MUESTRA VISUAL 03 — ARCHIVOS EN 0 BYTES DE LA DEFENSA Y DECRETO DE 27/11/2026 EN BLANCO",
                        ),
                    ),
                ],
            },
            {
                "title": "V. MATRIZ HEXAGONAL DE ADMISIBILIDAD (ACUERDO N° 020/2018 ART. 44) Y SUBSUNCIÓN TAXATIVA",
                "items": [
                    (
                        "matrix",
                        [
                            ("QUÉ (Hecho exacto)", "Cinco incumplimientos funcionales reiterados de Secretaría: amputación de ~285 fs. del testimonio, entrega de apremio en <24h, inejecución de certificación ordenada, 5 archivos de la defensa en 0 bytes (alterando PFRG1 a AICM0 en Cargo 18316833) y ocultamientos/decretos en blanco en SIREJ."),
                            ("CÓMO (Modalidad)", "Remitiendo testimonio reducido a Fs. 131 pese a mandato expreso de >415 fs.; entregando Mandamiento N° 32/2026 en <24h; omitiendo certificar el Libro de Tomas de Razón; subiendo 5 memoriales defensivos en 0 bytes y 9 PDFs vacíos; y emitiendo Decreto 27/11 12:48 sin Juzgado ni NUREJ."),
                            ("CUÁNDO (Fechas exactas)", "Gestión 2026 (concentrado en sep–nov 2026): 18/09 (18316833 0 B), 10-16/11 (Fs. 131), 12/11 (apremio <24h y 18545685), 13/11 (certificación), 19/11 (decreto oculto 18/11), 24/11 (Cargo 18597483 omitido) y 27/11 12:48 / 15:44 (Decreto en blanco y Boletas 133-134)."),
                            ("DÓNDE (Lugar físico y digital)", "Secretaría del Juzgado 4° de Partido del Trabajo y Seguridad Social de Sucre (TDJ Chuquisaca) y módulo local del servidor SIREJ (Sucre-Gestora, idunidad 18010004/18010007, operador RCC00 y Secretaria-AICM0)."),
                            ("POR QUÉ (Nexo y perjuicio)", "Porque los dos cuadernos asimétricos (físico vs. digital mutilado en 0 bytes y testimonio reducido a Fs. 131) generan indefensión material e impiden que la Sala Social conozca nuestros recursos y pruebas con QR."),
                            ("SUBSUNCIÓN DISCIPLINARIA", "Artículo 187 numeral 16 de la Ley N° 025 (en concurso real con Art. 187 num. 10 y Art. 186 nums. 6 y 7 Ley N° 025), bajo Principio de Informalismo (Art. 7.VII Acuerdo N° 020/2018), con sanción de Suspensión del Art. 208.II Ley N° 025."),
                        ],
                    ),
                ],
            },
        ],
        "petitorio_title": "VI. PETITORIO DISCIPLINARIO CONCRETO",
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
            "<b>OTROSÍ 3° (DETALLE NUMERADO DE LAS 10 PRUEBAS DOCUMENTALES Y SCREENSHOTS ADJUNTOS Y DOMICILIO).-</b> Adjunto "
            "las diez (10) piezas probatorias: <b>Pruebas 01 a 09:</b> SEPREC QR, Auto 10/11, Cargo 18545685, Decreto 13/11, "
            "recepción a Fs. 131, Auto 27/11, Boletas 129/133/134, cortes SIREJ 27/11 y Documentos Externos/10B; y "
            "<b>Prueba 10:</b> Screenshot forense de archivos en 0 bytes y cargos suprimidos, Boletas físicas Cargos 18316833 "
            "(PFRG1 vs AICM0) y 18597483 (24/11/2026 F:4 D:97), Decreto 27/11 12:48 en blanco y Decreto 24/09 (fs. 1829-1840). "
            "Domicilio Físico: Calle Colón N° 526, P.B., Of. N° 1; Telemático: Buzón SIREJ RPA N° 5571820JCSG, C.I. 1115682 CH. y WhatsApp +591 69674560."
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
        ("04", "CONCESIÓN DE ALZADA (10/11), PAGO DE RECAUDOS (12/11), RADICATORIA (18/11) Y CARGO SALA 18597483 (24/11 D:97)",
         "Acredita desapoderamiento y alzada con Dossier de 97 anexos radicada en segunda instancia antes del 27/11/2026.",
         [(F_ACT_370, None), (F_SELLO_18545685, None), (F_ACT_386, None), (F_CARGO_18597483_JPG, None)]),
        ("05", "AUTO N° 491/2026 (20/07), AUTO S/N 26/10/2026 Y AUTO DE VISTA N° 157/2026 (PRUEBA CONTRA JUZGADO 4°)",
         "Prueba que en julio la Jueza 4ª sí numeraba sus autos y que AV 157/2026 acotó ejecutoria solo a Fs. 973-975.",
         [(F_ACT_291, None), (F_ACT_361, None), (F_AV_157, None)]),
        ("06", "SCREENSHOTS ACTUADOS SIREJ 27/11/2026, DECRETO 27/11 12:48 EN BLANCO Y BOLETAS 133 Y 134",
         "Prueba sorteo del testimonio (20/11), Decreto 27/11 12:48 sin Juzgado ni registro e inexistencia del Auto 27/11 en SIREJ.",
         [(F_ACTUADOS_NOCHE, [14, 15, 16]), (F_DEC_27_1248_PDF, None), (F_CAS_263, None), (F_CAS_264, None)]),
        ("07", "SCREENSHOTS FORENSES DE LOS «DOS CUADERNOS», ARCHIVOS EN 0 BYTES Y ESCRITO ADVERSO SIN FIRMA DE LA ACTORA",
         "Acredita 5 archivos defensivos en 0 bytes, memorial de 18/11 sin firma de Marcela Vargas y salto ficticio a fs. 1829-1840.",
         [(F_SHOT_VOLCADO_PNG, None), (F_TARRAGA_P2_JPG, None), (F_CARGO_18316833_JPG, None), (F_DEC_24_09_PDF, None)]),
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
                "title": "I. APERSONAMIENTO, PRINCIPIO DE INFORMALISMO Y COMPETENCIA DEL TRIBUNAL DISCIPLINARIO",
                "items": [
                    ("p", APERSONAMIENTO_COMUN),
                    ("p", BLOQUE_INFORMALISMO),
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
                        "y <b>sorteada a Vocal Relator el 20 de noviembre de 2026 a hrs. 11:55:19</b> (Prueba 06), habiendo "
                        "ingresado además en segunda instancia el <b>24 de noviembre de 2026 a hrs. 16:18:18</b> el Dossier "
                        "Espejo de noventa y siete (97) anexos bajo <b>Cargo SIREJ N° 18597483 (CMSR0 F:4 D:97)</b> (Prueba 04). "
                        "Asimismo, el Auto de Vista N° 157/2026 previo (Prueba 05) confirma que en esa instancia anterior solo se trató el decreto de "
                        "01/07/2026 respecto a fs. 973-975, sin juzgar el apremio ni la nulidad societaria pendientes. Pese a ello, "
                        "el 27/11/2026 a hrs. 12:48:02 emitió primero un Decreto con «JUZGADO» y «NUREJ» en blanco y luego suscribió "
                        "fuera de SIREJ el Auto en blanco ordenando el allanamiento domiciliario.",
                    ),
                ],
            },
            {
                "title": "III. FUNDAMENTACIÓN CONSTITUCIONAL Y SUBSUNCIÓN TÍPICA EXHAUSTIVA EN EL ARTÍCULO 188.I NUM. 12 LEY N° 025",
                "items": FUNDAMENTACION_D2,
            },
            {
                "title": "IV. SÍNTESIS GRÁFICA Y SCREENSHOTS EN ESCALA DE GRISES (DETALLE EN PRUEBAS 01 A 07)",
                "items": [
                    (
                        "pair",
                        (
                            imgs["auto27"],
                            "Prueba 02: Auto en blanco (s/n) de 27/11/2026 ordenando Mandamiento de Apremio, allanamiento en Calle Colón N° 2056 y días inhábiles.",
                            imgs["cargo18551905"],
                            "Prueba 03: Cargo SIREJ N° 18551905 (13/11/2026 11:40:05, F:12 D:31) con Reposición/Apelación pendiente bajo Art. 254.III CPC.",
                            "MUESTRA VISUAL 01 — ORDEN DE ALLANAMIENTO DE 27/11/2026 CON RECURSO PENDIENTE DESDE EL 13/11/2026",
                        ),
                    ),
                    (
                        "pair",
                        (
                            imgs["cargo18597483"],
                            "Prueba 04: Boleta Cargo SIREJ N° 18597483 (24/11/2026 16:18:18, F:4 D:97) acreditando Dossier de 97 fojas ya radicado en alzada.",
                            imgs["dec27_1248"],
                            "Prueba 06: Decreto 27/11/2026 12:48:02 con JUZGADO y NUREJ en blanco previo al Auto de allanamiento oculto fuera de SIREJ.",
                            "MUESTRA VISUAL 02 — PREVENCIÓN EN ALZADA (24/11 D:97) VS. DECRETO EN BLANCO DEL 27/11/2026",
                        ),
                    ),
                    (
                        "pair",
                        (
                            imgs["tarragap2"],
                            "Prueba 07A: Memorial adverso de 18/11/2026 sin firma de Marcela Vargas con el que se impulsó el allanamiento.",
                            imgs["shot_volcado"],
                            "Prueba 07B: Screenshot forense probando 5 archivos defensivos en 0 bytes y ocultamiento de recursos suspensivos.",
                            "MUESTRA VISUAL 03 — MEMORIAL ADVERSO SIN FIRMA DE LA ACTORA Y OCULTAMIENTO DE RECURSOS EN SIREJ",
                        ),
                    ),
                ],
            },
            {
                "title": "V. MATRIZ HEXAGONAL (ACUERDO N° 020/2018) Y SUBSUNCIÓN EN EL ARTÍCULO 188.I NUM. 12 LEY N° 025",
                "items": [
                    (
                        "matrix",
                        [
                            ("QUÉ (Hecho exacto)", "Dictar resolución coercitiva (Auto sin número de 27/11/2026) ordenando apremio, allanamiento de domicilio en dirección inexistente Calle Colón N° 2056 y habilitación de días inhábiles cuando la competencia ejecutoria estaba suspendida."),
                            ("CÓMO (Modalidad)", "Emitiendo Decreto 27/11 12:48 sin Juzgado ni registro y Auto en blanco ausente en ACTUADOS SIREJ sobre escrito sin firma de la actora, ignorando el Cargo 18551905 de 13/11/2026 sin resolver (Art. 254.III CPC) y la alzada radicada (18/11), sorteada (20/11) y con Dossier D:97 (24/11)."),
                            ("CUÁNDO (Fechas exactas)", "27 de noviembre de 2026 (Decreto 12:48 y Auto de allanamiento), existiendo recurso suspensivo pendiente desde el 13/11/2026 (hrs. 11:40) y radicatoria/sorteo en alzada de 18/11, 20/11 y 24/11/2026."),
                            ("DÓNDE (Lugar)", "Juzgado de Partido Cuarto de Trabajo y Seguridad Social de Sucre, Tribunal Departamental de Justicia de Chuquisaca (usuaria OVG00)."),
                            ("POR QUÉ (Nexo)", "Porque el Art. 254.III CPC suspende ope legis la resolución recurrida y el Art. 122 CPE nulifica actos dictados con competencia suspendida, vulnerando además los Arts. 23.I y 25.I CPE y la Cosa Juzgada del Auto de Vista Firme N° 131/2026 (Art. 195 C.Com.)."),
                            ("ÚNICO NUMERAL TAXATIVO", "Artículo 188 Parágrafo I numeral 12 de la Ley N° 025 (Falta Gravísima: actuar cuando la competencia hubiere sido suspendida o la hubiere perdido), sancionable con Destitución (Art. 208.III) y Suspensión Provisional Inmediata (Art. 197.II)."),
                        ],
                    ),
                ],
            },
        ],
        "petitorio_title": "VI. PETITORIO DISCIPLINARIO CONCRETO",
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
            "<b>OTROSÍ 3° (DETALLE NUMERADO DE LAS 7 PRUEBAS DOCUMENTALES Y SCREENSHOTS ADJUNTOS Y DOMICILIO).-</b> Adjunto "
            "al presente memorial las siete (7) pruebas documentales ordenadas e identificadas: <b>Prueba 01:</b> Certificado "
            "SEPREC N° 1176350/2026 (QR: GX5X12Y891), Poder N° 224/2026 y Auto de Vista Firme N° 131/2026 (02/09/2026); "
            "<b>Prueba 02:</b> Auto s/n de 27/11/2026 (orden de allanamiento en Calle Colón N° 2056); <b>Prueba 03:</b> Cargo "
            "SIREJ N° 18551905 y Memorial de 13/11/2026 (págs. 1 a 12, recurso pendiente bajo Art. 254.III CPC); <b>Prueba 04:</b> "
            "Auto de concesión 10/11/2026, Cargo 18545685, radicatoria 18/11/2026 y Cargo 18597483 (24/11/2026 F:4 D:97); "
            "<b>Prueba 05:</b> Auto N° 491/2026 (20/07/2026), Auto s/n de 26/10/2026 y Auto de Vista N° 157/2026; <b>Prueba 06:</b> "
            "Actuados SIREJ 27/11/2026 (sorteo 20/11), Decreto 27/11 12:48 en blanco y Boletas 133 y 134; y <b>Prueba 07:</b> "
            "Screenshot forense de 5 archivos en 0 bytes, memorial adverso sin firma de Marcela Vargas, Boleta 18316833 y Decreto "
            "24/09 (fs. 1829-1840). Domicilio en Calle Colón N° 526, P.B., Of. N° 1; Buzón SIREJ RPA N° 5571820JCSG; C.I. 1115682 CH.; WhatsApp +591 69674560."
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
        ("07", "SCREENSHOTS DE LOS «DOS CUADERNOS», AUTOS CON NOMBRE AJENO/FECHA FUTURA Y SALTO FS. 1829-1840",
         "Prueba 12 memoriales adversos sin firma de parte vs. recursos omitidos, Auto 16/06 Fernanda Salzar, Auto futuro 18->21/09 y Decreto 24/09.",
         [(F_SHOT_VOLCADO_PNG, None), (F_AUTO_16_06_PDF, [1, 5]), (F_AUTO_18_09_PDF, None), (F_DEC_24_09_PDF, None), (F_DEC_27_1248_PDF, None)]),
    ]
    d3 = {
        "slug": "03_JUEZA_J4_TRABAJO_ASIMETRIA_187_14",
        "filename": "ENVIAR_AL_CONSEJO_MAGISTRATURA_SUCRE__03_JUEZA_J4_TRABAJO__ASIMETRIA_ART_187_14_CON_PRUEBAS_A4",
        "cintilla_p2": "DENUNCIA DISCIPLINARIA AUTÓNOMA N° 03 — ART. 187 NUM. 14 LEY N° 025 (ASIMETRÍA Y DOS CUADERNOS — JUEZA J4)",
        "pruebas_header": "ÍNDICE FORENSE DE PRUEBAS DOCUMENTALES — DENUNCIA 03 (JUEZA 4ª DEL TRABAJO — ART. 187 NUM. 14 LEY N° 025)",
        "denunciada_label": "DENUNCIADA ÚNICA (INTUITU PERSONAE): Dra. Olga Valda Guzmán — Jueza 4ª del Trabajo y Seguridad Social de Sucre (OVG00)",
        "tipo_label": "Falta Grave — Artículo 187 numeral 14 Ley N° 025 (en concurrencia fáctica con Art. 187 nums. 2 y 9 y Art. 186 nums. 6 y 7)",
        "destinatario": "SEÑOR(A) JUEZ(A) DISCIPLINARIO(A) DEL CONSEJO DE LA MAGISTRATURA DE CHUQUISACA (EN TURNO — VÍA PLATAFORMA)",
        "ref_box": (
            "<b>DENUNCIANTE:</b> Ignacio Pastor Tapia Vargas (Por sí solo y por derecho propio — C.I. 1115682 CH.)<br/>"
            "<b>DENUNCIADA ÚNICA (INTUITU PERSONAE):</b> Dra. Olga Valda Guzmán — Jueza de Partido Cuarto de Trabajo y Seguridad Social de Sucre (Usuaria SIREJ: <b>OVG00</b>)<br/>"
            "<b>ÚNICO TIPO DISCIPLINARIO:</b> <b>Falta Grave — Artículo 187 numeral 14 de la Ley N° 025</b> (Principio de Informalismo Art. 7.VII Acuerdo N° 020/2018)"
        ),
        "suma": (
            "<b>SUMA.- AL AMPARO DEL PRINCIPIO DE INFORMALISMO (ART. 7.VII ACUERDO N° 020/2018), FORMULA Y COMPLEMENTA DENUNCIA "
            "DISCIPLINARIA AUTÓNOMA POR FALTA GRAVE CONTRA LA JUEZA CUARTA DEL TRABAJO DE SUCRE TIPIFICADA EN EL ARTÍCULO 187 "
            "NUMERAL 14 DE LA LEY N° 025 (CON CONCURRENCIA FÁCTICA DE LOS ARTÍCULOS 187 NUMERALES 2 Y 9 Y 186 NUMERALES 6 Y 7: "
            "ASIMETRÍA PROCESAL EXTREMA Y MANEJO DE «DOS CUADERNOS» — IMPULSO DE 12 MEMORIALES ADVERSOS SIN FIRMA DE MARCELA "
            "VARGAS HASTA EL ALLANAMIENTO DE 27/11/2026 FRENTE A RECURSOS Y OPOSICIONES DE LA DEFENSA JAMÁS CITADOS NI RESUELTOS "
            "[CARGOS 17662089, 18311141, 18449421, 18545685, 18551905 Y 10B], SALTO FICTICIO A FS. 1829-1840 NEGANDO ANEXOS QR "
            "ESCANEADOS Y DIEZ AUTOS EN BLANCO SIN PROCESAR A SECRETARÍA); ACOMPAÑA SIETE (7) PRUEBAS Y SCREENSHOTS; SOLICITA "
            "SUSPENSIÓN (ART. 208.II), AUDITORÍA DE LOGS Y REMISIÓN DE OFICIO (ART. 188.II LEY 025).</b>"
        ),
        "sections": [
            {
                "title": "I. APERSONAMIENTO, PRINCIPIO DE INFORMALISMO Y AUTONOMÍA DE LA DENUNCIA",
                "items": [
                    ("p", APERSONAMIENTO_COMUN),
                    ("p", BLOQUE_INFORMALISMO),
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
                    (
                        "p",
                        "<b>3. Auditoría de los «Dos Cuadernos» en SIREJ Web (303 PDFs): doce (12) escritos adversos sin firma de "
                        "Marcela Vargas tramitados al 100% vs. apelaciones y oposiciones de la defensa jamás citadas ni resueltas "
                        "(Prueba 07):</b> El examen integral de los 303 archivos de SIREJ Web demuestra que los <b>doce (12) "
                        "memoriales de impulso de los abogados Edwin Tárraga y Humberto Cueto en 2026</b> (Cargos 17319971 a "
                        "18567312) <b>carecen en su totalidad de la firma de la demandante Marcela Ivonne Vargas Vargas</b> sin "
                        "exhibir poder notariado especial (Arts. 35, 38 y 42 CPC), pese a lo cual fueron proveídos y ejecutados "
                        "con celeridad absoluta. En cambio, respecto a la defensa: (a) la <b>Apelación Fundamentada de 07/05/2026 "
                        "(Cargo 17662089)</b> contra la planilla de Bs. 111.426,31 <b>jamás fue concedida ni mencionada</b> en el "
                        "Auto de 22/05/2026; (b) la <b>Oposición ejecutiva de 17/09/2026 (Cargo 18311141)</b> jamás fue resuelta; "
                        "(c) en el <b>Decreto de 24/09/2026</b> se consignaron fojas inexistentes (<i>«fs. 1829, 1830-1833 y "
                        "1835-1840»</i>, regresando en octubre a fs. 1353) afirmando inexactamente que <i>«no se adjunta ninguna "
                        "documentación»</i> pese a obrar escaneados los certificados SEPREC QR (Cargo 18334605, 6 págs.) y el "
                        "Testimonio N° 224/2026 (Cargo 18383489, 19 págs.); y (d) la Jueza suscribió <b>diez (10) Autos con "
                        "numeración en blanco</b> —incluyendo el Auto de 16/06/2026 con carátula ajena <i>«FERNANDA SALZAR SERRANO»</i>, "
                        "autos subidos con fecha futura (18->21/09 y 14->16/10) y el Decreto de 27/11/2026 12:48:02 sin Juzgado ni "
                        "registro— sin promover acción disciplinaria contra Secretaría (Art. 187 num. 2 Ley N° 025).",
                    ),
                ],
            },
            {
                "title": "III. FUNDAMENTACIÓN CONSTITUCIONAL Y SUBSUNCIÓN TÍPICA EXHAUSTIVA EN EL ARTÍCULO 187 NUM. 14 LEY N° 025",
                "items": FUNDAMENTACION_D3,
            },
            {
                "title": "IV. SÍNTESIS GRÁFICA Y SCREENSHOTS EN ESCALA DE GRISES (DETALLE EN PRUEBAS 01 A 07)",
                "items": [
                    (
                        "pair",
                        (
                            imgs["tarragap2"],
                            "Prueba 02: Página 2 del memorial de 18/11/2026 SIN firma de Marcela Vargas (acelerado sin observación hasta allanamiento 27/11).",
                            imgs["act377"],
                            "Prueba 04: Decreto 13/11/2026 rechazando documental de Cargo 18545685 y omitiendo resolver las observaciones de rectificación.",
                            "MUESTRA VISUAL 01 — DOBLE ESTÁNDAR: IMPULSO SIN FIRMA DE PARTE VS. BLOQUEO DE RECURSOS",
                        ),
                    ),
                    (
                        "pair",
                        (
                            imgs["auto16_06"],
                            "Prueba 07A: Auto en blanco 16/06/2026 emitido con carátula de proceso ajeno («FERNANDA SALZAR SERRANO»).",
                            imgs["dec24_09"],
                            "Prueba 07B: Decreto 24/09/2026 con salto anómalo a «fs. 1829, 1830-1833 y 1835-1840» negando anexos QR escaneados.",
                            "MUESTRA VISUAL 02 — «DOS CUADERNOS»: ENCABEZADO AJENO Y SALTO FICTICIO DE FOJAS EN SIREJ",
                        ),
                    ),
                    (
                        "pair",
                        (
                            imgs["shot_volcado"],
                            "Prueba 07C: Screenshot forense de 303 PDFs probando 100% de 12 memoriales adversos íntegros vs. 5 archivos defensivos en 0 bytes.",
                            imgs["dec27_1248"],
                            "Prueba 07D: Decreto oficial SIREJ de 27/11/2026 hrs. 12:48:02 emitido con JUZGADO y registro en blanco.",
                            "MUESTRA VISUAL 03 — ASIMETRÍA INFORMÁTICA DEL 100% VS. 0 BYTES Y DECRETO EN BLANCO DE 27/11/2026",
                        ),
                    ),
                ],
            },
            {
                "title": "V. MATRIZ HEXAGONAL (ACUERDO N° 020/2018) Y SUBSUNCIÓN EN EL ARTÍCULO 187 NUM. 14 LEY N° 025",
                "items": [
                    (
                        "matrix",
                        [
                            ("QUÉ (Hecho exacto)", "Omitir y retardar indebidamente la tramitación y resolución de apelaciones, oposiciones y reposiciones de la defensa (Cargos 17662089, 18311141, 18545685, 18551905 y 10B), otorgando trámite preferente a 12 memoriales adversos sin firma de Marcela Vargas."),
                            ("CÓMO (Modalidad)", "Silenciando la apelación 17662089 y oposición 18311141; invocando fojas ficticias fs. 1829-1840 el 24/09/2026 para negar QR escaneados; manteniendo sin auto por 14 días el Cargo 18551905; y suscribiendo 10 Autos en blanco sin procesar a Secretaría."),
                            ("CUÁNDO (Fechas exactas)", "Gestión 2026 y en especial entre mayo y el 27 de noviembre de 2026 (07/05 Cargo 17662089; 17/09 Cargo 18311141; 24/09 salto fs. 1829; 12-13/11 Cargos 18545685 y 18551905; 18-27/11 impulso sin firma de parte y Decreto 12:48 en blanco)."),
                            ("DÓNDE (Lugar)", "Juzgado de Partido Cuarto del Trabajo y Seguridad Social de Sucre, TDJ Chuquisaca (usuaria OVG00)."),
                            ("POR QUÉ (Nexo)", "Porque los «Dos Cuadernos» asimétricos —celeridad total sin firma de parte para la actora y retardo/0 bytes/silencio para los recursos de la defensa— violan la igualdad procesal (Art. 119.I CPE) y configuran retardo e incumplimiento de tramitación."),
                            ("SUBSUNCIÓN DISCIPLINARIA", "Artículo 187 numeral 14 de la Ley N° 025 (en concurrencia fáctica con Art. 187 nums. 2 y 9 y Art. 186 nums. 6 y 7 Ley N° 025), bajo Principio de Informalismo (Art. 7.VII Acuerdo N° 020/2018), sancionable con Suspensión (Art. 208.II)."),
                        ],
                    ),
                ],
            },
        ],
        "petitorio_title": "VI. PETITORIO DISCIPLINARIO CONCRETO",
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
            "<b>OTROSÍ 3° (DETALLE NUMERADO DE LAS 7 PRUEBAS DOCUMENTALES Y SCREENSHOTS ADJUNTOS Y DOMICILIO).-</b> Adjunto "
            "las siete (7) pruebas documentales: <b>Pruebas 01 a 06:</b> SEPREC QR, Memorial sin firma 18567312 + Auto 27/11, "
            "Cargos 18449421 y 18489943, Cargo 18545685 + Decreto 13/11 + Fs. 131, Cargo 18551905 + Boleta 129, y Envío 10B + "
            "Documentos Externos; y <b>Prueba 07:</b> Screenshot forense del volcado de 303 PDFs SIREJ Web, Auto en blanco "
            "16/06/2026 («Fernanda Salzar»), Auto futuro 18->21/09/2026, Decreto 24/09/2026 (fs. 1829-1840) y Decreto 27/11 "
            "12:48 en blanco. Domicilio: Calle Colón N° 526, P.B., Of. 1; Buzón SIREJ RPA N° 5571820JCSG; C.I. 1115682 CH.; WhatsApp +591 69674560."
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
        Paragraph(OTROSI_4_COMUNICACION, ST_B),
        Paragraph("Será Justicia.<br/>Sucre, 28 de noviembre de 2026.", ST_B),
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
        "shot_volcado": to_gray_png(F_SHOT_VOLCADO_PNG, "09_shot_volcado", max_w=1450),
        "dec27_1248": render_pdf_gray_png(F_DEC_27_1248_PDF, 1, "10_dec27_1248", scale=2.0),
        "cargo18597483": to_gray_png(F_CARGO_18597483_JPG, "11_cargo18597483", max_w=1400),
        "auto16_06": render_pdf_gray_png(F_AUTO_16_06_PDF, 1, "12_auto16_06", scale=2.0),
        "dec24_09": render_pdf_gray_png(F_DEC_24_09_PDF, 1, "13_dec24_09", scale=2.0),
    }
    for k, p in imgs.items():
        with Image.open(p) as im:
            assert im.mode == "L", f"Muestra {k} no está en escala de grises: {im.mode}"

    MASTER_SEND_DIR = ROJA_DIR / "00_LISTOS_PARA_MANDAR_MARCELA_10110331_PDF_Y_WORD"
    SEND_PDF_DIR = MASTER_SEND_DIR / "01_PDF_FIRMADOS_CON_PRUEBAS_PARA_MANDAR"
    SEND_DOCX_DIR = MASTER_SEND_DIR / "02_WORD_DOCX_FIRMADOS_CON_PRUEBAS"
    SEND_PDF_DIR.mkdir(parents=True, exist_ok=True)
    SEND_DOCX_DIR.mkdir(parents=True, exist_ok=True)
    for old_m in list(SEND_PDF_DIR.glob("0[123]_*")) + list(SEND_DOCX_DIR.glob("0[123]_*")):
        if old_m.is_file():
            old_m.unlink()

    nombres_claros = [
        "01_MANDAR_A_MAGISTRATURA__DENUNCIA_01_SECRETARIA_J4_CARLA_RAMIREZ_ART_187_16_FIRMADO_CON_PRUEBAS",
        "02_MANDAR_A_MAGISTRATURA__DENUNCIA_02_JUEZA_J4_OLGA_VALDA_DESTITUCION_ART_188_I_12_FIRMADO_CON_PRUEBAS",
        "03_MANDAR_A_MAGISTRATURA__DENUNCIA_03_JUEZA_J4_OLGA_VALDA_ASIMETRIA_ART_187_14_FIRMADO_CON_PRUEBAS",
    ]

    specs = build_specs(imgs)
    for idx_s, spec in enumerate(specs, start=1):
        fname = spec["filename"]
        base_claro = nombres_claros[idx_s - 1]
        # 1. Solo memorial PDF + Word COMPLETO CON FIRMAS Y PRUEBAS INTEGRADAS
        mem_signed_bytes = build_memorial_pdf_bytes(render_story(spec, sig_t, sig_a), fname, spec["cintilla_p2"])
        p_mem_only = OUT_MEM_DOCX / f"{fname}__SOLO_MEMORIAL.pdf"
        p_mem_only.write_bytes(mem_signed_bytes)

        p_docx_full = SEND_DOCX_DIR / f"{base_claro}.docx"
        build_docx_file(spec, p_docx_full, sig_t, sig_a)
        shutil.copy2(p_docx_full, OUT_MEM_DOCX / f"{fname}__CON_FIRMA_Y_PRUEBAS.docx")

        # 2. Paquete A4 CON FIRMA GRÁFICA NÍTIDA + HUELLA + SELLO DE ABOGADO Y TODAS LAS PRUEBAS (< 9.0 MB)
        virt_bytes, n_total, n_anex = assemble_integrated_pdf(
            mem_signed_bytes, spec, scale=1.45, jpeg_q=58, max_px=1450
        )
        if len(virt_bytes) / (1024 * 1024) >= 8.9:
            virt_bytes, n_total, n_anex = assemble_integrated_pdf(
                mem_signed_bytes, spec, scale=1.24, jpeg_q=48, max_px=1260
            )
        if len(virt_bytes) / (1024 * 1024) >= 8.9:
            virt_bytes, n_total, n_anex = assemble_integrated_pdf(
                mem_signed_bytes, spec, scale=1.08, jpeg_q=40, max_px=1140
            )

        p_roja = ROJA_DIR / f"{fname}.pdf"
        p_out = OUT_DIR / f"{fname}.pdf"
        p_virt = OUT_VIRT_9MB / f"{fname}__FIRMADO_VIRTUAL.pdf"
        p_send_pdf = SEND_PDF_DIR / f"{base_claro}.pdf"

        for dst_p in (p_roja, p_out, p_virt, p_send_pdf):
            dst_p.write_bytes(virt_bytes)

        verify_spec_and_outputs(spec, p_mem_only, p_roja, p_virt)

        n_mem = len(PdfReader(io.BytesIO(mem_signed_bytes)).pages)
        print(
            f"[OK PDF+DOCX FIRMADO] {base_claro} -> memorial={n_mem}p + índice + separadores + {n_anex} fojas = {n_total}p A4 "
            f"| PDF: {p_send_pdf.stat().st_size/1024/1024:.2f} MB | DOCX: {p_docx_full.stat().st_size/1024/1024:.2f} MB"
        )

    shutil.rmtree(TMP_DIR, ignore_errors=True)


if __name__ == "__main__":
    main()
