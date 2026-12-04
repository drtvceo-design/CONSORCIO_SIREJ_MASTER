#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
construir_4_denuncias_magistratura_separadas_por_delito.py

Genera las 4 DENUNCIAS DISCIPLINARIAS AUTÓNOMAS Y SEPARADAS (intuitu personae,
1 funcionario + 1 único numeral taxativo de la Ley N° 025 por denuncia) ante el
Consejo de la Magistratura de Chuquisaca (Sucre, Bolivia), originadas en las
irregularidades verificadas en la Causa Social N° 30/21:

  1. DENUNCIA 01 -> JUEZ(A) DISCIPLINARIO(A) — Abg. Carla A. Ramírez Sánchez
     (Secretaria Juzgado 4° del Trabajo, usuaria SIREJ RCC00)
     Tipo único: Art. 187 numeral 16 Ley N° 025 (Falta Grave).
     Objeto: Mutilación del testimonio de alzada (~285 fojas: >415 fs. -> Fs. 131),
     entrega prematura (<24h) de Mandamiento N° 32/2026, negativa de certificación y
     mutilación/desincronización sistemática del SIREJ en noviembre 2026.

  2. DENUNCIA 02 -> TRIBUNAL DISCIPLINARIO — Dra. Olga Valda Guzmán
     (Jueza de Partido 4° del Trabajo, usuaria SIREJ OVG00)
     Tipo único: Art. 188 Parágrafo I numeral 12 Ley N° 025 (Falta Gravísima /
     Destitución Art. 208.III + Suspensión Provisional Art. 197.II).
     Objeto: Dictar Auto en blanco (s/n) de 27/11/2026 (orden de allanamiento en
     Calle Colón N° 2056 y días inhábiles, oculto en SIREJ) actuando con competencia
     suspendida por Art. 254.III CPC (Cargo 18551905 de 13/11) y con Testimonio
     ya radicado/sorteado en Sala Social 1ª (18 y 20/11/2026).

  3. DENUNCIA 03 -> JUEZ(A) DISCIPLINARIO(A) — Dra. Olga Valda Guzmán
     (Jueza de Partido 4° del Trabajo, usuaria SIREJ OVG00)
     Tipo único: Art. 187 numeral 14 Ley N° 025 (Falta Grave / Art. 208.II).
     Objeto: Asimetría procesal extrema y obstrucción reiterada de la defensa
     (acelerar memorial sin firma de la actora de 18/11 hasta allanamiento 27/11
     mientras retarda/omite Cargos 18545685 de 12/11, 18551905 de 13/11, dicta
     decreto oculto 18/11 sin asiento en ACTUADOS y excluye SIREJ-WEB 10B).

  4. DENUNCIA 04 -> JUEZ(A) DISCIPLINARIO(A) — Lic. María Isabel Ruiz Hassenteufel
     (Vocal de la Sala Social y Administrativa 1ª, usuaria SIREJ RHMI1)
     Tipo único: Art. 187 numeral 9 Ley N° 025 (Falta Grave / Art. 208.II).
     Objeto: Demora dolosa/negligente confesada de 63 días calendario para proveer
     memorial de mero trámite (21/09/2026 14:45 -> 23/11/2026 14:30 en ACT_394) y
     ocultamiento de 70 días fuera de SIREJ del Auto de Vista N° 157/2026 de
     11/09/2026 (comunicado informalmente por WhatsApp el 20/11/2026 08:27).

Reglas estrictas aplicadas:
- Formato PDF A4 (210 x 297 mm), estricto blanco, negro y escala de grises.
- Página 1: 5,0 cm de margen superior libre para cargo Plataforma/SIREJ; Páginas 2+:
  4,6 cm margen superior; 3,0 cm márgenes laterales e inferior; numeración simple
  centrada al pie; cuerpo 12,5 pt justificado.
- Regla anti-rebote en Plataforma Sucre: CERO mención del código '10110331' en
  nombres de archivo, encabezado, SUMA, subtítulos ni PETITORIO (solo una única
  mención discreta en antecedentes narrativos).
- Generación paralela de PDFs limpios para firma física en Carpeta Roja y carpeta
  de respaldo + archivos .docx editables.
"""

from __future__ import annotations

import io
from pathlib import Path
from typing import Callable

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm as DocxCm, Pt as DocxPt, RGBColor
import pypdfium2 as pdfium
from PIL import Image, ImageOps
from pypdf import PdfReader
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (
    BaseDocTemplate,
    Frame,
    HRFlowable,
    Image as RLImage,
    KeepTogether,
    NextPageTemplate,
    PageBreak,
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
CAP_DIR = EXP_DIR / "CAPTURAS_CONGELADAS_27_NOV_2026_NOCHE_SHA256"
DOSSIER_DIR = EXP_DIR / "DOSSIER_PRUEBAS_MAGISTRATURA_MANIPULACION_SIREJ_Y_PRUEBAS_NO_SUBIDAS"
ANEX_DIR = BASE_MASTER / "00_ANEXOS_QR" / "10110331"
AV_157_PDF = (
    BASE_MASTER
    / "04_EXPEDIENTES_ACTUALIZADOS"
    / "02_LABORAL_CNS"
    / "00_AUTOS_DE_VISTA_SALA_SOCIAL_2026"
    / "01_PDFS_ORIGINALES"
    / "03__AV_157_2026_CCF_002485__11_SEP_2026__NUREJ_10110331_MARCELA_VARGAS.pdf"
)

ROJA_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
OUT_DIR = BASE_MASTER / "07_PAQUETES_MAGISTRATURA_SEPARADOS_30_21_27_NOV_2026"
TMP_DIR = OUT_DIR / "_tmp_gray_plates"

# Archivos de evidencia verificados en disco
EV_ACT_370 = ACTS_DIR / "ACT_370_10-11-2026_18_56_21_AUTO_-__Sirej-AUTO_-_10-11-2026_18_56_21.pdf"
EV_ACT_377 = ACTS_DIR / "ACT_377_13-11-2026_16_55_36_DECRETO_-__Sirej-DECRETO_-_13-11-2026_16_55_36.pdf"
EV_ACT_386 = ACTS_DIR / "ACT_386_18-11-2026_09_20_28_DECRETO_-__Sirej-DECRETO_-_18-11-2026_09_20_28.pdf"
EV_ACT_394 = ACTS_DIR / "ACT_394_23-11-2026_19_48_48_DECRETO_-__Sirej-DECRETO_-_23-11-2026_19_48_48.pdf"
EV_CAS_258 = MAPEO_DIR / "CAS_258_19-11-2026_18_18_57_NOTIFICACION_A_PARTES__notificacion-10110331-129.pdf"
EV_DOC_EXT_PNG = CAP_DIR / "04_10110331_DOCUMENTOS_EXTERNOS.png"
EV_AUTO_27_NOV_JPG = ANEX_DIR / "04_AUTO_EN_BLANCO_27_NOV_2026_ORDENA_ALLANAMIENTO_EN_CALLE_COLON_2056_Y_DIAS_INHABILES.jpg"
EV_TARRAGA_P2_JPG = ANEX_DIR / "03_MEMORIAL_TARRAGA_Y_CUETO_PAG2_SIN_FIRMA_DE_MARCELA_VARGAS_RECIBIDO_18_NOV_2026.jpg"
EV_CARGO_18545685_JPG = (
    DOSSIER_DIR
    / "05_CARGOS_SIREJ_Y_SELLOS_FOTOGRAFICOS"
    / "SELLO_CARGO_SIREJ_18545685_12_NOV_2026_11H13_F1_D0_CUMPLIMIENTO_RECAUDOS_1RA_APELACION.jpg"
)
EV_CARGO_18551905_JPG = (
    DOSSIER_DIR
    / "05_CARGOS_SIREJ_Y_SELLOS_FOTOGRAFICOS"
    / "SELLO_CARGO_SIREJ_18551905_13_NOV_2026_11H40_F12_D31_2DA_APELACION_PENDIENTE_CONCESION.jpg"
)
EV_WA_AV157_JPG = (
    DOSSIER_DIR
    / "06_FOTOS_WHATSAPP_Y_AUTOS_EN_BLANCO"
    / "CAPTURA_WHATSAPP_20_NOV_2026_08H27_CCF_002485_TESTIMONIO_44_2026.jpg"
)

# ---------------------------------------------------------------------------
# Estilos ReportLab A4 estrictos B/N y Escala de Grises
# ---------------------------------------------------------------------------
_BASE = getSampleStyleSheet()
FONT_REG = "Times-Roman"
FONT_BOLD = "Times-Bold"
FONT_ITAL = "Times-Italic"

ST_CINTILLA = ParagraphStyle(
    "cintilla",
    parent=_BASE["Normal"],
    fontName=FONT_BOLD,
    fontSize=9.5,
    leading=12,
    alignment=TA_CENTER,
    textColor=colors.black,
)
ST_DEST = ParagraphStyle(
    "dest",
    parent=_BASE["Normal"],
    fontName=FONT_BOLD,
    fontSize=12.5,
    leading=16,
    alignment=TA_LEFT,
    textColor=colors.black,
    spaceAfter=6,
)
ST_META = ParagraphStyle(
    "meta",
    parent=_BASE["Normal"],
    fontName=FONT_BOLD,
    fontSize=10.5,
    leading=14,
    alignment=TA_LEFT,
    textColor=colors.black,
)
ST_SUMA = ParagraphStyle(
    "suma",
    parent=_BASE["Normal"],
    fontName=FONT_BOLD,
    fontSize=12.0,
    leading=15.5,
    alignment=TA_JUSTIFY,
    textColor=colors.black,
)
ST_H = ParagraphStyle(
    "heading",
    parent=_BASE["Normal"],
    fontName=FONT_BOLD,
    fontSize=12.2,
    leading=15.5,
    alignment=TA_LEFT,
    textColor=colors.black,
)
ST_B = ParagraphStyle(
    "body",
    parent=_BASE["Normal"],
    fontName=FONT_REG,
    fontSize=12.5,
    leading=16.5,
    alignment=TA_JUSTIFY,
    textColor=colors.black,
    spaceAfter=7,
)
ST_Q = ParagraphStyle(
    "quote",
    parent=_BASE["Normal"],
    fontName=FONT_ITAL,
    fontSize=11.5,
    leading=15.0,
    alignment=TA_JUSTIFY,
    leftIndent=14,
    rightIndent=10,
    textColor=colors.black,
    spaceAfter=7,
)
ST_CAP = ParagraphStyle(
    "caption",
    parent=_BASE["Normal"],
    fontName=FONT_BOLD,
    fontSize=9.5,
    leading=12.0,
    alignment=TA_CENTER,
    textColor=colors.black,
    spaceBefore=3,
    spaceAfter=6,
)
ST_CELL_H = ParagraphStyle(
    "cell_h",
    parent=_BASE["Normal"],
    fontName=FONT_BOLD,
    fontSize=10.5,
    leading=13.0,
    alignment=TA_LEFT,
    textColor=colors.black,
)
ST_CELL = ParagraphStyle(
    "cell",
    parent=_BASE["Normal"],
    fontName=FONT_REG,
    fontSize=10.5,
    leading=13.5,
    alignment=TA_JUSTIFY,
    textColor=colors.black,
)
ST_SIG = ParagraphStyle(
    "sig",
    parent=_BASE["Normal"],
    fontName=FONT_BOLD,
    fontSize=10.5,
    leading=13.5,
    alignment=TA_CENTER,
    textColor=colors.black,
)


# ---------------------------------------------------------------------------
# Conversores estrictos a Escala de Grises ('L') para pruebas embebidas
# ---------------------------------------------------------------------------
def to_gray_png(src_path: Path, out_name: str, max_w: int = 1400) -> Path:
    """Convierte cualquier imagen a PNG 100% escala de grises de alto contraste."""
    TMP_DIR.mkdir(parents=True, exist_ok=True)
    out = TMP_DIR / f"{out_name}.png"
    im = Image.open(src_path)
    im = ImageOps.exif_transpose(im).convert("L")
    im = ImageOps.autocontrast(im, cutoff=1)
    if im.width > max_w:
        ratio = max_w / float(im.width)
        im = im.resize((max_w, int(im.height * ratio)), Image.Resampling.LANCZOS)
    im.save(out, format="PNG", optimize=True)
    return out


def render_pdf_gray_png(
    pdf_path: Path, page_1idx: int, out_name: str, scale: float = 2.0, crop_box=None
) -> Path:
    """Renderiza una página de PDF a PNG en escala de grises ('L') puro."""
    TMP_DIR.mkdir(parents=True, exist_ok=True)
    out = TMP_DIR / f"{out_name}.png"
    doc = pdfium.PdfDocument(str(pdf_path))
    idx = max(0, min(len(doc) - 1, page_1idx - 1))
    pil_im = doc[idx].render(scale=scale).to_pil()
    doc.close()
    if crop_box:
        w, h = pil_im.size
        pil_im = pil_im.crop(
            (int(w * crop_box[0]), int(h * crop_box[1]), int(w * crop_box[2]), int(h * crop_box[3]))
        )
    pil_im = pil_im.convert("L")
    pil_im = ImageOps.autocontrast(pil_im, cutoff=1)
    pil_im.save(out, format="PNG", optimize=True)
    return out


def rl_fit_image(img_path: Path, max_w: float, max_h: float) -> RLImage:
    with Image.open(img_path) as im:
        w, h = im.size
    ratio = min(max_w / float(w), max_h / float(h))
    return RLImage(str(img_path), width=w * ratio, height=h * ratio)


def make_gray_pair_plate(
    img1: Path, cap1: str, img2: Path, cap2: str, placa_title: str
) -> list:
    """Crea una lámina doble compacta en escala de grises con marco sobrio B/N."""
    col_w = 7.35 * cm
    max_h = 8.6 * cm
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
    head = Paragraph(f"<b>{placa_title}</b>", ST_CAP)
    return [KeepTogether([head, t, Spacer(1, 6)])]


def make_gray_single_plate(img: Path, cap: str, placa_title: str, max_h: float = 11.2 * cm) -> list:
    w_box = 14.7 * cm
    t = Table(
        [[rl_fit_image(img, w_box - 10, max_h)], [Paragraph(cap, ST_CAP)]],
        colWidths=[w_box],
    )
    t.setStyle(
        TableStyle(
            [
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("BOX", (0, 0), (0, 0), 0.8, colors.black),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ("BACKGROUND", (0, 1), (0, 1), colors.HexColor("#F2F2F2")),
            ]
        )
    )
    return [KeepTogether([Paragraph(f"<b>{placa_title}</b>", ST_CAP), t, Spacer(1, 6)])]


# ---------------------------------------------------------------------------
# Plantilla A4 forense (Página 1 = 5.0 cm blanco arriba; Páginas 2+ = 4.6 cm)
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


def bloque_firmas_limpias(calidad: str = "DENUNCIANTE EN DEFENSA MATERIAL Y TÉCNICA") -> Table:
    left = Paragraph(
        f"<br/><br/>_____________________________<br/>"
        f"<b>Dr. Ignacio Pastor Tapia Vargas</b><br/>"
        f"C.I. N° 1115682 CH. — Mat. Prof. T-677<br/>"
        f"{calidad}",
        ST_SIG,
    )
    right = Paragraph(
        "<br/><br/>_____________________________<br/>"
        "<b>Dr. Julio César Saavedra Gonzales</b><br/>"
        "ABOGADO PATROCINANTE<br/>"
        "RPA N° 5571820JCSG — ICACH N° 4582",
        ST_SIG,
    )
    t = Table([[left, right]], colWidths=[7.5 * cm, 7.5 * cm])
    t.setStyle(TableStyle([("ALIGN", (0, 0), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "TOP")]))
    return t


def build_a4_pdf_bytes(flowables: list, doc_title: str, cintilla_p2: str) -> bytes:
    """Compila PDF A4 estricto: Página 1 con 5.0 cm blanco arriba; Páginas 2+ con 4.6 cm."""
    buf = io.BytesIO()
    W, H = A4  # 595.2756 x 841.8898 pt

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
        canv.setFont(FONT_BOLD, 9.0)
        canv.setFillColor(colors.black)
        # Deja ~3.7 cm de blanco puro arriba; cintilla justo sobre el frame (H - 4.6 cm)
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
    story = [NextPageTemplate("Later")] + list(flowables)
    doc.build(story)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# Generador paralelo de .DOCX editable en blanco, negro y escala de grises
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

    # Header en páginas 2+
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_h = hdr.add_run(spec["cintilla_p2"])
    r_h.bold = True
    r_h.font.name = "Times New Roman"
    r_h.font.size = DocxPt(9.5)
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
                if kind == "p":
                    add_p(clean, size=12.5)
                else:
                    add_p(clean, italic=True, size=11.5)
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
            elif kind == "single":
                i1, c1, title = content
                add_p(title, bold=True, size=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)
                p_img = d.add_paragraph()
                p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_img.add_run().add_picture(str(i1), width=DocxCm(13.5))
                add_p(c1, bold=True, size=9.5, align=WD_ALIGN_PARAGRAPH.CENTER)

    add_p(spec["petitorio_title"], bold=True, size=12.2, align=WD_ALIGN_PARAGRAPH.LEFT)
    for pt in spec["petitorio_items"]:
        add_p(pt.replace("<br/>", "\n").replace("<b>", "").replace("</b>", ""), size=12.5)
    add_p(spec["otrosi_1"].replace("<br/>", "\n").replace("<b>", "").replace("</b>", ""), size=12.5)
    add_p(spec["otrosi_2"].replace("<br/>", "\n").replace("<b>", "").replace("</b>", ""), size=12.5)
    add_p(spec["otrosi_3"].replace("<br/>", "\n").replace("<b>", "").replace("</b>", ""), size=12.5)
    add_p("Será Justicia.\nSucre, 27 de noviembre de 2026.", size=12.5, align=WD_ALIGN_PARAGRAPH.LEFT)
    add_p(
        "\n\n______________________________          ______________________________\n"
        "Dr. Ignacio Pastor Tapia Vargas               Dr. Julio César Saavedra Gonzales\n"
        "C.I. N° 1115682 CH. — Mat. T-677          ABOGADO — RPA N° 5571820JCSG",
        bold=True,
        size=10.5,
        align=WD_ALIGN_PARAGRAPH.CENTER,
    )
    out_docx.parent.mkdir(parents=True, exist_ok=True)
    d.save(str(out_docx))


# ---------------------------------------------------------------------------
# Textos comunes de Comparecencia y Candados Jurisdiccionales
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
    "mutilación de piezas procesales impiden inclusive el ejercicio normal de los recursos ordinarios en segunda instancia."
)


def build_specs(imgs: dict[str, Path]) -> list[dict]:
    # -----------------------------------------------------------------------
    # DENUNCIA 01: SECRETARIA J4 TRABAJO — ART. 187 NUM. 16 LEY N° 025
    # -----------------------------------------------------------------------
    d1 = {
        "slug": "01_SECRETARIA_J4_TRABAJO",
        "filename": "ENVIAR_AL_CONSEJO_MAGISTRATURA_SUCRE__01_SECRETARIA_J4_TRABAJO__MUTILACION_SIREJ_Y_TESTIMONIO_ART_187_16_A4",
        "cintilla_p2": "DENUNCIA DISCIPLINARIA AUTÓNOMA N° 01 — ART. 187 NUM. 16 LEY N° 025 (SECRETARÍA JUZGADO 4° DEL TRABAJO)",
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
            "SOLICITA AUDITORÍA INFORMÁTICA INMUTABLE DE LOGS (ART. 183.IV.4 LEY 025), INSPECCIÓN IN SITU Y REMISIÓN DE "
            "ANTECEDENTES AL MINISTERIO PÚBLICO CONFORME AL ARTÍCULO 188 PARÁGRAFO II DE LA LEY N° 025.</b>"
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
                        "<b>HECHO 1 — Cercenamiento de aproximadamente 285 fojas en el Testimonio de Apelación elevado a Sala Social "
                        "(entre el 10 y el 16 de noviembre de 2026):</b> Mediante Auto en blanco de 10 de noviembre de 2026 "
                        "(actuado SIREJ de 10-11-2026 18:56:21, página 2), al concederse la apelación alternativa en efecto "
                        "devolutivo se ordenó expresamente a Secretaría fraccionar el Testimonio con las piezas procesales de "
                        "<i>«fs. 3-18, 88-97, 265-270, 709-722, 1297-1300, 1035-1406, incluida la presente resolución y las "
                        "diligencias de notificación»</i>, sumando más de <b>415 fojas útiles</b>. El suscrito cumplió los "
                        "recaudos de ley en apenas 17 horas mediante <b>Cargo SIREJ N° 18545685 de 12/11/2026 (hrs. 11:13:46)</b>. "
                        "Empero, el 16/11/2026 a hrs. 16:53, Secretaría de origen remitió a la Sala Social y Administrativa Primera "
                        "un Testimonio amputado de apenas <b>Fs. 131 (ciento treinta y un fojas)</b>, conforme consta certificado "
                        "por Secretaría de Sala Social en el Decreto de <b>18 de noviembre de 2026 (hrs. 09:20:28)</b>, habiendo "
                        "suprimido ~285 fojas que incluyen la prueba registral SEPREC y las observaciones procesales.",
                    ),
                    (
                        "p",
                        "<b>HECHO 2 — Entrega policial prematura del Mandamiento de Apremio N° 32/2026 antes de 24 horas "
                        "(12 de noviembre de 2026):</b> El Auto de 10 de noviembre de 2026 fue recién notificado en buzón SIREJ "
                        "el miércoles <b>11 de noviembre de 2026 a hrs. 16:06:04</b>. Sin embargo, según confiesa el propio Auto "
                        "de 27 de noviembre de 2026 en su numeral 1.-, la representación policial del Mandamiento de Apremio "
                        "N° 32/2026 por el Sgto. 2° Sergio Cuéllar Téllez se practicó el <b>jueves 12 de noviembre de 2026</b>, "
                        "esto es, antes de cumplirse veinticuatro (24) horas de la notificación y en flagrante violación del "
                        "término de 3 días hábiles para impugnar y del efecto pendiente de los recursos interpuestos.",
                    ),
                    (
                        "p",
                        "<b>HECHO 3 — Negativa inexacta de adjunción documental y omisión de certificación ordenada del Libro de "
                        "Tomas de Razón (13 de noviembre de 2026):</b> Ante el memorial ingresado bajo <b>Cargo SIREJ N° 18545685 "
                        "(12/11/2026)</b> —donde se advirtieron contradicciones de fojas (fs. 1306 vs. fs. 1036) y se pidió "
                        "certificación del número omitido en el Libro de Tomas de Razón—, el Decreto de <b>13 de noviembre de 2026 "
                        "(hrs. 16:55:36)</b> ordenó expresamente: <i>«Por Secretaría, procédase con la certificación conforme a lo "
                        "solicitado»</i> y afirmó de forma materialmente inexacta que <i>«no se evidencia la adjunción de documentación "
                        "alguna»</i>. A la fecha, la Secretaria denunciada ha incumplido expedir la certificación ordenada, "
                        "permitiendo la reiteración de autos sin numeración correlativa.",
                    ),
                    (
                        "p",
                        "<b>HECHO 4 — Mutilación, borrado y desincronización de actuados e ingresos externos en el sistema SIREJ "
                        "(cortes del 18 al 27 de noviembre de 2026):</b> La auditoría comparativa de copias descargadas del portal "
                        "oficial <i>sirej.organojudicial.gob.bo</i> en cuatro cortes horarios distintos (12:32 h, 19:11 h y captura "
                        "noturna del 27/11/2026) demuestra objetivamente las siguientes anomalías bajo custodia secretarial: "
                        "(a) la Boleta de Notificación <b>*10110331-129*</b> de <b>19/11/2026 (hrs. 18:18:57)</b> notifica un "
                        "supuesto <i>«DECRETO 18-11-2026»</i> recaído sobre el <b>MEMORIAL-18551905 (13/11/2026)</b>, decreto que "
                        "<b>NO EXISTE</b> en la tabla de actuados del SIREJ; (b) las Boletas <b>133 y 134</b> de <b>27/11/2026 "
                        "(hrs. 15:44:10)</b> notifican un supuesto <i>«AUTO 27-11-2026»</i> recaído sobre el <b>MEMORIAL-18567312</b>, "
                        "resolución que igualmente <b>NO EXISTE</b> en los 406 actuados ni en las devoluciones registradas en SIREJ; "
                        "(c) el memorial <b>18567312 (17/11/2026 18:24:07)</b> fue omitido en la exportación SIREJ de hrs. 12:32 del "
                        "27/11/2026 y apareció posteriormente en la fila 385 a hrs. 19:11; (d) en la pestaña <i>DOCUMENTOS EXTERNOS</i> "
                        "de SIREJ (captura 27/11/2026 noche) figura únicamente el envío 18611748 (06:47:10), omitiéndose el ingreso "
                        "<b>SIREJ-WEB 10B de 27/11/2026 hrs. 06:49:14</b> dirigido al Juzgado; y (e) la tabla oficial de <i>PARTES</i> "
                        "del expediente omitió actualizar los datos societarios de VASER LIPO CENTER S.R.L. y su Gerente.",
                    ),
                ],
            },
            {
                "title": "III. EVIDENCIA FOTOGRÁFICA Y DOCUMENTAL EN ESCALA DE GRISES",
                "items": [
                    (
                        "pair",
                        (
                            imgs["act370"],
                            "Lámina 1A: Auto 10/11/2026 pág. 2 ordenando Testimonio con >415 fojas (fs. 3-18, 88-97, 265-270, 709-722, 1297-1300, 1035-1406).",
                            imgs["act386"],
                            "Lámina 1B: Decreto Sala Social 1ª 18/11/2026 certificando recepción de apenas Fs. 131 (~285 fojas cercenadas).",
                            "EVIDENCIA 01 — MUTILACIÓN DE ~285 FOJAS EN EL TESTIMONIO DE APELACIÓN",
                        ),
                    ),
                    (
                        "pair",
                        (
                            imgs["cas258"],
                            "Lámina 2A: Boleta 10110331-129 (19/11/2026 18:18) notificando un «DECRETO 18-11-2026» inexistente en ACTUADOS SIREJ.",
                            imgs["docext"],
                            "Lámina 2B: Captura SIREJ Web 27/11/2026 noche mostrando DOCUMENTOS EXTERNOS incompleto (omite envío 10B 06:49:14).",
                            "EVIDENCIA 02 — DECRETO OCULTO DE 18/11/2026 Y DESINCRONIZACIÓN DEL PORTAL SIREJ",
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
                            ("CÓMO (Modalidad)", "Elevando un testimonio reducido a Fs. 131 pese a mandato expreso de >415 fs.; entregando Mandamiento N° 32/2026 el 12/11/2026 tras notificarse el 11/11 16:06; omitiendo certificar el Libro de Tomas de Razón; y notificando resoluciones inexistentes en la tabla ACTUADOS de SIREJ."),
                            ("CUÁNDO (Fechas exactas)", "Noviembre de 2026: 10/11 (Auto), 11/11 16:06 (notificación), 12/11 (entrega/recaudos 18545685), 13/11 (ACT_377), 16/11 16:53 (ingreso Fs. 131), 19/11 18:18 (Boleta 129 decreto 18/11) y 27/11 15:44 / 19:11 / noche (Boletas 133-134 y cortes SIREJ)."),
                            ("DÓNDE (Lugar físico y digital)", "Secretaría del Juzgado 4° de Partido del Trabajo y Seguridad Social de Sucre (TDJ Chuquisaca) y módulo local del servidor SIREJ (Sucre-Gestora, idunidad 18010007, operador RCC00)."),
                            ("POR QUÉ (Nexo y perjuicio)", "Porque la omisión de registro, la supresión de piezas probatorias esenciales en el testimonio y la celeridad irregular en la entrega de mandamientos dejan al litigante en estado de indefensión material e impiden el control oportuno en Sala Social."),
                            ("ÚNICO NUMERAL TAXATIVO", "Artículo 187 numeral 16 de la Ley N° 025 del Órgano Judicial (Falta Grave: incumplir por tres o más veces durante un mes las obligaciones inherentes a sus funciones de Secretaría), con sanción de Suspensión del Artículo 208 Parágrafo II de la Ley N° 025."),
                        ],
                    ),
                    (
                        "p",
                        "<b>Subsunción disciplinaria estricta y homogénea:</b> El <b>Artículo 187 numeral 16 de la Ley N° 025</b> "
                        "sanciona expresamente como <b>Falta Grave</b> el hecho de que las secretarias o auxiliares <i>«incumplieran, "
                        "por tres (3) veces durante un (1) mes, las obligaciones inherentes a sus funciones»</i>. En el presente "
                        "mes de noviembre de 2026 quedan acreditados objetivamente <b>cuatro (4) incumplimientos autónomos</b> de "
                        "deberes inherentes al cargo secretarial (Arts. 94.I y 95.I Ley N° 025), superando con creces el umbral "
                        "legal de tres infracciones mensuales.",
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
                "de funciones sin goce de haberes (Art. 208 Parágrafo II de la Ley N° 025)</b>, previo diligenciamiento de "
                "auditoría informática e inspección <i>in situ</i>."
            )
        ],
        "otrosi_1": (
            "<b>OTROSÍ 1° (AUDITORÍA DE LOGS INMUTABLES SIREJ E INSPECCIÓN IN SITU — ARTS. 183.IV.4 Y 197.I LEY N° 025).-</b> "
            "Solicito requerir a la Unidad Nacional y Jefatura Departamental de Servicios Informáticos y Electrónicos del "
            "Consejo de la Magistratura (servidor <i>ojsirejch.oj.gob.bo</i>) la extracción íntegra e inmutable de logs de "
            "auditoría (alta, modificación, eliminación, anulación y exportación de actuados, partes y documentos externos "
            "por el usuario <b>RCC00</b> y operadores de secretaría entre el <b>01/09/2026 y el 27/11/2026</b>), así como "
            "la constitución de Control y Fiscalización para inspección ocular <i>in situ</i> en Secretaría del Juzgado 4° "
            "del Trabajo a fin de verificar las fojas físicas del expediente y el Libro de Tomas de Razón."
        ),
        "otrosi_2": (
            "<b>OTROSÍ 2° (REMISIÓN OBLIGATORIA AL MINISTERIO PÚBLICO POR CONDUCTA DELICTIVA — ART. 188.II LEY N° 025).-</b> "
            "Sin mezclar tipos penales dentro de la calificación disciplinaria, conforme ordena el mandato expreso del "
            "<b>Artículo 188 Parágrafo II</b> y Artículo 205 de la Ley N° 025, habiéndose advertido indicios graves de "
            "alteración/supresión de datos informáticos, supresión o mutilación de documentos públicos y falsedad documental, "
            "solicito se disponga oportunamente la <b>remisión de antecedentes legalizados al Ministerio Público</b> para "
            "la investigación penal autónoma correspondiente."
        ),
        "otrosi_3": (
            "<b>OTROSÍ 3° (PRUEBA DOCUMENTAL Y DOMICILIO PROCESAL).-</b> Acompaño dossier documental de las piezas SIREJ "
            "y capturas con huella SHA-256 referidas. Señalo domicilio procesal en Calle Colón N° 526, Planta Baja, Of. N° 1; "
            "Buzón Electrónico SIREJ RPA N° 5571820JCSG; Ciudadanía Digital C.I. 1115682 CH. y WhatsApp +591 69674560."
        ),
    }

    # -----------------------------------------------------------------------
    # DENUNCIA 02: JUEZA J4 TRABAJO — ART. 188.I NUM. 12 LEY N° 025 (DESTITUCIÓN)
    # -----------------------------------------------------------------------
    d2 = {
        "slug": "02_JUEZA_J4_TRABAJO_DESTITUCION_188_I_12",
        "filename": "ENVIAR_AL_CONSEJO_MAGISTRATURA_SUCRE__02_JUEZA_J4_TRABAJO__ALLANAMIENTO_SIN_COMPETENCIA_ART_188_I_12_A4",
        "cintilla_p2": "DENUNCIA DISCIPLINARIA AUTÓNOMA N° 02 — ART. 188.I NUM. 12 LEY N° 025 (FALTA GRAVÍSIMA — JUEZA JUZGADO 4° TRABAJO)",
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
            "EN CALLE COLÓN N° 2056 PESE A RECURSO PENDIENTE BAJO ARTÍCULO 254.III CPC Y ALZADA YA RADICADA Y SORTEADA EN SALA SOCIAL); "
            "SOLICITA SUSPENSIÓN PROVISIONAL INMEDIATA (ART. 197.II LEY 025), DESTITUCIÓN DEFINITIVA (ART. 208.III LEY 025) Y "
            "REMISIÓN AL MINISTERIO PÚBLICO (ART. 188.II LEY 025).</b>"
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
                        "(usuaria SIREJ <b>OVG00</b>) dictó el Auto de <b>27 de noviembre de 2026</b> (fotografiado físicamente en "
                        "el expediente), sin número correlativo de resolución (Auto en blanco) y <b>totalmente ausente del sistema "
                        "SIREJ Web</b> en los reportes del mismo día 27/11/2026 a hrs. 19:11 y de la noche.",
                    ),
                    (
                        "p",
                        "En dicha resolución de <b>27 de noviembre de 2026</b>, la autoridad denunciada dispuso textualmente librar "
                        "nuevo <b>Mandamiento de Apremio</b> con <b>facultad de allanamiento de domicilio</b> respecto al inmueble "
                        "ubicado en <b>Calle Colón N° 2056</b> y habilitación de <b>días y horas inhábiles</b>, validando además "
                        "en su numeral 1.- una representación policial practicada por el Sgto. 2° Sergio Cuéllar Téllez el día "
                        "<b>12 de noviembre de 2026</b> (menos de 24 horas después de notificado en SIREJ el Auto de 10/11/2026 el "
                        "11/11/2026 a hrs. 16:06).",
                    ),
                    (
                        "p",
                        "Al momento de suscribir esa orden coercitiva de allanamiento, la Jueza denunciada tenía <b>suspendida de "
                        "pleno derecho y perdida su competencia</b> para ejecutar dicho extremo por dos causas legales concurrentes "
                        "y expresas en obrados:",
                    ),
                    (
                        "p",
                        "<b>1. Suspensión legal ipso jure de la resolución impugnada (Art. 254.III CPC aplicable por Art. 252 CPT):</b> "
                        "En fecha <b>13 de noviembre de 2026 a hrs. 11:40:05</b>, bajo el <b>Cargo SIREJ N° 18551905 (F:12 D:31)</b>, "
                        "se interpuso formalmente <b>Recurso de Reposición con Alternativa de Apelación</b> e Incidente de Nulidad "
                        "e Inejecutabilidad acompañando treinta y un (31) anexos con código QR (incluyendo Rechazo Fiscal de "
                        "14/07/2026, Sobreseimiento Firme de 12/10/2026 y Certificación SEPREC de autonomía societaria), solicitando "
                        "expresamente abstenerse de librar mandamiento de apremio mientras penda la impugnación. Hasta el día "
                        "27/11/2026, dicho recurso jamás fue resuelto mediante Auto Interlocutorio, permaneciendo suspendida la "
                        "eficacia ejecutiva conforme al <b>Artículo 254 Parágrafo III del Código Procesal Civil</b> (<i>«La "
                        "interposición del recurso suspenderá la ejecución de la resolución impugnada mientras penda su resolución»</i>).",
                    ),
                    (
                        "p",
                        "<b>2. Desapoderamiento por Alzada ya radicada y sorteada en la Sala Social Primera:</b> Además, el recurso "
                        "de apelación alternativo contra el Auto de 26/10/2026 —cuya ejecución pretendía el apremio— ya había "
                        "sido concedido el 10/11/2026, provisto de recaudos el 12/11/2026 (Cargo 18545685), <b>radicado ante la "
                        "Sala Social y Administrativa Primera el 18 de noviembre de 2026</b> y <b>sorteado a Vocal Relator el "
                        "20 de noviembre de 2026 a hrs. 11:55:19</b> (Dr. Erick Rodrigo Miranda Flores). Pese a conocer que la "
                        "alzada pendía de resolución superior, la Jueza denunciada dictó la orden extrema de allanamiento el "
                        "27/11/2026, invadiendo competencia suspendida.",
                    ),
                ],
            },
            {
                "title": "III. PRUEBA FOTOGRÁFICA Y CARGO SIREJ EN ESCALA DE GRISES",
                "items": [
                    (
                        "pair",
                        (
                            imgs["auto27"],
                            "Lámina 1A: Auto en blanco (s/n) de 27/11/2026 ordenando Mandamiento de Apremio, allanamiento en Calle Colón N° 2056 y días inhábiles (y citando el 12/11/2026).",
                            imgs["cargo18551905"],
                            "Lámina 1B: Cargo SIREJ N° 18551905 (13/11/2026 11:40:05, F:12 D:31) con Reposición/Apelación pendiente y 31 anexos.",
                            "EVIDENCIA 01 — ORDEN DE ALLANAMIENTO DE 27/11/2026 CON RECURSO PENDIENTE DESDE EL 13/11/2026",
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
                            ("CÓMO (Modalidad)", "Emitiendo un Auto en blanco no registrado en la tabla ACTUADOS de SIREJ, ignorando el Cargo SIREJ N° 18551905 de 13/11/2026 sin resolver (Art. 254.III CPC) y actuando pese a la apelación radicada (18/11) y sorteada (20/11) en Sala Social 1ª."),
                            ("CUÁNDO (Fechas exactas)", "27 de noviembre de 2026 (fecha del Auto de allanamiento), existiendo recurso previo pendiente desde el 13/11/2026 (hrs. 11:40) y radicatoria/sorteo en Sala Social de 18/11 y 20/11/2026."),
                            ("DÓNDE (Lugar)", "Juzgado de Partido Cuarto de Trabajo y Seguridad Social de Sucre, Tribunal Departamental de Justicia de Chuquisaca."),
                            ("POR QUÉ (Nexo)", "Porque el Art. 254.III CPC suspende ope legis la resolución recurrida y el Art. 122 CPE nulifica actos dictados sin competencia o cuando ésta ha sido suspendida, poniendo en riesgo inminente la libertad física e inviolabilidad domiciliaria."),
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
                "Parágrafo II de la Ley N° 025</b> su <b>SUSPENSIÓN PROVISIONAL INMEDIATA</b> del ejercicio del cargo durante la "
                "tramitación del proceso, ante la gravedad extrema de librarse allanamiento domiciliario con competencia "
                "suspendida.<br/>"
                "<b>SEGUNDO.- DICTAR RESOLUCIÓN SANCIONATORIA DEFINITIVA</b> declarando probada la Falta Gravísima del "
                "<b>Artículo 188 Parágrafo I numeral 12 de la Ley N° 025</b> e imponiendo la sanción de <b>DESTITUCIÓN DEFINITIVA</b> "
                "prevista en el Artículo 208 Parágrafo III de la misma Ley."
            )
        ],
        "otrosi_1": (
            "<b>OTROSÍ 1° (AUDITORÍA INFORMÁTICA SIREJ E INSPECCIÓN OCULAR — ART. 183.IV.4 LEY 025).-</b> Solicito oficiar "
            "a Servicios Informáticos del Consejo de la Magistratura y Tribunal Departamental de Justicia de Chuquisaca "
            "para certificar la inexistencia del Auto de 27/11/2026 en la tabla de actuados SIREJ hasta hrs. 19:11 y noche "
            "del mismo día, contrastando las boletas 133 y 134 de hrs. 15:44:10, y realizar inspección ocular del Libro "
            "de Tomas de Razón."
        ),
        "otrosi_2": (
            "<b>OTROSÍ 2° (REMISIÓN OBLIGATORIA AL MINISTERIO PÚBLICO — ART. 188.II LEY 025).-</b> Conforme ordena el "
            "<b>Artículo 188 Parágrafo II</b> y Artículo 205 de la Ley N° 025, ante la emisión de resolución ejecutoria y "
            "orden de allanamiento domiciliario contra texto expreso de la ley procesal y constitucional, solicito la "
            "remisión de copias legalizadas al Ministerio Público para investigación penal autónoma."
        ),
        "otrosi_3": (
            "<b>OTROSÍ 3° (PRUEBA DOCUMENTAL Y DOMICILIO PROCESAL).-</b> Adjunto fotografía del Auto de 27/11/2026, Cargo "
            "SIREJ N° 18551905 (13/11/2026) y reporte SIREJ verificado. Domicilio procesal en Calle Colón N° 526, Planta "
            "Baja, Of. N° 1; Buzón SIREJ RPA N° 5571820JCSG; Ciudadanía Digital C.I. 1115682 CH. y WhatsApp +591 69674560."
        ),
    }

    # -----------------------------------------------------------------------
    # DENUNCIA 03: JUEZA J4 TRABAJO — ART. 187 NUM. 14 LEY N° 025 (ASIMETRÍA)
    # -----------------------------------------------------------------------
    d3 = {
        "slug": "03_JUEZA_J4_TRABAJO_ASIMETRIA_187_14",
        "filename": "ENVIAR_AL_CONSEJO_MAGISTRATURA_SUCRE__03_JUEZA_J4_TRABAJO__ASIMETRIA_Y_OBSTRUCCION_DEFENSA_ART_187_14_A4",
        "cintilla_p2": "DENUNCIA DISCIPLINARIA AUTÓNOMA N° 03 — ART. 187 NUM. 14 LEY N° 025 (ASIMETRÍA PROCESAL — JUEZA JUZGADO 4° TRABAJO)",
        "destinatario": "SEÑOR(A) JUEZ(A) DISCIPLINARIO(A) DEL CONSEJO DE LA MAGISTRATURA DE CHUQUISACA (EN TURNO — VÍA PLATAFORMA)",
        "ref_box": (
            "<b>DENUNCIANTE:</b> Ignacio Pastor Tapia Vargas (Por sí solo y por derecho propio — C.I. 1115682 CH.)<br/>"
            "<b>DENUNCIADA ÚNICA (INTUITU PERSONAE):</b> Dra. Olga Valda Guzmán — Jueza de Partido Cuarto de Trabajo y Seguridad Social de Sucre (Usuaria SIREJ: <b>OVG00</b>)<br/>"
            "<b>ÚNICO TIPO DISCIPLINARIO:</b> <b>Falta Grave — Artículo 187 numeral 14 de la Ley N° 025</b> (Objeto autónomo: Asimetría procesal y retardo omisivo en la tramitación)"
        ),
        "suma": (
            "<b>SUMA.- FORMULA DENUNCIA DISCIPLINARIA AUTÓNOMA POR FALTA GRAVE CONTRA LA JUEZA CUARTA DEL TRABAJO DE SUCRE "
            "TIPIFICADA EN EL ARTÍCULO 187 NUMERAL 14 DE LA LEY N° 025 (OMISIÓN Y RETARDO INDEBIDO DE TRAMITACIÓN DE LOS "
            "MEMORIALES DE DEFENSA — CARGOS SIREJ 18545685 DE 12/11 Y 18551905 DE 13/11 Y ENVÍO SIREJ-WEB 10B — CON ASIMETRÍA "
            "PROCESAL EXTREMA RESPECTO AL MEMORIAL SIN FIRMA DE LA ACTORA RECIBIDO EL 18/11/2026 Y ACELERADO HASTA EL 27/11/2026); "
            "SOLICITA SANCIÓN DE SUSPENSIÓN (ART. 208.II LEY 025), INSPECCIÓN Y REMISIÓN AL MINISTERIO PÚBLICO (ART. 188.II).</b>"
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
                        "numeral 14 de la Ley N° 025)</b>, diferenciada objetivamente de cualquier otra causa por hechos distintos.",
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
                        "registro <b>18567312</b>, de 4 páginas), ingresó un memorial de impulso de apremio y allanamiento "
                        "<b>carente de firma de la demandante Marcela Ivonne Vargas Vargas</b> (conforme luce físicamente en la "
                        "página 2 del escrito, que exhibe únicamente firmas de los abogados Edwin Tárraga Gutiérrez y Humberto Cueto, "
                        "sin pie de firma ni consentimiento de la parte material en contravención del Art. 72 del Código Procesal "
                        "Civil). Pese a esa deficiencia manifiesta y sin observación alguna de admisibilidad, la autoridad "
                        "denunciada impulsó dicho escrito hasta emitir en 9 días la orden extrema de allanamiento de 27/11/2026.",
                    ),
                    (
                        "p",
                        "<b>2. Bloqueo, negativa inexacta y retardo omisivo simultáneo sobre tres (3) escritos de la defensa:</b> "
                        "En contraste absoluto con la celeridad otorgada al escrito sin firma de la contraparte, la autoridad "
                        "denunciada omitió y retardó indebidamente el trámite de tres actuaciones esenciales:<br/>"
                        "• <b>Memorial de rectificación y observación de fojas (Cargo SIREJ N° 18545685 de 12/11/2026):</b> Se "
                        "advirtió incoherencia entre las fojas citadas (fs. 1306 vs. fs. 1036), se exigió testimonio íntegro y "
                        "acumulación de alzadas previas (15/05, 22/05 y 16/06) más certificación de Tomas de Razón. Por Decreto "
                        "de <b>13/11/2026 (hrs. 16:55:36)</b>, la Jueza afirmó inexactamente <i>«no se evidencia la adjunción de "
                        "documentación alguna»</i>, omitió pronunciarse sobre las enmiendas pedidas y permitió elevar el testimonio "
                        "mutilado a Fs. 131.<br/>"
                        "• <b>Memorial de Reposición con Alternativa de Apelación e Incidente con 31 anexos (Cargo SIREJ N° 18551905 "
                        "de 13/11/2026, F:12 D:31):</b> Transcurridos <b>catorce (14) días</b> desde su presentación —y tras "
                        "emitirse un oscuro Decreto de 18/11/2026 no publicado en la tabla de actuados SIREJ sino únicamente "
                        "mencionado en la boleta de notificación de 19/11/2026—, dicho recurso permanece <b>sin resolución hasta la fecha</b>.<br/>"
                        "• <b>Envío telemático SIREJ-WEB de 27/11/2026 (hrs. 06:49:14, código 10B):</b> Remitido oportunamente "
                        "para resguardo de la doble alzada, quedó invisibilizado en el registro de documentos externos del juzgado.",
                    ),
                ],
            },
            {
                "title": "III. LÁMINA COMPARATIVA DE ASIMETRÍA PROCESAL EN ESCALA DE GRISES",
                "items": [
                    (
                        "pair",
                        (
                            imgs["tarragap2"],
                            "Lámina 1A: Página 2 del memorial de 18/11/2026 SIN firma de Marcela Vargas (acelerado sin observación hasta allanamiento 27/11).",
                            imgs["act377"],
                            "Lámina 1B: Decreto 13/11/2026 rechazando documental de Cargo 18545685 y omitiendo resolver las observaciones de rectificación.",
                            "EVIDENCIA 01 — DOBLE ESTÁNDAR: IMPULSO SIN FIRMA DE PARTE VS. BLOQUEO DE RECURSOS",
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
            "así como la existencia y fecha de carga del escrito 18567312."
        ),
        "otrosi_2": (
            "<b>OTROSÍ 2° (REMISIÓN AL MINISTERIO PÚBLICO — ART. 188.II LEY 025).-</b> De verificarse dolo en la "
            "ocultación de resoluciones (Decreto de 18/11/2026 ausente en ACTUADOS) y retardo selectivo para favorecer la "
            "ejecución sin resolver recursos pendientes, solicito remitir antecedentes al Ministerio Público conforme al "
            "<b>Artículo 188 Parágrafo II de la Ley N° 025</b>."
        ),
        "otrosi_3": (
            "<b>OTROSÍ 3° (PRUEBA DOCUMENTAL Y DOMICILIO).-</b> Adjunto copia fotográfica del memorial de 18/11/2026 sin firma "
            "de parte, Decreto de 13/11/2026 y Cargos SIREJ verificados. Domicilio en Calle Colón N° 526, P.B., Of. N° 1; "
            "Buzón SIREJ RPA N° 5571820JCSG; Ciudadanía Digital C.I. 1115682 CH. y WhatsApp +591 69674560."
        ),
    }

    # -----------------------------------------------------------------------
    # DENUNCIA 04: VOCAL SALA SOCIAL 1RA — ART. 187 NUM. 9 LEY N° 025 (63 DÍAS)
    # -----------------------------------------------------------------------
    d4 = {
        "slug": "04_VOCAL_SALA_SOCIAL_1RA_RETENCION_63_DIAS_187_9",
        "filename": "ENVIAR_AL_CONSEJO_MAGISTRATURA_SUCRE__04_VOCAL_SALA_SOCIAL_1RA__RETENCION_63_DIAS_Y_AV157_OCULTO_ART_187_9_A4",
        "cintilla_p2": "DENUNCIA DISCIPLINARIA AUTÓNOMA N° 04 — ART. 187 NUM. 9 LEY N° 025 (RETENCIÓN 63 DÍAS — VOCAL SALA SOCIAL 1ª)",
        "destinatario": "SEÑOR(A) JUEZ(A) DISCIPLINARIO(A) DEL CONSEJO DE LA MAGISTRATURA DE CHUQUISACA (EN TURNO — VÍA PLATAFORMA)",
        "ref_box": (
            "<b>DENUNCIANTE:</b> Ignacio Pastor Tapia Vargas (Por sí solo y por derecho propio — C.I. 1115682 CH.)<br/>"
            "<b>DENUNCIADA ÚNICA (INTUITU PERSONAE):</b> Lic. / Dra. María Isabel Ruiz Hassenteufel — Vocal de la Sala Social, Administrativa, Contenciosa y Contenciosa Administrativa Primera del TDJ de Chuquisaca (Usuaria SIREJ: <b>RHMI1</b>)<br/>"
            "<b>ÚNICO TIPO DISCIPLINARIO:</b> <b>Falta Grave — Artículo 187 numeral 9 de la Ley N° 025</b>"
        ),
        "suma": (
            "<b>SUMA.- FORMULA DENUNCIA DISCIPLINARIA AUTÓNOMA POR FALTA GRAVE CONTRA LA VOCAL DE LA SALA SOCIAL Y ADMINISTRATIVA "
            "PRIMERA DEL TDJ DE CHUQUISACA TIPIFICADA EN EL ARTÍCULO 187 NUMERAL 9 DE LA LEY N° 025 (DEMORA NEGLIGENTE Y DOLOSA "
            "CONFESADA DE SESENTA Y TRES DÍAS CALENDARIO PARA PROVIDENCIAR UN ESCRITO DE MERO TRÁMITE — 21/09/2026 A 23/11/2026 — "
            "E INCUMPLIMIENTO DE REGISTRO Y NOTIFICACIÓN EN EL SISTEMA SIREJ DEL AUTO DE VISTA N° 157/2026 DE 11/09/2026 DURANTE "
            "SETENTA DÍAS, ENVIADO POR WHATSAPP RECIÉN EL 20/11/2026); SOLICITA SANCIÓN DE SUSPENSIÓN (ART. 208.II LEY 025), "
            "AUDITORÍA SIREJ Y REMISIÓN AL MINISTERIO PÚBLICO (ART. 188.II LEY 025).</b>"
        ),
        "sections": [
            {
                "title": "I. APERSONAMIENTO Y LÍMITE COMPETENCIAL EXPRESO",
                "items": [
                    ("p", APERSONAMIENTO_COMUN),
                    ("p", CANDADO_COMPETENCIA),
                ],
            },
            {
                "title": "II. HECHOS CONFESADOS DOCUMENTALMENTE: 63 DÍAS DE RETENCIÓN Y 70 DÍAS FUERA DE SIREJ",
                "items": [
                    (
                        "p",
                        "Dentro del testimonio de apelación elevado en su momento a la <b>Sala Social, Administrativa, Contenciosa "
                        "y Contenciosa Administrativa Primera del Tribunal Departamental de Justicia de Chuquisaca</b> (Testimonio "
                        "N° 44/2026, originado en la Causa Social N° 30/21, registro informático interno 10110331), la Vocal "
                        "Relatora denunciada <b>Lic. María Isabel Ruiz Hassenteufel</b> (usuaria SIREJ <b>RHMI1</b>) ha incurrido "
                        "en dos hechos objetivos plenamente acreditados en los propios documentos suscritos ante su Sala:",
                    ),
                    (
                        "p",
                        "<b>HECHO 1 — Confesión expresa de retención de 63 días calendario para dictar una providencia de mero "
                        "trámite (ACT_394 de 23/11/2026):</b> Con fecha <b>21 de septiembre de 2026 a horas 14:45</b> ingresó "
                        "formalmente en la Sala Social Primera el memorial cursante a <b>Fs. 208–219 vlta. (Cargo SIREJ N° 18324008)</b>. "
                        "Pese a que el plazo legal para emitir providencias de mero trámite es de <b>24 horas</b> conforme a los "
                        "principios de celeridad procesal y el Código Procesal Civil aplicable por remisión del Art. 252 CPT, dicho "
                        "memorial fue retenido y pasado a despacho recién el día <b>lunes 23 de noviembre de 2026 a horas 14:30 p.m.</b>, "
                        "siendo providenciado el mismo 23/11/2026 a hrs. 19:48:48 bajo usuario <b>RHMI1</b>. La nota de recepción "
                        "que encabeza el propio decreto confiesa literalmente los <b>sesenta y tres (63) días calendario de demora</b>:",
                    ),
                    (
                        "q",
                        "«Recibido el memorial cursante a Fs. 208 – 219 vlta. en la Sala Social, Administrativa, Contenciosa y "
                        "Contenciosa Administrativa, el día lunes 21 de septiembre del año dos mil veintiséis a horas 14:45, pasa "
                        "a despacho el día lunes 23 de noviembre del año dos mil veintiséis a horas 14:30 p.m., para providenciar. "
                        "Certifico.- Sucre, 23 de noviembre de 2026. No ha lugar a la solicitud efectuada...» (Acta/Decreto SIREJ "
                        "de 23-11-2026 19:48:48, usuario RHMI1).",
                    ),
                    (
                        "p",
                        "<b>HECHO 2 — Inexistencia en SIREJ durante 70 días del Auto de Vista N° 157/2026 (11/09/2026) y entrega "
                        "informal por WhatsApp el 20/11/2026:</b> Entre el <b>04 de septiembre de 2026</b> y el <b>16 de noviembre "
                        "de 2026</b> (73 días continuos), el historial completo de actuados del sistema SIREJ registra <b>CERO (0) "
                        "actuaciones de la Sala Social Primera</b>: no figura el Auto de Vista N° 157/2026 supuestamente emitido "
                        "el <b>11 de septiembre de 2026</b> bajo relatoría de la Vocal denunciada, no figura devolución a Secretaría "
                        "de Sala, no figura cédula de notificación en casillero ni devolución al Juzgado de origen. Dicho Auto de "
                        "Vista (que además dejó en blanco el casillero de registro <i>«Reg. a Fs.»</i> en su página 4 y consignó un "
                        "error de foja refiriendo «Fs. 18» en lugar de «Fs. 181») fue remitido informalmente recién por <b>WhatsApp "
                        "el 20 de noviembre de 2026 a hrs. 08:27</b> (archivo CCF_002485), tres horas antes de sortearse un nuevo "
                        "testimonio mutilado (Fs. 131) a hrs. 11:55:19 al Vocal Dr. Erick Rodrigo Miranda Flores, generando confusión "
                        "procesal y privando a la parte de conocer y ejercer recursos en tiempo hábil.",
                    ),
                ],
            },
            {
                "title": "III. LÁMINAS DE PRUEBA DOCUMENTAL EN ESCALA DE GRISES",
                "items": [
                    (
                        "pair",
                        (
                            imgs["act394"],
                            "Lámina 1A: Decreto de 23/11/2026 (usuario RHMI1) confesando recepción 21/09/2026 14:45 y pase a despacho 23/11/2026 14:30 (63 días).",
                            imgs["wa157"],
                            "Lámina 1B: Captura WhatsApp de 20/11/2026 hrs. 08:27 comunicando informalmente AV N° 157/2026 fechado 11/09/2026 (70 días oculto en SIREJ).",
                            "EVIDENCIA 01 — CONFESIÓN DE 63 DÍAS EN ACT_394 Y COMUNICACIÓN POR WHATSAPP A 70 DÍAS",
                        ),
                    ),
                    (
                        "single",
                        (
                            imgs["av157p4"],
                            "Lámina 2: Página 4 del Auto de Vista N° 157/2026 (11/09/2026) con firma de Lic. Ma. Isabel Ruiz Hassenteufel, casillero «Reg. a Fs.» en blanco, referencia a «Fs. 18» (en vez de Fs. 181) y cero registro en SIREJ hasta el 20/11/2026.",
                            "EVIDENCIA 02 — AUTO DE VISTA N° 157/2026 CON 'REG. A FS.' EN BLANCO Y ERROR DE FOJA",
                        ),
                    ),
                ],
            },
            {
                "title": "IV. MATRIZ HEXAGONAL (ACUERDO N° 020/2018) Y SUBSUNCIÓN EN EL ARTÍCULO 187 NUM. 9 LEY N° 025",
                "items": [
                    (
                        "matrix",
                        [
                            ("QUÉ (Hecho exacto)", "Demora dolosa o negligente confesada de 63 días calendario para tramitar y providenciar un memorial de mero trámite (21/09/2026 -> 23/11/2026), sumada al ocultamiento de 70 días sin registro SIREJ del Auto de Vista N° 157/2026 (11/09/2026)."),
                            ("CÓMO (Modalidad)", "Reteniendo sin despacho ni providencia el Cargo SIREJ N° 18324008 (Fs. 208-219 vlta.) durante más de dos meses y omitiendo cargar/notificar en SIREJ el Auto de Vista N° 157/2026, enviándolo informalmente por WhatsApp el 20/11/2026."),
                            ("CUÁNDO (Fechas exactas)", "Recepción 21/09/2026 14:45 -> Providencia 23/11/2026 19:48 (63 días); vacío SIREJ de Sala Social 1ª entre el 04/09/2026 y el 16/11/2026 y envío WhatsApp 20/11/2026 08:27."),
                            ("DÓNDE (Lugar)", "Sala Social, Administrativa, Contenciosa y Contenciosa Administrativa Primera del TDJ de Chuquisaca (Sucre) y sistema SIREJ (usuaria RHMI1)."),
                            ("POR QUÉ (Nexo)", "Porque ningún despacho superior puede retener por 63 días un memorial ingresado con cargo ni sustraer del sistema SIREJ una resolución de vista por 70 días, generando indefensión y superposición irregular con el nuevo testimonio sorteado el 20/11/2026."),
                            ("ÚNICO NUMERAL TAXATIVO", "Artículo 187 numeral 9 de la Ley N° 025 del Órgano Judicial (Falta Grave: «Por demora dolosa y negligente en la admisión y tramitación de los procesos, o por incumplir los plazos procesales en providencias de mero trámite»)."),
                        ],
                    ),
                ],
            },
        ],
        "petitorio_title": "V. PETITORIO DISCIPLINARIO CONCRETO",
        "petitorio_items": [
            (
                "Por lo expuesto, al amparo de los Artículos 24, 115 Parágrafo II y 180 Parágrafo I de la CPE y los Artículos "
                "184, 187 numeral 9, 189 numeral 1, 195, 196 y 208 Parágrafo II de la Ley N° 025, pido a Su Autoridad:<br/>"
                "<b>PRIMERO.- ADMITIR</b> la presente denuncia disciplinaria autónoma <i>intuitu personae</i> contra la "
                "<b>Lic. María Isabel Ruiz Hassenteufel</b>, Vocal de la Sala Social y Administrativa Primera del TDJ de "
                "Chuquisaca, por la <b>Falta Grave prevista en el Artículo 187 numeral 9 de la Ley N° 025</b>.<br/>"
                "<b>SEGUNDO.- SANCIONAR</b> a la denunciada con la medida de <b>suspensión de funciones sin goce de haberes "
                "(Artículo 208 Parágrafo II de la Ley N° 025)</b>."
            )
        ],
        "otrosi_1": (
            "<b>OTROSÍ 1° (AUDITORÍA SIREJ DEL VACÍO 04/09–16/11/2026 E INSPECCIÓN DE LIBROS — ARTS. 183.IV.4 Y 197.I LEY 025).-</b> "
            "Solicito oficiar a Servicios Informáticos del Consejo de la Magistratura para certificar el historial completo de "
            "sesiones y registros del usuario <b>RHMI1</b> en relación al Testimonio N° 44/2026 entre el 04/09/2026 y el "
            "23/11/2026, verificando el libro copiador de Autos de Vista respecto al casillero <i>«Reg. a Fs.»</i> en blanco."
        ),
        "otrosi_2": (
            "<b>OTROSÍ 2° (REMISIÓN AL MINISTERIO PÚBLICO — ART. 188.II LEY 025).-</b> Conforme dispone el <b>Artículo 188 "
            "Parágrafo II de la Ley N° 025</b>, en caso de verificarse retardación maliciosa o inserción antedatada del "
            "Auto de Vista N° 157/2026 fuera del sistema oficial SIREJ, solicito la remisión de antecedentes al Ministerio Público."
        ),
        "otrosi_3": (
            "<b>OTROSÍ 3° (PRUEBA DOCUMENTAL Y DOMICILIO).-</b> Adjunto Decreto de 23/11/2026 (ACT_394), captura de envío "
            "WhatsApp de 20/11/2026 y copia completa del Auto de Vista N° 157/2026. Domicilio procesal en Calle Colón N° 526, "
            "P.B., Of. N° 1; Buzón SIREJ RPA N° 5571820JCSG; Ciudadanía Digital C.I. 1115682 CH. y WhatsApp +591 69674560."
        ),
    }

    return [d1, d2, d3, d4]


def render_story(spec: dict) -> list:
    flow: list = []
    flow.append(Paragraph(spec["destinatario"], ST_DEST))
    flow.append(Spacer(1, 4))
    flow += box_suma_y_cabecera(spec["ref_box"], spec["suma"])

    for sec in spec["sections"]:
        sec_head = seccion_titulo(sec["title"])
        items = sec["items"]
        if items and items[0][0] in ("pair", "single"):
            kind, payload = items[0]
            first_plate = (
                make_gray_pair_plate(*payload)
                if kind == "pair"
                else make_gray_single_plate(*payload)
            )
            # Evita título huérfano al pie de página manteniéndolo pegado a su primera lámina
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
            elif kind == "single":
                i1, c1, title = payload
                flow += make_gray_single_plate(i1, c1, title)

    flow += seccion_titulo(spec["petitorio_title"])
    for pt in spec["petitorio_items"]:
        flow.append(Paragraph(pt, ST_B))

    cierre = [
        Paragraph(spec["otrosi_1"], ST_B),
        Paragraph(spec["otrosi_2"], ST_B),
        Paragraph(spec["otrosi_3"], ST_B),
        Paragraph("Será Justicia.<br/>Sucre, 27 de noviembre de 2026.", ST_B),
        Spacer(1, 4),
        bloque_firmas_limpias(),
    ]
    flow.append(KeepTogether(cierre))
    return flow


def verify_spec_and_pdf(spec: dict, pdf_path: Path) -> None:
    """Verificación automática anti-rebote ('10110331'), tamaño A4 y escala de grises."""
    assert "10110331" not in pdf_path.name, f"10110331 en nombre de archivo: {pdf_path.name}"
    assert "10110331" not in spec["destinatario"], "10110331 en destinatario"
    assert "10110331" not in spec["ref_box"], "10110331 en ref_box"
    assert "10110331" not in spec["suma"], "10110331 en SUMA"
    assert "10110331" not in spec["petitorio_title"], "10110331 en petitorio_title"
    for p in spec["petitorio_items"]:
        assert "10110331" not in p, "10110331 en PETITORIO"
    for s in spec["sections"]:
        assert "10110331" not in s["title"], f"10110331 en título: {s['title']}"

    # Conteo total de '10110331' en el PDF completo (máximo 1 sola vez en narrativa)
    reader = PdfReader(str(pdf_path))
    full_txt = " ".join(" ".join((pg.extract_text() or "") for pg in reader.pages).split())
    count_exact = full_txt.count("interno 10110331")
    assert count_exact == 1, f"Se esperaba exactamente 1 mención discreta '(registro informático interno 10110331)' en {pdf_path.name}, halladas: {count_exact}"

    for idx, pg in enumerate(reader.pages, 1):
        w = float(pg.mediabox.width)
        h = float(pg.mediabox.height)
        assert abs(w - 595.28) < 2.0 and abs(h - 841.89) < 2.0, f"{pdf_path.name} P{idx} no es A4: {w}x{h}"


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    ROJA_DIR.mkdir(parents=True, exist_ok=True)
    TMP_DIR.mkdir(parents=True, exist_ok=True)

    # Preparar todas las láminas en escala de grises pura ('L')
    imgs = {
        "act370": render_pdf_gray_png(EV_ACT_370, 2, "01_act370_p2", scale=2.1),
        "act386": render_pdf_gray_png(EV_ACT_386, 1, "02_act386_p1", scale=2.1),
        "cas258": render_pdf_gray_png(EV_CAS_258, 1, "03_cas258_p1", scale=2.1),
        "docext": to_gray_png(EV_DOC_EXT_PNG, "04_doc_ext_sirej", max_w=1500),
        "auto27": to_gray_png(EV_AUTO_27_NOV_JPG, "05_auto_27_nov", max_w=1400),
        "cargo18551905": to_gray_png(EV_CARGO_18551905_JPG, "06_cargo_18551905", max_w=1400),
        "tarragap2": to_gray_png(EV_TARRAGA_P2_JPG, "07_tarraga_p2_sin_firma", max_w=1400),
        "act377": render_pdf_gray_png(EV_ACT_377, 1, "08_act377_p1", scale=2.1),
        "act394": render_pdf_gray_png(EV_ACT_394, 1, "09_act394_p1", scale=2.1),
        "wa157": to_gray_png(EV_WA_AV157_JPG, "10_wa_av157", max_w=1200),
        "av157p4": render_pdf_gray_png(AV_157_PDF, 4, "11_av157_p4", scale=2.1),
    }

    # Verificar que todas las imágenes temporales sean estrictamente modo 'L' (escala de grises)
    for k, p in imgs.items():
        with Image.open(p) as im:
            assert im.mode == "L", f"Imagen {k} no está en escala de grises: {im.mode}"

    specs = build_specs(imgs)
    for spec in specs:
        fname = spec["filename"]
        pdf_bytes = build_a4_pdf_bytes(render_story(spec), fname, spec["cintilla_p2"])

        p_roja = ROJA_DIR / f"{fname}.pdf"
        p_out = OUT_DIR / f"{fname}.pdf"
        p_docx = OUT_DIR / f"{fname}.docx"

        p_roja.write_bytes(pdf_bytes)
        p_out.write_bytes(pdf_bytes)
        build_docx_file(spec, p_docx)

        verify_spec_and_pdf(spec, p_roja)
        verify_spec_and_pdf(spec, p_out)

        n_pages = len(PdfReader(str(p_roja)).pages)
        print(f"[OK] {fname}.pdf -> {n_pages} págs A4 | {p_roja.stat().st_size/1024:.1f} KB")
        print(f"     Carpeta Roja : {p_roja}")
        print(f"     Respaldo PDF : {p_out}")
        print(f"     Editable DOCX: {p_docx}")


if __name__ == "__main__":
    main()
