#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
construir_incidente_saneamiento_personeria_bga_bisa_03dic2026.py

Genera el paquete forense integral (3 piezas coordinadas) del:
  INCIDENTE PREVIO DE SANEAMIENTO PROCESAL DE ORDEN PÚBLICO, ACREDITACIÓN REGISTRAL SEPREC
  Y CONTROL DE PERSONERÍA / LEGITIMACIÓN COMO CONDICIÓN PREVIA E INELUDIBLE (SINE QUA NON)
  PARA PROSEGUIR EN EL PROCESO — FRENTE A LA CONCURRENCIA DE BANCO GANADERO S.A. Y BANCO BISA S.A.

Piezas generadas:
  01. JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 7 DE SUCRE — NUREJ 10147359 (Exp. N° 90/2023)
      (Banco Ganadero S.A. [DENUNCIANTE] con Poder 365/2020 revocado 20/05/2025 +
       Banco BISA S.A. [TERCERO] acéfalo en Sucre sin representante inscrito en SEPREC +
       ediciones SIREJ 02/12/2026 por KEJQ0 + parte anónima «OCUPANTE Y POSEEDOR DE NOMBRE O RASGOS:» +
       Sra. Lucía Vargas Sandoval mal rotulada como DENUNCIANTE).
  02. SALA CIVIL, COMERCIAL Y SOCIAL SEGUNDA DEL TDJ CHUQUISACA — NUREJ 10147359 (Reg. Sala fs. 3346-3352)
      (Control oficioso en alzada Art. 17.I Ley 025 y Art. 106.I CPC + invalidez de memorial 18610753
       suscrito con Poder 365/2020 revocado + saneamiento previo de legitimación de ambos bancos y partes).
  03. JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 14 DE SUCRE — NUREJ 10137920 (devuelto de Sala Civil 2ª el 01/12/2026)
      (Espejo cruzado exacto: Banco BISA S.A. [DENUNCIANTE] con Martha Liliana Pradel Caballero dada de baja
       el 17/04/2026 y Bellido/Romay Poder 29/2026 con CERO registros en SEPREC 1199706/2026 +
       Banco Ganadero [TERCERO] sin representante acreditado y Poder 365/2020 revocado +
       ejecución del Punto 2 del Auto Simple N° 1261 de 28/10/2026 fs. 539).

Salidas:
  - /Users/kuchimac/CONSORCIO_SIREJ_MASTER/21_SANEAMIENTO_PERSONERIA_GANADERO_Y_BISA_03DIC2026/
      01_PDF_A4_FIRMADOS_SIREJ_MENOR_2MB/   (3 PDFs A4 B/N firmados + Dossier 7 láminas, < 2.0 MB c/u)
      02_PDF_A4_LIMPIOS_CARPETA_ROJA/       (3 PDFs A4 B/N limpios p/ firma autógrafa + Dossier 7 láminas)
      03_WORD_DOCX_EDITABLES/               (3 .docx editables tamaño A4)
      04_TEXTOS_COMPLETOS_MD/               (3 .md íntegros 100% completos)
  - Copia directa de los 3 ejemplares limpios A4 a:
      /Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS/
  - JSON listo para persistencia obligatoria en cerebro_sirej.db vía memoria_modelos_db.py.
"""

from __future__ import annotations

import hashlib
import io
import json
import re
from datetime import datetime
from pathlib import Path

import pypdfium2 as pdfium
from PIL import Image, ImageOps
from pypdf import PdfReader, PdfWriter
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import (
    BaseDocTemplate,
    Frame,
    HRFlowable,
    Image as RLImage,
    KeepTogether,
    PageBreak,
    PageTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
)

W, H = A4
BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
ROJA_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
OUT_ROOT = BASE / "21_SANEAMIENTO_PERSONERIA_GANADERO_Y_BISA_03DIC2026"
OUT_FIRMADOS = OUT_ROOT / "01_PDF_A4_FIRMADOS_SIREJ_MENOR_2MB"
OUT_AUTOGRAFOS = OUT_ROOT / "02_PDF_A4_LIMPIOS_CARPETA_ROJA"
OUT_DOCX = OUT_ROOT / "03_WORD_DOCX_EDITABLES"
OUT_TEXTOS = OUT_ROOT / "04_TEXTOS_COMPLETOS_MD"
ART_DIR = Path("/Users/kuchimac/.gemini/antigravity/brain/ed003785-207e-4215-a01a-99e6344f163a")

# Fuentes documentales verificadas en disco (Cero invención — Gate G1/G3)
IMG_SIREJ_1 = ART_DIR / ".user_uploaded/media_1796276940951_b38174b3.png"
IMG_SIREJ_2 = ART_DIR / ".user_uploaded/media_1796276940950_60f34eff.png"
PDF_BGA_50 = Path("/Users/kuchimac/Desktop/analisis ganadero/24 DE JUNIO/01_SEPREC_1199780_2026_QR_9W29XVMAN6_BANCO_GANADERO_50_HOJAS.pdf")
PDF_BGA_MAT = Path("/Users/kuchimac/Desktop/analisis ganadero/24 DE JUNIO/02_SEPREC_MATRICULA_1028421024_VENCIDA_31_MAY_2023_BANCO_GANADERO.pdf")
PDF_BISA_4P = Path(
    "/Users/kuchimac/Desktop/Nueva carpeta con ítems/PARA IMPRIMIR LOS DOCUMENTOS/"
    "00_PAQUETES_ORDENADOS_CON_PRUEBAS_Y_CARGOS_26_NOV_2026/"
    "01_BANCO_BISA_NUREJ_10137920__SALA_CIVIL_2DA_Y_JUZGADO_14_FIRMADOS_CON_PRUEBAS/"
    "03_PRUEBAS_DOCUMENTALES_Y_QR_INDIVIDUALES_NUMERADAS/"
    "Prueba_02__Certificado_Especifico_SEPREC_1199706_2026_Banco_BISA_QR_6MN94L5MM5_4_fs.pdf"
)
PDF_J14_DOSSIER = BASE / "04_EXPEDIENTES_ACTUALIZADOS/01_CIVIL_BANCARIO/10137920_BISA_J14/00_DOSSIER_OFICIAL_SIREJ_10137920_BISA_J14.pdf"

SIG_TAPIA_SRC = BASE / "00_ANEXOS_QR/firmas_escaneadas/clean_tapia_firma_huella.png"
SIG_ABOG_SRC = BASE / "00_ANEXOS_QR/firmas_escaneadas/clean_abogado_saavedra_sello.png"

# Estilos forenses A4 (12,5 pt cuerpo, blanco, negro y escala de grises estricta)
st_nurej_box = ParagraphStyle(
    "NB",
    fontName="Helvetica-Bold",
    fontSize=12.8,
    leading=16.2,
    alignment=TA_LEFT,
    backColor=colors.HexColor("#EFEFEF"),
    borderColor=colors.black,
    borderWidth=0.7,
    borderPadding=(5, 7, 5, 7),
    spaceAfter=8,
)
st_dest = ParagraphStyle("D", fontName="Helvetica-Bold", fontSize=12.8, leading=16.2, spaceAfter=6)
st_meta = ParagraphStyle("M", fontName="Helvetica", fontSize=11.4, leading=14.6, spaceAfter=3)
st_suma = ParagraphStyle(
    "S",
    fontName="Helvetica-Bold",
    fontSize=11.8,
    leading=15.2,
    alignment=TA_JUSTIFY,
    backColor=colors.HexColor("#F4F4F4"),
    borderColor=colors.HexColor("#333333"),
    borderWidth=0.5,
    borderPadding=(6, 7, 6, 7),
    spaceBefore=4,
    spaceAfter=8,
)
st_h = ParagraphStyle(
    "H",
    fontName="Helvetica-Bold",
    fontSize=12.2,
    leading=15.6,
    alignment=TA_LEFT,
    backColor=colors.HexColor("#EAEAEA"),
    borderPadding=(4, 6, 4, 6),
    spaceBefore=9,
    spaceAfter=5,
)
st_sub = ParagraphStyle(
    "SUB",
    fontName="Helvetica-Bold",
    fontSize=12.2,
    leading=15.8,
    alignment=TA_LEFT,
    spaceBefore=6,
    spaceAfter=4,
)
st_b = ParagraphStyle("B", fontName="Helvetica", fontSize=12.5, leading=16.2, alignment=TA_JUSTIFY, spaceAfter=6)
st_q = ParagraphStyle(
    "Q",
    parent=st_b,
    leftIndent=0.75 * cm,
    rightIndent=0.35 * cm,
    fontName="Helvetica-Oblique",
    fontSize=11.7,
    leading=15.0,
    spaceAfter=6,
)
st_tbl_h = ParagraphStyle("TH", fontName="Helvetica-Bold", fontSize=9.3, leading=11.5, alignment=TA_CENTER)
st_tbl_c = ParagraphStyle("TC", fontName="Helvetica", fontSize=9.0, leading=11.3, alignment=TA_LEFT)
st_cap = ParagraphStyle("C", fontName="Helvetica-Bold", fontSize=8.8, leading=11.2, alignment=TA_CENTER)
st_sig = ParagraphStyle("G", fontName="Helvetica-Bold", fontSize=9.3, leading=11.8, alignment=TA_CENTER)


def strip_tags(txt: str) -> str:
    t = re.sub(r"<br\s*/?>", "\n", txt)
    t = re.sub(r"</?(?:b|i|u|font)[^>]*>", "", t)
    return t.replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">").strip()


def render_pdf_gray_jpg(pdf_path: Path, page_1based: int, out_jpg: Path, scale: float = 1.25, quality: int = 58, max_px: int = 1120) -> Path:
    doc = pdfium.PdfDocument(str(pdf_path))
    pil = doc[page_1based - 1].render(scale=scale).to_pil().convert("L")
    pil = ImageOps.autocontrast(pil, cutoff=1)
    if max(pil.size) > max_px:
        if pil.height >= pil.width:
            pil = pil.resize((int(pil.width * max_px / pil.height), max_px), Image.Resampling.LANCZOS)
        else:
            pil = pil.resize((max_px, int(pil.height * max_px / pil.width)), Image.Resampling.LANCZOS)
    pil.save(out_jpg, format="JPEG", quality=quality, optimize=True)
    return out_jpg


def prepare_png_gray_jpg(src: Path, out_jpg: Path, quality: int = 66, max_px: int = 1180) -> Path:
    with Image.open(src) as im:
        rgba = im.convert("RGBA")
        bg = Image.new("RGB", rgba.size, (255, 255, 255))
        bg.paste(rgba, mask=rgba.split()[3])
        g = ImageOps.autocontrast(bg.convert("L"), cutoff=1)
        if max(g.size) > max_px:
            if g.width >= g.height:
                g = g.resize((max_px, int(g.height * max_px / g.width)), Image.Resampling.LANCZOS)
            else:
                g = g.resize((int(g.width * max_px / g.height), max_px), Image.Resampling.LANCZOS)
        g.save(out_jpg, format="JPEG", quality=quality, optimize=True)
    return out_jpg


def rl_img_fit(img_path: Path, max_w: float, max_h: float) -> RLImage:
    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = min(max_w / float(iw), max_h / float(ih))
    return RLImage(str(img_path), width=iw * ratio, height=ih * ratio)


def make_pair_side_by_side(img1: Path, cap1: str, img2: Path, cap2: str, max_w_cm: float = 7.1, max_h_cm: float = 16.5) -> KeepTogether:
    t = Table(
        [
            [rl_img_fit(img1, max_w_cm * cm, max_h_cm * cm), rl_img_fit(img2, max_w_cm * cm, max_h_cm * cm)],
            [Paragraph(cap1, st_cap), Paragraph(cap2, st_cap)],
        ],
        colWidths=[7.4 * cm, 7.4 * cm],
    )
    t.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, 0), "MIDDLE"),
        ("VALIGN", (0, 1), (-1, 1), "TOP"),
        ("BOX", (0, 0), (0, 0), 0.4, colors.HexColor("#777777")),
        ("BOX", (1, 0), (1, 0), 0.4, colors.HexColor("#777777")),
        ("LEFTPADDING", (0, 0), (-1, -1), 3),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    return KeepTogether([t])


def build_pdf_bytes(flowables: list, cintilla_p2: str, doc_title: str, start_as_p2: bool = False) -> bytes:
    buf = io.BytesIO()
    doc = BaseDocTemplate(buf, pagesize=A4, title=doc_title)
    # Pág. 1: 5,0 cm superior totalmente libre para sello/código SIREJ; 3,0 cm laterales e inferior
    f1 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 5.0 * cm - 3.0 * cm, id="f1", leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
    # Pág. 2+: 4,6 cm superior (~3,7 cm blanco puro arriba antes de cintilla NUREJ); 3,0 cm laterales e inferior
    f2 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 4.6 * cm - 3.0 * cm, id="f2", leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)

    def on_page(c, d):
        c.saveState()
        c.setLineWidth(0.5)
        c.setStrokeColor(colors.black)
        c.line(3.0 * cm, 2.35 * cm, W - 3.0 * cm, 2.35 * cm)
        c.setFont("Helvetica", 10.5)
        c.drawCentredString(W / 2.0, 1.75 * cm, str(d.page))
        if d.page > 1 or start_as_p2:
            c.setFont("Helvetica-Bold", 7.4)
            c.drawString(3.0 * cm, H - 4.05 * cm, cintilla_p2)
            c.line(3.0 * cm, H - 4.22 * cm, W - 3.0 * cm, H - 4.22 * cm)
        c.restoreState()

    if start_as_p2:
        doc.addPageTemplates([PageTemplate(id="P2", frames=[f2], onPage=on_page)])
    else:
        doc.addPageTemplates([
            PageTemplate(id="P1", frames=[f1], onPage=on_page, autoNextPageTemplate="P2"),
            PageTemplate(id="P2", frames=[f2], onPage=on_page),
        ])
    doc.build(flowables)
    return buf.getvalue()


def bloque_firmas_civil(con_firmas: bool, sig_t: Path, sig_a: Path) -> KeepTogether:
    if con_firmas:
        row_img = [rl_img_fit(sig_t, 5.0 * cm, 2.2 * cm), rl_img_fit(sig_a, 5.1 * cm, 2.2 * cm)]
    else:
        row_img = [Spacer(5.0 * cm, 2.2 * cm), Spacer(5.1 * cm, 2.2 * cm)]

    t = Table(
        [
            row_img,
            [
                Paragraph(
                    "DR. IGNACIO PASTOR TAPIA VARGAS<br/>"
                    "C.I. N° 1115682 CH. — IMPETRANTE / EJECUTADO<br/>"
                    "Ciudadanía Digital: C.I. 1115682 · WhatsApp: +591 69674560",
                    st_sig,
                ),
                Paragraph(
                    "DR. JULIO CÉSAR SAAVEDRA GONZALES<br/>"
                    "ABOGADO PATROCINANTE TITULAR<br/>"
                    "Matrícula RPA N° 5571820JCSG — ICACH N° 4582",
                    st_sig,
                ),
            ],
        ],
        colWidths=[7.4 * cm, 7.4 * cm],
    )
    t.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, 0), "BOTTOM"),
        ("LINEABOVE", (0, 1), (0, 1), 0.6, colors.black),
        ("LINEABOVE", (1, 1), (1, 1), 0.6, colors.black),
        ("TOPPADDING", (0, 1), (-1, 1), 4),
        ("BOTTOMPADDING", (0, 1), (-1, 1), 4),
    ]))
    return KeepTogether([t])


def tabla_control_legitimacion(modo: str) -> Table:
    """Cuadro sinóptico forense de legitimación y personería de los sujetos intervinientes."""
    rows = [
        [
            Paragraph("<b>SUJETO / ROL EN SIREJ</b>", st_tbl_h),
            Paragraph("<b>DEFECTO REGISTRAL / PROCESAL VERIFICADO</b>", st_tbl_h),
            Paragraph("<b>CONDICIÓN PREVIA EXIGIDA (SINE QUA NON)</b>", st_tbl_h),
        ],
        [
            Paragraph(
                "<b>BANCO GANADERO S.A.</b><br/>"
                + ("<i>DENUNCIANTE</i> en 10147359<br/>(rotulado «BANCO GANDERO S,A»)<br/><i>TERCERO</i> en 10137920"
                   if modo != "J14" else
                   "<i>TERCERO</i> en 10137920<br/>(sin representante en SIREJ)<br/><i>DENUNCIANTE</i> en 10147359"),
                st_tbl_c,
            ),
            Paragraph(
                "1) <b>Matrícula 1028421024</b> vencida el <b>31/05/2023</b> (Cert. 208414/2022, QR U65DHJSRAA; 42 días caduca al demandar 12/07/2023; <b>722 días</b> sin actualizar hasta 22/05/2025, SEPREC 1199780/2026 Pág. 49).<br/>"
                "2) <b>Poder N° 365/2020 REVOCADO EXPRESAMENTE el 20/05/2025</b> (E.P. 334/2025, Libro 13 Reg. 382837–382838, Pág. 40).<br/>"
                "3) Infracción de firma conjunta copulativa «Y» hasta el 26/02/2026 (Págs. 23, 36 y 45).",
                st_tbl_c,
            ),
            Paragraph(
                "Presentar en 72h: (a) Matrícula SEPREC vigente; (b) Poder vigente efectivamente <b>inscrito en SEPREC</b> con facultades vigentes; (c) Saneamiento/nulidad de todo actuado posterior a la revocatoria del <b>20/05/2025</b> (incluida subasta 13/04/2026, liquidación fs. 1807 y memorial 18610753).",
                st_tbl_c,
            ),
        ],
        [
            Paragraph(
                "<b>BANCO BISA S.A.</b><br/>"
                + ("<i>TERCERO</i> en 10147359<br/>(0 representantes registrados)<br/><i>DENUNCIANTE</i> en 10137920"
                   if modo != "J14" else
                   "<i>DENUNCIANTE</i> en 10137920<br/>(con Pradel dada de baja)<br/><i>TERCERO</i> en 10147359"),
                st_tbl_c,
            ),
            Paragraph(
                "1) <b>Cert. Específico SEPREC N° 1199706/2026 (QR 6MN94L5MM5, 06/11/2026):</b> En la actualización de 17/04/2026 (Reg. 2572290) <b>cesó/salió Martha Liliana Pradel Caballero</b> (baja que opera revocatoria tácita bajo Cláusula 5.1 Poder 185/2018).<br/>"
                "2) En los <b>78 registros activos (73 representantes)</b> de SEPREC <b>NO figuran Juan Rodrigo Bellido Conchari ni María Eugenia Romay Flores</b> (Poder 29/2026 inoponible a terceros, Arts. 29.5, 30, 31 y 165 C.Com.).<br/>"
                "3) Omisión de acreditar matrícula actualizada en obrados (Art. 33 C.Com.) y contradicción en fs. 513 (J14°).",
                st_tbl_c,
            ),
            Paragraph(
                "Presentar en 72h: (a) Matrícula actualizada en obrados (Art. 33 C.Com.); (b) Poder vigente <b>debidamente inscrito en SEPREC</b> (verificable por QR) a nombre de sus comparecientes en Sucre; (c) Título concreto de interés legítimo y legitimación causal en el expediente.",
                st_tbl_c,
            ),
        ],
        [
            Paragraph(
                "<b>PARTE ANÓNIMA Y TERCEROS EN SIREJ</b><br/>"
                "• «OCUPANTE Y POSEEDOR DE NOMBRE O RASGOS:»<br/>"
                "• Sra. Lucía Vargas Sandoval (80 años)<br/>"
                "• Adjudicataria / Otros terceros",
                st_tbl_c,
            ),
            Paragraph(
                "1) Registro irregular en SIREJ de una parte anónima («OCUPANTE Y POSEEDOR DE NOMBRE O RASGOS:», fs. 3614) coexistiendo contradictoriamente con las ocupantes plenamente identificadas <b>Yoselin Rosales Balcázar</b> y las niñas <b>A.G.R. (5 años)</b> y <b>C.A.R. (16 años)</b> (Cargo DNA 4301).<br/>"
                "2) <b>Sra. Lucía Vargas Sandoval</b> (80 años, discapacidad, Acreedora Preferente Asiento B-2 $us. 50.000,00) mal clasificada como «DENUNCIANTE».<br/>"
                "3) Terceros (Miranda Canaviri, Pinto Cueto, Medrano Chamoso) sin depuración de legitimación ni notificaciones uniformes.",
                st_tbl_c,
            ),
            Paragraph(
                "1) Depuración inmediata de la Lista Partes SIREJ suprimiendo la parte anónima de fs. 3614 y corrigiendo el rol de <b>Sra. Lucía Vargas Sandoval</b> (Art. 427.III–IV CPC y Arts. 67–71 CPE).<br/>"
                "2) Verificación individual de título y personería de todo tercero interviniente antes de cualquier diligencia ejecutiva o desapoderamiento.",
                st_tbl_c,
            ),
        ],
    ]
    t = Table(rows, colWidths=[3.7 * cm, 6.2 * cm, 5.1 * cm], repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#DCDCDC")),
        ("GRID", (0, 0), (-1, -1), 0.45, colors.black),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    return t


def build_dossier_7_laminas(tmp: Path) -> tuple[Path, list[str]]:
    """Construye el Dossier Probatorio Compacto de 7 Láminas en escala de grises (< 1.25 MB)."""
    im_sirej_1 = prepare_png_gray_jpg(IMG_SIREJ_1, tmp / "lam01_sirej_a.jpg", quality=62, max_px=1150)
    im_sirej_2 = prepare_png_gray_jpg(IMG_SIREJ_2, tmp / "lam01_sirej_b.jpg", quality=62, max_px=1150)

    im_bga_m1 = render_pdf_gray_jpg(PDF_BGA_MAT, 1, tmp / "lam02_bga_mat1.jpg", scale=1.18, quality=54, max_px=1000)
    im_bga_m2 = render_pdf_gray_jpg(PDF_BGA_MAT, 2, tmp / "lam02_bga_mat2.jpg", scale=1.18, quality=54, max_px=1000)

    im_bga_p1 = render_pdf_gray_jpg(PDF_BGA_50, 1, tmp / "lam03_bga_p1.jpg", scale=1.18, quality=54, max_px=1000)
    im_bga_p40 = render_pdf_gray_jpg(PDF_BGA_50, 40, tmp / "lam03_bga_p40.jpg", scale=1.24, quality=58, max_px=1040)

    im_bga_p45 = render_pdf_gray_jpg(PDF_BGA_50, 45, tmp / "lam04_bga_p45.jpg", scale=1.20, quality=56, max_px=1020)
    im_bga_p49 = render_pdf_gray_jpg(PDF_BGA_50, 49, tmp / "lam04_bga_p49.jpg", scale=1.20, quality=56, max_px=1020)

    im_bisa_p1 = render_pdf_gray_jpg(PDF_BISA_4P, 1, tmp / "lam05_bisa_p1.jpg", scale=1.12, quality=52, max_px=980)
    im_bisa_p2 = render_pdf_gray_jpg(PDF_BISA_4P, 2, tmp / "lam05_bisa_p2.jpg", scale=1.12, quality=52, max_px=980)

    im_bisa_p3 = render_pdf_gray_jpg(PDF_BISA_4P, 3, tmp / "lam06_bisa_p3.jpg", scale=1.12, quality=52, max_px=980)
    im_bisa_p4 = render_pdf_gray_jpg(PDF_BISA_4P, 4, tmp / "lam06_bisa_p4.jpg", scale=1.15, quality=54, max_px=1000)

    im_j14 = render_pdf_gray_jpg(PDF_J14_DOSSIER, 1, tmp / "lam07_j14_sirej.jpg", scale=1.18, quality=56, max_px=1020)

    flow = []

    # LÁMINA 01: Capturas oficiales SIREJ Lista Partes 10147359
    flow.append(KeepTogether([
        Paragraph(
            "LÁMINA PROBATORIA 01 DE 7 — CAPTURA OFICIAL SIREJ «LISTA PARTES» DEL NUREJ 10147359 (02/12/2026)<br/>"
            "Concurrencia de BANCO GANDERO S,A (con ex-apoderados revocados), BANCO BISA S.A. (TERCERO sin representante), "
            "Sra. Lucía Vargas Sandoval (mal rotulada como DENUNCIANTE) y la parte anónima «OCUPANTE Y POSEEDOR DE NOMBRE O RASGOS:»",
            st_cap,
        ),
        Spacer(1, 6),
        rl_img_fit(im_sirej_2, 14.8 * cm, 8.8 * cm),
        Spacer(1, 8),
        rl_img_fit(im_sirej_1, 14.8 * cm, 8.8 * cm),
    ]))
    flow.append(PageBreak())

    # LÁMINA 02: Banco Ganadero Matrícula vencida 31/05/2023 (QR U65DHJSRAA)
    flow.append(KeepTogether([
        Paragraph(
            "LÁMINA PROBATORIA 02 DE 7 — CERTIFICADO SEPREC ACTUALIZACIÓN DE MATRÍCULA N° 208414/2022 (QR: U65DHJSRAA)<br/>"
            "BANCO GANADERO S.A. (Matrícula 1028421024): «VIGENTE HASTA 31/05/2023» — 42 DÍAS CADUCA AL DEMANDAR EL 12/07/2023 "
            "(Presentada también bajo Cargo SIREJ-WEB N° 18637257 de 02/12/2026 a hrs. 15:48:35)",
            st_cap,
        ),
        Spacer(1, 6),
        make_pair_side_by_side(
            im_bga_m1, "Pág. 1/2 — Matrícula 1028421024 y 6 representantes estatutarios (sin Rivero ni Avendaño)",
            im_bga_m2, "Pág. 2/2 — Vigencia expresa hasta 31/05/2023 y Código QR Estatal U65DHJSRAA",
        ),
    ]))
    flow.append(PageBreak())

    # LÁMINA 03: Banco Ganadero SEPREC 1199780/2026 Págs. 1 y 40 (Revocatoria Poder 365/2020)
    flow.append(KeepTogether([
        Paragraph(
            "LÁMINA PROBATORIA 03 DE 7 — CERTIFICADO ESPECÍFICO SEPREC N° 1199780/2026 (QR: 9W29XVMAN6 · 06/11/2026)<br/>"
            "BANCO GANADERO S.A.: Portada (Pág. 1/50) y Pág. 40/50 — REVOCATORIA EXPRESA DEL PODER N° 365/2020 "
            "(E.P. N° 334/2025, Libro 13 Reg. 382837 y 382838, INSCRITA EL 20 DE MAYO DE 2025 — 11 MESES ANTES DEL REMATE)",
            st_cap,
        ),
        Spacer(1, 6),
        make_pair_side_by_side(
            im_bga_p1, "Pág. 1/50 — Encabezado Oficial SEPREC 1199780/2026 (Trámite 254699/2026 · QR 9W29XVMAN6)",
            im_bga_p40, "Pág. 40/50 — Testimonio de Revocatoria N° 334/2025 del Poder N° 365/2020 (20/05/2025)",
        ),
    ]))
    flow.append(PageBreak())

    # LÁMINA 04: Banco Ganadero SEPREC 1199780/2026 Págs. 45 y 49 (Y/O 26/02/2026 y 722 días sin matrícula)
    flow.append(KeepTogether([
        Paragraph(
            "LÁMINA PROBATORIA 04 DE 7 — CERTIFICADO ESPECÍFICO SEPREC N° 1199780/2026 (QR: 9W29XVMAN6 · PÁGS. 45 Y 49/50)<br/>"
            "Pág. 45: Poder N° 29/2026 inscrito recién el 26/02/2026 (primera introducción del disyuntivo «Y/O», confesión registral del defecto previo) · "
            "Pág. 49: Libro 21 acreditando 722 DÍAS CONTINUOS sin actualización de matrícula (31/05/2023 a 22/05/2025)",
            st_cap,
        ),
        Spacer(1, 6),
        make_pair_side_by_side(
            im_bga_p45, "Pág. 45/50 — Reg. 837398 (26/02/2026): recién introduce cláusula «Y/O» (no apersonado en 10147359)",
            im_bga_p49, "Pág. 49/50 — Libro 21: vacío registral 2023–2025 (722 días continuos sin actualización)",
        ),
    ]))
    flow.append(PageBreak())

    # LÁMINA 05: Banco BISA SEPREC 1199706/2026 Págs. 1 y 2 (Baja Pradel 17/04/2026 + 0 registros Bellido/Romay)
    flow.append(KeepTogether([
        Paragraph(
            "LÁMINA PROBATORIA 05 DE 7 — CERTIFICADO ESPECÍFICO SEPREC N° 1199706/2026 (QR: 6MN94L5MM5 · 06/11/2026)<br/>"
            "BANCO BISA S.A. (Matrícula 1020149020 · Págs. 1 y 2 de 4): Actualización 17/04/2026 (Reg. 2572290) con EXCLUSIÓN de "
            "Martha Liliana Pradel Caballero y nómina de 73 representantes inscritos sin Bellido Conchari ni Romay Flores",
            st_cap,
        ),
        Spacer(1, 6),
        make_pair_side_by_side(
            im_bisa_p1, "Pág. 1/4 — Cert. Específico SEPREC 1199706/2026 (Trámite 254645/2026 · 78 registros)",
            im_bisa_p2, "Pág. 2/4 — Nómina oficial SEPREC de representantes legales vigentes de Banco BISA S.A.",
        ),
    ]))
    flow.append(PageBreak())

    # LÁMINA 06: Banco BISA SEPREC 1199706/2026 Págs. 3 y 4 (Cierre y QR 6MN94L5MM5)
    flow.append(KeepTogether([
        Paragraph(
            "LÁMINA PROBATORIA 06 DE 7 — CERTIFICADO ESPECÍFICO SEPREC N° 1199706/2026 (QR: 6MN94L5MM5 · PÁGS. 3 Y 4 DE 4)<br/>"
            "BANCO BISA S.A.: Cierre íntegro de los 78 registros activos y Código QR Estatal verificable en 3 segundos en "
            "https://miempresa.seprec.gob.bo — CERO inscripciones para Juan Rodrigo Bellido Conchari y María Eugenia Romay Flores (Poder 29/2026)",
            st_cap,
        ),
        Spacer(1, 6),
        make_pair_side_by_side(
            im_bisa_p3, "Pág. 3/4 — Continuación nómina oficial SEPREC (ausencia absoluta de Bellido y Romay)",
            im_bisa_p4, "Pág. 4/4 — Cierre registral al 06/11/2026 y Código QR Estatal SEPREC 6MN94L5MM5",
        ),
    ]))
    flow.append(PageBreak())

    # LÁMINA 07: Dossier oficial SIREJ NUREJ 10137920 (Cruce inverso BISA + Banco Ganadero)
    flow.append(KeepTogether([
        Paragraph(
            "LÁMINA PROBATORIA 07 DE 7 — FICHA OFICIAL SIREJ DEL EXPEDIENTE ESPEJO NUREJ 10137920 (JUZGADO 14° CIVIL)<br/>"
            "Acreditación del cruce procesal recíproco: BANCO BISA S.A. [DENUNCIANTE] con MARTHA LILIANA PRADEL CABALLERO "
            "(dada de baja en SEPREC el 17/04/2026) y BANCO GANADERO [TERCERO] sin representante acreditado",
            st_cap,
        ),
        Spacer(1, 6),
        rl_img_fit(im_j14, 14.6 * cm, 19.6 * cm),
    ]))

    out_pdf = tmp / "dossier_7_laminas_bga_bisa_compacto.pdf"
    out_pdf.write_bytes(
        build_pdf_bytes(
            flow,
            "DOSSIER PROBATORIO QR — SANEAMIENTO PROCESAL Y PERSONERÍA BANCO GANADERO S.A. Y BANCO BISA S.A.",
            "DOSSIER PROBATORIO 7 LAMINAS SANEAMIENTO BGA Y BISA",
            start_as_p2=True,
        )
    )
    lista_laminas = [
        "Lámina 01: Capturas Oficiales SIREJ «Lista Partes» NUREJ 10147359 (02/12/2026).",
        "Lámina 02: Certificado SEPREC Matrícula N° 208414/2022 Banco Ganadero S.A. (QR: U65DHJSRAA · vencida 31/05/2023; Cargo SIREJ 18637257).",
        "Lámina 03: Certificado Específico SEPREC N° 1199780/2026 Banco Ganadero S.A. (QR: 9W29XVMAN6 · Págs. 1 y 40: revocatoria Poder 365/2020 el 20/05/2025).",
        "Lámina 04: Certificado Específico SEPREC N° 1199780/2026 Banco Ganadero S.A. (QR: 9W29XVMAN6 · Págs. 45 y 49: cláusula «Y/O» 26/02/2026 y 722 días sin matrícula).",
        "Lámina 05: Certificado Específico SEPREC N° 1199706/2026 Banco BISA S.A. (QR: 6MN94L5MM5 · Págs. 1 y 2: baja Pradel Caballero 17/04/2026 y nómina SEPREC).",
        "Lámina 06: Certificado Específico SEPREC N° 1199706/2026 Banco BISA S.A. (QR: 6MN94L5MM5 · Págs. 3 y 4: 0 registros para Bellido/Romay Poder 29/2026).",
        "Lámina 07: Ficha Oficial SIREJ del expediente espejo NUREJ 10137920 (Juzgado 14° Civil — cruce inverso Banco BISA S.A. y Banco Ganadero S.A.).",
    ]
    return out_pdf, lista_laminas


PIEZAS = [
    {
        "orden": 1,
        "modo": "J7",
        "slug": "JUZGADO_7_CIVIL",
        "prefijo_roja": "ENVIAR_AL_JUZGADO_7_CIVIL_SUCRE",
        "prefijo_firmado": "01_JUZGADO_7_CIVIL",
        "nurej": "10147359",
        "idunidad": "18266007",
        "caja_nurej": (
            "NUREJ: 10147359 &nbsp;|&nbsp; EXPEDIENTE N° 90/2023 &nbsp;|&nbsp; PROCESO EJECUTIVO<br/>"
            "JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 7 DE SUCRE (CONEXO EN ALZADA SALA CIVIL 2ª REG. FS. 3346–3352)"
        ),
        "cintilla": "NUREJ: 10147359 | JUZGADO 7° CIVIL SUCRE | INCIDENTE PREVIO DE SANEAMIENTO PROCESAL Y PERSONERÍA (BGA Y BISA)",
        "destinatario": "SEÑORA JUEZA PÚBLICO CIVIL Y COMERCIAL N° 7 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
        "exordio_especifico": (
            "<b>IGNACIO PASTOR TAPIA VARGAS</b>, mayor de edad, hábil por derecho, con C.I. N° 1115682 Ch., médico cirujano, "
            "vecino de esta ciudad, con domicilio procesal y telemático debidamente señalado en obrados, dentro del proceso "
            "ejecutivo seguido bajo el <b>NUREJ 10147359 (Expediente N° 90/2023)</b>, ante las altas consideraciones de su probidad, "
            "con el mayor respeto digo, expongo antecedentes sobrevenidos y promuevo el presente <b>INCIDENTE PREVIO DE SANEAMIENTO "
            "PROCESAL DE ORDEN PÚBLICO, ACREDITACIÓN REGISTRAL SEPREC Y CONTROL DE PERSONERÍA / LEGITIMACIÓN COMO CONDICIÓN PREVIA "
            "E INELUDIBLE (SINE QUA NON) PARA PROSEGUIR EN EL PROCESO</b>:"
        ),
        "hecho_detonante": (
            "Conforme acredita la consulta pública oficial del Sistema Integrado de Registro Judicial (SIREJ) y las <b>Láminas "
            "Probatorias 01 y 02</b> adjuntas, en fecha <b>martes 02 de diciembre de 2026 entre hrs. 08:08:19 y 08:19:38</b>, "
            "la funcionaria judicial identificada con el código <b>KEJQ0</b> ejecutó seis (6) operaciones consecutivas sobre el "
            "expediente digital <b>NUREJ 10147359</b> (<i>NOTIFICACION A PARTES</i> a hrs. 08:08:19; <i>EDITAR PARTES</i> a hrs. "
            "08:13:39; <i>EDITAR DIRECCIONES</i> a hrs. 08:15:01 y 08:15:16; <i>EDITAR PARTES</i> a hrs. 08:19:30; y <i>EDITAR "
            "DIRECCIONES</i> a hrs. 08:19:38), dejando consolidada en la pantalla oficial <b>«Lista Partes»</b> la coexistencia "
            "simultánea y procesalmente incompatible de: <b>(a)</b> <b>«BANCO GANDERO S,A»</b> [sic] como supuesto <i>DENUNCIANTE</i> "
            "junto a <b>DEVADIP TITO AVENDAÑO ARCIENEGA</b> y <b>RICARDO RIVERO VACA</b> como supuestos <i>DTE. REPRESENTANTE</i> "
            "pese a estar <b>REVOCADO EXPRESAMENTE</b> su Poder N° 365/2020 desde el 20/05/2025; <b>(b)</b> <b>«BANCO BISA S.A.»</b> "
            "incorporado como <i>TERCERO</i> con <b>CERO (0) representantes legales registrados</b> y en estado de acefalía registral "
            "en Sucre según el Certificado Específico SEPREC N° 1199706/2026 (QR: 6MN94L5MM5); <b>(c)</b> la adulta mayor de 80 años "
            "con discapacidad <b>LUCÍA VARGAS SANDOVAL</b> (Tercera Acreedora Preferente, Asiento B-2 por $us. 50.000,00) erróneamente "
            "rotulada como <i>DENUNCIANTE</i>; y <b>(d)</b> la parte anónima e inconstitucional <b>«OCUPANTE Y POSEEDOR DE NOMBRE O "
            "RASGOS:»</b> (emergente del ilegal decreto de fs. 3614), coexistiendo en el mismo cuadro con las ocupantes ya plenamente "
            "identificadas <b>Yoselin Rosales Balcázar</b> y sus hijas menores de edad <b>A.G.R. (5 años)</b> y <b>C.A.R. (16 años)</b> "
            "(Cargo DNA Sucre N° 4301). A ello se suma que recién el mismo <b>02 de diciembre de 2026 a hrs. 15:48:35</b> se reiteró "
            "por plataforma virtual (<b>Cargo SIREJ-WEB N° 18637257</b>) la acreditación oficial SEPREC de la matrícula vencida de "
            "Banco Ganadero S.A. (QR: U65DHJSRAA), sumada a los envíos documentados bajo <b>Cargos SIREJ-WEB N° 18608457</b> "
            "(26/11/2026 12:39:31), <b>N° 18608522</b> (26/11/2026 12:47:18), <b>N° 18615286</b> (27/11/2026 13:35:55, que incorporó "
            "las 50 hojas del Certificado SEPREC N° 1199780/2026 y el Reporte CIC-ASFI N° 1476065720) y a los seis (6) cargos físicos "
            "anteriores en mora procesal (<b>18533324, 18547083, 18557391, 18557439, 18563137 y 18563152</b>)."
        ),
        "nucleo_instancia": (
            "En sede de primera instancia, la dirección material del proceso y el <b>deber ineludible de saneamiento procesal</b> "
            "recaen directamente sobre la autoridad jurisdiccional conforme a los <b>Arts. 1 numerales 4 y 8, 24 numeral 3, 35 "
            "Parágrafo II, 41, 42, 105 Parágrafo II, 106 Parágrafo I y 338 al 344 del Código Procesal Civil (Ley N° 439)</b>, "
            "concordantes con el <b>Art. 17 Parágrafo I de la Ley N° 025 del Órgano Judicial</b>. Habiéndose acreditado prueba estatal "
            "sobreviniente de orden público —revocatoria expresa de mandato de 20/05/2025, baja registral de 17/04/2026, certificados "
            "específicos SEPREC emitidos el 06/11/2026 y alteraciones de la Lista Partes SIREJ de 02/12/2026— es <b>jurídicamente "
            "imposible</b> proseguir con actos de ejecución, desapoderamiento, entrega de fondos o resolución alguna mientras subsista "
            "incertidumbre sobre la capacidad procesal, matrícula vigente, personería inscrita y legitimación sustancial de las dos "
            "entidades bancarias y de los terceros anotados en SIREJ. Además, encontrándose el expediente bajo conocimiento y "
            "prevención de la <b>Sala Civil Segunda (Reg. fs. 3346–3352, Vocal Relatora sorteada Dra. Sandra Medrano Bautista el "
            "27/11/2026 a hrs. 08:58:41)</b>, toda medida ejecutiva paralela vulneraría el deber de probidad, la tutela reforzada de "
            "niñez y adultos mayores (Arts. 60 y 67–71 CPE; Leyes N° 548, 369 y 223) y el principio de legalidad."
        ),
        "petitorio_primero": (
            "<b>PRIMERO (ADMISIÓN DEL INCIDENTE PREVIO DE SANEAMIENTO PROCESAL DE ORDEN PÚBLICO):</b> Tener por expuestos los "
            "antecedentes cronológicos y sobrevenidos al 02 de diciembre de 2026, admitir y sustanciar de previo y especial "
            "pronunciamiento el presente <b>INCIDENTE DE SANEAMIENTO PROCESAL, ACREDITACIÓN REGISTRAL SEPREC Y CONTROL DE "
            "PERSONERÍA</b> (Arts. 1.4, 1.8, 24.3, 35.II, 105.II, 106.I y 338–344 CPC; Art. 17.I Ley N° 025), incorporando al "
            "expediente principal y al testimonio de alzada los envíos SIREJ-WEB <b>18615286 y 18637257</b> y el Dossier Probatorio "
            "de 7 Láminas adjunto."
        ),
        "petitorio_segundo": (
            "<b>SEGUNDO (INTIMACIÓN INDIVIDUALIZADA DE LEGITIMACIÓN Y PERSONERÍA SEPREC COMO CONDICIÓN SINE QUA NON PARA SEGUIR EN EL PROCESO):</b> "
            "Mediante <b>Auto Interlocutorio expreso y motivado</b>, intimar bajo apercibimiento de ley a que en el plazo perentorio "
            "de setenta y dos (72) horas, <b>CADA INTERVINIENTE ACREDITE FEHACIENTEMENTE SU LEGITIMACIÓN CAUSAL Y PERSONERÍA "
            "REGISTRAL VIGENTE COMO CONDICIÓN INELUDIBLE PARA CONTINUAR EN EL PROCESO</b>, específicamente: "
            "<b>a) BANCO GANADERO S.A. (Matrícula 1028421024):</b> acreditar matrícula actualizada vigente y testimonio de poder "
            "vigente <b>efectivamente inscrito en SEPREC</b> que supere la revocatoria expresa del Poder N° 365/2020 (inscrita el "
            "20/05/2025, SEPREC 1199780/2026 Pág. 40) y la infracción de firma conjunta «Y», disponiendo el saneamiento y nulidad "
            "de todos los actuados impulsados sin mandato vigente desde el 20/05/2025 (subasta 13/04/2026, liquidación fs. 1807 y "
            "diligencias posteriores); "
            "<b>b) BANCO BISA S.A. (Matrícula 1020149020, anotado como TERCERO sin representante):</b> acreditar matrícula "
            "actualizada en obrados (Art. 33 C.Com.), testimonio de poder vigente <b>debidamente inscrito en SEPREC</b> (verificable "
            "mediante QR estatal, al carecer de registro en SEPREC 1199706/2026 tanto Juan Rodrigo Bellido Conchari como María "
            "Eugenia Romay Flores y haber cesado Martha Liliana Pradel Caballero el 17/04/2026) y título concreto de interés legítimo "
            "en este proceso, bajo alternativa de tenerlo por no apersonado e inhabilitado para actuar; y "
            "<b>c) DEPURACIÓN INTEGRAL DE LA LISTA PARTES SIREJ:</b> suprimir de inmediato la anotación ilegal y anónima "
            "<b>«OCUPANTE Y POSEEDOR DE NOMBRE O RASGOS:»</b> (fs. 3614), corregir la calidad procesal de la adulta mayor "
            "<b>Sra. Lucía Vargas Sandoval</b> (Tercera Acreedora Preferente Asiento B-2, no «DENUNCIANTE»), verificar la "
            "legitimación de los demás terceros (<i>Jhosseline Remedios Miranda Canaviri</i> y <i>María Patricia Pinto Cueto</i>) y "
            "regularizar la notificación legal de <i>Marvin Gilmar Medrano Chamoso</i> y <i>Yoselin Rosales Balcázar</i> por sí y "
            "en representación de sus hijas menores <i>A.G.R.</i> y <i>C.A.R.</i>"
        ),
        "petitorio_tercero": (
            "<b>TERCERO (SUSPENSIÓN INMEDIATA DE TODO ACTO EJECUTIVO O DE DESAPODERAMIENTO HASTA EJECUTORIA DEL SANEAMIENTO):</b> "
            "Ordenar la <b>suspensión inmediata y cautelar</b> de todo trámite de ejecución, desapoderamiento, mandamiento, entrega "
            "de inmueble, adjudicación, aprobación de liquidación o entrega de fondos —respetando además el plazo legal en cero del "
            "Art. 427.II–IV CPC y la tutela constitucional reforzada de la niñez y persona adulta mayor— mientras no se cumpla y "
            "resuelva con calidad de cosa juzgada formal el saneamiento previo de legitimación y personería aquí demandado."
        ),
    },
    {
        "orden": 2,
        "modo": "SALA2",
        "slug": "SALA_CIVIL_SEGUNDA",
        "prefijo_roja": "ENVIAR_A_LA_SALA_CIVIL_SEGUNDA_SUCRE",
        "prefijo_firmado": "02_SALA_CIVIL_SEGUNDA",
        "nurej": "10147359",
        "idunidad": "18168009",
        "caja_nurej": (
            "NUREJ: 10147359 &nbsp;|&nbsp; REG. PREVENCIÓN SALA CIVIL 2ª: FS. 3346–3352 &nbsp;|&nbsp; EXP. ORIGEN N° 90/2023 (J7°)<br/>"
            "SALA CIVIL, COMERCIAL Y SOCIAL SEGUNDA DEL TDJ CHUQUISACA · VOCAL RELATORA: DRA. SANDRA MEDRANO BAUTISTA"
        ),
        "cintilla": "NUREJ: 10147359 | SALA CIVIL 2ª CHUQUISACA (REG. FS. 3346-3352) | SANEAMIENTO PREVIO DE PERSONERÍA (BGA Y BISA)",
        "destinatario": "SEÑORES VOCALES DE LA SALA CIVIL, COMERCIAL Y SOCIAL SEGUNDA DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA.-",
        "exordio_especifico": (
            "<b>IGNACIO PASTOR TAPIA VARGAS</b>, mayor de edad, hábil por derecho, con C.I. N° 1115682 Ch., de generales ya "
            "conocidas dentro del trámite de alzada radicado ante este Digno Tribunal Superior bajo el <b>NUREJ 10147359 "
            "(Registro de Prevención en Sala fs. 3346–3352; Expediente de Origen N° 90/2023 del Juzgado Público Civil y Comercial "
            "N° 7 de la Capital; Vocal Relatora sorteada Dra. Sandra Medrano Bautista en fecha 27/11/2026 a hrs. 08:58:41)</b>, "
            "ante sus altas y respetables consideraciones expongo antecedentes sobrevenidos al 02 de diciembre de 2026 y promuevo "
            "<b>INCIDENTE PREVIO DE SANEAMIENTO PROCESAL EN GRADO DE ALZADA, CONTROL OFICIOSO DE NULIDAD (ART. 17.I LEY N° 025 Y "
            "ART. 106.I CPC) Y EXIGENCIA DE ACREDITACIÓN REGISTRAL SEPREC Y LEGITIMACIÓN COMO CONDICIÓN PREVIA E INELUDIBLE "
            "(SINE QUA NON) PARA PROSEGUIR EN EL PROCESO</b>:"
        ),
        "hecho_detonante": (
            "En complemento directo a los memoriales ya remitidos a esta digna Sala bajo <b>Cargos SIREJ-WEB N° 18608457</b> "
            "(26/11/2026 a hrs. 12:39:31 — Saneamiento de alzada y Queja con Dossier), <b>N° 18608522</b> (26/11/2026 a hrs. "
            "12:47:18 — Apersonamiento en tutela constitucional de la adulta mayor de 80 años Sra. Lucía Vargas Sandoval, Art. 46 "
            "CPC) y <b>Cargo físico autógrafo N° 18615912</b> (27/11/2026 a hrs. 14:48:21), pongo en conocimiento formal de este "
            "Tribunal de Alzada dos (2) hechos sobrevenidos ocurridos el <b>martes 02 de diciembre de 2026</b> que tornan "
            "jurídicamente imprescindible el <b>saneamiento previo de personería y legitimación antes de emitir cualquier Auto de "
            "Vista</b>: <b>PRIMERO</b>, entre hrs. 08:08:19 y 08:19:38 del 02/12/2026, el Juzgado de origen (usuario <b>KEJQ0</b>) "
            "modificó la <b>Lista Partes SIREJ</b> del <b>NUREJ 10147359</b> (<i>EDITAR PARTES / EDITAR DIRECCIONES</i>), dejando "
            "coexistiendo simultáneamente a <b>«BANCO GANDERO S,A»</b> [sic] con sus ex-apoderados revocados (<i>Devadip Tito "
            "Avendaño Arciénega</i> y <i>Ricardo Rivero Vaca</i>), a <b>«BANCO BISA S.A.»</b> como <i>TERCERO</i> con <b>CERO (0) "
            "representantes legales acreditados</b>, a la adulta mayor <b>Sra. Lucía Vargas Sandoval</b> mal rotulada como "
            "<i>DENUNCIANTE</i> y a la parte anónima ilegal <b>«OCUPANTE Y POSEEDOR DE NOMBRE O RASGOS:»</b> (fs. 3614); y "
            "<b>SEGUNDO</b>, el mismo 02/12/2026 a hrs. 15:48:35 se reiteró bajo <b>Cargo SIREJ-WEB N° 18637257</b> el Certificado "
            "SEPREC de Matrícula vencida de Banco Ganadero S.A. (QR: U65DHJSRAA), verificándose además que en esta propia Sala "
            "Civil Segunda se dio curso en apenas 25 segundos al <b>memorial Cargo N° 18610753</b> presentado por los ex-apoderados "
            "de Banco Ganadero S.A. solicitando caducidad con el <b>Poder N° 365/2020 expresamente REVOCADO el 20/05/2025</b> "
            "(SEPREC 1199780/2026 Pág. 40, QR: 9W29XVMAN6), mientras diez (10) memoriales de esta defensa permanecieron retenidos."
        ),
        "nucleo_instancia": (
            "Conforme al mandato imperativo del <b>Art. 17 Parágrafo I de la Ley N° 025 del Órgano Judicial</b> y de los <b>Arts. "
            "105 Parágrafo II, 106 Parágrafo I y 265 Parágrafo I del Código Procesal Civil</b>, los Tribunales de Segunda Instancia "
            "tienen la obligación constitucional y legal —antes de ingresar al fondo del recurso— de revisar de oficio la validez "
            "de la relación jurídico-procesal, la capacidad de las personas jurídicas, la vigencia registral de los mandatos en "
            "SEPREC y la legitimación de todos los sujetos que intervienen en el litigio. Más aún en este caso, donde esta misma "
            "Sala Civil Segunda ya conoce también el expediente conexo <b>NUREJ 10137920 (Banco BISA S.A. — devuelto al Juzgado "
            "14° el 01/12/2026)</b> y el Tribunal Departamental de Justicia de Chuquisaca acaba de reafirmar en su jurisprudencia "
            "vertical local (<b>Auto de Vista N° 223/2026 de 27/11/2026, Tomo XXXI fs. 133–136</b>, y <b>Auto de Vista Firme "
            "N° 131/2026 de 02/09/2026</b>) que el juez jamás puede validar actuaciones que desconozcan la representación legal "
            "certificada en el Registro de Comercio (SEPREC). En consecuencia, ninguna actuación promovida por apoderados revocados "
            "de Banco Ganadero S.A. (como el memorial <b>18610753</b>) ni la intervención acéfala de Banco BISA S.A. puede surtir "
            "efecto jurídico alguno mientras cada entidad no acredite su legitimación y personería registral vigente como condición "
            "previa para proseguir."
        ),
        "petitorio_primero": (
            "<b>PRIMERO (CONTROL OFICIOSO DE SANEAMIENTO EN ALZADA Y ACUMULACIÓN AL CUADERNO DE SEGUNDA INSTANCIA):</b> Tener por "
            "presentados los antecedentes sobrevenidos al 02/12/2026 y activar el <b>control oficioso de saneamiento procesal y "
            "personería en grado de alzada</b> (Art. 17.I Ley N° 025; Arts. 35.II, 105.II y 106.I CPC), arrimando al expediente "
            "sorteado a la Vocal Relatora Dra. Sandra Medrano Bautista el presente incidente, el Dossier Probatorio de 7 Láminas "
            "adjunto y los envíos SIREJ-WEB previamente remitidos (<b>18608457, 18608522, 18615286 y 18637257</b>)."
        ),
        "petitorio_segundo": (
            "<b>SEGUNDO (EXIGENCIA DE ACREDITACIÓN REGISTRAL SEPREC COMO CONDICIÓN PREVIA Y RECHAZO LIMINAR DE ACTUACIONES SIN MANDATO):</b> "
            "Mediante resolución expresa y fundamentada: "
            "<b>a)</b> Declarar ineficaz y sin efecto jurídico alguno el <b>memorial Cargo N° 18610753</b> (y toda petición "
            "posterior al 20/05/2025) presentado a nombre de <b>Banco Ganadero S.A.</b> por ex-apoderados cuyo <b>Poder N° 365/2020</b> "
            "fue expresamente revocado el 20/05/2025 (SEPREC 1199780/2026 Pág. 40, QR: 9W29XVMAN6), intimando a dicha entidad a "
            "acreditar matrícula vigente y poder vigente inscrito en SEPREC como condición previa para continuar actuando; "
            "<b>b)</b> Intimar a <b>Banco BISA S.A.</b> (anotado en SIREJ 10147359 como <i>TERCERO</i> sin representante y acéfalo "
            "en Sucre según SEPREC 1199706/2026 QR: 6MN94L5MM5) a acreditar en forma previa su matrícula actualizada en obrados "
            "(Art. 33 C.Com.), poder vigente inscrito en SEPREC y título concreto de legitimación causal; y "
            "<b>c)</b> Disponer el saneamiento integral y nulidad de obrados hasta el vicio más antiguo que afecta el orden público "
            "(incluyendo la anulación de la parte anónima «OCUPANTE Y POSEEDOR DE NOMBRE O RASGOS:» de fs. 3614, la corrección del "
            "rol de la adulta mayor Sra. Lucía Vargas Sandoval y el saneamiento de la Radicatoria de 25/11/2026)."
        ),
        "petitorio_tercero": (
            "<b>TERCERO (SUSPENSIÓN DE RESOLUCIÓN DE FONDO Y DE TODA EJECUCIÓN EN PRIMERA INSTANCIA):</b> Disponer que, con "
            "carácter previo a cualquier resolución de fondo y con instrucción expresa al Juzgado Público Civil y Comercial N° 7 de "
            "Sucre, se mantenga <b>en suspenso toda diligencia de ejecución, desapoderamiento o entrega de fondos</b> hasta que se "
            "encuentre ejecutoriadamente saneada la personería y legitimación de todas las partes e intervinientes."
        ),
    },
    {
        "orden": 3,
        "modo": "J14",
        "slug": "JUZGADO_14_CIVIL",
        "prefijo_roja": "ENVIAR_AL_JUZGADO_14_CIVIL_SUCRE",
        "prefijo_firmado": "03_JUZGADO_14_CIVIL",
        "nurej": "10137920",
        "idunidad": "18266014",
        "caja_nurej": (
            "NUREJ: 10137920 &nbsp;|&nbsp; PROCESO EJECUTIVO &nbsp;|&nbsp; DEVUELTO DE SALA CIVIL 2ª EL 01/12/2026<br/>"
            "JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 14 DE SUCRE (CONEXO EN ESPEJO CON NUREJ 10147359 Y NUREJ 10137921)"
        ),
        "cintilla": "NUREJ: 10137920 | JUZGADO 14° CIVIL SUCRE | INCIDENTE PREVIO DE SANEAMIENTO PROCESAL Y PERSONERÍA (BISA Y BGA)",
        "destinatario": "SEÑORA JUEZA PÚBLICO CIVIL Y COMERCIAL N° 14 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
        "exordio_especifico": (
            "<b>IGNACIO PASTOR TAPIA VARGAS</b>, mayor de edad, hábil por derecho, con C.I. N° 1115682 Ch., médico cirujano, "
            "con domicilio procesal y telemático ya acreditado en obrados, dentro del proceso ejecutivo radicado bajo el "
            "<b>NUREJ 10137920</b> (recién devuelto por la Sala Civil Segunda en fecha <b>01 de diciembre de 2026 a hrs. 12:19:40</b> "
            "y remitido a Secretaría a hrs. 15:38:08), ante las altas consideraciones de su probidad con respeto expongo "
            "antecedentes cruzados verificados al 02 de diciembre de 2026 y promuevo el presente <b>INCIDENTE PREVIO DE SANEAMIENTO "
            "PROCESAL DE ORDEN PÚBLICO, EJECUCIÓN DEL PUNTO 2 DEL AUTO SIMPLE N° 1261 (FS. 539), ACREDITACIÓN REGISTRAL SEPREC Y "
            "CONTROL DE PERSONERÍA / LEGITIMACIÓN COMO CONDICIÓN PREVIA E INELUDIBLE (SINE QUA NON) PARA PROSEGUIR EN EL PROCESO</b>:"
        ),
        "hecho_detonante": (
            "Al haberse devuelto el expediente <b>NUREJ 10137920</b> a este Juzgado el <b>01 de diciembre de 2026</b>, concurre una "
            "situación procesal idéntica y en espejo cruzado con el expediente conexo <b>NUREJ 10147359</b> (Juzgado 7° Civil, "
            "cuya Lista Partes SIREJ fue modificada el 02/12/2026 por <i>KEJQ0</i>): conforme acredita la <b>Lámina Probatoria 07</b> "
            "(Ficha Oficial SIREJ del NUREJ 10137920), en este proceso coexisten simultáneamente <b>(a) BANCO BISA S.A.</b> como "
            "supuesto <i>DENUNCIANTE</i>, pero figurando aún en SIREJ como única <i>DTE. REPRESENTANTE</i> la Sra. <b>MARTHA "
            "LILIANA PRADEL CABALLERO</b> —quien <b>CESÓ Y FUE EXCLUIDA</b> como representante registrada en la actualización "
            "societaria de <b>17 de abril de 2026 (Libro 21, Reg. 2572290)</b>, generando la revocatoria automática de su Poder "
            "N° 185/2018 (Cláusula 5.1)—, mientras que quienes pretenden sustituirla bajo el <b>Poder N° 29/2026 de 06/01/2026</b> "
            "(<b>Juan Rodrigo Bellido Conchari</b> y <b>María Eugenia Romay Flores</b>) presentan <b>CERO (0) REGISTROS</b> en la "
            "nómina íntegra de <b>78 registros activos (73 representantes legales inscritos)</b> del <b>Certificado Específico SEPREC "
            "N° 1199706/2026 de 06/11/2026 (QR: 6MN94L5MM5, Láminas 05 y 06)</b>, agravado por la afirmación inexacta de <b>fs. 513</b> "
            "(donde se invocó un poder supuestamente inscrito de 05/05/2023) y la omisión de acreditar en obrados la matrícula "
            "actualizada de Banco BISA S.A. (Art. 33 C.Com., habiendo acompañado un certificado 2025 vencido); y <b>(b) BANCO "
            "GANADERO S.A.</b>, registrado como <i>TERCERO</i> en la Lista Partes SIREJ del NUREJ 10137920 con <b>CERO (0) "
            "representantes legales acreditados</b>, cuya Matrícula 1028421024 permaneció <b>722 días continuos sin actualizar</b> "
            "y cuyo Poder N° 365/2020 fue <b>REVOCADO EXPRESAMENTE el 20/05/2025</b> (SEPREC 1199780/2026 Pág. 40, QR: 9W29XVMAN6, "
            "Láminas 02 a 04). Todo ello además bajo plena vigencia del <b>Punto 2 del Auto Simple N° 1261 de 28/10/2026 (fs. 539)</b>, "
            "en el cual este propio Juzgado ya admitió la impugnación contra la personería del Poder N° 29/2026 de Banco BISA S.A."
        ),
        "nucleo_instancia": (
            "Al reasumir competencia material este Juzgado tras la devolución del expediente el 01/12/2026, deviene imperativo "
            "ejecutar el <b>saneamiento procesal de orden público</b> previsto en los <b>Arts. 1 numerales 4 y 8, 24 numeral 3, 35 "
            "Parágrafo II, 41, 42, 105 Parágrafo II, 106 Parágrafo I y 338 al 344 del Código Procesal Civil</b> y en el <b>Art. 17 "
            "Parágrafo I de la Ley N° 025</b>, en estricto cumplimiento del <b>Punto 2 del Auto Simple N° 1261 (fs. 539)</b>. No es "
            "jurídicamente admisible reactivar ninguna actuación ejecutiva, remate, liquidación o acumulación mientras <b>Banco BISA "
            "S.A.</b> siga actuando con un poder no inscrito en SEPREC (inoponible a terceros según los <b>Arts. 29 numeral 5, 30, "
            "31, 76 y 165 del Código de Comercio</b> y el <b>Art. 432 de la Ley N° 393</b>) y sin matrícula actualizada acreditada "
            "en el expediente (<b>Art. 33 C.Com.</b>), ni mientras el tercero <b>Banco Ganadero S.A.</b> permanezca sin representante "
            "legal con poder inscrito vigente y la adulta mayor <b>Sra. Lucía Vargas Sandoval</b> continúe incorrectamente rotulada "
            "en la Lista Partes SIREJ como «DENUNCIANTE»."
        ),
        "petitorio_primero": (
            "<b>PRIMERO (ADMISIÓN DEL INCIDENTE PREVIO DE SANEAMIENTO PROCESAL Y EJECUCIÓN DEL PUNTO 2 DEL AUTO N° 1261 FS. 539):</b> "
            "Al reasumir competencia tras la devolución de 01/12/2026, admitir y sustanciar de previo y especial pronunciamiento el "
            "presente <b>INCIDENTE DE SANEAMIENTO PROCESAL, ACREDITACIÓN REGISTRAL SEPREC Y CONTROL DE PERSONERÍA</b> (Arts. 1.4, "
            "1.8, 24.3, 35.II, 105.II, 106.I y 338–344 CPC; Art. 17.I Ley N° 025), dando cumplimiento inmediato al <b>Punto 2 del "
            "Auto Simple N° 1261 de 28/10/2026 (fs. 539)</b> e incorporando el Dossier Probatorio de 7 Láminas QR adjunto."
        ),
        "petitorio_segundo": (
            "<b>SEGUNDO (INTIMACIÓN INDIVIDUALIZADA DE LEGITIMACIÓN Y PERSONERÍA SEPREC COMO CONDICIÓN SINE QUA NON PARA PROSEGUIR):</b> "
            "Mediante <b>Auto Interlocutorio expreso y motivado</b>, intimar en el plazo perentorio de setenta y dos (72) horas a "
            "que <b>CADA PARTE E INTERVINIENTE ACREDITE SU PERSONERÍA REGISTRAL SEPREC Y LEGITIMACIÓN COMO CONDICIÓN PREVIA "
            "INELUDIBLE PARA CONTINUAR EN EL PROCESO</b>: "
            "<b>a) BANCO BISA S.A. (Matrícula 1020149020):</b> acreditar formalmente en obrados su matrícula de comercio actualizada "
            "(Art. 33 C.Com.) y un testimonio de poder vigente <b>efectivamente inscrito en SEPREC</b> (verificable por QR), "
            "declarando la inoponibilidad e ineficacia procesal de los actos promovidos bajo el Poder N° 29/2026 no inscrito "
            "(Juan Rodrigo Bellido Conchari y María Eugenia Romay Flores — 0 registros en SEPREC 1199706/2026 QR: 6MN94L5MM5) y "
            "dando de baja en SIREJ a Martha Liliana Pradel Caballero (excluida en SEPREC el 17/04/2026); "
            "<b>b) BANCO GANADERO S.A. (Matrícula 1028421024, anotado como TERCERO sin representante):</b> acreditar matrícula "
            "vigente, poder vigente inscrito en SEPREC (superando la revocatoria del Poder N° 365/2020 de 20/05/2025, SEPREC "
            "1199780/2026 Pág. 40, QR: 9W29XVMAN6) y título concreto de legitimación en este expediente, bajo apercibimiento de "
            "tenerlo por no acreditado ni habilitado para actuar; y "
            "<b>c) DEPURACIÓN DE LA LISTA PARTES SIREJ:</b> corregir la rotulación errónea de la adulta mayor <b>Sra. Lucía Vargas "
            "Sandoval</b> (tercera acreedora, no «DENUNCIANTE») y verificar la personería de todo otro tercero antes de proseguir."
        ),
        "petitorio_tercero": (
            "<b>TERCERO (SUSPENSIÓN INMEDIATA DE TODO ACTO DE EJECUCIÓN, REMATE O TRÁMITE DE FONDO):</b> Ordenar la <b>suspensión "
            "inmediata</b> de todo acto de ejecución, señalamiento de subasta, liquidación, desapoderamiento o entrega de fondos "
            "mientras no se resuelva con calidad ejecutoriada el saneamiento previo de personería y legitimación de ambas entidades "
            "bancarias y de todos los sujetos registrados en el proceso."
        ),
    },
    {
        "orden": 4,
        "modo": "J11",
        "slug": "JUZGADO_11_CIVIL",
        "prefijo_roja": "ENVIAR_AL_JUZGADO_11_CIVIL_SUCRE",
        "prefijo_firmado": "04_JUZGADO_11_CIVIL",
        "nurej": "10137921",
        "idunidad": "18266011",
        "caja_nurej": (
            "NUREJ: 10137921 &nbsp;|&nbsp; PROCESO EJECUTIVO &nbsp;|&nbsp; CONEXO CON PREVENCIÓN EN J14° (NUREJ 10137920)<br/>"
            "JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 11 DE SUCRE (CONEXO EN ESPEJO CON NUREJ 10137920 Y NUREJ 10147359)"
        ),
        "cintilla": "NUREJ: 10137921 | JUZGADO 11° CIVIL SUCRE | INCIDENTE PREVIO DE SANEAMIENTO PROCESAL Y PERSONERÍA (BISA Y TERCEROS)",
        "destinatario": "SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 11 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
        "exordio_especifico": (
            "<b>IGNACIO PASTOR TAPIA VARGAS</b>, mayor de edad, hábil por derecho, con C.I. N° 1115682 Ch., médico cirujano, "
            "con domicilio procesal y telemático debidamente acreditado en obrados, dentro del proceso ejecutivo radicado bajo el "
            "<b>NUREJ 10137921</b> (conexo por identidad de partes, entidad bancaria y unidad patrimonial al expediente preferente "
            "<b>NUREJ 10137920</b> del Juzgado Público Civil y Comercial N° 14 de la Capital y al <b>NUREJ 10147359</b> del Juzgado "
            "7° Civil), ante las altas consideraciones de su probidad con respeto expongo antecedentes actualizados al 02 de "
            "diciembre de 2026 y promuevo el presente <b>INCIDENTE PREVIO DE SANEAMIENTO PROCESAL DE ORDEN PÚBLICO, ACREDITACIÓN "
            "REGISTRAL SEPREC Y CONTROL DE PERSONERÍA / LEGITIMACIÓN COMO CONDICIÓN PREVIA E INELUDIBLE (SINE QUA NON) PARA "
            "PROSEGUIR EN EL PROCESO Y SUSPENSIÓN POR ACUMULACIÓN PREFERENTE (ART. 346.IV CPC)</b>:"
        ),
        "hecho_detonante": (
            "Conforme acredita la ficha electrónica oficial del Sistema Integrado de Registro Judicial (SIREJ) del <b>NUREJ "
            "10137921</b> —cuya última actuación registra <i>DEVOLUCION A SECRETARIA</i> el <b>01/12/2026 a hrs. 11:30:33</b> "
            "(usr=<i>QPC01</i>) y <i>NOTIFICACION A PARTES</i> el <b>02/12/2026 a hrs. 13:01:37</b> (usr=<i>CVS00</i>)—, en este "
            "proceso subsiste un cuadro crítico de acefalía registral, impersonería e irregularidad subjetiva que exige "
            "<b>saneamiento procesal previo de orden público</b>: <b>(a) BANCO BISA S.A. (Matrícula SEPREC 1020149020)</b> figura "
            "como <i>DENUNCIANTE</i> manteniendo en la Lista Partes SIREJ como única <i>DTE. REPRESENTANTE</i> a la Sra. "
            "<b>MARTHA LILIANA PRADEL CABALLERO</b>, quien <b>CESÓ Y FUE EXCLUIDA</b> de la nómina de representantes inscritos en "
            "la actualización societaria del <b>17 de abril de 2026 (Libro 21, Reg. 2572290)</b> —operando la revocatoria tácita "
            "de su Poder N° 185/2018 (Cláusula 5.1)—, mientras que quienes pretenden sustituirla invocando el <b>Poder N° 29/2026 "
            "de 06/01/2026</b> (<b>Juan Rodrigo Bellido Conchari</b> y <b>María Eugenia Romay Flores</b>) presentan <b>CERO (0) "
            "REGISTROS</b> en la nómina oficial íntegra de <b>78 registros activos (73 representantes inscritos)</b> del "
            "<b>Certificado Específico SEPREC N° 1199706/2026 de 06/11/2026 (QR: 6MN94L5MM5, Láminas 05 y 06)</b>, además de haber "
            "omitido acreditar su matrícula actualizada en obrados (Art. 33 C.Com.) y de regir en el Juzgado 14° Civil conexo "
            "(NUREJ 10137920) el <b>Punto 2 del Auto Simple N° 1261 de 28/10/2026 (fs. 539)</b> que ya admitió la impugnación de "
            "impersonería contra el mismo Poder N° 29/2026; <b>(b)</b> en la Lista Partes SIREJ de este propio <b>NUREJ 10137921</b> "
            "aparecen adicionalmente registrados como supuestos <i>«DENUNCIANTES»</i> tanto <b>IMPUESTOS NACIONALES</b> como "
            "<b>RAMIRO ALEJANDRO CASTELLÓN</b> sin individualización de representante legal vigente ni control de personería "
            "registral, junto a la <i>TERCERO</i> <b>MARTILLERA MARÍA JUDITH ULPANA CROS</b> en un trámite de ejecución impulsado "
            "por una entidad bancaria cuya personería en Sucre carece de inscripción vigente en SEPREC; y <b>(c)</b> en los "
            "procesos conexos de ejecución sobre el mismo patrimonio (<b>NUREJ 10147359</b> del J7° Civil y <b>NUREJ 10137920</b> "
            "del J14° Civil, <b>Láminas 01 a 04 y 07</b>) concurren simultáneamente <b>Banco BISA S.A.</b> y <b>Banco Ganadero "
            "S.A.</b> —este último con Poder N° 365/2020 revocado el 20/05/2025 (SEPREC 1199780/2026 Pág. 40, QR: 9W29XVMAN6)—, "
            "habiendo quedado acreditado el vicio estructural común de falta de legitimación registral."
        ),
        "nucleo_instancia": (
            "En estricto apego a los <b>Arts. 1 numerales 4 y 8, 24 numeral 3, 35 Parágrafo II, 41, 42, 105 Parágrafo II, 106 "
            "Parágrafo I, 338 al 344 y 346 Parágrafo IV del Código Procesal Civil (Ley N° 439)</b> y al <b>Art. 17 Parágrafo I de "
            "la Ley N° 025 del Órgano Judicial</b>, no es legalmente viable dar curso a ninguna diligencia de remate, actuación de "
            "martillero, liquidación ni decreto de prosecución mientras: <b>(1)</b> <b>Banco BISA S.A.</b> carezca de representante "
            "legal con poder vigente <b>efectivamente inscrito en SEPREC</b> (inoponibilidad absoluta frente a terceros bajo los "
            "<b>Arts. 29 numeral 5, 30, 31, 33, 76 y 165 del Código de Comercio</b> y el <b>Art. 432 de la Ley N° 393</b>); "
            "<b>(2)</b> no acrediten su personería legal vigente y legitimación causal <b>todos y cada uno</b> de los demás sujetos "
            "anotados en SIREJ (<i>Impuestos Nacionales</i>, <i>Ramiro Alejandro Castellón</i> y cualquier tercero o acreedor "
            "conexo como <i>Banco Ganadero S.A.</i>); y <b>(3)</b> permanezca pendiente la acumulación al proceso preferente "
            "<b>NUREJ 10137920</b> del Juzgado Público Civil y Comercial N° 14 de la Capital (que opera con efecto suspensivo "
            "conforme al <b>Art. 346 Parágrafo IV CPC</b>)."
        ),
        "petitorio_primero": (
            "<b>PRIMERO (ADMISIÓN DEL INCIDENTE PREVIO DE SANEAMIENTO PROCESAL DE ORDEN PÚBLICO Y CONTROL DE ACUMULACIÓN):</b> "
            "Tener por expuestos los antecedentes actualizados al 02/12/2026, admitir y sustanciar de previo y especial "
            "pronunciamiento el presente <b>INCIDENTE DE SANEAMIENTO PROCESAL, ACREDITACIÓN REGISTRAL SEPREC Y CONTROL DE "
            "PERSONERÍA</b> (Arts. 1.4, 1.8, 24.3, 35.II, 105.II, 106.I, 338–344 y 346.IV CPC; Art. 17.I Ley N° 025), incorporando "
            "a obrados el Dossier Probatorio Estatal QR de 7 Láminas adjunto."
        ),
        "petitorio_segundo": (
            "<b>SEGUNDO (INTIMACIÓN INDIVIDUALIZADA DE ACREDITACIÓN REGISTRAL SEPREC Y LEGITIMACIÓN COMO CONDICIÓN SINE QUA NON):</b> "
            "Mediante <b>Auto Interlocutorio expreso y motivado</b>, intimar en el plazo perentorio de setenta y dos (72) horas a "
            "que <b>CADA PARTE E INTERVINIENTE ACREDITE SU PERSONERÍA Y LEGITIMACIÓN VIGENTE COMO CONDICIÓN INELUDIBLE PARA "
            "SEGUIR EN EL PROCESO</b>: "
            "<b>a) BANCO BISA S.A. (Matrícula 1020149020):</b> acreditar formalmente en obrados su matrícula de comercio actualizada "
            "(Art. 33 C.Com.) y un testimonio de poder vigente <b>efectivamente inscrito en SEPREC</b> (verificable por QR), "
            "declarando la inoponibilidad e ineficacia procesal de las actuaciones promovidas bajo el Poder N° 29/2026 no inscrito "
            "(Juan Rodrigo Bellido Conchari y María Eugenia Romay Flores — 0 registros en SEPREC 1199706/2026 QR: 6MN94L5MM5) y "
            "dando de baja en SIREJ a Martha Liliana Pradel Caballero (excluida en SEPREC el 17/04/2026); "
            "<b>b) DEMÁS SUJETOS ANOTADOS EN SIREJ (IMPUESTOS NACIONALES, RAMIRO ALEJANDRO CASTELLÓN Y TERCEROS CONEXOS COMO "
            "BANCO GANADERO S.A.):</b> acreditar en forma individual su representación legal vigente, personería registral o "
            "título concreto de legitimación causal —suprimiendo toda rotulación impropia como «DENUNCIANTE»— bajo apercibimiento "
            "de tenerlos por no acreditados e inhabilitados para actuar; y "
            "<b>c) CONTROL SOBRE ACTUACIONES DE MARTILLERO:</b> dejar en suspenso toda diligencia encomendada a la martillera "
            "<i>María Judith Ulpana Cros</i> nacida al impulso de representación no acreditada en SEPREC."
        ),
        "petitorio_tercero": (
            "<b>TERCERO (SUSPENSIÓN INMEDIATA DE TODO ACTO DE EJECUCIÓN, REMATE O DESAPODERAMIENTO HASTA EJECUTORIA DEL SANEAMIENTO Y ACUMULACIÓN):</b> "
            "Ordenar la <b>suspensión inmediata</b> de todo acto ejecutivo, señalamiento de subasta, actuación de martillero, "
            "liquidación o entrega de fondos —en aplicación conjunta de los Arts. 336, 342.IV y 346.IV CPC— hasta que se encuentre "
            "ejecutoriadamente saneada la personería registral SEPREC de todas las partes y resuelta la acumulación al proceso "
            "preferente NUREJ 10137920 (Juzgado 14° Civil)."
        ),
    },
]


def build_memorial_story(pieza: dict, con_firmas: bool, sig_t: Path, sig_a: Path, lista_laminas: list[str]) -> tuple[list, str]:
    story = []
    md_blocks = []

    def add_p(html_txt: str, style=st_b, md_prefix: str = ""):
        story.append(Paragraph(html_txt, style))
        clean = strip_tags(html_txt)
        md_blocks.append(f"{md_prefix}{clean}" if md_prefix else clean)

    # Encabezado y NUREJ
    add_p(pieza["caja_nurej"], st_nurej_box, "# ")
    add_p(pieza["destinatario"], st_dest, "## ")
    add_p(
        "<b>PROCESO:</b> EJECUTIVO &nbsp;|&nbsp; <b>MATERIA:</b> CIVIL Y COMERCIAL &nbsp;|&nbsp; "
        "<b>FECHA:</b> Sucre, 03 de diciembre de 2026.",
        st_meta,
    )

    # SUMA SIMÉTRICA NUMERADA (4 puntos = 4 Capítulos = 4 Puntos de Petitorio — Gate G4)
    suma_txt = (
        "<b>SUMA:</b> "
        "<b>1.</b> EXPONE ANTECEDENTES CRONOLÓGICOS Y SOBREVENIDOS AL 02 DE DICIEMBRE DE 2026 Y PROMUEVE INCIDENTE PREVIO DE "
        "SANEAMIENTO PROCESAL DE ORDEN PÚBLICO (ARTS. 1.4, 1.8, 24.3, 105.II, 106.I Y 338–344 CPC; ART. 17.I LEY N° 025; "
        "JURISPRUDENCIA VINCULANTE TCP Y TSJ); "
        "<b>2.</b> EXIGE ACREDITACIÓN REGISTRAL SEPREC, MATRÍCULA VIGENTE, PERSONERÍA INSCRITA Y LEGITIMACIÓN INDIVIDUALIZADA "
        "DE <b>BANCO GANADERO S.A.</b>, <b>BANCO BISA S.A.</b> Y TERCEROS COMO CONDICIÓN PREVIA E INELUDIBLE (<i>SINE QUA NON</i>) "
        "PARA CONTINUAR EN EL PROCESO, CON DEPURACIÓN DE LA LISTA PARTES SIREJ; "
        "<b>3.</b> SOLICITA SUSPENSIÓN INMEDIATA DE TODO ACTO EJECUTIVO, REMATE, DESAPODERAMIENTO O RESOLUCIÓN DE FONDO HASTA "
        "EJECUTORIA DEL SANEAMIENTO; "
        "<b>4.</b> EXIGE AUTO INTERLOCUTORIO MOTIVADO Y NUMERADO CON RESERVA RECURSIVA DE EVENTUALIDAD Y DOMICILIO TELEMÁTICO."
    )
    add_p(suma_txt, st_suma)
    story.append(HRFlowable(width="100%", thickness=0.6, color=colors.black, spaceAfter=6))

    # Exordio
    add_p(pieza["exordio_especifico"], st_b)

    # =========================================================================
    # CAPÍTULO I: ANTECEDENTES CRONOLÓGICOS, FACTUALES Y SOBREVENIDOS
    # =========================================================================
    add_p(
        "I. ANTECEDENTES PROCESALES, REGISTRALES Y HECHOS SOBREVENIDOS QUE HACEN INELUDIBLE EL SANEAMIENTO PREVIO",
        st_h,
        "## ",
    )
    add_p(pieza["hecho_detonante"], st_b)

    add_p("<b>1.1. Antecedentes registrales verificados de BANCO GANADERO S.A. (Matrícula SEPREC N° 1028421024 — anterior 13165):</b>", st_sub)
    add_p(
        "<b>a) Demanda iniciada con Matrícula de Comercio caduca y 722 días continuos sin actualización (Láminas 02 y 04):</b> "
        "El <b>Certificado de Actualización de Matrícula SEPREC N° 208414/2022</b> (Trámite N° 175271/2022 de 15/09/2022, "
        "<b>QR Estatal: U65DHJSRAA</b>, reiterado bajo <b>Cargo SIREJ-WEB N° 18637257</b> de 02/12/2026) acredita que la "
        "Matrícula N° 1028421024 de Banco Ganadero S.A. estuvo <b>«VIGENTE HASTA 31/05/2023»</b> —es decir, <b>42 días "
        "vencida</b> al interponerse la demanda ejecutiva del NUREJ 10147359 el <b>12 de julio de 2023</b>— y consigna seis (6) "
        "representantes estatutarios (<i>Carlos Melchor Díaz Villavicencio, Wilfredo Chacón Argandoña, Adolfo Guzmán Rodríguez, "
        "Jaime Ronald Gutiérrez López, Mario Antonio Franco Teixeira y José Edgardo Cuéllar Crespo</i>) entre quienes <b>NO "
        "figuran</b> ni Ricardo Rivero Vaca ni Devadip Tito Avendaño Arciénega. A su vez, el <b>Certificado Específico SEPREC "
        "N° 1199780/2026 de 06/11/2026 (QR Estatal: 9W29XVMAN6, 50 hojas)</b> demuestra en su <b>Página 49/50 (Libro 21)</b> que "
        "la entidad bancaria permaneció <b>setecientos veintidós (722) días continuos sin actualizar su Matrícula de Comercio</b> "
        "(desde el 31/05/2023 hasta el 22/05/2025, Reg. 2402725), infringiendo de modo sostenido los <b>Arts. 25 numeral 1, 28, "
        "30, 31 y 33 del Código de Comercio</b>.",
        st_b,
    )
    add_p(
        "<b>b) Revocatoria expresa del Poder N° 365/2020 inscrita el 20 de mayo de 2025 e infracción de firma conjunta «Y» (Láminas 03 y 04):</b> "
        "En la <b>Página 23/50</b> del Certificado Específico SEPREC N° 1199780/2026 (Libro 13, Reg. 260036 de 15/09/2020) consta "
        "que el <b>Poder Especial N° 365/2020</b> (de 03/09/2020) fue conferido en forma <b>conjunta copulativa («Y»)</b> a "
        "Ricardo Rivero Vaca, Devadip Tito Avendaño Arciénega <b>y</b> Paola Mariana Sánchez Bellido (extremo reiterado en el "
        "Testimonio DIRNOPLU N° 287/2022, QR: 0BGe5gjDig1r, Pág. 4, y en la <b>Página 36/50</b>, Poder N° 1135/2024 de "
        "31/12/2024). Pero lo más grave y de orden público consta en la <b>Página 40/50 (Libro 13, Registros N° 382837 y "
        "382838)</b>: mediante <b>Escritura Pública / Testimonio de Revocatoria N° 334/2025 de 03 de abril de 2025, INSCRITO EN "
        "SEPREC EL 20 DE MAYO DE 2025</b>, Banco Ganadero S.A. <b>REVOCÓ EXPRESAMENTE EL PODER N° 365/2020</b> (junto a los "
        "Poderes N° 10/2017, 368/2020, 369/2020, 384/2020 y 661/2022). Pese a la extinción legal del mandato conforme al "
        "<b>Art. 827 numeral 1 del Código Civil</b> y al <b>Art. 44 Parágrafo I numeral 1 del CPC</b>, dichos ex-apoderados "
        "continuaron impulsando la subasta de <b>13 de abril de 2026</b> (11 meses después de revocados), presentaron liquidaciones "
        "en agosto de 2026 (fs. 1807) e incluso pidieron caducidad en Sala Civil Segunda mediante el <b>memorial Cargo "
        "N° 18610753</b> (18 meses después de su revocatoria). Más aún, la <b>Página 45/50</b> demuestra que recién el "
        "<b>26 de febrero de 2026</b> (Reg. 837398, Poder N° 29/2026 de 04/02/2026) el banco introdujo por primera vez la "
        "cláusula disyuntiva <b>«Y/O»</b> —confesión registral de la ineficacia previa—, sin que dicho nuevo mandato haya sido "
        "regularmente apersonado ni sustituido en SIREJ en los NUREJ 10147359 y 10137920.",
        st_b,
    )

    add_p("<b>1.2. Antecedentes registrales verificados de BANCO BISA S.A. (Matrícula SEPREC N° 1020149020 — anterior 00012856):</b>", st_sub)
    add_p(
        "<b>a) Acefalía registral en Sucre, baja de Martha Liliana Pradel Caballero y CERO inscripciones de los comparecientes del Poder N° 29/2026 (Láminas 05, 06 y 07):</b> "
        "Con absoluta precisión y lealtad procesal se deja establecido que, conforme al <b>Certificado Específico SEPREC "
        "N° 1199706/2026 de 06 de noviembre de 2026 (Trámite N° 254645/2026, QR Estatal: 6MN94L5MM5, 4 hojas)</b>, Banco BISA "
        "S.A. sí actualizó su matrícula de la gestión 2025 en la ciudad de La Paz el <b>17 de abril de 2026 (Libro 21, Reg. "
        "2572290, Doc. 1158376)</b>; <b>SIN EMBARGO</b>, dicha certificación estatal oficial descubre tres (3) vicios de "
        "impersonería e inoponibilidad absolutamente insubsanables sin saneamiento previo: "
        "<b>(i)</b> Banco BISA S.A. <b>omitió acreditar su matrícula actualizada</b> en los expedientes de Sucre conforme exige "
        "el <b>Art. 33 del Código de Comercio</b> (adjuntando en octubre de 2026 un certificado 2025 caduco, N° 712418/2025); "
        "<b>(ii)</b> en la actualización de <b>17/04/2026</b>, la Sra. <b>Martha Liliana Pradel Caballero</b> —quien todavía figura "
        "registrada en SIREJ como <i>DTE. REPRESENTANTE</i> del NUREJ 10137920— <b>dejó de figurar como representante inscrita</b> "
        "de Banco BISA S.A. (lo cual activa la revocatoria tácita de la Cláusula 5.1 del Poder N° 185/2018, además de su vicio "
        "estatutario frente al Art. 52 inc. g); y "
        "<b>(iii)</b> revisados uno por uno los <b>setenta y ocho (78) registros activos</b> (<b>73 representantes legales "
        "inscritos</b> a nivel nacional al 06/11/2026, así como las listas de gestiones 2023–2025), <b>NI JUAN RODRIGO BELLIDO "
        "CONCHARI NI MARÍA EUGENIA ROMAY FLORES</b> (quienes comparecen invocando el <b>Poder N° 29/2026 de 06/01/2026</b>) "
        "<b>FIGURAN INSCRITOS EN EL REGISTRO DE COMERCIO (SEPREC)</b>, tornando su mandato legalmente <b>inoponible frente a "
        "terceros y carente de eficacia ante estrados judiciales</b> (<b>Arts. 29 numeral 5, 30, 31, 76 y 165 del Código de "
        "Comercio</b>; <b>Art. 432 de la Ley N° 393</b>), extremo agravado por la afirmación inexacta efectuada en fs. 513 del "
        "Juzgado 14° Civil (alegando un poder supuestamente inscrito de 05/05/2023) y porque en el <b>NUREJ 10147359</b> Banco "
        "BISA S.A. aparece anotado como <i>TERCERO</i> sin un solo representante acreditado.",
        st_b,
    )

    add_p("<b>1.3. Distorsión sobrevenida de la Lista Partes SIREJ y cuadro integral de control de legitimación:</b>", st_sub)
    add_p(
        "A la acefalía e impersonería demostrada de ambas entidades financieras se suma la grave anomalía documentada en las "
        "<b>Láminas 01 y 07</b>: en la Lista Partes SIREJ del NUREJ 10147359 coexisten la parte anónima ilegal "
        "<b>«OCUPANTE Y POSEEDOR DE NOMBRE O RASGOS:»</b> (contraria al debido proceso y a los Arts. 60 CPE y 188 Ley N° 548 al "
        "estar plenamente identificadas <i>Yoselin Rosales Balcázar</i> y las niñas <i>A.G.R.</i> y <i>C.A.R.</i>, Cargo DNA "
        "Sucre N° 4301), la rotulación errónea de la adulta mayor de 80 años con discapacidad <b>Sra. Lucía Vargas Sandoval</b> "
        "(Acreedora Preferente, Asiento B-2 por $us. 50.000,00) como supuesta <i>DENUNCIANTE</i>, y la presencia de terceros "
        "cuya legitimación causal y derecho de defensa no han sido saneados. El siguiente cuadro sintetiza las exigencias "
        "previas individualizadas:",
        st_b,
    )
    story.append(Spacer(1, 3))
    story.append(tabla_control_legitimacion(pieza["modo"]))
    story.append(Spacer(1, 6))
    md_blocks.append(
        "[CUADRO DE CONTROL DE LEGITIMACIÓN Y PERSONERÍA SEPREC]\n"
        "- BANCO GANADERO S.A. (Matrícula 1028421024): Matrícula vencida 31/05/2023 (QR U65DHJSRAA, 722 días sin actualizar); "
        "Poder 365/2020 revocado expresamente el 20/05/2025 (SEPREC 1199780/2026 Pág. 40, QR 9W29XVMAN6); firma conjunta «Y» hasta 26/02/2026 (Pág. 45). "
        "Condición sine qua non: acreditar matrícula vigente + poder vigente inscrito en SEPREC + nulidad de actos post 20/05/2025.\n"
        "- BANCO BISA S.A. (Matrícula 1020149020): Cert. Específico SEPREC 1199706/2026 (QR 6MN94L5MM5): actualización 17/04/2026 excluyó a Martha Liliana Pradel Caballero; "
        "0 registros para Juan Rodrigo Bellido Conchari y María Eugenia Romay Flores (Poder 29/2026) en los 78 asientos activos; omisión Art. 33 C.Com. en obrados. "
        "Condición sine qua non: acreditar matrícula actualizada en obrados + poder vigente inscrito en SEPREC + título de legitimación.\n"
        "- PARTES Y TERCEROS SIREJ: Suprimir «OCUPANTE Y POSEEDOR DE NOMBRE O RASGOS:» (fs. 3614); corregir rol de Sra. Lucía Vargas Sandoval (adulta mayor 80 años, Asiento B-2); "
        "verificar legitimación de Jhosseline Miranda Canaviri, María Patricia Pinto Cueto y regularizar notificaciones de Marvin Medrano y Yoselin Rosales (por A.G.R. y C.A.R.)."
    )

    # =========================================================================
    # CAPÍTULO II: FUNDAMENTACIÓN JURÍDICA Y JURISPRUDENCIA VINCULANTE
    # =========================================================================
    add_p(
        "II. FUNDAMENTACIÓN LEGAL Y JURISPRUDENCIA VINCULANTE SOBRE SANEAMIENTO PROCESAL, ACREDITACIÓN Y PERSONERÍA COMO PRESUPUESTO DE ORDEN PÚBLICO",
        st_h,
        "## ",
    )
    add_p(pieza["nucleo_instancia"], st_b)

    add_p("<b>2.1. Bloque normativo imperativo (CPE, Código Procesal Civil, Ley N° 025, Código de Comercio y Ley N° 393):</b>", st_sub)
    add_p(
        "<b>1) Constitucionalidad y orden público procesal:</b> Los <b>Arts. 115 Parágrafo II, 117 Parágrafo I, 122 y 180 "
        "Parágrafo I de la Constitución Política del Estado</b> garantizan el debido proceso, la igualdad de armas, la verdad "
        "material y la nulidad de actos emanados sin potestad legítima. En desarrollo de estos mandatos, los <b>Arts. 1 numerales "
        "4 y 8, 5, 24 numeral 3, 105 Parágrafo II y 106 Parágrafo I del Código Procesal Civil (Ley N° 439)</b> imponen a la "
        "autoridad judicial el <b>deber oficioso y permanente de saneamiento procesal</b> para depurar en cualquier estado del "
        "proceso los vicios de orden público que afecten la válida constitución de la relación jurídico-procesal, concordante con "
        "el <b>Art. 17 Parágrafo I de la Ley N° 025 del Órgano Judicial</b>.",
        st_b,
    )
    add_p(
        "<b>2) Régimen estricto de representación de sociedades anónimas bancarias e inoponibilidad registral:</b> Conforme a "
        "los <b>Arts. 35 Parágrafo II, 38, 41, 42 y 44 Parágrafo I numeral 1 del CPC</b>, quien comparece por una persona jurídica "
        "debe acreditar desde su primera intervención —y mantener vigente durante todo el litigio— el documento idóneo que "
        "justifique su personería, cesando la representación de pleno derecho por revocatoria del poder (<b>Art. 827 numeral 1 "
        "del Código Civil</b>). Tratándose de sociedades anónimas y entidades de intermediación financiera regidas por el "
        "<b>Art. 432 de la Ley N° 393 de Servicios Financieros</b>, rigen con carácter imperativo los <b>Arts. 25 numeral 1, 28, "
        "29 numeral 5, 30, 31, 33, 76 y 165 del Código de Comercio</b>: es <b>obligación inexcusable</b> inscribir en el Registro "
        "de Comercio (<b>SEPREC</b>) la matrícula actualizada y <b>todo nombramiento, modificación o revocación de poderes de "
        "administradores y apoderados</b>; los actos y poderes no inscritos <b>NO producen efecto alguno frente a terceros ni en "
        "juicio</b> (Art. 31 C.Com.), y ningún comerciante o sociedad puede hacer valer derechos en juicio sin acreditar matrícula "
        "vigente y representación inscrita (Arts. 33 y 165 C.Com.). Asimismo, las certificaciones estatales con Código QR "
        "emitidas por SEPREC gozan de plena fe probatoria y verificación inmediata en 3 segundos conforme al <b>Art. 78 Parágrafo I "
        "de la Ley N° 164</b> y los <b>Arts. 144 Parágrafo II y 148 Parágrafo III del CPC</b>.",
        st_b,
    )

    add_p("<b>2.2. Jurisprudencia vinculante del Tribunal Constitucional Plurinacional (TCP), Tribunal Supremo de Justicia (TSJ) y TDJ Chuquisaca:</b>", st_sub)
    add_p(
        "La jurisprudencia constitucional y ordinaria boliviana es uniforme, reiterada y vinculante (<b>Art. 203 CPE</b> y "
        "<b>Art. 15.II del Código Procesal Constitucional</b>) al establecer que la <b>capacidad procesal, la personería y la "
        "legitimación son presupuestos procesales de orden público e irrenunciables</b> cuya verificación previa condiciona la "
        "validez de todo el proceso:",
        st_b,
    )
    add_p(
        "• <b>SC 0022/2003-R, SCP 0260/2012 y SCP 0534/2015-S2 (Tribunal Constitucional Plurinacional):</b> Establecen como ratio "
        "decidendi vinculante que la personería y representación legal de las sociedades comerciales constituye un "
        "<b>presupuesto procesal de inexcusable observancia y de orden público</b>, siendo exigible la inscripción del mandato en "
        "el Registro de Comercio (hoy SEPREC) para que el apoderado ostente legitimación activa válida y su representación surta "
        "efectos frente a terceros y autoridades judiciales.",
        st_q,
    )
    add_p(
        "• <b>Auto Supremo N° 0795/2017 (Tribunal Supremo de Justicia — Sala Civil):</b> Reafirma que la acreditación de la "
        "matrícula de comercio y de los poderes de representación inscritos en el Registro de Comercio configura una exigencia "
        "de orden público directamente vinculada a la capacidad jurídica y legitimación de la sociedad comercial para accionar e "
        "intervenir válidamente en proceso civil.",
        st_q,
    )
    add_p(
        "• <b>Autos Supremos N° 147/2010, N° 148/2010, N° 1152/2016 y N° 1077/2019 (Tribunal Supremo de Justicia):</b> Consolidan "
        "la doctrina sobre el control de personería e impersonería y precisan que, si bien el saneamiento debe activarse "
        "oportunamente, <b>no existe preclusión posible frente a hechos sobrevenidos de orden público</b> —como ocurre "
        "inequívocamente en autos con la revocatoria de Poder N° 365/2020 inscrita el 20/05/2025, la baja registral de Pradel "
        "Caballero de 17/04/2026, los Certificados Específicos SEPREC emitidos el 06/11/2026 y las ediciones de la Lista Partes "
        "SIREJ de 02/12/2026—.",
        st_q,
    )
    add_p(
        "• <b>SCP 0450/2012 (Cosa Juzgada Aparente) y SCP 0114/2025-S2 (Plena Validez Probatoria de Certificados QR):</b> "
        "La primera ratifica que ningún acto procesal viciado por indefensión o falta de presupuesto esencial adquiere autoridad "
        "de cosa juzgada material inmutable; la segunda confirma el valor probatorio pleno e inmediato de las certificaciones "
        "digitales estatales verificables por Código QR (SEPREC).",
        st_q,
    )
    add_p(
        "• <b>Precedente Vertical Local — Tribunal Departamental de Justicia de Chuquisaca (Auto de Vista N° 223/2026 de "
        "27/11/2026, Tomo XXXI fs. 133–136, y Auto de Vista Firme N° 131/2026 de 02/09/2026):</b> Reafirman el deber estricto de "
        "las autoridades judiciales de Sucre de respetar la representación legal y los asientos certificados por SEPREC, "
        "prohibiendo convalidar actuaciones que contradigan o ignoren la titularidad registral vigente.",
        st_q,
    )

    # =========================================================================
    # CAPÍTULO III: SUSPENSIÓN CAUTELAR DE ACTOS EJECUTIVOS Y TUTELA REFORZADA
    # =========================================================================
    add_p(
        "III. NECESIDAD IMPERATIVA DE SUSPENDER TODO ACTO EJECUTIVO, REMATE, DESAPODERAMIENTO O RESOLUCIÓN DE FONDO HASTA LA EJECUTORIA DEL SANEAMIENTO",
        st_h,
        "## ",
    )
    add_p(
        "En aplicación directa de los <b>Arts. 336, 342 Parágrafo IV y 427 Parágrafos II, III y IV del Código Procesal Civil</b>, "
        "el presente incidente previo ataca un <b>presupuesto procesal troncal</b> cuya resolución condiciona la existencia misma "
        "de los actos posteriores: permitir que se ejecute un desapoderamiento, se perfeccione una adjudicación nacida de una "
        "subasta impulsada 11 meses después de revocado el Poder N° 365/2020, se aprueben liquidaciones o se distribuyan fondos "
        "con un Banco BISA S.A. carente de representante inscrito en SEPREC y con la adulta mayor <b>Sra. Lucía Vargas Sandoval "
        "(80 años, discapacidad certificada, Asiento B-2 por $us. 50.000,00)</b> y las niñas <b>A.G.R. (5 años)</b> y <b>C.A.R. "
        "(16 años)</b> en vulnerabilidad procesal (<b>Arts. 60 y 67–71 CPE; Leyes N° 548, 369 y 223</b>) provocaría un daño "
        "irreparable y responsabilidad civil, disciplinaria y penal sobreviniente. En consecuencia, mientras no se acredite en "
        "forma verificable la legitimación y personería SEPREC de <b>cada uno</b> de los intervinientes y quede firme el Auto "
        "Interlocutorio de saneamiento, corresponde mantener suspendida toda diligencia de ejecución o fondo.",
        st_b,
    )

    # =========================================================================
    # CAPÍTULO IV: EXIGENCIA DE AUTO INTERLOCUTORIO MOTIVADO, RESERVA Y PETITORIO
    # =========================================================================
    add_p(
        "IV. EXIGENCIA DE AUTO INTERLOCUTORIO MOTIVADO Y NUMERADO, RESERVA RECURSIVA Y PETITORIO EXPRESO",
        st_h,
        "## ",
    )
    add_p(
        "Por comprometerse presupuestos procesales de orden público y derechos fundamentales, solicito expresamente que la "
        "presente articulación <b>NO</b> sea despachada mediante decreto de mero trámite ni fórmulas evasivas («estese a "
        "obrados»), sino mediante <b>Auto Interlocutorio expreso, motivado, congruente y debidamente numerado en el Libro de "
        "Tomas de Razón</b> (<b>Arts. 210 y 211 CPC; SC 1365/2005-R y SCP 2221/2012</b>), dejando formulada desde ya "
        "<b>reserva expresa de eventualidad recursiva</b> (Reposición atemporal bajo alternativa de Apelación en efecto "
        "devolutivo/suspensivo y Recurso de Compulsa conforme a los <b>Arts. 253.II, 254.V, 260 y 279 CPC</b>).",
        st_b,
    )

    add_p("<b>POR TANTO,</b> al amparo de los fundamentos expuestos y la prueba estatal QR acompañada, pido a su autoridad se sirva disponer:", st_sub)
    add_p(pieza["petitorio_primero"], st_b)
    add_p(pieza["petitorio_segundo"], st_b)
    add_p(pieza["petitorio_tercero"], st_b)
    add_p(
        "<b>CUARTO (AUTO INTERLOCUTORIO MOTIVADO, NUMERADO Y NOTIFICACIÓN TELEMÁTICA):</b> Resolver la integridad de los "
        "puntos precedentes mediante <b>Auto Interlocutorio fundamentado y registrado con número correlativo en el Libro de "
        "Tomas de Razón</b> (Arts. 210–211 CPC), disponiendo su notificación telemática obligatoria en los medios digitales "
        "señalados en el Otrosí 2°, teniéndose presente la reserva expresa de recursos de eventualidad.",
        st_b,
    )

    # OTROSÍES
    add_p("<b>OTROSÍ 1° (PRUEBA DOCUMENTAL ESTATAL CON CÓDIGO QR VERIFICABLE EN 3 SEGUNDOS Y DOSSIER DE 7 LÁMINAS).-</b> "
          "Al amparo de los Arts. 144.II y 148.III del CPC, Art. 78.I de la Ley N° 164 y SCP 0114/2025-S2, acompaño e incorporo "
          "como prueba preconstituida y sobrevenida de verificación inmediata en el portal estatal <i>https://miempresa.seprec.gob.bo</i> "
          "y en el sistema SIREJ, el <b>Dossier Probatorio Compacto de Siete (7) Láminas</b> conformado por:<br/>"
          + "<br/>".join(f"&nbsp;&nbsp;• {x}" for x in lista_laminas), st_b)

    add_p(
        "<b>OTROSÍ 2° (DOMICILIO TELEMÁTICO Y NOTIFICACIÓN SIMULTÁNEA OBLIGATORIA).-</b> Ratifico domicilio procesal y "
        "telemático en el <b>Casillero Judicial Electrónico SIREJ RPA N° 5571820JCSG</b> (Dr. Julio César Saavedra Gonzales), "
        "<b>Ciudadanía Digital C.I. N° 1115682</b> y mensajería <b>WhatsApp +591 69674560</b> (alterno <b>+591 76123237</b>), "
        "solicitando que toda providencia o Auto Interlocutorio sea notificado de manera simultánea por estos canales digitales.",
        st_b,
    )

    add_p(
        "<b>OTROSÍ 3° (HONORARIOS PROFESIONALES).-</b> En cuanto a honorarios del abogado patrocinante, se estará al Arancel "
        "Mínimo vigente del Ilustre Colegio de Abogados de Chuquisaca (ICACH).",
        st_b,
    )

    add_p("<b>Será Estricta Justicia.</b><br/>Sucre, 03 de diciembre de 2026.", st_b)
    story.append(Spacer(1, 10))
    story.append(bloque_firmas_civil(con_firmas, sig_t, sig_a))

    md_blocks.append(
        "DR. IGNACIO PASTOR TAPIA VARGAS (C.I. N° 1115682 CH. — Impetrante / Ejecutado)\n"
        "DR. JULIO CÉSAR SAAVEDRA GONZALES (Abogado Patrocinante — RPA N° 5571820JCSG / ICACH N° 4582)"
    )
    return story, "\n\n".join(md_blocks)


def export_docx_a4(md_text: str, out_docx: Path) -> None:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Cm, Pt

    doc = Document()
    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Cm(4.8)
        sec.bottom_margin = Cm(3.0)
        sec.left_margin = Cm(3.0)
        sec.right_margin = Cm(3.0)
        sec.different_first_page_header_footer = True

    for block in md_text.split("\n\n"):
        b = block.strip()
        if not b or b == "---":
            continue
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        if b.startswith("# ") or b.startswith("## "):
            clean = b.lstrip("#").strip()
            run = p.add_run(clean)
            run.bold = True
            run.font.name = "Arial"
            run.font.size = Pt(12.5)
        elif b.startswith("• "):
            p.paragraph_format.left_indent = Cm(0.75)
            run = p.add_run(b)
            run.italic = True
            run.font.name = "Arial"
            run.font.size = Pt(11.8)
        else:
            run = p.add_run(b)
            if any(b.startswith(k) for k in ("SUMA:", "PRIMERO", "SEGUNDO", "TERCERO", "CUARTO", "OTROSÍ", "POR TANTO", "1.1.", "1.2.", "1.3.", "2.1.", "2.2.")):
                run.bold = True
            run.font.name = "Arial"
            run.font.size = Pt(12.5)
    doc.save(str(out_docx))


def main() -> None:
    for d in (ROJA_DIR, OUT_FIRMADOS, OUT_AUTOGRAFOS, OUT_DOCX, OUT_TEXTOS):
        d.mkdir(parents=True, exist_ok=True)
    tmp = OUT_ROOT / "_tmp_build"
    tmp.mkdir(parents=True, exist_ok=True)

    # Verificar que todas las fuentes existan en disco
    for src in (IMG_SIREJ_1, IMG_SIREJ_2, PDF_BGA_50, PDF_BGA_MAT, PDF_BISA_4P, PDF_J14_DOSSIER, SIG_TAPIA_SRC, SIG_ABOG_SRC):
        assert src.exists(), f"Falta archivo fuente verificado: {src}"

    sig_t = prepare_png_gray_jpg(SIG_TAPIA_SRC, tmp / "sig_tapia.jpg", quality=78, max_px=760)
    sig_a = prepare_png_gray_jpg(SIG_ABOG_SRC, tmp / "sig_abog.jpg", quality=78, max_px=760)

    p_dossier, lista_laminas = build_dossier_7_laminas(tmp)
    dossier_rd = PdfReader(str(p_dossier))
    dossier_mb = p_dossier.stat().st_size / (1024 * 1024)
    print(f"DOSSIER 7 LÁMINAS COMPACTO: {len(dossier_rd.pages)} págs | {dossier_mb:.2f} MB")

    resumen = []
    all_md = []

    for pz in PIEZAS:
        fname_roja = (
            f"{pz['prefijo_roja']}__NUREJ_{pz['nurej']}__"
            f"INCIDENTE_SANEAMIENTO_PROCESAL_ACREDITACION_Y_PERSONERIA_GANADERO_Y_BISA_A4.pdf"
        )
        fname_firmado = (
            f"{pz['prefijo_firmado']}__NUREJ_{pz['nurej']}__"
            f"INCIDENTE_SANEAMIENTO_PROCESAL_PERSONERIA_GANADERO_Y_BISA_FIRMADO_CON_7_LAMINAS_A4.pdf"
        )

        # 1) PDF limpio A4 para impresión y firma autógrafa (Carpeta Roja + bóveda)
        st_clean, md_full = build_memorial_story(pz, False, sig_t, sig_a, lista_laminas)
        b_clean = build_pdf_bytes(st_clean, pz["cintilla"], f"SANEAMIENTO PERSONERIA {pz['nurej']} ({pz['slug']})")
        rd_clean = PdfReader(io.BytesIO(b_clean))
        w_roja = PdfWriter()
        for pg in rd_clean.pages:
            w_roja.add_page(pg)
        for pg in dossier_rd.pages:
            w_roja.add_page(pg)
        p_roja = ROJA_DIR / fname_roja
        with p_roja.open("wb") as fh:
            w_roja.write(fh)
        p_auto = OUT_AUTOGRAFOS / fname_roja
        p_auto.write_bytes(p_roja.read_bytes())

        # 2) PDF firmado A4 + Dossier 7 láminas (< 2.0 MB para SIREJ-WEB)
        st_firm, _ = build_memorial_story(pz, True, sig_t, sig_a, lista_laminas)
        b_firm = build_pdf_bytes(st_firm, pz["cintilla"], f"SANEAMIENTO PERSONERIA FIRMADO {pz['nurej']} ({pz['slug']})")
        rd_firm = PdfReader(io.BytesIO(b_firm))
        w_firm = PdfWriter()
        for pg in rd_firm.pages:
            w_firm.add_page(pg)
        for pg in dossier_rd.pages:
            w_firm.add_page(pg)
        p_firm = OUT_FIRMADOS / fname_firmado
        with p_firm.open("wb") as fh:
            w_firm.write(fh)

        mb_firm = p_firm.stat().st_size / (1024 * 1024)
        assert mb_firm < 2.0, f"ERROR: {p_firm.name} pesa {mb_firm:.2f} MB (>= 2.0 MB límite SIREJ-WEB)"

        # 3) Word .docx editable y Markdown completo
        p_md = OUT_TEXTOS / f"{pz['orden']:02d}_NUREJ_{pz['nurej']}_{pz['slug']}_SANEAMIENTO_BGA_BISA_COMPLETO.md"
        p_md.write_text(md_full, encoding="utf-8")
        p_docx = OUT_DOCX / f"{pz['orden']:02d}_{fname_roja.replace('.pdf', '.docx')}"
        export_docx_a4(md_full, p_docx)
        all_md.append(md_full)

        # Renderizar Pág. 1 y última página del memorial para inspección visual rápida
        n_mem = len(rd_firm.pages)
        vdoc = pdfium.PdfDocument(str(p_firm))
        vdoc[0].render(scale=1.35).to_pil().save(tmp / f"preview_{pz['orden']:02d}_{pz['slug']}_p1.png")
        vdoc[n_mem - 1].render(scale=1.35).to_pil().save(tmp / f"preview_{pz['orden']:02d}_{pz['slug']}_plast.png")
        if pz["orden"] == 1:
            vdoc[n_mem].render(scale=1.35).to_pil().save(tmp / "preview_lamina_01.png")
            vdoc[n_mem + 2].render(scale=1.35).to_pil().save(tmp / "preview_lamina_03.png")
            vdoc[n_mem + 4].render(scale=1.35).to_pil().save(tmp / "preview_lamina_05.png")

        info = {
            "orden": pz["orden"],
            "organo": pz["slug"],
            "nurej": pz["nurej"],
            "idunidad": pz["idunidad"],
            "paginas_memorial": n_mem,
            "paginas_totales_con_7_laminas": n_mem + len(dossier_rd.pages),
            "mb_firmado_sirej": round(mb_firm, 2),
            "ruta_firmado_sirej": str(p_firm),
            "ruta_carpeta_roja": str(p_roja),
            "ruta_docx": str(p_docx),
            "ruta_md": str(p_md),
            "sha256_firmado": hashlib.sha256(p_firm.read_bytes()).hexdigest(),
        }
        resumen.append(info)
        print(
            f"[{pz['orden']}/{len(PIEZAS)}] {pz['slug']} (NUREJ {pz['nurej']}): "
            f"memorial={n_mem}p + 7 láminas = {info['paginas_totales_con_7_laminas']}p | "
            f"{mb_firm:.2f} MB (< 2.0 MB OK)"
        )

    p_resumen = OUT_ROOT / "00_RESUMEN_4_INCIDENTES_SANEAMIENTO_PERSONERIA_BGA_BISA_03DIC2026.json"
    p_resumen.write_text(json.dumps(resumen, indent=2, ensure_ascii=False), encoding="utf-8")

    # Preparar registro íntegro para cerebro_sirej.db (Regla Global 6)
    registro_db = {
        "nurej": "10147359, 10137920, 10137921",
        "caso_frente": "01_bancario",
        "tipo_registro": "INCIDENTE_SANEAMIENTO_PERSONERIA_GANADERO_Y_BISA_4_ORGANOS",
        "titulo": (
            "INCIDENTE PREVIO DE SANEAMIENTO PROCESAL DE ORDEN PÚBLICO, ACREDITACIÓN REGISTRAL SEPREC "
            "Y CONTROL DE PERSONERÍA/LEGITIMACIÓN COMO CONDICIÓN SINE QUA NON — BANCO GANADERO S.A. Y BANCO BISA S.A. "
            "(JUZGADO 7° CIVIL 10147359, SALA CIVIL 2ª REG. FS. 3346–3352, JUZGADO 14° CIVIL 10137920 Y JUZGADO 11° CIVIL 10137921)"
        ),
        "resumen_corto": (
            "Ante las ediciones SIREJ del 02/12/2026 (KEJQ0) en NUREJ 10147359, la devolución del NUREJ 10137920 (01/12/2026), "
            "la notificación del 02/12/2026 en NUREJ 10137921 (J11°) y el Cargo SIREJ-WEB 18637257 (02/12/2026 15:48:35), se "
            "compilaron 4 Incidentes Previos de Saneamiento Procesal exigiendo a Banco Ganadero S.A. (Poder 365/2020 revocado "
            "20/05/2025, Matrícula 1028421024 vencida 722 días, SEPREC 1199780/2026 QR 9W29XVMAN6 y U65DHJSRAA), a Banco BISA S.A. "
            "(baja Pradel 17/04/2026 y 0 registros de Bellido/Romay Poder 29/2026 en SEPREC 1199706/2026 QR 6MN94L5MM5) y a todos "
            "los terceros/anotados acreditar legitimación SEPREC vigente como condición sine qua non para proseguir."
        ),
        "contenido_completo": "\n\n================================================================================\n\n".join(all_md),
        "archivos_vinculados": json.dumps(
            [r["ruta_firmado_sirej"] for r in resumen]
            + [r["ruta_carpeta_roja"] for r in resumen]
            + [r["ruta_docx"] for r in resumen],
            ensure_ascii=False,
        ),
        "cargos_sirej": "18637257, 18615286, 18608522, 18608457, 18615912, 18610753",
        "modelo_origen": "Antigravity",
    }
    p_json_db = OUT_ROOT / "registro_memoria_modelos_saneamiento_bga_bisa_03dic2026.json"
    p_json_db.write_text(json.dumps(registro_db, indent=2, ensure_ascii=False), encoding="utf-8")
    print("JSON_DB_LISTO:", p_json_db)


if __name__ == "__main__":
    main()
