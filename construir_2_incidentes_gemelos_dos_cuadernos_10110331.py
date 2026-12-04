#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
construir_2_incidentes_gemelos_dos_cuadernos_10110331.py

Construye en formato DOBLE (PDF A4 escala de grises < 9.0 MB + WORD .DOCX editable), CADA UNO CON
FIRMAS GRÁFICAS NÍTIDAS INCRUSTADAS Y CON TODAS SUS PRUEBAS Y SCREENSHOTS INTEGRADOS, depositándolos
en la carpeta distinguida:
  /Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS/00_LISTOS_PARA_MANDAR_MARCELA_10110331_PDF_Y_WORD/
    ├── 01_PDF_FIRMADOS_CON_PRUEBAS_PARA_MANDAR/
    └── 02_WORD_DOCX_FIRMADOS_CON_PRUEBAS/

Documentos generados aquí (04, 05, 06 y 07 — complementando 01, 02 y 03 de Magistratura):
  04. SALA SOCIAL Y ADMINISTRATIVA PRIMERA (NUREJ 10110331):
      Primer Incidente por los «Dos Cuadernos» (Unilateralidad, Asimetría, 5 Archivos en 0 Bytes,
      Apelaciones Omitidas, 12 Memoriales sin firma de Marcela Vargas), Principio de Informalismo,
      Otrosí de Comunicación Recíproca con Copia a Juzgado 4° y Magistratura (3 Denuncias Ley 025)
      + 3 Firmas nítidas + Pruebas completas.
  05. JUZGADO 4° DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL DE SUCRE (NUREJ 10110331):
      Primer Incidente Autónomo de Nulidad y Saneamiento por los «Dos Cuadernos», Principio de
      Informalismo, Exigencia de Auto Interlocutorio Motivado, Abstención de Allanamiento en Calle
      Colón 2056, Otrosí de Comunicación Recíproca con Copia a Sala Social 1ª y Magistratura
      + 3 Firmas nítidas + Pruebas completas.
  06. SALA SOCIAL Y ADMINISTRATIVA PRIMERA (NUREJ 10110331):
      Apersonamiento Societario EXCLUSIVO SOLO DE MARVIN GILMAR MEDRANO CHAMOSO (VASER LIPO CENTER
      S.R.L., NIT/SEPREC 183728027 QR: GX5X12Y891, Poder 224/2026 QR: F37moRvsfJC2) con SU FIRMA
      NÍTIDA INCRUSTADA + Abogado RPA 5571820JCSG, Otrosí de Comunicación con Copia a Juzgado 4°
      + Pruebas completas.
  07. JUZGADO 4° DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL DE SUCRE (NUREJ 10110331):
      Apersonamiento Societario EXCLUSIVO SOLO DE MARVIN GILMAR MEDRANO CHAMOSO (VASER LIPO CENTER
      S.R.L.) con SU FIRMA NÍTIDA INCRUSTADA + Abogado RPA 5571820JCSG, exigiendo actualización de
      PARTES en SIREJ, exclusión de medidas contra socio cuotista (Art. 195 C.Com. y AV 131/2026),
      Otrosí de Comunicación con Copia a Sala Social 1ª + Pruebas completas.
"""

from __future__ import annotations

import io
import json
import re
import shutil
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm as DocxCm, Pt as DocxPt, RGBColor
import numpy as np
import pypdfium2 as pdfium
from PIL import Image, ImageFilter, ImageOps
from pypdf import PdfReader, PdfWriter
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas
from reportlab.platypus import (
    Image as RLImage,
    KeepTogether,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
ANX_10110331 = BASE / "00_ANEXOS_QR" / "10110331"
FIRMAS_DIR = BASE / "00_FIRMAS_GRAFICAS"
EXP_J4 = BASE / "04_EXPEDIENTES_SIREJ" / "02_LABORAL_CNS" / "10110331_Marcela_Lab4"
ACTS_J4 = EXP_J4 / "AUTOS_DE_VISTA_Y_APELACIONES_20261127"
DOSSIER_J4 = EXP_J4 / "DOSSIER_PRUEBAS_MAGISTRATURA_MANIPULACION_SIREJ_Y_PRUEBAS_NO_SUBIDAS"
CAP_NOCHE_J4 = EXP_J4 / "CAPTURAS_CONGELADAS_27_NOV_2026_NOCHE_SHA256"
AV_DIR = BASE / "04_EXPEDIENTES_ACTUALIZADOS" / "02_LABORAL_CNS" / "00_AUTOS_DE_VISTA_SALA_SOCIAL_2026" / "01_PDFS_ORIGINALES"
MAG_3_DIR = BASE / "07_PAQUETES_MAGISTRATURA_SEPARADOS_30_21_27_NOV_2026"
CARGOS_26_DIR = BASE / "03_CARGOS_ENVIADOS" / "ENVIOS_26_NOV_2026"

RED_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
MASTER_SEND_DIR = RED_DIR / "00_LISTOS_PARA_MANDAR_MARCELA_10110331_PDF_Y_WORD"
SEND_PDF_DIR = MASTER_SEND_DIR / "01_PDF_FIRMADOS_CON_PRUEBAS_PARA_MANDAR"
SEND_DOCX_DIR = MASTER_SEND_DIR / "02_WORD_DOCX_FIRMADOS_CON_PRUEBAS"

OUT_DIR = BASE / "02_FIRMADOS_LISTOS" / "INCIDENTES_DOS_CUADERNOS_10110331_28_NOV_2026"
MASTER_MIRROR_DIR = BASE / "11_PAQUETE_MAESTRO_PARA_MANDAR_MARCELA_28_NOV_2026"
TMP_IMG = OUT_DIR / "_tmp_imgs_gris"


def clean_crisp_signature_png(src: Path, dst: Path, despeckle: bool = False) -> Path:
    """Limpia fondo, elimina motas sueltas del escaneo (despeckle) y oscurece el trazo en tinta negra nítida."""
    dst.parent.mkdir(parents=True, exist_ok=True)
    im = Image.open(src).convert("RGBA")
    arr = np.array(im, dtype=np.uint8)
    lum = (0.299 * arr[:, :, 0] + 0.587 * arr[:, :, 1] + 0.114 * arr[:, :, 2]).astype(np.uint8)
    ink = (lum < 232) & (arr[:, :, 3] >= 25)

    if despeckle:
        # Eliminar motas aisladas pequeñas usando filtro mediano sobre máscara binaria + vecindad 5x5
        mask_im = Image.fromarray((ink.astype(np.uint8) * 255), mode="L")
        med = np.array(mask_im.filter(ImageFilter.MedianFilter(size=5))) > 127
        # Conservar trazos reales conectados a densidad suficiente en ventana 7x7
        pad = np.pad(ink.astype(np.int32), 3, mode="constant")
        neigh = sum(pad[3 + dy : 3 + dy + ink.shape[0], 3 + dx : 3 + dx + ink.shape[1]] for dy in range(-3, 4) for dx in range(-3, 4))
        ink = ink & (med | (neigh >= 10))

    dark_lum = np.clip((lum.astype(np.float32) * 0.35), 0, 255).astype(np.uint8)
    out = np.zeros_like(arr)
    out[:, :, 0] = np.where(ink, dark_lum, 255)
    out[:, :, 1] = np.where(ink, dark_lum, 255)
    out[:, :, 2] = np.where(ink, dark_lum, 255)
    out[:, :, 3] = np.where(ink, 255, 0)

    # Recortar márgenes vacíos dejando un pequeño borde limpio
    ys, xs = np.where(ink)
    if len(xs) > 0 and len(ys) > 0:
        x0, x1 = max(0, int(xs.min()) - 10), min(out.shape[1], int(xs.max()) + 10)
        y0, y1 = max(0, int(ys.min()) - 10), min(out.shape[0], int(ys.max()) + 10)
        out = out[y0:y1, x0:x1]

    Image.fromarray(out, mode="RGBA").save(dst, format="PNG", optimize=True)
    return dst


def to_grayscale_jpeg(src: Path, dst: Path, max_px: int = 1500, quality: int = 76) -> Path:
    dst.parent.mkdir(parents=True, exist_ok=True)
    im = ImageOps.exif_transpose(Image.open(src)).convert("L")
    im = ImageOps.autocontrast(im, cutoff=0.6)
    w, h = im.size
    if max(w, h) > max_px:
        sc = max_px / float(max(w, h))
        im = im.resize((int(w * sc), int(h * sc)), Image.Resampling.LANCZOS)
    im.save(dst, format="JPEG", quality=quality, optimize=True)
    return dst


def pdf_page_to_gray_jpeg(pdf_path: Path, page_idx0: int, dst: Path, scale: float = 1.9, quality: int = 76) -> Path:
    dst.parent.mkdir(parents=True, exist_ok=True)
    doc = pdfium.PdfDocument(str(pdf_path))
    idx = min(max(0, page_idx0), len(doc) - 1)
    pil_im = ImageOps.autocontrast(doc[idx].render(scale=scale).to_pil().convert("L"), cutoff=0.6)
    doc.close()
    pil_im.save(dst, format="JPEG", quality=quality, optimize=True)
    return dst


def rl_img_fit(img_path: Path, max_w: float, max_h: float) -> RLImage:
    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = min(max_w / float(iw), max_h / float(ih))
    return RLImage(str(img_path), width=iw * ratio, height=ih * ratio)


def make_pair_plate(im1: Path, cap1: str, im2: Path, cap2: str, header_txt: str, st_hdr: ParagraphStyle, st_cap: ParagraphStyle) -> KeepTogether:
    t = Table(
        [
            [Paragraph(header_txt, st_hdr), ""],
            [rl_img_fit(im1, 7.1 * cm, 6.0 * cm), rl_img_fit(im2, 7.1 * cm, 6.0 * cm)],
            [Paragraph(cap1, st_cap), Paragraph(cap2, st_cap)],
        ],
        colWidths=[7.5 * cm, 7.5 * cm],
        style=TableStyle([
            ("SPAN", (0, 0), (1, 0)),
            ("BACKGROUND", (0, 0), (1, 0), colors.HexColor("#E2E2E2")),
            ("BOX", (0, 0), (-1, -1), 0.75, colors.black),
            ("INNERGRID", (0, 1), (-1, -1), 0.45, colors.HexColor("#555555")),
            ("LINEBELOW", (0, 0), (1, 0), 0.65, colors.black),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("VALIGN", (0, 1), (-1, 1), "MIDDLE"),
            ("VALIGN", (0, 2), (-1, 2), "TOP"),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ]),
    )
    return KeepTogether([Spacer(1, 4), t, Spacer(1, 6)])


def make_separator_page(num_str: str, title_str: str, desc_str: str) -> bytes:
    buf = io.BytesIO()
    w, h = A4
    c = canvas.Canvas(buf, pagesize=A4)
    c.setStrokeColor(colors.black)
    c.setFillColor(colors.HexColor("#EAEAEA"))
    c.rect(3.0 * cm, h - 9.2 * cm, w - 6.0 * cm, 4.2 * cm, fill=1, stroke=1)
    c.setFillColor(colors.black)
    c.setFont("Times-Bold", 13.0)
    c.drawCentredString(w / 2.0, h - 6.0 * cm, "NUREJ: 10110331 · CUADERNO PROBATORIO CON SCREENSHOTS Y CÓDIGOS QR")
    c.setFont("Times-Bold", 15.0)
    c.drawCentredString(w / 2.0, h - 7.2 * cm, num_str)

    styles = getSampleStyleSheet()
    st_t = ParagraphStyle("ST", parent=styles["Normal"], fontName="Times-Bold", fontSize=12.5, leading=16.5, alignment=TA_CENTER)
    st_d = ParagraphStyle("SD", parent=styles["Normal"], fontName="Times-Roman", fontSize=11.5, leading=15.5, alignment=TA_JUSTIFY)

    p1 = Paragraph(title_str, st_t)
    _, h1 = p1.wrap(w - 6.4 * cm, 6.0 * cm)
    p1.drawOn(c, 3.2 * cm, h - 10.6 * cm - h1)

    p2 = Paragraph(desc_str, st_d)
    _, h2 = p2.wrap(w - 6.4 * cm, 10.0 * cm)
    p2.drawOn(c, 3.2 * cm, h - 11.4 * cm - h1 - h2)

    c.showPage()
    c.save()
    return buf.getvalue()


def append_pdf_as_gray_a4(writer: PdfWriter, src_path: Path, max_pages: int | None = None, scale: float = 1.75, quality: int = 70) -> int:
    added = 0
    w_a4, h_a4 = A4
    margin = 20.0
    if src_path.suffix.lower() in (".jpg", ".jpeg", ".png"):
        pil_im = ImageOps.autocontrast(ImageOps.exif_transpose(Image.open(src_path)).convert("L"), cutoff=0.6)
        pages_pil = [pil_im]
    else:
        doc = pdfium.PdfDocument(str(src_path))
        total = len(doc) if max_pages is None else min(len(doc), max_pages)
        pages_pil = [ImageOps.autocontrast(doc[i].render(scale=scale).to_pil().convert("L"), cutoff=0.6) for i in range(total)]
        doc.close()

    for pil_im in pages_pil:
        if max(pil_im.size) > 1550:
            sc = 1550.0 / max(pil_im.size)
            pil_im = pil_im.resize((int(pil_im.width * sc), int(pil_im.height * sc)), Image.Resampling.LANCZOS)
        ib = io.BytesIO()
        pil_im.save(ib, format="JPEG", quality=quality, optimize=True)
        ib.seek(0)
        iw, ih = pil_im.size
        ratio = min((w_a4 - 2 * margin) / float(iw), (h_a4 - 2 * margin) / float(ih))
        dw, dh = iw * ratio, ih * ratio
        pb = io.BytesIO()
        c = canvas.Canvas(pb, pagesize=A4)
        c.drawImage(ImageReader(ib), (w_a4 - dw) / 2.0, (h_a4 - dh) / 2.0, width=dw, height=dh)
        c.showPage()
        c.save()
        pb.seek(0)
        writer.add_page(PdfReader(pb).pages[0])
        added += 1
    return added


def make_on_page(cintilla: str):
    w, h = A4

    def _on_first(canv: canvas.Canvas, doc):
        canv.saveState()
        canv.setStrokeColor(colors.black)
        canv.setLineWidth(0.5)
        canv.line(3.0 * cm, 2.35 * cm, w - 3.0 * cm, 2.35 * cm)
        canv.setFont("Times-Roman", 10.5)
        canv.drawCentredString(w / 2.0, 1.80 * cm, str(doc.page))
        canv.restoreState()

    def _on_later(canv: canvas.Canvas, doc):
        canv.saveState()
        y_line = h - 4.15 * cm
        canv.setFont("Times-Bold", 9.0)
        canv.setFillColor(colors.black)
        canv.drawString(3.0 * cm, y_line + 0.14 * cm, cintilla)
        canv.setStrokeColor(colors.black)
        canv.setLineWidth(0.5)
        canv.line(3.0 * cm, y_line, w - 3.0 * cm, y_line)

        canv.line(3.0 * cm, 2.35 * cm, w - 3.0 * cm, 2.35 * cm)
        canv.setFont("Times-Roman", 10.5)
        canv.drawCentredString(w / 2.0, 1.80 * cm, str(doc.page))
        canv.restoreState()

    return _on_first, _on_later


def strip_html(html: str) -> str:
    txt = html.replace("<br/>", "\n").replace("<br>", "\n")
    return re.sub(r"<[^>]+>", "", txt)


def build_docx_with_proofs(
    out_docx: Path,
    cintilla: str,
    box_top: str,
    dest: str,
    suma: str,
    exordio: str,
    blocks: list[tuple[str, object]],
    firmas_info: list[tuple[Path, str]],
    anexos: list[tuple[str, str, list[Path]]],
) -> None:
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
    rh = hdr.add_run(cintilla)
    rh.bold = True
    rh.font.name = "Times New Roman"
    rh.font.size = DocxPt(9.0)
    rh.font.color.rgb = RGBColor(0, 0, 0)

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

    t_top = d.add_table(rows=1, cols=1)
    t_top.style = "Table Grid"
    p0 = t_top.rows[0].cells[0].paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rt = p0.add_run(box_top)
    rt.bold = True
    rt.font.name = "Times New Roman"
    rt.font.size = DocxPt(12.0)

    add_p(dest, bold=True, size=12.5, align=WD_ALIGN_PARAGRAPH.LEFT)

    t_sm = d.add_table(rows=1, cols=1)
    t_sm.style = "Table Grid"
    ps = t_sm.rows[0].cells[0].paragraphs[0]
    ps.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    rs = ps.add_run(strip_html(suma))
    rs.bold = True
    rs.font.name = "Times New Roman"
    rs.font.size = DocxPt(11.5)

    add_p(strip_html(exordio), size=12.5)

    for kind, val in blocks:
        if kind == "h":
            add_p(str(val), bold=True, size=12.0, align=WD_ALIGN_PARAGRAPH.LEFT)
        elif kind == "p":
            add_p(strip_html(str(val)), size=12.5)
        elif kind == "pair":
            im1, cap1, im2, cap2, htxt = val  # type: ignore[misc]
            add_p(str(htxt), bold=True, size=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)
            ti = d.add_table(rows=2, cols=2)
            ti.style = "Table Grid"
            ti.rows[0].cells[0].paragraphs[0].add_run().add_picture(str(im1), width=DocxCm(7.0))
            ti.rows[0].cells[1].paragraphs[0].add_run().add_picture(str(im2), width=DocxCm(7.0))
            ti.rows[1].cells[0].text = str(cap1)
            ti.rows[1].cells[1].text = str(cap2)

    # Tabla de firmas gráficas incrustadas
    ts = d.add_table(rows=2, cols=len(firmas_info))
    img_w = DocxCm(4.3 if len(firmas_info) == 3 else 5.0)
    for idx_f, (sig_p, sig_lbl) in enumerate(firmas_info):
        pf = ts.rows[0].cells[idx_f].paragraphs[0]
        pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf.add_run().add_picture(str(sig_p), width=img_w)
        pl = ts.rows[1].cells[idx_f].paragraphs[0]
        pl.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rl = pl.add_run(strip_html(sig_lbl))
        rl.bold = True
        rl.font.name = "Times New Roman"
        rl.font.size = DocxPt(9.5)

    # Integrar todos los Anexos Probatorios en escala de grises dentro del propio Word .DOCX
    for idx_a, (anx_tit, anx_desc, anx_files) in enumerate(anexos, start=1):
        d.add_page_break()
        add_p(f"SEPARADOR PROBATORIO {idx_a:02d} — {anx_tit}", bold=True, size=12.5, align=WD_ALIGN_PARAGRAPH.CENTER)
        add_p(anx_desc, italic=True, size=11.0, align=WD_ALIGN_PARAGRAPH.JUSTIFY)
        for fp in anx_files:
            max_p = 4 if "12__DOSSIER_SEPREC_QR" in fp.name else None
            if fp.suffix.lower() in (".jpg", ".jpeg", ".png"):
                im_g = ImageOps.autocontrast(ImageOps.exif_transpose(Image.open(fp)).convert("L"), cutoff=0.6)
                if max(im_g.size) > 1300:
                    sc = 1300.0 / max(im_g.size)
                    im_g = im_g.resize((int(im_g.width * sc), int(im_g.height * sc)), Image.Resampling.LANCZOS)
                jb = io.BytesIO()
                im_g.save(jb, format="JPEG", quality=60, optimize=True)
                jb.seek(0)
                pi = d.add_paragraph()
                pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
                pi.add_run().add_picture(jb, width=DocxCm(14.5))
            else:
                pdf_d = pdfium.PdfDocument(str(fp))
                tot = len(pdf_d) if max_p is None else min(len(pdf_d), max_p)
                for i in range(tot):
                    im_g = ImageOps.autocontrast(pdf_d[i].render(scale=1.35).to_pil().convert("L"), cutoff=0.6)
                    jb = io.BytesIO()
                    im_g.save(jb, format="JPEG", quality=58, optimize=True)
                    jb.seek(0)
                    pi = d.add_paragraph()
                    pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    pi.add_run().add_picture(jb, width=DocxCm(14.5))
                pdf_d.close()

    out_docx.parent.mkdir(parents=True, exist_ok=True)
    d.save(str(out_docx))


def build_all_four_labor_packages() -> dict:
    for d in (OUT_DIR, SEND_PDF_DIR, SEND_DOCX_DIR, MASTER_MIRROR_DIR):
        d.mkdir(parents=True, exist_ok=True)
    TMP_IMG.mkdir(parents=True, exist_ok=True)

    # Limpiar firmas con tinta negra intensa y despeckle para Marvin
    sig_marvin = clean_crisp_signature_png(FIRMAS_DIR / "firma_marvin_limpia.png", TMP_IMG / "sig_marvin_crisp.png", despeckle=True)
    sig_tapia = clean_crisp_signature_png(FIRMAS_DIR / "firma_ignacio_limpia.png", TMP_IMG / "sig_tapia_crisp.png", despeckle=False)
    sig_abog = clean_crisp_signature_png(FIRMAS_DIR / "firma_abogado_limpia.png", TMP_IMG / "sig_abog_crisp.png", despeckle=False)

    # Cargar las 3 boletas/comprobantes oficiales recién emitidas en SIREJ Plataforma Magistratura
    mag_manifest = MAG_3_DIR / "CARGOS_3_DENUNCIAS_MAGISTRATURA_SUBIDAS.json"
    mag_items: list[dict] = []
    mag_a4_paths: list[Path] = []
    mag_tickets: list[Path] = []
    if mag_manifest.is_file():
        mag_items = json.loads(mag_manifest.read_text(encoding="utf-8"))
        for it in mag_items:
            p_c = Path(it.get("cargo_a4_pdf", ""))
            if p_c.is_file():
                mag_a4_paths.append(p_c)
            p_t = Path(it.get("ticket_ws_pdf", "")) if it.get("ticket_ws_pdf") else None
            if p_t and p_t.is_file():
                mag_tickets.append(p_t)
    mag_mem_covers = sorted((MAG_3_DIR / "01_SOLO_MEMORIALES_Y_DOCX").glob("*__SOLO_MEMORIAL.pdf"))
    anx01_files = (mag_a4_paths + mag_tickets) if mag_a4_paths else mag_mem_covers

    im_boleta_m1 = pdf_page_to_gray_jpeg(mag_a4_paths[0], 0, TMP_IMG / "im_bol_m1.jpg") if len(mag_a4_paths) >= 1 else None
    im_boleta_m2 = pdf_page_to_gray_jpeg(mag_a4_paths[1], 0, TMP_IMG / "im_bol_m2.jpg") if len(mag_a4_paths) >= 2 else None
    im_boleta_m3 = pdf_page_to_gray_jpeg(mag_a4_paths[2], 0, TMP_IMG / "im_bol_m3.jpg") if len(mag_a4_paths) >= 3 else None

    fechas_mag = [it.get("fecha_hora_bo", "28/11/2026") for it in mag_items]
    f_m1 = fechas_mag[0] if len(fechas_mag) >= 1 else "28/11/2026"
    f_m2 = fechas_mag[1] if len(fechas_mag) >= 2 else "28/11/2026"
    f_m3 = fechas_mag[2] if len(fechas_mag) >= 3 else "28/11/2026"

    # Preparar screenshots y láminas en escala de grises
    im_shot_0b = to_grayscale_jpeg(ANX_10110331 / "21_SCREENSHOT_FORENSE_VOLCADO_SIREJ_0BYTES_Y_AUSENTES.png", TMP_IMG / "im_shot_0b.jpg")
    im_c18316833 = to_grayscale_jpeg(ANX_10110331 / "16_BOLETA_CARGO_SIREJ_18316833_18_SEP_2026_FISICO_PFRG1_VS_WEB_0BYTES.jpg", TMP_IMG / "im_c18316833.jpg")
    im_fs131 = pdf_page_to_gray_jpeg(ACTS_J4 / "ACT_386_18-11-2026_09_20_28_DECRETO_-__Sirej-DECRETO_-_18-11-2026_09_20_28.pdf", 0, TMP_IMG / "im_fs131.jpg")
    im_c18597483 = to_grayscale_jpeg(ANX_10110331 / "15_BOLETA_CARGO_SIREJ_18597483_24_NOV_2026_SALA_SOCIAL_1RA_F4_D97.jpg", TMP_IMG / "im_c18597483.jpg")
    im_dec24sep = pdf_page_to_gray_jpeg(ANX_10110331 / "18_SIREJ_DECRETO_24_SEP_2026_SALTO_FOJAS_1829_1840_NIEGA_ANEXOS.pdf", 0, TMP_IMG / "im_dec24sep.jpg")
    im_dec27nov = pdf_page_to_gray_jpeg(ANX_10110331 / "17_SIREJ_DECRETO_27_NOV_2026_12_48_02_JUZGADO_Y_NUREJ_EN_BLANCO.pdf", 0, TMP_IMG / "im_dec27nov.jpg")
    im_sinfirma = to_grayscale_jpeg(ANX_10110331 / "03_MEMORIAL_TARRAGA_Y_CUETO_PAG2_SIN_FIRMA_DE_MARCELA_VARGAS_RECIBIDO_18_NOV_2026.jpg", TMP_IMG / "im_sinfirma.jpg")
    im_auto27nov = to_grayscale_jpeg(ANX_10110331 / "04_AUTO_EN_BLANCO_27_NOV_2026_ORDENA_ALLANAMIENTO_EN_CALLE_COLON_2056_Y_DIAS_INHABILES.jpg", TMP_IMG / "im_auto27nov.jpg")

    p_seprec = ANX_10110331 / "11__CERTIFICADO_MATRICULA_COMERCIO_SEPREC_1176350_2026_VASER_LIPO_CENTER_SRL_MARVIN_MEDRANO_QR_GX5X12Y891.pdf"
    p_poder = ANX_10110331 / "12__DOSSIER_SEPREC_QR_VASER_LIPO_CENTER_SRL_REPRESENTANTE_LEGAL_MARVIN_GILMAR_MEDRANO_CHAMOSO_PODER_224_2026_QR_F37moRvsfJC2.pdf"
    p_av131 = AV_DIR / "01__AV_131_2026__02_SEP_2026__NUREJ_10140091_CNS1.pdf"
    p_av157 = AV_DIR / "03__AV_157_2026_CCF_002485__11_SEP_2026__NUREJ_10110331_MARCELA_VARGAS.pdf"
    p_partes = CAP_NOCHE_J4 / "01_10110331_EXPEDIENTE_PARTES.pdf"
    c10a_pdf = CARGOS_26_DIR / "CARGO_SIREJ_10110331_10A_SalaSocial1_Marcela_5Llaves_QR_20261127_064717_A4.pdf"

    im_seprec = pdf_page_to_gray_jpeg(p_seprec, 0, TMP_IMG / "im_seprec.jpg")
    im_poder = pdf_page_to_gray_jpeg(p_poder, 0, TMP_IMG / "im_poder.jpg")
    im_av131 = pdf_page_to_gray_jpeg(p_av131, 0, TMP_IMG / "im_av131.jpg")
    im_partes = pdf_page_to_gray_jpeg(p_partes, 0, TMP_IMG / "im_partes.jpg")

    styles = getSampleStyleSheet()
    st_box = ParagraphStyle("BX", parent=styles["Normal"], fontName="Times-Bold", fontSize=11.8, leading=14.8, alignment=TA_CENTER)
    st_dest = ParagraphStyle("DT", parent=styles["Normal"], fontName="Times-Bold", fontSize=12.5, leading=15.8, spaceBefore=6, spaceAfter=6)
    st_suma = ParagraphStyle("SM", parent=styles["Normal"], fontName="Times-Bold", fontSize=11.3, leading=14.6, alignment=TA_JUSTIFY)
    st_h2 = ParagraphStyle("H2", parent=styles["Normal"], fontName="Times-Bold", fontSize=11.5, leading=14.4)
    st_body = ParagraphStyle("BD", parent=styles["Normal"], fontName="Times-Roman", fontSize=12.5, leading=16.4, alignment=TA_JUSTIFY, spaceAfter=6)
    st_phdr = ParagraphStyle("PH", parent=styles["Normal"], fontName="Times-Bold", fontSize=9.5, leading=11.8, alignment=TA_CENTER)
    st_pcap = ParagraphStyle("PC", parent=styles["Normal"], fontName="Times-Roman", fontSize=8.8, leading=11.0, alignment=TA_CENTER)
    st_sig = ParagraphStyle("SG", parent=styles["Normal"], fontName="Times-Bold", fontSize=9.4, leading=12.0, alignment=TA_CENTER)

    def sec_hdr(txt: str) -> Table:
        return Table(
            [[Paragraph(txt, st_h2)]],
            colWidths=[15.0 * cm],
            style=TableStyle([
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#EAEAEA")),
                ("BOX", (0, 0), (-1, -1), 0.6, colors.black),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ]),
            spaceBefore=7,
            spaceAfter=5,
        )

    def box_nurej(txt: str) -> Table:
        return Table(
            [[Paragraph(txt, st_box)]],
            colWidths=[15.0 * cm],
            style=TableStyle([
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#EFEFEF")),
                ("BOX", (0, 0), (-1, -1), 1.0, colors.black),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]),
        )

    def box_suma(txt: str) -> Table:
        return Table(
            [[Paragraph(txt, st_suma)]],
            colWidths=[15.0 * cm],
            style=TableStyle([
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F7F7F7")),
                ("BOX", (0, 0), (-1, -1), 0.75, colors.black),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                ("LEFTPADDING", (0, 0), (-1, -1), 7),
                ("RIGHTPADDING", (0, 0), (-1, -1), 7),
            ]),
        )

    def bloque_firmas_pdf(firmas_info: list[tuple[Path, str]]) -> KeepTogether:
        n = len(firmas_info)
        max_w = (4.4 * cm) if n == 3 else (5.6 * cm)
        col_w = [15.0 * cm / n] * n
        fila_imgs = [rl_img_fit(sp, max_w, 2.3 * cm) for sp, _ in firmas_info]
        fila_lbls = [Paragraph(lbl, st_sig) for _, lbl in firmas_info]
        t = Table(
            [fila_imgs, fila_lbls],
            colWidths=col_w,
            style=TableStyle([
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, 0), "BOTTOM"),
                ("LINEABOVE", (0, 1), (-1, 1), 0.65, colors.black),
                ("TOPPADDING", (0, 1), (-1, 1), 4),
            ]),
        )
        return KeepTogether([Spacer(1, 8), t])

    # =========================================================================
    # BLOQUES COMUNES EXHAUSTIVOS PARA LOS 2 INCIDENTES GEMELOS (04 Y 05)
    # =========================================================================
    exordio_incidentes = (
        "<b>1. LIC. MARVIN GILMAR MEDRANO CHAMOSO</b>, mayor de edad, hábil por derecho, con C.I. N° 12740296, obrando en mi condición "
        "de único Gerente General y Representante Legal inscrito y vigente de la razón social empleadora autónoma <b>«VASER LIPO CENTER S.R.L.»</b> "
        "(Matrícula de Comercio SEPREC y NIT N° <b>183728027</b>, Certificado Oficial SEPREC N° 1176350/2026 con código <b>QR: GX5X12Y891</b>; "
        "Testimonio de Poder N° 224/2026 con código <b>QR DIRNOPLU: F37moRvsfJC2</b>), con domicilio legal inscrito en <b>Calle Colón N° 526, "
        "Oficina 1</b> de esta ciudad de Sucre; y <b>2. DR. IGNACIO PASTOR TAPIA VARGAS</b>, con C.I. N° 1115682 CH., interviniendo <b>única y "
        "exclusivamente <i>ad cautelam</i> bajo reserva expresa e incondicional del velo societario y separación patrimonial del socio cuotista "
        "reglada por el Artículo 195 del Código de Comercio, Escritura de Revocatoria N° 173/2022, SCP 0140/2019-S2, Cosa Juzgada del Auto de "
        "Vista Firme N° 131/2026 de 02/09/2026 y las 5 Llaves del Auto de Vista N° 157/2026 de 11/09/2026, sin asumir jamás legitimación pasiva "
        "personal</b>; ambos patrocinados por el <b>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG)</b>, dentro del proceso "
        "laboral signado con el <b>NUREJ 10110331 (Causa N° 30/21)</b> seguido a instancia de Marcela Ivonne Vargas Vargas, con todo respeto "
        "exponemos, promovemos incidente y pedimos:"
    )

    bloques_comunes_inc = [
        ("h", "I. INVOCACIÓN CONSTITUCIONAL DEL PRINCIPIO DE INFORMALISMO, VERDAD MATERIAL, PRO ACTIONE Y NO PRECLUSIÓN FRENTE A VÍAS DE HECHO.-"),
        ("p",
         "Al amparo directo de los <b>Artículos 13.I, 14.IV, 24, 109.I, 115 Parágrafos I y II, 119.I, 120.I, 122, 180 Parágrafo I y 410 Parágrafo II "
         "de la Constitución Política del Estado</b>, invocamos expresamente el <b>PRINCIPIO DE INFORMALISMO Y FAVORABILIDAD (<i>PRO ACTIONE</i>)</b> "
         "establecido por la jurisprudencia vinculante del Tribunal Constitucional Plurinacional (<b>SC 0642/2003-R, SC 0998/2012, SCP 0450/2012 "
         "[inexistencia de cosa juzgada o preclusión aparente frente a vulneración grave de derechos fundamentales] y SCP 0114/2025-S2</b>; "
         "concordante con el <b>Artículo 4 inciso l) de la Ley N° 2341</b>, <b>Artículos 15, 16, 17 Parágrafo I y 30 numeral 11 de la Ley N° 025</b> "
         "y <b>Artículo 1 numerales 14 y 16, Artículos 6, 95.I, 105.II y 106.I de la Ley N° 439</b> aplicables por el Art. 252 del CPT). Por imperio "
         "del Principio de Informalismo y de los <b>Artículos 78.I de la Ley N° 164 y 8.II–9 de la Ley N° 1080</b>, ninguna exigencia ritualista ni "
         "el propio desorden informático generado por la unidad de origen puede impedir la valoración directa en tres segundos de los <b>screenshots "
         "periciales, sellos físicos de recepción y certificados estatales con Código QR</b>."),
        ("h", "II. DEMOSTRACIÓN PERICIAL EXHAUSTIVA DE LOS «DOS CUADERNOS» PARALELOS Y UNILATERALES («HABLAR AL AIRE»): POR QUÉ EL CUADERNO DIGITAL NO CRUZA CON NUESTRAS APELACIONES NI RECURSOS.-"),
        ("p",
         "Del contraste milimétrico entre el volcado íntegro del módulo electrónico SIREJ del expediente (<b>303 archivos PDF equivalentes a 184 "
         "piezas únicas</b> sobre 476 asientos) y nuestras boletas físicas con código de barras, queda probado objetivamente que en la Causa N° 30/21 "
         "operaron <b>DOS CUADERNOS ASIMÉTRICOS</b> que desconectaron deliberadamente nuestras impugnaciones de su sustento probatorio:<br/>"
         "<b>1. Unilateralidad del 100 % en favor de 12 memoriales adversos SIN FIRMA de Marcela Vargas vs. sabotaje de CERO BYTES (0 B) a la defensa:</b> "
         "Los <b>doce (12) memoriales presentados por la contraparte durante todo 2026</b> (Cargos SIREJ <b>17319971, 17351748, 17565785, 17685480, "
         "17762939, 17912945, 18113144, 18181845, 18339217, 18393827, 18527191 y 18567312</b>) fueron suscritos únicamente por los abogados Edwin "
         "Tárraga Torrez y Humberto Cueto Arancibia <b>SIN LA FIRMA DE LA DEMANDANTE MARCELA IVONNE VARGAS VARGAS y sin poder especial adjunto</b>, "
         "violando de orden público los <b>Artículos 35, 38, 42 y 72 del CPC</b>; empero, el <b>100 %</b> fue escaneado íntegro y proveído con "
         "coerción inmediata. Por el contrario, <b>cinco (5) archivos de memoriales de la defensa pesan literalmente CERO BYTES (0 B) en SIREJ</b> "
         "(Cargos <b>17529462, 17706840, 18304673 y 18316833</b>), más <b>nueve (9) PDFs vacíos de 0 caracteres</b>; y en el <b>Cargo SIREJ 18316833 "
         "(18/09/2026)</b> la boleta física recibida en Plataforma (<b>operador PFRG1 F:6 D:1</b>) fue alterada en SIREJ Web a <i>«Secretaria - AICM0»</i> "
         "dejando el documento en <b>0 bytes</b>.<br/>"
         "<b>2. Recursos, apelaciones y oposiciones ni siquiera citados o suprimidos del portal SIREJ («hablar al aire»):</b> "
         "(a) La <b>Apelación Fundamentada de 07/05/2026 (Cargo 17662089, 10 págs.)</b> contra la liquidación de Bs. 111.426,31 —contestada el "
         "12/05/2026 (Cargo 17685480)— <b>jamás fue concedida ni mencionada</b> en el Auto de 22/05/2026; "
         "(b) La <b>Oposición Ejecutiva de 17/09/2026 (Cargo 18311141, 4 págs.)</b> jamás fue resuelta; "
         "(c) Fueron omitidos en la descarga SIREJ Web (<b>0 archivos</b>) los <b>Cargos 18260472 (07/09), 18545685 (12/11, recaudos en 17h), 18551905 "
         "(13/11, 56 págs. con 31 anexos QR que suspendió ejecución ipso jure bajo Art. 254.III CPC), 18597483 de 24/11/2026 hrs. 16:18:18 (Sala Social "
         "1ª CMSR0 F:4 D:97 con 97 documentos) y envíos 10A/10B de 27/11/2026 (Cargo 18611748)</b>; y "
         "(d) Del Testimonio de Apelación ordenado por más de <b>415 fojas</b> en el Auto de 10/11/2026, Secretaría remitió el 16/11/2026 apenas "
         "<b>Fs. 131 (~285 fojas cercenadas)</b>.<br/>"
         "<b>3. Foliación paralela fantasma (fs. 1829–1840), diez (10) Autos en blanco, Decreto de 27/11/2026 sin Juzgado ni NUREJ y allanamiento en "
         "dirección inexistente Calle Colón N° 2056:</b> El <b>Decreto de 24/09/2026</b> invoca fojas ficticias (<b>fs. 1829, 1830–1833 y 1835–1840</b>) "
         "negando anexos QR escaneados; se emitieron <b>diez (10) Autos sin número en 2026</b> (incluyendo carátula ajena <i>«Fernanda Salzar Serrano»</i> "
         "el 16/06/2026 y fecha futura 18->21/09); y el <b>27/11/2026</b> se subió primero un <b>Decreto a hrs. 12:48:02 con JUZGADO y NUREJ en blanco</b> "
         "y luego se dictó fuera de SIREJ el <b>10° Auto en blanco</b> ordenando allanamiento y días inhábiles en la dirección falsa e inexistente "
         "<b>«Calle Colón N° 2056»</b> (siendo el domicilio real SEPREC <b>Calle Colón N° 526 Of. 1</b>)."),
        ("h", "III. FUNDAMENTACIÓN JURÍDICA DE NULIDAD DE PLENO DERECHO (ARTS. 25.I, 115.II, 119.I Y 122 CPE; ARTS. 35, 38, 106.I, 254.III Y 400.II CPC; ART. 195 C.COM.).-"),
        ("p",
         "<b>1. Nulidad por falta de personería y ausencia de firma de la actora (Arts. 35, 38, 42 y 72 CPC):</b> En derecho procesal boliviano ningún "
         "abogado puede actuar como apoderado ni pedir medidas privativas de libertad o allanamientos domiciliarios sin mandato notarial expreso o sin "
         "la firma de la titular del derecho; la tramitación de doce (12) escritos sin firma de Marcela Vargas vicia de nulidad insubsanable la "
         "secuencia ejecutiva (Art. 106.I CPC y Art. 17.I Ley N° 025).<br/>"
         "<b>2. Nulidad constitucional por suspensión ope legis de competencia (Art. 122 CPE y Art. 254.III CPC):</b> Interpuesto el 13/11/2026 el "
         "Cargo SIREJ N° 18551905 (reposición con apelación alternativa aún no resuelta) y radicada/sorteada la alzada ante la Sala Social Primera "
         "(18/11, 20/11 y Cargo 18597483 D:97 de 24/11/2026), cualquier orden coercitiva posterior es nula de pleno derecho conforme al Art. 122 CPE.<br/>"
         "<b>3. Inviolabilidad domiciliaria (Art. 25.I CPE), separación societaria (Art. 195 C.Com. y Cosa Juzgada AV N° 131/2026) y Prejudicialidad "
         "Penal (Art. 400.II CPC):</b> Jamás puede librarse allanamiento sobre una dirección inexistente (Calle Colón N° 2056) ni ejecutarse patrimonio "
         "o libertad de un socio cuotista frente a obligaciones de una S.R.L. autónoma (<b>VASER LIPO CENTER S.R.L., NIT 183728027</b>), rigiendo además "
         "el <b>Sobreseimiento Penal Firme de 12/10/2026 (CUD 101102012300920)</b> y la denuncia penal conexa (CUD 101102012600364)."),
        ("h", "IV. SCREENSHOTS Y LÁMINAS FORENSES EN ESCALA DE GRISES (DETALLE ÍNTEGRO EN ANEXOS 01 A 05).-"),
        ("pair", (im_shot_0b, "Screenshot 01: 5 archivos de la defensa en 0 bytes vs. 100% de 12 memoriales adversos íntegros.",
                  im_c18316833, "Screenshot 02: Boleta física Cargo 18316833 (Plataforma PFRG1 F:6 D:1) alterada en SIREJ Web a AICM0 con 0 bytes.",
                  "LÁMINA 01 — SABOTAJE DE CERO BYTES (0 B) Y ALTERACIÓN DE ASIENTO EN SIREJ")),
        ("pair", (im_fs131, "Screenshot 03: Recepción en Sala Social 1ª de solo Fs. 131 frente a >415 fojas ordenadas (~285 fs. cercenadas).",
                  im_c18597483, "Screenshot 04: Boleta física Cargo SIREJ 18597483 (24/11/2026 Sala Social 1ª F:4 D:97) omitida en SIREJ Web.",
                  "LÁMINA 02 — AMPUTACIÓN DEL TESTIMONIO A FS. 131 Y OCULTAMIENTO DEL CARGO 18597483 (D:97)")),
        ("pair", (im_dec24sep, "Screenshot 05: Decreto 24/09/2026 con salto fantasma a fs. 1829–1840 negando anexos QR escaneados.",
                  im_dec27nov, "Screenshot 06: Decreto oficial SIREJ de 27/11/2026 hrs. 12:48:02 con JUZGADO y NUREJ en blanco.",
                  "LÁMINA 03 — FOLIACIÓN PARALELA FANTASMA (FS. 1829–1840) Y DECRETO EN BLANCO DE 27/11/2026")),
        ("pair", (im_sinfirma, "Screenshot 07: Memorial adverso de 17-18/11/2026 sin firma de Marcela Ivonne Vargas Vargas (Arts. 35, 38 y 42 CPC).",
                  im_auto27nov, "Screenshot 08: 10° Auto en blanco de 27/11/2026 ordenando allanamiento en dirección falsa Calle Colón N° 2056.",
                  "LÁMINA 04 — AUSENCIA DE FIRMA DE LA ACTORA Y ALLANAMIENTO NULO EN DIRECCIÓN INEXISTENTE")),
    ] + (
        [
            ("pair", (im_boleta_m1, f"Boleta Oficial SIREJ Plataforma 01 ({f_m1}): Denuncia Autónoma contra Secretaria J4° Carla Ramírez (Art. 187.16 Ley 025).",
                      im_boleta_m2, f"Boleta Oficial SIREJ Plataforma 02 ({f_m2}): Denuncia de Destitución contra Jueza J4° Olga Valda (Art. 188.I.12 Ley 025).",
                      "LÁMINA 05 — COMPROBANTES / BOLETAS OFICIALES DE INGRESO ANTE EL CONSEJO DE LA MAGISTRATURA (01 Y 02)")),
            ("pair", (im_boleta_m3, f"Boleta Oficial SIREJ Plataforma 03 ({f_m3}): Denuncia Autónoma por Asimetría y Dos Cuadernos contra Jueza J4° (Art. 187.14 Ley 025).",
                      im_shot_0b, "Contraste directo con el volcado informático de 5 archivos en 0 bytes que sustenta las 3 denuncias.",
                      "LÁMINA 06 — TERCERA BOLETA OFICIAL SIREJ MAGISTRATURA (03) Y CONTRASTE DE VOLCADO")),
        ]
        if (im_boleta_m1 and im_boleta_m2 and im_boleta_m3)
        else []
    ) + [
        ("h", "V. PUESTA EN CONOCIMIENTO FORMAL CON BOLETAS OFICIALES DE RECEPCIÓN SIREJ DE LAS TRES (3) DENUNCIAS DISCIPLINARIAS AUTÓNOMAS ANTE EL CONSEJO DE LA MAGISTRATURA (ARTS. 186, 187 Y 188 LEY N° 025).-"),
        ("p",
         "Dejando expresamente establecido que las anomalías de los «Dos Cuadernos» son atribuibles exclusivamente al Juzgado 4° del Trabajo y su "
         "Secretaría —habiendo sido la Sala Social y Administrativa Primera inducida en error mediante el envío mutilado de Fs. 131—, acompañamos "
         "integradas en las <b>Láminas 05–06</b> y en el <b>Anexo 01</b> las <b>TRES (3) BOLETAS Y COMPROBANTES OFICIALES DE INGRESO ELECTRÓNICO EN "
         "PLATAFORMA SIREJ SUCRE (UNIDAD 18020001 — CAUSA NUEVA)</b> de hoy 28 de noviembre de 2026:<br/>"
         f"<b>(1) Boleta Oficial 01 ({f_m1}):</b> Denuncia Autónoma N° 01 contra Abg. Carla A. Ramírez Sánchez (Secretaria Juzgado 4° Laboral) por "
         "<b>Art. 187 num. 16</b> (en concurrencia con Art. 187 num. 10 y Art. 186 nums. 6 y 7 Ley N° 025, con 10 pruebas);<br/>"
         f"<b>(2) Boleta Oficial 02 ({f_m2}):</b> Denuncia Autónoma N° 02 contra Dra. Olga Valda Guzmán (Jueza 4° Laboral) por Falta Gravísima de "
         "Destitución <b>Art. 188 Parágrafo I num. 12 Ley N° 025</b> (allanamiento con competencia suspendida y Solicitud de Suspensión Provisional "
         "Art. 197.II, con 7 pruebas); y<br/>"
         f"<b>(3) Boleta Oficial 03 ({f_m3}):</b> Denuncia Autónoma N° 03 contra Dra. Olga Valda Guzmán por Falta Grave <b>Art. 187 num. 14 Ley N° 025</b> "
         "(asimetría extrema de los «Dos Cuadernos», 12 memoriales sin firma de la actora vs. recursos omitidos y salto a fs. 1829–1840, con 7 pruebas)."),
    ]

    anexos_inc = [
        (
            "ANEXO 01 — LAS TRES (3) BOLETAS Y COMPROBANTES OFICIALES DE RECEPCIÓN SIREJ PLATAFORMA ANTE EL CONSEJO DE LA MAGISTRATURA (28/11/2026)",
            "Comprobantes y boletas oficiales emitidos por SIREJ Plataforma Sucre (Unidad 18020001 — Causa Nueva) acreditando el ingreso efectivo de las tres (3) denuncias disciplinarias autónomas firmadas con pruebas (Art. 187.16 Secretaria J4°, Art. 188.I.12 Destitución Jueza J4° y Art. 187.14 Asimetría Jueza J4°).",
            anx01_files,
        ),
        (
            "ANEXO 02 — SCREENSHOTS FORENSES DE ARCHIVOS EN 0 BYTES Y BOLETAS FÍSICAS OMITIDAS (CARGOS 18316833, 18545685, 18551905, 18597483 Y 18611748)",
            "Screenshot forense de 5 archivos defensivos en 0 bytes, Boleta Cargo 18316833 (PFRG1 vs AICM0), Sellos Cargos 18545685 y 18551905 (F:12 D:31), Boleta Cargo 18597483 (24/11/2026 Sala Social 1ª F:4 D:97) y Cargo 18611748.",
            [
                ANX_10110331 / "21_SCREENSHOT_FORENSE_VOLCADO_SIREJ_0BYTES_Y_AUSENTES.png",
                ANX_10110331 / "16_BOLETA_CARGO_SIREJ_18316833_18_SEP_2026_FISICO_PFRG1_VS_WEB_0BYTES.jpg",
                ANX_10110331 / "15_BOLETA_CARGO_SIREJ_18597483_24_NOV_2026_SALA_SOCIAL_1RA_F4_D97.jpg",
                DOSSIER_J4 / "05_CARGOS_SIREJ_Y_SELLOS_FOTOGRAFICOS" / "SELLO_CARGO_SIREJ_18545685_12_NOV_2026_11H13_F1_D0_CUMPLIMIENTO_RECAUDOS_1RA_APELACION.jpg",
                DOSSIER_J4 / "05_CARGOS_SIREJ_Y_SELLOS_FOTOGRAFICOS" / "SELLO_CARGO_SIREJ_18551905_13_NOV_2026_11H40_F12_D31_2DA_APELACION_PENDIENTE_CONCESION.jpg",
                c10a_pdf,
            ],
        ),
        (
            "ANEXO 03 — ACTUADOS ANÓMALOS DE LOS «DOS CUADERNOS»: FS. 131, SALTO FS. 1829–1840, AUTOS EN BLANCO Y ALLANAMIENTO EN CALLE COLÓN 2056",
            "Recepción de solo Fs. 131 en Sala Social 1ª, Decreto 24/09/2026 (salto fs. 1829–1840), Auto 16/06/2026 («Fernanda Salzar Serrano»), Auto futuro 18->21/09/2026, Decreto 27/11/2026 12:48:02 en blanco, Memorial sin firma de Marcela Vargas y Auto en blanco 27/11/2026.",
            [
                ACTS_J4 / "ACT_386_18-11-2026_09_20_28_DECRETO_-__Sirej-DECRETO_-_18-11-2026_09_20_28.pdf",
                ANX_10110331 / "18_SIREJ_DECRETO_24_SEP_2026_SALTO_FOJAS_1829_1840_NIEGA_ANEXOS.pdf",
                ANX_10110331 / "19_SIREJ_AUTO_16_JUN_2026_BLANCO_FERNANDA_SALZAR_SERRANO.pdf",
                ANX_10110331 / "20_SIREJ_AUTO_18_SEP_2026_BLANCO_FECHADO_FUTURO_21_SEP.pdf",
                ANX_10110331 / "17_SIREJ_DECRETO_27_NOV_2026_12_48_02_JUZGADO_Y_NUREJ_EN_BLANCO.pdf",
                ANX_10110331 / "03_MEMORIAL_TARRAGA_Y_CUETO_PAG2_SIN_FIRMA_DE_MARCELA_VARGAS_RECIBIDO_18_NOV_2026.jpg",
                ANX_10110331 / "04_AUTO_EN_BLANCO_27_NOV_2026_ORDENA_ALLANAMIENTO_EN_CALLE_COLON_2056_Y_DIAS_INHABILES.jpg",
            ],
        ),
        (
            "ANEXO 04 — PRECEDENTES RECTORES DE SALA SOCIAL: AUTO DE VISTA FIRME N° 131/2026 (ART. 195 C.COM.) Y AUTO DE VISTA N° 157/2026",
            "Auto de Vista Firme N° 131/2026 de 02/09/2026 (Cosa Juzgada sobre separación patrimonial societaria Art. 195 C.Com.) y Auto de Vista N° 157/2026 de 11/09/2026 dictado en NUREJ 10110331.",
            [p_av131, p_av157],
        ),
        (
            "ANEXO 05 — PERSONERÍA SOCIETARIA CON CÓDIGO QR: SEPREC 183728027 (QR: GX5X12Y891) Y PODER N° 224/2026 (QR: F37moRvsfJC2)",
            "Certificado SEPREC N° 1176350/2026 de VASER LIPO CENTER S.R.L. (Calle Colón N° 526 Of. 1) y Testimonio de Poder N° 224/2026 otorgado al Lic. Marvin Gilmar Medrano Chamoso.",
            [p_seprec, p_poder],
        ),
    ]

    firmas_3 = [
        (sig_marvin, "LIC. MARVIN G. MEDRANO CHAMOSO<br/>C.I. 12740296 · Rep. Legal Exclusivo<br/>VASER LIPO CENTER S.R.L. (NIT 183728027)"),
        (sig_tapia, "DR. IGNACIO P. TAPIA VARGAS<br/>C.I. 1115682 CH. · AD CAUTELAM<br/>(Reserva Velo Art. 195 C.Com. y AV 131/2026)"),
        (sig_abog, "DR. JULIO CÉSAR SAAVEDRA G.<br/>ABOGADO PATROCINANTE<br/>MATRÍCULA RPA N° 5571820JCSG"),
    ]

    # =========================================================================
    # BLOQUES EXCLUSIVOS PARA APERSONAMIENTO SOLO DE MARVIN MEDRANO (06 Y 07)
    # =========================================================================
    exordio_solo_marvin = (
        "<b>LIC. MARVIN GILMAR MEDRANO CHAMOSO</b>, mayor de edad, hábil por derecho, con <b>C.I. N° 12740296</b>, compareciendo "
        "<b>ÚNICA Y EXCLUSIVAMENTE EN NOMBRE Y REPRESENTACIÓN LEGAL DE LA SOCIEDAD COMERCIAL EMPLEADORA «VASER LIPO CENTER S.R.L.»</b>, "
        "persona jurídica autónoma inscrita bajo Matrícula de Comercio SEPREC y NIT N° <b>183728027</b> conforme acredita el "
        "<b>Certificado Oficial de Actualización de Matrícula SEPREC N° 1176350/2026 (código óptico verificable en tres segundos "
        "QR: GX5X12Y891)</b> y el <b>Testimonio de Poder de Administración y Representación Legal N° 224/2026 otorgado ante Notaría "
        "de Fe Pública (código óptico QR DIRNOPLU: F37moRvsfJC2)</b>, con domicilio legal y fiscal registrado en <b>Calle Colón N° 526, "
        "Planta Baja, Oficina N° 1</b> de esta ciudad de Sucre, patrocinado por el abogado <b>Dr. Julio César Saavedra Gonzales "
        "(Matrícula RPA N° 5571820JCSG — ICACH N° 4582)</b>, dentro del proceso laboral signado con el <b>NUREJ 10110331 (Causa N° "
        "30/21)</b> seguido por Marcela Ivonne Vargas Vargas, ante Vuestra(s) Autoridad(es) con todo respeto me apersono y pido:"
    )

    bloques_comunes_marvin = [
        ("h", "I. SUPREMACÍA CONSTITUCIONAL Y SOCIETARIA (ARTS. 410.II, 14.IV, 52, 115.II, 180.I Y 308.I CPE; LEY N° 025; ARTS. 29, 127, 165 Y 195 CÓDIGO DE COMERCIO Y LEY N° 1398 SEPREC) Y PRINCIPIO DE INFORMALISMO.-"),
        ("p",
         "Por mandato jerárquico del <b>Artículo 410 Parágrafo II de la Constitución Política del Estado</b>, las garantías constitucionales "
         "de personalidad jurídica diferenciada, libre asociación empresarial y debido proceso (<b>Arts. 14.IV, 52, 115.I–II, 180.I y 308.I CPE</b>), "
         "junto con la <b>Ley N° 025 del Órgano Judicial (Arts. 15–17 y 94)</b>, el <b>Código de Comercio (Arts. 5, 25, 29 num. 5, 31, 127, 133, 165 "
         "y 195)</b>, la <b>Ley N° 1398 de Registro de Comercio (SEPREC)</b> y el <b>Artículo 78 Parágrafo I de la Ley N° 164 (plena fe probatoria "
         "del documento público con Código QR)</b> prevalecen de modo absoluto sobre cualquier aplicación preconstitucional o ritualista del Decreto "
         "Ley N° 16896 (CPT). Asimismo, bajo el <b>Principio de Informalismo y Anti-Preclusión frente a indefensión (SC 0642/2003-R, SCP 0450/2012; "
         "Arts. 95.I, 105.II y 106.I CPC por remisión del Art. 252 CPT)</b>, la personería del representante legal inscrito en SEPREC es de orden "
         "público y surte efectos frente a terceros desde su inscripción registral sin poder ser desconocida en ningún estado del proceso."),
        ("h", "II. ACREDITACIÓN ÓPTICA INMEDIATA DE REPRESENTACIÓN EXCLUSIVA DE «VASER LIPO CENTER S.R.L.», DOMICILIO REAL EN CALLE COLÓN N° 526 Y COSA JUZGADA DEL AUTO DE VISTA FIRME N° 131/2026.-"),
        ("p",
         "<b>1. Única empleadora societaria y único representante legal vigente:</b> Mediante lectura óptica en tres segundos de los códigos "
         "<b>QR: GX5X12Y891 (Certificado SEPREC N° 1176350/2026)</b> y <b>QR: F37moRvsfJC2 (Testimonio de Poder N° 224/2026)</b> queda fehacientemente "
         "probado que la unidad médica donde prestó servicios la actora pertenece a la sociedad de responsabilidad limitada <b>«VASER LIPO CENTER "
         "S.R.L.» (NIT/SEPREC 183728027)</b>, cuyo único Gerente General y Representante Legal vigente es el suscrito <b>Lic. Marvin Gilmar Medrano "
         "Chamoso (C.I. 12740296)</b>, con domicilio legal real e invariable en <b>Calle Colón N° 526, Oficina 1</b> (siendo falsa e inexistente la "
         "numeración «Calle Colón N° 2056» consignada en actuados recientes).<br/>"
         "<b>2. Exclusión imperativa de socios cuotistas o terceros por el Artículo 195 del Código de Comercio y Cosa Juzgada del Auto de Vista Firme "
         "N° 131/2026:</b> El <b>Artículo 195 del Código de Comercio</b> establece taxativamente que en las sociedades de responsabilidad limitada los "
         "socios responden únicamente hasta el monto de sus aportes societarios, jamás con su libertad física ni patrimonio personal. Esta regla de "
         "orden público cuenta además con autoridad de <b>Cosa Juzgada formal y material en el Auto de Vista Firme N° 131/2026 de 02 de septiembre de "
         "2026</b> (Sala Social y Administrativa de Chuquisaca, concordante con las <b>5 Llaves del Auto de Vista N° 157/2026 de 11/09/2026</b> dictado "
         "en esta misma causa NUREJ 10110331 y con la <b>SCP 0140/2019-S2</b>).<br/>"
         "<b>3. Impugnación de la omisión en Lista de PARTES de SIREJ y del Decreto de 24/09/2026 (fs. 1829–1840):</b> Pese a que esta representación "
         "societaria adjuntó oportunamente sus certificados con Código QR (Cargos SIREJ 18334605 y 18383489), en el Decreto de 24/09/2026 se invocó "
         "una foliación ficticia (fs. 1829–1840) afirmando contra la verdad material que no se habría adjuntado documentación, manteniendo hasta hoy "
         "excluida a <b>VASER LIPO CENTER S.R.L.</b> de la pestaña oficial <i>PARTES</i> de SIREJ React."),
        ("h", "III. EVIDENCIA VISUAL SOCIETARIA Y REGISTRAL EN ESCALA DE GRISES (ANEXOS QR ADJUNTOS).-"),
        ("pair", (im_seprec, "Prueba QR 01: Certificado SEPREC N° 1176350/2026 (QR: GX5X12Y891) — VASER LIPO CENTER S.R.L., Calle Colón N° 526 Of. 1.",
                  im_poder, "Prueba QR 02: Testimonio de Poder N° 224/2026 (QR DIRNOPLU: F37moRvsfJC2) a favor del Lic. Marvin Gilmar Medrano Chamoso.",
                  "LÁMINA SOCIETARIA 01 — ACREDITACIÓN REGISTRAL SEPREC Y DIRNOPLU EN TRES SEGUNDOS (ART. 78.I LEY 164)")),
        ("pair", (im_av131, "Prueba 03: Auto de Vista Firme N° 131/2026 (02/09/2026) — Cosa Juzgada sobre velo societario del Art. 195 C.Com.",
                  im_partes, "Prueba 04: Captura SIREJ React (pestaña PARTES) probando la omisión de registro de VASER LIPO CENTER S.R.L. y su Gerente.",
                  "LÁMINA SOCIETARIA 02 — COSA JUZGADA DEL ART. 195 C.COM. VS. OMISIÓN EN LISTA DE PARTES SIREJ")),
    ]

    anexos_marvin = [
        (
            "ANEXO M-01 — CERTIFICADO OFICIAL DE MATRÍCULA SEPREC N° 1176350/2026 (QR: GX5X12Y891) Y PODER N° 224/2026 (QR: F37moRvsfJC2)",
            "Acredita con validación óptica estatal que VASER LIPO CENTER S.R.L. (NIT/SEPREC 183728027, Calle Colón N° 526 Of. 1) está representada única y exclusivamente por su Gerente Lic. Marvin Gilmar Medrano Chamoso.",
            [p_seprec, p_poder],
        ),
        (
            "ANEXO M-02 — AUTO DE VISTA FIRME N° 131/2026 (02/09/2026) Y AUTO DE VISTA N° 157/2026 (11/09/2026 — NUREJ 10110331)",
            "Precedentes rectores vinculantes de la Sala Social y Administrativa sobre separación patrimonial societaria (Art. 195 C.Com.) y delimitación estricta de obrados en la Causa 30/21.",
            [p_av131, p_av157],
        ),
        (
            "ANEXO M-03 — CAPTURA DE PESTAÑA «PARTES» EN SIREJ REACT, DECRETO DE 24/09/2026 (FS. 1829–1840) Y AUTO EN BLANCO DE 27/11/2026",
            "Prueba la omisión informática de registrar a VASER LIPO CENTER S.R.L. en SIREJ, la negativa inexacta de anexos QR y la orden nula sobre dirección inexistente Calle Colón N° 2056.",
            [
                p_partes,
                ANX_10110331 / "18_SIREJ_DECRETO_24_SEP_2026_SALTO_FOJAS_1829_1840_NIEGA_ANEXOS.pdf",
                ANX_10110331 / "04_AUTO_EN_BLANCO_27_NOV_2026_ORDENA_ALLANAMIENTO_EN_CALLE_COLON_2056_Y_DIAS_INHABILES.jpg",
            ],
        ),
    ]

    firmas_solo_marvin = [
        (sig_marvin, "LIC. MARVIN GILMAR MEDRANO CHAMOSO<br/>C.I. N° 12740296 · GERENTE Y REP. LEGAL EXCLUSIVO<br/>«VASER LIPO CENTER S.R.L.» (NIT/SEPREC 183728027)"),
        (sig_abog, "DR. JULIO CÉSAR SAAVEDRA GONZALES<br/>ABOGADO PATROCINANTE<br/>MATRÍCULA RPA N° 5571820JCSG — ICACH N° 4582"),
    ]

    # =========================================================================
    # DEFINICIÓN DE LOS 4 PAQUETES LABORALES (04, 05, 06 Y 07)
    # =========================================================================
    specs_4 = [
        {
            "num": "04",
            "base_claro": "04_MANDAR_A_SALA_SOCIAL_PRIMERA__NUREJ_10110331__PRIMER_INCIDENTE_DOS_CUADERNOS_INFORMALISMO_FIRMADO_CON_PRUEBAS",
            "legacy_virt": "ENVIAR_A_LA_SALA_SOCIAL_PRIMERA_CHUQUISACA__NUREJ_10110331__PRIMER_INCIDENTE_DOS_CUADERNOS_UNILATERALIDAD_ASIMETRIA_SIREJ_INFORMALISMO_Y_3_DENUNCIAS_MAGISTRATURA_FIRMADO_A4.pdf",
            "box_top": "NUREJ: 10110331 · CAUSA 30/21 · SALA SOCIAL Y ADMINISTRATIVA PRIMERA (VOCAL RELATOR DR. ERICK MIRANDA FLORES)",
            "cintilla": "NUREJ: 10110331 · SALA SOCIAL 1ª · PRIMER INCIDENTE POR LOS DOS CUADERNOS E INFORMALISMO",
            "dest": "SEÑOR PRESIDENTE Y SEÑORES VOCALES DE LA SALA SOCIAL Y ADMINISTRATIVA PRIMERA DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA.-",
            "suma": (
                "SUMA SIMÉTRICA NUMERADA: "
                "1. AL AMPARO DEL PRINCIPIO DE INFORMALISMO, VERDAD MATERIAL Y PRO ACTIONE (ARTS. 115.I–II Y 180.I CPE; ART. 4.L LEY N° 2341; SC 0642/2003-R, "
                "SCP 0450/2012 Y SCP 0114/2025-S2), PROMUEVE EN ALZADA «PRIMER INCIDENTE DE NULIDAD Y SANEAMIENTO DE OFICIO POR LOS DOS CUADERNOS PARALELOS, "
                "UNILATERALIDAD Y MANIPULACIÓN SIREJ» (ART. 17.I LEY N° 025 Y ART. 106.I CPC: 5 ARCHIVOS EN 0 BYTES, RECURSOS OMITIDOS, 12 MEMORIALES SIN FIRMA "
                "DE MARCELA VARGAS Y AMPUTACIÓN DE ~285 FOJAS EN EL TESTIMONIO DE FS. 131); "
                "2. EXIGE CONMINATORIA EN 24 HORAS DE REMISIÓN ÍNTEGRA DE OBRADOS ORIGINALES (ART. 281.II CPC), SUSPENSIÓN INMEDIATA DEL ALLANAMIENTO EN CALLE "
                "COLÓN N° 2056 (AUTO EN BLANCO DE 27/11/2026) Y APLICACIÓN DEL ART. 195 C.COM. (AV FIRME N° 131/2026 Y AV N° 157/2026); "
                "3. OTROSÍ DE COMUNICACIÓN FORMAL CON COPIA DE ENVIADO AL JUZGADO 4° DEL TRABAJO Y DE LAS TRES (3) DENUNCIAS ANTE LA MAGISTRATURA (LEY N° 025)."
            ),
            "exordio": exordio_incidentes,
            "blocks": bloques_comunes_inc + [
                ("h", "VI. PETITORIO CONCRETO ANTE LA SALA SOCIAL Y ADMINISTRATIVA PRIMERA Y OTROSÍES DE COMUNICACIÓN CON COPIA.-"),
                ("p",
                 "Por lo expuesto y resguardando expresamente la investidura de esta Sala Social Primera, pedimos a Vuestras Probidades:<br/>"
                 "<b>PRIMERO (Admisión bajo Principio de Informalismo y Saneamiento de Oficio).-</b> Admitir el presente <b>PRIMER INCIDENTE POR LOS DOS "
                 "CUADERNOS, UNILATERALIDAD Y MANIPULACIÓN SIREJ</b> bajo el Principio de Informalismo y Verdad Material (Arts. 115 y 180.I CPE; SC 0642/2003-R), "
                 "teniendo por acreditada la personería exclusiva de <b>VASER LIPO CENTER S.R.L. (Lic. Marvin Medrano, QR: GX5X12Y891 y F37moRvsfJC2)</b>.<br/>"
                 "<b>SEGUNDO (Orden en 24 horas de elevación íntegra sin mutilación — Art. 281.II CPC).-</b> Ordenar que en el plazo fatal de <b>24 horas</b> "
                 "el Juzgado 4° del Trabajo eleve todos los cuerpos originales y los memoriales omitidos/en 0 bytes (<b>Cargos 17662089, 18311141, 18316833, "
                 "18545685, 18551905 y 18597483 D:97</b>).<br/>"
                 "<b>TERCERO (Suspensión inmediata del allanamiento de 27/11/2026 y nulidad de obrados sin firma de la actora).-</b> Disponer la <b>suspensión "
                 "inmediata</b> de toda orden de apremio o allanamiento emergente del Auto en blanco de 27/11/2026 sobre la dirección falsa «Calle Colón N° 2056» "
                 "(Art. 254.III CPC y Art. 122 CPE), anulando de oficio (Art. 17.I Ley N° 025) los actuados sin firma de Marcela Vargas (Arts. 35, 38 y 42 CPC) "
                 "y aplicando en el fondo el <b>Auto de Vista N° 157/2026</b>, el <b>Auto de Vista Firme N° 131/2026 (Art. 195 C.Com.)</b> y el <b>Sobreseimiento "
                 "Penal Firme (CUD 101102012300920)</b>.<br/>"
                 "<b>OTROSÍ 1° (Dossier Probatorio Integrado).-</b> Adjuntamos los <b>Anexos 01 al 05</b> con screenshots en escala de grises y lectura QR.<br/>"
                 "<b>OTROSÍ 2° (COMUNICACIÓN FORMAL RECÍPROCA Y COPIA DE CONOCIMIENTO A JUZGADO 4° Y MAGISTRATURA).-</b> Conforme a lo acordado y por lealtad "
                 "procesal, comunicamos formalmente con copia íntegra que el incidente gemelo de saneamiento se presenta en simultáneo ante el <b>Juzgado 4° de "
                 "Partido del Trabajo</b>, así como las <b>tres (3) Denuncias Disciplinarias Autónomas ante el Consejo de la Magistratura (Arts. 187.16, 188.I.12 "
                 "y 187.14 Ley N° 025, Anexo 01)</b>.<br/>"
                 "<b>OTROSÍ 3° (Domicilio Real y Telemático).-</b> Calle Colón N° 526 Of. 1; Casillero SIREJ <b>RPA N° 5571820JCSG</b>, WhatsApp <b>+591 "
                 "69674560</b> / <b>+591 76123237</b> y Ciudadanía Digital C.I. 1115682 CH. Será Justicia. Sucre, 28 de noviembre de 2026."),
            ],
            "firmas": firmas_3,
            "anexos": anexos_inc,
        },
        {
            "num": "05",
            "base_claro": "05_MANDAR_A_JUZGADO_4_TRABAJO__NUREJ_10110331__PRIMER_INCIDENTE_DOS_CUADERNOS_INFORMALISMO_FIRMADO_CON_PRUEBAS",
            "legacy_virt": "ENVIAR_AL_JUZGADO_4_TRABAJO_SUCRE__NUREJ_10110331__PRIMER_INCIDENTE_DOS_CUADERNOS_UNILATERALIDAD_ASIMETRIA_SIREJ_INFORMALISMO_Y_3_DENUNCIAS_MAGISTRATURA_FIRMADO_A4.pdf",
            "box_top": "NUREJ: 10110331 · CAUSA N° 30/21 · JUZGADO 4° DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL DE SUCRE",
            "cintilla": "NUREJ: 10110331 · JUZGADO 4° DEL TRABAJO · PRIMER INCIDENTE POR LOS DOS CUADERNOS E INFORMALISMO",
            "dest": "SEÑORA JUEZA DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 4 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
            "suma": (
                "SUMA SIMÉTRICA NUMERADA: "
                "1. AL AMPARO DEL PRINCIPIO DE INFORMALISMO, VERDAD MATERIAL Y ANTI-PRECLUSIÓN (ARTS. 24, 115.I–II Y 180.I CPE; ART. 4.L LEY N° 2341; SC "
                "0642/2003-R Y SCP 0450/2012), PROMUEVE «PRIMER INCIDENTE AUTÓNOMO DE NULIDAD PROCESAL ABSOLUTA Y SANEAMIENTO POR LOS DOS CUADERNOS, "
                "UNILATERALIDAD Y MANIPULACIÓN SIREJ» (ARTS. 105–106 CPC Y ARTS. 16–17 LEY N° 025: 5 ARCHIVOS EN 0 BYTES, APELACIONES OMITIDAS, SALTO A FS. "
                "1829–1840, 10 AUTOS EN BLANCO Y 12 MEMORIALES SIN FIRMA DE MARCELA VARGAS — ARTS. 35, 38 Y 42 CPC); "
                "2. EXIGE AUTO INTERLOCUTORIO MOTIVADO Y NUMERADO (ARTS. 210–211 CPC), RECOJO Y ABSTENCIÓN INMEDIATA DEL ALLANAMIENTO DE 27/11/2026 EN CALLE "
                "COLÓN N° 2056 POR SUSPENSIÓN DE COMPETENCIA (ART. 254.III CPC), PREJUDICIALIDAD PENAL (ART. 400.II CPC) Y ART. 195 C.COM. (AV N° 131/2026); "
                "3. OTROSÍ DE COMUNICACIÓN FORMAL CON COPIA DE ENVIADO A ESTE DESPACHO DEL INCIDENTE EN SALA SOCIAL PRIMERA Y DE LAS TRES (3) DENUNCIAS ANTE EL "
                "CONSEJO DE LA MAGISTRATURA (ARTS. 186, 187 Y 188 LEY N° 025)."
            ),
            "exordio": exordio_incidentes,
            "blocks": bloques_comunes_inc + [
                ("h", "VI. PETITORIO EXIGIENDO AUTO INTERLOCUTORIO MOTIVADO Y OTROSÍES DE COMUNICACIÓN FORMAL CON COPIA.-"),
                ("p",
                 "Por lo expuesto, prohibiendo los Artículos 210 y 211 del CPC eludir mediante simple providencia un incidente documentado de orden público, "
                 "impetramos:<br/>"
                 "<b>PRIMERO (Auto Interlocutorio motivado bajo Principio de Informalismo).-</b> Admitir el presente <b>PRIMER INCIDENTE AUTÓNOMO DE NULIDAD "
                 "Y SANEAMIENTO POR LOS DOS CUADERNOS</b> y dictar <b>Auto Interlocutorio motivado y registrado en el Libro de Tomas de Razón</b> anulando "
                 "de oficio (Art. 106.I CPC y Art. 17.I Ley N° 025) los actuados impulsados por los <b>12 memoriales sin firma de Marcela Vargas (Arts. 35, "
                 "38, 42 y 72 CPC)</b>, así como el Decreto en blanco de <b>27/11/2026 hrs. 12:48:02</b> y el <b>10° Auto en blanco de 27/11/2026</b>.<br/>"
                 "<b>SEGUNDO (Recojo y abstención inmediata de apremio o allanamiento, con reserva recursiva).-</b> Estando suspendida la competencia ejecutiva "
                 "por el <b>Cargo SIREJ N° 18551905 (Art. 254.III CPC)</b> y sorteada la causa en Sala Social Primera (20/11/2026, Cargo 18597483 D:97), dejar "
                 "sin efecto y recoger en el día todo mandamiento de apremio o allanamiento sobre la dirección inexistente <b>«Calle Colón N° 2056»</b> (Arts. "
                 "25.I y 122 CPE; Art. 195 C.Com.; <b>Auto de Vista Firme N° 131/2026</b>; y Art. 400.II CPC). En caso de negativa o silencio, dejamos "
                 "interpuesto <b>Recurso de Reposición bajo Alternativa de Apelación en Efecto Devolutivo inmediato (Arts. 253, 254 y 260.II CPC)</b>.<br/>"
                 "<b>TERCERO (Restauración de archivos en 0 bytes, elevación íntegra a Sala Social y alta en PARTES SIREJ).-</b> Ordenar por Secretaría "
                 "restaurar los 5 archivos en 0 bytes, elevar las ~285 fojas faltantes a Sala Social Primera y vincular a <b>VASER LIPO CENTER S.R.L. (Lic. "
                 "Marvin Medrano)</b> y al <b>RPA N° 5571820JCSG</b>.<br/>"
                 "<b>OTROSÍ 1° (Dossier Probatorio Integrado).-</b> Adjuntamos los <b>Anexos 01 al 05</b> con screenshots y certificados QR.<br/>"
                 "<b>OTROSÍ 2° (COMUNICACIÓN FORMAL CON COPIA DE ENVIADO A ESTE LUGAR).-</b> En cumplimiento expreso del deber de transparencia procesal, se "
                 "pone en conocimiento formal de este despacho con copia íntegra la presentación simultánea del <b>Incidente Gemelo ante la Sala Social y "
                 "Administrativa Primera (Unidad 18168005)</b>, así como las <b>tres (3) Denuncias Disciplinarias Autónomas ante el Consejo de la Magistratura "
                 "(Arts. 187.16, 188.I.12 y 187.14 de la Ley N° 025, Anexo 01)</b>.<br/>"
                 "<b>OTROSÍ 3° (Domicilio Real y Telemático).-</b> Calle Colón N° 526 Of. 1; Casillero SIREJ <b>RPA N° 5571820JCSG</b>, WhatsApp <b>+591 "
                 "69674560</b> / <b>+591 76123237</b> y Ciudadanía Digital C.I. 1115682 CH. Será Justicia. Sucre, 28 de noviembre de 2026."),
            ],
            "firmas": firmas_3,
            "anexos": anexos_inc,
        },
        {
            "num": "06",
            "base_claro": "06_MANDAR_A_SALA_SOCIAL_PRIMERA__NUREJ_10110331__APERSONAMIENTO_SOLO_MARVIN_MEDRANO_VASER_SRL_FIRMADO_CON_PRUEBAS",
            "legacy_virt": "",
            "box_top": "NUREJ: 10110331 · CAUSA 30/21 · APERSONAMIENTO SOCIETARIO EXCLUSIVO «VASER LIPO CENTER S.R.L.» EN SALA SOCIAL 1ª",
            "cintilla": "NUREJ: 10110331 · SALA SOCIAL 1ª · APERSONAMIENTO EXCLUSIVO LIC. MARVIN MEDRANO (VASER LIPO CENTER S.R.L.)",
            "dest": "SEÑOR PRESIDENTE Y SEÑORES VOCALES DE LA SALA SOCIAL Y ADMINISTRATIVA PRIMERA DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA.-",
            "suma": (
                "SUMA SIMÉTRICA NUMERADA: "
                "1. AL AMPARO DEL PRINCIPIO DE INFORMALISMO (ART. 180.I CPE Y SC 0642/2003-R), SUPREMACÍA CONSTITUCIONAL Y COMERCIAL (ARTS. 410.II, 52 Y 308.I "
                "CPE; ARTS. 29.5, 127, 165 Y 195 C.COM.; LEY N° 1398 SEPREC Y ART. 78.I LEY N° 164), SE APERSONA EN SEGUNDA INSTANCIA ÚNICA Y EXCLUSIVAMENTE "
                "EL LIC. MARVIN GILMAR MEDRANO CHAMOSO COMO GERENTE Y REPRESENTANTE LEGAL VIGENTE DE LA EMPLEADORA «VASER LIPO CENTER S.R.L.» (NIT/SEPREC "
                "183728027 · QR: GX5X12Y891; PODER N° 224/2026 · QR: F37moRvsfJC2); "
                "2. EXIGE RECONOCIMIENTO DE DOMICILIO SOCIETARIO REAL EN CALLE COLÓN N° 526 OF. 1 (FRENTE AL FALSO N° 2056), ALTA INFORMÁTICA EN PARTES DE SIREJ "
                "REACT Y CUMPLIMIENTO DE LA COSA JUZGADA DEL AUTO DE VISTA FIRME N° 131/2026 Y DEL AUTO DE VISTA N° 157/2026 EXCLUYENDO CUALQUIER COACCIÓN "
                "PERSONAL CONTRA TERCEROS CUOTISTAS.— OTROSÍ DE COMUNICACIÓN CON COPIA Y PRUEBAS QR."
            ),
            "exordio": exordio_solo_marvin,
            "blocks": bloques_comunes_marvin + [
                ("h", "IV. PETITORIO SOCIETARIO EXCLUSIVO ANTE EL TRIBUNAL DE ALZADA Y OTROSÍES DE COMUNICACIÓN CON COPIA.-"),
                ("p",
                 "Por todo lo expuesto y acreditado mediante códigos QR estatales verificables en tres segundos, pido respetuosamente a Vuestras Probidades:<br/>"
                 "<b>PRIMERO (Admisión de Personería Societaria Exclusiva).-</b> Tenerme por legalmente apersonado en segunda instancia en nombre y "
                 "representación exclusiva de la sociedad empleadora <b>«VASER LIPO CENTER S.R.L.» (NIT/SEPREC 183728027, Cert. SEPREC N° 1176350/2026 QR: "
                 "GX5X12Y891 y Poder N° 224/2026 QR: F37moRvsfJC2)</b>, disponiendo que toda actuación ulterior se entienda con esta representación legal en "
                 "su domicilio real inscrito de <b>Calle Colón N° 526, Oficina 1</b> y en el Casillero SIREJ <b>RPA N° 5571820JCSG</b>.<br/>"
                 "<b>SEGUNDO (Resguardo del Velo Societario Art. 195 C.Com. e Inviolabilidad Domiciliaria).-</b> Hacer cumplir la <b>Cosa Juzgada del Auto de "
                 "Vista Firme N° 131/2026 de 02/09/2026</b> y el <b>Auto de Vista N° 157/2026</b>, dejando sin efecto cualquier mandamiento personal o orden de "
                 "allanamiento librada sobre la dirección falsa «Calle Colón N° 2056» o contra socios cuotistas ajenos a la representación legal vigente.<br/>"
                 "<b>OTROSÍ 1° (Pruebas Estatales con Código QR).-</b> Adjunto los <b>Anexos M-01 al M-03</b> (Certificado SEPREC QR GX5X12Y891, Poder N° "
                 "224/2026 QR F37moRvsfJC2, Autos de Vista 131/2026 y 157/2026, y captura de omisión en PARTES SIREJ).<br/>"
                 "<b>OTROSÍ 2° (COMUNICACIÓN FORMAL CON COPIA AL JUZGADO 4° DEL TRABAJO).-</b> Pongo en conocimiento formal con copia íntegra que idéntico "
                 "apersonamiento societario exclusivo de <b>VASER LIPO CENTER S.R.L.</b> se radica simultáneamente ante el Juzgado 4° de Partido del Trabajo "
                 "para el saneamiento de la tabla <i>PARTES</i> en SIREJ React.<br/>"
                 "<b>OTROSÍ 3° (Domicilio Societario y Telemático).-</b> Calle Colón N° 526 Of. 1; Casillero SIREJ <b>RPA N° 5571820JCSG</b> y WhatsApp "
                 "<b>+591 69674560</b> / <b>+591 76123237</b>. Será Justicia. Sucre, 28 de noviembre de 2026."),
            ],
            "firmas": firmas_solo_marvin,
            "anexos": anexos_marvin,
        },
        {
            "num": "07",
            "base_claro": "07_MANDAR_A_JUZGADO_4_TRABAJO__NUREJ_10110331__APERSONAMIENTO_SOLO_MARVIN_MEDRANO_VASER_SRL_FIRMADO_CON_PRUEBAS",
            "legacy_virt": "",
            "box_top": "NUREJ: 10110331 · CAUSA N° 30/21 · APERSONAMIENTO SOCIETARIO EXCLUSIVO «VASER LIPO CENTER S.R.L.» EN JUZGADO 4°",
            "cintilla": "NUREJ: 10110331 · JUZGADO 4° DEL TRABAJO · APERSONAMIENTO EXCLUSIVO LIC. MARVIN MEDRANO (VASER LIPO CENTER S.R.L.)",
            "dest": "SEÑORA JUEZA DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 4 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
            "suma": (
                "SUMA SIMÉTRICA NUMERADA: "
                "1. AL AMPARO DEL PRINCIPIO DE INFORMALISMO Y ANTI-PRECLUSIÓN (ARTS. 115.II Y 180.I CPE; SC 0642/2003-R Y SCP 0450/2012; ARTS. 29.5, 127, 165 "
                "Y 195 C.COM.; LEY N° 1398 SEPREC Y ART. 78.I LEY N° 164), FORMALIZA Y RATIFICA APERSONAMIENTO EXCLUSIVO DEL LIC. MARVIN GILMAR MEDRANO CHAMOSO "
                "COMO ÚNICO GERENTE Y REPRESENTANTE LEGAL DE «VASER LIPO CENTER S.R.L.» (NIT/SEPREC 183728027 · QR: GX5X12Y891; PODER N° 224/2026 · QR: "
                "F37moRvsfJC2); "
                "2. EXIGE PRONUNCIAMIENTO POR AUTO INTERLOCUTORIO MOTIVADO (ARTS. 210–211 CPC), ACTUALIZACIÓN EN EL DÍA DE LA TABLA «PARTES» EN SIREJ REACT CON "
                "DOMICILIO REAL EN CALLE COLÓN N° 526 OF. 1 Y ABSTENCIÓN DE CUALQUIER MEDIDA PERSONAL O ALLANAMIENTO EN DIRECCIÓN INEXISTENTE CALLE COLÓN N° "
                "2056 CONFORME AL AUTO DE VISTA FIRME N° 131/2026 (CON REPOSICIÓN Y APELACIÓN EN SUBSIDIO).— OTROSÍ DE COMUNICACIÓN CON COPIA A SALA SOCIAL 1ª."
            ),
            "exordio": exordio_solo_marvin,
            "blocks": bloques_comunes_marvin + [
                ("h", "IV. PETITORIO SOCIETARIO EXIGIENDO AUTO INTERLOCUTORIO Y OTROSÍES DE COMUNICACIÓN CON COPIA.-"),
                ("p",
                 "Por todo lo expuesto, solicito a Su Autoridad pronunciarse mediante <b>Auto Interlocutorio motivado y numerado (Arts. 210–211 CPC)</b>:<br/>"
                 "<b>PRIMERO (Reconocimiento de Personería Societaria y Alta en SIREJ React).-</b> Tenerme por apersonado en representación exclusiva de la "
                 "razón social empleadora <b>«VASER LIPO CENTER S.R.L.» (NIT/SEPREC 183728027, QR: GX5X12Y891 y Poder N° 224/2026 QR: F37moRvsfJC2)</b>, "
                 "ordenando por Secretaría actualizar en el día la pestaña <i>PARTES</i> del sistema SIREJ React consignando el domicilio legal real de "
                 "<b>Calle Colón N° 526, Oficina 1</b> y vinculando la matrícula <b>RPA N° 5571820JCSG</b> (Arts. 94 y 95 Ley N° 025).<br/>"
                 "<b>SEGUNDO (Cumplimiento del Art. 195 C.Com. y Reserva Recursiva).-</b> Encauzar todo acto procesal exclusivamente frente a la persona "
                 "jurídica empleadora conforme al <b>Artículo 195 del Código de Comercio</b> y a la <b>Cosa Juzgada del Auto de Vista Firme N° 131/2026</b>, "
                 "dejando sin efecto cualquier mandamiento personal o orden de allanamiento sobre la dirección inexistente «Calle Colón N° 2056». En caso de "
                 "negativa o silencio, dejo interpuesto <b>Recurso de Reposición bajo Alternativa de Apelación en Efecto Devolutivo inmediato (Arts. 253, 254 "
                 "y 260.II CPC; Art. 130 CPT)</b>.<br/>"
                 "<b>OTROSÍ 1° (Pruebas Estatales con Código QR).-</b> Adjunto los <b>Anexos M-01 al M-03</b>.<br/>"
                 "<b>OTROSÍ 2° (COMUNICACIÓN FORMAL CON COPIA DE ENVIADO A SALA SOCIAL PRIMERA).-</b> Pongo en conocimiento formal de este despacho con copia "
                 "que idéntico apersonamiento societario exclusivo de <b>VASER LIPO CENTER S.R.L.</b> ha sido presentado ante la <b>Sala Social y "
                 "Administrativa Primera (Unidad 18168005)</b> dentro de la alzada sorteada el 20/11/2026.<br/>"
                 "<b>OTROSÍ 3° (Domicilio Societario y Telemático).-</b> Calle Colón N° 526 Of. 1; Casillero SIREJ <b>RPA N° 5571820JCSG</b> y WhatsApp "
                 "<b>+591 69674560</b> / <b>+591 76123237</b>. Será Justicia. Sucre, 28 de noviembre de 2026."),
            ],
            "firmas": firmas_solo_marvin,
            "anexos": anexos_marvin,
        },
    ]

    salidas = {}
    for sp in specs_4:
        on_f, on_l = make_on_page(sp["cintilla"])

        story = [
            box_nurej(sp["box_top"]),
            Paragraph(sp["dest"], st_dest),
            box_suma(sp["suma"]),
            Spacer(1, 6),
            Paragraph(sp["exordio"], st_body),
        ]
        for kind, val in sp["blocks"]:
            if kind == "h":
                story.append(sec_hdr(str(val)))
            elif kind == "p":
                story.append(Paragraph(str(val), st_body))
            elif kind == "pair":
                im1, cap1, im2, cap2, htxt = val
                story.append(make_pair_plate(im1, cap1, im2, cap2, htxt, st_phdr, st_pcap))
        story.append(bloque_firmas_pdf(sp["firmas"]))

        buf_mem = io.BytesIO()
        SimpleDocTemplate(
            buf_mem,
            pagesize=A4,
            topMargin=5.0 * cm,
            bottomMargin=3.0 * cm,
            leftMargin=3.0 * cm,
            rightMargin=3.0 * cm,
            title=sp["base_claro"],
        ).build(story, onFirstPage=on_f, onLaterPages=on_l)

        wr = PdfWriter()
        mem_r = PdfReader(io.BytesIO(buf_mem.getvalue()))
        mem_pages = len(mem_r.pages)
        for pg in mem_r.pages:
            wr.add_page(pg)

        anx_pages = 0
        for idx_a, (anx_tit, anx_desc, anx_files) in enumerate(sp["anexos"], start=1):
            sep_b = make_separator_page(f"SEPARADOR PROBATORIO {idx_a:02d}", anx_tit, anx_desc)
            wr.add_page(PdfReader(io.BytesIO(sep_b)).pages[0])
            anx_pages += 1
            for fp in anx_files:
                if not fp.is_file():
                    raise FileNotFoundError(f"Falta archivo probatorio: {fp}")
                max_p = 4 if "12__DOSSIER_SEPREC_QR" in fp.name else None
                anx_pages += append_pdf_as_gray_a4(wr, fp, max_pages=max_p, scale=1.7, quality=68)

        p_pdf = SEND_PDF_DIR / f"{sp['base_claro']}.pdf"
        with p_pdf.open("wb") as fh:
            wr.write(fh)
        mb_pdf = p_pdf.stat().st_size / (1024 * 1024)
        if mb_pdf >= 9.4:
            raise RuntimeError(f"{p_pdf.name} excede 9.4 MB ({mb_pdf:.2f} MB)")

        shutil.copy2(p_pdf, OUT_DIR / p_pdf.name)
        if sp["legacy_virt"]:
            shutil.copy2(p_pdf, OUT_DIR / sp["legacy_virt"])

        # Construir el gemelo editable en WORD (.DOCX) CON FIRMAS Y CON PRUEBAS INTEGRADAS
        p_docx = SEND_DOCX_DIR / f"{sp['base_claro']}.docx"
        build_docx_with_proofs(
            p_docx,
            sp["cintilla"],
            sp["box_top"],
            sp["dest"],
            sp["suma"],
            sp["exordio"],
            sp["blocks"],
            sp["firmas"],
            sp["anexos"],
        )
        shutil.copy2(p_docx, OUT_DIR / p_docx.name)
        mb_docx = p_docx.stat().st_size / (1024 * 1024)

        salidas[sp["num"]] = {
            "pdf": str(p_pdf),
            "docx": str(p_docx),
            "memorial_pages": mem_pages,
            "total_pages": len(wr.pages),
            "pdf_mb": round(mb_pdf, 2),
            "docx_mb": round(mb_docx, 2),
        }
        print(
            f"[OK PDF+DOCX FIRMADO] {sp['base_claro']} -> memorial={mem_pages}p + anexos={anx_pages}p = {len(wr.pages)}p A4 "
            f"| PDF: {mb_pdf:.2f} MB | DOCX: {mb_docx:.2f} MB",
            flush=True,
        )

    # =========================================================================
    # CARPETA ÚNICA CONSOLIDADA: COMPROBANTES MAGISTRATURA + MEMORIAL CON LAS BOLETAS
    # =========================================================================
    UNICA_CARPETA = RED_DIR / "00_COMPROBANTES_MAGISTRATURA_Y_MEMORIAL_CON_BOLETAS_28_NOV"
    UNICA_CARPETA.mkdir(parents=True, exist_ok=True)
    if mag_a4_paths:
        wr_bol = PdfWriter()
        for bp in mag_a4_paths + mag_tickets:
            for pg in PdfReader(str(bp)).pages:
                wr_bol.add_page(pg)
        with (UNICA_CARPETA / "04_LAS_3_BOLETAS_COMPROBANTES_MAGISTRATURA_UNIDAS_A4.pdf").open("wb") as fhb:
            wr_bol.write(fhb)

    mapa_unica = {
        "04": "05_MEMORIAL_CON_LAS_3_BOLETAS_PARA_SALA_SOCIAL_PRIMERA__NUREJ_10110331_FIRMADO_CON_PRUEBAS",
        "05": "06_MEMORIAL_CON_LAS_3_BOLETAS_PARA_JUZGADO_4_TRABAJO__NUREJ_10110331_FIRMADO_CON_PRUEBAS",
        "06": "07_APERSONAMIENTO_SOLO_MARVIN_MEDRANO_PARA_SALA_SOCIAL_PRIMERA__NUREJ_10110331_FIRMADO_CON_PRUEBAS",
        "07": "08_APERSONAMIENTO_SOLO_MARVIN_MEDRANO_PARA_JUZGADO_4_TRABAJO__NUREJ_10110331_FIRMADO_CON_PRUEBAS",
    }
    for k_num, dst_stem in mapa_unica.items():
        if k_num in salidas:
            shutil.copy2(salidas[k_num]["pdf"], UNICA_CARPETA / f"{dst_stem}.pdf")
            shutil.copy2(salidas[k_num]["docx"], UNICA_CARPETA / f"{dst_stem}.docx")

    # Espejo también en CONSORCIO_SIREJ_MASTER/11_PAQUETE_MAESTRO_PARA_MANDAR_MARCELA_28_NOV_2026
    for sub_name in ("01_PDF_FIRMADOS_CON_PRUEBAS_PARA_MANDAR", "02_WORD_DOCX_FIRMADOS_CON_PRUEBAS"):
        dst_sub = MASTER_MIRROR_DIR / sub_name
        dst_sub.mkdir(parents=True, exist_ok=True)
        for src_f in (MASTER_SEND_DIR / sub_name).glob("*"):
            if src_f.is_file():
                shutil.copy2(src_f, dst_sub / src_f.name)
    dst_u = MASTER_MIRROR_DIR / "00_COMPROBANTES_MAGISTRATURA_Y_MEMORIAL_CON_BOLETAS_28_NOV"
    dst_u.mkdir(parents=True, exist_ok=True)
    for src_u in UNICA_CARPETA.glob("*"):
        if src_u.is_file():
            shutil.copy2(src_u, dst_u / src_u.name)

    return salidas


if __name__ == "__main__":
    build_all_four_labor_packages()
