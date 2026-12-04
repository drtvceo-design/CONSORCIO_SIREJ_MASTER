#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
consolidar_6_memoriales_word_una_carpeta.py
Reúne y genera en UNA SOLA CARPETA limpia y editable los 6 Memoriales de Saneamiento Procesal
por Vicios de Origen Demostrados (AV N° 223/2026), Indefensión de VASER LIPO CENTER S.R.L.
(empresa nunca citada/notificada) y Solicitud de Primera Citación al Representante Legal,
en formato Word (.docx) 100% editable con láminas probatorias B/N integradas.
"""

import re
import shutil
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
OUT_ROOT = BASE / "20_VICTORIA_AV223_SANEAMIENTO_6_LABORALES_02DIC2026"
MD_DIR = OUT_ROOT / "04_TEXTOS_COMPLETOS_MD"
DOCX_ORIG_DIR = OUT_ROOT / "03_WORD_DOCX_EDITABLES"
TMP_IMGS = OUT_ROOT / "_tmp_build"

CARPETA_UNICA_WORD = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS/MEMORIALES_WORD_EDITABLES_SANEAMIENTO_6_LABORALES")

CASOS_META = [
    ("01", "10172234", "Juzgado_4_Laboral", "MILTON_CHAVEZ_ROMERO"),
    ("02", "10170328", "Juzgado_4_Laboral", "FERNANDA_SALAZAR_SERRANO"),
    ("03", "10110331", "Juzgado_4_Laboral", "MARCELA_VARGAS_VARGAS"),
    ("04", "10172236", "Juzgado_3_Laboral", "PEDRO_LUIS_CHAVEZ_ROMERO"),
    ("05", "10169733", "Juzgado_3_Laboral", "SARAH_IRMA_LOAYZA_ROJAS"),
    ("06", "10209417", "Juzgado_3_Laboral", "CARLA_VALERIA_LOAYZA_REYES_ORTIZ"),
]


def set_cell_shading(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tcPr.append(shd)


def add_formatted_runs(p, text: str, font_size: float = 12.5, italic: bool = False):
    parts = re.split(r"(\*\*[^*]+\*\*)", text)
    for part in parts:
        if not part:
            continue
        is_bold = part.startswith("**") and part.endswith("**")
        clean = part[2:-2] if is_bold else part
        r = p.add_run(clean)
        r.font.name = "Arial"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGBColor(0, 0, 0)
        if is_bold:
            r.bold = True
        if italic:
            r.italic = True


def build_clean_docx(md_path: Path, nurej: str, out_docx: Path, include_proof_imgs: bool = True):
    md_text = md_path.read_text(encoding="utf-8")
    doc = Document()

    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(5.0)
    sec.bottom_margin = Cm(3.0)
    sec.left_margin = Cm(3.0)
    sec.right_margin = Cm(3.0)
    sec.different_first_page_header_footer = True

    # Encabezado páginas 2+
    hdr = sec.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    hr = hp.add_run(f"NUREJ: {nurej}  |  SANEAMIENTO POR VICIOS DEMOSTRADOS (AV N° 223/2026), INDEFENSIÓN DE EMPRESA Y PRIMERA CITACIÓN")
    hr.font.name = "Arial"
    hr.font.size = Pt(8.0)
    hr.bold = True

    # Caja superior NUREJ
    t_top = doc.add_table(rows=1, cols=1)
    t_top.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = t_top.cell(0, 0)
    set_cell_shading(c0, "EFEFEF")
    p0 = c0.paragraphs[0]
    r0 = p0.add_run(f"NUREJ: {nurej}  —  SANEAMIENTO PROCESAL E INDEFENSIÓN DE «VASER LIPO CENTER S.R.L.» (AV N° 223/2026)")
    r0.font.name = "Arial"
    r0.font.size = Pt(12.5)
    r0.bold = True

    doc.add_paragraph()

    blocks = [b.strip() for b in md_text.split("\n\n") if b.strip() and b.strip() != "---"]
    for idx, b in enumerate(blocks):
        if b.startswith("# "):
            continue
        if b.startswith("## "):
            titulo_sec = b.lstrip("#").strip()
            t_sec = doc.add_table(rows=1, cols=1)
            t_sec.alignment = WD_TABLE_ALIGNMENT.CENTER
            cs = t_sec.cell(0, 0)
            set_cell_shading(cs, "EAEAEA")
            ps = cs.paragraphs[0]
            rs = ps.add_run(titulo_sec)
            rs.font.name = "Arial"
            rs.font.size = Pt(12.0)
            rs.bold = True
            continue

        if b.startswith("**SUMA:**"):
            t_sum = doc.add_table(rows=1, cols=1)
            t_sum.alignment = WD_TABLE_ALIGNMENT.CENTER
            csu = t_sum.cell(0, 0)
            set_cell_shading(csu, "F5F5F5")
            psu = csu.paragraphs[0]
            psu.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            add_formatted_runs(psu, b, font_size=11.8)
            continue

        if b.startswith("LIC. MARVIN GILMAR MEDRANO CHAMOSO"):
            doc.add_paragraph()
            t_sig = doc.add_table(rows=3, cols=2)
            t_sig.alignment = WD_TABLE_ALIGNMENT.CENTER
            t_sig.cell(0, 0).paragraphs[0].text = "\n\n________________________________________"
            t_sig.cell(0, 1).paragraphs[0].text = "\n\n________________________________________"
            t_sig.cell(1, 0).paragraphs[0].text = (
                "LIC. MARVIN GILMAR MEDRANO CHAMOSO\n"
                "C.I. N° 12740296 — REPRESENTANTE LEGAL VIGENTE\n"
                "«VASER LIPO CENTER S.R.L.» (NIT / SEPREC N° 183728027)\n"
                "Poder N° 224/2026 (QR: F37moRvsfJC2) · SEPREC QR: GX5X12Y891"
            )
            t_sig.cell(1, 1).paragraphs[0].text = (
                "DR. JULIO CÉSAR SAAVEDRA GONZALES\n"
                "ABOGADO PATROCINANTE TITULAR\n"
                "Matrícula RPA N° 5571820JCSG — ICACH N° 4582"
            )
            merged = t_sig.cell(2, 0).merge(t_sig.cell(2, 1))
            merged.paragraphs[0].text = (
                "\n\n________________________________________\n"
                "DR. IGNACIO PASTOR TAPIA VARGAS — C.I. N° 1115682 CH.\n"
                "INTERVENCIÓN AD CAUTELAM COMO SOCIO CUOTISTA EXCLUIDO (Art. 195 C.Com. · AV N° 223/2026)"
            )
            for row in t_sig.rows:
                for cell in row.cells:
                    for pp in cell.paragraphs:
                        pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        for rr in pp.runs:
                            rr.font.name = "Arial"
                            rr.font.size = Pt(9.5)
                            rr.bold = True
            continue

        p = doc.add_paragraph()
        if b.startswith("> "):
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.left_indent = Cm(0.8)
            p.paragraph_format.right_indent = Cm(0.4)
            add_formatted_runs(p, b[2:].strip(), font_size=11.5, italic=True)
        else:
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.space_after = Pt(6)
            if re.match(r"^(PRIMERO|SEGUNDO|TERCERO|CUARTO|OTROSÍ|MÁS OTROSÍ)", b):
                r = p.add_run(b.replace("**", ""))
                r.font.name = "Arial"
                r.font.size = Pt(12.5)
                if ":" in b[:35]:
                    # Reescribir poniendo en negrita el prefijo hasta el primer punto o dos puntos
                    p.text = ""
                    head, sep, tail = b.replace("**", "").partition(":")
                    rh = p.add_run(head + sep)
                    rh.font.name = "Arial"
                    rh.font.size = Pt(12.5)
                    rh.bold = True
                    rt = p.add_run(tail)
                    rt.font.name = "Arial"
                    rt.font.size = Pt(12.5)
            else:
                add_formatted_runs(p, b, font_size=12.5)

    # Anexar láminas probatorias B/N al final del Word editable para que también tenga la prueba integrada
    if include_proof_imgs and TMP_IMGS.is_dir():
        imgs_orden = sorted(TMP_IMGS.glob("*.jpg"))
        if imgs_orden:
            doc.add_page_break()
            pa = doc.add_paragraph()
            pa.alignment = WD_ALIGN_PARAGRAPH.CENTER
            ra = pa.add_run(
                "ANEXO PROBATORIO INTEGRADO (AUTO DE VISTA N° 223/2026 DE 27/11/2026 · CERTIFICADO SEPREC QR GX5X12Y891 · PODER N° 224/2026 · AV FIRME N° 131/2026)"
            )
            ra.font.name = "Arial"
            ra.font.size = Pt(11.5)
            ra.bold = True
            for im_p in imgs_orden:
                pi = doc.add_paragraph()
                pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
                pi.add_run().add_picture(str(im_p), width=Cm(14.6))

    doc.save(str(out_docx))


def main():
    CARPETA_UNICA_WORD.mkdir(parents=True, exist_ok=True)
    DOCX_ORIG_DIR.mkdir(parents=True, exist_ok=True)

    # Limpiar archivos previos sueltos en la carpeta única para que estén exactamente los 6 Word ordenados
    for f in CARPETA_UNICA_WORD.glob("*.docx"):
        f.unlink()

    md_files = sorted(MD_DIR.glob("*.md"))
    assert len(md_files) == 6, f"Se esperaban 6 archivos MD en {MD_DIR}, hallados: {len(md_files)}"

    for (orden, nurej, juzg, slug), md_p in zip(CASOS_META, md_files):
        nombre_docx = f"{orden}_MEMORIAL_SANEAMIENTO_Y_PRUEBA__{juzg.upper()}__NUREJ_{nurej}__{slug}_EDITABLE.docx"
        dst_unico = CARPETA_UNICA_WORD / nombre_docx
        build_clean_docx(md_p, nurej, dst_unico, include_proof_imgs=True)
        shutil.copy2(dst_unico, DOCX_ORIG_DIR / nombre_docx)
        print(f"✓ Word editable listo: {dst_unico.name} ({dst_unico.stat().st_size/1024:.0f} KB)")

    print(f"\nCARPETA ÚNICA LISTA: {CARPETA_UNICA_WORD}")


if __name__ == "__main__":
    main()
