#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
construir_4_incidentes_cortos_no_apremio_pedro_sara_03dic2026.py

Genera los CUATRO (4) INCIDENTES CORTOS TIPO RESUMEN (Arial 13 pt, número de página inferior centrado, A4 B/N):
  1. PEDRO LUIS CHÁVEZ ROMERO (NUREJ 10172236, Causa N° 83/2024) -> JUZGADO 3° DEL TRABAJO DE SUCRE
  2. PEDRO LUIS CHÁVEZ ROMERO (NUREJ 10172236, Causa N° 83/2024) -> SALA SOCIAL 1ª DEL TDJ CHUQUISACA
  3. SARAH IRMA LOAYZA ROJAS (NUREJ 10169733, Causa N° 63/2024) -> JUZGADO 3° DEL TRABAJO DE SUCRE
  4. SARAH IRMA LOAYZA ROJAS (NUREJ 10169733, Causa N° 63/2024) -> SALA SOCIAL 1ª DEL TDJ CHUQUISACA

Contenido concentrado (resumen ejecutivo forense):
  - Nueva Noticia: Auto de Vista N° 223/2026 de 27/11/2026 (Caso Marcela, Tomo XXXI fs. 133-136) y AV N° 131/2026.
  - Exclusión inmediata y NO APREMIO al socio cuotista (Art. 195 C.Com., SCP 0140/2019-S2).
  - Nulidad por vicio de origen, saneamiento procesal (Art. 17.I Ley 025, Arts. 105-106 CPC) e inejecutabilidad de la «Nada Jurídica».
  - Verificación de firmas en comprobantes SIREJ-WEB ingresados y petición expresa de mantener habilitado o habilitar SIREJ-WEB / SIREJ-React.
"""

from __future__ import annotations

import json
import shutil
from pathlib import Path

from pypdf import PdfReader, PdfWriter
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
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

W, H = A4
BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
ROJA_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
OUT_ROOT = BASE / "26_INCIDENTES_CORTOS_NULIDAD_NO_APREMIO_AV223_PEDRO_SARA_03DIC2026"
OUT_FIRMADOS = OUT_ROOT / "01_PDF_A4_FIRMADOS_SIREJ_MENOR_2MB"
OUT_AUTOGRAFOS = OUT_ROOT / "02_PDF_A4_LIMPIOS_CARPETA_ROJA"
OUT_DOCX = OUT_ROOT / "03_WORD_DOCX_EDITABLES"
OUT_TEXTOS = OUT_ROOT / "04_TEXTOS_COMPLETOS_MD"

ANEXO_AV223_COMPACTO = BASE / "20_VICTORIA_AV223_SANEAMIENTO_6_LABORALES_02DIC2026/_tmp_build/anexo_compacto_av223_seprec_av131.pdf"
SIG_MARVIN = BASE / "16_DOSSIER_NULIDAD_CUADERNO_PARALELO_SARAH_LOAYZA_10169733_01DIC2026/04_FIRMAS_NITIDAS_SOCIETARIAS/sig_marvin_spotless.png"
SIG_TAPIA = BASE / "00_ANEXOS_QR/firmas_escaneadas/clean_tapia_firma_huella.png"
SIG_ABOG = BASE / "00_ANEXOS_QR/firmas_escaneadas/clean_abogado_saavedra_sello.png"

# Registro oficial de fuente ARIAL real del sistema macOS
FONT_DIR = Path("/System/Library/Fonts/Supplemental")
pdfmetrics.registerFont(TTFont("Arial", str(FONT_DIR / "Arial.ttf")))
pdfmetrics.registerFont(TTFont("Arial-Bold", str(FONT_DIR / "Arial Bold.ttf")))
pdfmetrics.registerFont(TTFont("Arial-Italic", str(FONT_DIR / "Arial Italic.ttf")))
pdfmetrics.registerFont(TTFont("Arial-BoldItalic", str(FONT_DIR / "Arial Bold Italic.ttf")))
registerFontFamily("Arial", normal="Arial", bold="Arial-Bold", italic="Arial-Italic", boldItalic="Arial-BoldItalic")

# Estilos forenses A4 — LETRA 13 ARIAL, blanco/negro/grises
st_nurej_box = ParagraphStyle(
    "NB",
    fontName="Arial-Bold",
    fontSize=13.0,
    leading=16.5,
    alignment=TA_LEFT,
    backColor=colors.HexColor("#EFEFEF"),
    borderColor=colors.black,
    borderWidth=0.7,
    borderPadding=(5, 7, 5, 7),
    spaceAfter=6,
)
st_dest = ParagraphStyle("D", fontName="Arial-Bold", fontSize=13.0, leading=16.5, spaceAfter=5)
st_suma = ParagraphStyle(
    "S",
    fontName="Arial-Bold",
    fontSize=13.0,
    leading=16.4,
    alignment=TA_JUSTIFY,
    backColor=colors.HexColor("#F4F4F4"),
    borderColor=colors.HexColor("#333333"),
    borderWidth=0.5,
    borderPadding=(5, 7, 5, 7),
    spaceBefore=2,
    spaceAfter=6,
)
st_h = ParagraphStyle(
    "H",
    fontName="Arial-Bold",
    fontSize=13.0,
    leading=16.4,
    alignment=TA_LEFT,
    backColor=colors.HexColor("#EAEAEA"),
    borderPadding=(3.5, 6, 3.5, 6),
    spaceBefore=6,
    spaceAfter=4,
    keepWithNext=True,
)
st_p = ParagraphStyle(
    "P",
    fontName="Arial",
    fontSize=13.0,
    leading=16.4,
    alignment=TA_JUSTIFY,
    spaceAfter=4.5,
)
st_bullet = ParagraphStyle(
    "B",
    fontName="Arial",
    fontSize=13.0,
    leading=16.4,
    alignment=TA_JUSTIFY,
    leftIndent=14,
    firstLineIndent=-10,
    spaceAfter=3.5,
)
st_fecha = ParagraphStyle("F", fontName="Arial-Bold", fontSize=13.0, leading=16.4, alignment=TA_CENTER, spaceBefore=8, spaceAfter=8)
st_sig = ParagraphStyle("SG", fontName="Arial", fontSize=9.5, leading=11.8, alignment=TA_CENTER)

PIEZAS = [
    {
        "id": "01",
        "slug_file": "ENVIAR_AL_JUZGADO_3_DEL_TRABAJO_SUCRE__NUREJ_10172236__PEDRO_CHAVEZ_INCIDENTE_CORTO_NO_APREMIO_AV223_ARIAL13_A4",
        "destino_corto": "JUZGADO 3° DEL TRABAJO — SUCRE",
        "destinatario": "SEÑORA JUEZ DEL JUZGADO TERCERO DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL DE SUCRE",
        "es_sala": False,
        "nurej": "10172236",
        "nurej_clonado": "10172230",
        "causa": "Causa N° 83/2024",
        "actor": "PEDRO LUIS CHÁVEZ ROMERO",
        "rotulo_falso": "«CLINICA VASER LIPO»",
        "cargos_sirej_web": "18626464–18626466, 18628216–18628219 (01/12/2026), 18636647 y 18637542 (02/12/2026)",
        "hecho_causa": "apelación en efecto devolutivo de 27/11/2026 (notif. 01/12/2026) y alteración clonada «10172230» (no apersonada)",
    },
    {
        "id": "02",
        "slug_file": "ENVIAR_A_LA_SALA_SOCIAL_1RA_CHUQUISACA__NUREJ_10172236__PEDRO_CHAVEZ_INCIDENTE_CORTO_NO_APREMIO_AV223_ARIAL13_A4",
        "destino_corto": "SALA SOCIAL 1ª — TDJ CHUQUISACA",
        "destinatario": "SEÑORES VOCALES DE LA SALA SOCIAL, ADMINISTRATIVA, CONTENCIOSA Y CONTENCIOSA ADMINISTRATIVA PRIMERA — TDJ CHUQUISACA",
        "es_sala": True,
        "nurej": "10172236",
        "nurej_clonado": "10172230",
        "causa": "Causa N° 83/2024 (Alzada J3° Trabajo)",
        "actor": "PEDRO LUIS CHÁVEZ ROMERO",
        "rotulo_falso": "«CLINICA VASER LIPO»",
        "cargos_sirej_web": "18626468, 18626469, 18626472, 18628220–18628222 (01/12/2026) y 18636647/18637542 (02/12/2026)",
        "hecho_causa": "alzada abierta ante esta Sala Social 1ª (actuados 25/11/2026 y apelación 27/11/2026) y código clonado «10172230»",
    },
    {
        "id": "03",
        "slug_file": "ENVIAR_AL_JUZGADO_3_DEL_TRABAJO_SUCRE__NUREJ_10169733__SARAH_LOAYZA_INCIDENTE_CORTO_NO_APREMIO_AV223_ARIAL13_A4",
        "destino_corto": "JUZGADO 3° DEL TRABAJO — SUCRE",
        "destinatario": "SEÑORA JUEZ DEL JUZGADO TERCERO DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL DE SUCRE",
        "es_sala": False,
        "nurej": "10169733",
        "nurej_clonado": "1010169733",
        "causa": "Causa N° 63/2024",
        "actor": "SARAH IRMA LOAYZA ROJAS",
        "rotulo_falso": "«CLINICA VASER LIPO CENTER»",
        "cargos_sirej_web": "18611679 (26/11/2026), 18636655 y 18637563 (02/12/2026)",
        "hecho_causa": "Decreto de 01/12/2026 (notif. 02/12) emitido con encabezado mutilado «NUREJ: 10» y código clonado «1010169733» (no apersonado)",
    },
    {
        "id": "04",
        "slug_file": "ENVIAR_A_LA_SALA_SOCIAL_1RA_CHUQUISACA__NUREJ_10169733__SARAH_LOAYZA_INCIDENTE_CORTO_NO_APREMIO_AV223_ARIAL13_A4",
        "destino_corto": "SALA SOCIAL 1ª — TDJ CHUQUISACA",
        "destinatario": "SEÑORES VOCALES DE LA SALA SOCIAL, ADMINISTRATIVA, CONTENCIOSA Y CONTENCIOSA ADMINISTRATIVA PRIMERA — TDJ CHUQUISACA",
        "es_sala": True,
        "nurej": "10169733",
        "nurej_clonado": "1010169733",
        "causa": "Causa N° 63/2024 (Alzada J3° Trabajo)",
        "actor": "SARAH IRMA LOAYZA ROJAS",
        "rotulo_falso": "«CLINICA VASER LIPO CENTER»",
        "cargos_sirej_web": "18611679 (26/11/2026 Sala Social 1ª), 18636655 y 18637563 (02/12/2026)",
        "hecho_causa": "alzada ante esta Sala Social 1ª frente al Decreto mutilado «NUREJ: 10» de 01/12/2026 y código clonado «1010169733»",
    },
]


def construir_resumen(p: dict) -> dict:
    es_sala = p["es_sala"]
    trat = "Sus Probidades" if es_sala else "Su Autoridad"

    suma = (
        "SUMA: 1) NUEVA NOTICIA: AUTO DE VISTA N° 223/2026 (CASO MARCELA, 27/11/2026) Y AV N° 131/2026; "
        "2) EXCLUSIÓN Y NO APREMIO AL SOCIO CUOTISTA (ART. 195 C.COM.); "
        "3) INCIDENTE DE NULIDAD POR VICIO DE ORIGEN, SANEAMIENTO PROCESAL E INEJECUTABILIDAD DE LA «NADA JURÍDICA»; "
        "4) VERIFICACIÓN DE FIRMAS EN COMPROBANTES SIREJ-WEB Y MANTENIMIENTO / HABILITACIÓN EN SIREJ-WEB.- OTROSÍES."
    )

    exordio = (
        "1. VASER LIPO CENTER S.R.L. (NIT/SEPREC N° 183728027), representada únicamente por su Gerente vigente inscrito en SEPREC, "
        "LIC. MARVIN GILMAR MEDRANO CHAMOSO (C.I. 12740296, Poder N° 224/2026 QR: F37moRvsfJC2, Cert. SEPREC N° 1176350/2026 QR: GX5X12Y891, "
        "Art. 120 in fine CPT); y 2. DR. IGNACIO PASTOR TAPIA VARGAS (C.I. 1115682 CH.), interviniendo solo ad cautelam bajo reserva del velo "
        "societario (Art. 195 C.Com., SCP 0140/2019-S2, AV N° 131/2026 y AV N° 223/2026); patrocinados por el DR. JULIO CÉSAR SAAVEDRA GONZALES "
        f"(RPA 5571820JCSG), dentro del NUREJ {p['nurej']} ({p['causa']}) seguido por {p['actor']}, ante {trat} en resumen ejecutivo exponemos y pedimos:"
    )

    secciones = [
        (
            "I. NUEVA NOTICIA JUDICIAL (AUTO DE VISTA N° 223/2026 — CASO MARCELA) Y NO APREMIO AL SOCIO CUOTISTA",
            [
                "Presentamos como hecho nuevo vinculante (Arts. 128.III y 148.I CPC) el Auto de Vista N° 223/2026 de 27/11/2026 "
                "(Sala Social 1ª de Chuquisaca, Tomo XXXI, fs. 133–136, NUREJ 10110331 — Caso Marcela Vargas), que ratifica el Auto de Vista "
                "Firme N° 131/2026 (02/09/2026) y DISPONE expresamente: (a) EXCLUIR al socio cuotista no administrador Dr. Ignacio Pastor Tapia Vargas "
                "(cesó en 2019) de toda medida de ejecución y apremio corporal (Art. 195 C.Com., SCP 0140/2019-S2); y (b) reconocer como único "
                "empleador a VASER LIPO CENTER S.R.L. mediante su representante inscrito en SEPREC, Lic. Marvin Gilmar Medrano Chamoso.",
            ],
        ),
        (
            "II. NULIDAD POR VICIO DE ORIGEN, SANEAMIENTO PROCESAL E INEJECUTABILIDAD DE LA «NADA JURÍDICA»",
            [
                f"Esta causa nació y prosigue contra el rótulo inexistente {p['rotulo_falso']} (sin sigla S.R.L., NIT ni matrícula SEPREC), "
                f"con {p['hecho_causa']}. Por supremacía constitucional y comercial (Art. 410.II CPE, Art. 17.I Ley N° 025, Arts. 36–52, 125, "
                "127 y 195 C.Com., Arts. 105–106 y 253.II CPC, SCP 0450/2012), un sujeto de fantasía es una «nada jurídica» INEJECUTABLE e "
                "INCONTABLE, imponiéndose el saneamiento de orden público y la NULIDAD DE OBRADOS HASTA EL VICIO DE ORIGEN (primera citación legal "
                "válida a VASER LIPO CENTER S.R.L.).",
            ],
        ),
        (
            "III. VERIFICACIÓN DE FIRMAS EN COMPROBANTES SIREJ-WEB Y HABILITACIÓN / MANTENIMIENTO EN SIREJ-WEB",
            [
                f"Solicitamos la VERIFICACIÓN DE FIRMAS e incorporación íntegra de los comprobantes y memoriales SIREJ-WEB ingresados "
                f"(Cargos N° {p['cargos_sirej_web']}; Art. 78 Ley N° 164 y Ley N° 1080), y exigimos que SE MANTENGA HABILITADO —O SE HABILITE "
                "DE INMEDIATO— el registro y acceso SIREJ-WEB / SIREJ-React del Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG), de "
                "VASER LIPO CENTER S.R.L. (Lic. Marvin Medrano) y del Dr. Ignacio Pastor Tapia Vargas mientras no cause estado firme su exclusión.",
            ],
        ),
    ]

    if es_sala:
        petitorio = [
            "1. Tener presente el Auto de Vista N° 223/2026 (Caso Marcela) y el AV N° 131/2026, disponiendo la EXCLUSIÓN Y NO APREMIO CORPORAL contra el socio cuotista Dr. Ignacio Pastor Tapia Vargas (instruyendo al Juzgado 3° abstenerse de emitir apremio).",
            f"2. Ejercer saneamiento de oficio (Art. 17.I Ley N° 025, Art. 106.I CPC) y declarar la NULIDAD POR VICIO DE ORIGEN e INEJECUTABILIDAD contra {p['rotulo_falso']}, retrotrayendo obrados a primera citación legal de VASER LIPO CENTER S.R.L.",
            f"3. Ordenar verificación de firmas e incorporación de los comprobantes SIREJ-WEB ({p['cargos_sirej_web']}) y mantener habilitado o habilitar de inmediato el acceso SIREJ-WEB / SIREJ-React de patrocinio y partes.",
        ]
    else:
        petitorio = [
            "1. Acatar el Auto de Vista N° 223/2026 (Caso Marcela) y el AV N° 131/2026, disponiendo la EXCLUSIÓN INMEDIATA Y NO APREMIO CORPORAL contra el socio cuotista Dr. Ignacio Pastor Tapia Vargas.",
            f"2. Declarar probado el INCIDENTE DE NULIDAD POR VICIO DE ORIGEN, SANEAMIENTO PROCESAL E INEJECUTABILIDAD de {p['rotulo_falso']} (Art. 17.I Ley N° 025, Arts. 105–106 CPC), anulando obrados hasta primera citación legal a VASER LIPO CENTER S.R.L.",
            f"3. Verificar firmas e incorporar los comprobantes SIREJ-WEB ({p['cargos_sirej_web']}), manteniendo habilitado o habilitando de inmediato el acceso SIREJ-WEB / SIREJ-React del Dr. Julio César Saavedra G. (RPA 5571820JCSG) y VASER LIPO CENTER S.R.L.",
            "4. Pronunciar Auto Interlocutorio motivado numerado (Arts. 210–211 CPC), suspendiendo todo apremio; en subsidio, REPOSICIÓN ATEMPORAL CON ALTERNATIVA DE APELACIÓN (Arts. 227, 253.II y 254 CPC).",
        ]

    otrosies = [
        (
            "Otrosí 1° (Prueba QR y Domicilio Telemático):",
            "Se ratifican con plena fe QR (Art. 78 Ley 164): AV N° 223/2026, AV N° 131/2026, SEPREC 1176350/2026 (QR: GX5X12Y891) y Poder 224/2026 (QR: F37moRvsfJC2). "
            "Domicilio: Calle Colón N° 526, Of. 1; WhatsApp +591 69674560 / +591 76123237; Ciudadanía Digital C.I. 1115682; SIREJ-React RPA 5571820JCSG."
        ),
        (
            "Otrosí 2° (Reserva de Clonación y Libertad):",
            f"Solo NUREJ real {p['nurej']} (SIN apersonar código clonado {p['nurej_clonado']}); reserva de Acción de Libertad preventiva ante cualquier intento de apremio."
        ),
    ]

    return {
        "suma": suma,
        "exordio": exordio,
        "secciones": secciones,
        "petitorio": petitorio,
        "otrosies": otrosies,
    }


def make_page_decorators(nurej: str, destino_corto: str):
    def on_first_page(canvas, doc):
        canvas.saveState()
        canvas.setStrokeColor(colors.HexColor("#555555"))
        canvas.setLineWidth(0.5)
        canvas.line(3.0 * cm, 2.35 * cm, W - 3.0 * cm, 2.35 * cm)
        canvas.setFont("Arial", 10.5)
        canvas.setFillColor(colors.black)
        canvas.drawCentredString(W / 2.0, 1.80 * cm, str(canvas.getPageNumber()))
        canvas.restoreState()

    def on_later_pages(canvas, doc):
        canvas.saveState()
        y_cintillo = H - 4.05 * cm
        canvas.setFont("Arial-Bold", 9.0)
        canvas.setFillColor(colors.HexColor("#222222"))
        canvas.drawString(3.0 * cm, y_cintillo, f"NUREJ: {nurej}  |  {destino_corto}")
        canvas.setStrokeColor(colors.HexColor("#666666"))
        canvas.setLineWidth(0.5)
        canvas.line(3.0 * cm, y_cintillo - 0.14 * cm, W - 3.0 * cm, y_cintillo - 0.14 * cm)
        canvas.line(3.0 * cm, 2.35 * cm, W - 3.0 * cm, 2.35 * cm)
        canvas.setFont("Arial", 10.5)
        canvas.setFillColor(colors.black)
        canvas.drawCentredString(W / 2.0, 1.80 * cm, str(canvas.getPageNumber()))
        canvas.restoreState()

    return on_first_page, on_later_pages


def build_signature_table(con_firmas: bool) -> Table:
    def cell_content(img_path: Path, l1: str, l2: str):
        items = []
        if con_firmas and img_path.exists():
            items.append(RLImage(str(img_path), width=3.5 * cm, height=1.35 * cm, kind="proportional"))
        else:
            items.append(Spacer(1, 1.35 * cm))
        items.append(Paragraph(f"<b>{l1}</b><br/>{l2}", st_sig))
        return items

    data = [[
        cell_content(SIG_MARVIN, "Lic. Marvin G. Medrano Ch.", "Rep. Legal VASER LIPO CENTER S.R.L.<br/>Poder 224/2026 · SEPREC 183728027"),
        cell_content(SIG_TAPIA, "Dr. Ignacio P. Tapia Vargas", "Socio Cuotista (Ad Cautelam)<br/>Reserva Art. 195 C.Com. · C.I. 1115682"),
        cell_content(SIG_ABOG, "Dr. Julio César Saavedra G.", "Abogado Patrocinante<br/>RPA N° 5571820JCSG · ICACH 4582"),
    ]]
    t = Table(data, colWidths=[5.0 * cm, 5.0 * cm, 5.0 * cm])
    t.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "BOTTOM"),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("LEFTPADDING", (0, 0), (-1, -1), 2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2),
    ]))
    return t


def build_pdf(p: dict, c: dict, out_pdf: Path, con_firmas: bool) -> int:
    doc = BaseDocTemplate(str(out_pdf), pagesize=A4)
    f1 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 8.0 * cm, leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0, id="f1")
    f2 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 7.6 * cm, leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0, id="f2")
    fn1, fn2 = make_page_decorators(p["nurej"], p["destino_corto"])
    doc.addPageTemplates([
        PageTemplate(id="First", frames=[f1], onPage=fn1),
        PageTemplate(id="Later", frames=[f2], onPage=fn2),
    ])

    story = [NextPageTemplate("Later")]
    story.append(Paragraph(
        f"NUREJ: {p['nurej']}  |  {p['causa']}  |  Actor: {p['actor']}",
        st_nurej_box,
    ))
    story.append(Paragraph(p["destinatario"], st_dest))
    story.append(Paragraph(c["suma"], st_suma))
    story.append(Paragraph(c["exordio"], st_p))

    for titulo, parrafos in c["secciones"]:
        story.append(Paragraph(titulo, st_h))
        for txt in parrafos:
            story.append(Paragraph(txt, st_p))

    story.append(Paragraph("IV. PETITORIO CONCRETO", st_h))
    for item in c["petitorio"]:
        story.append(Paragraph(item, st_bullet))

    for ot_tit, ot_txt in c["otrosies"]:
        story.append(Paragraph(f"<b>{ot_tit}</b> {ot_txt}", st_p))

    story.append(KeepTogether([
        Paragraph("Será justicia. — Sucre, 03 de diciembre de 2026.", st_fecha),
        build_signature_table(con_firmas=con_firmas),
    ]))

    doc.build(story)
    return len(PdfReader(str(out_pdf)).pages)


def build_docx(p: dict, c: dict, out_docx: Path):
    doc = Document()
    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Cm(5.0)
        sec.bottom_margin = Cm(3.0)
        sec.left_margin = Cm(3.0)
        sec.right_margin = Cm(3.0)

    def add_p(text: str, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY, after=4):
        para = doc.add_paragraph()
        para.alignment = align
        para.paragraph_format.space_after = Pt(after)
        run = para.add_run(text)
        run.bold = bold
        run.font.name = "Arial"
        run.font.size = Pt(13)
        run.font.color.rgb = RGBColor(0, 0, 0)
        return para

    add_p(f"NUREJ: {p['nurej']} | {p['causa']} | Actor: {p['actor']}", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, after=5)
    add_p(p["destinatario"], bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, after=5)
    add_p(c["suma"], bold=True, after=6)
    add_p(c["exordio"], bold=False, after=6)

    for titulo, parrafos in c["secciones"]:
        add_p(titulo, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, after=4)
        for txt in parrafos:
            add_p(txt, bold=False, after=5)

    add_p("IV. PETITORIO CONCRETO", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, after=4)
    for item in c["petitorio"]:
        add_p(item, bold=False, after=4)

    for ot_tit, ot_txt in c["otrosies"]:
        para = doc.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        para.paragraph_format.space_after = Pt(4)
        r1 = para.add_run(ot_tit + " ")
        r1.bold = True
        r1.font.name = "Arial"
        r1.font.size = Pt(13)
        r2 = para.add_run(ot_txt)
        r2.font.name = "Arial"
        r2.font.size = Pt(13)

    add_p("Será justicia. — Sucre, 03 de diciembre de 2026.", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, after=22)
    doc.save(str(out_docx))


def build_markdown(p: dict, c: dict, out_md: Path) -> str:
    lines = [
        f"# {p['destinatario']}",
        f"**NUREJ:** `{p['nurej']}` ({p['causa']}) — **Actor:** {p['actor']} *(NO apersonar clonado `{p['nurej_clonado']}`)*",
        "",
        f"**{c['suma']}**",
        "",
        c["exordio"],
        "",
    ]
    for titulo, parrafos in c["secciones"]:
        lines.append(f"## {titulo}")
        for txt in parrafos:
            lines.append(txt)
            lines.append("")
    lines.append("## IV. PETITORIO CONCRETO")
    for item in c["petitorio"]:
        lines.append(f"- {item}")
    lines.append("")
    for ot_tit, ot_txt in c["otrosies"]:
        lines.append(f"**{ot_tit}** {ot_txt}")
        lines.append("")
    lines.append("**Será justicia. — Sucre, 03 de diciembre de 2026.**")
    text = "\n".join(lines)
    out_md.write_text(text, encoding="utf-8")
    return text


def merge_con_anexo_compacto(memorial_firmado_pdf: Path, final_sirej_pdf: Path) -> tuple[int, float]:
    writer = PdfWriter()
    for page in PdfReader(str(memorial_firmado_pdf)).pages:
        writer.add_page(page)
    if ANEXO_AV223_COMPACTO.exists():
        for page in PdfReader(str(ANEXO_AV223_COMPACTO)).pages:
            writer.add_page(page)
    with open(final_sirej_pdf, "wb") as f:
        writer.write(f)
    pages = len(PdfReader(str(final_sirej_pdf)).pages)
    mb = final_sirej_pdf.stat().st_size / (1024 * 1024)
    return pages, round(mb, 2)


def main():
    for d in (OUT_ROOT, OUT_FIRMADOS, OUT_AUTOGRAFOS, OUT_DOCX, OUT_TEXTOS, ROJA_DIR):
        d.mkdir(parents=True, exist_ok=True)

    resultados = []
    textos_consolidados = []

    for p in PIEZAS:
        c = construir_resumen(p)
        base_name = p["slug_file"]

        # 1. PDF A4 limpio corto (Arial 13 pt, número de página inferior) -> Carpeta Roja y Bóveda
        pdf_limpio = OUT_AUTOGRAFOS / f"{base_name}.pdf"
        pags_limpio = build_pdf(p, c, pdf_limpio, con_firmas=False)
        pdf_roja = ROJA_DIR / f"{base_name}.pdf"
        shutil.copy2(pdf_limpio, pdf_roja)

        # 2. PDF A4 firmado corto (solo memorial) + versión SIREJ-WEB con AV 223/2026 (< 2 MB)
        pdf_firmado_corto = OUT_FIRMADOS / f"{p['id']}_{base_name}_FIRMADO_CORTO.pdf"
        build_pdf(p, c, pdf_firmado_corto, con_firmas=True)
        pdf_sirej = OUT_FIRMADOS / f"{p['id']}_{base_name}_FIRMADO_CON_AV223_SIREJ.pdf"
        pags_sirej, mb_sirej = merge_con_anexo_compacto(pdf_firmado_corto, pdf_sirej)

        # 3. DOCX editable A4 Arial 13 pt
        docx_path = OUT_DOCX / f"{p['id']}_{base_name}.docx"
        build_docx(p, c, docx_path)

        # 4. Markdown íntegro
        md_path = OUT_TEXTOS / f"{p['id']}_{base_name}.md"
        md_txt = build_markdown(p, c, md_path)
        textos_consolidados.append(md_txt)

        resultados.append({
            "id": p["id"],
            "nurej": p["nurej"],
            "actor": p["actor"],
            "destino": p["destino_corto"],
            "pags_arial13_corto": pags_limpio,
            "pdf_carpeta_roja": str(pdf_roja),
            "pdf_firmado_corto": str(pdf_firmado_corto),
            "pdf_firmado_sirej_con_av223": str(pdf_sirej),
            "pags_sirej_con_av223": pags_sirej,
            "mb_sirej": mb_sirej,
            "docx": str(docx_path),
            "md": str(md_path),
        })

    (OUT_ROOT / "00_CONSOLIDADO_4_INCIDENTES_CORTOS_ARIAL13_PEDRO_SARA_03DIC2026.md").write_text(
        "\n\n---\n\n".join(textos_consolidados), encoding="utf-8"
    )
    (OUT_ROOT / "00_METADATOS_4_INCIDENTES_ARIAL13_PEDRO_SARA_03DIC2026.json").write_text(
        json.dumps(resultados, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    print(json.dumps(resultados, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
