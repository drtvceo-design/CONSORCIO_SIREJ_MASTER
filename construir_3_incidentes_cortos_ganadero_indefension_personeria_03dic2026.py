#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
construir_3_incidentes_cortos_ganadero_indefension_personeria_03dic2026.py

Genera los TRES (3) INCIDENTES CORTOS TIPO RESUMEN (Arial 13 pt real, número de página inferior centrado, A4 B/N):
  1. SALA CIVIL, COMERCIAL Y SOCIAL SEGUNDA — TDJ CHUQUISACA (NUREJ 10147359, Reg. Sala fs. 3346–3352, Banco Ganadero S.A.)
  2. JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 7 DE SUCRE (NUREJ 10147359, Exp. N° 90/2023, Banco Ganadero S.A. — Tucsupaya)
  3. JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 14 DE SUCRE — PROCESO CONEXO (NUREJ 10151264, Banco Ganadero S.A., espejo Auto 1261 J14° en 10137920)

Pilares concentrados en formato corto/resumen (3 páginas exactas en Arial 13 pt):
  - Indefensión material + Prueba Nueva DÍA CERO: primera notificación a las niñas (Cloe A.R. 16 años, Alana G.R. 5 años) y Yoselin Rosales (02/12/2026) acreditando habitabilidad desde 05/08/2026; primera notificación Ignacio desde 10/06/2026 (pese a WhatsApp irregular 10/06); incidentes por privación de libertad Penal San Roque desde 25/02 y 05/03/2026.
  - Grupos Tutelados con Protección Constitucional Reforzada: Niñas menores (Arts. 58–60 CPE, Ley N° 548 Arts. 12, 17, 188, 193, DNA Cargo 4301, Defensoría DP/SSP/19406/2026, Art. 427.II CPC) y Adulto Mayor/Discapacidad Sra. Lucía Vargas Sandoval (80 años, Asiento B-2 USD 50.000, Arts. 67–71 CPE, Leyes N° 369 y 223, Art. 427.III–IV CPC).
  - Incidente de Saneamiento de Personería y Exigencia de AUTO MOTIVADO sobre Impersonería (Art. 17.I Ley 025, Arts. 29, 31, 33 C.Com., Arts. 105, 106, 210–211 CPC): SEPREC 1199780/2026 Banco Ganadero (Poder 365/2020 revocado 20/05/2025 Pág. 40 + Matrícula vencida 722 días Pág. 49) y Banco BISA SEPREC 1199706/2026 (baja Pradel 17/04/2026, 0 registros Bellido/Romay, Auto 1261 fs. 539).
  - Corroboración expresa de firmas correctas en comprobantes SIREJ-WEB ingresados en plataforma y solicitud de mantener habilitado el acceso SIREJ-WEB.
"""

from __future__ import annotations

import json
import shutil
from pathlib import Path

from pypdf import PdfReader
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
OUT_ROOT = BASE / "27_INCIDENTES_CORTOS_INDEFENSION_PERSONERIA_TUTELADOS_GANADERO_03DIC2026"
OUT_FIRMADOS = OUT_ROOT / "01_PDF_A4_FIRMADOS_SIREJ"
OUT_AUTOGRAFOS = OUT_ROOT / "02_PDF_A4_LIMPIOS_CARPETA_ROJA"
OUT_DOCX = OUT_ROOT / "03_WORD_DOCX_EDITABLES"
OUT_TEXTOS = OUT_ROOT / "04_TEXTOS_COMPLETOS_MD"

SIG_TAPIA = BASE / "00_ANEXOS_QR/firmas_escaneadas/clean_tapia_firma_huella.png"
SIG_ABOG = BASE / "00_ANEXOS_QR/firmas_escaneadas/clean_abogado_saavedra_sello.png"

FONT_DIR = Path("/System/Library/Fonts/Supplemental")
pdfmetrics.registerFont(TTFont("Arial", str(FONT_DIR / "Arial.ttf")))
pdfmetrics.registerFont(TTFont("Arial-Bold", str(FONT_DIR / "Arial Bold.ttf")))
pdfmetrics.registerFont(TTFont("Arial-Italic", str(FONT_DIR / "Arial Italic.ttf")))
pdfmetrics.registerFont(TTFont("Arial-BoldItalic", str(FONT_DIR / "Arial Bold Italic.ttf")))
registerFontFamily("Arial", normal="Arial", bold="Arial-Bold", italic="Arial-Italic", boldItalic="Arial-BoldItalic")

st_nurej_box = ParagraphStyle(
    "NB",
    fontName="Arial-Bold",
    fontSize=13.0,
    leading=16.2,
    alignment=TA_LEFT,
    backColor=colors.HexColor("#EFEFEF"),
    borderColor=colors.black,
    borderWidth=0.7,
    borderPadding=(4.5, 7, 4.5, 7),
    spaceAfter=5,
)
st_dest = ParagraphStyle("D", fontName="Arial-Bold", fontSize=13.0, leading=16.2, spaceAfter=4)
st_suma = ParagraphStyle(
    "S",
    fontName="Arial-Bold",
    fontSize=13.0,
    leading=16.0,
    alignment=TA_JUSTIFY,
    backColor=colors.HexColor("#F4F4F4"),
    borderColor=colors.HexColor("#333333"),
    borderWidth=0.5,
    borderPadding=(4.5, 6.5, 4.5, 6.5),
    spaceBefore=2,
    spaceAfter=5,
)
st_h = ParagraphStyle(
    "H",
    fontName="Arial-Bold",
    fontSize=13.0,
    leading=16.0,
    alignment=TA_LEFT,
    backColor=colors.HexColor("#EAEAEA"),
    borderPadding=(3, 6, 3, 6),
    spaceBefore=5,
    spaceAfter=3.5,
    keepWithNext=True,
)
st_p = ParagraphStyle(
    "P",
    fontName="Arial",
    fontSize=13.0,
    leading=16.0,
    alignment=TA_JUSTIFY,
    spaceAfter=4,
)
st_bullet = ParagraphStyle(
    "B",
    fontName="Arial",
    fontSize=13.0,
    leading=16.0,
    alignment=TA_JUSTIFY,
    leftIndent=14,
    firstLineIndent=-10,
    spaceAfter=3,
)
st_fecha = ParagraphStyle("F", fontName="Arial-Bold", fontSize=13.0, leading=16.0, alignment=TA_CENTER, spaceBefore=6, spaceAfter=6)
st_sig = ParagraphStyle("SG", fontName="Arial", fontSize=9.6, leading=11.8, alignment=TA_CENTER)

PIEZAS = [
    {
        "id": "01",
        "slug_file": "ENVIAR_A_LA_SALA_CIVIL_2DA_CHUQUISACA__NUREJ_10147359__BANCO_GANADERO_INCIDENTE_CORTO_INDEFENSION_DIA_CERO_PERSONERIA_TUTELADOS_ARIAL13_A4",
        "destino_corto": "SALA CIVIL 2ª — TDJ CHUQUISACA",
        "destinatario": "SEÑORES VOCALES DE LA SALA CIVIL, COMERCIAL Y SOCIAL SEGUNDA DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA",
        "es_sala": True,
        "es_j14": False,
        "nurej": "10147359",
        "causa": "Reg. Sala fs. 3346–3352 (Exp. N° 90/2023 — Origen Juzgado 7° Civil)",
        "demandante": "BANCO GANADERO S.A. (y Tercero BANCO BISA S.A.)",
        "cargos_sirej_web": "18638398 (03/12/2026), 18636588–18637257 (02/12/2026), 18608457, 18608463, 18608472, 18608522, 18615281 y Cargo físico 18615912 (27/11/2026)",
        "enfoque_instancia": (
            "En esta Sala Superior cursan nuestros incidentes de indefensión por privación de libertad en el Penal de San Roque "
            "(12/02 al 05/03/2026) planteados desde el 25 de febrero y 05 de marzo de 2026, además de los Autos de Vista N° 324/2026 "
            "y N° 579/2026. Corresponde ejercer control oficioso de saneamiento (Art. 17.I Ley N° 025 y Art. 106.I CPC) y emitir "
            "AUTO MOTIVADO SOBRE IMPERSONERÍA —invalidando el memorial 18610753 presentado por ex-apoderados con Poder 365/2020 revocado—."
        ),
    },
    {
        "id": "02",
        "slug_file": "ENVIAR_AL_JUZGADO_7_CIVIL_SUCRE__NUREJ_10147359__BANCO_GANADERO_INCIDENTE_CORTO_INDEFENSION_DIA_CERO_PERSONERIA_TUTELADOS_ARIAL13_A4",
        "destino_corto": "JUZGADO PÚBLICO CIVIL 7° — SUCRE",
        "destinatario": "SEÑORA JUEZ DEL JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 7 DE LA CAPITAL (SUCRE — CHUQUISACA)",
        "es_sala": False,
        "es_j14": False,
        "nurej": "10147359",
        "causa": "Exp. N° 90/2023 — Ejecutivo (Inmueble Bajo Tucsupaya Matrícula 1.01.1.99.0023182)",
        "demandante": "BANCO GANADERO S.A. (y Tercero BANCO BISA S.A.)",
        "cargos_sirej_web": "18638397 (03/12/2026), 18636588–18637257 (02/12/2026), 18615286, 18615289, 18615298, 18618093, 18618094 y Cargos físicos 18533324–18563152",
        "enfoque_instancia": (
            "Conforme a las ediciones SIREJ practicadas el 02/12/2026 (usr. KEJQ0) y las boletas de primera notificación recién practicadas "
            "a las menores y su madre en Bajo Tucsupaya, se activa de pleno derecho el DÍA CERO (Art. 427.II CPC) y la nulidad por "
            "indefensión desde el 25/02, 05/03 y 10/06/2026, debiendo Su Autoridad emitir un único AUTO INTERLOCUTORIO MOTIVADO sobre "
            "impersonería registral SEPREC de ambos bancos y suspender toda diligencia o lanzamiento mientras no cause estado firme."
        ),
    },
    {
        "id": "03",
        "slug_file": "ENVIAR_AL_JUZGADO_14_CIVIL_SUCRE__NUREJ_10151264__BANCO_GANADERO_CONEXO_INCIDENTE_CORTO_INDEFENSION_PERSONERIA_TUTELADOS_ARIAL13_A4",
        "destino_corto": "JUZGADO PÚBLICO CIVIL 14° — SUCRE (CONEXO)",
        "destinatario": "SEÑORA JUEZ DEL JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 14 DE LA CAPITAL (SUCRE — CHUQUISACA)",
        "es_sala": False,
        "es_j14": True,
        "nurej": "10151264",
        "causa": "Proceso Ejecutivo Conexo al NUREJ 10147359 (Banco Ganadero S.A. — Tarjetas / Espejo Auto N° 1261 NUREJ 10137920)",
        "demandante": "BANCO GANADERO S.A.",
        "cargos_sirej_web": "18611734 (26/11/2026) y 18631807 (02/12/2026 — Dossier 19 pruebas SEPREC, San Roque y Patrocinio Infiel 10121458)",
        "enfoque_instancia": (
            "Tratándose del proceso conexo promovido por el mismo BANCO GANADERO S.A. (con idéntico vicio registral SEPREC 1199780/2026: "
            "Poder 365/2020 revocado el 20/05/2025 y Matrícula 1028421024 vencida 722 días), invocamos el propio precedente rector de "
            "Su Autoridad (Decreto 13/10/2026 y Auto Simple N° 1261 de 28/10/2026 fs. 539 en NUREJ 10137920) para exigir AUTO MOTIVADO "
            "SOBRE IMPERSONERÍA, saneamiento de orden público, protección a grupos tutelados y acumulación/coordinación procesal."
        ),
    },
]


def construir_texto(p: dict) -> dict:
    trat = "Sus Probidades" if p["es_sala"] else "Su Autoridad"

    suma = (
        "SUMA: 1) INCIDENTE DE NULIDAD POR INDEFENSIÓN CON PRUEBA NUEVA DÍA CERO (05/08 Y 10/06/2026 — BOLETAS DE PRIMERA "
        "NOTIFICACIÓN A NIÑAS MENORES); "
        "2) TUTELA CONSTITUCIONAL REFORZADA A GRUPOS VULNERABLES (NIÑEZ Y ADULTO MAYOR); "
        "3) INCIDENTE DE SANEAMIENTO DE PERSONERÍA Y EXIGENCIA DE AUTO MOTIVADO SOBRE IMPERSONERÍA REGISTRAL SEPREC; "
        "4) CORROBORACIÓN DE FIRMAS CORRECTAS EN COMPROBANTES SIREJ-WEB Y HABILITACIÓN EN PLATAFORMA.- OTROSÍES."
    )

    exordio = (
        "DR. IGNACIO PASTOR TAPIA VARGAS (C.I. 1115682 CH.), por derecho propio —con coadyuvancia tutelar de YOSELIN ROSALES BALCÁZAR "
        "(C.I. 6329000 SC., por sus hijas menores Cloe A.R. de 16 años y Alana G.R. de 5 años) y de la SRA. LUCÍA VARGAS SANDOVAL "
        "(80 años, acreedora preferente Asiento B-2 por USD 50.000,00) y auxilio técnico del Consorcio Legal («ELEUSIS ÍCONO» QR "
        "901A4BUK1U / «PANACEA ÍCONO» QR 7UX1K2IF0A)— bajo patrocinio del DR. JULIO CÉSAR SAAVEDRA GONZALES (RPA 5571820JCSG), dentro "
        f"del NUREJ {p['nurej']} ({p['causa']}) seguido por {p['demandante']}, ante {trat} en resumen ejecutivo exponemos y pedimos:"
    )

    secciones = [
        (
            "I. INDEFENSIÓN CON PRUEBA NUEVA DÍA CERO (05/08 Y 10/06/2026 — BOLETAS DE PRIMERA NOTIFICACIÓN A NIÑAS)",
            [
                "Aportamos prueba sobreviniente irrefutable (Art. 148.I CPC): las boletas de primera notificación recién practicadas el "
                "02/12/2026 en Bajo Tucsupaya a Yoselin Rosales Balcázar y a las menores Cloe A.R. y Alana G.R. (registradas en SIREJ el "
                "02/12 por usr. KEJQ0) acreditan judicialmente su habitabilidad legal consolidada desde el 05/08/2026 y activan el DÍA CERO "
                "(Art. 427.II CPC). Asimismo, el Dr. Ignacio Tapia fue notificado recién desde el 10/06/2026 pese al intento irregular por "
                "WhatsApp de esa fecha —prueba demoledora de indefensión— tras su reclusión en Penal San Roque (12/02 al 05/03/2026; "
                "incidentes de 25/02 y 05/03 en Sala 2ª). " + p["enfoque_instancia"],
            ],
        ),
        (
            "II. FUNDAMENTACIÓN LEGAL DE GRUPOS TUTELADOS CON PROTECCIÓN CONSTITUCIONAL REFORZADA",
            [
                "Concurren dos grupos de atención prioritaria constitucional cuya preeminencia bloquea cualquier despojo o ejecución: "
                "(a) NIÑEZ Y ADOLESCENCIA (Cloe A.R., 16 años, y Alana G.R., 5 años): Arts. 58, 59 y 60 CPE (interés superior de la niña), "
                "Arts. 12, 17, 188 y 193 Ley N° 548 (CNNA), Art. 427.II CPC, Cargo DNA Sucre N° 4301 y Defensoría del Pueblo Caso "
                "DP/SSP/19406/2026 (Ley N° 870); y (b) ADULTO MAYOR Y DISCAPACIDAD (Sra. Lucía Vargas Sandoval, 80 años, acreencia "
                "preferente Asiento B-2 por USD 50.000,00, mal rotulada como «DENUNCIANTE» en SIREJ): Arts. 67, 68, 70 y 71 CPE, Leyes N° 369 "
                "y N° 223, y Art. 427.III–IV CPC.",
            ],
        ),
        (
            "III. INCIDENTE DE SANEAMIENTO DE PERSONERÍA Y EXIGENCIA DE AUTO MOTIVADO SOBRE IMPERSONERÍA (SEPREC)",
            [
                "Por orden público mercantil (Art. 17.I Ley N° 025, Arts. 29, 31 y 33 C.Com., Ley N° 1398 SEPREC, Arts. 105, 106, 210 y 211 CPC, "
                "SCP 0450/2012 y SCP 2221/2012), exigimos AUTO MOTIVADO SOBRE IMPERSONERÍA como condición previa (sine qua non) para proseguir: "
                "(1) BANCO GANADERO S.A. (Cert. Específico SEPREC N° 1199780/2026, 50 págs., QR: 9W29XVMAN6): Pág. 40 prueba revocatoria expresa "
                "del Poder N° 365/2020 el 20/05/2025 (11 meses antes del remate); Pág. 49 prueba Matrícula 1028421024 caduca 42 días al demandar "
                "y 722 días continuos sin actualizar; Págs. 23 y 36 exigen firma conjunta «Y»; y (2) BANCO BISA S.A. (Cert. SEPREC 1199706/2026, "
                "QR: 6MN94L5MM5): baja de M. L. Pradel (17/04/2026), cero registros en 78 asientos para Bellido/Romay (Poder 29/2026) y Auto 1261 fs. 539.",
            ],
        ),
        (
            "IV. CORROBORACIÓN DE FIRMAS CORRECTAS EN COMPROBANTES SIREJ-WEB Y HABILITACIÓN EN PLATAFORMA",
            [
                f"Corroboramos expresamente la autenticidad y firmas correctas de todos los memoriales y comprobantes SIREJ-WEB ingresados "
                f"en plataforma (Cargos N° {p['cargos_sirej_web']}; Art. 78 Ley N° 164, Ley N° 1080 y Art. 148.III CPC), solicitando su "
                "verificación e incorporación íntegra al expediente y que se mantenga habilitado el acceso SIREJ-WEB del patrocinante "
                "Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG) y partes tuteladas.",
            ],
        ),
    ]

    if p["es_sala"]:
        petitorio = [
            "1. Admitir la prueba sobreviniente DÍA CERO (boletas de 1ª notificación a las niñas de 02/12/2026, habitabilidad desde 05/08, notificación Ignacio 10/06 e incidentes San Roque 25/02 y 05/03) y declarar NULIDAD DE OBRADOS por indefensión (Arts. 105–106 CPC).",
            "2. Dictar AUTO DE VISTA MOTIVADO SOBRE IMPERSONERÍA REGISTRAL SEPREC (Art. 17.I Ley 025, Arts. 210–211 CPC), exigiendo personería inscrita vigente como condición previa y anulando lo actuado con Poder 365/2020 revocado (incl. memorial 18610753).",
            "3. Garantizar tutela constitucional reforzada a las niñas menores (Ley 548) y a la Sra. Lucía Vargas Sandoval (Leyes 369 y 223), suspendiendo toda ejecución/desapoderamiento y corrigiendo rótulos SIREJ.",
            f"4. Tener por corroboradas las firmas correctas e incorporados los comprobantes SIREJ-WEB ({p['cargos_sirej_web']}), manteniendo habilitada la plataforma SIREJ-WEB.",
        ]
    else:
        petitorio = [
            "1. Tener presente la prueba sobreviniente DÍA CERO (boletas 1ª notificación a niñas 02/12/2026, habitabilidad 05/08, notif. Ignacio 10/06 y San Roque) y declarar probado el INCIDENTE DE NULIDAD POR INDEFENSIÓN (Arts. 105–106 y 427.II–IV CPC).",
            "2. Emitir AUTO INTERLOCUTORIO MOTIVADO SOBRE IMPERSONERÍA REGISTRAL SEPREC (Art. 17.I Ley 025, Arts. 210–211 CPC), exigiendo acreditación registral vigente como condición sine qua non y anulando actuaciones bajo Poder 365/2020 revocado.",
            "3. Aplicar tutela reforzada a las niñas menores (Arts. 58–60 CPE, Ley 548) y a la Sra. Lucía Vargas Sandoval (80 años, Asiento B-2, Leyes 369/223), suspendiendo toda ejecución o lanzamiento.",
            f"4. Corroborar firmas correctas e incorporar comprobantes SIREJ-WEB ({p['cargos_sirej_web']}), manteniendo habilitado SIREJ-WEB; en subsidio, REPOSICIÓN ATEMPORAL CON APELACIÓN ALTERNATIVA (Arts. 227, 253.II y 254 CPC).",
        ]

    otrosies = [
        (
            "Otrosí 1° (Prueba QR y Comprobantes):",
            "Se ratifican con plena fe QR (Art. 78 Ley 164): boletas de 1ª notificación 02/12/2026, SEPREC 1199780/2026 (QR: 9W29XVMAN6), "
            "SEPREC 1199706/2026 (QR: 6MN94L5MM5), Reporte ASFI CIC 1476065720, Penal CUD 101102012600430, Cargo DNA 4301, Defensoría "
            "DP/SSP/19406/2026 y comprobantes SIREJ-WEB citados."
        ),
        (
            "Otrosí 2° (Domicilio Telemático):",
            "Calle Colón N° 526, Of. 1 (Sucre); notificación telemática simultánea a WhatsApp +591 69674560 / +591 76123237, Ciudadanía Digital "
            "C.I. 1115682 y casillero electrónico SIREJ-React RPA 5571820JCSG."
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
    def cell(img_path: Path | None, l1: str, l2: str):
        items = []
        if con_firmas and img_path and img_path.exists():
            items.append(RLImage(str(img_path), width=3.8 * cm, height=1.35 * cm, kind="proportional"))
        else:
            items.append(Spacer(1, 1.35 * cm))
        items.append(Paragraph(f"<b>{l1}</b><br/>{l2}", st_sig))
        return items

    data = [[
        cell(SIG_TAPIA, "Dr. Ignacio Pastor Tapia Vargas", "C.I. 1115682 CH. · Por derecho propio<br/>y Coadyuvancia Grupos Tutelados"),
        cell(SIG_ABOG, "Dr. Julio César Saavedra Gonzales", "Abogado Patrocinante<br/>RPA N° 5571820JCSG · ICACH 4582"),
    ]]
    t = Table(data, colWidths=[7.5 * cm, 7.5 * cm])
    t.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "BOTTOM"),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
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
    story.append(Paragraph(f"NUREJ: {p['nurej']}  |  {p['causa']}", st_nurej_box))
    story.append(Paragraph(p["destinatario"], st_dest))
    story.append(Paragraph(c["suma"], st_suma))
    story.append(Paragraph(c["exordio"], st_p))

    for titulo, parrafos in c["secciones"]:
        story.append(Paragraph(titulo, st_h))
        for txt in parrafos:
            story.append(Paragraph(txt, st_p))

    story.append(Paragraph("V. PETITORIO CONCRETO", st_h))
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

    add_p(f"NUREJ: {p['nurej']} | {p['causa']}", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, after=4)
    add_p(p["destinatario"], bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, after=4)
    add_p(c["suma"], bold=True, after=5)
    add_p(c["exordio"], bold=False, after=5)

    for titulo, parrafos in c["secciones"]:
        add_p(titulo, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, after=3)
        for txt in parrafos:
            add_p(txt, bold=False, after=4)

    add_p("V. PETITORIO CONCRETO", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, after=3)
    for item in c["petitorio"]:
        add_p(item, bold=False, after=3.5)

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
        f"**NUREJ:** `{p['nurej']}` | **Causa:** {p['causa']} | **Demandante:** {p['demandante']}",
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
    lines.append("## V. PETITORIO CONCRETO")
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


def main():
    for d in (OUT_ROOT, OUT_FIRMADOS, OUT_AUTOGRAFOS, OUT_DOCX, OUT_TEXTOS, ROJA_DIR):
        d.mkdir(parents=True, exist_ok=True)

    resultados = []
    textos = []

    for p in PIEZAS:
        c = construir_texto(p)
        base_name = p["slug_file"]

        pdf_limpio = OUT_AUTOGRAFOS / f"{base_name}.pdf"
        pags = build_pdf(p, c, pdf_limpio, con_firmas=False)
        pdf_roja = ROJA_DIR / f"{base_name}.pdf"
        shutil.copy2(pdf_limpio, pdf_roja)

        pdf_firmado = OUT_FIRMADOS / f"{p['id']}_{base_name}_FIRMADO_SIREJ.pdf"
        build_pdf(p, c, pdf_firmado, con_firmas=True)

        docx_path = OUT_DOCX / f"{p['id']}_{base_name}.docx"
        build_docx(p, c, docx_path)

        md_path = OUT_TEXTOS / f"{p['id']}_{base_name}.md"
        textos.append(build_markdown(p, c, md_path))

        resultados.append({
            "id": p["id"],
            "nurej": p["nurej"],
            "destino": p["destino_corto"],
            "pags_arial13": pags,
            "pdf_carpeta_roja": str(pdf_roja),
            "pdf_firmado_sirej": str(pdf_firmado),
            "kb_firmado": round(pdf_firmado.stat().st_size / 1024, 1),
            "docx": str(docx_path),
            "md": str(md_path),
        })

    (OUT_ROOT / "00_CONSOLIDADO_3_INCIDENTES_CORTOS_GANADERO_03DIC2026.md").write_text(
        "\n\n---\n\n".join(textos), encoding="utf-8"
    )
    (OUT_ROOT / "00_METADATOS_3_INCIDENTES_GANADERO_03DIC2026.json").write_text(
        json.dumps(resultados, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    print(json.dumps(resultados, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
