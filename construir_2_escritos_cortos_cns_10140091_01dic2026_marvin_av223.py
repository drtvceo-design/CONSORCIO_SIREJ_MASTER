#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
construir_2_escritos_cortos_cns_10140091_01dic2026_marvin_av223.py

Genera los DOS (2) ESCRITOS CORTOS, SOBRIOS Y ANTI-MULTA (Arial 13 pt real, 3 páginas exactas, número inferior centrado, A4 B/N)
para el proceso coactivo social CNS NUREJ 10140091 (Causa N° 08/2023, Nota de Cargo N° 01/22), frente al
proveído/auto SIN NÚMERO de fecha 01 de diciembre de 2026 (encabezado incompleto «NUREJ: 10», «CAUSA: [en blanco]»,
notificado vía SIREJ-WEB el 02/12/2026 entre hrs. 16:55 y 17:01) que desconoce al Representante Legal vigente de
VASER LIPO CENTER S.R.L., Lic. Marvin Gilmar Medrano Chamoso (Poder N° 224/2026):

  1. JUZGADO 3° DEL TRABAJO DE SUCRE (NUREJ 10140091):
     - Dentro de 24 horas (Art. 226.III-IV CPC, vence hoy 03/12/2026 hrs. 16:55 con efecto suspensivo):
       Enmienda y Complementación de encabezado («NUREJ: 10» -> 10140091, Causa 08/2023) y numeración en Libro de Tomas de Razón.
     - Recurso de Reposición bajo Alternativa de Apelación (Arts. 253-254 CPC / Art. 252 CPT) — con reserva de Apelación Directa
       Art. 205 CPT si fuere calificado como Auto Interlocutorio — invocando el hecho nuevo posterior al Auto N° 251/2026 (01/10/2026):
       el AUTO DE VISTA N° 223/2026 de 27/11/2026 (Tomo XXXI fs. 133-136, Caso Marcela) que reconoce a Marvin Medrano y excluye al
       socio cuotista Dr. Ignacio Tapia (Art. 195 C.Com., SCP 0140/2019-S2), exigiendo efecto devolutivo/suspensivo (jamás diferido).
     - Verificación de firmas en comprobantes SIREJ-WEB (Cargos 18638372-18638393) y mantenimiento/habilitación SIREJ-WEB.

  2. SALA SOCIAL, ADMINISTRATIVA, CONTENCIOSA Y CONTENCIOSA ADMINISTRATIVA PRIMERA (NUREJ 10140091 — Alzada ya radicada 20/11/2026):
     - Incorporación formal en la alzada radicada del hecho nuevo vinculante de la propia Sala: Auto de Vista N° 223/2026 (27/11/2026)
       que supera el Auto N° 251/2026 (01/10/2026).
     - Conocimiento del proveído sin número de 01/12/2026 («NUREJ: 10») que vuelve a desconocer a Marvin Medrano estando pendiente la alzada.
     - Saneamiento oficioso en segunda instancia (Art. 17.I Ley 025, Art. 106.I CPC): reconocimiento directo de VASER LIPO CENTER S.R.L.
       vía Lic. Marvin Medrano, exclusión y no apremio del socio cuotista Dr. Ignacio Tapia, y verificación/habilitación SIREJ-WEB.

Tono: 100% técnico, respetuoso, conciso y libre de adjetivos (cumplimiento estricto del deber de buena fe y prevención de multas del Auto N° 34).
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
OUT_ROOT = BASE / "28_CNS_10140091_REPOSICION_ALZADA_01DIC2026_MARVIN_AV223"
OUT_FIRMADOS = OUT_ROOT / "01_PDF_A4_FIRMADOS_SIREJ_MENOR_2MB"
OUT_AUTOGRAFOS = OUT_ROOT / "02_PDF_A4_LIMPIOS_CARPETA_ROJA"
OUT_DOCX = OUT_ROOT / "03_WORD_DOCX_EDITABLES"
OUT_TEXTOS = OUT_ROOT / "04_TEXTOS_COMPLETOS_MD"

ANEXO_AV223_COMPACTO = BASE / "20_VICTORIA_AV223_SANEAMIENTO_6_LABORALES_02DIC2026/_tmp_build/anexo_compacto_av223_seprec_av131.pdf"
SIG_MARVIN = BASE / "16_DOSSIER_NULIDAD_CUADERNO_PARALELO_SARAH_LOAYZA_10169733_01DIC2026/04_FIRMAS_NITIDAS_SOCIETARIAS/sig_marvin_spotless.png"
SIG_TAPIA = BASE / "00_ANEXOS_QR/firmas_escaneadas/clean_tapia_firma_huella.png"
SIG_ABOG = BASE / "00_ANEXOS_QR/firmas_escaneadas/clean_abogado_saavedra_sello.png"

FONT_DIR = Path("/System/Library/Fonts/Supplemental")
pdfmetrics.registerFont(TTFont("Arial", str(FONT_DIR / "Arial.ttf")))
pdfmetrics.registerFont(TTFont("Arial-Bold", str(FONT_DIR / "Arial Bold.ttf")))
pdfmetrics.registerFont(TTFont("Arial-Italic", str(FONT_DIR / "Arial Italic.ttf")))
pdfmetrics.registerFont(TTFont("Arial-BoldItalic", str(FONT_DIR / "Arial Bold Italic.ttf")))
registerFontFamily("Arial", normal="Arial", bold="Arial-Bold", italic="Arial-Italic", boldItalic="Arial-BoldItalic")

st_nurej_box = ParagraphStyle("NB", fontName="Arial-Bold", fontSize=13.0, leading=16.2, alignment=TA_LEFT,
    backColor=colors.HexColor("#EFEFEF"), borderColor=colors.black, borderWidth=0.7, borderPadding=(4.5, 7, 4.5, 7), spaceAfter=5)
st_dest = ParagraphStyle("D", fontName="Arial-Bold", fontSize=13.0, leading=16.2, spaceAfter=4)
st_suma = ParagraphStyle("S", fontName="Arial-Bold", fontSize=13.0, leading=16.0, alignment=TA_JUSTIFY,
    backColor=colors.HexColor("#F4F4F4"), borderColor=colors.HexColor("#333333"), borderWidth=0.5, borderPadding=(4.5, 6.5, 4.5, 6.5), spaceBefore=2, spaceAfter=5)
st_h = ParagraphStyle("H", fontName="Arial-Bold", fontSize=13.0, leading=16.0, alignment=TA_LEFT,
    backColor=colors.HexColor("#EAEAEA"), borderPadding=(3, 6, 3, 6), spaceBefore=5, spaceAfter=3.5, keepWithNext=True)
st_p = ParagraphStyle("P", fontName="Arial", fontSize=13.0, leading=16.0, alignment=TA_JUSTIFY, spaceAfter=4)
st_bullet = ParagraphStyle("B", fontName="Arial", fontSize=13.0, leading=16.0, alignment=TA_JUSTIFY, leftIndent=14, firstLineIndent=-10, spaceAfter=3)
st_fecha = ParagraphStyle("F", fontName="Arial-Bold", fontSize=13.0, leading=16.0, alignment=TA_CENTER, spaceBefore=6, spaceAfter=6)
st_sig = ParagraphStyle("SG", fontName="Arial", fontSize=9.5, leading=11.8, alignment=TA_CENTER)

PIEZAS = [
    {
        "id": "01",
        "es_sala": False,
        "slug": "ENVIAR_AL_JUZGADO_3_DEL_TRABAJO_SUCRE__NUREJ_10140091__CNS_ENMIENDA_24H_REPOSICION_APELACION_01DIC2026_MARVIN_AV223_ARIAL13_A4",
        "destino_corto": "JUZGADO 3° DEL TRABAJO — SUCRE (CNS 08/2023)",
        "destinatario": "SEÑORA JUEZ DEL JUZGADO TERCERO DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL DE SUCRE",
        "causa": "Causa N° 08/2023 — Proceso Coactivo Social C.N.S. (Nota de Cargo N° 01/22)",
        "suma": (
            "SUMA: 1) EN PLAZO DE 24 HORAS (NOTIF. 02/12/2026 HRS. 16:55), SOLICITA ENMIENDA Y COMPLEMENTACIÓN CON EFECTO "
            "SUSPENSIVO (ART. 226.III–IV CPC) DEL PROVEÍDO SIN NÚMERO DE 01/12/2026 («NUREJ: 10»); "
            "2) INTERPONE RECURSO DE REPOSICIÓN BAJO ALTERNATIVA DE APELACIÓN (ARTS. 253–254 CPC; RESERVA ART. 205 CPT) POR "
            "DESCONOCIMIENTO DEL REPRESENTANTE LEGAL DE VASER LIPO CENTER S.R.L. (LIC. MARVIN MEDRANO); "
            "3) HECHO NUEVO POSTERIOR AL AUTO N° 251/2026: AUTO DE VISTA N° 223/2026 DE 27/11/2026 (NO APREMIO SOCIO CUOTISTA); "
            "4) VERIFICACIÓN DE FIRMAS SIREJ-WEB Y HABILITACIÓN EN PLATAFORMA.- OTROSÍES."
        ),
        "exordio": (
            "1. VASER LIPO CENTER S.R.L. (NIT/SEPREC N° 183728027), representada por su Gerente vigente inscrito en SEPREC, "
            "LIC. MARVIN GILMAR MEDRANO CHAMOSO (C.I. 12740296, Poder N° 224/2026 QR: F37moRvsfJC2, Cert. SEPREC N° 1176350/2026 "
            "QR: GX5X12Y891, Art. 120 in fine CPT); y 2. DR. IGNACIO PASTOR TAPIA VARGAS (C.I. 1115682 CH.), solo ad cautelam "
            "bajo reserva del velo societario (Art. 195 C.Com., SCP 0140/2019-S2, AV N° 131/2026 y AV N° 223/2026); patrocinados "
            "por el DR. JULIO CÉSAR SAAVEDRA GONZALES (RPA 5571820JCSG), dentro del NUREJ 10140091 (Causa N° 08/2023 — C.N.S.), "
            "con el mayor respeto y en estricto apego a la concreción y buena fe procesal, exponemos y pedimos:"
        ),
        "secciones": [
            (
                "I. ENMIENDA Y COMPLEMENTACIÓN EN 24 HORAS CON EFECTO SUSPENSIVO (ART. 226.III–IV CPC)",
                [
                    "Habiéndose practicado la notificación electrónica el 02/12/2026 entre hrs. 16:55 y 17:01 con el proveído/auto "
                    "de fecha 01 de diciembre de 2026 (actuados SIREJ 18629147/18629274), dentro del plazo legal de 24 horas "
                    "solicitamos respetuosamente enmendar dos omisiones formales objetivas: (a) completar el encabezado donde figura "
                    "«NUREJ: 10» y «CAUSA: [en blanco]» por «NUREJ: 10140091 — CAUSA: 08/2023»; y (b) consignar el número correlativo "
                    "del Libro de Tomas de Razón (Art. 94.I Ley N° 025), suspendiéndose el cómputo recursivo conforme al Art. 226.IV CPC.",
                ],
            ),
            (
                "II. REPOSICIÓN CON ALTERNATIVA DE APELACIÓN POR HECHO NUEVO: AUTO DE VISTA N° 223/2026 DE 27/11/2026",
                [
                    "Al amparo de los Arts. 253 y 254 CPC (remisión Art. 252 CPT — con reserva subsidiaria de apelación directa del "
                    "Art. 205 CPT si la determinación de 01/12/2026 fuere calificada como auto interlocutorio), solicitamos reponer "
                    "el desconocimiento del Lic. Marvin Gilmar Medrano Chamoso como representante legal de VASER LIPO CENTER S.R.L. "
                    "Con posterioridad al Auto N° 251/2026 (01/10/2026) —donde aún se aludía al ex-gerente Rolando Tapia—, la propia "
                    "Sala Social Primera dictó el Auto de Vista N° 223/2026 de 27/11/2026 (Tomo XXXI, fs. 133–136, NUREJ 10110331), "
                    "verificando el SEPREC 1176350/2026 y el Poder N° 224/2026, reconociendo expresamente a MARVIN GILMAR MEDRANO "
                    "CHAMOSO como representante vigente y excluyendo al socio cuotista Dr. Ignacio Pastor Tapia Vargas de toda "
                    "ejecución y apremio corporal (Art. 195 C.Com., SCP 0140/2019-S2). Asimismo, la propia C.N.S. registra el "
                    "Patronal N° 06-923-00056 a nombre de VASER LIPO CENTER S.R.L.",
                ],
            ),
            (
                "III. EFECTO DE ALZADA (ART. 260.I CPC), VERIFICACIÓN DE FIRMAS Y HABILITACIÓN SIREJ-WEB",
                [
                    "Excluir al único representante legal inscrito en el SEPREC impide la defensa de la persona jurídica (Art. 115.II CPE); "
                    "por ello, en caso de no reponerse, corresponde conceder la apelación alternativa en EFECTO DEVOLUTIVO INMEDIATO O "
                    "SUSPENSIVO (Art. 260.I CPC — nunca diferido) ante la Sala Social Primera (donde ya radica alzada desde el 20/11/2026). "
                    "Solicitamos también verificar firmas e incorporar los comprobantes SIREJ-WEB 18638372, 18638373, 18638390, 18638391, "
                    "18638392 y 18638393 (02–03/12/2026) y mantener habilitado el acceso SIREJ-WEB del patrocinio y de VASER LIPO CENTER S.R.L.",
                ],
            ),
        ],
        "petitorio": [
            "1. Tener por planteada en plazo de 24 horas la Enmienda y Complementación con efecto suspensivo (Art. 226.III–IV CPC), corrigiendo el encabezado («NUREJ: 10» a 10140091, Causa 08/2023) y consignando numeración oficial.",
            "2. REPONER el proveído/auto de 01/12/2026 en aplicación del hecho nuevo vinculante Auto de Vista N° 223/2026 (27/11/2026), reconociendo la personería de VASER LIPO CENTER S.R.L. vía Lic. Marvin Gilmar Medrano Chamoso (Poder 224/2026) y disponiendo el no apremio y exclusión del socio cuotista Dr. Ignacio Pastor Tapia Vargas.",
            "3. En caso de negativa, CONCEDER LA APELACIÓN ALTERNATIVA EN EFECTO DEVOLUTIVO INMEDIATO O SUSPENSIVO (Art. 260.I CPC — jamás diferido) ante la Sala Social Primera, remitiendo testimonio en 24 horas.",
            "4. Verificar firmas e incorporar los comprobantes SIREJ-WEB (18638372–18638393) y mantener habilitado o habilitar de inmediato el acceso SIREJ-WEB / SIREJ-React del Dr. Julio César Saavedra G. (RPA 5571820JCSG) y VASER LIPO CENTER S.R.L.",
        ],
    },
    {
        "id": "02",
        "es_sala": True,
        "slug": "ENVIAR_A_LA_SALA_SOCIAL_1RA_CHUQUISACA__NUREJ_10140091__CNS_HECHO_NUEVO_AV223_DESCONOCIMIENTO_MARVIN_01DIC2026_ARIAL13_A4",
        "destino_corto": "SALA SOCIAL 1ª — TDJ CHUQUISACA (CNS 08/2023)",
        "destinatario": "SEÑORES VOCALES DE LA SALA SOCIAL, ADMINISTRATIVA, CONTENCIOSA Y CONTENCIOSA ADMINISTRATIVA PRIMERA — TDJ CHUQUISACA",
        "causa": "Causa N° 08/2023 — Alzada Radicada el 20/11/2026 (fs. 484) contra Auto N° 34 (C.N.S. Nota de Cargo 01/22)",
        "suma": (
            "SUMA: 1) INCORPORA EN LA ALZADA RADICADA HECHO NUEVO VINCULANTE DE ESTA PROPIA SALA: AUTO DE VISTA N° 223/2026 "
            "DE 27/11/2026 (TOMO XXXI, FS. 133–136) QUE SUPERA EL AUTO N° 251/2026; "
            "2) PONE EN CONOCIMIENTO PROVEÍDO SIN NÚMERO DE 01/12/2026 («NUREJ: 10») DEL JUZGADO 3° QUE DESCONOCE AL "
            "REPRESENTANTE LEGAL LIC. MARVIN MEDRANO; "
            "3) SOLICITA SANEAMIENTO OFICIOSO EN ALZADA (ART. 17.I LEY 025), RECONOCIMIENTO DE VASER LIPO CENTER S.R.L., "
            "NO APREMIO SOCIO CUOTISTA Y VERIFICACIÓN / HABILITACIÓN SIREJ-WEB.- OTROSÍES."
        ),
        "exordio": (
            "1. VASER LIPO CENTER S.R.L. (NIT/SEPREC N° 183728027), representada por su Gerente vigente inscrito en SEPREC, "
            "LIC. MARVIN GILMAR MEDRANO CHAMOSO (C.I. 12740296, Poder N° 224/2026 QR: F37moRvsfJC2, Cert. SEPREC N° 1176350/2026 "
            "QR: GX5X12Y891, Art. 120 in fine CPT); y 2. DR. IGNACIO PASTOR TAPIA VARGAS (C.I. 1115682 CH.), solo ad cautelam "
            "bajo reserva del velo societario (Art. 195 C.Com., SCP 0140/2019-S2, AV N° 131/2026 y AV N° 223/2026); patrocinados "
            "por el DR. JULIO CÉSAR SAAVEDRA GONZALES (RPA 5571820JCSG), dentro de la alzada radicada el 20/11/2026 en el "
            "NUREJ 10140091 (Causa N° 08/2023 — C.N.S.), ante Sus Probidades respetuosamente exponemos y pedimos:"
        ),
        "secciones": [
            (
                "I. HECHO NUEVO VINCULANTE DE ESTA PROPIA SALA: AUTO DE VISTA N° 223/2026 DE 27/11/2026",
                [
                    "A fin de que sea valorado al resolver la alzada radicada en esta Sala (fs. 484, contra el Auto N° 34 de 13/11/2026), "
                    "incorporamos como hecho nuevo judicial sobreviniente (Arts. 128.III y 148.I CPC) el Auto de Vista N° 223/2026 de "
                    "27 de noviembre de 2026 emitido por esta misma Sala Social Primera (Tomo XXXI, fs. 133–136, NUREJ 10110331 — Caso "
                    "Marcela Vargas). Dicha resolución posterior supera el escenario fáctico del Auto N° 251/2026 (01/10/2026), pues "
                    "verifica los certificados SEPREC N° 1176350/2026 y Poder N° 224/2026, reconoce expresamente a MARVIN GILMAR MEDRANO "
                    "CHAMOSO como representante legal vigente de VASER LIPO CENTER S.R.L. y excluye de ejecución y apremio al socio "
                    "cuotista Dr. Ignacio Pastor Tapia Vargas (Art. 195 C.Com., SCP 0140/2019-S2).",
                ],
            ),
            (
                "II. DESCONOCIMIENTO REITERADO EN PROVEÍDO SIN NÚMERO DE 01/12/2026 («NUREJ: 10») Y MUTABILIDAD C.N.S.",
                [
                    "Estando radicada la alzada ante Sus Probidades, el Juzgado 3° del Trabajo dictó el proveído/auto sin número "
                    "de 01 de diciembre de 2026 (encabezado incompleto «NUREJ: 10», notificado vía SIREJ-WEB el 02/12/2026) "
                    "desconociendo nuevamente al Lic. Marvin Medrano —contra el cual ya se interpone en el día Enmienda 24h y Reposición "
                    "con Alternativa de Apelación—. Ello coincide con las contradicciones documentadas de la propia C.N.S. (Cargos "
                    "SIREJ-WEB 18638372, 18638373, 18638390 y 18638393), que alterna indebidamente entre persona natural y jurídica "
                    "(Patronal 06-923-00056 de VASER LIPO CENTER S.R.L.) ocultando el salto de 1.279 fojas.",
                ],
            ),
            (
                "III. SANEAMIENTO OFICIOSO EN ALZADA, VERIFICACIÓN DE FIRMAS Y HABILITACIÓN SIREJ-WEB",
                [
                    "Conforme al Art. 17.I de la Ley N° 025 y Art. 106.I del CPC, solicitamos a Sus Probidades ejercer saneamiento "
                    "directo al resolver esta alzada: (a) reconocer directamente en segunda instancia a VASER LIPO CENTER S.R.L. "
                    "vía Lic. Marvin Medrano (Poder 224/2026); (b) aplicar en espejo el Auto de Vista N° 223/2026 disponiendo la "
                    "exclusión y no apremio del socio cuotista Dr. Ignacio Tapia; y (c) verificar firmas e incorporar los comprobantes "
                    "SIREJ-WEB 18638372–18638393, manteniendo habilitado el acceso SIREJ-WEB en Sala y Juzgado de origen.",
                ],
            ),
        ],
        "petitorio": [
            "1. Tener por incorporado en la alzada radicada (fs. 484) el hecho nuevo vinculante Auto de Vista N° 223/2026 de 27/11/2026 (Tomo XXXI, fs. 133–136) y tener presente el proveído sin número de 01/12/2026 («NUREJ: 10») dictado en el Juzgado 3°.",
            "2. En ejercicio del saneamiento procesal de oficio (Art. 17.I Ley N° 025, Art. 106.I CPC), RECONOCER DIRECTAMENTE la personería de VASER LIPO CENTER S.R.L. mediante el Lic. Marvin Gilmar Medrano Chamoso (Poder 224/2026) y APLICAR EN ESPEJO EL AV N° 223/2026 excluyendo de ejecución, multa y apremio al socio cuotista Dr. Ignacio Pastor Tapia Vargas.",
            "3. Instruir al Juzgado 3° del Trabajo abstenerse de emitir mandamiento de apremio o medidas coactivas contra la persona natural del socio cuotista y corregir el registro de partes SIREJ.",
            "4. Verificar firmas e incorporar los comprobantes SIREJ-WEB 18638372, 18638373, 18638390, 18638391, 18638392 y 18638393, disponiendo mantener habilitado o habilitar de inmediato el acceso SIREJ-WEB / SIREJ-React del patrocinio y de VASER LIPO CENTER S.R.L.",
        ],
    },
]

OTROSIES = [
    ("Otrosí 1° (Prueba QR y Domicilio Telemático):",
     "Se adjunta y ratifica con fe QR (Art. 78 Ley 164): Auto de Vista N° 223/2026 (27/11/2026, Tomo XXXI fs. 133–136), Auto de Vista Firme "
     "N° 131/2026 (02/09/2026), Cert. SEPREC 1176350/2026 (QR: GX5X12Y891) y Poder 224/2026 (QR: F37moRvsfJC2). Domicilio: Calle Colón N° 526, "
     "Of. 1 (Sucre); WhatsApp +591 69674560 / +591 76123237; Ciudadanía Digital C.I. 1115682; SIREJ-React RPA 5571820JCSG."),
    ("Otrosí 2° (Reserva de Libertad Personal):",
     "Se deja expresa reserva de Acción de Libertad preventiva inmediata (Art. 125 CPE) ante cualquier orden de apremio contra el socio cuotista."),
]


def make_decorators(destino_corto: str):
    def on_p1(canvas, doc):
        canvas.saveState(); canvas.setStrokeColor(colors.HexColor("#555555")); canvas.setLineWidth(0.5)
        canvas.line(3.0 * cm, 2.35 * cm, W - 3.0 * cm, 2.35 * cm)
        canvas.setFont("Arial", 10.5); canvas.setFillColor(colors.black)
        canvas.drawCentredString(W / 2.0, 1.80 * cm, str(canvas.getPageNumber())); canvas.restoreState()

    def on_p2(canvas, doc):
        canvas.saveState(); y_c = H - 4.05 * cm
        canvas.setFont("Arial-Bold", 9.0); canvas.setFillColor(colors.HexColor("#222222"))
        canvas.drawString(3.0 * cm, y_c, f"NUREJ: 10140091  |  {destino_corto}")
        canvas.setStrokeColor(colors.HexColor("#666666")); canvas.setLineWidth(0.5)
        canvas.line(3.0 * cm, y_c - 0.14 * cm, W - 3.0 * cm, y_c - 0.14 * cm)
        canvas.line(3.0 * cm, 2.35 * cm, W - 3.0 * cm, 2.35 * cm)
        canvas.setFont("Arial", 10.5); canvas.setFillColor(colors.black)
        canvas.drawCentredString(W / 2.0, 1.80 * cm, str(canvas.getPageNumber())); canvas.restoreState()

    return on_p1, on_p2


def sig_table(con_firmas: bool):
    def cell(img, l1, l2):
        items = [RLImage(str(img), width=3.5 * cm, height=1.35 * cm, kind="proportional")] if (con_firmas and img.exists()) else [Spacer(1, 1.35 * cm)]
        items.append(Paragraph(f"<b>{l1}</b><br/>{l2}", st_sig))
        return items
    t = Table([[
        cell(SIG_MARVIN, "Lic. Marvin G. Medrano Ch.", "Rep. Legal VASER LIPO CENTER S.R.L.<br/>Poder 224/2026 · SEPREC 183728027"),
        cell(SIG_TAPIA, "Dr. Ignacio P. Tapia Vargas", "Socio Cuotista (Ad Cautelam)<br/>Reserva Art. 195 C.Com. · C.I. 1115682"),
        cell(SIG_ABOG, "Dr. Julio César Saavedra G.", "Abogado Patrocinante<br/>RPA N° 5571820JCSG · ICACH 4582"),
    ]], colWidths=[5.0 * cm, 5.0 * cm, 5.0 * cm])
    t.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "BOTTOM"), ("ALIGN", (0, 0), (-1, -1), "CENTER")]))
    return t


def build_pdf(p: dict, out_pdf: Path, con_firmas: bool) -> list[int]:
    doc = BaseDocTemplate(str(out_pdf), pagesize=A4)
    f1 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 8.0 * cm, leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0, id="f1")
    f2 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 7.6 * cm, leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0, id="f2")
    fn1, fn2 = make_decorators(p["destino_corto"])
    doc.addPageTemplates([PageTemplate(id="First", frames=[f1], onPage=fn1), PageTemplate(id="Later", frames=[f2], onPage=fn2)])
    story = [NextPageTemplate("Later")]
    story.append(Paragraph(f"NUREJ: 10140091  |  {p['causa']}", st_nurej_box))
    story.append(Paragraph(p["destinatario"], st_dest))
    story.append(Paragraph(p["suma"], st_suma))
    story.append(Paragraph(p["exordio"], st_p))
    for tit, pars in p["secciones"]:
        story.append(Paragraph(tit, st_h))
        for tx in pars: story.append(Paragraph(tx, st_p))
    story.append(Paragraph("IV. PETITORIO CONCRETO", st_h))
    for it in p["petitorio"]: story.append(Paragraph(it, st_bullet))
    for ot, tx in OTROSIES: story.append(Paragraph(f"<b>{ot}</b> {tx}", st_p))
    story.append(KeepTogether([Paragraph("Será justicia. — Sucre, 03 de diciembre de 2026.", st_fecha), sig_table(con_firmas)]))
    doc.build(story)
    return [len(pg.extract_text().strip()) for pg in PdfReader(str(out_pdf)).pages]


def merge_av223(firmado_pdf: Path, out_sirej: Path) -> tuple[int, float]:
    w = PdfWriter()
    for pg in PdfReader(str(firmado_pdf)).pages: w.add_page(pg)
    if ANEXO_AV223_COMPACTO.exists():
        for pg in PdfReader(str(ANEXO_AV223_COMPACTO)).pages: w.add_page(pg)
    with open(out_sirej, "wb") as f: w.write(f)
    return len(PdfReader(str(out_sirej)).pages), round(out_sirej.stat().st_size / (1024 * 1024), 2)


def main():
    for d in (OUT_ROOT, OUT_FIRMADOS, OUT_AUTOGRAFOS, OUT_DOCX, OUT_TEXTOS, ROJA_DIR):
        d.mkdir(parents=True, exist_ok=True)
    res = []
    mds = []
    for p in PIEZAS:
        pdf_limpio = OUT_AUTOGRAFOS / f"{p['slug']}.pdf"
        pdf_roja = ROJA_DIR / f"{p['slug']}.pdf"
        pdf_firm_corto = OUT_FIRMADOS / f"{p['id']}_{p['slug']}_FIRMADO_CORTO.pdf"
        pdf_sirej = OUT_FIRMADOS / f"{p['id']}_{p['slug']}_FIRMADO_CON_AV223_SIREJ.pdf"
        docx_path = OUT_DOCX / f"{p['id']}_{p['slug']}.docx"
        md_path = OUT_TEXTOS / f"{p['id']}_{p['slug']}.md"

        chars = build_pdf(p, pdf_limpio, False)
        shutil.copy2(pdf_limpio, pdf_roja)
        build_pdf(p, pdf_firm_corto, True)
        pags_sirej, mb_sirej = merge_av223(pdf_firm_corto, pdf_sirej)

        doc = Document()
        for sec in doc.sections:
            sec.page_width = Cm(21.0); sec.page_height = Cm(29.7)
            sec.top_margin = Cm(5.0); sec.bottom_margin = Cm(3.0); sec.left_margin = Cm(3.0); sec.right_margin = Cm(3.0)
        def ap(txt, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY, after=4):
            pr = doc.add_paragraph(); pr.alignment = align; pr.paragraph_format.space_after = Pt(after)
            r = pr.add_run(txt); r.bold = bold; r.font.name = "Arial"; r.font.size = Pt(13); r.font.color.rgb = RGBColor(0,0,0)
        ap(f"NUREJ: 10140091 | {p['causa']}", True, WD_ALIGN_PARAGRAPH.LEFT)
        ap(p["destinatario"], True, WD_ALIGN_PARAGRAPH.LEFT)
        ap(p["suma"], True); ap(p["exordio"])
        for tit, pars in p["secciones"]:
            ap(tit, True, WD_ALIGN_PARAGRAPH.LEFT)
            for tx in pars: ap(tx)
        ap("IV. PETITORIO CONCRETO", True, WD_ALIGN_PARAGRAPH.LEFT)
        for it in p["petitorio"]: ap(it)
        for ot, tx in OTROSIES: ap(f"{ot} {tx}")
        ap("Será justicia. — Sucre, 03 de diciembre de 2026.", True, WD_ALIGN_PARAGRAPH.CENTER, 22)
        doc.save(str(docx_path))

        lines = [f"# {p['destinatario']}", f"**NUREJ:** `10140091` | {p['causa']}", "", f"**{p['suma']}**", "", p["exordio"], ""]
        for tit, pars in p["secciones"]:
            lines.append(f"## {tit}")
            for tx in pars: lines.extend([tx, ""])
        lines.append("## IV. PETITORIO CONCRETO")
        for it in p["petitorio"]: lines.append(f"- {it}")
        lines.append("")
        for ot, tx in OTROSIES: lines.extend([f"**{ot}** {tx}", ""])
        lines.append("**Será justicia. — Sucre, 03 de diciembre de 2026.**")
        md_txt = "\n".join(lines)
        md_path.write_text(md_txt, encoding="utf-8")
        mds.append(md_txt)

        res.append({
            "id": p["id"],
            "destino": p["destino_corto"],
            "pags_arial13": len(chars),
            "chars": chars,
            "pdf_roja": str(pdf_roja),
            "pdf_firmado_corto": str(pdf_firm_corto),
            "pdf_firmado_sirej_av223": str(pdf_sirej),
            "pags_sirej": pags_sirej,
            "mb_sirej": mb_sirej,
            "docx": str(docx_path),
            "md": str(md_path),
        })

    (OUT_ROOT / "00_CONSOLIDADO_CNS_10140091_01DIC2026_MARVIN_AV223.md").write_text("\n\n---\n\n".join(mds), encoding="utf-8")
    (OUT_ROOT / "00_METADATOS_CNS_10140091_01DIC2026.json").write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
