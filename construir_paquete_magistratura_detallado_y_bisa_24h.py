#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
construir_paquete_magistratura_detallado_y_bisa_24h.py
Genera:
  1. DENUNCIA DISCIPLINARIA AUTÓNOMA Y DETALLADA CONTRA LA DRA. M. BETTY NOGALES BOHÓRQUEZ
     - CERO mención del NUREJ civil en encabezado, Suma, títulos, Petitorio, separadores ni nombre de archivo
       (referencia discreta escondida en texto corrido para que Plataforma Sucre asigne NUEVO NUREJ DISCIPLINARIO).
     - Relato forense exhaustivo, detallado e ilustrado con láminas B/N de fs. 3608 anverso/vuelta, fs. 3611 (hora en blanco),
       Auto de Vista 131/2026 (fs. 329: reclusión en San Roque del 12/02 al 05/03/2026) y Págs. 40, 45 y 49 del SEPREC QR 9W29XVMAN6.
     - Tipificación rigurosa y textual verificada en la Ley N° 025 (Art. 187 num. 5 como falta grave principal + conexidad
       funcional sobre el mismo acto con Art. 186 nums. 6, 7 y 8, Art. 3 num. 3 Imparcialidad, Art. 124 Fuerza Mayor y Art. 188.II Remisión MP).
  2. MEMORIAL URGENTE DE 24 HORAS (ART. 226.I, III Y IV CPC) ANTE LA SALA CIVIL Y COMERCIAL SEGUNDA — BANCO BISA S.A. (NUREJ 10137920)
     - Explicación, Complementación y Enmienda del Auto de Vista S.C.C. II N° 674/2.026 de 26/11/2026 (para presentar el viernes 27/11/2026 a hrs. 08:30 a. m.).
     - Formato 100 % llano clásico A4 B/N en Carpeta Roja (versión limpia para firma en papel + versión firmada reservada SIN SUBIR).
  3. MEMORIAL DE EJECUCIÓN INMEDIATA DE LOS PUNTOS 2 Y 3 DEL AUTO SIMPLE N° 1261 ANTE EL JUZGADO 14° CIVIL — BANCO BISA S.A. (NUREJ 10137920)
     - Impersonería probada con Certificado SEPREC N° 1199706/2026 (QR: 6MN94L5MM5), rechazo definitivo de liquidación (Art. 151.II CPC)
       y acumulación suspensiva del Juzgado 11° (NUREJ 10137921, Art. 346.II–IV CPC). Formato 100 % llano clásico A4 B/N en Carpeta Roja.
"""

import io
import shutil
from pathlib import Path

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
    KeepTogether,
    PageTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
)

from construir_3_paquetes_virtuales_firmados import (
    ART_DIR,
    SIG_ABOG_RAW,
    SIG_TAPIA_RAW,
    append_pdf_smart,
    make_pair_plate,
    make_rl_image_fit,
    make_separator_page_bytes,
    make_transparent_signature_png,
    render_pdf_page_img,
)

W, H = A4
BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
OUT_MAG = BASE / "07_PAQUETES_MAGISTRATURA_ORDENADOS_26_NOV_2026"
ROJA_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
ROJA_REV = ROJA_DIR / "01_LISTOS_REVISION_ENVIO_VIRTUAL_26_NOV_2026"

GAN = Path("/Users/kuchimac/Mi unidad/00_DOSSIER_QR_SALA_CIVIL_SEGUNDA_BANCO_GANADERO_NUREJ_10147359")
P_AUTO1126 = GAN / "06_AUTO_SIMPLE_1126_26_FS_3608_3611_Y_SELLO_HORA_EN_BLANCO_9_PAGS.pdf"
P_SEPREC = GAN / "01_CERTIFICADO_ESPECIFICO_SEPREC_1199780_2026_QR_9W29XVMAN6_50_PAGS.pdf"
P_LEGAJO = GAN / "05_LEGAJO_CARGOS_SIREJ_OFICIALES_NUREJ_10147359_AL_21_NOV_2026_14_PAGS.pdf"
P_AV131 = Path(
    "/Users/kuchimac/Desktop/casos actualizados al 20 de noviembre/GRENNY BOLLIN VIRUEZ /"
    "12_PRUEBAS_Y_MEMORIALES_LISTOS_IMPRIMIR_PDF_Y_WORD_POR_PROCESO_MAGISTRATURA/"
    "PROCESO_02A_CNS_CARCEL_COACCION_Y_AV_131_2026_NUREJ_10140091/"
    "PRUEBA_01_ESTRELLA_Auto_de_Vista_Firme_131_2026_02_Sep_2026_Coaccion_Carcel_y_Art195_fs_327_329vta.pdf"
)
P_ACTUADOS = BASE / "06_BOVEDA_CAPTURAS_CONGELADAS_26_NOV_2026/01_CIVIL_BANCARIO/10147359_Ganadero_J7/03_10147359_ACTUADOS_COMPLETOS.pdf"
P_RECHAZO = Path(
    "/Users/kuchimac/Desktop/casos actualizados al 20 de noviembre/banco ganadero 23 noviembre/"
    "banco ganadero nuevo al mes de nopviembre 10/magistratura rechaza .pdf"
)

# Estilos Formato Llano Clásico A4 (Despacho Sucre: cuerpo 13 pt, Destinatario/SUMA 14 pt, Títulos 14.5 pt, NUREJ 15.5 pt)
st_nurej = ParagraphStyle("N", fontName="Helvetica-Bold", fontSize=15.5, leading=19.5, spaceAfter=6)
st_dest = ParagraphStyle("D", fontName="Helvetica-Bold", fontSize=13.8, leading=17.4, spaceAfter=7)
st_meta = ParagraphStyle("M", fontName="Helvetica", fontSize=12.4, leading=15.8, spaceAfter=3)
st_suma = ParagraphStyle("S", fontName="Helvetica-Bold", fontSize=13.2, leading=16.8, alignment=TA_JUSTIFY, spaceAfter=8)
st_h = ParagraphStyle("H", fontName="Helvetica-Bold", fontSize=13.8, leading=17.2, spaceBefore=9, spaceAfter=2, alignment=TA_LEFT)
st_b = ParagraphStyle("B", fontName="Helvetica", fontSize=12.8, leading=16.8, alignment=TA_JUSTIFY, spaceAfter=6)
st_q = ParagraphStyle("Q", parent=st_b, leftIndent=0.9 * cm, rightIndent=0.5 * cm, fontName="Helvetica-Oblique", fontSize=12.2, leading=15.8)
st_cap = ParagraphStyle("C", fontName="Helvetica-Bold", fontSize=9.3, leading=12.0, alignment=TA_CENTER)
st_sig = ParagraphStyle("G", fontName="Helvetica-Bold", fontSize=10.2, leading=13.0, alignment=TA_CENTER)


def titulo(txt: str) -> list:
    return [
        KeepTogether([
            Paragraph(txt, st_h),
            HRFlowable(width="100%", thickness=0.5, color=colors.black, spaceAfter=5),
        ])
    ]


def on_page_llano_a4(c, d):
    c.saveState()
    c.setLineWidth(0.5)
    c.line(3.0 * cm, 2.3 * cm, W - 3.0 * cm, 2.3 * cm)
    c.setFont("Helvetica", 10.5)
    c.drawCentredString(W / 2.0, 1.7 * cm, str(d.page))
    if d.page > 1:
        c.line(3.0 * cm, H - 4.5 * cm, W - 3.0 * cm, H - 4.5 * cm)
    c.restoreState()


def build_a4_pdf_bytes(flowables: list, doc_title: str) -> bytes:
    buf = io.BytesIO()
    doc = BaseDocTemplate(buf, pagesize=A4, title=doc_title)
    f1 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 5.0 * cm - 3.0 * cm, id="f1", leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
    f2 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 4.6 * cm - 3.0 * cm, id="f2", leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
    doc.addPageTemplates([
        PageTemplate(id="P1", frames=[f1], onPage=on_page_llano_a4, autoNextPageTemplate="P2"),
        PageTemplate(id="P2", frames=[f2], onPage=on_page_llano_a4),
    ])
    doc.build(flowables)
    return buf.getvalue()


def bloque_firmas(sig_tapia: Path | None, sig_abog: Path | None, rol_tapia: str = "DENUNCIANTE") -> KeepTogether:
    if sig_tapia and sig_abog:
        top_row = [make_rl_image_fit(sig_tapia, 5.1 * cm, 2.5 * cm), make_rl_image_fit(sig_abog, 5.3 * cm, 2.5 * cm)]
    else:
        top_row = [Spacer(5.1 * cm, 2.4 * cm), Spacer(5.3 * cm, 2.4 * cm)]
    t = Table(
        [
            top_row,
            [
                Paragraph(f"DR. IGNACIO PASTOR TAPIA VARGAS<br/>C.I. N° 1115682 CH. — Mat. Prof. N° T-677<br/>{rol_tapia}", st_sig),
                Paragraph("DR. JULIO CÉSAR SAAVEDRA GONZALES<br/>ABOGADO PATROCINANTE<br/>Matrícula RPA N° 5571820JCSG — ICACH N° 4582", st_sig),
            ],
        ],
        colWidths=[7.4 * cm, 7.4 * cm],
    )
    t.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, 0), "BOTTOM"),
        ("LINEABOVE", (0, 1), (0, 1), 0.6, colors.black),
        ("LINEABOVE", (1, 1), (1, 1), 0.6, colors.black),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 1), (-1, 1), 4),
    ]))
    return KeepTogether([t])


# ==============================================================================
# 1. DENUNCIA DISCIPLINARIA NUEVA Y DETALLADA CONTRA DRA. BETTY NOGALES (NUREJ OCULTO)
# ==============================================================================
def crop_top_photo_only(img_path: Path, out_path: Path, keep_ratio_h: float = 0.72) -> Path:
    from PIL import Image
    with Image.open(img_path) as im:
        im_g = im.convert("L")
        w_px, h_px = im_g.size
        cropped = im_g.crop((int(w_px * 0.06), int(h_px * 0.03), int(w_px * 0.94), int(h_px * keep_ratio_h)))
        cropped.save(out_path, format="JPEG", quality=85, optimize=True)
    return out_path


def make_clean_pair_nobox(img1: Path, cap1: str, img2: Path, cap2: str, max_w_cm: float = 7.0, max_h_cm: float = 7.2) -> KeepTogether:
    t = Table(
        [
            [make_rl_image_fit(img1, max_w_cm * cm, max_h_cm * cm), make_rl_image_fit(img2, max_w_cm * cm, max_h_cm * cm)],
            [Paragraph(cap1, st_cap), Paragraph(cap2, st_cap)],
        ],
        colWidths=[7.4 * cm, 7.4 * cm],
    )
    t.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, 0), "BOTTOM"),
        ("VALIGN", (0, 1), (-1, 1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 1), (-1, 1), 3),
        ("BOTTOMPADDING", (0, 1), (-1, 1), 2),
    ]))
    return KeepTogether([t])


def build_clean_auto1126_7carillas_pdf(tmp: Path) -> Path:
    """Construye el Anexo 01 con las 7 fotografías puras de fs. 3608 a 3611 (sin carátula ni pie con NUREJ civil)."""
    titulos_carillas = [
        "CARILLA 1 DE 7 — FOJA 3608 ANVERSO (AUTO SIMPLE N° 1126/26 DE 10/11/2026: PUNTOS «AL 1.1» Y «AL II»)",
        "CARILLA 2 DE 7 — FOJA 3608 VUELTA (AUTO SIMPLE N° 1126/26: NUMERAL 2 — OPINIÓN ANTICIPADA SOBRE FS. 306)",
        "CARILLA 3 DE 7 — FOJA 3609 ANVERSO (AUTO SIMPLE N° 1126/26 DE 10/11/2026)",
        "CARILLA 4 DE 7 — FOJA 3609 VUELTA (AUTO SIMPLE N° 1126/26 DE 10/11/2026)",
        "CARILLA 5 DE 7 — FOJA 3610 ANVERSO (AUTO SIMPLE N° 1126/26 DE 10/11/2026)",
        "CARILLA 6 DE 7 — FOJA 3610 VUELTA (AUTO SIMPLE N° 1126/26 DE 10/11/2026)",
        "CARILLA 7 DE 7 — FOJA 3611 ANVERSO (CIERRE FIRMADO POR LA JUEZA Y DEVOLUCIÓN CON HORA EN BLANCO)",
    ]
    flow = []
    for idx, label in enumerate(titulos_carillas, start=3):
        raw = render_pdf_page_img(P_AUTO1126, idx, tmp / f"auto1126_raw_{idx}.jpg", scale=1.7, as_jpeg=True, quality=85)
        clean = crop_top_photo_only(raw, tmp / f"auto1126_clean_{idx}.jpg", keep_ratio_h=0.72)
        flow.append(KeepTogether([
            Paragraph(label, st_cap),
            Spacer(1, 6),
            make_rl_image_fit(clean, 14.5 * cm, 19.2 * cm),
        ]))
    out_p = tmp / "anexo01_auto1126_7carillas_limpio.pdf"
    out_p.write_bytes(build_a4_pdf_bytes(flow, "ANEXO 01 AUTO SIMPLE 1126/26 FOJAS 3608 A 3611"))
    return out_p


def build_denuncia_betty_detallada(tmp: Path, sig_t: Path, sig_a: Path):
    # Renderizar láminas probatorias en escala de grises nítida (recortando pies antiguos con NUREJ)
    raw_3608_anv = render_pdf_page_img(P_AUTO1126, 3, tmp / "raw_3608_anv.jpg", scale=1.7, as_jpeg=True, quality=85)
    raw_3608_vta = render_pdf_page_img(P_AUTO1126, 4, tmp / "raw_3608_vta.jpg", scale=1.7, as_jpeg=True, quality=85)
    raw_3611_h   = render_pdf_page_img(P_AUTO1126, 9, tmp / "raw_3611_hora.jpg", scale=1.7, as_jpeg=True, quality=85)
    im_3608_anv = crop_top_photo_only(raw_3608_anv, tmp / "lam_3608_anv.jpg", keep_ratio_h=0.72)
    im_3608_vta = crop_top_photo_only(raw_3608_vta, tmp / "lam_3608_vta.jpg", keep_ratio_h=0.72)
    im_3611_h   = crop_top_photo_only(raw_3611_h, tmp / "lam_3611_hora.jpg", keep_ratio_h=0.72)
    im_av131_p5 = render_pdf_page_img(P_AV131, 5, tmp / "lam_av131_fs329.jpg", scale=1.65, as_jpeg=True, quality=82)
    im_sep_p40  = render_pdf_page_img(P_SEPREC, 40, tmp / "lam_sep_p40.jpg", scale=1.65, as_jpeg=True, quality=82)
    im_sep_p49  = render_pdf_page_img(P_SEPREC, 49, tmp / "lam_sep_p49.jpg", scale=1.65, as_jpeg=True, quality=82)

    def make_story(con_firmas: bool) -> list:
        s = [
            HRFlowable(width="100%", thickness=0.9, color=colors.black, spaceAfter=6),
            Paragraph("DEMANDA DISCIPLINARIA NUEVA (REPARTO A JUZGADO DISCIPLINARIO DE TURNO)", st_nurej),
            Paragraph(
                "SEÑOR(A) JUEZ(A) DISCIPLINARIO(A) DE TURNO DEL DISTRITO JUDICIAL DE CHUQUISACA "
                "— CONSEJO DE LA MAGISTRATURA.-",
                st_dest,
            ),
            Paragraph(
                "SUMA: INTERPONE DENUNCIA DISCIPLINARIA AUTÓNOMA E INDIVIDUAL (INTUITU PERSONAE, POR SÍ SOLO Y POR DERECHO PROPIO — "
                "ART. 195.I LEY N° 025 Y ART. 43 ACUERDO N° 020/2018) CONTRA LA DRA. M. BETTY NOGALES BOHÓRQUEZ, JUEZA TITULAR DEL "
                "JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 7 DE LA CAPITAL, POR LA COMISIÓN DE LA FALTA GRAVE TIPIFICADA EN EL ARTÍCULO 187 "
                "NUMERAL 5 DE LA LEY N° 025 (EMITIR OPINIÓN ANTICIPADA SOBRE ASUNTO LLAMADO A DECIDIR DENTRO DEL MISMO AUTO SIMPLE "
                "N° 1126/26 DE 10 DE NOVIEMBRE DE 2026) Y DE LAS FALTAS LEVES DE LOS NUMERALES 6 Y 7 DEL ARTÍCULO 186 DE LA LEY N° 025 "
                "(CONSTANCIA DE DEVOLUCIÓN CON HORA EN BLANCO EN FOJA 3611), BAJO AMPARO DEL PRINCIPIO DE INFORMALISMO (ART. 7.VII "
                "ACUERDO N° 020/2018 Y ART. 4.L LEY N° 2341), PRUEBA TRASLADADA Y VALIDACIÓN QR (ART. 78.I LEY N° 164), CON PREVISIÓN "
                "DE OFICIO DEL ARTÍCULO 188 PARÁGRAFO II DE LA LEY N° 025.— OTROSÍES.",
                st_suma,
            ),
            HRFlowable(width="100%", thickness=0.5, color=colors.black, spaceAfter=8),
            Paragraph(
                "<b>IGNACIO PASTOR TAPIA VARGAS</b>, mayor de edad, hábil por derecho, con Cédula de Identidad N° 1115682 CH. "
                "(vinculada a Ciudadanía Digital conforme a la Ley N° 1080), Médico Cirujano Plástico con Matrícula Profesional N° T-677, "
                "compareciendo <b>POR SÍ SOLO Y POR DERECHO PROPIO</b> (Art. 195.I de la Ley N° 025 y Art. 43 del Reglamento de Procesos "
                "Disciplinarios — Acuerdo N° 020/2018), con <b>domicilio real</b> en Condominio Bancario, Lote A-4, Casa N° 103, Zona Bajo "
                "Tucsupaya de Sucre, y <b>domicilio procesal físico</b> en Calle Colón N° 526, Planta Baja, Oficina N° 1, Zona Central de "
                "esta ciudad de Sucre (Art. 44.I nums. 1 al 3 del Acuerdo N° 020/2018), asistido por el abogado patrocinante "
                "<b>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG — Registro ICACH N° 4582)</b>, al amparo de los "
                "Artículos 24, 115 Parágrafos I y II y 180 Parágrafo I de la Constitución Política del Estado, Artículos 184 Parágrafos "
                "I y III, 186 numerales 6 y 7, 187 numeral 5, 188 Parágrafo II y 195 Parágrafos I y II de la Ley N° 025 y Artículo 7 "
                "Parágrafos VII y VIII del Acuerdo N° 020/2018, ante Su Autoridad con respeto interpongo <b>DENUNCIA DISCIPLINARIA NUEVA Y AUTÓNOMA</b>:",
                st_b,
            ),
        ]

        s += titulo("I. INDIVIDUALIZACIÓN UNIPERSONAL DE LA AUTORIDAD DENUNCIADA Y SALVAGUARDA DE LA JURISDICCIÓN ORDINARIA")
        s += [
            Paragraph(
                "<b>1. Individualización estricta (Art. 184.I y Art. 195.II de la Ley N° 025):</b> La presente acción disciplinaria se "
                "dirige de manera exclusiva, personalísima e independiente (<i>intuitu personae</i>) contra la servidora judicial "
                "<b>Dra. M. Betty Nogales Bohórquez</b>, mayor de edad, hábil por derecho, en su condición de <b>Jueza Titular del Juzgado "
                "Público Civil y Comercial N° 7 de la Capital (Sucre)</b>, con domicilio laboral conocido en el Edificio Anexo del Tribunal "
                "Departamental de Justicia de Chuquisaca (Calle Dalence esquina Nicolás Ortiz de esta ciudad), como autora directa y "
                "suscriptora del <b>Auto Simple N° 1126/26 de fecha 10 de noviembre de 2026</b> (cursante de fojas 3608 a 3611 del "
                "Expediente Interno N° 90/2023 de dicho despacho, registrado en el Libro de Tomas de Razón a Folios 1226 a 1232). "
                "No se acumula ni incluye en esta demanda a ningún funcionario subalterno.",
                st_b,
            ),
            Paragraph(
                "<b>2. Respeto absoluto a la independencia jurisdiccional y prueba preconstituida de activación previa de la vía civil "
                "(SCP 1840/2013 y SCP 0475/2025-S4):</b> Dejo expresa e inequívoca constancia de que <b>no se solicita a esta Autoridad "
                "Disciplinaria anular obrados civiles, revocar resoluciones ni revisar criterios interpretativos de fondo</b>. Las "
                "impugnaciones intraprocesales ya fueron promovidas y se sustancian por cuerda propia ante la jurisdicción civil ordinaria "
                "(tanto mediante el incidente autónomo de orden público sobre registro mercantil recepcionado el 10 de noviembre de 2026 "
                "como mediante el recurso e incidentes recepcionados el 16 de noviembre de 2026, cuyos timbres oficiales de recepción "
                "se adjuntan como prueba preconstituida). En sede disciplinaria se somete a juzgamiento única y exclusivamente la "
                "<b>conducta funcional objetiva de prejuzgamiento y opinión anticipada</b> consumada el <b>10 de noviembre de 2026</b> "
                "dentro de un mismo auto firmado por la autoridad denunciada.",
                st_b,
            ),
        ]

        s += titulo("II. RELACIÓN PRECISA, CIRCUNSTANCIADA Y CRONOLÓGICA DEL HECHO FUNCIONAL NUEVO DE 10 DE NOVIEMBRE DE 2026 (TIEMPO, LUGAR Y MODO)")
        s += [
            Paragraph(
                "<b>1. Circunstancias exactas de tiempo y lugar:</b> El hecho funcional autónomo objeto de esta denuncia fue perpetrado "
                "el día <b>martes 10 de noviembre de 2026</b> en el despacho del <b>Juzgado Público Civil y Comercial N° 7 de la Capital "
                "(Sucre)</b>, al emitir y suscribir la Dra. M. Betty Nogales Bohórquez el <b>Auto Simple N° 1126/26</b> (siete carillas "
                "consecutivas cursantes de fojas 3608 anverso a 3611 anverso dentro del proceso coactivo civil Exp. N° 90/2023 seguido por "
                "Banco Ganadero S.A., signado en el registro informático interno bajo el código 10147359).",
                st_b,
            ),
            Paragraph(
                "<b>2. Modo de comisión — Primer acto funcional en la foja 3608 (anverso): admisión formal a trámite y apertura de "
                "contradictorio sobre dos incidentes de nulidad:</b> En la primera carilla del citado Auto Simple N° 1126/26 (foja 3608 "
                "anverso), la Jueza denunciada admitió expresamente a trámite dos incidentes autónomos y abrió plazo probatorio/contradictorio "
                "de traslado por tres (3) días hábiles, disponiendo de su puño y firma:",
                st_b,
            ),
            Paragraph(
                "«Al 1.1.- Por deducido el incidente de nulidad procesal, traslado al ejecutante por el plazo de tres días, vencido el "
                "mismo reingrese de oficio para lo que fuere de ley.»<br/>"
                "«Al II.- Por deducido el incidente de nulidad de notificaciones clandestinas, traslado al ejecutante por el plazo de "
                "tres días.»",
                st_q,
            ),
            Paragraph(
                "Al dictar ese proveído de admisión y traslado en el punto <b>«Al II»</b>, la Dra. M. Betty Nogales Bohórquez asumió formalmente "
                "el deber jurisdiccional de decidir dicho <i>Incidente de Nulidad de Notificaciones Clandestinas</i> recién una vez notificadas "
                "las partes y vencido el término legal de tres días. Entre las diligencias cuya nulidad por indefensión material formaba "
                "el objeto central de ese incidente abierto se encontraba de manera expresa la papeleta asentada en tablero de Secretaría "
                "a <b>foja 306 de fecha 02 de marzo de 2026</b>.",
                st_b,
            ),
            Paragraph(
                "<b>3. Modo de comisión — Segundo acto funcional en la misma resolución (foja 3608 vuelta, numeral 2): emisión de opinión "
                "anticipada y prejuzgamiento directo sobre la validez de la foja 306 antes de tramitar ni resolver el incidente admitido:</b> "
                "Quebrantando de modo flagrante el deber de abstención de juicio previo sobre un asunto pendiente ante su propio estrado, "
                "en la carilla inmediatamente siguiente de la misma resolución —sin que se hubiera practicado notificación alguna con el "
                "traslado recién ordenado ni transcurrido un solo minuto de los tres días—, la Jueza denunciada insertó en el punto "
                "<b>«Al IV punto 4.2. núm. 7)»</b> (invocando el Artículo 1514 del Código Civil sobre caducidad sustantiva) y en el "
                "<b>subnumeral 2 de la foja 3608 vuelta</b> el siguiente pronunciamiento anticipado y concluyente:",
                st_b,
            ),
            Paragraph(
                "«2. El auto interlocutorio de fecha 25 de febrero de 2026 de fs. 297-303 vlta., fue puesto en conocimiento del ejecutado "
                "Ignacio Pastor Tapia Vargas en fecha 02 de marzo de 2026, como sale acto de comunicación procesal de fs. 306 de obrados, "
                "teniendo plazo para presentar el recurso de reposición con alternativa de apelación hasta el día jueves 05 de marzo de 2026; "
                "Sin embargo, revisado el timbre electrónico de fs. 3587, se tiene que el memorial de impugnación fue presentado el día "
                "miércoles 28 de octubre de 2026; es decir: Después de más de siete meses de haberse pronunciado 25 de febrero de 2026 de "
                "fs. 297-303 vlta de obrados.»",
                st_q,
            ),
            make_clean_pair_nobox(
                im_3608_anv,
                "Foja 3608 (Anverso) del Auto Simple N° 1126/26 (10/11/2026): En «Al II» admite el incidente de nulidad de notificaciones y corre traslado por 3 días",
                im_3608_vta,
                "Foja 3608 Vuelta del mismo Auto Simple N° 1126/26: En el numeral 2 da por válida de antemano la notificación de fs. 306 (02 al 05/03/2026)",
                max_w_cm=7.0,
                max_h_cm=7.2,
            ),
            Spacer(1, 5),
            Paragraph(
                "<b>4. Conocimiento institucional cierto de la privación física de libertad en el Penal de San Roque durante los días "
                "exactos del 02 al 05 de marzo de 2026:</b> La gravedad disciplinaria de este prejuzgamiento radica en que la notificación "
                "en pizarra de <b>02 de marzo de 2026 (foja 306)</b> y la totalidad del término fatal computado por la Jueza durante los "
                "días <b>martes 3, miércoles 4 y jueves 5 de marzo de 2026</b> transcurrieron mientras el suscrito se hallaba privado "
                "físicamente de libertad en el <b>Recinto Penitenciario de San Roque de Sucre desde el 12 de febrero hasta el 5 de marzo de 2026</b>, "
                "en virtud de un mandamiento de apremio laboral posteriormente dejado sin efecto por exceso ritual y persecución indebida. "
                "Así lo certificó con autoridad de cosa juzgada la Sala Social y Administrativa del Tribunal Departamental de Justicia de "
                "Chuquisaca en el <b>Auto de Vista N° 131/2026 de 02 de septiembre de 2026 (página 5, foja 329)</b>:",
                st_b,
            ),
            Paragraph(
                "«Al respecto, consta en antecedentes la documentación de la Acción de Libertad [código 102200842] que acredita que el "
                "apelante estuvo privado de su libertad física en el Penal de San Roque desde el 12 de febrero hasta el 5 de marzo de 2026 "
                "bajo un mandamiento de apremio emitido a raíz del mismo error de identidad del sistema CORE.»",
                st_q,
            ),
            Paragraph(
                "<b>5. La Asimetría Funcional Extrema probada en el mismo acto de 10 de noviembre de 2026 frente al Certificado Específico "
                "SEPREC N° 1199780/2026 (50 páginas con Código QR estatal 9W29XVMAN6) y devolución con hora en blanco (foja 3611):</b> "
                "Mientras en la foja 3608 vuelta la Jueza denunciada adelantó criterio para consolidar una preclusión corrida contra un "
                "ciudadano encarcelado (negándose a aplicar la previsión del <b>Artículo 124 de la Ley N° 025</b>, según el cual los plazos "
                "<i>«podrán declararse en suspenso por vacaciones judiciales colectivas y por circunstancias de fuerza mayor que hicieran "
                "imposible la realización del acto pendiente»</i>), en los puntos <b>«Al 1.1» y «Al II» de la foja 3608</b> dispensó un trato "
                "diametralmente opuesto y privilegiado al <b>Banco Ganadero S.A.</b>, corriéndole traslados sin ejercer control reglado "
                "alguno sobre su representación mercantil, pese a las constancias públicas irrefutables del <b>Certificado Específico SEPREC "
                "N° 1199780/2026 de 06 de noviembre de 2026 (Trámite N° 254699/2026, 50 páginas útiles, QR: 9W29XVMAN6)</b>:",
                st_b,
            ),
            Paragraph(
                "<b>a) Ausencia de Actualización de Matrícula de Comercio en las gestiones 2023 y 2024 (Página 49 de 50 — Libro 21):</b> "
                "El cuadro oficial del SEPREC certifica que en la Matrícula N° 1028421024 no cursa ninguna «Actualización de Matrícula de "
                "Comercio» durante 2023 ni 2024 (figurando recién actualización el <b>22 de mayo de 2025</b> bajo Registro N° 2402725), no "
                "obstante lo cual el juzgado admitió la demanda el 12 de julio de 2023 y dictó Sentencia Inicial Probada en solo cinco días "
                "(17 de julio de 2023).<br/>"
                "<b>b) Revocatoria expresa del Poder Especial N° 365/2020 inscrita el 20 de mayo de 2025 (Página 40 de 50 — Libro 13, "
                "Registros N° 382837 y 382838) e inscripción de nuevo poder recién durante el encierro penal del ejecutado (Página 45 de 50):</b> "
                "El Poder N° 365/2020 (inscrito en la Página 23 bajo régimen mancomunado) quedó <b>expresamente revocado mediante Escritura "
                "Pública N° 334/2025 de 03 de abril de 2025, registrada en el SEPREC el 20 de mayo de 2025</b>; y recién el <b>26 de febrero "
                "de 2026</b> —exactamente mientras el suscrito guardaba reclusión en el Penal de San Roque— la entidad bancaria inscribió en "
                "la <b>Página 45 de 50 (Registro N° 837398)</b> el nuevo Poder Especial N° 29/2026 incorporando la modalidad disyuntiva «Y/O».<br/>"
                "<b>c) Registro irregular al pie del mismo Auto Simple N° 1126/26 (foja 3611 anverso):</b> Finalmente, al cerrar dicha "
                "resolución en la foja 3611, se asentó la constancia de devolución de despacho a Secretaría de fecha 10 de noviembre de 2026 "
                "dejando <b>totalmente en blanco la hora exacta de entrega («a hrs........»)</b>, impidiendo el control objetivo de prelación "
                "horaria frente al Certificado SEPREC ingresado esa misma mañana a horas 11:43:11.",
                st_b,
            ),
            make_clean_pair_nobox(
                im_av131_p5,
                "Auto de Vista Firme N° 131/2026 (02/09/2026, fs. 329): Certifica la reclusión física en el Penal de San Roque del 12/02 al 05/03/2026",
                im_sep_p40,
                "Certificado Específico SEPREC N° 1199780/2026 (QR: 9W29XVMAN6, Pág. 40/50): Revocatoria expresa del Poder N° 365/2020 el 20/05/2025",
                max_w_cm=7.0,
                max_h_cm=7.2,
            ),
            Spacer(1, 4),
            make_clean_pair_nobox(
                im_sep_p49,
                "Certificado SEPREC N° 1199780/2026 (Pág. 49/50): Ausencia de Actualización de Matrícula en 2023 y 2024 hasta el 22/05/2025",
                im_3611_h,
                "Foja 3611 del Auto Simple N° 1126/26 (10/11/2026): Cierre firmado por la Jueza y sello de devolución a Secretaría con la hora en blanco",
                max_w_cm=7.0,
                max_h_cm=7.0,
            ),
            Spacer(1, 5),
        ]

        s += titulo("III. TIPIFICACIÓN DISCIPLINARIA EXACTA 1-A-1 Y PRINCIPIO DE INFORMALISMO (LEY N° 025 Y ACUERDO N° 020/2018)")
        s += [
            Paragraph(
                "Atendiendo con rigor técnico el principio de legalidad, tipicidad y taxatividad administrativa (<b>Art. 7.VIII y Art. 44.I "
                "numeral 4 del Acuerdo N° 020/2018; SCP 0140/2012, SCP 0770/2012 y SCP 0893/2014</b>), cada sub-hecho fechado de <b>10 de "
                "noviembre de 2026</b> bajo la firma de la <b>Dra. M. Betty Nogales Bohórquez</b> se subsume individualmente en tipos "
                "plenamente vigentes y constitucionales de competencia del Juez Disciplinario Unipersonal (<b>Art. 189 numeral 2 de la Ley N° 025</b>):",
                st_b,
            ),
            Paragraph(
                "<b>1. Hecho Funcional Principal (Foja 3608 anverso vs. Foja 3608 vuelta) — Falta Grave del Artículo 187 numeral 5 de la "
                "Ley N° 025 (Causal de Suspensión de 1 a 6 meses sin goce de haberes conforme al Artículo 208 Parágrafo II):</b><br/>"
                "El texto oficial vigente del <b>Artículo 187 numeral 5 de la Ley N° 025</b> establece literalmente: <i>«Artículo 187. "
                "(FALTAS GRAVES). Son faltas graves y causales de suspensión cuando: (...) 5. Emita opinión anticipadamente sobre asuntos que "
                "está llamado a decidir y sobre aquellos pendientes en otros tribunales»</i>. Concurren uno por uno todos sus elementos:<br/>"
                "<b>• Sujeto activo calificado:</b> Jueza Pública en ejercicio titular de sus funciones jurisdiccionales (Art. 184.I Ley N° 025).<br/>"
                "<b>• Existencia de un asunto concreto que está llamada a decidir:</b> El <i>Incidente de Nulidad de Notificaciones Clandestinas</i> "
                "formalmente admitido a trámite y corrido en traslado por tres días por la propia Jueza en el punto <b>«Al II» de la foja 3608 "
                "(anverso)</b> del Auto Simple N° 1126/26, cuyo objeto específico era determinar la nulidad o validez de las papeletas de "
                "tablero —incluida la foja 306 practicada durante el encierro carcelario del ejecutado—.<br/>"
                "<b>• Realización material del verbo rector («emitir opinión anticipadamente»):</b> En el <b>numeral 2 de la foja 3608 vuelta</b> "
                "del mismo Auto Simple N° 1126/26 —antes de notificarse el traslado, antes de vencer los tres días y antes de dictarse el "
                "auto resolutorio del incidente—, la autoridad denunciada adelantó juicio definitivo afirmando que mediante la foja 306 el "
                "ejecutado <i>«fue puesto en conocimiento... en fecha 02 de marzo de 2026... teniendo plazo... hasta el día jueves 05 de marzo "
                "de 2026»</i>, vaciando de contenido el incidente recién abierto.<br/>"
                "<b>• Prueba autoevidente sin invadir el fondo civil:</b> La contradicción consta de cuerpo presente entre el anverso y el "
                "reverso de la misma foja 3608; el Juez Disciplinario no necesita valorar mérito civil alguno, sino únicamente verificar "
                "la existencia objetiva de ambas declaraciones sucesivas firmadas el 10 de noviembre de 2026.",
                st_b,
            ),
            Paragraph(
                "<b>2. Sub-hecho Registral Conexo (Foja 3611 con hora en blanco) — Faltas Leves del Artículo 186 numerales 6 y 7 en relación "
                "al Artículo 3 numeral 3 y Artículo 124 de la Ley N° 025 (excluyendo expresamente todo numeral derogado o inconstitucional):</b><br/>"
                "El <b>Artículo 186 numerales 6 y 7 de la Ley N° 025</b> sanciona el manejo inadecuado e irregular de los libros, registros y "
                "constancias de despacho del juzgado. Al suscribir y devolver a Secretaría el mismo Auto Simple N° 1126/26 en la <b>foja 3611 "
                "con la hora de entrega totalmente en blanco («a hrs........»)</b>, se impidió verificar la prelación horaria frente al "
                "<b>Certificado Específico SEPREC N° 1199780/2026 (QR: 9W29XVMAN6)</b> ingresado a horas 11:43:11, evidenciando además el "
                "contexto de trato asimétrico vedado por el <b>Artículo 3 numeral 3 de la Ley N° 025</b> (aplicar preclusión corrida durante "
                "la reclusión certificada en el <b>Auto de Vista Firme N° 131/2026, fs. 329</b> —Prueba Trasladada— frente a la revocatoria del "
                "Poder N° 365/2020 de Pág. 40 y falta de actualización de matrícula 2023–2024 de Pág. 49 del SEPREC). Asimismo, conforme al "
                "<b>Principio de Informalismo (Art. 7.VII del Acuerdo N° 020/2018 y Art. 4 inc. l de la Ley N° 2341)</b> y Verdad Material "
                "(<b>Art. 180.I CPE</b>), resultan plenamente admisibles las reproducciones fotográficas con indicación exacta del archivo "
                "original (<b>Art. 196.II Ley N° 025</b>) y los documentos estatales verificables en tres segundos mediante <b>Código QR "
                "(Art. 78.I Ley N° 164 y D.S. N° 3525)</b>.",
                st_b,
            ),
            Paragraph(
                "<b>3. Previsión Legal Ulterior de Oficio (Artículo 188 Parágrafo II y Artículo 205 Parágrafo IV de la Ley N° 025):</b><br/>"
                "Preservando la pureza estrictamente administrativa-disciplinaria de la presente demanda sin calificación penal alguna, "
                "se deja señalada para su evaluación ulterior de oficio la previsión del <b>Artículo 188 Parágrafo II de la Ley N° 025</b>.",
                st_b,
            ),
        ]

        s += titulo("IV. AUSENCIA DE IDENTIDAD CON CAUSAS PREVIAS (HECHO NUEVO DE 10 DE NOVIEMBRE DE 2026)")
        s += [
            Paragraph(
                "Para plena transparencia procesal y en observancia del <b>Artículo 184 Parágrafo III de la Ley N° 025</b>, hago constar que "
                "el <b>Auto Simple N° 1126/26 fue emitido recién el 10 de noviembre de 2026</b> (fotografiado en barandilla el 12 de noviembre "
                "de 2026), siendo cronológica y materialmente posterior y distinto a los actos anteriores a octubre de 2026 examinados en la "
                "Resolución EOA N° 07/2026 de 29 de octubre de 2026 (Exp. Disciplinario N° 45/2026, páginas 1 y 20 adjuntas). Por consiguiente, "
                "se trata de un <b>hecho sobreviniente autónomo jamás juzgado</b>, respecto al cual no se solicita acumulación alguna.",
                st_b,
            ),
        ]

        s += titulo("V. PETITORIO DISCIPLINARIO PURO")
        s += [
            Paragraph(
                "Por lo expuesto y documentalmente acreditado, al amparo de los Artículos 24, 115 y 180.I de la Constitución Política del Estado, "
                "Artículos 184 Parágrafo I, 186 numerales 6 y 7, 187 numeral 5, 188 Parágrafo II, 189 numeral 2, 195, 196 Parágrafo II, 197 "
                "Parágrafos I y II y 208 Parágrafo II de la Ley N° 025, y Artículos 7.VII–VIII, 43 y 44 del Acuerdo N° 020/2018, pido a Su Autoridad:",
                st_b,
            ),
            Paragraph(
                "<b>PRIMERO.- ADMITIR</b> mediante Auto de Apertura de Proceso Disciplinario la presente denuncia autónoma e individual contra la "
                "<b>Dra. M. Betty Nogales Bohórquez</b>, Jueza Titular del Juzgado Público Civil y Comercial N° 7 de la Capital (Sucre), por la "
                "comisión de la <b>Falta Grave prevista en el Artículo 187 numeral 5 de la Ley N° 025</b> (opinión anticipada en el Auto Simple "
                "N° 1126/26 de 10/11/2026, fs. 3608 anverso vs. fs. 3608 vuelta) y de las <b>Faltas Leves previstas en el Artículo 186 numerales "
                "6 y 7 de la Ley N° 025</b> (constancia de devolución con hora en blanco en fs. 3611), disponiendo como <b>medida precautoria "
                "disciplinaria (Art. 197.I y II Ley N° 025)</b> el resguardo y verificación del Libro de Tomas de Razón (Folios 1226 a 1232) y "
                "la vinculación inmediata de la matrícula <b>RPA N° 5571820JCSG</b> en el sistema SIREJ React.",
                st_b,
            ),
            Paragraph(
                "<b>SEGUNDO.-</b> Previo el trámite procesal sumario de ley, dictar Resolución Definitiva declarando <b>PROBADA LA DENUNCIA</b> e "
                "imponiendo a la autoridad denunciada la sanción de <b>suspensión del ejercicio de sus funciones sin goce de haberes</b> "
                "establecida en el <b>Artículo 208 Parágrafo II de la Ley N° 025</b>, evaluando en su oportunidad de oficio la previsión del "
                "<b>Artículo 188 Parágrafo II de la Ley N° 025</b>.",
                st_b,
            ),
        ]

        s += titulo("OTROSÍES")
        s += [
            Paragraph(
                "<b>OTROSÍ PRIMERO (PRUEBA DOCUMENTAL PRECONSTITUIDA Y CON VALIDACIÓN ÓPTICA QR — ART. 195.II LEY N° 025 Y ART. 78 LEY N° 164).-</b> "
                "Adjunto en calidad de prueba documental preconstituida y ordenada en seis (6) anexos verificables: "
                "<b>(1)</b> Reproducción fotográfica íntegra de las siete carillas del <b>Auto Simple N° 1126/26 de 10 de noviembre de 2026 "
                "(fojas 3608 a 3611)</b>, donde constan el punto «Al II» de foja 3608 anverso, el numeral 2 de foja 3608 vuelta y la hora en "
                "blanco de foja 3611; "
                "<b>(2)</b> <b>Auto de Vista Firme N° 131/2026 de 02 de septiembre de 2026 (fojas 327 a 329 vuelta)</b> de la Sala Social y "
                "Administrativa de Chuquisaca, cuya página 5 (foja 329) certifica la privación física de libertad del suscrito en el Penal de "
                "San Roque del 12 de febrero al 5 de marzo de 2026; "
                "<b>(3)</b> <b>Legajo de Cargos Oficiales de Recepción</b> ingresados en noviembre de 2026 ante la jurisdicción civil "
                "ordinaria (incluyendo los incidentes y recursos de 10 y 16 de noviembre de 2026 que acreditan el pleno respeto a la vía "
                "ordinaria civil); "
                "<b>(4)</b> <b>Certificado Específico SEPREC N° 1199780/2026 de 06 de noviembre de 2026</b> en sus cincuenta (50) páginas "
                "íntegras con Firma Digital ADSIB y <b>Código de Seguridad QR: 9W29XVMAN6</b> verificable en línea (Páginas 23, 40, 45 y 49); "
                "<b>(5)</b> Impresión oficial del historial de actuados del sistema informático judicial extraída el 26 de noviembre de 2026; y "
                "<b>(6)</b> Páginas 1 y 20 de la Resolución EOA N° 07/2026 de 29 de octubre de 2026, acreditando la total diversidad temporal "
                "y fáctica del presente hecho nuevo de 10 de noviembre de 2026. Señalo como archivo donde reposan los originales la Secretaría "
                "del Juzgado Público Civil y Comercial N° 7 de la Capital (Exp. N° 90/2023).",
                st_b,
            ),
        ]

        cierre = [
            Paragraph(
                "<b>OTROSÍ SEGUNDO (DOMICILIO PROCESAL FÍSICO Y TELEMÁTICO).-</b> Señalo domicilio procesal físico en <b>Calle Colón N° 526, "
                "Planta Baja, Oficina N° 1 de la ciudad de Sucre</b>; y domicilio telemático en el Buzón Electrónico del abogado patrocinante "
                "<b>Matrícula RPA N° 5571820JCSG</b>, Ciudadanía Digital <b>C.I. N° 1115682 CH.</b> y línea de <b>WhatsApp +591 69674560</b>.",
                st_b,
            ),
            Paragraph("Será Estricta Justicia.<br/>Sucre, 26 de noviembre de 2026.", st_b),
            Spacer(1, 6),
            bloque_firmas(sig_t if con_firmas else None, sig_a if con_firmas else None, "DENUNCIANTE"),
        ]
        s.append(KeepTogether(cierre))
        return s

    # Versión limpia para papel en Carpeta Roja (solo memorial, sin firmas preimpresas para firma manuscrita si desea imprimir)
    mem_limpio_bytes = build_a4_pdf_bytes(make_story(con_firmas=False), "DEMANDA DISCIPLINARIA AUTONOMA DRA. BETTY NOGALES LEY 025")
    out_roja_papel = ROJA_DIR / "ENVIAR_AL_JUZGADO_DISCIPLINARIO_DE_TURNO_SUCRE__DENUNCIA_DISCIPLINARIA_AUTONOMA_DRA_BETTY_NOGALES_LEY_025_A4.pdf"
    out_roja_papel.write_bytes(mem_limpio_bytes)

    # Versión firmada + 6 anexos completos para envío virtual por Plataforma Sucre (< 9 MB, SIN NUREJ en título ni separadores!)
    mem_firmado_bytes = build_a4_pdf_bytes(make_story(con_firmas=True), "DEMANDA DISCIPLINARIA AUTONOMA DRA. BETTY NOGALES LEY 025")
    mem_rd = PdfReader(io.BytesIO(mem_firmado_bytes))
    n_mem = len(mem_rd.pages)

    w = PdfWriter()
    for p in mem_rd.pages:
        w.add_page(p)

    rr = PdfReader(str(P_RECHAZO))
    rech_w = PdfWriter()
    for i in (0, 19):
        rech_w.add_page(rr.pages[i])
    p_rech = tmp / "rechazo_eoa_07_2026_p1_p20.pdf"
    with p_rech.open("wb") as fh:
        rech_w.write(fh)

    p_auto1126_clean = build_clean_auto1126_7carillas_pdf(tmp)
    anexos = [
        ("ANEXO PROBATORIO 01 — AUTO SIMPLE N° 1126/26 DE 10 DE NOVIEMBRE DE 2026 (FOJAS 3608 A 3611)", p_auto1126_clean),
        ("ANEXO PROBATORIO 02 — AUTO DE VISTA FIRME N° 131/2026 DE 02/09/2026 (RECLUSIÓN PENAL SAN ROQUE FS. 329)", P_AV131),
        ("ANEXO PROBATORIO 03 — LEGAJO DE CARGOS DE INCIDENTES Y RECURSOS PRESENTADOS EN VÍA ORDINARIA CIVIL", P_LEGAJO),
        ("ANEXO PROBATORIO 04 — CERTIFICADO ESPECÍFICO SEPREC N° 1199780/2026 (50 PÁGS. · QR ESTATAL 9W29XVMAN6)", P_SEPREC),
        ("ANEXO PROBATORIO 05 — HISTORIAL OFICIAL DE ACTUADOS DEL SISTEMA INFORMÁTICO JUDICIAL (26/11/2026)", P_ACTUADOS),
        ("ANEXO PROBATORIO 06 — PÁGINAS 1 Y 20 DE LA RESOLUCIÓN EOA N° 07/2026 (DIVERSIDAD DE HECHOS)", p_rech),
    ]
    for titulo_a, path in anexos:
        sep_b = make_separator_page_bytes(
            titulo_a,
            "Demanda Disciplinaria Autónoma c/ Jueza Titular del Juzgado Público Civil y Comercial N° 7 de Sucre",
        )
        for sp in PdfReader(io.BytesIO(sep_b)).pages:
            w.add_page(sp)
        append_pdf_smart(w, path, compress_if_over_mb=1.3, dpi_scale=1.3, q=55)

    nombre_virtual = (
        "ENVIAR_AL_JUZGADO_DISCIPLINARIO_DE_TURNO_SUCRE__DENUNCIA_DISCIPLINARIA_AUTONOMA_"
        "DRA_BETTY_NOGALES_ART_187_NUM_5_Y_ASIMETRIA_LEY_025_FIRMADO_CON_PRUEBAS_A4.pdf"
    )
    out_virt = OUT_MAG / nombre_virtual
    with out_virt.open("wb") as fh:
        w.write(fh)
    ROJA_REV.mkdir(parents=True, exist_ok=True)
    shutil.copy2(out_virt, ROJA_REV / nombre_virtual)

    # Limpiar el archivo viejo que tenía NUREJ_10147359 en el nombre para evitar cualquier confusión
    old_name = (
        "ENVIAR_AL_JUZGADO_DISCIPLINARIO_DE_TURNO_SUCRE__DENUNCIA_NUEVA_JUEZA_BETTY_NOGALES_"
        "ART_187_NUM_5_OPINION_ANTICIPADA_AUTO_1126_26_NUREJ_10147359_A4.pdf"
    )
    for d in (OUT_MAG, ROJA_REV):
        if (d / old_name).is_file():
            (d / old_name).unlink()

    for old_png in ART_DIR.glob("denuncia_betty_v2_p*.png"):
        old_png.unlink()
    for i in range(1, n_mem + 1):
        render_pdf_page_img(out_virt, i, ART_DIR / f"denuncia_betty_v2_p{i}.png", scale=1.6)

    return out_virt, out_roja_papel, n_mem, len(PdfReader(str(out_virt)).pages)


# ==============================================================================
# 2. MEMORIAL DE 24 HORAS (EXPLICACIÓN, COMPLEMENTACIÓN Y ENMIENDA AV 674/2.026 — BISA 10137920)
# ==============================================================================
def build_bisa_24h_sala_civil_2(tmp: Path, sig_t: Path, sig_a: Path):
    def make_story(con_firmas: bool) -> list:
        s = [
            HRFlowable(width="100%", thickness=0.9, color=colors.black, spaceAfter=6),
            Paragraph("EXPEDIENTE / NUREJ: 10137920 (REG. SALA FS. 4533 A 4535, N° 674 — 2° TESTIMONIO)", st_nurej),
            Paragraph(
                "SEÑOR PRESIDENTE Y SEÑORES VOCALES DE LA SALA CIVIL Y COMERCIAL SEGUNDA "
                "DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA.-",
                st_dest,
            ),
            Paragraph("<b>PROCESO:</b> Monitorio Ejecutivo · <b>DEMANDANTE:</b> BANCO BISA S.A. · <b>DEMANDADOS:</b> IGNACIO PASTOR TAPIA VARGAS Y CLAUDIA DANIELA DREW HURTADO.", st_meta),
            Spacer(1, 3),
            Paragraph(
                "SUMA (EN ESTRICTA SIMETRÍA ENTRE LOS NUMERALES 1 AL 4 DE LA SUMA, LOS CAPÍTULOS ROMANOS I AL IV DEL CUERPO Y LOS PUNTOS "
                "PRIMERO AL CUARTO DEL PETITORIO — ARTS. 69 Y 226.I, III Y IV DE LA LEY N° 439): "
                "1. DENTRO DEL PLAZO LEGAL ESTRICTO DE VEINTICUATRO (24) HORAS DE MOMENTO A MOMENTO DESDE LA NOTIFICACIÓN DE JUEVES 26 DE "
                "NOVIEMBRE DE 2026, SOLICITA EXPLICACIÓN Y COMPLEMENTACIÓN DEL AUTO DE VISTA S.C.C. II N° 674/2.026 RESPECTO A LOS PUNTOS "
                "«AL 3» Y «OTROSÍ TERCERO» RESERVADOS EXPRESAMENTE «A LA RESOLUCIÓN A EMITIRSE» EN EL DECRETO FIRME DE SALA DE 16 DE "
                "NOVIEMBRE DE 2026, DEJANDO SALVADA LA PLENA EFICACIA PROBATORIA DEL CERTIFICADO ESPECÍFICO SEPREC N° 1199706/2026 "
                "(QR: 6MN94L5MM5) Y DE LA PRUEBA EN ESPEJO PARA SU RESOLUCIÓN EN PRIMERA INSTANCIA (ARTS. 24, 115.II Y 180.I DE LA CPE; "
                "ART. 17.I DE LA LEY N° 025; ARTS. 106.I Y 226.III-IV DE LA LEY N° 439; ARTS. 29.5, 31, 33, 76 Y 165 DEL CÓDIGO DE COMERCIO; "
                "ART. 432 DE LA LEY N° 393); "
                "2. SOLICITA EXPLICACIÓN Y ACLARACIÓN SOBRE LA CALIFICACIÓN DEL ACTO DE 17 DE JUNIO DE 2026 («AUTO N° S/N» EN EL VISTOS VS. "
                "«PROVIDENCIA» EN EL CONSIDERANDO II) Y SOBRE EL ALCANCE EXACTO DE LA CLÁUSULA RESOLUTIVA «MANTENIÉNDOSE INALTERABLE EN TODO "
                "LO DEMÁS», PRECISANDO QUE NO AFECTA NI ENERVA EL DECRETO DE 13 DE OCTUBRE DE 2026 NI LOS PUNTOS 2, 3 Y 4 DEL AUTO "
                "INTERLOCUTORIO SIMPLE N° 1261 DE 28 DE OCTUBRE DE 2026 (FOJAS 539 Y 540 DEL EXPEDIENTE PRINCIPAL); "
                "3. SOLICITA COMPLEMENTACIÓN ORDENANDO QUE EN LA DEVOLUCIÓN DEL CUADERNO AL JUZGADO 14° SE REMITAN ÍNTEGROS, FOLIADOS Y CON "
                "NOTA EXPRESA DE SECRETARÍA EL CERTIFICADO ESPECÍFICO SEPREC N° 1199706/2026 Y EL LEGAJO DESGLOSADO Y ACUMULADO POR DECRETO "
                "DE 16 DE NOVIEMBRE DE 2026 (PRUEBA EN ESPEJO DEL NUREJ 10137921 Y DICTAMEN PERICIAL DAC-GCN/BISA-11-14/009/2026, REGISTRO "
                "SIREJ N° 18533141), DEJANDO CONSTANCIA DE LA FALTA DE OBJECIÓN DEL BANCO BISA S.A. EN AMBAS INSTANCIAS; "
                "4. SOLICITA ENMIENDA DE OMISIÓN MATERIAL EN EL SELLO DEL LIBRO DE TOMAS DE RAZÓN (CONSIGNACIÓN DEL NÚMERO DE TOMO EN BLANCO "
                "Y NOMBRE COMPLETO DE LA COEJECUTADA CLAUDIA DANIELA DREW HURTADO).— OTROSÍ.",
                st_suma,
            ),
            HRFlowable(width="100%", thickness=0.5, color=colors.black, spaceAfter=8),
            Paragraph(
                "<b>DR. IGNACIO PASTOR TAPIA VARGAS</b>, con Cédula de Identidad N° 1115682 CH. (vinculada a Ciudadanía Digital conforme a "
                "la Ley N° 1080), Médico Cirujano Plástico con Matrícula Profesional N° T-677, mayor de edad, hábil por derecho, de generales "
                "de ley ya conocidas y apersonado dentro del cuaderno en grado de alzada <b>EXP. / NUREJ N° 10137920</b>, actuando en ejercicio "
                "directo de mi defensa material y técnica (Artículos 24, 115 Parágrafo II y 119 Parágrafo II de la Constitución Política del "
                "Estado; Artículos 29 y 31 de la Ley N° 439), bajo el patrocinio profesional del Presidente del Consorcio Legal "
                "<b>DR. JULIO CÉSAR SAAVEDRA GONZALES</b> (Matrícula RPA N° 5571820JCSG — Registro ICACH N° 4582) y con el aval técnico-pericial "
                "acreditado en obrados de <b>CASARED S.R.L.</b> (NIT/Matrícula SEPREC N° 474366027, QR: RGYC7EFWG7) y <b>EL CENTENIAL S.R.L.</b> "
                "(NIT/Matrícula SEPREC N° 471860025, QR: KTAA2YCNIA) dentro de las Asociaciones Accidentales «ELEUSIS ÍCONO» y «PANACEA ÍCONO», "
                "manteniendo la estricta separación patrimonial respecto de la quinta sociedad autónoma <b>VASER LIPO CENTER S.R.L.</b> "
                "(NIT/Matrícula SEPREC N° 183728027, QR: GX5X12Y891); ante la alta investidura de Vuestra Sala con el mayor respeto y "
                "deferencia expongo, fundamento y pido:",
                st_b,
            ),
        ]

        s += titulo("I. TEMPESTIVIDAD ESTRICTA DENTRO DE LAS 24 HORAS Y SOLICITUD DE COMPLEMENTACIÓN Y EXPLICACIÓN SOBRE LOS PUNTOS «AL 3» Y «OTROSÍ TERCERO» RESERVADOS «A LA RESOLUCIÓN A EMITIRSE» EN EL DECRETO DE 16 DE NOVIEMBRE DE 2026")
        s += [
            Paragraph(
                "<b>1.</b> Habiendo sido emitido y comunicado el <b>Auto de Vista S.C.C. II N° 674/2.026 en fecha jueves 26 de noviembre de 2026</b>, "
                "comparezco en tiempo hábil dentro del plazo estricto de <b>veinticuatro (24) horas de momento a momento</b> previsto por el "
                "<b>Artículo 226 Parágrafos III y IV del Código Procesal Civil (Ley N° 439)</b>, en concordancia con los Artículos 24, 115 "
                "Parágrafo II y 180 Parágrafo I de la Constitución Política del Estado, sin pretender que se altere lo sustancial de la "
                "decisión anulatoria adoptada, sino exclusivamente que se suplan omisiones esenciales, se aclaren conceptos oscuros y se "
                "enmienden defectos materiales conforme faculta expresamente la ley adjetiva.",
                st_b,
            ),
            Paragraph(
                "<b>2.</b> Mediante Decreto firme de fecha <b>16 de noviembre de 2026</b> dictado en este mismo cuaderno —junto al <b>Auto N° 318 "
                "de 16 de noviembre de 2026</b> que radicó la causa—, Vuestra Sala admitió formalmente con noticia contraria en su numeral "
                "<i>«Al 2»</i> el <b>Certificado Específico del Servicio Plurinacional de Registro de Comercio (SEPREC) Código N° 1199706/2026 "
                "de 06 de noviembre de 2026 (Trámite N° 254645/2026, Código de Seguridad QR: 6MN94L5MM5)</b> y ordenó desglosar y acumular a "
                "este expediente la <b>Prueba en Espejo del Juzgado 11° Civil (NUREJ 10137921)</b> y el <b>Dictamen Pericial N° "
                "DAC-GCN/BISA-11-14/009/2026</b>; disponiendo textualmente respecto a nuestra petición de control de orden público de oficio "
                "por ausencia absoluta de inscripción de los apoderados Juan Rodrigo Bellido Conchari y María Eugenia Romay Flores "
                "(<b>Poder N° 29/2026</b>) en el Libro 10 del SEPREC y baja registral de Martha Liliana Pradel Caballero el 17 de abril de "
                "2026: <b>«Al 3.- A la resolución a emitirse»</b> y <b>«Al otrosí tercero.- A la resolución a emitirse»</b>.",
                st_b,
            ),
            Paragraph(
                "<b>3.</b> Revisado íntegramente el <b>Auto de Vista S.C.C. II N° 674/2.026 de 26 de noviembre de 2026</b>, se advierte que "
                "al estimar Vuestra Sala que la prohibición del Artículo 258 del CPC impidió aperturar la competencia del Tribunal <i>ad quem</i>, "
                "no emitió pronunciamiento alguno sobre dichos puntos reservados <i>«A la resolución a emitirse»</i>. En consecuencia, a fin "
                "de resguardar el principio constitucional de congruencia (<b>SC 1365/2005-R y SCP 2221/2012</b>) y el deber de control de "
                "orden público (<b>Artículo 17 Parágrafo I de la Ley N° 025, Artículos 35.II y 106 Parágrafo I del CPC, Artículos 29 numeral 5, "
                "31, 33, 76 y 165 del Código de Comercio y Artículo 432 de la Ley N° 393</b>), solicito respetuosamente <b>explicar y complementar</b> "
                "el Auto de Vista N° 674/2.026 dejando expresamente establecido que: <b>a)</b> la razón por la cual no se ingresó a examinar "
                "el Certificado Específico SEPREC N° 1199706/2026 ni los puntos reservados el 16 de noviembre de 2026 obedece exclusivamente "
                "a la falta de apertura de competencia de segunda instancia respecto a la providencia de 17 de junio de 2026; y <b>b)</b> por "
                "consiguiente, queda <b>cien por ciento íntegra, incólume, no juzgada y salvada la eficacia probatoria de orden público del "
                "Certificado Específico SEPREC N° 1199706/2026 y del legajo de Prueba en Espejo</b> para su consideración y resolución "
                "obligatoria mediante Auto Interlocutorio motivado por la autoridad judicial de primera instancia dentro de los incidentes en trámite.",
                st_b,
            ),
        ]

        s += titulo("II. EXPLICACIÓN SOBRE LA DENOMINACIÓN DE LA RESOLUCIÓN DE 17 DE JUNIO DE 2026 Y ACLARACIÓN DEL ALCANCE DE «MANTENIÉNDOSE INALTERABLE EN TODO LO DEMÁS» RESPECTO AL DECRETO DE 13/10/2026 Y AL AUTO SIMPLE N° 1261 DE 28/10/2026")
        s += [
            Paragraph(
                "<b>1.</b> En el párrafo de <i>«VISTOS»</i> (página 1) del Auto de Vista N° 674/2.026 se identifica la resolución recurrida "
                "de foja 289 vlta. del testimonio como <b>«Auto N° S/N, de 17 de junio de 2026»</b>, mientras que en el <i>«CONSIDERANDO II»</i> "
                "(página 2) se la califica como <b>«providencia de simple sustanciación»</b>, por lo que solicito respetuosamente explicar y "
                "uniformar dicha calificación conceptual a efectos de certeza procesal y control constitucional.",
                st_b,
            ),
            Paragraph(
                "<b>2.</b> Asimismo, en el <i>«POR TANTO»</i> (página 3), Vuestra Sala dispone que se <i>«ANULA en parte el Auto concesorio "
                "del recurso de fs. 347 vta- 348 vta del testimonio, debiendo emitir la Juez A-quo uno nuevo observando el art. 258 del CPC, "
                "en relación a la concesión de la apelación alternada, manteniéndose inalterable en todo lo demás»</i>. Para evitar cualquier "
                "interpretación equívoca o distorsionada en primera instancia cuando baje el cuaderno, solicito <b>aclarar y complementar</b> "
                "que dicha anulación parcial se circunscribe única y exclusivamente al extremo concesorio del <b>Auto Interlocutorio Simple "
                "N° 1262 de 28 de octubre de 2026</b> (fs. 347 vta.-348 vta. del testimonio / fs. 541 vlta.-542 vlta. del original) y que de "
                "ninguna manera anula, altera ni enerva las resoluciones autónomas y firmes dictadas en el expediente principal dentro de la "
                "fase de liquidación e incidentes sobrevinientes: <b>1) el Decreto de 13 de octubre de 2026</b>, y <b>2) los Puntos 2, 3 y 4 "
                "del Auto Interlocutorio Simple N° 1261 de 28 de octubre de 2026 (fojas 539 y 540 del expediente original)</b>, donde se "
                "sustancia la objeción de impersonería contra el Testimonio de Poder N° 29/2026, el incumplimiento de la conminatoria de "
                "exhibición de contratos originales y pólizas de seguro bajo los Artículos 151 Parágrafo II y 305 Parágrafo III del CPC y "
                "Artículo 87 de la Ley N° 393, y la prelación hipotecaria preferente.",
                st_b,
            ),
        ]

        s += titulo("III. COMPLEMENTACIÓN PARA EL RESGUARDO Y REMISIÓN ÍNTEGRA AL JUZGADO 14° DE LAS PRUEBAS JUDICIALIZADAS Y ACUMULADAS EN ALZADA SIN OBJECIÓN CONTRARIA")
        s += [
            Paragraph(
                "Al haberse dispuesto en la parte final del Auto de Vista <i>«Regístrese, notifíquese y devuélvase»</i>, al amparo de los "
                "Principios de Adquisición Procesal, Verdad Material y Seguridad Documental (<b>Artículo 1 numerales 9 y 16 y Artículo 104 "
                "de la Ley N° 439</b>), solicito <b>complementar</b> dicha orden instruyendo expresamente que por Secretaría de Sala Civil "
                "Segunda se remitan y devuelvan conjuntamente al Juzgado Público Civil y Comercial N° 14 —debidamente foliados y con nota "
                "expresa de atención— la totalidad de los documentos públicos incorporados y acumulados mediante el Decreto de 16 de noviembre "
                "de 2026 (<b>Certificado Específico SEPREC N° 1199706/2026 con QR: 6MN94L5MM5</b>, <b>Prueba en Espejo del Juzgado 11° NUREJ "
                "10137921</b> y <b>Dictamen Pericial N° DAC-GCN/BISA-11-14/009/2026</b> provenientes del Registro SIREJ N° 18533141), dejando "
                "constancia de que, corridos con noticia contraria en segunda instancia conforme al numeral <i>«Al 2»</i> del Decreto de "
                "16 de noviembre de 2026, tampoco merecieron objeción ni respuesta alguna por parte de la entidad ejecutante (sumándose a su "
                "falta de respuesta en primera instancia certificada en el Considerando I del presente Auto de Vista), sin imposición de "
                "costas ni costos por tratarse de una resolución anulatoria parcial sin contención contraria.",
                st_b,
            ),
        ]

        s += titulo("IV. ENMIENDA MATERIAL DEL NÚMERO DE TOMO EN BLANCO EN EL SELLO DE REGISTRO Y DEL NOMBRE COMPLETO DE LA COEJECUTADA (ART. 226.I CPC)")
        s += [
            Paragraph(
                "Al amparo del <b>Artículo 226 Parágrafo I de la Ley N° 439</b> y de los <b>Artículos 94 Parágrafo I y 95 de la Ley N° 025 "
                "del Órgano Judicial</b>, solicito respetuosamente <b>enmendar</b> dos omisiones puramente materiales advertidas en el texto "
                "y pie del Auto de Vista S.C.C. II N° 674/2.026:<br/>"
                "<b>1.</b> En el sello oficial del Libro de Tomas de Razón estampado en la parte inferior izquierda de la página 3 "
                "(<i>«Reg. a Fs. 4533 a 4535 N° 674»</i>), consignar el número exacto de <b>«Tomo N°»</b> que quedó involuntariamente en blanco.<br/>"
                "<b>2.</b> En el párrafo de <i>«VISTOS»</i> (página 1), precisar el nombre completo de la coejecutada como "
                "<b>«Claudia Daniela Drew Hurtado»</b> (en lugar de <i>«Daniela Drew Hurtado»</i>).",
                st_b,
            ),
        ]

        s += titulo("PETITORIO SIMÉTRICO Y CONGRUENTE (ART. 226 PARÁGRAFOS I, III Y IV DE LA LEY N° 439)")
        s += [
            Paragraph(
                "Por lo expuesto con el mayor respeto, encontrándome dentro de las veinticuatro (24) horas legales desde la notificación "
                "con el Auto de Vista S.C.C. II N° 674/2.026 de 26 de noviembre de 2026, <b>PIDO A VUESTRA SALA CIVIL Y COMERCIAL SEGUNDA</b> "
                "emitir Auto de Explicación, Complementación y Enmienda disponiendo:",
                st_b,
            ),
            Paragraph(
                "<b>PRIMERO.- EXPLICAR Y COMPLEMENTAR</b> el Auto de Vista S.C.C. II N° 674/2.026 respecto a los puntos <b>«Al 3»</b> y "
                "<b>«Otrosí Tercero»</b> reservados <i>«A la resolución a emitirse»</i> en el Decreto de 16 de noviembre de 2026, dejando "
                "expresamente salvado que, al no haberse aperturado la competencia del Tribunal <i>ad quem</i> en mérito al Artículo 258 del "
                "CPC, quedan <b>íntegros, incólumes y expeditos para su valoración y resolución obligatoria en primera instancia</b> el "
                "<b>Certificado Específico SEPREC N° 1199706/2026 (QR: 6MN94L5MM5)</b>, la <b>Prueba en Espejo del NUREJ 10137921</b> y la "
                "denuncia de orden público de ineficacia absoluta de mandato e impersonería sobrevenida del Banco BISA S.A. (<b>Artículos "
                "29.5, 31, 33, 76 y 165 del Código de Comercio, Artículo 432 de la Ley N° 393, Artículo 17.I de la Ley N° 025 y Artículos "
                "35.II y 106.I del CPC</b>).",
                st_b,
            ),
            Paragraph(
                "<b>SEGUNDO.- EXPLICAR Y ACLARAR</b> la calificación jurídica de la determinación de 17 de junio de 2026 (<i>«Auto N° S/N»</i> "
                "en el Vistos frente a <i>«providencia»</i> en el Considerando II), precisando asimismo que la cláusula resolutiva "
                "<i>«manteniéndose inalterable en todo lo demás»</i> deja <b>cien por ciento firmes, vigentes e intocables</b> el "
                "<b>Decreto de 13 de octubre de 2026</b> y los <b>Puntos 2, 3 y 4 del Auto Interlocutorio Simple N° 1261 de 28 de octubre "
                "de 2026 (fojas 539 y 540 del expediente principal)</b>.",
                st_b,
            ),
            Paragraph(
                "<b>TERCERO.- COMPLEMENTAR</b> la orden de devolución disponiendo que por Secretaría de Sala se remitan íntegros y foliados "
                "al Juzgado Público Civil y Comercial N° 14 todos los documentos públicos incorporados y desglosados por Decreto de 16 de "
                "noviembre de 2026 (<b>Certificado Específico SEPREC N° 1199706/2026</b>, <b>Prueba en Espejo NUREJ 10137921</b> y "
                "<b>Dictamen Pericial N° DAC-GCN/BISA-11-14/009/2026</b>, Registro SIREJ N° 18533141), dejando constancia de que no fueron "
                "objetados por el ejecutante y que la presente resolución no conlleva imposición de costas ni costos.",
                st_b,
            ),
            Paragraph(
                "<b>CUARTO.- ENMENDAR</b> las omisiones materiales completando el número de <b>«Tomo N°»</b> dejado en blanco en el sello "
                "de registro de fojas 4533 a 4535 de la página 3 y el nombre completo de la coejecutada <b>«Claudia Daniela Drew Hurtado»</b> "
                "en el Vistos.",
                st_b,
            ),
        ]

        cierre = [
            Paragraph(
                "<b>OTROSÍ ÚNICO (DOMICILIO TELEMÁTICO VINCULANTE PARA COMUNICACIÓN EN TIEMPO REAL).-</b> En cumplimiento de lo ya dispuesto "
                "por Vuestra Sala en el Auto N° 318 y Decreto de 16 de noviembre de 2026, Artículos 82 y 83 de la Ley N° 439, Ley N° 164 y "
                "Ley N° 1080, ratifico como domicilio telemático obligatorio el <b>WhatsApp N° +591 69674560</b>, la <b>Ciudadanía Digital "
                "C.I. N° 1115682 CH.</b> y el Buzón Judicial SIREJ (RPA N° 5571820JCSG), solicitando que el Auto de Explicación, "
                "Complementación y Enmienda me sea notificado de manera íntegra e inmediata por dicho medio electrónico.",
                st_b,
            ),
            Paragraph("Será Justicia.<br/>Sucre, 27 de noviembre de 2026.", st_b),
            Spacer(1, 6),
            bloque_firmas(sig_t if con_firmas else None, sig_a if con_firmas else None, "RECURRENTE EN DEFENSA MATERIAL Y TÉCNICA"),
        ]
        s.append(KeepTogether(cierre))
        return s

    out_roja = ROJA_DIR / "ENVIAR_A_LA_SALA_CIVIL_Y_COMERCIAL_SEGUNDA_SUCRE__NUREJ_10137920__EXPLICACION_COMPLEMENTACION_Y_ENMIENDA_24H_AUTO_VISTA_674_2026_BISA_A4.pdf"
    out_roja.write_bytes(build_a4_pdf_bytes(make_story(con_firmas=False), "EXPLICACION Y COMPLEMENTACION 24H AV 674/2026 NUREJ 10137920"))

    out_firmado = ROJA_REV / "RESERVADO_FIRMADO__SALA_CIVIL_2__NUREJ_10137920__EXPLICACION_COMPLEMENTACION_Y_ENMIENDA_24H_AV_674_2026_BISA_A4.pdf"
    out_firmado.write_bytes(build_a4_pdf_bytes(make_story(con_firmas=True), "EXPLICACION Y COMPLEMENTACION 24H AV 674/2026 NUREJ 10137920"))

    render_pdf_page_img(out_firmado, 1, ART_DIR / "bisa_24h_p1.png", scale=1.55)
    n_p = len(PdfReader(str(out_firmado)).pages)
    render_pdf_page_img(out_firmado, n_p, ART_DIR / "bisa_24h_plast.png", scale=1.55)
    return out_roja, out_firmado, n_p


# ==============================================================================
# 3. MEMORIAL ANTE EL JUZGADO 14° CIVIL — EJECUCIÓN PUNTOS 2 Y 3 AUTO SIMPLE 1261 (BISA 10137920)
# ==============================================================================
def build_bisa_juzgado14_auto1261(tmp: Path, sig_t: Path, sig_a: Path):
    def make_story(con_firmas: bool) -> list:
        s = [
            HRFlowable(width="100%", thickness=0.9, color=colors.black, spaceAfter=6),
            Paragraph("EXPEDIENTE / NUREJ: 10137920", st_nurej),
            Paragraph(
                "SEÑORA JUEZA PÚBLICO CIVIL Y COMERCIAL N° 14 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
                st_dest,
            ),
            Paragraph("<b>PROCESO:</b> Monitorio Ejecutivo · <b>DEMANDANTE:</b> BANCO BISA S.A. · <b>DEMANDADOS:</b> IGNACIO PASTOR TAPIA VARGAS Y CLAUDIA DANIELA DREW HURTADO.", st_meta),
            Spacer(1, 3),
            Paragraph(
                "SUMA: 1. EN CUMPLIMIENTO DEL AUTO INTERLOCUTORIO SIMPLE N° 1261 DE 28 DE OCTUBRE DE 2026 (FOJAS 539 Y 540, MANTENIDO "
                "INCÓLUME POR EL AUTO DE VISTA S.C.C. II N° 674/2.026) Y ANTE EL SILENCIO TOTAL DE BANCO BISA S.A. AL TRASLADO, EXIGE "
                "PRONUNCIAMIENTO MEDIANTE AUTO INTERLOCUTORIO MOTIVADO DECLARANDO PROBADA LA IMPERSONERÍA SOBREVENIDA DEL TESTIMONIO DE "
                "PODER N° 29/2026 CON BASE EN EL CERTIFICADO ESPECÍFICO SEPREC N° 1199706/2026 (QR: 6MN94L5MM5) Y REMISIÓN DE ANTECEDENTES "
                "AL MINISTERIO PÚBLICO POR LA FALSEDAD IDEOLÓGICA EN FOJA 513 (ARTS. 29.5, 31, 33, 76 Y 165 C.COM.; ART. 432 LEY N° 393; "
                "ARTS. 154, 210 Y 400.II CPC); "
                "2. PIDE HACER EFECTIVO EL APERCIBIMIENTO DEL PUNTO 3 DEL AUTO SIMPLE N° 1261 Y DECRETO DE 13/10/2026 APLICANDO LA PRESUNCIÓN "
                "PROBATORIA DEL ARTÍCULO 151 PARÁGRAFO II DEL CPC Y RECHAZANDO DEFINITIVAMENTE LA LIQUIDACIÓN DE BS. 87.387,28 POR "
                "OCULTAMIENTO DEL CONTRATO ORIGINAL Y DE LAS LICITACIONES DE SEGUROS (ART. 87 LEY N° 393); "
                "3. REIMPULSA DEMANDA INCIDENTAL DE ACUMULACIÓN POR PREVENCIÓN PREFERENTE RESPECTO AL JUZGADO 11° CIVIL (NUREJ 10137921, "
                "INGRESADO 5 MINUTOS DESPUÉS) CON EFECTO SUSPENSIVO AUTOMÁTICO (ART. 346.II–IV CPC) Y PROHIBICIÓN DE INNOVAR EN RESGUARDO "
                "DE LA UNIDAD DE SALUD «CLÍNICA VASER» Y DEL ESQUEMA DE PAGO VÍA FIDEICOMISO (CLÁUSULA 2.5).— OTROSÍ.",
                st_suma,
            ),
            HRFlowable(width="100%", thickness=0.5, color=colors.black, spaceAfter=8),
            Paragraph(
                "<b>DR. IGNACIO PASTOR TAPIA VARGAS</b>, con C.I. N° 1115682 CH., mayor de edad, hábil por derecho, de generales ya conocidas "
                "dentro del proceso ejecutivo <b>NUREJ N° 10137920</b>, bajo el patrocinio profesional del <b>Dr. Julio César Saavedra Gonzales "
                "(Matrícula RPA N° 5571820JCSG)</b>, ante Su Autoridad con el debido respeto expongo y pido:",
                st_b,
            ),
        ]

        s += titulo("I. RESOLUCIÓN MEDIANTE AUTO INTERLOCUTORIO DEL INCIDENTE DE IMPERSONERÍA ABIERTO EN EL PUNTO 2 DEL AUTO SIMPLE N° 1261 (FOJA 539) CON EL CERTIFICADO ESPECÍFICO SEPREC N° 1199706/2026 (QR: 6MN94L5MM5)")
        s += [
            Paragraph(
                "Habiendo quedado <b>cien por ciento firme, vigente e inalterable</b> el <b>Auto Interlocutorio Simple N° 1261 de 28 de "
                "octubre de 2026 (fojas 539 y 540)</b> —toda vez que el Auto de Vista S.C.C. II N° 674/2.026 de 26 de noviembre de 2026 se "
                "circunscribió exclusivamente al párrafo concesorio del Auto Simple N° 1262—, y habiendo vencido en silencio absoluto el "
                "traslado corrido al ejecutante en el <b>Punto 2 de la foja 539</b>, corresponde que Su Autoridad dicte <b>Auto Interlocutorio "
                "motivado (Artículos 210 y 211 de la Ley N° 439 y Artículo 128.II de la Ley N° 025)</b> declarando <b>PROBADA LA OBJECIÓN DE "
                "IMPERSONERÍA SOBREVENIDA</b> contra Juan Rodrigo Bellido Conchari y María Eugenia Romay Flores (<b>Testimonio de Poder "
                "N° 29/2026 de 06/01/2026</b>). El <b>Certificado Específico SEPREC N° 1199706/2026 de 06 de noviembre de 2026 (Trámite "
                "N° 254645/2026, QR: 6MN94L5MM5)</b> —judicializado sin objeción contraria— acredita con fe pública estatal que dentro del "
                "padrón nacional íntegro de 78 registros vigentes de representantes legales inscritos de Banco BISA S.A. no figuran inscritos "
                "ninguno de dichos mandatarios (careciendo de eficacia y oponibilidad conforme a los <b>Artículos 29 numerales 5 y 9, 31, 33, "
                "76 y 165 del Código de Comercio, Artículo 432 de la Ley N° 393 y Autos Supremos N° 1152/2016 y N° 1190/2026</b>), y que la "
                "anterior apoderada Martha Liliana Pradel Caballero causó baja registral el <b>17 de abril de 2026</b> (Cláusula 5.1 del "
                "Poder N° 185/2018), revelando además la falsedad ideológica estampada en la <b>foja 513</b> al invocar un supuesto poder "
                "inscrito de fecha «05 de mayo de 2023» (Artículos 154 y 400 Parágrafo II del CPC).",
                st_b,
            ),
        ]

        s += titulo("II. EFECTIVIZACIÓN DEL APERCIBIMIENTO DEL PUNTO 3 DEL AUTO SIMPLE N° 1261 Y RECHAZO DEFINITIVO DE LA LIQUIDACIÓN BANCARIA (ART. 151.II CPC Y ART. 87 LEY N° 393)")
        s += [
            Paragraph(
                "Vencido superabundantemente el plazo otorgado en el <b>Decreto de 13 de octubre de 2026</b> y en el <b>Punto 3 del Auto "
                "Simple N° 1261 (foja 539)</b> sin que Banco BISA S.A. haya cumplido con exhibir el contrato original de 25 de noviembre de "
                "2015, sus adendas ni los respaldos de licitación pública de seguros colectivos exigidos por el <b>Artículo 87 de la Ley "
                "N° 393 de Servicios Financieros</b> (contradiciendo incluso sus propios actos electrónicos bajo el Artículo 124 de la Ley "
                "N° 393), solicito hacer efectiva de inmediato la presunción legal prevista en el <b>Artículo 151 Parágrafo II de la Ley "
                "N° 439</b> (<i>Documentos en Poder del Adversario</i>), teniendo por exactos los datos observados por nuestra parte y "
                "<b>rechazando de manera definitiva la liquidación unilateral de Bs. 87.387,28</b> (Artículo 5.I de la Ley N° 393 y Artículo "
                "800 del Código de Comercio), manteniendo asimismo el establecimiento de la prelación hipotecaria preferente dispuesto en el "
                "<b>Punto 4 (foja 540)</b> a favor del Asiento B-4 y del Asiento B-5 de la adulta mayor de 80 años Sra. Lucía Vargas Sandoval.",
                st_b,
            ),
        ]

        s += titulo("III. ACUMULACIÓN POR PREVENCIÓN PREFERENTE DEL PROCESO CONEXO DEL JUZGADO 11° CIVIL (NUREJ 10137921) CON EFECTO SUSPENSIVO AUTOMÁTICO (ART. 346.II–IV CPC)")
        s += [
            Paragraph(
                "Constando acreditado en la Prueba en Espejo que la presente causa del Juzgado 14° Civil (<b>NUREJ 10137920</b>, ingresada el "
                "26/01/2023 a <b>hrs. 15:17</b>) goza de prevención horaria preferente respecto a la causa gemela del Juzgado 11° Civil "
                "(<b>NUREJ 10137921</b>, ingresada el mismo día a <b>hrs. 15:22:28</b>) y que ambas persiguen simultáneamente el mismo "
                "inmueble donde funciona la Unidad Productiva de Salud <b>«Clínica VASER»</b> (Licencia R.A. SEDES-CH N° 2/2025, operada por "
                "la sociedad autónoma VASER LIPO CENTER S.R.L., Art. 195 C.Com.), solicito imprimir trámite inmediato a la acumulación de "
                "procesos con el <b>efecto suspensivo automático previsto en el Artículo 346 Parágrafos II al IV del CPC</b> y disponer "
                "medida cautelar de <b>Prohibición de Innovar</b> (Artículos 317, 319, 320 inc. 4 y 336 del CPC; Artículo 4 de la Ley N° 393 "
                "y Artículos 18, 45 y 48 de la CPE), viabilizando la cancelación ordenada del saldo real depurado mediante el esquema de "
                "administración de flujos fiduciarios previsto en la propia <b>Cláusula 2.5</b> de los poderes bancarios.",
                st_b,
            ),
        ]

        s += titulo("PETITORIO SIMÉTRICO")
        s += [
            Paragraph(
                "Por lo expuesto, solicito respetuosamente a Su Autoridad emitir <b>Auto Interlocutorio motivado (Arts. 210 y 211 CPC)</b> "
                "disponiendo:<br/>"
                "<b>PRIMERO.-</b> Declarar <b>PROBADA LA IMPERSONERÍA SOBREVENIDA</b> de Juan Rodrigo Bellido Conchari y María Eugenia Romay "
                "Flores (Testimonio de Poder N° 29/2026) dentro del incidente abierto en el Punto 2 del Auto Simple N° 1261, en mérito a la "
                "prueba tasada del <b>Certificado Específico SEPREC N° 1199706/2026 (QR: 6MN94L5MM5)</b> y la falta de contestación al "
                "traslado, ordenando la remisión de antecedentes al Ministerio Público respecto a la foja 513.<br/>"
                "<b>SEGUNDO.-</b> Aplicar el apercibimiento legal del <b>Artículo 151 Parágrafo II del CPC</b> dentro del Punto 3 del Auto "
                "Simple N° 1261 y Decreto de 13/10/2026, declarando <b>RECHAZADA DEFINITIVAMENTE</b> la planilla de liquidación de Bs. "
                "87.387,28 y cumpliendo el establecimiento de prelación hipotecaria de foja 540.<br/>"
                "<b>TERCERO.-</b> Oficiar en el día al Juzgado Público Civil y Comercial N° 11 de la Capital (<b>NUREJ 10137921</b>) a "
                "efectos de la <b>acumulación por prevención preferente con efecto suspensivo inmediato (Art. 346.II–IV CPC)</b> y "
                "<b>Prohibición de Innovar</b> sobre la unidad médica Clínica VASER.",
                st_b,
            ),
        ]

        cierre = [
            Paragraph(
                "<b>OTROSÍ ÚNICO (DOMICILIO TELEMÁTICO).-</b> Ratifico domicilio procesal en Calle Colón N° 526, Planta Baja, Oficina N° 1 "
                "de Sucre; Buzón Electrónico SIREJ RPA N° 5571820JCSG; Ciudadanía Digital C.I. N° 1115682 CH. y WhatsApp +591 69674560.",
                st_b,
            ),
            Paragraph("Será Justicia.<br/>Sucre, 27 de noviembre de 2026.", st_b),
            Spacer(1, 6),
            bloque_firmas(sig_t if con_firmas else None, sig_a if con_firmas else None, "EJECUTADO EN DEFENSA MATERIAL Y TÉCNICA"),
        ]
        s.append(KeepTogether(cierre))
        return s

    out_roja = ROJA_DIR / "ENVIAR_AL_JUZGADO_14_CIVIL_SUCRE__NUREJ_10137920__EJECUCION_PUNTOS_2_Y_3_AUTO_1261_IMPERSONERIA_SEPREC_1199706_Y_ACUMULACION_J11_A4.pdf"
    out_roja.write_bytes(build_a4_pdf_bytes(make_story(con_firmas=False), "MEMORIAL JUZGADO 14 CIVIL PUNTOS 2 Y 3 AUTO 1261 NUREJ 10137920"))

    out_firmado = ROJA_REV / "RESERVADO_FIRMADO__JUZGADO_14_CIVIL__NUREJ_10137920__EJECUCION_PUNTOS_2_Y_3_AUTO_1261_IMPERSONERIA_SEPREC_1199706_A4.pdf"
    out_firmado.write_bytes(build_a4_pdf_bytes(make_story(con_firmas=True), "MEMORIAL JUZGADO 14 CIVIL PUNTOS 2 Y 3 AUTO 1261 NUREJ 10137920"))
    return out_roja, out_firmado, len(PdfReader(str(out_firmado)).pages)


def main():
    OUT_MAG.mkdir(parents=True, exist_ok=True)
    ROJA_DIR.mkdir(parents=True, exist_ok=True)
    ROJA_REV.mkdir(parents=True, exist_ok=True)
    tmp = OUT_MAG / "_tmp_v2"
    tmp.mkdir(exist_ok=True)

    sig_t = make_transparent_signature_png(SIG_TAPIA_RAW, tmp / "rgba_tapia.png")
    sig_a = make_transparent_signature_png(SIG_ABOG_RAW, tmp / "rgba_abog.png")

    f_mag_virt, f_mag_roja, n_mem_mag, n_tot_mag = build_denuncia_betty_detallada(tmp, sig_t, sig_a)
    f_bisa24_roja, f_bisa24_firm, n_bisa24 = build_bisa_24h_sala_civil_2(tmp, sig_t, sig_a)
    f_j14_roja, f_j14_firm, n_j14 = build_bisa_juzgado14_auto1261(tmp, sig_t, sig_a)

    print(f"1) MAGISTRATURA DETALLADA (NUREJ OCULTO): memorial={n_mem_mag} págs | total={n_tot_mag} págs | {f_mag_virt.stat().st_size/1024/1024:.2f} MB")
    print(f"   • Virtual firmado : {f_mag_virt}")
    print(f"   • Carpeta Roja A4 : {f_mag_roja}")
    print(f"2) BISA 24H SALA CIVIL 2 (AV 674/2026): {n_bisa24} págs | {f_bisa24_roja.stat().st_size/1024:.1f} KB")
    print(f"   • Carpeta Roja A4 : {f_bisa24_roja}")
    print(f"3) BISA JUZGADO 14 (AUTO 1261 PUNTOS 2 Y 3): {n_j14} págs | {f_j14_roja.stat().st_size/1024:.1f} KB")
    print(f"   • Carpeta Roja A4 : {f_j14_roja}")


if __name__ == "__main__":
    main()
