#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
construir_6_memoriales_saneamiento_av223_laborales.py
Genera los SEIS (6) MEMORIALES INDIVIDUALES DE SANEAMIENTO PROCESAL POR VICIOS DE ORIGEN Y OMISIONES,
INDEFENSIÓN MATERIAL DE LA PERSONA JURÍDICA «VASER LIPO CENTER S.R.L.» Y SOLICITUD DE PRIMERA CITACIÓN /
NOTIFICACIÓN VÁLIDA, sustentados en el hecho nuevo vinculante del AUTO DE VISTA N° 223/2026 de 27/11/2026
(Sala Social y Administrativa de Chuquisaca, Tomo XXXI, fs. 133–136) y del AUTO DE VISTA FIRME N° 131/2026:

  BLOQUE JUZGADO 4° DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL DE SUCRE (Dra. Olga Valda Guzmán):
    1. NUREJ 10172234 — Caso Milton Chávez Romero
    2. NUREJ 10170328 — Caso Fernanda Salazar Serrano (Causa N° 70/24, Cuerpo 3ro.)
    3. NUREJ 10110331 — Caso Marcela Ivonne Vargas Vargas (Causa N° 30/21, Cuerpo 7mo.)

  BLOQUE JUZGADO 3° DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL DE SUCRE (Dra. Grenny Bolling Viruez):
    4. NUREJ 10172236 — Caso Pedro Luis Chávez Romero (Causa N° 83/2024; sin apersonar código clonado 10172230)
    5. NUREJ 10169733 — Caso Sarah Irma Loayza Rojas (Causa N° 63/2024; sin apersonar código clonado 1010169733)
    6. NUREJ 10209417 — Caso Carla Valeria Loayza Reyes Ortiz (Causa N° 47/2026)

Salidas:
  - 6 PDFs A4 B/N limpios (margen superior 5,0 cm en Pág. 1, 4,6 cm en Pág. 2+, 3,0 cm laterales/inferior)
    en /Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS/ para impresión y firma autógrafa.
  - 6 PDFs A4 B/N firmados con pruebas esenciales (< 2 MB cada uno para SIREJ-WEB) + 6 DOCX editables +
    copia optimizada del Auto de Vista N° 223/2026 en
    /Users/kuchimac/CONSORCIO_SIREJ_MASTER/20_VICTORIA_AV223_SANEAMIENTO_6_LABORALES_02DIC2026/.
"""

import io
import json
import hashlib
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
    PageTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
)

W, H = A4
BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
ROJA_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
OUT_ROOT = BASE / "20_VICTORIA_AV223_SANEAMIENTO_6_LABORALES_02DIC2026"
OUT_FIRMADOS = OUT_ROOT / "01_PDF_A4_FIRMADOS_SIREJ_MENOR_2MB"
OUT_AUTOGRAFOS = OUT_ROOT / "02_PDF_A4_LIMPIOS_CARPETA_ROJA"
OUT_DOCX = OUT_ROOT / "03_WORD_DOCX_EDITABLES"
OUT_TEXTOS = OUT_ROOT / "04_TEXTOS_COMPLETOS_MD"
ART_DIR = Path("/Users/kuchimac/.gemini/antigravity/brain/19def921-8b17-4cef-adb9-f43dadf96909")

# Fuentes documentales verificadas en disco
P_AV223_SCAN = Path("/Users/kuchimac/Desktop/analisis ganadero/CCF_002625.pdf")
P_SEPREC_1176350 = BASE / "00_ANEXOS_QR/10110331/11__CERTIFICADO_MATRICULA_COMERCIO_SEPREC_1176350_2026_VASER_LIPO_CENTER_SRL_MARVIN_MEDRANO_QR_GX5X12Y891.pdf"
P_DOSSIER_224 = BASE / "00_ANEXOS_QR/10110331/12__DOSSIER_SEPREC_QR_VASER_LIPO_CENTER_SRL_REPRESENTANTE_LEGAL_MARVIN_GILMAR_MEDRANO_CHAMOSO_PODER_224_2026_QR_F37moRvsfJC2.pdf"
P_IM_AV131 = BASE / "02_FIRMADOS_LISTOS/INCIDENTES_DOS_CUADERNOS_10110331_28_NOV_2026/_tmp_imgs_gris/im_av131.jpg"

SIG_MARVIN = BASE / "16_DOSSIER_NULIDAD_CUADERNO_PARALELO_SARAH_LOAYZA_10169733_01DIC2026/04_FIRMAS_NITIDAS_SOCIETARIAS/sig_marvin_spotless.png"
SIG_TAPIA = BASE / "00_ANEXOS_QR/firmas_escaneadas/clean_tapia_firma_huella.png"
SIG_ABOG = BASE / "00_ANEXOS_QR/firmas_escaneadas/clean_abogado_saavedra_sello.png"

# Estilos forenses A4 (12.5 pt cuerpo, blanco/negro y escala de grises)
st_nurej_box = ParagraphStyle(
    "NB",
    fontName="Helvetica-Bold",
    fontSize=13.5,
    leading=17.0,
    alignment=TA_LEFT,
    backColor=colors.HexColor("#EFEFEF"),
    borderColor=colors.black,
    borderWidth=0.7,
    borderPadding=(5, 7, 5, 7),
    spaceAfter=8,
)
st_dest = ParagraphStyle("D", fontName="Helvetica-Bold", fontSize=13.0, leading=16.5, spaceAfter=6)
st_meta = ParagraphStyle("M", fontName="Helvetica", fontSize=11.6, leading=14.8, spaceAfter=3)
st_suma = ParagraphStyle(
    "S",
    fontName="Helvetica-Bold",
    fontSize=12.0,
    leading=15.4,
    alignment=TA_JUSTIFY,
    backColor=colors.HexColor("#F5F5F5"),
    borderColor=colors.HexColor("#444444"),
    borderWidth=0.5,
    borderPadding=(6, 7, 6, 7),
    spaceBefore=4,
    spaceAfter=8,
)
st_h = ParagraphStyle(
    "H",
    fontName="Helvetica-Bold",
    fontSize=12.4,
    leading=15.8,
    alignment=TA_LEFT,
    backColor=colors.HexColor("#EAEAEA"),
    borderPadding=(4, 6, 4, 6),
    spaceBefore=9,
    spaceAfter=5,
)
st_b = ParagraphStyle("B", fontName="Helvetica", fontSize=12.5, leading=16.4, alignment=TA_JUSTIFY, spaceAfter=6)
st_q = ParagraphStyle(
    "Q",
    parent=st_b,
    leftIndent=0.8 * cm,
    rightIndent=0.4 * cm,
    fontName="Helvetica-Oblique",
    fontSize=11.9,
    leading=15.4,
    spaceAfter=6,
)
st_cap = ParagraphStyle("C", fontName="Helvetica-Bold", fontSize=9.0, leading=11.6, alignment=TA_CENTER)
st_sig = ParagraphStyle("G", fontName="Helvetica-Bold", fontSize=9.4, leading=12.0, alignment=TA_CENTER)


def render_gray_jpg(pdf_path: Path, page_1based: int, out_jpg: Path, scale: float = 1.55, quality: int = 76, max_px: int = 1280) -> Path:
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


def prepare_sig_gray_png(src: Path, dst: Path) -> Path:
    dst_jpg = dst.with_suffix(".jpg")
    with Image.open(src) as im:
        rgba = im.convert("RGBA")
        out = Image.new("RGB", rgba.size, (255, 255, 255))
        out.paste(rgba, mask=rgba.split()[3])
        g = ImageOps.autocontrast(out.convert("L"), cutoff=1)
        if g.width > 820:
            g = g.resize((820, int(g.height * 820 / g.width)), Image.Resampling.LANCZOS)
        g.save(dst_jpg, format="JPEG", quality=80, optimize=True)
    return dst_jpg


def rl_img_fit(img_path: Path, max_w: float, max_h: float) -> RLImage:
    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = min(max_w / float(iw), max_h / float(ih))
    return RLImage(str(img_path), width=iw * ratio, height=ih * ratio)


def make_pair_nobox(img1: Path, cap1: str, img2: Path, cap2: str, max_w_cm: float = 7.1, max_h_cm: float = 7.8) -> KeepTogether:
    t = Table(
        [
            [rl_img_fit(img1, max_w_cm * cm, max_h_cm * cm), rl_img_fit(img2, max_w_cm * cm, max_h_cm * cm)],
            [Paragraph(cap1, st_cap), Paragraph(cap2, st_cap)],
        ],
        colWidths=[7.4 * cm, 7.4 * cm],
    )
    t.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, 0), "BOTTOM"),
        ("VALIGN", (0, 1), (-1, 1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 3),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ("TOPPADDING", (0, 1), (-1, 1), 3),
    ]))
    return KeepTogether([t])


def build_pdf_bytes(flowables: list, cintilla_p2: str, doc_title: str) -> bytes:
    buf = io.BytesIO()
    doc = BaseDocTemplate(buf, pagesize=A4, title=doc_title)
    # Pág. 1: 5,0 cm superior libre en blanco; 3,0 cm laterales e inferior
    f1 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 5.0 * cm - 3.0 * cm, id="f1", leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
    # Pág. 2+: 4,6 cm superior (con ~3,7 cm blanco puro arriba antes de la cintilla); 3,0 cm laterales e inferior
    f2 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 4.6 * cm - 3.0 * cm, id="f2", leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)

    def on_page(c, d):
        c.saveState()
        c.setLineWidth(0.5)
        c.setStrokeColor(colors.black)
        c.line(3.0 * cm, 2.35 * cm, W - 3.0 * cm, 2.35 * cm)
        c.setFont("Helvetica", 10.5)
        c.drawCentredString(W / 2.0, 1.75 * cm, str(d.page))
        if d.page > 1:
            c.setFont("Helvetica-Bold", 7.6)
            c.drawString(3.0 * cm, H - 4.05 * cm, cintilla_p2)
            c.line(3.0 * cm, H - 4.22 * cm, W - 3.0 * cm, H - 4.22 * cm)
        c.restoreState()

    doc.addPageTemplates([
        PageTemplate(id="P1", frames=[f1], onPage=on_page, autoNextPageTemplate="P2"),
        PageTemplate(id="P2", frames=[f2], onPage=on_page),
    ])
    doc.build(flowables)
    return buf.getvalue()


def bloque_firmas_laboral(con_firmas: bool, sig_m: Path, sig_t: Path, sig_a: Path) -> KeepTogether:
    if con_firmas:
        r1 = [rl_img_fit(sig_m, 4.7 * cm, 2.1 * cm), rl_img_fit(sig_a, 4.9 * cm, 2.1 * cm)]
        r_tapia = [rl_img_fit(sig_t, 4.6 * cm, 2.0 * cm)]
    else:
        r1 = [Spacer(4.7 * cm, 2.1 * cm), Spacer(4.9 * cm, 2.1 * cm)]
        r_tapia = [Spacer(4.6 * cm, 2.0 * cm)]

    t1 = Table(
        [
            r1,
            [
                Paragraph(
                    "LIC. MARVIN GILMAR MEDRANO CHAMOSO<br/>"
                    "C.I. N° 12740296 — REPRESENTANTE LEGAL VIGENTE<br/>"
                    "«VASER LIPO CENTER S.R.L.» (NIT / SEPREC N° 183728027)<br/>"
                    "Poder N° 224/2026 (QR: F37moRvsfJC2) · Cert. SEPREC QR: GX5X12Y891",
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
    t1.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, 0), "BOTTOM"),
        ("LINEABOVE", (0, 1), (0, 1), 0.6, colors.black),
        ("LINEABOVE", (1, 1), (1, 1), 0.6, colors.black),
        ("TOPPADDING", (0, 1), (-1, 1), 4),
        ("BOTTOMPADDING", (0, 1), (-1, 1), 6),
    ]))

    t2 = Table(
        [
            r_tapia,
            [
                Paragraph(
                    "DR. IGNACIO PASTOR TAPIA VARGAS — C.I. N° 1115682 CH.<br/>"
                    "INTERVENCIÓN AD CAUTELAM ÚNICAMENTE COMO SOCIO CUOTISTA NO ADMINISTRADOR EXCLUIDO<br/>"
                    "(Art. 195 C.Com. · SCP 0140/2019-S2 · Autos de Vista N° 131/2026 y N° 223/2026 — Sin convalidar emplazamiento societario)",
                    st_sig,
                )
            ],
        ],
        colWidths=[11.5 * cm],
    )
    t2.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, 0), "BOTTOM"),
        ("LINEABOVE", (0, 1), (0, 1), 0.6, colors.black),
        ("TOPPADDING", (0, 1), (-1, 1), 4),
    ]))
    return KeepTogether([t1, Spacer(1, 4), t2])


def build_anexo_compacto_av223_seprec(tmp: Path) -> Path:
    """Construye el Dossier Probatorio Compacto en escala de grises (< 1.1 MB) con:
       - Las 7 páginas íntegras del Auto de Vista N° 223/2026 de 27/11/2026 (Tomo XXXI, fs. 133–136)
       - Las 2 páginas del Certificado SEPREC N° 1176350/2026 (QR: GX5X12Y891)
       - Lámina de acreditación del Poder N° 224/2026 (QR SINPLU: F37moRvsfJC2) y Auto de Vista Firme N° 131/2026 (02/09/2026)
    """
    flow = []
    for pno in range(1, 8):
        jp = render_gray_jpg(P_AV223_SCAN, pno, tmp / f"av223_p{pno}.jpg", scale=1.08, quality=52, max_px=1020)
        flow.append(KeepTogether([
            Paragraph(
                f"ANEXO PROBATORIO 01 (HOJA {pno} DE 7) — AUTO DE VISTA N° 223/2026 DE 27 DE NOVIEMBRE DE 2026 "
                f"(SALA SOCIAL Y ADMINISTRATIVA DE CHUQUISACA · TOMO XXXI · FS. 133 A 136)",
                st_cap,
            ),
            Spacer(1, 4),
            rl_img_fit(jp, 14.6 * cm, 19.8 * cm),
        ]))
    for pno in (1, 2):
        jp = render_gray_jpg(P_SEPREC_1176350, pno, tmp / f"seprec1176350_p{pno}.jpg", scale=1.22, quality=58, max_px=1050)
        flow.append(KeepTogether([
            Paragraph(
                f"ANEXO PROBATORIO 02 (HOJA {pno} DE 2) — CERTIFICADO OFICIAL SEPREC N° 1176350/2026 "
                f"(MATRÍCULA Y NIT 183728027 · «VASER LIPO CENTER S.R.L.» · QR ESTATAL: GX5X12Y891)",
                st_cap,
            ),
            Spacer(1, 4),
            rl_img_fit(jp, 14.6 * cm, 19.8 * cm),
        ]))
    jp_224 = render_gray_jpg(P_DOSSIER_224, len(PdfReader(str(P_DOSSIER_224)).pages), tmp / "poder224_qr.jpg", scale=1.18, quality=56, max_px=1050)
    flow.append(KeepTogether([
        Paragraph(
            "ANEXO PROBATORIO 03 — ACREDITACIÓN CORPORATIVA Y PODER ESPECIAL N° 224/2026 "
            "(LIC. MARVIN GILMAR MEDRANO CHAMOSO · QR SINPLU: F37moRvsfJC2 · VASER LIPO CENTER S.R.L.)",
            st_cap,
        ),
        Spacer(1, 4),
        rl_img_fit(jp_224, 14.6 * cm, 19.8 * cm),
    ]))
    if P_IM_AV131.exists():
        flow.append(KeepTogether([
            Paragraph(
                "ANEXO PROBATORIO 04 — AUTO DE VISTA FIRME N° 131/2026 DE 02/09/2026 "
                "(COSA JUZGADA SOBRE ART. 195 C.COM., CESE EN 2019 BAJO PODER 149/2019 Y RECLUSIÓN SAN ROQUE)",
                st_cap,
            ),
            Spacer(1, 4),
            rl_img_fit(P_IM_AV131, 14.6 * cm, 19.8 * cm),
        ]))
    out_p = tmp / "anexo_compacto_av223_seprec_av131.pdf"
    out_p.write_bytes(build_pdf_bytes(flow, "ANEXOS DE FE PÚBLICA: AUTO DE VISTA N° 223/2026 · SEPREC QR GX5X12Y891 · AV N° 131/2026", "ANEXOS AV 223/2026"))
    return out_p


CASOS = [
    {
        "orden": 1,
        "juzgado_num": 4,
        "juzgado_dest": "SEÑORA JUEZA DE PARTIDO CUARTO DEL TRABAJO Y SEGURIDAD SOCIAL DE LA CAPITAL (SUCRE - CHUQUISACA).-",
        "prefijo_archivo": "ENVIAR_AL_JUZGADO_4_DEL_TRABAJO_SUCRE",
        "nurej": "10172234",
        "causa_corta": "Proceso Social — Reparto 27/09/2024 (488 actuados SIREJ)",
        "actor": "MILTON CHÁVEZ ROMERO (C.I. N° 7652459)",
        "slug": "MILTON_CHAVEZ",
        "cintilla": "NUREJ: 10172234 · JUZGADO 4° DEL TRABAJO SUCRE · SANEAMIENTO Y PRIMERA NOTIFICACIÓN A VASER LIPO CENTER S.R.L.",
        "caratula_defectuosa": "«CLINICA VASER LIPO CENTER» figurando erróneamente como «DDO. REPRESENTANTE: IGNACIO PASTOR TAPIA VARGAS»",
        "vicios_especificos_titulo": "II. VICIOS DE ORIGEN Y OMISIONES ESPECÍFICAS VERIFICADAS EN EL EXPEDIENTE NUREJ 10172234 (CASO MILTON CHÁVEZ ROMERO) QUE SUMIERON EN INDEFENSIÓN ABSOLUTA A «VASER LIPO CENTER S.R.L.»",
        "vicios_parrafos": [
            "<b>2.1. Admisión de demanda en septiembre de 2024 contra rótulo sin personalidad jurídica y atribución falsa de representación a quien había cesado cinco años antes (abril de 2019):</b> Conforme consta en el registro oficial del sistema SIREJ (<i>reparto de fecha 27 de septiembre de 2024 a hrs. 07:52:56, recepción a hrs. 08:52:46</i>), la demanda social de Milton Chávez Romero fue admitida y sustanciada contra la denominación informal <i>«CLINICA VASER LIPO CENTER»</i> —carente de la sigla societaria obligatoria «S.R.L.», de Matrícula de Comercio y de NIT (Artículos 36 al 52, 127 y 195 del Código de Comercio)— consignando como supuesto <i>«DDO. REPRESENTANTE: IGNACIO PASTOR TAPIA VARGAS»</i>. Sin embargo, tal como acaban de certificar con autoridad de Tribunal de Alzada del Distrito tanto el <b>Auto de Vista Firme N° 131/2026 de 02 de septiembre de 2026</b> como el flamante <b>Auto de Vista N° 223/2026 de 27 de noviembre de 2026 (Tomo XXXI, fojas 133 a 136)</b>, el Dr. Ignacio Pastor Tapia Vargas <b>cesó en la representación legal en abril de 2019</b> (Testimonio de Poder N° 149/2019, ratificado además por la Escritura Pública de Revocatoria N° 173/2022 de 15 de junio de 2022, Carátula DIRNOPLU N° 0273873), ostentando desde entonces únicamente la calidad de socio cuotista no administrador excluido de toda responsabilidad ejecutiva.",
            "<b>2.2. Omisión absoluta de citación y notificación por primera vez a la persona jurídica «VASER LIPO CENTER S.R.L.» en su representante legal inscrito en el SEPREC (2024–2026):</b> Ni al momento de la admisión en septiembre de 2024 ni durante toda la tramitación posterior hasta los últimos movimientos de 26 de noviembre, 27 de noviembre y 01 de diciembre de 2026, el Juzgado cumplió con citar o notificar a la sociedad comercial <b>VASER LIPO CENTER S.R.L. (NIT y Matrícula SEPREC N° 183728027)</b> en la persona de quien ejercía su representación legal inscrita en el SEPREC en 2024 (<b>Sr. Rolando Germán Tapia Vargas, Poder N° 149/2019, Cert. SEPREC N° 1063112/2026 QR: P06LR4CPOY</b>) ni en la persona de su actual Gerente y Representante Legal inscrito (<b>Lic. Marvin Gilmar Medrano Chamoso, Poder Especial N° 224/2026 QR: F37moRvsfJC2, Cert. SEPREC N° 1176350/2026 QR: GX5X12Y891</b>). Peor aún: en la pestaña «Lista Partes» del sistema SIREJ ni siquiera se ha vinculado hasta hoy a la razón social <i>VASER LIPO CENTER S.R.L.</i> ni a su representante legal vigente.",
            "<b>2.3. Indefensión material agravada por patrocinio infiel judicialmente comprobado (NUREJ 10121458) y conocimiento previo de la S.R.L. por los hermanos Chávez Romero (julio de 2024):</b> La indefensión de la empresa resulta doblemente evidente porque: <b>(a)</b> la precaria intervención inicial de dos fojas en primera instancia (<i>Fs. 22–23 y vlta. del testimonio</i>, donde jamás se invocó la personería de la S.R.L. ni se aportó el Poder N° 149/2019) fue producto del abandono e infidelidad procesal del exabogado Orlando Omar Palacios Terrazas, extremo hoy acreditado con autoridad de cosa juzgada mediante el <b>Auto Definitivo Firme N° 154 de 23 de octubre de 2026 (fs. 1767–1768 vlta.)</b>, las confesiones escritas de <b>fs. 1752 y fs. 1793</b> y el <b>Auto Definitivo N° 169 de 11 de noviembre de 2026 (fs. 1794)</b> del Juzgado 3° de Familia (NUREJ 10121458), destruyendo cualquier ficción de convalidación tácita (SC 0731/2010-R y SCP 0450/2012); <b>(b)</b> en el corte contable del 01 al 10 de julio de 2024 —dos meses antes de presentar esta demanda—, el hermano consanguíneo del actor, Pedro Chávez Romero, suscribió con firma y huella dactilar el <b>Reconocimiento de Deuda de 10 de julio de 2024 (fs. 396–397, Bs. 46.567,00 vencido el 28/06/2026)</b> reconociendo expresamente a <b>VASER LIPO CENTER S.R.L. (NIT 183728027)</b> y al representante Rolando Germán Tapia Vargas, probando que la omisión de demandar y citar a la S.R.L. fue deliberada; y <b>(c)</b> bajo la doctrina del <b>Estándar Jurisprudencial Más Alto (SCP 2233/2013)</b>, el nuevo <b>Auto de Vista N° 223/2026 de 27 de noviembre de 2026</b> prevalece sobre el anterior Auto de Vista N° 139/2026 (que además arrastraba el error material de citar <i>«Fs. 194–95»</i> inexistentes en un testimonio de 120 fojas), haciendo imposible trasladar cargas ejecutivas al patrimonio social sin previo saneamiento y primera notificación legal a la empresa.",
        ],
        "petitorio_especifico": (
            "ordenando <b>CITAR Y NOTIFICAR POR PRIMERA VEZ EN LEGAL FORMA A LA PERSONA JURÍDICA «VASER LIPO CENTER S.R.L.» "
            "(NIT Y MATRÍCULA SEPREC N° 183728027) EN LA PERSONA DE SU REPRESENTANTE LEGAL VIGENTE INSCRITO EN EL SEPREC, "
            "LIC. MARVIN GILMAR MEDRANO CHAMOSO</b>, con la demanda, actuaciones esenciales y cualquier pretensión liquidatoria, "
            "habilitando plazo legal íntegro para que la sociedad empleadora ejerza por primera vez su derecho constitucional a la "
            "defensa, auditoría contable del corte de julio de 2024 (conminatoria de exhibición en 72 horas bajo el Art. 151.II CPC) "
            "y oposición de excepciones y defensas sobrevinientes sin indefensión."
        ),
    },
    {
        "orden": 2,
        "juzgado_num": 4,
        "juzgado_dest": "SEÑORA JUEZA DE PARTIDO CUARTO DEL TRABAJO Y SEGURIDAD SOCIAL DE LA CAPITAL (SUCRE - CHUQUISACA).-",
        "prefijo_archivo": "ENVIAR_AL_JUZGADO_4_DEL_TRABAJO_SUCRE",
        "nurej": "10170328",
        "causa_corta": "Expediente N° 70/24 (Cuerpo 3ro.)",
        "actor": "FERNANDA SALAZAR SERRANO (C.I. N° 7524750 CH.)",
        "slug": "FERNANDA_SALAZAR",
        "cintilla": "NUREJ: 10170328 (CAUSA 70/24) · JUZGADO 4° DEL TRABAJO · SANEAMIENTO Y PRIMERA NOTIFICACIÓN A VASER LIPO CENTER S.R.L.",
        "caratula_defectuosa": "«CLINICA VASER LIPO CENTER REP. POR IGNACIO PASTOR TAPIA VARGAS»",
        "vicios_especificos_titulo": "II. VICIOS DE ORIGEN Y OMISIONES ESPECÍFICAS VERIFICADAS EN EL EXPEDIENTE NUREJ 10170328 (CAUSA N° 70/24 — FERNANDA SALAZAR SERRANO) QUE SUMIERON EN INDEFENSIÓN ABSOLUTA A «VASER LIPO CENTER S.R.L.»",
        "vicios_parrafos": [
            "<b>2.1. Mala fe de origen comprobada por Acto Propio de la demandante (10 de julio de 2024) y emplazamiento dirigido a quien no era representante legal desde abril de 2019:</b> En la Causa N° 70/24 (NUREJ 10170328), la actora Fernanda Salazar Serrano dirigió su demanda contra el rótulo carente de personalidad jurídica <i>«Clínica Vaser Lipo Center rep. por Ignacio Pastor Tapia Vargas»</i> —cinco años después de que este último cesara como representante legal en abril de 2019 conforme certifican los <b>Autos de Vista N° 131/2026 y N° 223/2026 de 27 de noviembre de 2026</b>—. Lo gravísimo es que el día <b>10 de julio de 2024</b> la propia <b>Fernanda Salazar Serrano suscribió con firma autógrafa e impresión dactilar</b> tanto el <i>Documento Privado de Reconocimiento de Deuda y Compromiso de Pago</i> por <b>Bs. 50.000,00 de capital</b> más interés convencional del 2% mensual (vencido el 01 de junio de 2026, ascendiendo a <b>Bs. 78.000,00 líquidos y exigibles</b>) como su <i>Declaración Jurada Voluntaria</i>, instrumentos en cuya Cláusula Primera reconoció expresamente la existencia de la persona jurídica <b>VASER LIPO CENTER S.R.L. (NIT 183728027)</b> y su representación legal en el Sr. <b>Rolando Germán Tapia Vargas</b>.",
            "<b>2.2. Omisión absoluta de citación y notificación por primera vez a «VASER LIPO CENTER S.R.L.» y bloqueo informático en SIREJ pese a apersonamiento formal (Cargo N° 18611738):</b> Pese a dicha verdad registral y documental, durante toda la sustanciación de la Causa N° 70/24 <b>jamás se citó ni notificó a VASER LIPO CENTER S.R.L.</b> en la persona de su representante legal inscrito en el SEPREC (ni a Rolando Germán Tapia Vargas bajo el Poder N° 149/2019, ni al actual representante Lic. Marvin Gilmar Medrano Chamoso bajo el Poder Especial N° 224/2026 y Certificado SEPREC N° 1176350/2026). Más aún, pese a haberse ingresado el apersonamiento electrónico con firma digital y códigos QR el 26 de noviembre de 2026 (<b>Cargo SIREJ-WEB N° 18611738</b>), Secretaría mantiene hasta la fecha bloqueado el acceso digital en SIREJ sin dar de alta a la razón social empleadora.",
            "<b>2.3. Resoluciones en blanco con copia mecánica de otros procesos y cercenamiento de fojas que agravan la indefensión societaria:</b> La omisión de control y saneamiento llegó al extremo de emitirse el <b>Auto sin número de 16 de junio de 2026 (<i>«AUTO N°     /2026»</i>)</b> consignando por copia mecánica en el encabezado el código ajeno <i>«NUREJ N° 10110331»</i> e insertando en su texto el nombre extraño de <i>«MILTON CHAVEZ»</i>, además del recorte de 396 fojas críticas denunciado al tramitarse la alzada concedida en el Auto N° 788/2026 de 03 de noviembre de 2026 y del patrocinio infiel acreditado en el NUREJ 10121458 (Autos Definitivos N° 154 y 169). Con el pronunciamiento vinculante del <b>Auto de Vista N° 223/2026 de 27 de noviembre de 2026</b>, queda excluido de pleno derecho el socio cuotista y evidenciado que <b>VASER LIPO CENTER S.R.L. nunca fue legalmente notificada</b> para defender su patrimonio ni oponer la extinción por compensación legal de Bs. 78.000,00.",
        ],
        "petitorio_especifico": (
            "ordenando la inmediata vinculación informática en SIREJ (Cargo N° 18611738) y disponiendo <b>CITAR Y NOTIFICAR POR PRIMERA "
            "VEZ EN LEGAL FORMA A «VASER LIPO CENTER S.R.L.» (NIT Y MATRÍCULA SEPREC N° 183728027) EN LA PERSONA DE SU REPRESENTANTE LEGAL "
            "VIGENTE, LIC. MARVIN GILMAR MEDRANO CHAMOSO</b>, con la demanda y actuados esenciales de la Causa N° 70/24, habilitando "
            "plazo legal nuevo e íntegro para ejercer su defensa institucional y sustanciar la excepción/defensa sobreviniente de "
            "compensación legal y judicial por el crédito líquido y vencido de <b>Bs. 78.000,00</b> (Arts. 363–370 CC y Art. 128.III CPC), "
            "sin perjuicio de la alzada concedida en el Auto N° 788/2026."
        ),
    },
    {
        "orden": 3,
        "juzgado_num": 4,
        "juzgado_dest": "SEÑORA JUEZA DE PARTIDO CUARTO DEL TRABAJO Y SEGURIDAD SOCIAL DE LA CAPITAL (SUCRE - CHUQUISACA).-",
        "prefijo_archivo": "ENVIAR_AL_JUZGADO_4_DEL_TRABAJO_SUCRE",
        "nurej": "10110331",
        "causa_corta": "Causa N° 30/21 (Cuerpo 7mo. — Ejecución del Auto de Vista N° 223/2026 de 27/11/2026)",
        "actor": "MARCELA IVONNE VARGAS VARGAS (C.I. N° 7487951 CH.)",
        "slug": "MARCELA_VARGAS",
        "cintilla": "NUREJ: 10110331 (CAUSA 30/21) · JUZGADO 4° DEL TRABAJO · CUMPLIMIENTO AV 223/2026, SANEAMIENTO Y 1ª NOTIFICACIÓN S.R.L.",
        "caratula_defectuosa": "«CLINICA VACER LIPO CENTER / CLINICA VASER LIPO CENTER» persiguiendo indebidamente con apremio al socio cuotista",
        "vicios_especificos_titulo": "II. CUMPLIMIENTO INMEDIATO DEL AUTO DE VISTA N° 223/2026 DE 27/11/2026 Y DENUNCIA AUTÓNOMA DE «VASER LIPO CENTER S.R.L.» SOBRE VICIOS DE ORIGEN Y OMISIONES QUE DEJARON A LA EMPRESA SIN PRIMERA NOTIFICACIÓN VÁLIDA",
        "vicios_parrafos": [
            "<b>2.1. Ejecución inmediata e incondicional del Punto 2 del Auto de Vista N° 223/2026 dictado en esta misma Causa N° 30/21 (NUREJ 10110331):</b> En fecha <b>27 de noviembre de 2026</b>, la Sala Social y Administrativa de Chuquisaca pronunció dentro de este mismo proceso el <b>Auto de Vista N° 223/2026 (Libro de Tomas de Razón Tomo XXXI, fojas 133 a 136)</b>, revocando parcialmente los Autos Interlocutorios N° 769/2026 de 26 de octubre de 2026 (fs. 1390 y vta.) y N° 808/2026 de 10 de noviembre de 2026 (fs. 1407 y vta.), disponiendo la <b>exclusión definitiva de la persona natural Dr. Ignacio Pastor Tapia Vargas de toda medida de ejecución y apremio corporal</b> (dejando sin efecto la orden de apremio y el pase a despacho del memorial de fs. 1380) y ordenando que toda actuación se reconduzca exclusivamente hacia la sociedad empleadora <b>VASER LIPO CENTER S.R.L. (NIT y Matrícula SEPREC N° 183728027)</b> a través de su representante legal vigente inscrito en el SEPREC, <b>Lic. Marvin Gilmar Medrano Chamoso</b>.",
            "<b>2.2. Vicios de origen y omisiones que colocaron a la persona jurídica autónoma «VASER LIPO CENTER S.R.L.» en estado de indefensión por falta absoluta de notificación en su órgano de representación inscrito:</b> Al asumir ahora la Sala Social que toda reconducción debe dirigirse contra <b>VASER LIPO CENTER S.R.L.</b> representada por <b>Marvin Gilmar Medrano Chamoso</b>, comparece de manera directa e independiente la propia sociedad comercial (Art. 120 <i>in fine</i> CPT) —dejando expresa reserva constitucional de Cosa Juzgada Aparente bajo la SCP 0450/2012 y de Acción de Amparo Constitucional respecto al numeral 1 del Auto de Vista N° 223/2026— para denunciar que: <b>(a)</b> cuando se presentó la demanda el <b>27 de julio de 2021</b> (Cargo N° 8144010), el Dr. Ignacio Pastor Tapia Vargas <b>ya había cesado como representante legal hacía más de dos años (abril de 2019, Testimonio de Poder N° 149/2019, ratificado por Escritura Pública de Revocatoria N° 173/2022)</b>, habiéndose omitido citar al representante legal inscrito en el SEPREC Sr. Rolando Germán Tapia Vargas y habiendo mediado además patrocinio infiel judicialmente comprobado en el NUREJ 10121458 (Autos Definitivos N° 154 y 169); y <b>(b)</b> hasta el día de hoy 02 de diciembre de 2026, <b>VASER LIPO CENTER S.R.L. representada por el Lic. Marvin Gilmar Medrano Chamoso NUNCA FUE DADA DE ALTA EN LA LISTA DE PARTES DEL SISTEMA SIREJ NI FUE NOTIFICADA POR PRIMERA VEZ</b> con una sola planilla o liquidación girada legalmente a nombre de su razón social exacta <i>«VASER LIPO CENTER S.R.L.»</i> con <b>NIT 183728027</b>.",
            "<b>2.3. Imposibilidad legal, contable y tributaria de intimar a la S.R.L. sin saneamiento previo y sin primera notificación formal con apertura de plazo de defensa (Arts. 36–52 C.Com., Art. 66.11 Ley N° 2492 y Art. 400.II CPC):</b> La planilla de fs. 838 (Bs. 111.426,31) fue emitida contra el nombre comercial inexistente <i>«Clínica Vaser Lipo Center»</i> sin sigla societaria S.R.L. ni NIT, lo que impide cualquier registro en Libros Diario, Mayor y Balances o bancarización ASFI/SIN bajo pena de reparo tributario y responsabilidad gerencial (Art. 165 C.Com.). Por consiguiente, antes de emitir cualquier conminatoria contra el patrimonio social, Su Autoridad tiene el deber inexcusable (Art. 17.I Ley N° 025) de <b>sanear subjetiva, informática y contablemente el proceso y NOTIFICAR POR PRIMERA VEZ A VASER LIPO CENTER S.R.L. en la persona del Lic. Marvin Gilmar Medrano Chamoso</b> con las actuaciones y liquidación depurada, habilitando plazo legal íntegro para que la empresa ejerza su defensa, auditoría contable y oposición/retención sobreviniente fundada en el <b>Sobreseimiento Penal Firme y Ejecutoriado de 12 de octubre de 2026 (CUD 101102012300920, daño civil resarcible de Bs. 93.128,86)</b> y en la <b>Resolución Fiscal de Rechazo de 14 de julio de 2026 (CUD 101102012600364)</b>, manteniendo asimismo el trámite de la segunda alzada pendiente (Cargo SIREJ N° 18551905).",
        ],
        "petitorio_especifico": (
            "disponiendo en cumplimiento del <b>Auto de Vista N° 223/2026 de 27/11/2026</b> la cancelación definitiva de toda orden o "
            "trámite de apremio, allanamiento o habilitación de días y horas inhábiles contra el socio cuotista Dr. Ignacio Pastor Tapia "
            "Vargas o en la dirección inexistente Calle Colón N° 2056 (Autos N° 769/2026, N° 808/2026, memorial de fs. 1380 y Auto en "
            "blanco de 27/11/2026), el alta inmediata en SIREJ de <b>«VASER LIPO CENTER S.R.L.» (NIT/SEPREC N° 183728027)</b> y, "
            "habiéndose demostrado que <b>LA EMPRESA NO FUE CITADA NI NOTIFICADA NUNCA</b> quedando en <b>INDEFENSIÓN ABSOLUTA</b>, "
            "ordenando <b>SANEAMIENTO INTEGRAL DE OBRADOS Y QUE SE CITE Y NOTIFIQUE POR PRIMERA VEZ EN LEGAL FORMA AL REPRESENTANTE LEGAL "
            "VIGENTE DE LA EMPRESA, LIC. MARVIN GILMAR MEDRANO CHAMOSO</b> (en su domicilio registral SEPREC de Calle Colón N° 526, Planta "
            "Baja, Oficina N° 1; Art. 127 CPT y Arts. 74.II y 75.III CPC), con la demanda, actuaciones y liquidaciones depuradas con su "
            "razón social y NIT, abriendo plazo legal íntegro para asumir defensa sin indefensión, auditoría contable y oposición/retención "
            "sobreviniente derivada del sobreseimiento firme (CUD 101102012300920), bajo reserva de la SCP 0450/2012."
        ),
    },
    {
        "orden": 4,
        "juzgado_num": 3,
        "juzgado_dest": "SEÑORA JUEZA DE PARTIDO TERCERO DEL TRABAJO Y SEGURIDAD SOCIAL DE LA CAPITAL (SUCRE - CHUQUISACA).-",
        "prefijo_archivo": "ENVIAR_AL_JUZGADO_3_DEL_TRABAJO_SUCRE",
        "nurej": "10172236",
        "causa_corta": "Causa Social N° 83/2024 (idexpediente SIREJ: 395860 — Prohibido apersonar en código clonado 10172230)",
        "actor": "PEDRO LUIS CHÁVEZ ROMERO (C.I. N° 7852525)",
        "slug": "PEDRO_CHAVEZ",
        "cintilla": "NUREJ LEGÍTIMO: 10172236 (CAUSA 83/2024) · JUZGADO 3° DEL TRABAJO · SANEAMIENTO Y 1ª NOTIFICACIÓN A VASER LIPO CENTER S.R.L.",
        "caratula_defectuosa": "«CLINICA VASER LIPO» consignando como «DDO. REPRESENTANTE: IGNACIO PASTOR TAPIA VARGAS»",
        "vicios_especificos_titulo": "II. VICIOS DE ORIGEN Y OMISIONES ESPECÍFICAS VERIFICADAS EN EL EXPEDIENTE NUREJ 10172236 (CAUSA N° 83/2024 — PEDRO LUIS CHÁVEZ ROMERO) QUE SUMIERON EN INDEFENSIÓN ABSOLUTA A «VASER LIPO CENTER S.R.L.»",
        "vicios_parrafos": [
            "<b>2.1. Admisión de demanda el 27 de septiembre de 2024 contra rótulo mutilado «CLINICA VASER LIPO» pese a que el propio actor reconoció por escrito con huella dactilar a «VASER LIPO CENTER S.R.L.» el 10 de julio de 2024 (fs. 396–397):</b> Conforme al registro oficial del servidor SIREJ (<i>idexpediente=395860, reparto de 27/09/2024 a hrs. 08:16:55</i>), la demanda de Pedro Luis Chávez Romero fue admitida contra la denominación truncada e inexistente <i>«CLINICA VASER LIPO»</i> y contra <i>«IGNACIO PASTOR TAPIA VARGAS»</i> como supuesto representante, no obstante que: <b>(a)</b> el Dr. Tapia Vargas había cesado como representante legal <b>cinco años y cinco meses antes (abril de 2019, Poder N° 149/2019 y Revocatoria N° 173/2022)</b>, tal como acaban de establecer de modo vinculante para este Juzgado 3° su propio Tribunal Superior —la Sala Social y Administrativa de Chuquisaca— en el <b>Auto de Vista Firme N° 131/2026 de 02/09/2026</b> y en el reciente <b>Auto de Vista N° 223/2026 de 27 de noviembre de 2026 (Tomo XXXI, fs. 133–136)</b>; y <b>(b)</b> apenas dos meses antes de demandar, el propio <b>Pedro Luis Chávez Romero suscribió con firma e impresión dactilar el Reconocimiento de Deuda de 10 de julio de 2024 (fs. 396–397, por Bs. 46.567,00 más 2% mensual, vencido el 28/06/2026)</b> a favor de <b>VASER LIPO CENTER S.R.L. (NIT 183728027)</b> representada por <b>Rolando Germán Tapia Vargas (Poder N° 149/2019)</b>.",
            "<b>2.2. Omisión absoluta de citar y notificar por primera vez a «VASER LIPO CENTER S.R.L.» en su representante legal inscrito en el SEPREC y anomalías que consolidaron su indefensión:</b> Durante toda la tramitación de la Causa N° 83/2024, el Juzgado 3° omitió por completo citar o notificar a la verdadera persona jurídica <b>VASER LIPO CENTER S.R.L. (Matrícula SEPREC y NIT N° 183728027)</b> tanto en la persona de Rolando Germán Tapia Vargas (Poder N° 149/2019, Cert. SEPREC N° 1063112/2026 QR: P06LR4CPOY) como en la de su actual representante legal inscrito <b>Lic. Marvin Gilmar Medrano Chamoso (Poder N° 224/2026 QR: F37moRvsfJC2, Cert. SEPREC N° 1176350/2026 QR: GX5X12Y891)</b>.",
            "<b>2.3. Nulidad radical sobrevenida de todo intento de apremio o cobro sin primera notificación societaria:</b> La falta de saneamiento derivó el <b>16 de octubre de 2026</b> en la emisión en solo 446 segundos de dos autos sin número contradictorios (<i>idseg=18436331 a hrs. 14:00:20</i> excluyendo a terceros frente a <i>idseg=18436344 a hrs. 14:07:46</i> ordenando apremio corporal en blanco por Bs. 253.564,14 bajo el código inexistente <i>«10172230» id:-999</i>, que no se convalida ni apersona), sumado a la supresión entre fs. 159 y 160 y al salto correlativo de 602 números en el Auto N° 636 de 13/11/2026. Con el mandato vertical del <b>Auto de Vista N° 223/2026 de 27 de noviembre de 2026</b> —que prohíbe ejecutar o apremiar al socio cuotista (Art. 195 C.Com. y SCP 0140/2019-S2) y reconoce como único representante legal inscrito a Marvin Gilmar Medrano Chamoso—, resulta constitucionalmente imposible afectar el patrimonio de <b>VASER LIPO CENTER S.R.L.</b> sin antes <b>sanear los vicios de origen y notificar por primera vez a la empresa</b>.",
        ],
        "petitorio_especifico": (
            "dejando definitivamente sin efecto toda orden de apremio o medida contra el socio cuotista Dr. Ignacio Pastor Tapia Vargas "
            "(incluido cualquier acto girado bajo el código inexistente 10172230), dando de alta en la Lista de Partes del único expediente "
            "legítimo <b>NUREJ 10172236</b> a <b>«VASER LIPO CENTER S.R.L.» (NIT/SEPREC N° 183728027)</b> representada por el "
            "<b>Lic. Marvin Gilmar Medrano Chamoso</b>, y ordenando <b>CITAR Y NOTIFICAR POR PRIMERA VEZ EN LEGAL FORMA A DICHA EMPRESA</b> "
            "con la demanda y piezas procesales válidas para que ejerza su derecho constitucional a la defensa y oponga la compensación del "
            "crédito líquido vencido de <b>fs. 396–397 (Bs. 46.567,00 más intereses)</b>, sin perjuicio de las alzadas e incidentes en trámite."
        ),
    },
    {
        "orden": 5,
        "juzgado_num": 3,
        "juzgado_dest": "SEÑORA JUEZA DE PARTIDO TERCERO DEL TRABAJO Y SEGURIDAD SOCIAL DE LA CAPITAL (SUCRE - CHUQUISACA).-",
        "prefijo_archivo": "ENVIAR_AL_JUZGADO_3_DEL_TRABAJO_SUCRE",
        "nurej": "10169733",
        "causa_corta": "Causa Social N° 63/2024 (idexpediente SIREJ: 391955 — Prohibido apersonar en código clonado 1010169733)",
        "actor": "SARAH IRMA LOAYZA ROJAS",
        "slug": "SARAH_LOAYZA",
        "cintilla": "NUREJ LEGÍTIMO: 10169733 (CAUSA 63/2024) · JUZGADO 3° DEL TRABAJO · SANEAMIENTO Y 1ª NOTIFICACIÓN A VASER LIPO CENTER S.R.L.",
        "caratula_defectuosa": "«CLINICA VASER LIPO CENTER» e «IGNACIO PASTOR TAPIA VARGAS» como codemandado personal",
        "vicios_especificos_titulo": "II. VICIOS DE ORIGEN Y OMISIONES ESPECÍFICAS VERIFICADAS EN EL EXPEDIENTE NUREJ 10169733 (CAUSA N° 63/2024 — SARAH IRMA LOAYZA ROJAS) QUE SUMIERON EN INDEFENSIÓN ABSOLUTA A «VASER LIPO CENTER S.R.L.»",
        "vicios_parrafos": [
            "<b>2.1. Admisión de demanda el 15 de agosto de 2024 omitiendo la razón social «VASER LIPO CENTER S.R.L.» y emplazando a quien había cesado como representante legal más de cinco años antes (abril de 2019):</b> Según los registros del servidor oficial SIREJ (<i>idexpediente=391955, recepción de demanda N° 13945350 de 15/08/2024 a hrs. 18:33:49</i>), el proceso Causa N° 63/2024 se abrió contra el rótulo comercial sin personalidad jurídica <i>«CLINICA VASER LIPO CENTER»</i> y contra la persona natural <i>«IGNACIO PASTOR TAPIA VARGAS»</i>, pese a que este último cesó en la representación legal en <b>abril de 2019</b> (Testimonio de Poder N° 149/2019 y Escritura Pública de Revocatoria N° 173/2022) conforme acaban de certificar con fuerza vinculante vertical la Sala Social y Administrativa de Chuquisaca tanto en el <b>Auto de Vista Firme N° 131/2026 de 02/09/2026</b> como en el nuevo <b>Auto de Vista N° 223/2026 de 27 de noviembre de 2026 (Tomo XXXI, fs. 133–136)</b>, y pese a que la actora conocía perfectamente la personalidad societaria al haber suscrito reconocimiento de deuda por <b>Bs. 163.305,00 (fs. 393–395)</b>.",
            "<b>2.2. Ausencia total de «VASER LIPO CENTER S.R.L.» en la Lista de Partes y falta absoluta de primera citación o notificación a sus representantes legales inscritos en SEPREC:</b> Ni el anterior representante legal inscrito en el SEPREC en agosto de 2024 (<b>Sr. Rolando Germán Tapia Vargas, Poder N° 149/2019, Cert. SEPREC N° 1063112/2026 QR: P06LR4CPOY</b>) ni el actual representante legal vigente (<b>Lic. Marvin Gilmar Medrano Chamoso, Poder Especial N° 224/2026 QR: F37moRvsfJC2, Cert. SEPREC N° 1176350/2026 QR: GX5X12Y891</b>) fueron jamás citados ni notificados por primera vez con la demanda ni con actuación alguna; constando objetivamente en la extracción informática de <i>idexpediente=391955</i> que la sociedad comercial <b>VASER LIPO CENTER S.R.L. (NIT 183728027)</b> ni siquiera figura registrada en la Lista de Partes.",
            "<b>2.3. Indefensión societaria agravada por autos sin número, truncamiento a «NUREJ: 10», código clonado de diez dígitos «1010169733» y apremio ilegal contra el socio cuotista:</b> Sobre ese vicio de origen se superpusieron seis decretos con encabezado mutilado a <i>«NUREJ: 10»</i>, autos en blanco que alteraron el código a diez dígitos (<i>1010169733, id:-999</i>, que jamás se convalida) y el auto en blanco de 16 de octubre de 2026 que pretendió ordenar apremio por Bs. 545.156,63 contra el socio cuotista en contradicción frontal con el Auto de Compulsa N° 20/2026 de 09/10/2026. Hoy, bajo la doctrina vinculante del <b>Auto de Vista N° 223/2026 de 27 de noviembre de 2026</b>, queda fulminada toda coerción contra el socio cuotista (Art. 195 C.Com. y SCP 0140/2019-S2) y demostrada la obligación ineludible de <b>sanear la causa desde sus vicios de origen y notificar por primera vez a VASER LIPO CENTER S.R.L.</b> a través de su representante inscrito en el SEPREC.",
        ],
        "petitorio_especifico": (
            "dejando definitivamente sin efecto toda orden de apremio (incluida la de 16/10/2026 por Bs. 545.156,63) o multa contra el socio "
            "cuotista Dr. Ignacio Pastor Tapia Vargas y todo acto bajo el código adulterado 1010169733, incorporando en la Lista de Partes "
            "del único expediente legítimo <b>NUREJ 10169733</b> a <b>«VASER LIPO CENTER S.R.L.» (NIT/SEPREC N° 183728027)</b> representada "
            "por el <b>Lic. Marvin Gilmar Medrano Chamoso</b>, y ordenando <b>CITAR Y NOTIFICAR POR PRIMERA VEZ EN LEGAL FORMA A LA SOCIEDAD "
            "EMPLEADORA</b> con la demanda y piezas válidas para que ejerza sin indefensión su derecho a la defensa y oponga la compensación "
            "de la deuda reconocida de <b>Bs. 163.305,00 (fs. 393–395)</b>, sin perjuicio de las alzadas e incidentes en curso."
        ),
    },
    {
        "orden": 6,
        "juzgado_num": 3,
        "juzgado_dest": "SEÑORA JUEZA DE PARTIDO TERCERO DEL TRABAJO Y SEGURIDAD SOCIAL DE LA CAPITAL (SUCRE - CHUQUISACA).-",
        "prefijo_archivo": "ENVIAR_AL_JUZGADO_3_DEL_TRABAJO_SUCRE",
        "nurej": "10209417",
        "causa_corta": "Causa Social N° 47/2026 (idexpediente SIREJ: 447836)",
        "actor": "CARLA VALERIA LOAYZA REYES ORTIZ",
        "slug": "CARLA_LOAYZA",
        "cintilla": "NUREJ: 10209417 (CAUSA 47/2026) · JUZGADO 3° DEL TRABAJO · SANEAMIENTO Y 1ª NOTIFICACIÓN A VASER LIPO CENTER S.R.L.",
        "caratula_defectuosa": "Rótulo comercial sin sigla S.R.L. contra socio cuotista, excluyendo expresamente el 04/11/2026 al representante inscrito en SEPREC",
        "vicios_especificos_titulo": "II. VICIOS DE ORIGEN Y OMISIONES EXPRESAS EN EL EXPEDIENTE NUREJ 10209417 (CAUSA N° 47/2026 — CARLA VALERIA LOAYZA REYES ORTIZ) DEMOLIDOS POR EL AUTO DE VISTA N° 223/2026 DE 27 DE NOVIEMBRE DE 2026",
        "vicios_parrafos": [
            "<b>2.1. Vicio de origen al tramitar en pleno año 2026 un juicio laboral contra quien cesó en 2019, desoyendo de fojas 25 a 32 las certificaciones del SEPREC y la propia confesión espontánea de la actora (Cargo SIREJ N° 18529351):</b> En esta Causa N° 47/2026 —iniciada siete años después de abril de 2019—, Su Autoridad dictó el <b>Auto sin número de 26 de agosto de 2026</b> rechazando las excepciones previas de falta de personería y legitimación pasiva pese a reconocer materialmente de <b>fojas 25 a 32</b> la presencia del Certificado SEPREC (fs. 28), del Testimonio de Poder N° 149/2019 (fs. 25–27 y 29–31) y del Certificado de Estructura Orgánica (fs. 32), e incluso pese a que la propia demandante Carla Valeria Loayza Reyes Ortiz confesó espontáneamente en la página 1, párrafo 2 de su memorial de 09 de noviembre de 2026 (<b>Cargo SIREJ N° 18529351</b>, Art. 157.III CPC) la existencia diferenciada de <i>«la persona jurídica de su clínica y su representante legal»</i>.",
            "<b>2.2. Indefensión absoluta provocada directamente por el Decreto de 04 de noviembre de 2026 y el Auto N° 638 de 13 de noviembre de 2026 frente al Auto de Vista N° 223/2026 de la Sala Social:</b> Lejos de citar o notificar por primera vez a la sociedad empleadora <b>VASER LIPO CENTER S.R.L. (NIT y Matrícula SEPREC N° 183728027)</b>, este Juzgado emitió el <b>Decreto de 04 de noviembre de 2026</b> (con encabezado mutilado a <i>«NUREJ: 10»</i>, reiterado en el <b>Auto N° 638 de 13/11/2026</b>) declarando textualmente que <i>«el Sr. Marvin Gilmar Medrano Chamoso, no es parte del presente proceso»</i>, manteniendo bloqueada a la empresa en SIREJ, negando audiencias Zoom oportunamente pedidas (Cargo N° 18297950), concediendo alzadas en ilegal efecto diferido e imponiendo una multa inconstitucional de Bs. 1.000 (Auto N° 639, impugnado en 19 horas con Cargo N° 18563088). Pues bien: el día <b>27 de noviembre de 2026</b>, el superior jerárquico directo de este despacho —la <b>Sala Social y Administrativa de Chuquisaca</b>— acaba de dictar el <b>Auto de Vista N° 223/2026 (Tomo XXXI, fojas 133 a 136)</b> estableciendo exactamente lo contrario: que <b>Ignacio Pastor Tapia Vargas cesó en 2019 y queda excluido por ser socio cuotista no administrador (Art. 195 C.Com. y SCP 0140/2019-S2), y que la representación legal vigente inscrita en el SEPREC de «VASER LIPO CENTER S.R.L.» recae legítimamente en MARVIN GILMAR MEDRANO CHAMOSO (Poder Especial N° 224/2026 y Certificado SEPREC N° 1176350/2026)</b>.",
            "<b>2.3. Consecuencia jurídica ineludible — Nulidad/saneamiento por indefensión total de la empresa jamás citada ni admitida a defenderse:</b> Si el socio cuotista carece de representación legal desde 2019 y el verdadero representante legal inscrito en el SEPREC (<b>Lic. Marvin Gilmar Medrano Chamoso</b>, reconocido expresamente por la Sala Social en el Auto de Vista N° 223/2026) nunca fue citado con la demanda y además fue expulsado del proceso el 04/11/2026, entonces <b>VASER LIPO CENTER S.R.L. jamás fue oída ni notificada válidamente desde la foja 1</b>, configurándose el vicio absoluto e inconvalidable de indefensión previsto en los Artículos 115.II, 117.I y 119.II de la CPE, Artículo 17.I de la Ley N° 025 y Artículos 105.II y 106.I del CPC.",
        ],
        "petitorio_especifico": (
            "dejando sin efecto por <i>contrario imperio</i> y saneamiento procesal el Decreto de 04 de noviembre de 2026, el Auto N° 638 "
            "en cuanto desconoce la personería societaria y toda actuación tramitada en indefensión de la empresa, disponiendo la exclusión "
            "inmediata del socio cuotista Dr. Ignacio Pastor Tapia Vargas conforme a los <b>Autos de Vista N° 131/2026 y N° 223/2026</b>, "
            "el alta inmediata en SIREJ de <b>«VASER LIPO CENTER S.R.L.» (NIT/SEPREC N° 183728027)</b> y ordenando <b>CITAR Y NOTIFICAR POR "
            "PRIMERA VEZ EN LEGAL FORMA A DICHA PERSONA JURÍDICA EN LA PERSONA DE SU REPRESENTANTE LEGAL VIGENTE, LIC. MARVIN GILMAR "
            "MEDRANO CHAMOSO</b>, con la demanda y piezas iniciales para que conteste, oponga excepciones y produzca prueba con plenitud "
            "de garantías constitucionales (manteniendo firmes y sin renuncia alguna las compulsas, quejas y apelaciones en curso, incluidos "
            "los Cargos N° 18563088 y 18611718)."
        ),
    },
]


def build_memorial_story(
    c: dict,
    con_firmas: bool,
    im_av223_p6: Path,
    im_av223_p7: Path,
    im_seprec_p1: Path,
    im_seprec_p2: Path,
    sig_m: Path,
    sig_t: Path,
    sig_a: Path,
) -> tuple[list, str]:
    es_j3 = c["juzgado_num"] == 3
    efecto_alzada = (
        "EN EL EFECTO DEVOLUTIVO INMEDIATO (ARTS. 130 Y 205 CPT; ARTS. 259 NUM. 2 Y 260 PARÁGRAFOS I Y II CPC, "
        "PROHIBIÉNDOSE EL ILEGAL EFECTO DIFERIDO)"
        if es_j3
        else "EN EL EFECTO DEVOLUTIVO INMEDIATO (ART. 205 CPT Y ART. 259 NUM. 2 CPC)"
    )

    suma_txt = (
        f"SUMA SIMÉTRICA NUMERADA (ARTS. 69 Y 210 DE LA LEY N° 439 POR REMISION DEL ART. 252 DEL CPT): "
        f"1. AL AMPARO DEL HECHO NUEVO Y PRECEDENTE VINCULANTE VERTICAL DEL AUTO DE VISTA N° 223/2026 DE 27 DE NOVIEMBRE DE 2026 "
        f"(SALA SOCIAL Y ADMINISTRATIVA DE CHUQUISACA, TOMO XXXI, FOJAS 133 A 136) CONCORDANTE CON EL AUTO DE VISTA FIRME N° 131/2026 "
        f"DE 02 DE SEPTIEMBRE DE 2026, LA SCP 0140/2019-S2 Y EL ARTÍCULO 195 DEL CÓDIGO DE COMERCIO, APERSONA FORMALMENTE EN CUALQUIER "
        f"ESTADO DE LA CAUSA (ART. 120 IN FINE CPT) A LA PERSONA JURÍDICA EMPLEADORA «VASER LIPO CENTER S.R.L.» (MATRÍCULA SEPREC Y NIT "
        f"N° 183728027 · QR: GX5X12Y891) REPRESENTADA POR SU GERENTE Y APODERADO VIGENTE LIC. MARVIN GILMAR MEDRANO CHAMOSO (PODER "
        f"ESPECIAL N° 224/2026 · QR SINPLU: F37moRvsfJC2) Y EXIGE LA EXCLUSIÓN INMEDIATA Y DEFINITIVA DEL SOCIO CUOTISTA NO ADMINISTRADOR "
        f"DR. IGNACIO PASTOR TAPIA VARGAS; "
        f"2. HACE CONSTAR Y ACREDITA QUE CON EL PROPIO AUTO DE VISTA N° 223/2026 Y LAS CERTIFICACIONES PÚBLICAS DEL SEPREC QUEDARON "
        f"PLENA, OBJETIVA Y JUDICIALMENTE DEMOSTRADOS LOS VICIOS DE ORIGEN Y LAS OMISIONES DE EMPLAZAMIENTO (PÁGS. 5 A 7 DEL FALLO DE "
        f"ALZADA: «LA JUEZA A QUO INCURRIÓ EN ERROR AL DESESTIMAR SIN DISTINCIÓN ALGUNA LAS OBSERVACIONES SOBRE LA REPRESENTACIÓN "
        f"LEGAL»), QUEDANDO COMPROBADO QUE «VASER LIPO CENTER S.R.L.» ENTRÓ Y PERMANECE EN INDEFENSIÓN MATERIAL ABSOLUTA AL NO HABER "
        f"SIDO JAMÁS CITADA NI NOTIFICADA EN LA PERSONA DE SUS REPRESENTANTES LEGALES INSCRITOS DESDE 2019 (PODER N° 149/2019, "
        f"REVOCATORIA N° 173/2022 Y PODER N° 224/2026); "
        f"3. EN CONSECUENCIA, AL HABER QUEDADO DEMOSTRADO QUE LA EMPRESA «VASER LIPO CENTER S.R.L.» NO FUE CITADA NI NOTIFICADA NUNCA "
        f"Y QUE POR ELLO SE ENCUENTRA EN INDEFENSIÓN ABSOLUTA, EXIGE SANEAMIENTO PROCESAL INTEGRAL DE OFICIO (ARTS. 410.II, 115.II, 117.I "
        f"Y 119.II CPE; ART. 17.I LEY N° 025; ART. 127 CPT; ARTS. 5, 74.II, 75.III, 105.II, 106.I, 107.III A CONTRARIO SENSU, 226.II, "
        f"227 Y 253.II CPC) ORDENANDO QUE SE CITE Y NOTIFIQUE POR PRIMERA VEZ AL REPRESENTANTE LEGAL VIGENTE DE LA EMPRESA, LIC. MARVIN "
        f"GILMAR MEDRANO CHAMOSO, CON RECURSO DE REPOSICIÓN ATEMPORAL Y APELACIÓN ALTERNATIVA EN SUBSIDIO {efecto_alzada}.— OTROSÍES "
        f"CON PRUEBA ÍNTEGRA ADJUNTA."
    )

    exordio_txt = (
        f"<b>1. «VASER LIPO CENTER S.R.L.»</b>, sociedad comercial de responsabilidad limitada legalmente constituida al amparo del "
        f"Código de Comercio (Decreto Ley N° 14379) como persona jurídica autónoma e independiente (ajena a las Asociaciones Accidentales "
        f"del Consorcio empresarial), inscrita en el Servicio Plurinacional de Registro de Comercio (Ley N° 1398) con <b>Matrícula de "
        f"Comercio SEPREC y NIT N° 183728027</b>, Capital Social de Bs. 1.355.200,00 y domicilio legal y comercial en <b>Calle Colón "
        f"N° 526, Planta Baja, Oficina N° 1 de esta ciudad de Sucre</b>, representada única y legítimamente por su Gerente y Representante "
        f"Legal vigente inscrito en el SEPREC, <b>LIC. MARVIN GILMAR MEDRANO CHAMOSO</b>, mayor de edad, hábil por derecho, con Cédula de "
        f"Identidad N° <b>12740296</b>, en mérito al <b>Testimonio de Poder Especial N° 224/2026 de 08 de septiembre de 2026</b> "
        f"(Notaría de Fe Pública N° 11 de Sucre, <b>Código QR SINPLU/DIRNOPLU: F37moRvsfJC2</b>) y al <b>Certificado Oficial de "
        f"Actualización de Matrícula de Comercio SEPREC N° 1176350/2026 de 22 de septiembre de 2026</b> (Trámite N° 222854/2026, "
        f"<b>Código de Seguridad QR: GX5X12Y891</b>), actuando en estricta sucesión legal, administrativa y registral al anterior "
        f"representante inscrito desde abril de 2019, <b>Sr. Rolando Germán Tapia Vargas</b> (C.I. N° 3625110 CH., Testimonio de Poder "
        f"N° 149/2019, Certificado Histórico SEPREC N° 1063112/2026, <b>QR: P06LR4CPOY</b>), en ejercicio directo del derecho irrestricto "
        f"de apersonamiento en cualquier momento del proceso consagrado por el <b>Artículo 120 <i>in fine</i> del Código Procesal del "
        f"Trabajo</b>; e interviniendo únicamente <i>ad cautelam</i> el <b>2. DR. IGNACIO PASTOR TAPIA VARGAS</b> (C.I. N° 1115682 CH.), "
        f"bajo reserva expresa e incondicional del velo societario y de su exclusión personal ya declarada por la Sala Social en los "
        f"<b>Autos de Vista N° 131/2026 y N° 223/2026</b> (Art. 195 C.Com., Escritura Pública de Revocatoria N° 173/2022 DIRNOPLU "
        f"N° 0273873 y SCP 0140/2019-S2, sin asumir legitimación pasiva ni convalidar emplazamiento societario alguno); ambos bajo el "
        f"patrocinio profesional del <b>DR. JULIO CÉSAR SAAVEDRA GONZALES (Matrícula RPA N° 5571820JCSG — ICACH N° 4582)</b>, dentro del "
        f"proceso social <b>NUREJ: {c['nurej']} ({c['causa_corta']})</b> seguido a instancia de <b>{c['actor']}</b>, ante Su Autoridad "
        f"con el debido respeto comparecemos, denunciamos vicios de origen y omisiones que causan indefensión a la empresa y pedimos "
        f"saneamiento procesal y primera notificación legal:"
    )

    cap1_titulo = (
        "I. HECHO NUEVO JUDICIAL Y PRECEDENTE RECTOR VINCULANTE DEL AUTO DE VISTA N° 223/2026 DE 27 DE NOVIEMBRE DE 2026 "
        "(SALA SOCIAL Y ADMINISTRATIVA DE CHUQUISACA, TOMO XXXI, FS. 133 A 136): EXCLUSIÓN DEL SOCIO CUOTISTA Y RECONOCIMIENTO "
        "OFICIAL DEL ÚNICO REPRESENTANTE LEGAL INSCRITO EN EL SEPREC"
    )
    cap1_p1 = (
        "<b>1.1. Pronunciamiento expreso del Tribunal de Alzada Laboral de Chuquisaca de fecha 27 de noviembre de 2026:</b> "
        "Ponemos en conocimiento formal de Su Autoridad como documento público judicial sobreviniente (Artículos 128 Parágrafo III, "
        "148 Parágrafo I y 150 de la Ley N° 439, aplicables por supletoriedad del Artículo 252 del Código Procesal del Trabajo) el "
        "<b>Auto de Vista N° 223/2026 de fecha 27 de noviembre de 2026</b>, emitido por la <b>Sala Social, Administrativa, Contenciosa "
        "y Contenciosa Administrativa del Tribunal Departamental de Justicia de Chuquisaca</b> (Vocal Relator: Lic. Rodrigo Erick Miranda "
        "Flores y Vocal: Dra. M. Isabel Ruiz Hassenteufel, registrado en el Libro de Tomas de Razón Tomo XXXI, fojas 133 a 136), el cual "
        "—ratificando la doctrina ya sentada en el <b>Auto de Vista Firme N° 131/2026 de 02 de septiembre de 2026</b>— estableció con "
        "claridad meridiana en su <b>Considerando III.3 (páginas 5 y 6)</b> y en su <b>Por Tanto numeral 2 (páginas 6 y 7)</b> dos "
        "verdades jurídicas e históricas de orden público mercantil y constitucional:"
    )
    cap1_q1 = (
        "«En el caso concreto, conforme se tiene acreditado por la documentación pública registral emanada del Servicio Plurinacional de "
        "Registro de Comercio (SEPREC) —Certificado de Actualización de Matrícula de Comercio N° 1176350/2026, Testimonio de Poder "
        "N° 149/2019 y Testimonio de Poder N° 224/2026— así como por lo ya razonado por esta misma Sala Social en el Auto de Vista "
        "N° 131/2026 de 2 de septiembre de 2026, la unidad económica demandada corresponde a la sociedad comercial <b>VASER LIPO CENTER "
        "S.R.L.</b> (Matrícula y NIT N° 183728027), <b>en la cual Ignacio Pastor Tapia Vargas cesó en sus funciones de representación "
        "legal en la gestión 2019, ostentando únicamente la condición de socio cuotista no administrador, recayendo la representación "
        "legal vigente en Marvin Gilmar Medrano Chamoso</b>.»<br/>"
        "«POR TANTO: (...) <b>2. DISPONER la exclusión de la persona natural Ignacio Pastor Tapia Vargas de las medidas de ejecución y "
        "apremio corporal en su condición acreditada de socio cuotista no administrador (art. 195 del Código de Comercio y SCP "
        "0140/2019-S2)</b>, dejando sin efecto la orden de librar mandamiento de apremio en su contra y debiendo la Jueza a quo dirigir "
        "las conminatorias y actos de ejecución forzosa contra <b>VASER LIPO CENTER S.R.L. a través de su representante legal vigente "
        "inscrito en el SEPREC, Marvin Gilmar Medrano Chamoso</b> (o quien ejerza legalmente dicha representación conforme a registro "
        "público actualizado).»"
    )
    cap1_p2 = (
        "<b>1.2. LOS VICIOS DE ORIGEN Y LAS OMISIONES YA QUEDARON PLENA Y JUDICIALMENTE DEMOSTRADOS (PLENA FE PROBATORIA — ARTS. 1287 Y "
        "1289 DEL CÓDIGO CIVIL Y ART. 148.I DEL CPC):</b> Dejamos expresa y categórica constancia de que los vicios de origen y las "
        "omisiones de emplazamiento que aquí invocamos <b>NO constituyen meras alegaciones unilaterales pendientes de averiguación, sino "
        "HECHOS PLENA, OBJETIVA Y JUDICIALMENTE DEMOSTRADOS</b> por el propio Tribunal de Alzada Laboral del Distrito en el <b>Auto de "
        "Vista N° 223/2026 (páginas 5, 6 y 7, donde declara textualmente que <i>«la Jueza a quo incurrió en error al desestimar sin "
        "distinción alguna las observaciones sobre la representación legal»</i>)</b> en conjunción con la fe pública registral del SEPREC:<br/>"
        "<b>• Primer vicio demostrado:</b> Quedó demostrado con autoridad judicial que el único empleador y sujeto pasivo con personalidad "
        "propia es la sociedad comercial <b>VASER LIPO CENTER S.R.L. (Matrícula y NIT N° 183728027)</b>, y jamás un rótulo informal sin "
        f"sigla societaria ni la persona natural de un cuotista ({c['caratula_defectuosa']}).<br/>"
        "<b>• Segundo vicio demostrado:</b> Quedó demostrado judicialmente que el <b>Dr. Ignacio Pastor Tapia Vargas cesó en la "
        "representación legal en la gestión 2019 (Poder N° 149/2019 y Revocatoria N° 173/2022)</b>, por lo que toda citación, notificación "
        "o intimación dirigida a él entre 2021 y 2026 recayó sobre quien carecía de mandato societario.<br/>"
        "<b>• Tercer vicio demostrado:</b> Quedó demostrado judicialmente que la representación legal inscrita en el SEPREC correspondió "
        "sucesivamente a <b>Rolando Germán Tapia Vargas (Poder N° 149/2019)</b> y hoy a <b>Marvin Gilmar Medrano Chamoso (Poder N° "
        "224/2026 y Certificado SEPREC N° 1176350/2026)</b>.<br/>"
        "<b>• Cuarto vicio y omisión demostrada en el propio expediente y en SIREJ:</b> Quedó demostrado por simple constatación material "
        "de obrados que <b>«VASER LIPO CENTER S.R.L.» NUNCA FUE CITADA NI NOTIFICADA POR PRIMERA VEZ</b> a través de ninguno de sus "
        "representantes legales inscritos en el SEPREC, quedando comprobada de pleno derecho la <b>indefensión absoluta de la empresa</b>."
    )

    cap3_titulo = (
        "III. FUNDAMENTACIÓN CONSTITUCIONAL, MERCANTIL Y PROCESAL DEL DEBER OBLIGATORIO DE SANEAMIENTO DE OFICIO (ART. 17.I LEY N° 025) "
        "Y DE PRACTICAR LA PRIMERA CITACIÓN / NOTIFICACIÓN LEGAL A LA EMPRESA SIN PRECLUSIÓN (ARTS. 115.II, 117.I Y 410.II CPE)"
    )
    cap3_p1 = (
        "<b>3.1. Supremacía normativa de la Constitución, de la Ley N° 025 y del Código de Comercio sobre ritualismos preconstitucionales "
        "(Art. 410.II CPE):</b> El Código Procesal del Trabajo (D.L. N° 16896 de 1979) no puede interpretarse jamás para suprimir la "
        "personalidad jurídica diferenciada de una Sociedad de Responsabilidad Limitada (<b>Artículos 5, 25, 29 numeral 5, 31, 36 al 52, "
        "76, 125, 127, 133, 165 y 195 del Código de Comercio; Ley N° 1398 del SEPREC; Artículo 52 del Código Civil</b>) ni la fe pública "
        "digital verificable por código QR en tres segundos (<b>Artículo 78.I de la Ley N° 164 y Artículo 148.III del CPC</b>). Conforme "
        "al <b>Artículo 127 del CPT</b> concordante con los <b>Artículos 74 Parágrafo II y 75 Parágrafo III del CPC</b> (por remisión del "
        "Art. 252 CPT), la citación y emplazamiento de una persona jurídica debe practicarse inexcusablemente en la persona de su "
        "<b>representante legal debidamente registrado</b>: notificar a un socio cuotista cuyo poder cesó en abril de 2019 y fue "
        "revocado por Escritura Pública N° 173/2022 equivale jurídicamente a <b>falta absoluta de citación y notificación a la sociedad "
        "empleadora</b>."
    )
    cap3_p2 = (
        "<b>3.2. Inexistencia de preclusión ni de cosa juzgada válida frente a la indefensión absoluta de la persona jurídica jamás "
        "notificada (SC 1845/2004-R, SC 0731/2010-R, SCP 0450/2012, SCP 0427/2013, SCP 0807/2017-S2 y SCP 0684/2023-S4):</b> El "
        "Tribunal Constitucional Plurinacional ha sentado jurisprudencia uniforme y vinculante (Art. 203 CPE) estableciendo que <i>no "
        "existe preclusión ni convalidación frente a actos que lesionan el núcleo esencial del derecho a la defensa y colocan a la "
        "parte en indefensión material</i> (<b>Artículos 5, 105 Parágrafo II, 106 Parágrafo I y 107 Parágrafo III <i>a contrario sensu</i> "
        "del CPC</b>), y que toda resolución o ejecución apoyada en vicios de emplazamiento o indefensión configura mera <b>«cosa juzgada "
        "aparente» (SCP 0450/2012)</b>, revisable y saneable de oficio o a petición de parte en cualquier estado del proceso —inclusive "
        "en ejecución— mediante el deber imperativo de saneamiento del <b>Artículo 17 Parágrafo I de la Ley N° 025 del Órgano Judicial</b> "
        "y los mecanismos de corrección y <b>Reposición Atemporal con Apelación Alternativa de los Artículos 226 Parágrafo II, 227, "
        "253 Parágrafo II y 254 de la Ley N° 439</b>. Pretender hoy redirigir o ejecutar obligaciones sobre el patrimonio de "
        "<b>VASER LIPO CENTER S.R.L.</b> sin haberla notificado jamás a través de su representante legal inscrito violaría de modo "
        "directo el <b>Artículo 117 Parágrafo I de la CPE</b> (<i>«Ninguna persona puede ser condenada sin haber sido oída y juzgada "
        "previamente en un debido proceso»</i>)."
    )

    pet_titulo = "IV. PETITORIO SIMÉTRICO Y RECURSO DE REPOSICIÓN ATEMPORAL CON APELACIÓN EN SUBSIDIO"
    pet_intro = (
        "Por todo lo expuesto y documentalmente acreditado con fe pública estatal y judicial, al amparo de los Artículos 14.III, 23.I, "
        "24, 115.II, 117.I, 119.II, 180.I, 203 y 410.II de la Constitución Política del Estado; Artículos 15, 16 y 17 Parágrafo I de la "
        "Ley N° 025; Artículos 29.5, 31, 36–52, 127, 165 y 195 del Código de Comercio y Ley N° 1398; Artículo 120 <i>in fine</i> y 205 "
        "del Código Procesal del Trabajo; y Artículos 5, 105.II, 106.I, 107.III, 210, 211, 226.II, 227, 253.II y 254 de la Ley N° 439, "
        "solicitamos a Su Autoridad dictar <b>AUTO INTERLOCUTORIO MOTIVADO Y NUMERADO EN EL LIBRO DE TOMAS DE RAZÓN</b> (prohibiéndose "
        "simples decretos evasivos o autos en blanco), disponiendo:"
    )
    pet_1 = (
        f"<b>PRIMERO (APERSONAMIENTO SOCIETARIO ATEMPORAL Y EXCLUSIÓN DEFINITIVA DEL SOCIO CUOTISTA BAJO LOS AUTOS DE VISTA N° 131/2026 "
        f"Y N° 223/2026).-</b> Tener por legalmente apersonada en el proceso <b>NUREJ {c['nurej']}</b>, en cualquier estado de la causa "
        f"(Art. 120 <i>in fine</i> CPT), a la sociedad comercial empleadora <b>«VASER LIPO CENTER S.R.L.» (Matrícula SEPREC y NIT "
        f"N° 183728027 · QR: GX5X12Y891)</b> representada exclusivamente por su Gerente y Apoderado vigente <b>Lic. Marvin Gilmar "
        f"Medrano Chamoso (C.I. N° 12740296 · Poder Especial N° 224/2026 QR: F37moRvsfJC2)</b>; y en acatamiento vinculante del "
        f"<b>Auto de Vista N° 223/2026 de 27 de noviembre de 2026</b> y del <b>Auto de Vista Firme N° 131/2026</b>, disponer la "
        f"<b>EXCLUSIÓN INMEDIATA Y DEFINITIVA de la persona natural Dr. Ignacio Pastor Tapia Vargas</b> (socio cuotista no administrador "
        f"desde abril de 2019, Art. 195 C.Com. y SCP 0140/2019-S2) de toda medida ejecutiva, retención o mandamiento de apremio corporal."
    )
    pet_2 = (
        f"<b>SEGUNDO (TENER POR PLENA Y JUDICIALMENTE DEMOSTRADOS LOS VICIOS DE ORIGEN, LAS OMISIONES Y LA INDEFENSIÓN DE LA EMPRESA).-</b> "
        f"Tener por <b>PLENA, OBJETIVA Y JUDICIALMENTE DEMOSTRADOS</b> —conforme al propio <b>Auto de Vista N° 223/2026 de 27/11/2026</b> "
        f"y a las certificaciones con código QR del SEPREC (Arts. 1287 y 1289 CC y Art. 148.I y III CPC)— los vicios de origen y las "
        f"omisiones de orden público expuestos en los Capítulos I y II, dejando establecido que <b>«VASER LIPO CENTER S.R.L.» jamás fue "
        f"citada ni notificada</b> en la persona de sus representantes legales inscritos en el SEPREC desde abril de 2019 (Rolando Germán "
        f"Tapia Vargas bajo Poder N° 149/2019 ni Marvin Gilmar Medrano Chamoso bajo Poder N° 224/2026), encontrándose comprobado su "
        f"estado de indefensión material absoluta."
    )
    pet_3 = (
        f"<b>TERCERO (POR INDEFENSIÓN DE LA EMPRESA JAMÁS NOTIFICADA: SANEAMIENTO PROCESAL Y QUE SE CITE Y NOTIFIQUE POR PRIMERA VEZ AL "
        f"REPRESENTANTE LEGAL).-</b> Estando judicialmente demostrado que <b>LA EMPRESA «VASER LIPO CENTER S.R.L.» NO FUE CITADA NI "
        f"NOTIFICADA NUNCA</b> y que por esa omisión entró en <b>INDEFENSIÓN ABSOLUTA</b>, disponer el inmediato <b>SANEAMIENTO PROCESAL "
        f"INTEGRAL DE OBRADOS</b> (Art. 17.I Ley N° 025; Art. 127 CPT; Arts. 74.II, 75.III, 105.II, 106.I, 226.II y 227 CPC), "
        f"{c['petitorio_especifico']}"
    )
    pet_4 = (
        f"<b>CUARTO (REPOSICIÓN ATEMPORAL Y APELACIÓN ALTERNATIVA EN SUBSIDIO).-</b> Para el supuesto de existir cualquier providencia o "
        f"auto simple contrario y en caso de negativa total o parcial a cualquiera de los puntos precedentes, dejamos formalmente "
        f"interpuesto <b>RECURSO DE REPOSICIÓN ATEMPORAL BAJO ALTERNATIVA EXPRESA DE APELACIÓN</b> (Arts. 253.II y 254 CPC; Art. 205 CPT), "
        f"solicitando que ante eventual denegatoria se conceda de inmediato la alzada {efecto_alzada} para ante la Sala Social y "
        f"Administrativa del Tribunal Departamental de Justicia de Chuquisaca."
    )

    otrosi_1 = (
        "<b>OTROSÍ PRIMERO (PRUEBA DOCUMENTAL PRECONSTITUIDA SOBREVINIENTE CON VALIDACIÓN ÓPTICA QR — ART. 78.I LEY N° 164 Y ART. "
        "148.III CPC).-</b> Acompañamos en calidad de prueba documental pública de verificación inmediata: "
        "<b>(1) Auto de Vista N° 223/2026 de 27 de noviembre de 2026</b> (Sala Social y Administrativa de Chuquisaca, Tomo XXXI, fojas "
        "133 a 136, en sus 7 páginas útiles); "
        "<b>(2) Certificado Oficial de Actualización de Matrícula SEPREC N° 1176350/2026 de 22/09/2026</b> de «VASER LIPO CENTER S.R.L.» "
        "(NIT y Matrícula 183728027, <b>Código QR: GX5X12Y891</b>) y acreditación del <b>Testimonio de Poder Especial N° 224/2026</b> a "
        "favor del Lic. Marvin Gilmar Medrano Chamoso (<b>QR SINPLU: F37moRvsfJC2</b>), en sucesión registral al Poder N° 149/2019 "
        "(Cert. SEPREC N° 1063112/2026, <b>QR: P06LR4CPOY</b>) y Escritura Pública de Revocatoria N° 173/2022 (Carátula DIRNOPLU "
        "N° 0273873); y "
        "<b>(3) Auto de Vista Firme N° 131/2026 de 02 de septiembre de 2026</b> (Sala Social y Administrativa de Chuquisaca, fojas 327 a "
        "329 vuelta), protestando arrimar o exhibir los demás antecedentes referidos que ya obran en archivos judiciales del Distrito."
    )
    otrosi_2 = (
        "<b>OTROSÍ SEGUNDO (ALTA INFORMÁTICA EN SIREJ REACT, DOMICILIO PROCESAL Y NOTIFICACIÓN TELEMÁTICA OBLIGATORIA).-</b> Exigimos "
        "ordenar a Secretaría la inmediata vinculación en la tabla «Lista Partes» y «Casillero» de SIREJ React de la razón social "
        "<b>«VASER LIPO CENTER S.R.L.» (NIT 183728027)</b>, de su representante legal <b>Lic. Marvin Gilmar Medrano Chamoso (C.I. "
        "12740296)</b> y del abogado patrocinante <b>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG)</b> con entrega "
        "de clave <i>Web-ID</i> (Arts. 94.I y 95 Ley N° 025; SCP 0114/2025-S2), señalando domicilio procesal físico en <b>Calle Colón "
        "N° 526, Planta Baja, Oficina N° 1 de Sucre</b> y domicilio telemático obligatorio en las líneas de <b>WhatsApp +591 69674560 y "
        "+591 76123237</b>, Buzón Judicial <b>RPA N° 5571820JCSG</b> y Ciudadanía Digital."
    )

    story = [
        Paragraph(
            f"EXPEDIENTE / NUREJ: {c['nurej']} — {c['causa_corta'].upper()}<br/>"
            f"VICIOS DE ORIGEN Y OMISIONES JUDICIALMENTE DEMOSTRADOS (AUTO DE VISTA N° 223/2026) · SANEAMIENTO Y 1ª NOTIFICACIÓN A «VASER LIPO CENTER S.R.L.»",
            st_nurej_box,
        ),
        Paragraph(c["juzgado_dest"], st_dest),
        Paragraph(
            f"<b>DEMANDANTE:</b> {c['actor']} · <b>SOCIEDAD EMPLEADORA QUE COMPARECE:</b> «VASER LIPO CENTER S.R.L.» "
            f"(NIT y Matrícula SEPREC N° 183728027) · <b>REPRESENTANTE LEGAL VIGENTE:</b> LIC. MARVIN GILMAR MEDRANO CHAMOSO "
            f"(C.I. N° 12740296 · Poder N° 224/2026 QR: F37moRvsfJC2).",
            st_meta,
        ),
        Paragraph(suma_txt, st_suma),
        Paragraph(exordio_txt, st_b),
        Paragraph(cap1_titulo, st_h),
        Paragraph(cap1_p1, st_b),
        Paragraph(cap1_q1, st_q),
        make_pair_nobox(
            im_av223_p6,
            "Auto de Vista N° 223/2026 (27/11/2026, Pág. 6 / fs. 135 vta.): Excluye a Ignacio Pastor Tapia Vargas (cesó en 2019, socio cuotista Art. 195 C.Com.)",
            im_av223_p7,
            "Auto de Vista N° 223/2026 (27/11/2026, Pág. 7 / fs. 136, Tomo XXXI): Reconoce a Marvin Gilmar Medrano Chamoso como representante inscrito en SEPREC",
            max_w_cm=7.0,
            max_h_cm=7.4,
        ),
        Spacer(1, 5),
        Paragraph(cap1_p2, st_b),
        Paragraph(c["vicios_especificos_titulo"], st_h),
    ]
    for vp in c["vicios_parrafos"]:
        story.append(Paragraph(vp, st_b))

    story += [
        make_pair_nobox(
            im_seprec_p1,
            "Certificado SEPREC N° 1176350/2026 (Hoja 1): Personalidad jurídica propia de «VASER LIPO CENTER S.R.L.» (Matrícula y NIT 183728027)",
            im_seprec_p2,
            "Certificado SEPREC N° 1176350/2026 (Hoja 2 — QR: GX5X12Y891): Vigencia registral verificable en línea en 3 segundos (Art. 78.I Ley N° 164)",
            max_w_cm=7.0,
            max_h_cm=7.2,
        ),
        Spacer(1, 5),
        Paragraph(cap3_titulo, st_h),
        Paragraph(cap3_p1, st_b),
        Paragraph(cap3_p2, st_b),
        Paragraph(pet_titulo, st_h),
        Paragraph(pet_intro, st_b),
        Paragraph(pet_1, st_b),
        Paragraph(pet_2, st_b),
        Paragraph(pet_3, st_b),
        Paragraph(pet_4, st_b),
        Paragraph("OTROSÍES", st_h),
        Paragraph(otrosi_1, st_b),
    ]

    cierre = [
        Paragraph(otrosi_2, st_b),
        Paragraph("Será Estricta Justicia.<br/>Sucre, 02 de diciembre de 2026.", st_b),
        Spacer(1, 4),
        bloque_firmas_laboral(con_firmas, sig_m, sig_t, sig_a),
    ]
    story.append(KeepTogether(cierre))

    # Construir texto íntegro Markdown para persistencia 100% en cerebro_sirej.db y DOCX
    import re
    def strip_tags(s: str) -> str:
        s = s.replace("<br/>", "\n")
        return re.sub(r"<[^>]+>", "", s)

    bloques_md = [
        f"# MEMORIAL DE SANEAMIENTO PROCESAL Y PRIMERA NOTIFICACIÓN — NUREJ {c['nurej']} ({c['actor']})",
        f"**DESTINATARIO:** {c['juzgado_dest']}",
        f"**EXPEDIENTE / NUREJ:** {c['nurej']} ({c['causa_corta']})",
        f"**SUMA:** {strip_tags(suma_txt)}",
        "---",
        strip_tags(exordio_txt),
        f"## {cap1_titulo}",
        strip_tags(cap1_p1),
        f"> {strip_tags(cap1_q1)}",
        strip_tags(cap1_p2),
        f"## {c['vicios_especificos_titulo']}",
        *[strip_tags(vp) for vp in c["vicios_parrafos"]],
        f"## {cap3_titulo}",
        strip_tags(cap3_p1),
        strip_tags(cap3_p2),
        f"## {pet_titulo}",
        strip_tags(pet_intro),
        strip_tags(pet_1),
        strip_tags(pet_2),
        strip_tags(pet_3),
        strip_tags(pet_4),
        "## OTROSÍES",
        strip_tags(otrosi_1),
        strip_tags(otrosi_2),
        "Será Estricta Justicia.\nSucre, 02 de diciembre de 2026.",
        "LIC. MARVIN GILMAR MEDRANO CHAMOSO (C.I. 12740296 — Rep. Legal VASER LIPO CENTER S.R.L. NIT/SEPREC 183728027)\n"
        "DR. JULIO CÉSAR SAAVEDRA GONZALES (Abogado Patrocinante — RPA N° 5571820JCSG)\n"
        "DR. IGNACIO PASTOR TAPIA VARGAS (C.I. 1115682 CH. — Intervención ad cautelam como Socio Cuotista Excluido Art. 195 C.Com.)",
    ]
    return story, "\n\n".join(bloques_md)


def export_docx_if_available(md_text: str, out_docx: Path):
    try:
        from docx import Document
        from docx.shared import Cm, Pt
        from docx.enum.text import WD_ALIGN_PARAGRAPH
    except Exception:
        return
    doc = Document()
    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Cm(4.6)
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
        elif b.startswith("> "):
            p.paragraph_format.left_indent = Cm(0.8)
            run = p.add_run(b[2:].strip())
            run.italic = True
            run.font.name = "Arial"
            run.font.size = Pt(11.8)
        else:
            run = p.add_run(b)
            if b.startswith("**") or b.startswith("SUMA") or b.startswith("PRIMERO") or b.startswith("SEGUNDO") or b.startswith("TERCERO") or b.startswith("CUARTO"):
                run.bold = True
            run.font.name = "Arial"
            run.font.size = Pt(12.5)
    doc.save(str(out_docx))


def main():
    for d in (ROJA_DIR, OUT_FIRMADOS, OUT_AUTOGRAFOS, OUT_DOCX, OUT_TEXTOS):
        d.mkdir(parents=True, exist_ok=True)
    tmp = OUT_ROOT / "_tmp_build"
    tmp.mkdir(parents=True, exist_ok=True)

    # Guardar copia permanente optimizada en B/N de las 7 págs útiles del Auto de Vista N° 223/2026
    av223_clean_flow = []
    for pno in range(1, 8):
        jp = render_gray_jpg(P_AV223_SCAN, pno, tmp / f"master_av223_p{pno}.jpg", scale=1.6, quality=76)
        av223_clean_flow.append(rl_img_fit(jp, 14.8 * cm, 21.2 * cm))
    p_av223_master = BASE / "00_ANEXOS_QR/10110331/00_ESTRELLA_AUTO_DE_VISTA_223_2026_27_NOV_2026_REVOCA_Y_EXCLUYE_SOCIO_CUOTISTA_MARVIN_MEDRANO_SRL.pdf"
    p_av223_master.parent.mkdir(parents=True, exist_ok=True)
    p_av223_master.write_bytes(build_pdf_bytes(av223_clean_flow, "AUTO DE VISTA N° 223/2026 DE 27/11/2026 · SALA SOCIAL CHUQUISACA · TOMO XXXI", "AUTO DE VISTA 223/2026"))
    (OUT_ROOT / p_av223_master.name).write_bytes(p_av223_master.read_bytes())

    # Láminas incrustadas en los memoriales y firmas en escala de grises
    im_av223_p6 = render_gray_jpg(P_AV223_SCAN, 6, tmp / "plate_av223_p6.jpg", scale=1.55, quality=78)
    im_av223_p7 = render_gray_jpg(P_AV223_SCAN, 7, tmp / "plate_av223_p7.jpg", scale=1.55, quality=78)
    im_seprec_p1 = render_gray_jpg(P_SEPREC_1176350, 1, tmp / "plate_seprec_p1.jpg", scale=1.55, quality=78)
    im_seprec_p2 = render_gray_jpg(P_SEPREC_1176350, 2, tmp / "plate_seprec_p2.jpg", scale=1.55, quality=78)

    sig_m = prepare_sig_gray_png(SIG_MARVIN, tmp / "sig_m.png")
    sig_t = prepare_sig_gray_png(SIG_TAPIA, tmp / "sig_t.png")
    sig_a = prepare_sig_gray_png(SIG_ABOG, tmp / "sig_a.png")

    p_anexo_compacto = build_anexo_compacto_av223_seprec(tmp)
    anexo_rd = PdfReader(str(p_anexo_compacto))

    resumen = []
    all_md_parts = []

    for c in CASOS:
        fname_base = (
            f"{c['prefijo_archivo']}__NUREJ_{c['nurej']}__{c['slug']}_"
            f"SANEAMIENTO_VICIOS_ORIGEN_INDEFENSION_EMPRESA_Y_PRIMERA_NOTIFICACION_AV223_2026_A4.pdf"
        )
        fname_firmado = (
            f"{c['orden']:02d}_{c['prefijo_archivo']}__NUREJ_{c['nurej']}__{c['slug']}_"
            f"SANEAMIENTO_Y_PRIMERA_NOTIFICACION_AV223_2026_FIRMADO_CON_PRUEBAS_A4.pdf"
        )

        # 1) Ejemplar limpio A4 en Carpeta Roja CON TODA LA PRUEBA ADJUNTA INTEGRADA (Memorial 11 págs + Prueba AV 223/2026 íntegra 7 págs + SEPREC QR + Poder 224 + AV 131 = 22 págs)
        st_limpio, md_full = build_memorial_story(
            c, False, im_av223_p6, im_av223_p7, im_seprec_p1, im_seprec_p2, sig_m, sig_t, sig_a
        )
        bytes_limpio_mem = build_pdf_bytes(st_limpio, c["cintilla"], f"SANEAMIENTO CON PRUEBA NUREJ {c['nurej']}")
        mem_limpio_rd = PdfReader(io.BytesIO(bytes_limpio_mem))
        w_roja = PdfWriter()
        for pg in mem_limpio_rd.pages:
            w_roja.add_page(pg)
        for pg in anexo_rd.pages:
            w_roja.add_page(pg)
        p_roja = ROJA_DIR / fname_base
        with p_roja.open("wb") as fh:
            w_roja.write(fh)
        (OUT_AUTOGRAFOS / fname_base).write_bytes(p_roja.read_bytes())

        # 2) Ejemplar virtual firmado + Anexo Compacto (AV 223/2026 íntegro 7 págs + SEPREC QR + AV 131/2026) < 2 MB
        st_firm, _ = build_memorial_story(
            c, True, im_av223_p6, im_av223_p7, im_seprec_p1, im_seprec_p2, sig_m, sig_t, sig_a
        )
        bytes_firm_mem = build_pdf_bytes(st_firm, c["cintilla"], f"SANEAMIENTO FIRMADO NUREJ {c['nurej']}")
        mem_rd = PdfReader(io.BytesIO(bytes_firm_mem))
        w = PdfWriter()
        for pg in mem_rd.pages:
            w.add_page(pg)
        for pg in anexo_rd.pages:
            w.add_page(pg)
        p_firm = OUT_FIRMADOS / fname_firmado
        with p_firm.open("wb") as fh:
            w.write(fh)

        # 3) DOCX editable y Markdown completo
        p_md = OUT_TEXTOS / f"{c['orden']:02d}_NUREJ_{c['nurej']}_{c['slug']}_COMPLETO.md"
        p_md.write_text(md_full, encoding="utf-8")
        p_docx = OUT_DOCX / f"{c['orden']:02d}_{fname_base.replace('.pdf', '.docx')}"
        export_docx_if_available(md_full, p_docx)
        all_md_parts.append(md_full)

        # Renderizar Pág. 1, última del memorial y 1ª de la Prueba (AV 223/2026) para inspección visual en artefacto
        n_mem = len(mem_rd.pages)
        doc_vis = pdfium.PdfDocument(str(p_firm))
        doc_vis[0].render(scale=1.5).to_pil().save(ART_DIR / f"saneamiento_{c['nurej']}_p1.png")
        doc_vis[n_mem - 1].render(scale=1.5).to_pil().save(ART_DIR / f"saneamiento_{c['nurej']}_plast.png")
        if c["orden"] == 1:
            doc_vis[n_mem].render(scale=1.5).to_pil().save(ART_DIR / "saneamiento_anexo_av223_p1.png")
            doc_vis[n_mem + 6].render(scale=1.5).to_pil().save(ART_DIR / "saneamiento_anexo_av223_p7.png")

        mb_firm = p_firm.stat().st_size / (1024 * 1024)
        assert mb_firm < 2.0, f"ERROR: {p_firm.name} pesa {mb_firm:.2f} MB (>= 2.0 MB)"

        info = {
            "orden": c["orden"],
            "juzgado": f"Juzgado {c['juzgado_num']}° Laboral",
            "nurej": c["nurej"],
            "actor": c["actor"],
            "paginas_memorial": n_mem,
            "paginas_paquete_firmado": len(mem_rd.pages) + len(anexo_rd.pages),
            "mb_paquete_firmado": round(mb_firm, 2),
            "ruta_carpeta_roja": str(p_roja),
            "ruta_firmado_sirej": str(p_firm),
            "ruta_docx": str(p_docx),
            "sha256_firmado": hashlib.sha256(p_firm.read_bytes()).hexdigest(),
        }
        resumen.append(info)
        print(
            f"[{c['orden']}/6] NUREJ {c['nurej']} ({c['slug']} · J{c['juzgado_num']}°): "
            f"memorial={n_mem}p | paquete_firmado={info['paginas_paquete_firmado']}p ({mb_firm:.2f} MB < 2 MB OK)"
        )

    (OUT_ROOT / "00_RESUMEN_6_MEMORIALES_SANEAMIENTO_AV223.json").write_text(
        json.dumps(resumen, indent=2, ensure_ascii=False), encoding="utf-8"
    )

    # Preparar JSON para persistencia íntegra obligatoria en cerebro_sirej.db vía memoria_modelos_db.py
    registro_db = {
        "fecha_hora": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "nurej": "10172234, 10170328, 10110331, 10172236, 10169733, 10209417",
        "caso_frente": "02_laboral3",
        "tipo_registro": "MEMORIALES_SANEAMIENTO_AV_223_2026_6_CAUSAS",
        "titulo": (
            "VICTORIA AUTO DE VISTA N° 223/2026 (27/11/2026, TOMO XXXI, FS. 133-136) + 6 MEMORIALES A4 DE SANEAMIENTO "
            "POR VICIOS DE ORIGEN, INDEFENSIÓN DE «VASER LIPO CENTER S.R.L.» Y SOLICITUD DE PRIMERA NOTIFICACIÓN "
            "(JUZGADO 4°: MILTON 10172234, FERNANDA 10170328, MARCELA 10110331 | JUZGADO 3°: PEDRO 10172236, SARAH 10169733, CARLA 10209417)"
        ),
        "resumen_corto": (
            "Ingerido y respaldado el Auto de Vista N° 223/2026 de 27/11/2026 (Sala Social Chuquisaca, NUREJ 10110331, que revoca Autos "
            "769/2026 y 808/2026, excluye definitivamente al socio cuotista Dr. Ignacio Pastor Tapia Vargas de ejecución y apremio tras "
            "certificar su cese en 2019 y reconoce como representante inscrito en SEPREC de VASER LIPO CENTER S.R.L. a Marvin Gilmar "
            "Medrano Chamoso). Compilados los 6 memoriales individuales A4 B/N en Carpeta Roja + 6 paquetes firmados <2 MB con anexos "
            "(AV 223/2026 íntegro, SEPREC QR GX5X12Y891 y AV 131/2026) + 6 DOCX denunciando vicios de origen, indefensión absoluta de la "
            "S.R.L. y exigiendo saneamiento y primera notificación legal."
        ),
        "contenido_completo": "\n\n================================================================================\n\n".join(all_md_parts),
        "archivos_vinculados": json.dumps([r["ruta_carpeta_roja"] for r in resumen] + [r["ruta_firmado_sirej"] for r in resumen], ensure_ascii=False),
        "cargos_sirej": "AV_223_2026_TOMO_XXXI_FS_133_136",
        "modelo_origen": "Antigravity",
    }
    p_json_db = OUT_ROOT / "registro_memoria_modelos_av223_6_saneamientos.json"
    p_json_db.write_text(json.dumps(registro_db, indent=2, ensure_ascii=False), encoding="utf-8")
    print("JSON_DB_LISTO:", p_json_db)


if __name__ == "__main__":
    main()
