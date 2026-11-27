#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
construir_3_paquetes_virtuales_firmados.py
Construye para REVISIÓN PREVIA DEL DR. TAPIA (sin enviar aún) los 3 paquetes virtuales completos:
  1. JUZGADO 13° CIVIL — NUREJ 10215380 (Préstamo / Reconocimiento de Deuda Bs. 163.305 y Retención ASFI Bs. 239.514)
     Firmado por Lic. Marvin Gilmar Medrano Chamoso (Vaser Lipo Center S.R.L.) + Abg. Julio César Saavedra (RPA 5571820JCSG).
  2. SALA CIVIL SEGUNDA — NUREJ 10147359 (Banco Ganadero S.A. — Reg. Sala 3346)
     Memorial Maestro de 14 págs. firmado sobre sus líneas exactas en Pág. 14 + Cuaderno Ilustrado de 6 Páginas Dedicadas
     en grande (1 lámina temática completa por página: SEPREC 50 hojas QR 9W29XVMAN6 y Revocatoria Pág. 40; Poder 365/2020
     Firma Conjunta "Y" vs. "Y/O" e inoponibilidad de poder no inscrito; Matrícula caduca 42 y 722 días Pág. 49; Ley 393
     Vivienda de Interés Social VIS Operación 10025 al 4,00 % + Leyes de Moratoria 1294/1319 + CIC-ASFI 1476065720;
     Banco Ganadero Tercerista en J14° NUREJ 10137920 conociendo avalúo USD 320.332,44 + Gerente y Yoselin Rosales cliente BGA
     + niñas Cloe/Alana DNA 4301; y Retención >144h hojas sueltas + fraude fs. 3614) + 3 Tomos < 8.5 MB con el 100 % de pruebas.
  3. SALA CIVIL — NUREJ 10122780 (Lalo Hoffmann Paniagua — Prelación Hipotecaria USD 90.000 Asiento B-8)
     Memorial de 9 págs. firmado sobre sus líneas exactas en Pág. 9 + Cuaderno Visual de 2 Páginas en grande + 2 Tomos < 8.5 MB.
"""

import io
import shutil
from pathlib import Path

import pypdfium2 as pdfium
from PIL import Image, ImageOps
from pypdf import PdfReader, PdfWriter
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.pdfgen import canvas as rl_canvas
from reportlab.platypus import (
    HRFlowable,
    Image as RLImage,
    KeepTogether,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

BASE_MASTER = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
SIG_DIR = BASE_MASTER / "00_ANEXOS_QR" / "firmas_escaneadas"
OUT_REV = BASE_MASTER / "02_FIRMADOS_LISTOS" / "REVISION_PREVIA_26_NOV_2026"
ROJA_REV = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS/01_LISTOS_REVISION_ENVIO_VIRTUAL_26_NOV_2026")
ART_DIR = Path("/Users/kuchimac/.gemini/antigravity/brain/19def921-8b17-4cef-adb9-f43dadf96909")

GAN_DIR = Path("/Users/kuchimac/Mi unidad/00_DOSSIER_QR_SALA_CIVIL_SEGUNDA_BANCO_GANADERO_NUREJ_10147359")
GAN_FOTOS = Path("/Users/kuchimac/Desktop/casos actualizados al 20 de noviembre/banco ganadero 23 noviembre/03_PRUEBAS_MAESTRAS_SIREJ_Y_FOTOS")
HOFF_DIR = Path("/Users/kuchimac/Desktop/casos actualizados al 20 de noviembre/LALO HOFFMANN")

SIG_TAPIA_RAW = SIG_DIR / "clean_tapia_firma_huella.png"
SIG_ABOG_RAW  = SIG_DIR / "clean_abogado_saavedra_sello.png"
SIG_MARV_RAW  = SIG_DIR / "clean_marvin_rubrica.png"


def make_transparent_signature_png(src_png: Path, out_png: Path, white_thresh: int = 242) -> Path:
    """Convierte el fondo blanco de una firma limpia en transparencia real RGBA para no tapar líneas ni letras."""
    im = Image.open(src_png).convert("RGBA")
    datas = im.get_flattened_data() if hasattr(im, "get_flattened_data") else im.getdata()
    new_data = []
    for r, g, b, a in datas:
        if r >= white_thresh and g >= white_thresh and b >= white_thresh:
            new_data.append((255, 255, 255, 0))
        else:
            new_data.append((r, g, b, a))
    im.putdata(new_data)
    out_png.parent.mkdir(parents=True, exist_ok=True)
    im.save(out_png, format="PNG")
    return out_png


def render_pdf_page_img(pdf_path: Path, page_1idx: int, out_path: Path, scale: float = 1.75, crop_box=None, as_jpeg: bool = False, quality: int = 84) -> Path:
    doc = pdfium.PdfDocument(str(pdf_path))
    idx = max(0, min(len(doc) - 1, page_1idx - 1))
    page = doc[idx]
    pil_im = page.render(scale=scale).to_pil()
    if crop_box:
        w, h = pil_im.size
        pil_im = pil_im.crop((
            int(w * crop_box[0]), int(h * crop_box[1]),
            int(w * crop_box[2]), int(h * crop_box[3]),
        ))
    out_path.parent.mkdir(parents=True, exist_ok=True)
    if as_jpeg or out_path.suffix.lower() in (".jpg", ".jpeg"):
        pil_im.convert("RGB").save(out_path, format="JPEG", quality=quality, optimize=True)
    else:
        pil_im.save(out_path, format="PNG")
    doc.close()
    return out_path


def optimize_pdf_grayscale_bytes(pdf_path: Path, dpi_scale: float = 1.38, jpeg_quality: int = 58) -> bytes:
    """Convierte un PDF escaneado pesado a páginas A4 nítidas en escala de grises de alto contraste para cumplir << 10 MB."""
    doc = pdfium.PdfDocument(str(pdf_path))
    writer = PdfWriter()
    for i in range(len(doc)):
        pil_im = doc[i].render(scale=dpi_scale).to_pil()
        gray = ImageOps.autocontrast(pil_im.convert("L"), cutoff=0.5)
        jpg_buf = io.BytesIO()
        gray.save(jpg_buf, format="JPEG", quality=jpeg_quality, optimize=True)
        jpg_buf.seek(0)

        pg_buf = io.BytesIO()
        c = rl_canvas.Canvas(pg_buf, pagesize=A4)
        w, h = A4
        iw, ih = gray.size
        ratio = min((w - 1.2 * cm) / iw, (h - 1.2 * cm) / ih)
        dw, dh = iw * ratio, ih * ratio
        c.drawImage(
            rl_canvas.ImageReader(jpg_buf),
            (w - dw) / 2.0,
            (h - dh) / 2.0,
            width=dw,
            height=dh,
        )
        c.showPage()
        c.save()
        for p in PdfReader(io.BytesIO(pg_buf.getvalue())).pages:
            writer.add_page(p)
    doc.close()
    out = io.BytesIO()
    writer.write(out)
    return out.getvalue()


def make_rl_image_fit(img_path: Path, max_w: float, max_h: float) -> RLImage:
    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = min(max_w / float(iw), max_h / float(ih))
    return RLImage(str(img_path), width=iw * ratio, height=ih * ratio)


def make_pair_plate(im_left: Path, cap_left: str, im_right: Path, cap_right: str, st_cap, max_w_cm: float = 7.7, max_h_cm: float = 10.6) -> KeepTogether:
    t = Table(
        [
            [make_rl_image_fit(im_left, max_w_cm * cm, max_h_cm * cm), make_rl_image_fit(im_right, max_w_cm * cm, max_h_cm * cm)],
            [Paragraph(cap_left, st_cap), Paragraph(cap_right, st_cap)],
        ],
        colWidths=[8.0 * cm, 8.0 * cm],
    )
    t.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, 0), "MIDDLE"),
        ("VALIGN", (0, 1), (-1, 1), "TOP"),
        ("BOX", (0, 0), (0, 1), 0.45, colors.black),
        ("BOX", (1, 0), (1, 1), 0.45, colors.black),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
    ]))
    return KeepTogether([t])


def make_separator_page_bytes(titulo: str, subtitulo: str) -> bytes:
    buf = io.BytesIO()
    c = rl_canvas.Canvas(buf, pagesize=A4)
    w, h = A4
    c.setLineWidth(1.2)
    c.line(2.5 * cm, h - 4.0 * cm, w - 2.5 * cm, h - 4.0 * cm)
    c.setFont("Helvetica-Bold", 14.5)
    c.drawCentredString(w / 2.0, h - 5.2 * cm, titulo[:82])
    if len(titulo) > 82:
        c.drawCentredString(w / 2.0, h - 5.9 * cm, titulo[82:164])
    c.setFont("Helvetica", 11.2)
    y = h - 7.2 * cm
    for line in subtitulo.split("\n"):
        c.drawCentredString(w / 2.0, y, line[:95])
        y -= 0.65 * cm
    c.line(2.5 * cm, y - 0.4 * cm, w - 2.5 * cm, y - 0.4 * cm)
    c.showPage()
    c.save()
    return buf.getvalue()


def append_pdf_smart(writer: PdfWriter, pdf_path: Path, compress_if_over_mb: float = 1.8, dpi_scale: float = 1.38, q: int = 58):
    mb = pdf_path.stat().st_size / (1024 * 1024)
    if mb > compress_if_over_mb:
        raw = optimize_pdf_grayscale_bytes(pdf_path, dpi_scale=dpi_scale, jpeg_quality=q)
        reader = PdfReader(io.BytesIO(raw))
    else:
        reader = PdfReader(str(pdf_path))
    for pg in reader.pages:
        writer.add_page(pg)


def stamp_signatures_exact_coords(src_pdf: Path, out_pdf: Path, placements: list[tuple[Path, float, float, float, float]]) -> None:
    """
    Estampa firmas RGBA con transparencia sobre la última página en coordenadas exactas:
    placements = [(img_path, x_cm, y_cm, w_cm, h_cm), ...]
    """
    reader = PdfReader(str(src_pdf))
    writer = PdfWriter()
    last_idx = len(reader.pages) - 1
    for i, page in enumerate(reader.pages):
        w_page = writer.add_page(page)
        if i == last_idx:
            mb = w_page.mediabox
            pw, ph = float(mb.width), float(mb.height)
            ov_buf = io.BytesIO()
            c = rl_canvas.Canvas(ov_buf, pagesize=(pw, ph))
            for sig_path, x_cm, y_cm, w_cm, h_cm in placements:
                c.drawImage(
                    str(sig_path),
                    x_cm * cm,
                    y_cm * cm,
                    width=w_cm * cm,
                    height=h_cm * cm,
                    preserveAspectRatio=True,
                    mask="auto",
                )
            c.save()
            ov_page = PdfReader(io.BytesIO(ov_buf.getvalue())).pages[0]
            w_page.merge_page(ov_page)
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    with out_pdf.open("wb") as f:
        writer.write(f)


def on_page_a4_llano(canvas_obj, doc_obj):
    canvas_obj.saveState()
    w, h = A4
    canvas_obj.setLineWidth(0.5)
    canvas_obj.line(2.5 * cm, 2.0 * cm, w - 2.5 * cm, 2.0 * cm)
    canvas_obj.setFont("Helvetica", 10.0)
    canvas_obj.drawCentredString(w / 2.0, 1.45 * cm, str(doc_obj.page))
    if doc_obj.page > 1:
        canvas_obj.line(2.5 * cm, h - 4.2 * cm, w - 2.5 * cm, h - 4.2 * cm)
    canvas_obj.restoreState()


# ==============================================================================
# 1. CONSTRUCCIÓN PAQUETE JUZGADO 13° CIVIL — NUREJ 10215380 (PRÉSTAMO Bs. 163.305)
# ==============================================================================
def build_paquete_10215380(tmp_imgs: Path, sig_marv: Path, sig_abog: Path) -> Path:
    styles = getSampleStyleSheet()
    st_nurej = ParagraphStyle("N1", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=15.0, leading=19, spaceAfter=5)
    st_dest  = ParagraphStyle("D1", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=13.2, leading=16.5, spaceAfter=7)
    st_suma  = ParagraphStyle("S1", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=12.0, leading=15.5, alignment=TA_JUSTIFY, spaceAfter=9)
    st_h2    = ParagraphStyle("H1", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=12.6, leading=16.0, spaceBefore=8, spaceAfter=5)
    st_body  = ParagraphStyle("B1", parent=styles["Normal"], fontName="Helvetica", fontSize=12.2, leading=16.4, alignment=TA_JUSTIFY, spaceAfter=7)
    st_cap   = ParagraphStyle("C1", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=10.3, leading=13.5, alignment=TA_JUSTIFY, spaceAfter=4)
    st_sign  = ParagraphStyle("G1", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=10.0, leading=13.0, alignment=TA_CENTER)

    # Crear imagen del extracto verificable del AUTO de 19/11/2026 de SIREJ con margen interior holgado
    auto_txt_pdf_buf = io.BytesIO()
    c = rl_canvas.Canvas(auto_txt_pdf_buf, pagesize=(540, 244))
    c.setStrokeColor(colors.black)
    c.setLineWidth(1.0)
    c.rect(8, 8, 524, 228)
    c.setFont("Helvetica-Bold", 9.0)
    c.drawString(18, 219, "EXTRACTO VERIFICADO DEL AUTO DE 19/11/2026 (SIREJ ID SEGUIMIENTO: 18575755 — JUZGADO 13° CIVIL)")
    c.line(18, 213, 522, 213)
    lines_auto = [
        '«Sucre, noviembre 19 de 2026. Vistos: I.- En mérito al Testimonio de Poder N° 224/2026 adjunto, téngase por',
        'reconocida la personería del presentante... II.- En atención a lo expuesto y solicitado por MAEVIN GILMAR',
        'MEDRANO CHAMOSO en representación legal de VASER LUPO CENTER S..L., en calidad de Proceso Preliminar,',
        'diligencia preparatoria (Art. 306-2 inc. a CPC), cítese a las Sras. SARA IRMA LOAYZA ROJAS y MARIA CECILIA',
        'GARCIA LOAYZA, para que se presenten en el plazo de seis días hábiles... bajo conminatoria de tenerse por',
        'reconocidas las firmas y/o rúbricas... 1.- Embargo y retención de dineros en el monto de Bs.- 239.514.- que',
        'tuvieren las demandadas SARA IRMA LOAYZA ROJAS y MARIA CECILIA GARCIA [OMITE 2° APELLIDO LOAYZA],',
        'a cuyo fin ofíciese a la ASFI... y bajo absoluta responsabilidad del demandante FRANCO ANTONIO SUAREZ',
        'OROZCO [ERROR MATERIAL DE COPIA AJENO AL PROCESO].»',
    ]
    y = 197
    for ln in lines_auto:
        c.setFont("Helvetica-Bold" if ("OMITE" in ln or "ERROR MATERIAL" in ln or "239.514" in ln) else "Helvetica", 8.3)
        c.drawString(18, y, ln)
        y -= 19.5
    c.showPage()
    c.save()
    auto_extract_pdf = tmp_imgs / "auto_10215380_extract.pdf"
    auto_extract_pdf.write_bytes(auto_txt_pdf_buf.getvalue())
    img_auto_13 = render_pdf_page_img(auto_extract_pdf, 1, tmp_imgs / "lamina_10215380_auto.jpg", scale=2.1, as_jpeg=True, quality=88)

    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=A4,
        topMargin=5.0 * cm, bottomMargin=3.0 * cm, leftMargin=3.0 * cm, rightMargin=3.0 * cm,
        title="MEMORIAL NUREJ 10215380 JUZGADO 13 CIVIL",
    )

    story = [
        HRFlowable(width="100%", thickness=0.9, color="black", spaceAfter=6),
        Paragraph("NUREJ: 10215380", st_nurej),
        Paragraph("SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 13 DE LA CAPITAL (SUCRE - CHUQUISACA).-", st_dest),
        Paragraph(
            "SUMA: 1. SOLICITA CORRECCIÓN DE ERRORES MATERIALES DE NOMBRES Y APELLIDOS EN EL AUTO DE 19 DE NOVIEMBRE DE 2026 "
            "(ART. 226 PARÁGRAFOS I Y II DE LA LEY N° 439) PARA EVITAR HOMONIMIA EN EL SISTEMA FINANCIERO; "
            "2. SOLICITA FACCIÓN Y ENTREGA EN EL DÍA DEL OFICIO DE RETENCIÓN DE FONDOS A LA ASFI POR Bs. 239.514,00 CON CARÁCTER "
            "PREVIO Y RESERVADO (ART. 315 PARÁGRAFOS I Y II CPC) ANTES DE PRACTICAR LA CITACIÓN REAL; "
            "3. SOLICITA ACTUALIZACIÓN DE ETIQUETA EN SISTEMA SIREJ.",
            st_suma,
        ),
        HRFlowable(width="100%", thickness=0.6, color="black", spaceAfter=9),
        Paragraph(
            "<b>MARVIN GILMAR MEDRANO CHAMOSO</b>, mayor de edad, hábil por derecho, con <b>C.I. N° 12740296</b>, en mi condición "
            "legalmente reconocida de Representante Legal Titular de la sociedad comercial <b>«VASER LIPO CENTER S.R.L.»</b> "
            "(<b>NIT y Matrícula de Comercio SEPREC N° 183728027</b>, conforme Testimonio de Poder N° 224/2026 con código QR SINPLU "
            "<b>F37moRvsfJC2</b> y Certificado SEPREC N° 1176350/2026 con código QR <b>GX5X12Y891</b>), dentro de la Diligencia Preparatoria "
            "de Reconocimiento de Firmas y Rúbricas y Medida Cautelar seguida contra <b>SARAH IRMA LOAYZA ROJAS</b> y <b>MARÍA CECILIA "
            "GARCÍA LOAYZA</b> (<b>NUREJ 10215380</b>), bajo el patrocinio profesional del <b>Dr. Julio César Saavedra Gonzales "
            "(Matrícula RPA N° 5571820JCSG)</b>, ante Su Autoridad con todo respeto expongo y pido:",
            st_body,
        ),
        Paragraph("I. CORRECCIÓN PUNTUAL DE ERRORES MATERIALES DE TRANSCRIPCIÓN EN EL AUTO DE 19 DE NOVIEMBRE DE 2026 (ART. 226.I Y II CPC).-", st_h2),
        Paragraph(
            "Habiendo sido notificados con el <b>Auto de fecha 19 de noviembre de 2026</b> (ID Seguimiento SIREJ N° 18575755), mediante el cual "
            "Su Autoridad tuvo por reconocida nuestra personería societaria, admitió la diligencia preparatoria de reconocimiento de firmas y "
            "rúbricas (Art. 306 num. 2 inc. a CPC) y <b>concedió la medida cautelar de embargo y retención de fondos vía ASFI hasta el monto "
            "de Bs. 239.514,00</b> (Arts. 310, 311 y 326 CPC), advertimos tres errores estrictamente materiales de transcripción (<i>lapsus calami</i>) "
            "cuya enmienda procede en cualquier estado del proceso sin alterar lo sustancial conforme al <b>Artículo 226 Parágrafos I y II de la Ley N° 439</b>:",
            st_body,
        ),
        KeepTogether([
            Paragraph("LÁMINA DE VERIFICACIÓN DIRECTA — TEXTO DEL AUTO DE 19/11/2026 EN SISTEMA SIREJ:", st_cap),
            make_rl_image_fit(img_auto_13, 15.0 * cm, 6.8 * cm),
            Spacer(1, 6),
        ]),
        Paragraph(
            "<b>1. Consignación completa de nombres, segundos apellidos y Cédulas de Identidad de ambas demandadas para el Oficio ASFI:</b> En el "
            "numeral <b>1.-</b> de la medida cautelar se consignó únicamente <i>«SARA IRMA LOAYZA ROJAS y MARIA CECILIA GARCIA»</i> (omitiendo la letra "
            "<i>«H»</i> en el primer nombre de la primera co-deudora y omitiendo el segundo apellido <b>«LOAYZA»</b> de la segunda co-deudora, el cual sí "
            "figura en la carátula y en el numeral II del mismo Auto). Dado que las Entidades de Intermediación Financiera rechazan u observan por "
            "homonimia las circulares ASFI con apellidos incompletos o sin documento de identidad, solicitamos enmendar dicho punto consignando sus "
            "datos exactos: <b>SARAH IRMA LOAYZA ROJAS (C.I. N° 3645903 / SEGIP N° 1048296)</b> y <b>MARÍA CECILIA GARCÍA LOAYZA (C.I. N° 4094046)</b>.",
            st_body,
        ),
        Paragraph(
            "<b>2. Supresión de nombre ajeno al proceso copiado involuntariamente al final del numeral 1.-:</b> En la línea final del numeral <b>1.-</b> "
            "de la medida cautelar se consignó por error involuntario de plantilla: <i>«...bajo absoluta responsabilidad del demandante FRANCO ANTONIO "
            "SUAREZ OROZCO»</i> (persona totalmente ajena a esta causa), debiendo rectificarse dejando establecido que la medida cautelar corre bajo "
            "responsabilidad de la única parte actora <b>«VASER LIPO CENTER S.R.L.» (NIT y Matrícula SEPREC N° 183728027)</b>, representada legalmente "
            "por <b>MARVIN GILMAR MEDRANO CHAMOSO (C.I. N° 12740296)</b> (rectificando igualmente las erratas tipográficas <i>«MAEVIN GILMAR MEDRANO "
            "CHAMOSO»</i> y <i>«VASER LUPO CENTER S..L.»</i> del numeral II, así como precisando que la fecha del instrumento privado de reconocimiento "
            "de deuda por Bs. 163.305,00 cursante de fs. 1 a 3 corresponde al <b>10 de julio de 2024</b>).",
            st_body,
        ),
        Paragraph("II. FACCIÓN Y ENTREGA EN EL DÍA DEL OFICIO A LA ASFI CON CARÁCTER PREVIO Y RESERVADO (ART. 315 PARÁGRAFOS I Y II CPC).-", st_h2),
        Paragraph(
            "Por mandato expreso del <b>Artículo 315 Parágrafo I del Código Procesal Civil</b>, las medidas cautelares <b>se decretan y cumplen sin "
            "audiencia ni conocimiento previo de la parte contraria (<i>inaudita altera parte</i>)</b> para evitar el vaciamiento inmediato de cuentas "
            "bancarias, debiendo practicarse la notificación del <b>Artículo 315 Parágrafo II del CPC</b> recién dentro de los tres (3) días posteriores "
            "a la materialización efectiva de la retención en el sistema financiero. Por ello, solicitamos disponer que por Secretaría se faccione y "
            "entregue <b>en el día</b> el <b>Oficio corregido dirigido a la Autoridad de Supervisión del Sistema Financiero (ASFI)</b> por la suma de "
            "<b>Bs. 239.514,00</b>, con carácter previo al diligenciamiento de las cédulas de citación real.",
            st_body,
        ),
        Paragraph("III. POR TANTO (PETITORIO SIMÉTRICO).-", st_h2),
        Paragraph(
            "<b>PRIMERO.-</b> Al amparo del <b>Artículo 226 Parágrafos I y II de la Ley N° 439</b>, enmendar los errores materiales señalados en el "
            "<b>Auto de 19 de noviembre de 2026</b>, dejando establecido que: (a) las demandadas sujetas a embargo y retención de fondos en el sistema "
            "financiero nacional hasta la suma de <b>Bs. 239.514,00</b> son <b>SARAH IRMA LOAYZA ROJAS (C.I. N° 3645903 / SEGIP N° 1048296)</b> y "
            "<b>MARÍA CECILIA GARCÍA LOAYZA (C.I. N° 4094046)</b>; y (b) la única parte demandante es la sociedad comercial <b>«VASER LIPO CENTER S.R.L.» "
            "(NIT y Matrícula SEPREC N° 183728027)</b>, legalmente representada por <b>MARVIN GILMAR MEDRANO CHAMOSO (C.I. N° 12740296)</b>, suprimiendo "
            "el nombre ajeno <i>«Franco Antonio Suarez Orozco»</i>.",
            st_body,
        ),
        Paragraph(
            "<b>SEGUNDO.-</b> Ordenar que por Secretaría se libre y franquee <b>en el día</b> el <b>Oficio dirigido a la ASFI</b> consignando los nombres "
            "completos y números de Cédula de Identidad de ambas codemandadas hasta el monto de <b>Bs. 239.514,00</b>, ejecutándose con carácter "
            "estrictamente previo y reservado (<b>Art. 315.I CPC</b>) antes de practicar la citación personal.",
            st_body,
        ),
        Paragraph(
            "<b>TERCERO.-</b> Disponer que Secretaría actualice en el sistema <b>SIREJ</b> el estado del expediente de <i>«observada»</i> a <i>«ADMITIDA»</i>.",
            st_body,
        ),
        Paragraph(
            "<b>OTROSÍ ÚNICO (ACREDITACIÓN QR Y DILIGENCIAMIENTO).-</b> Se adjunta respaldo digital con códigos QR estatales verificables en línea en tres "
            "segundos (Art. 78 Ley N° 164 y D.S. N° 3525), autorizando al portador y/o al Sr. Iván Luna Arias (C.I. N° 5632989 Ch.) al recojo y "
            "diligenciamiento inmediato del Oficio ante la ASFI. Será Justicia.<br/>Sucre, 26 de noviembre de 2026.",
            st_body,
        ),
        Spacer(1, 10),
    ]

    sig_tbl = Table([
        [make_rl_image_fit(sig_marv, 5.2 * cm, 2.4 * cm), make_rl_image_fit(sig_abog, 5.8 * cm, 2.6 * cm)],
        [
            Paragraph("Lic. Marvin Gilmar Medrano Chamoso<br/>C.I. N° 12740296 — Rep. Legal VASER LIPO CENTER S.R.L.<br/>NIT / Matrícula SEPREC N° 183728027", st_sign),
            Paragraph("Dr. Julio César Saavedra Gonzales<br/>ABOGADO PATROCINANTE<br/>Matrícula RPA N° 5571820JCSG", st_sign),
        ],
    ], colWidths=[7.5 * cm, 7.5 * cm])
    sig_tbl.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, 0), "BOTTOM"),
        ("VALIGN", (0, 1), (-1, 1), "TOP"),
        ("LINEABOVE", (0, 1), (-1, 1), 0.6, colors.black),
        ("TOPPADDING", (0, 1), (-1, 1), 4),
    ]))
    story.append(KeepTogether([sig_tbl]))

    doc.build(story, onFirstPage=on_page_a4_llano, onLaterPages=on_page_a4_llano)

    mem_pages_count = len(PdfReader(io.BytesIO(buf.getvalue())).pages)
    writer = PdfWriter()
    for pg in PdfReader(io.BytesIO(buf.getvalue())).pages:
        writer.add_page(pg)

    anexo_srl = BASE_MASTER / "00_ANEXOS_QR" / "anexo_laboral_srl_qr.pdf"
    if anexo_srl.is_file():
        append_pdf_smart(writer, anexo_srl, compress_if_over_mb=2.5)

    out_f = OUT_REV / "01_JUZGADO_13_CIVIL__NUREJ_10215380__MEMORIAL_FIRMADO_ENMIENDA_NOMBRES_ASFI_239514_Y_ANEXOS_QR.pdf"
    out_f.parent.mkdir(parents=True, exist_ok=True)
    with out_f.open("wb") as f:
        writer.write(f)

    # Exportar vistas previas exactas (pág. 1, pág. 2 con lámina, y última pág. del memorial con firmas)
    render_pdf_page_img(out_f, 1, ART_DIR / "preview_10215380_p1.png", scale=1.8)
    render_pdf_page_img(out_f, 2, ART_DIR / "preview_10215380_p2_firmas.png", scale=1.8)
    render_pdf_page_img(out_f, mem_pages_count, ART_DIR / "preview_10215380_p3_firmas.png", scale=1.8)
    return out_f


# ==============================================================================
# 2. CONSTRUCCIÓN PAQUETE SALA CIVIL SEGUNDA — BANCO GANADERO (NUREJ 10147359)
# ==============================================================================
def build_paquete_ganadero_sala_civil_2(tmp_imgs: Path, sig_tapia: Path, sig_abog: Path) -> list[Path]:
    p_seprec = GAN_DIR / "01_CERTIFICADO_ESPECIFICO_SEPREC_1199780_2026_QR_9W29XVMAN6_50_PAGS.pdf"
    p_poder  = GAN_DIR / "02_PODER_365_2020_FIRMA_CONJUNTA_TESTIMONIO_287_2022_QR_DIRNOPLU_0BGe5gjDig1r_6_PAGS.pdf"
    p_matv   = GAN_DIR / "03_CERTIFICADO_SEPREC_MATRICULA_1028421024_VENCIDA_31_MAY_2023_QR_U65DHJSRAA_2_PAGS.pdf"
    p_cic    = GAN_DIR / "07_REPORTE_HISTORICO_CIC_ASFI_1476065720_CORTE_30_SEP_2026_17_PAGS.pdf"
    p_bga08  = GAN_DIR / "08_RESPUESTAS_BGA_1RA_INSTANCIA_335739_335990_336103_Y_CORREOS_ASFI_3_PAGS.pdf"
    p_dna    = GAN_DIR / "09_CARGO_OFICIAL_DNA_SUCRE_NRO_4301_23_NOV_2026_CLOE_Y_ALANA_4_PAGS.pdf"
    p_auto   = GAN_DIR / "06_AUTO_SIMPLE_1126_26_FS_3608_3611_Y_SELLO_HORA_EN_BLANCO_9_PAGS.pdf"
    p_av579  = GAN_DIR / "13_AUTO_DE_VISTA_579_2026_SALA_CIVIL_2_13_OCT_2026_7_PAGS.pdf"
    p_bisa14 = BASE_MASTER / "04_EXPEDIENTES_ACTUALIZADOS" / "01_CIVIL_BANCARIO" / "10137920_BISA_J14" / "00_DOSSIER_OFICIAL_SIREJ_10137920_BISA_J14.pdf"

    # Renderizar como JPEG nítido (quality=84) para mostrar hojas en GRANDE manteniendo el Tomo 1 << 10 MB
    im_sep_p1  = render_pdf_page_img(p_seprec, 1,  tmp_imgs / "gan_sep_p1_qr.jpg", scale=1.8, as_jpeg=True, quality=85)
    im_sep_p40 = render_pdf_page_img(p_seprec, 40, tmp_imgs / "gan_sep_p40_revocatoria.jpg", scale=1.9, as_jpeg=True, quality=86)
    im_pod_p4  = render_pdf_page_img(p_poder,  4,  tmp_imgs / "gan_pod365_p4_conjunta.jpg", scale=1.8, as_jpeg=True, quality=85)
    im_sep_p45 = render_pdf_page_img(p_seprec, 45, tmp_imgs / "gan_sep_p45_yo.jpg", scale=1.8, as_jpeg=True, quality=85)
    im_mat_v   = render_pdf_page_img(p_matv,   1,  tmp_imgs / "gan_mat_vencida_qr.jpg", scale=1.8, as_jpeg=True, quality=85)
    im_sep_p49 = render_pdf_page_img(p_seprec, 49, tmp_imgs / "gan_sep_p49_722dias.jpg", scale=1.9, as_jpeg=True, quality=86)
    im_cic_p16 = render_pdf_page_img(p_cic,    16, tmp_imgs / "gan_cic_p16_saldo.jpg", scale=1.85, as_jpeg=True, quality=85)
    im_bga_vis = render_pdf_page_img(p_bga08,  1,  tmp_imgs / "gan_bga_vis_10025.jpg", scale=1.85, as_jpeg=True, quality=85)
    im_bisa_t  = render_pdf_page_img(p_bisa14, 1,  tmp_imgs / "gan_tercerista_j14_bisa.jpg", scale=1.85, as_jpeg=True, quality=85)
    im_dna_p1  = render_pdf_page_img(p_dna,    1,  tmp_imgs / "gan_dna_4301.jpg", scale=1.8, as_jpeg=True, quality=85)
    im_auto_hb = render_pdf_page_img(p_auto,   9,  tmp_imgs / "gan_auto_hora_blanco.jpg", scale=1.8, as_jpeg=True, quality=85)

    ev_hojas = GAN_FOTOS / "ev1_hojas_sueltas_18nov.jpg"
    ev_3614  = GAN_FOTOS / "ev3_fs3614_rasgos_fisonomicos.jpg"
    im_3614_or_auto = ev_3614 if ev_3614.is_file() else im_auto_hb

    # Estampar firmas en coordenadas medidas con pypdfium2 sobre Página 14 de 14_MEMORIAL_PRINCIPAL...pdf:
    # - "DR. IGNACIO PASTOR TAPIA VARGAS" está a la derecha en y=16.54..16.83 cm -> firma encima en x=11.3 cm, y=16.82 cm
    # - "DR. JULIO CÉSAR SAAVEDRA GONZALES" está a la izquierda en y=13.97..14.26 cm -> firma encima en x=3.1 cm, y=14.28 cm
    mem14_src = GAN_DIR / "14_MEMORIAL_PRINCIPAL_SALA_CIVIL_SEGUNDA_26_NOV_2026_14_PAGS.pdf"
    mem14_signed = tmp_imgs / "mem14_ganadero_signed.pdf"
    stamp_signatures_exact_coords(
        mem14_src,
        mem14_signed,
        [
            (sig_tapia, 11.3, 16.82, 5.8, 2.75),
            (sig_abog,   3.1, 14.28, 6.2, 2.85),
        ],
    )

    # Construir el CUADERNO EXPLICATIVO E ILUSTRADO DE 6 PÁGINAS DEDICADAS EN GRANDE (Págs. 15 a 20)
    styles = getSampleStyleSheet()
    st_t  = ParagraphStyle("GT", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=12.8, leading=16.0, spaceAfter=4)
    st_h  = ParagraphStyle("GH", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=11.5, leading=14.5, spaceBefore=2, spaceAfter=4)
    st_b  = ParagraphStyle("GB", parent=styles["Normal"], fontName="Helvetica", fontSize=10.6, leading=14.0, alignment=TA_JUSTIFY, spaceAfter=5)
    st_c  = ParagraphStyle("GC", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=9.6, leading=12.4, alignment=TA_CENTER)
    st_sg = ParagraphStyle("GS", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=9.6, leading=12.4, alignment=TA_CENTER)

    ad_buf = io.BytesIO()
    ad_doc = SimpleDocTemplate(
        ad_buf, pagesize=A4,
        topMargin=4.5 * cm, bottomMargin=2.5 * cm, leftMargin=2.5 * cm, rightMargin=2.5 * cm,
        title="DOSSIER ILUSTRADO DE PRUEBAS SALA CIVIL SEGUNDA NUREJ 10147359",
    )

    ad_story = [
        # PÁGINA 1 DEL CUADERNO (Pág. 15 del Tomo 1): LAS 50 HOJAS DE SEPREC + QR FE PÚBLICA + REVOCATORIA PODER 365/2020 (PÁG. 40)
        HRFlowable(width="100%", thickness=0.9, color="black", spaceAfter=4),
        Paragraph("CUADERNO EXPLICATIVO E ILUSTRADO DE PRUEBAS DE ORDEN PÚBLICO — SALA CIVIL Y COMERCIAL SEGUNDA (NUREJ: 10147359 · REG. SALA FS. 3346–3352)", st_t),
        Paragraph("LÁMINA I. LAS 50 HOJAS DEL CERTIFICADO ESPECÍFICO SEPREC N° 1199780/2026 (QR: 9W29XVMAN6 DE ORDEN PÚBLICO Y FE PÚBLICA ESTATAL) Y LA REVOCATORIA EXPRESA DEL PODER N° 365/2020 EN LA PÁGINA 40 DE 50.-", st_h),
        Paragraph(
            "El <b>Certificado Específico SEPREC N° 1199780/2026</b> (50 páginas íntegras incorporadas a continuación en este mismo Tomo I, ingresado bajo "
            "<b>Cargo SIREJ N° 18533324 de 10/11/2026</b>) goza de <b>fe pública registral y carácter de orden público comercial (Ley N° 1398, Art. 78.I Ley N° 164, "
            "D.S. N° 3525, Art. 148.III CPC y SCP 0114/2025-S2)</b>. Al escanear su <b>Código QR 9W29XVMAN6</b> en tres segundos, la <b>Página 40 de 50 (Libro 13, "
            "Filas 4ª y 5ª, Reg. N° 382837 y 382838)</b> acredita que mediante <b>Escritura Pública N° 334/2025 de 03/04/2025, inscrita en SEPREC el 20 de mayo de 2025</b>, "
            "Banco Ganadero S.A. <b>REVOCÓ EXPRESAMENTE el Poder Especial N° 365/2020</b>. Extinguido el mandato (Art. 44.I num. 1 CPC y Art. 827 num. 1 CC), "
            "exapoderados sin personería ejecutaron el remate de <b>13/04/2026</b> (11 meses después de revocado) y la liquidación de <b>27/08/2026 (fs. 1807)</b>:",
            st_b,
        ),
        make_pair_plate(
            im_sep_p1,
            "HOJA REAL 1 DE 50: Carátula y Código QR Estatal 9W29XVMAN6 (Orden Público y Fe Pública SEPREC)",
            im_sep_p40,
            "HOJA REAL 40 DE 50 (Filas 4ª y 5ª): Revocatoria expresa del Poder N° 365/2020 inscrita el 20/05/2025",
            st_cap=st_c,
            max_w_cm=7.6,
            max_h_cm=11.4,
        ),

        PageBreak(),

        # PÁGINA 2 DEL CUADERNO (Pág. 16 del Tomo 1): FIRMA CONJUNTA COPULATIVA "Y" VS. "Y/O" Y PODER NO INSCRITO EN SEPREC
        Paragraph("LÁMINA II. VIOLACIÓN DE LA FIRMA CONJUNTA COPULATIVA («Y»), CONFESIÓN EN PÁGINA 45/50 («Y/O» RECIÉN EN 2026) E INOPONIBILIDAD ABSOLUTA DE TODO PODER NO INSCRITO EN SEPREC.-", st_h),
        Paragraph(
            "Conforme al <b>Testimonio DIRNOPLU N° 287/2022 (QR: 0BGe5gjDig1r, Pág. 4)</b> que transcribe el <b>Poder N° 365/2020</b>, y a las <b>Páginas 23 y 36 "
            "de las 50 hojas del SEPREC</b>, los apoderados en Sucre solo tenían facultad para actuar <i>«siempre en forma CONJUNTA dos de ellos»</i> bajo "
            "conjunción copulativa <b>«Y»</b> (Art. 811.II CC y Art. 78 Ley N° 393), jamás en forma individual; recién el <b>26/02/2026 (Pág. 45/50, Poder N° 29/2026)</b> "
            "—durante la reclusión del suscrito en San Roque— el Banco cambió por primera vez a la fórmula disyuntiva <i>«Y/O»</i>, confesando que antes de febrero "
            "de 2026 toda actuación unipersonal era nula. Asimismo, tras revocarse el Poder N° 365/2020 el 20/05/2025, cualquier supuesto mandato interno "
            "<b>no inscrito en SEPREC</b> o no apersonado en autos es <b>absolutamente inoponible a terceros por mandato de orden público (Arts. 29 num. 5, 31 y 76 del Código de Comercio)</b>:",
            st_b,
        ),
        make_pair_plate(
            im_pod_p4,
            "Poder N° 365/2020 Pág. 4 (Testimonio 287/2022 QR 0BGe5gjDig1r): Exige Firma CONJUNTA («Y») de dos apoderados",
            im_sep_p45,
            "SEPREC Hoja 45 de 50 (26/02/2026): Recién en 2026 cambian «Y» por «Y/O» (Confesión registral de impersonería previa)",
            st_cap=st_c,
            max_w_cm=7.6,
            max_h_cm=12.4,
        ),

        PageBreak(),

        # PÁGINA 3 DEL CUADERNO (Pág. 17 del Tomo 1): MATRÍCULA SEPREC VENCIDA (42 DÍAS AL DEMANDAR Y 722 DÍAS SIN ACTUALIZACIÓN)
        Paragraph("LÁMINA III. INHABILIDAD COMERCIAL DE ORDEN PÚBLICO: MATRÍCULA SEPREC N° 1028421024 VENCIDA POR 42 DÍAS AL PRESENTAR LA DEMANDA (12/07/2023) Y 722 DÍAS CONTINUOS SIN ACTUALIZACIÓN (PÁG. 49/50).-", st_h),
        Paragraph(
            "El ejercicio regular del comercio y la legitimación activa de toda sociedad anónima financiera dependen de mantener vigente su Matrícula de "
            "Comercio (<b>Arts. 25 num. 1, 28 y 31 del Código de Comercio y Ley N° 1398</b>). El <b>Certificado Oficial SEPREC con Código QR: U65DHJSRAA</b> "
            "acredita que la Matrícula N° 1028421024 de Banco Ganadero S.A. <b>venció el 31 de mayo de 2023</b>, encontrándose <b>42 días caduca e inhábil</b> "
            "cuando interpuso la demanda ejecutiva el 12 de julio de 2023; y la <b>Página 49 de 50 (Libro 21)</b> del Certificado Específico N° 1199780/2026 "
            "demuestra que permaneció <b>722 días continuos sin actualización registral</b> entre mayo de 2023 y mayo de 2025:",
            st_b,
        ),
        make_pair_plate(
            im_mat_v,
            "Certificado Oficial SEPREC (QR: U65DHJSRAA): Matrícula 1028421024 VENCIDA el 31/05/2023 al incoar demanda",
            im_sep_p49,
            "SEPREC Hoja 49 de 50 (Libro 21): Certificación oficial de 722 días continuos sin actualización de Matrícula",
            st_cap=st_c,
            max_w_cm=7.6,
            max_h_cm=12.6,
        ),

        PageBreak(),

        # PÁGINA 4 DEL CUADERNO (Pág. 18 del Tomo 1): LEY 393 VIVIENDA DE INTERÉS SOCIAL VIS 10025 + LEYES DE MORATORIA 1294/1319 + CIC ASFI
        Paragraph("LÁMINA IV. LEY N° 393 (CRÉDITO DE VIVIENDA DE INTERÉS SOCIAL VIS — OPERACIÓN N° 10025 AL 4,00 %), LEYES NACIONALES DE MORATORIA Y DIFERIMIENTO (LEYES N° 1294 Y N° 1319 / D.S. N° 4409) Y CONTABILIDAD PARALELA EN REPORTE CIC-ASFI N° 1476065720.-", st_h),
        Paragraph(
            "La vivienda familiar ejecutada corresponde al <b>Crédito de Vivienda de Interés Social (VIS — Operación N° 10025 / Reporte Core 8441 a tasa "
            "regulada del 4,00 % anual)</b>, tutelado por los <b>Arts. 4, 66, 71 y 82 Parágrafo II de la Ley N° 393</b> y el <b>Art. 2 Parágrafo II de la Ley N° 1670</b>. "
            "Banco Ganadero S.A. contaminó dicha garantía con saldos de tarjetas quirografarias y una línea rotativa extinguida por vencimiento de plazo "
            "(<b>Testimonio N° 110/2008, Arts. 1309, 1310.2 y 1316.2 C.Com.</b>), violando las <b>Leyes de Diferimiento y Moratoria Automática (Ley N° 1294 y "
            "Ley N° 1319, D.S. N° 4409)</b>, que prohibieron ejecutar cuotas diferidas, cobrar intereses moratorios adicionales o capitalizar intereses "
            "(<b>anatocismo, Art. 412 CC</b>). Además, el <b>Reporte Histórico Oficial CIC-ASFI N° 1476065720 (corte 30/09/2026, Pág. 16)</b> prueba que, cinco meses "
            "después del remate de Bs. 994.028,31 (13/04/2026), el Banco mantiene reportada ante ASFI una deuda inalterada de <b>Bs. 450.223,53</b>:",
            st_b,
        ),
        make_pair_plate(
            im_cic_p16,
            "Reporte Oficial CIC-ASFI N° 1476065720 (Pág. 16, corte 30/09/2026): Saldo inalterado Bs. 450.223,53 post-remate",
            im_bga_vis,
            "Respuestas BGA 335739 / 335990 / 336103 sobre Operación VIS N° 10025 y Supervisión ASFI T-1501412228 (Ley N° 393)",
            st_cap=st_c,
            max_w_cm=7.6,
            max_h_cm=12.0,
        ),

        PageBreak(),

        # PÁGINA 5 DEL CUADERNO (Pág. 19 del Tomo 1): GANADERO TERCERISTA EN J14 (BISA 10137920) CONOCIENDO AVALÚO + GERENTE Y YOSELIN CLIENTE BGA + NIÑAS
        Paragraph("LÁMINA V. BANCO GANADERO ACTÚA COMO TERCERISTA EN EL JUZGADO 14° CIVIL (NUREJ 10137920 — PROCESO BISA) CONOCIENDO EL AVALÚO REAL DE USD 320.332,44, Y EL GERENTE CONOCE QUE EL SUSCRITO VIVE ALLÍ CON YOSELIN ROSALES (CLIENTE ACTIVA DE BANCO GANADERO) Y LAS NIÑAS CLOE Y ALANA.-", st_h),
        Paragraph(
            "<b>1. Banco Ganadero S.A. es Tercerista en el NUREJ 10137920 (Juzgado 14° Civil / Sala Civil Segunda):</b> La ficha oficial del sistema "
            "<b>SIREJ React</b> demuestra que Banco Ganadero S.A. está apersonado como <b>«TERCERO» (Tercerista)</b> en el proceso de Banco BISA, conociendo "
            "plenamente el <b>avalúo pericial judicial firme de USD 320.332,44</b> de Bajo Tucsupaya Lote A-4 (homologado en Familia 3° NUREJ 10121458) y el "
            "gravamen preferente del <b>Asiento B-2 (USD 50.000,00)</b> de la adulta mayor de 80 años con discapacidad <b>Sra. Lucía Vargas Sandoval</b>.<br/>"
            "<b>2. Conocimiento directo del Gerente sobre Yoselin Rosales Balcázar (cliente de Banco Ganadero) y las niñas menores:</b> El Gerente de Agencia Sucre "
            "sabe personalmente —y consta en los registros internos del propio Banco Ganadero S.A., del cual <b>Yoselin Rosales Balcázar (C.I. 6329000 SC.) es "
            "CLIENTE ACTIVA</b>— que el suscrito habita dicha vivienda familiar con ella y las niñas <b>Cloe Arandia Rosales (16 años)</b> y <b>Alana Gil Rosales "
            "(5 años)</b> (fs. 1930–1945, confesión a fs. 2190–2191 y <b>Cargo Oficial DNA Sucre N° 4301 de 23/11/2026</b>):",
            st_b,
        ),
        make_pair_plate(
            im_bisa_t,
            "Ficha Oficial SIREJ NUREJ 10137920 (J14° / Sala Civil 2ª): Prueba que BANCO GANADERO actúa como TERCERISTA",
            im_dna_p1,
            "Cargo Oficial DNA Sucre N° 4301 (23/11/2026): Tutela de las niñas Cloe (16) y Alana (5) y Yoselin Rosales",
            st_cap=st_c,
            max_w_cm=7.6,
            max_h_cm=9.4,
        ),

        PageBreak(),

        # PÁGINA 6 DEL CUADERNO (Pág. 20 del Tomo 1): RETENCIÓN >144 HORAS EN >1.500 HOJAS SUELTAS + FRAUDE FS. 3614 + FIRMAS DE CIERRE
        Paragraph("LÁMINA VI. RETENCIÓN ILEGAL >144 HORAS EN MÁS DE 1.500 HOJAS SUELTAS (ARTS. 259.2, 263.I Y 281.II CPC), FRAUDE DE «RASGOS FISONÓMICOS» (FS. 3614) Y AUTO SIMPLE N° 1126/26 CON HORA EN BLANCO.-", st_h),
        Paragraph(
            "Pese a haberse consolidado el 100 % de los recaudos de ley (Cargos SIREJ 18547083 y 18557439), Secretaría del Juzgado 7° Civil retuvo el "
            "Testimonio de Alzada en más de 1.500 hojas sueltas sin coser ni foliar (fotografía de verificación de 18/11/2026) mientras se pretendía ejecutar "
            "en paralelo el decreto fraudulento de <b>fs. 3614 (10/11/2026, «descripción de rasgos fisonómicos»)</b> contra el hogar de las menores y la adulta mayor, "
            "ocultando los <b>seis (6) Cargos SIREJ</b> ingresados post fs. 3611 (<b>18533324, 18547083, 18557391, 18557439, 18563137 y 18563152</b>):",
            st_b,
        ),
        make_pair_plate(
            ev_hojas if ev_hojas.is_file() else im_auto_hb,
            "Evidencia Fotográfica Secretaría J7° (18/11/2026): >1.500 hojas sueltas retenidas tras vencer las 24h (Art. 263.I CPC)",
            im_3614_or_auto,
            "Actuación paralela de fs. 3614 («rasgos fisonómicos») / Auto Simple 1126/26 (hora en blanco) impugnada",
            st_cap=st_c,
            max_w_cm=7.6,
            max_h_cm=8.8,
        ),
        Spacer(1, 6),
        Paragraph("Sucre, 26 de noviembre de 2026.", st_b),
        KeepTogether([
            Table([
                [make_rl_image_fit(sig_tapia, 5.2 * cm, 2.4 * cm), make_rl_image_fit(sig_abog, 5.6 * cm, 2.4 * cm)],
                [
                    Paragraph("DR. IGNACIO PASTOR TAPIA VARGAS<br/>C.I. N° 1115682 CH.", st_sg),
                    Paragraph("DR. JULIO CÉSAR SAAVEDRA GONZALES<br/>ABOGADO RPA N° 5571820JCSG", st_sg),
                ],
            ], colWidths=[8.0 * cm, 8.0 * cm], style=TableStyle([
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, 0), "BOTTOM"),
                ("LINEABOVE", (0, 1), (-1, 1), 0.6, colors.black),
                ("TOPPADDING", (0, 1), (-1, 1), 3),
            ]))
        ]),
    ]

    ad_doc.build(ad_story, onFirstPage=on_page_a4_llano, onLaterPages=on_page_a4_llano)

    # Ensamblar TOMO 1 (< 8.5 MB): Memorial 14 págs. firmado + Cuaderno Ilustrado 6 págs. + 50 Hojas íntegras SEPREC + Matrícula Vencida + CIC ASFI + Respuestas BGA + Tercerista J14 + RPA QR
    w_t1 = PdfWriter()
    for p in PdfReader(str(mem14_signed)).pages:
        w_t1.add_page(p)
    for p in PdfReader(io.BytesIO(ad_buf.getvalue())).pages:
        w_t1.add_page(p)

    for titulo, path_p in [
        ("ANEXO PROBATORIO 01 — CERTIFICADO ESPECÍFICO SEPREC N° 1199780/2026 (50 HOJAS ÍNTEGRAS)", p_seprec),
        ("ANEXO PROBATORIO 02 — CERTIFICADO SEPREC MATRÍCULA VENCIDA 31/05/2023 (QR: U65DHJSRAA)", p_matv),
        ("ANEXO PROBATORIO 03 — REPORTE HISTÓRICO OFICIAL CIC-ASFI N° 1476065720 (17 PÁGS.)", p_cic),
        ("ANEXO PROBATORIO 04 — RESPUESTAS 1ª INSTANCIA BGA (OPERACIÓN VIS 10025) Y CORREOS ASFI", p_bga08),
        ("ANEXO PROBATORIO 05 — FICHA SIREJ NUREJ 10137920 (BANCO GANADERO TERCERISTA EN J14°)", p_bisa14),
        ("ANEXO PROBATORIO 06 — ACREDITACIÓN C.I., CREDENCIAL RPA 5571820JCSG Y FE PÚBLICA QR", GAN_DIR / "15_ACREDITACION_CI_RPA_5571820JCSG_Y_FE_PUBLICA_QR_3_PAGS.pdf"),
    ]:
        for sp in PdfReader(io.BytesIO(make_separator_page_bytes(titulo, f"NUREJ 10147359 · Sala Civil Segunda · Archivo fuente: {path_p.name}"))).pages:
            w_t1.add_page(sp)
        append_pdf_smart(w_t1, path_p, compress_if_over_mb=2.0, dpi_scale=1.35, q=58)

    t1_path = OUT_REV / "02A_SALA_CIVIL_2__NUREJ_10147359__GANADERO_TOMO_1_MEMORIAL_FIRMADO_LAMINAS_Y_SEPREC_50_HOJAS_CIC_ASFI.pdf"
    with t1_path.open("wb") as f:
        w_t1.write(f)

    # Ensamblar TOMO 2 (< 8.5 MB)
    w_t2 = PdfWriter()
    for titulo, path_p in [
        ("ANEXO PROBATORIO 07 — PODER N° 365/2020 FIRMA CONJUNTA (TESTIMONIO 287/2022 QR 0BGe5gjDig1r)", p_poder),
        ("ANEXO PROBATORIO 08 — CARGO SIREJ N° 18533324 INCIDENTE AUTÓNOMO SEPREC (10/11/2026)", GAN_DIR / "04_CARGO_SIREJ_18533324_INCIDENTE_AUTONOMO_SEPREC_10_NOV_2026_20_PAGS.pdf"),
        ("ANEXO PROBATORIO 09 — LEGAJO OFICIAL DE CARGOS SIREJ NUREJ 10147359 AL 21/11/2026", GAN_DIR / "05_LEGAJO_CARGOS_SIREJ_OFICIALES_NUREJ_10147359_AL_21_NOV_2026_14_PAGS.pdf"),
        ("ANEXO PROBATORIO 10 — AUTO SIMPLE N° 1126/26 (FS. 3608–3611) Y SELLO HORA EN BLANCO", p_auto),
        ("ANEXO PROBATORIO 11 — CARGO OFICIAL DNA SUCRE N° 4301 (23/11/2026 — TUTELA NIÑAS CLOE Y ALANA)", p_dna),
    ]:
        for sp in PdfReader(io.BytesIO(make_separator_page_bytes(titulo, f"NUREJ 10147359 · Sala Civil Segunda (Tomo II de Pruebas) · {path_p.name}"))).pages:
            w_t2.add_page(sp)
        append_pdf_smart(w_t2, path_p, compress_if_over_mb=1.2, dpi_scale=1.32, q=55)

    t2_path = OUT_REV / "02B_SALA_CIVIL_2__NUREJ_10147359__GANADERO_TOMO_2_PODER_365_2020_CARGOS_SIREJ_AUTO_1126_Y_DNA_4301.pdf"
    with t2_path.open("wb") as f:
        w_t2.write(f)

    # Ensamblar TOMO 3 (< 8.5 MB)
    w_t3 = PdfWriter()
    for titulo, path_p in [
        ("ANEXO PROBATORIO 12 — INFORME TÉCNICO DE DOCUMENTOLOGÍA Y DOCUMENTOSCOPÍA DATAFLEX (20 PÁGS.)", GAN_DIR / "00B_INFORME_TECNICO_DOCUMENTOLOGIA_DOCUMENTOSCOPIA_DATAFLEX_NUREJ_10147359_20PAGS.pdf"),
        ("ANEXO PROBATORIO 13 — AUTOS DE 22/10/2026 Y CONFESIÓN JUDICIAL DE ADJUDICATARIA (FS. 2190–2191)", GAN_DIR / "10_AUTOS_22_OCT_2026_Y_CONFESION_ADJUDICATARIA_FS_2190_2191_13_PAGS.pdf"),
        ("ANEXO PROBATORIO 14 — DECRETO SALA CIVIL SEGUNDA DE 16/06/2026 (CONVALIDACIÓN WHATSAPP)", GAN_DIR / "11_DECRETO_SALA_CIVIL_2_16_JUN_2026_CONVALIDACION_WHATSAPP_5_PAGS.pdf"),
        ("ANEXO PROBATORIO 15 — AUTO DE VISTA S.C.C. II N° 324/2026 DE 06/07/2026 (FS. 1783–1787)", GAN_DIR / "12_AUTO_DE_VISTA_324_2026_SALA_CIVIL_2_06_JUL_2026_6_PAGS.pdf"),
        ("ANEXO PROBATORIO 16 — AUTO DE VISTA S.C.C. II N° 579/2026 DE 13/10/2026 (FS. 3403–3406)", p_av579),
    ]:
        for sp in PdfReader(io.BytesIO(make_separator_page_bytes(titulo, f"NUREJ 10147359 · Sala Civil Segunda (Tomo III de Pruebas) · {path_p.name}"))).pages:
            w_t3.add_page(sp)
        append_pdf_smart(w_t3, path_p, compress_if_over_mb=1.2, dpi_scale=1.28, q=54)

    t3_path = OUT_REV / "02C_SALA_CIVIL_2__NUREJ_10147359__GANADERO_TOMO_3_PERICIA_DATAFLEX_CONFESION_Y_AUTOS_VISTA_324_579.pdf"
    with t3_path.open("wb") as f:
        w_t3.write(f)

    # Exportar vistas previas PNG nítidas de la Pág. 14 firmada y las 6 páginas ilustradas (Págs. 15–20)
    render_pdf_page_img(t1_path, 14, ART_DIR / "preview_ganadero_p14_firmas.png", scale=1.8)
    render_pdf_page_img(t1_path, 15, ART_DIR / "preview_ganadero_lamina1_seprec40.png", scale=1.8)
    render_pdf_page_img(t1_path, 16, ART_DIR / "preview_ganadero_lamina2_conjunta_722.png", scale=1.8)
    render_pdf_page_img(t1_path, 17, ART_DIR / "preview_ganadero_lamina3_matricula722.png", scale=1.8)
    render_pdf_page_img(t1_path, 18, ART_DIR / "preview_ganadero_lamina4_vis_cic.png", scale=1.8)
    render_pdf_page_img(t1_path, 19, ART_DIR / "preview_ganadero_lamina5_tercerista_dna.png", scale=1.8)
    render_pdf_page_img(t1_path, 20, ART_DIR / "preview_ganadero_lamina6_retencion_firmas.png", scale=1.8)

    return [t1_path, t2_path, t3_path]


# ==============================================================================
# 3. CONSTRUCCIÓN PAQUETE SALA CIVIL — LALO HOFFMANN PANIAGUA (NUREJ 10122780)
# ==============================================================================
def build_paquete_hoffmann_sala_civil(tmp_imgs: Path, sig_tapia: Path, sig_abog: Path) -> list[Path]:
    mem_hoff_src = HOFF_DIR / "01_MEMORIALES_LIMPIOS_LISTOS_PARA_IMPRIMIR_A4" / "01_ENVIAR_A_LA_SALA_CIVIL_SUCRE__NUREJ_10122780__APERSONAMIENTO_CONGELAMIENTO_BS205000_Y_PRELACION_USD90000_ESPACIO_SALA_A4.pdf"
    mem_hoff_signed = tmp_imgs / "mem_hoffmann_sala_signed.pdf"
    # Coordenadas exactas medidas con pypdfium2 en Página 9 de Lalo Hoffmann:
    # - Línea 1 (DR. IGNACIO PASTOR TAPIA VARGAS): x=5.21..15.54 cm, y=18.30 cm -> firma centrada en x=7.8 cm, y=18.22 cm (h=2.05 cm)
    # - Línea 2 (DR. JULIO CÉSAR SAAVEDRA GONZALES): x=5.21..15.54 cm, y=14.02 cm -> firma centrada en x=7.4 cm, y=13.96 cm (h=2.15 cm)
    stamp_signatures_exact_coords(
        mem_hoff_src,
        mem_hoff_signed,
        [
            (sig_tapia, 7.8, 18.22, 5.2, 2.05),
            (sig_abog,  7.4, 13.96, 5.8, 2.15),
        ],
    )

    ep_16  = HOFF_DIR / "03_TITULO_HIPOTECARIO_USD90000_QR_Y_ACUERDOS" / "01_Escritura_Publica_16_2023_USD90000_y_Poder_12_2023_Cecilia_Avila_QR_D0YMRD5UAn07.pdf"
    liq_bf = HOFF_DIR / "03_TITULO_HIPOTECARIO_USD90000_QR_Y_ACUERDOS" / "03_Liquidacion_Buena_Fe_USD110250_y_Reserva_Subrogacion_12_Oct_2026.pdf"
    ac_1   = HOFF_DIR / "04_AUTOS_RESOLUCIONES_E_INFORMES_JUZGADO_14" / "07_Auto_Concesion_Alzada_07_Octubre_2026_fs441v_Parte1.jpeg"
    ac_2   = HOFF_DIR / "04_AUTOS_RESOLUCIONES_E_INFORMES_JUZGADO_14" / "08_Auto_Concesion_Alzada_Efecto_Devolutivo_07_Octubre_2026_fs442_Parte2.jpeg"
    plan_u = HOFF_DIR / "05_MEMORIALES_ANTERIORES_Y_PLANILLAS_EXPEDIENTE" / "09_Cargo_SIREJ_18327508_21_Septiembre_2026_fs435_Planilla_Usuraria_Bs392088.pdf"

    im_ep1 = render_pdf_page_img(ep_16,  1, tmp_imgs / "hoff_ep16_p1_qr.jpg", scale=1.75, as_jpeg=True, quality=84)
    im_pl1 = render_pdf_page_img(plan_u, 1, tmp_imgs / "hoff_planilla_bs392088.jpg", scale=1.75, as_jpeg=True, quality=84)

    styles = getSampleStyleSheet()
    st_t  = ParagraphStyle("HT", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=12.8, leading=16.0, spaceAfter=4)
    st_b  = ParagraphStyle("HB", parent=styles["Normal"], fontName="Helvetica", fontSize=10.8, leading=14.4, alignment=TA_JUSTIFY, spaceAfter=5)
    st_c  = ParagraphStyle("HC", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=9.6, leading=12.4, alignment=TA_CENTER)
    st_sg = ParagraphStyle("HS", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=9.6, leading=12.4, alignment=TA_CENTER)

    hf_buf = io.BytesIO()
    hf_doc = SimpleDocTemplate(
        hf_buf, pagesize=A4,
        topMargin=4.5 * cm, bottomMargin=2.5 * cm, leftMargin=2.5 * cm, rightMargin=2.5 * cm,
        title="CUADERNO VISUAL DE PRUEBAS SALA CIVIL NUREJ 10122780",
    )
    hf_story = [
        HRFlowable(width="100%", thickness=0.9, color="black", spaceAfter=4),
        Paragraph("CUADERNO VISUAL EXPLICATIVO DE LAS SEIS (6) PIEZAS ESENCIALES EN ESPEJO ANTE SALA CIVIL — NUREJ: 10122780 (TERCERÍA PREFERENTE $US. 90.000,00 — ASIENTO B-8)", st_t),
        Paragraph(
            "Para verificación inmediata en tres segundos por el Tribunal de Alzada (Art. 78.I Ley N° 164 y Art. 148.III CPC), se ilustran en grande e "
            "incorporan íntegramente a continuación: (1) el <b>Título Hipotecario Preferente de $us. 90.000,00 inscrito en el Asiento B-8 sobre el 100 % de "
            "la Matrícula 1.01.1.99.0065038 (Escritura Pública N° 16/2023 y Poder N° 12/2023 con QR DIRNOPLU: D0YMRD5UAn07)</b>; y (2) el <b>Auto de Concesión "
            "de Alzada en Efecto Devolutivo de 07/10/2026 (fs. 441 vta.–442)</b>:",
            st_b,
        ),
        make_pair_plate(
            im_ep1,
            "Escritura Pública N° 16/2023 ($us. 90.000 — Asiento B-8) y Poder 12/2023 (QR DIRNOPLU: D0YMRD5UAn07)",
            ac_2,
            "Auto de Concesión de Alzada en Efecto Devolutivo de 07/10/2026 (fs. 442 — Parte Resolutiva)",
            st_cap=st_c,
            max_w_cm=7.6,
            max_h_cm=12.2,
        ),
        PageBreak(),
        Paragraph("LÁMINA II. CONSTANCIA JUDICIAL DE INTEGRACIÓN DE LOS SEIS (6) BLOQUES DOCUMENTALES (FS. 441 VTA.) E IMPUGNACIÓN DE LA PLANILLA USURARIA DE BS. 392.088,00 FRENTE AL TECHO REGISTRAL INOPONIBLE DE BS. 205.000,00.-", st_t),
        make_pair_plate(
            ac_1,
            "Auto de 07/10/2026 (fs. 441 vta. — Parte I) e integración del Testimonio de Alzada",
            im_pl1,
            "Cargo SIREJ N° 18327508 (fs. 435): Planilla Usuraria de Bs. 392.088,00 impugnada (límite registral Bs. 205.000)",
            st_cap=st_c,
            max_w_cm=7.6,
            max_h_cm=11.0,
        ),
        Spacer(1, 8),
        Paragraph("Sucre, 26 de noviembre de 2026.", st_b),
        KeepTogether([
            Table([
                [make_rl_image_fit(sig_tapia, 5.2 * cm, 2.4 * cm), make_rl_image_fit(sig_abog, 5.6 * cm, 2.4 * cm)],
                [
                    Paragraph("DR. IGNACIO PASTOR TAPIA VARGAS<br/>C.I. N° 1115682 CH. — Acreedor Hipotecario Asiento B-8", st_sg),
                    Paragraph("DR. JULIO CÉSAR SAAVEDRA GONZALES<br/>ABOGADO RPA N° 5571820JCSG", st_sg),
                ],
            ], colWidths=[8.0 * cm, 8.0 * cm], style=TableStyle([
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, 0), "BOTTOM"),
                ("LINEABOVE", (0, 1), (-1, 1), 0.6, colors.black),
                ("TOPPADDING", (0, 1), (-1, 1), 3),
            ]))
        ]),
    ]
    hf_doc.build(hf_story, onFirstPage=on_page_a4_llano, onLaterPages=on_page_a4_llano)

    # TOMO 1 (<< 10 MB): Memorial 9 págs. firmado + Cuaderno Visual 2 págs. + Escritura Pública 16/2023 ($us. 90.000 QR D0YMRD5UAn07) + Liquidación Buena Fe + C.I./RPA QR
    w_h1 = PdfWriter()
    for p in PdfReader(str(mem_hoff_signed)).pages:
        w_h1.add_page(p)
    for p in PdfReader(io.BytesIO(hf_buf.getvalue())).pages:
        w_h1.add_page(p)
    for titulo, path_p in [
        ("PRUEBA 01 — ESCRITURA PÚBLICA N° 16/2023 ($US. 90.000 ASIENTO B-8) Y PODER 12/2023 (QR D0YMRD5UAn07)", ep_16),
        ("PRUEBA 02 — LIQUIDACIÓN DE BUENA FE ($US. 110.250) Y RESERVA DE SUBROGACIÓN LEGAL", liq_bf),
        ("PRUEBA 03 — ACREDITACIÓN C.I., CREDENCIAL RPA 5571820JCSG Y FE PÚBLICA QR", GAN_DIR / "15_ACREDITACION_CI_RPA_5571820JCSG_Y_FE_PUBLICA_QR_3_PAGS.pdf"),
    ]:
        for sp in PdfReader(io.BytesIO(make_separator_page_bytes(titulo, f"NUREJ 10122780 · Sala Civil · {path_p.name}"))).pages:
            w_h1.add_page(sp)
        append_pdf_smart(w_h1, path_p, compress_if_over_mb=1.2, dpi_scale=1.22, q=52)

    h1_path = OUT_REV / "03A_SALA_CIVIL__NUREJ_10122780__HOFFMANN_TOMO_1_MEMORIAL_FIRMADO_LAMINAS_Y_ESCRITURA_USD90000_QR.pdf"
    with h1_path.open("wb") as f:
        w_h1.write(f)

    # TOMO 2 (<< 10 MB): Memoriales fs. 340–405, Cargos SIREJ, Réplica, Saneamiento 50% y Planilla fs. 435–442
    w_h2 = PdfWriter()
    for titulo, path_p in [
        ("PRUEBA 04 — MEMORIAL TERCERÍA DERECHO PREFERENTE (FS. 340–350) Y SUBSANACIÓN LÍMITE BS. 205.000 (FS. 366–368)", HOFF_DIR / "05_MEMORIALES_ANTERIORES_Y_PLANILLAS_EXPEDIENTE" / "02_Memorial_Terceria_Derecho_Preferente_20_Mayo_2026_fs340_350.pdf"),
        ("PRUEBA 05 — SUBSANACIÓN TECHO REGISTRAL BS. 205.000 (FS. 366–368)", HOFF_DIR / "05_MEMORIALES_ANTERIORES_Y_PLANILLAS_EXPEDIENTE" / "03_Memorial_Subsanacion_Limite_Registral_Bs205000_27_Mayo_2026_fs366_368.pdf"),
        ("PRUEBA 06 — RÉPLICA TERCERISTA (FS. 377–384) Y REPOSICIÓN/APELACIÓN CARGO SIREJ 17969713 (FS. 404–405)", HOFF_DIR / "05_MEMORIALES_ANTERIORES_Y_PLANILLAS_EXPEDIENTE" / "05_Replica_Tercerista_11_Junio_2026_fs377_384.pdf"),
        ("PRUEBA 07 — CARGO SIREJ 17969713 REPOSICIÓN Y APELACIÓN (02/07/2026)", HOFF_DIR / "05_MEMORIALES_ANTERIORES_Y_PLANILLAS_EXPEDIENTE" / "07_Cargo_SIREJ_17969713_02_Julio_2026_fs404_405_Reposicion_y_Apelacion_con_Decreto_08_Jul.pdf"),
        ("PRUEBA 08 — INCIDENTE DE SANEAMIENTO E INTANGIBILIDAD DEL 50 % GANANCIAL (08/07/2026)", HOFF_DIR / "05_MEMORIALES_ANTERIORES_Y_PLANILLAS_EXPEDIENTE" / "08_Incidente_Saneamiento_y_Limitacion_Embargo_50_Porciento_Lalo_Hoffmann_08_Jul_2026.pdf"),
        ("PRUEBA 09 — PLANILLA USURARIA BS. 392.088 (FS. 435), TRASLADO (FS. 436) Y RECAUDOS 6 PIEZAS (13/10/2026)", plan_u),
        ("PRUEBA 10 — DECRETO FS. 436 Y MEMORIAL PROVISIÓN DE RECAUDOS Y 6 BLOQUES (13/10/2026)", HOFF_DIR / "05_MEMORIALES_ANTERIORES_Y_PLANILLAS_EXPEDIENTE" / "10_Memorial_Provision_Recaudos_y_6_Piezas_13_Octubre_2026.pdf"),
    ]:
        for sp in PdfReader(io.BytesIO(make_separator_page_bytes(titulo, f"NUREJ 10122780 · Sala Civil (Tomo II de Pruebas) · {path_p.name}"))).pages:
            w_h2.add_page(sp)
        append_pdf_smart(w_h2, path_p, compress_if_over_mb=1.0, dpi_scale=1.22, q=52)

    h2_path = OUT_REV / "03B_SALA_CIVIL__NUREJ_10122780__HOFFMANN_TOMO_2_MEMORIALES_REPLICA_CARGOS_SIREJ_Y_PLANILLA_FS_340_442.pdf"
    with h2_path.open("wb") as f:
        w_h2.write(f)

    render_pdf_page_img(h1_path, 9,  ART_DIR / "preview_hoffmann_p9_firmas.png", scale=1.8)
    render_pdf_page_img(h1_path, 10, ART_DIR / "preview_hoffmann_p10_laminas.png", scale=1.8)
    render_pdf_page_img(h1_path, 11, ART_DIR / "preview_hoffmann_p11_laminas2.png", scale=1.8)

    return [h1_path, h2_path]


def main() -> int:
    if OUT_REV.exists():
        shutil.rmtree(OUT_REV)
    OUT_REV.mkdir(parents=True, exist_ok=True)
    if ROJA_REV.exists():
        shutil.rmtree(ROJA_REV)
    ROJA_REV.mkdir(parents=True, exist_ok=True)

    tmp_imgs = BASE_MASTER / "logs" / "tmp_laminas_26nov"
    tmp_imgs.mkdir(parents=True, exist_ok=True)

    sig_tapia = make_transparent_signature_png(SIG_TAPIA_RAW, tmp_imgs / "rgba_tapia.png")
    sig_abog  = make_transparent_signature_png(SIG_ABOG_RAW,  tmp_imgs / "rgba_abog.png")
    sig_marv  = make_transparent_signature_png(SIG_MARV_RAW,  tmp_imgs / "rgba_marv.png")

    p_13 = build_paquete_10215380(tmp_imgs, sig_marv, sig_abog)
    gan_list = build_paquete_ganadero_sala_civil_2(tmp_imgs, sig_tapia, sig_abog)
    hoff_list = build_paquete_hoffmann_sala_civil(tmp_imgs, sig_tapia, sig_abog)

    all_files = [p_13] + gan_list + hoff_list
    print("=== PAQUETES CONSTRUIDOS Y VERIFICADOS (< 9.5 MB LÍMITE SIREJ) ===")
    for f in all_files:
        mb = f.stat().st_size / (1024 * 1024)
        pags = len(PdfReader(str(f)).pages)
        shutil.copy2(f, ROJA_REV / f.name)
        print(f"  • {f.name} -> {pags} págs. | {mb:.2f} MB {'[OK <= 9.5 MB]' if mb <= 9.5 else '[EXCEDE 9.5 MB!]'}")

    print("✓ Vistas previas PNG exportadas a Artifact Directory.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
