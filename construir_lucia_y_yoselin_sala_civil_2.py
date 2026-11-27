#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
construir_lucia_y_yoselin_sala_civil_2.py
Construye los 2 paquetes autónomos adicionales contra la mutilación de obrados del Juzgado 7° Civil
para presentar ante la SECRETARÍA DE SALA CIVIL, COMERCIAL Y SOCIAL SEGUNDA (NUREJ 10147359 — Reg. Sala fs. 3346–3352):

  • 02D (FIRMADO LISTO PARA SUBIR YA):
    Apersonamiento en Alzada, Oposición de Tercera Acreedora Hipotecaria Preferente (Art. 427.III–IV CPC,
    Asiento B-2 por $us. 50.000,00 sobre Matrícula 1.01.1.99.0023182) y Denuncia de Mutilación de Obrados
    de la Adulta Mayor de 80 años con discapacidad certificada SRA. LUCÍA VARGAS SANDOVAL, suscrito en
    representación familiar legal (Art. 46 CPC; Arts. 67–71 CPE; Leyes N° 369 y 223) por su hijo el
    DR. IGNACIO PASTOR TAPIA VARGAS + DR. JULIO CÉSAR SAAVEDRA GONZALES (RPA 5571820JCSG), con todas las pruebas.

  • 02E (LISTO CON TODAS LAS PRUEBAS DE LAS NIÑAS CLOE Y ALANA DESDE EL 5 DE AGOSTO Y FIRMA DEL ABOGADO,
    dejando casilla limpia para estampar la firma de YOSELIN ROSALES BALCÁZAR apenas el Dr. Tapia la envíe):
    Apersonamiento en Alzada de YOSELIN ROSALES BALCÁZAR (C.I. N° 6329000 SC.) como Parte/Tercera ya registrada
    en el proceso (fs. 1930–1945, fs. 2190–2191, Decreto 22/10/2026) y Madre de las menores CLOE ARANDIA ROSALES
    (16 años, C.I. 15735117) y ALANA GIL ROSALES (5 años, C.I. 16509140), acreditando residencia continua desde
    el 05 de agosto de 2026, CERO notificación personal/in situ (Art. 427.II CPC), cliente activa del propio
    Banco Ganadero S.A. conocida por el Gerente de Agencia Sucre, y denuncia de mutilación del envío a Sala.
"""

import io
import shutil
from pathlib import Path

from pypdf import PdfReader, PdfWriter
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (
    HRFlowable,
    KeepTogether,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

from construir_3_paquetes_virtuales_firmados import (
    ART_DIR,
    BASE_MASTER,
    GAN_DIR,
    GAN_FOTOS,
    OUT_REV,
    ROJA_REV,
    SIG_ABOG_RAW,
    SIG_TAPIA_RAW,
    append_pdf_smart,
    make_pair_plate,
    make_rl_image_fit,
    make_separator_page_bytes,
    make_transparent_signature_png,
    on_page_a4_llano,
    render_pdf_page_img,
)

DEF_DIR = Path(
    "/Users/kuchimac/Desktop/casos actualizados al 20 de noviembre/banco ganadero 23 noviembre/"
    "ASFI Y DEFENSORIA SEPREC GANADERO/02_DEFENSORIAS_NINEZ_PUEBLO_Y_ADULTO_MAYOR"
)


def build_02d_lucia_vargas(tmp_imgs: Path, sig_lucia: Path, sig_tapia: Path, sig_abog: Path) -> Path:
    styles = getSampleStyleSheet()
    st_nurej = ParagraphStyle("LN", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=14.8, leading=18.5, spaceAfter=5)
    st_dest  = ParagraphStyle("LD", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=12.8, leading=16.0, spaceAfter=6)
    st_suma  = ParagraphStyle("LS", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=11.6, leading=15.0, alignment=TA_JUSTIFY, spaceAfter=8)
    st_h2    = ParagraphStyle("LH", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=12.2, leading=15.4, spaceBefore=7, spaceAfter=4)
    st_body  = ParagraphStyle("LB", parent=styles["Normal"], fontName="Helvetica", fontSize=11.8, leading=15.8, alignment=TA_JUSTIFY, spaceAfter=6)
    st_cap   = ParagraphStyle("LC", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=9.6, leading=12.4, alignment=TA_CENTER)
    st_sign  = ParagraphStyle("LG", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=9.8, leading=12.6, alignment=TA_CENTER)

    p_am    = DEF_DIR / "ENVIAR_A_LA_UNIDAD_MUNICIPAL_ADULTO_MAYOR_SUCRE__SOLICITUD_CONCRETA_TUTELA_SRA_LUCIA_VARGAS_SANDOVAL_80_ANOS_ASIENTO_B2_NUREJ_10147359_A4.pdf"
    p_op3   = DEF_DIR / "ENVIAR_AL_JUZGADO_7_CIVIL_SUCRE__OPOSICION_INCIDENTAL_TERCEROS_ART_427_III_IV_CPC_ADULTA_MAYOR_ASIENTO_B2_Y_NINAS_CLOE_ALANA_NUREJ_10147359_A4.pdf"
    p_au10  = GAN_DIR / "10_AUTOS_22_OCT_2026_Y_CONFESION_ADJUDICATARIA_FS_2190_2191_13_PAGS.pdf"
    p_au06  = GAN_DIR / "06_AUTO_SIMPLE_1126_26_FS_3608_3611_Y_SELLO_HORA_EN_BLANCO_9_PAGS.pdf"
    p_bisa  = BASE_MASTER / "04_EXPEDIENTES_ACTUALIZADOS" / "01_CIVIL_BANCARIO" / "10137920_BISA_J14" / "00_DOSSIER_OFICIAL_SIREJ_10137920_BISA_J14.pdf"
    ev_hoj  = GAN_FOTOS / "ev1_hojas_sueltas_18nov.jpg"

    im_am1  = render_pdf_page_img(p_am,   1, tmp_imgs / "lucia_am_p1.jpg", scale=1.8, as_jpeg=True, quality=85)
    im_op1  = render_pdf_page_img(p_op3,  1, tmp_imgs / "lucia_op3_p1.jpg", scale=1.8, as_jpeg=True, quality=85)
    im_au06 = render_pdf_page_img(p_au06, 3, tmp_imgs / "lucia_au1126_p3.jpg", scale=1.8, as_jpeg=True, quality=85)

    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=A4,
        topMargin=5.0 * cm, bottomMargin=2.8 * cm, leftMargin=2.8 * cm, rightMargin=2.8 * cm,
        title="APERSONAMIENTO SALA CIVIL 2 SRA. LUCIA VARGAS SANDOVAL NUREJ 10147359",
    )

    story = [
        HRFlowable(width="100%", thickness=0.9, color="black", spaceAfter=5),
        Paragraph("NUREJ: 10147359 · REGISTRO DE PREVENCIÓN SALA CIVIL SEGUNDA: FS. 3346–3352", st_nurej),
        Paragraph("SEÑORES VOCALES DE LA SALA CIVIL, COMERCIAL Y SOCIAL SEGUNDA DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA.-", st_dest),
        Paragraph(
            "SUMA: 1. SE APERSONA EN SEGUNDA INSTANCIA EN REPRESENTACIÓN FAMILIAR Y TUTELA CONSTITUCIONAL DE LA ADULTA MAYOR DE 80 AÑOS "
            "CON DISCAPACIDAD Y POSTRACIÓN CERTIFICADA SRA. LUCÍA VARGAS SANDOVAL (ART. 46 CPC; ARTS. 67, 68, 70 Y 71 CPE; LEYES N° 369 Y N° 223), "
            "TERCERA ACREEDORA HIPOTECARIA PREFERENTE INSCRITA EN EL ASIENTO B-2 POR $US. 50.000,00 SOBRE LA MATRÍCULA 1.01.1.99.0023182; "
            "2. DENUNCIA MUTILACIÓN DEL TESTIMONIO DE ALZADA POR EL JUZGADO 7° CIVIL Y DEPOSITA DOSSIER ESPEJO ANTIMUTILACIÓN CON PRUEBAS; "
            "3. EXIGE NULIDAD DE NOTIFICACIONES CLANDESTINAS EN TABLERO (FS. 1801–1804), RESPETO PREFERENTE DEL ASIENTO B-2 (FS. 3610 VLTA.) "
            "Y PROHIBICIÓN ABSOLUTA DE DESAPODERAMIENTO O PAGO DE FONDOS AL BANCO (ART. 427 PARÁGRAFOS III Y IV DE LA LEY N° 439).",
            st_suma,
        ),
        HRFlowable(width="100%", thickness=0.6, color="black", spaceAfter=8),
        Paragraph(
            "<b>SRA. LUCÍA VARGAS SANDOVAL</b>, mayor de edad (<b>ochenta [80] años de edad</b>), en situación de vulnerabilidad física y "
            "discapacidad médicamente certificada en obrados, en mi condición de <b>TERCERA ACREEDORA HIPOTECARIA DE GRADO PREFERENTE inscrita "
            "con anterioridad al embargo en el Asiento B-2 por la suma de $us. 50.000,00 sobre el Folio Real Matrícula N° 1.01.1.99.0023182</b> "
            "(Condominio Bancario, Lote A-4, Casa N° 103, Zona Bajo Tucsupaya), compareciendo personalmente y asistida en tutela familiar reforzada "
            "(Art. 46 CPC; Arts. 67, 68, 70 y 71 CPE; Leyes N° 369 y N° 223) por mi hijo el <b>Dr. Ignacio Pastor Tapia Vargas (C.I. N° 1115682 CH.)</b>, "
            "bajo el patrocinio profesional del <b>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG)</b>, ante Vuestras Probidades con "
            "todo respeto me apersono, denuncio y pido:",
            st_body,
        ),
        Paragraph("I. DENUNCIA EXPRESA DE MUTILACIÓN DE FOJAS POR LA JUEZA 7ª CIVIL AL REMITIR LA ALZADA Y DEPÓSITO DE PRUEBAS EN ESPEJO.-", st_h2),
        Paragraph(
            "Denunciamos ante el Tribunal de Alzada que Secretaría y la Jueza Público Civil y Comercial N° 7 de Sucre, tras retener ilegalmente el "
            "Testimonio de Apelación por más de 144 horas vencido el plazo fatal de 24 horas del <b>Artículo 263 Parágrafo I del CPC</b> en más de "
            "1.500 hojas sueltas sin coser ni foliar, <b>mutiló deliberadamente la integración del cuaderno de alzada</b> omitiendo remitir la totalidad "
            "de los memoriales, oposiciones incidentales de terceros (Art. 427.III–IV CPC), actuaciones ante las Defensorías y los seis (6) Cargos SIREJ "
            "ingresados con posterioridad a fs. 3611 (<b>18533324, 18547083, 18557391, 18557439, 18563137 y 18563152</b>). Para impedir que dicha "
            "mutilación consume indefensión contra una adulta mayor de 80 años con discapacidad, depositamos íntegramente las piezas probatorias en este "
            "cuaderno digital verificable.",
            st_body,
        ),
        Paragraph("II. INTANGIBILIDAD DEL GRAVAMEN PREFERENTE DEL ASIENTO B-2 ($US. 50.000,00), NULIDAD DE NOTIFICACIONES EN TABLERO (FS. 1801–1804) Y BLOQUEO DE FONDOS (ART. 427.III Y IV CPC).-", st_h2),
        Paragraph(
            "<b>1. Acreencia hipotecaria preferente e inoponibilidad de subasta nula:</b> La Sra. Lucía Vargas Sandoval es tercera ajena a la deuda "
            "bancaria y titular del crédito hipotecario preferente de <b>$us. 50.000,00 inscrito en el Asiento B-2</b> sobre el inmueble rematado "
            "(cuyo avalúo pericial judicial firme de <b>$us. 320.332,44</b> Banco Ganadero S.A. conocía perfectamente al figurar como Tercerista en el "
            "Juzgado 14° Civil, NUREJ 10137920, donde la propia Sra. Lucía Vargas Sandoval también figura registrada como parte). Pese a su postración "
            "y discapacidad certificada, el Juzgado 7° Civil pretendió darla por notificada mediante <b>papeletas clandestinas en tablero judicial "
            "(fs. 1801–1804)</b>, viciadas de nulidad absoluta por violación de los Artículos 67–71 y 115.II de la CPE.<br/>"
            "<b>2. Prohibición taxativa de desapoderamiento y de entrega de dineros al Banco (Art. 427.III y IV CPC):</b> Reconocido en el propio "
            "<b>Auto Simple N° 1126/26 (fs. 3610 vlta.)</b> su derecho real registrado y deducida Oposición Incidental de Terceros al amparo del "
            "<b>Artículo 427 Parágrafos III y IV de la Ley N° 439</b>, queda prohibido por ministerio de la ley librar mandamiento de desapoderamiento "
            "o disponer el pago o desembolso de fondos del remate —tramitado además con el <b>Poder N° 365/2020 expresamente revocado el 20/05/2025 "
            "(Certificado SEPREC QR: 9W29XVMAN6, Pág. 40/50)</b>— sin previa resolución firme y pago preferente de su acreencia del Asiento B-2.",
            st_body,
        ),
        make_pair_plate(
            im_am1,
            "Solicitud Oficial de Tutela ante la Unidad Municipal del Adulto Mayor y Discapacidad (Sra. Lucía Vargas, 80 años, Asiento B-2)",
            ev_hoj if ev_hoj.is_file() else im_op1,
            "Evidencia de retención y mutilación de fojas en Secretaría del Juzgado 7° Civil (>1.500 hojas sueltas, 18/11/2026)",
            st_cap=st_cap,
            max_w_cm=7.4,
            max_h_cm=9.4,
        ),
        Spacer(1, 6),
        Paragraph("III. POR TANTO (PETITORIO EN ALZADA DE ADULTO MAYOR CON DISCAPACIDAD).-", st_h2),
        Paragraph(
            "<b>PRIMERO.-</b> Tener por apersonado al suscrito en representación familiar tutelar (Art. 46 CPC; Arts. 67–71 CPE; Leyes N° 369 y 223) "
            "de la adulta mayor de 80 años con discapacidad <b>Sra. Lucía Vargas Sandoval</b> ante esta Sala Civil, Comercial y Social Segunda.<br/>"
            "<b>SEGUNDO.-</b> Conminar al Juzgado 7° Civil bajo el <b>Artículo 281 Parágrafo II y Artículo 263 Parágrafo I del CPC</b> a remitir en el día "
            "la totalidad íntegra y sin mutilación de los memoriales, oposiciones de terceros y 6 Cargos SIREJ retenidos post fs. 3611, teniendo entre "
            "tanto por incorporadas las piezas probatorias adjuntas.<br/>"
            "<b>TERCERO.-</b> Declarar la nulidad de obrados por impersonería sobrevenida del Poder revocado N° 365/2020 y por indefensión de adulta mayor "
            "(fs. 1801–1804), manteniendo la prohibición absoluta de desapoderamiento y de pago de fondos prevista en el <b>Artículo 427 Parágrafos III y IV del CPC</b>.<br/>"
            "<b>OTROSÍ ÚNICO.-</b> Se adjuntan en calidad de prueba íntegra: (1) Actuación ante Unidad Municipal del Adulto Mayor; (2) Oposición Incidental "
            "Autónoma de Terceros (Art. 427.III–IV CPC); y (3) Autos de 22/10/2026 y Auto Simple N° 1126/26 (fs. 3608–3611). Señalo domicilio telemático en "
            "Casillero SIREJ RPA N° 5571820JCSG y WhatsApp +591 69674560. Será Estricta Justicia.<br/>Sucre, 26 de noviembre de 2026.",
            st_body,
        ),
        Spacer(1, 8),
        KeepTogether([
            Table([
                [
                    make_rl_image_fit(sig_lucia, 4.6 * cm, 2.3 * cm),
                    make_rl_image_fit(sig_tapia, 4.6 * cm, 2.3 * cm),
                    make_rl_image_fit(sig_abog,  5.0 * cm, 2.4 * cm),
                ],
                [
                    Paragraph("SRA. LUCÍA VARGAS SANDOVAL<br/>Adulta Mayor (80 años · Discapacidad)<br/>Tercera Acreedora Asiento B-2 ($us. 50.000)", st_sign),
                    Paragraph("DR. IGNACIO PASTOR TAPIA VARGAS<br/>C.I. N° 1115682 CH.<br/>Hijo y Coadyuvante Tutelar (Art. 46 CPC)", st_sign),
                    Paragraph("DR. JULIO CÉSAR SAAVEDRA G.<br/>ABOGADO PATROCINANTE<br/>Matrícula RPA N° 5571820JCSG", st_sign),
                ],
            ], colWidths=[5.1 * cm, 5.1 * cm, 5.2 * cm], style=TableStyle([
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, 0), "BOTTOM"),
                ("LINEABOVE", (0, 1), (-1, 1), 0.6, colors.black),
                ("TOPPADDING", (0, 1), (-1, 1), 4),
            ]))
        ]),
    ]

    doc.build(story, onFirstPage=on_page_a4_llano, onLaterPages=on_page_a4_llano)

    w = PdfWriter()
    for pg in PdfReader(io.BytesIO(buf.getvalue())).pages:
        w.add_page(pg)

    for titulo, path_p in [
        ("PRUEBA ADULTO MAYOR 01 — SOLICITUD TUTELA UNIDAD MUNICIPAL ADULTO MAYOR Y DISCAPACIDAD (SRA. LUCÍA VARGAS)", p_am),
        ("PRUEBA ADULTO MAYOR 02 — OPOSICIÓN INCIDENTAL AUTÓNOMA DE TERCEROS (ART. 427.III–IV CPC — ASIENTO B-2 USD 50.000)", p_op3),
        ("PRUEBA ADULTO MAYOR 03 — FICHA SIREJ NUREJ 10137920 (LUCÍA VARGAS Y BANCO GANADERO EN PROCESO CONEXO)", p_bisa),
        ("PRUEBA ADULTO MAYOR 04 — AUTO SIMPLE N° 1126/26 (FS. 3608–3611) Y RECONOCIMIENTO DE ASIENTO B-2 (FS. 3610 VLTA.)", p_au06),
    ]:
        if path_p.is_file():
            for sp in PdfReader(io.BytesIO(make_separator_page_bytes(titulo, f"NUREJ 10147359 · Sala Civil Segunda · {path_p.name}"))).pages:
                w.add_page(sp)
            append_pdf_smart(w, path_p, compress_if_over_mb=1.4, dpi_scale=1.32, q=56)

    out_f = OUT_REV / "02D_SALA_CIVIL_2__NUREJ_10147359__APERSONAMIENTO_TERCERA_ADULTA_MAYOR_LUCIA_VARGAS_ASIENTO_B2_USD50000_Y_PRUEBAS_MUTILACION.pdf"
    with out_f.open("wb") as f:
        w.write(f)
    shutil.copy2(out_f, ROJA_REV / out_f.name)
    return out_f


def build_02e_yoselin_rosales_con_ninas(tmp_imgs: Path, sig_abog: Path, sig_yoselin: Path | None = None) -> Path:
    styles = getSampleStyleSheet()
    st_nurej = ParagraphStyle("YN", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=14.8, leading=18.5, spaceAfter=5)
    st_dest  = ParagraphStyle("YD", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=12.8, leading=16.0, spaceAfter=6)
    st_suma  = ParagraphStyle("YS", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=11.5, leading=14.8, alignment=TA_JUSTIFY, spaceAfter=8)
    st_h2    = ParagraphStyle("YH", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=12.0, leading=15.2, spaceBefore=7, spaceAfter=4)
    st_body  = ParagraphStyle("YB", parent=styles["Normal"], fontName="Helvetica", fontSize=11.6, leading=15.5, alignment=TA_JUSTIFY, spaceAfter=6)
    st_cap   = ParagraphStyle("YC", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=9.5, leading=12.2, alignment=TA_CENTER)
    st_sign  = ParagraphStyle("YG", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=9.8, leading=12.6, alignment=TA_CENTER)

    p_exp_ninez = DEF_DIR / "EXPEDIENTE_UNIFICADO_PRUEBAS_CARNETS_Y_MEMORIALES_NINEZ_CLOE_Y_ALANA_NUREJ_10147359.pdf"
    p_dna4301   = GAN_DIR / "09_CARGO_OFICIAL_DNA_SUCRE_NRO_4301_23_NOV_2026_CLOE_Y_ALANA_4_PAGS.pdf"
    p_au10      = GAN_DIR / "10_AUTOS_22_OCT_2026_Y_CONFESION_ADJUDICATARIA_FS_2190_2191_13_PAGS.pdf"
    ev_3614     = GAN_FOTOS / "ev3_fs3614_rasgos_fisonomicos.jpg"

    im_ci_1  = render_pdf_page_img(p_exp_ninez, 1,  tmp_imgs / "yos_ci_p1.jpg", scale=1.75, as_jpeg=True, quality=84)
    im_ci_2  = render_pdf_page_img(p_exp_ninez, 3,  tmp_imgs / "yos_ci_p3.jpg", scale=1.75, as_jpeg=True, quality=84)
    im_mem5a = render_pdf_page_img(p_exp_ninez, 12, tmp_imgs / "yos_5agosto_p12.jpg", scale=1.75, as_jpeg=True, quality=84)
    im_dna1  = render_pdf_page_img(p_dna4301,   1,  tmp_imgs / "yos_dna4301_p1.jpg", scale=1.75, as_jpeg=True, quality=84)

    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=A4,
        topMargin=5.0 * cm, bottomMargin=2.8 * cm, leftMargin=2.8 * cm, rightMargin=2.8 * cm,
        title="APERSONAMIENTO SALA CIVIL Y SOCIAL 2 YOSELIN ROSALES Y NINAS CLOE Y ALANA NUREJ 10147359",
    )

    story = [
        HRFlowable(width="100%", thickness=0.9, color="black", spaceAfter=5),
        Paragraph("NUREJ: 10147359 · REGISTRO DE PREVENCIÓN SALA CIVIL, COMERCIAL Y SOCIAL 2ª: FS. 3346–3352", st_nurej),
        Paragraph("SEÑORES VOCALES DE LA SALA CIVIL, COMERCIAL Y SOCIAL SEGUNDA DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA.-", st_dest),
        Paragraph(
            "SUMA: 1. SE APERSONA FORMALMENTE EN SEGUNDA INSTANCIA COMO PARTE / TERCERA POSEEDORA YA IDENTIFICADA EN EL PROCESO Y EN "
            "REPRESENTACIÓN MATERNA DE SUS DOS HIJAS MENORES CLOE ARANDIA ROSALES (16 AÑOS, C.I. 15735117) Y ALANA GIL ROSALES (5 AÑOS, "
            "C.I. 16509140) (ART. 60 CPE; ARTS. 12, 124 Y 188 LEY N° 548; ART. 427.II–III CPC); "
            "2. ACREDITA RESIDENCIA CONTINUA Y PACÍFICA EN EL HOGAR FAMILIAR DESDE EL 05 DE AGOSTO DE 2026, CONDICIÓN DE CLIENTE ACTIVA "
            "DEL PROPIO BANCO GANADERO S.A. CONOCIDA POR SU GERENTE DE AGENCIA SUCRE Y AUSENCIA ABSOLUTA DE NOTIFICACIÓN PERSONAL O IN SITU "
            "(PLAZO EN ESTRICTO CERO «0»); "
            "3. DENUNCIA MUTILACIÓN DEL ENVÍO A SALA POR EL JUZGADO 7° CIVIL Y ADJUNTA ÍNTEGRAMENTE PRUEBAS DE IDENTIDAD, CARGOS DNA Y OPOSICIÓN.",
            st_suma,
        ),
        HRFlowable(width="100%", thickness=0.6, color="black", spaceAfter=8),
        Paragraph(
            "<b>YOSELIN ROSALES BALCÁZAR</b>, mayor de edad, hábil por derecho, con <b>Cédula de Identidad N° 6329000 SC.</b>, actuando por "
            "derecho propio en mi condición de <b>parte / tercera opositora ya identificada dentro del expediente NUREJ 10147359</b> y en ejercicio "
            "pleno de la autoridad materna y representación legal de mis dos hijas menores de edad <b>CLOE ARANDIA ROSALES (16 años, C.I. N° 15735117)</b> "
            "y <b>ALANA GIL ROSALES (5 años, C.I. N° 16509140)</b>, con domicilio real y habitación familiar continua desde el <b>05 de agosto de 2026</b> "
            "en <b>Condominio Bancario, Lote A-4, Casa N° 103, Zona Bajo Tucsupaya</b> de esta ciudad de Sucre (Matrícula N° 1.01.1.99.0023182), asistida "
            "por el abogado patrocinante <b>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG)</b>, ante Vuestras Probidades con el mayor "
            "respeto me apersono, denuncio y pido:",
            st_body,
        ),
        Paragraph("I. CALIDAD PREEXISTENTE DE PARTE RECONOCIDA EN EL PROCESO, RESIDENCIA CONTINUA DESDE EL 05 DE AGOSTO DE 2026 Y CERO NOTIFICACIÓN PERSONAL (ART. 427.II CPC).-", st_h2),
        Paragraph(
            "<b>1. Ya soy parte identificada en obrados y cliente activa del propio Banco Ganadero S.A.:</b> Consta documentalmente en el expediente "
            "que desde el <b>07 de septiembre de 2026 (fs. 1930–1945)</b> cursan nuestras Cédulas de Identidad, que el <b>20 de octubre de 2026 "
            "(fs. 2190–2191, Cargo SIREJ N° 18448821)</b> la propia adjudicataria Sra. María Patricia Pinto Cueto confesó judicialmente nuestra "
            "habitación junto a mis dos hijas menores pidiendo oficiar a la DNA, y que en el <b>Segundo Decreto de 22 de octubre de 2026</b> la propia "
            "Jueza 7ª Civil consignó expresamente mi nombre completo y la presencia de mis hijas. Más aún: soy <b>CLIENTE ACTIVA del propio Banco "
            "Ganadero S.A.</b> y el Gerente de Agencia Sucre conoce personalmente que conformo núcleo familiar estable con el Dr. Ignacio Pastor Tapia "
            "Vargas y que habitamos de manera real, continua e ininterrumpida dicha vivienda familiar <b>desde el 05 de agosto de 2026</b>.<br/>"
            "<b>2. Ausencia total de notificación personal o <i>in situ</i> (cómputo en estricto cero «0»):</b> Pese a vivir allí públicamente con mis "
            "dos hijas menores desde el <b>05 de agosto de 2026</b> y estar plenamente identificada en el proceso, <b>JAMÁS FUI NOTIFICADA PERSONALMENTE "
            "CON NINGUNA RESOLUCIÓN NI CONMINATORIA EN EL INMUEBLE</b> conforme exige imperativamente el <b>Artículo 427 Parágrafo II de la Ley N° 439</b>, "
            "por lo que cualquier supuesto plazo de entrega se encuentra legalmente en <b>estricto cero (0)</b>, resultando nulo de pleno derecho el "
            "decreto paralelo de <b>fs. 3614 (10/11/2026)</b> que pretende practicar notificaciones anónimas por <i>«rasgos fisonómicos»</i> sin presencia "
            "de la <b>Defensoría de la Niñez y Adolescencia (Art. 60 CPE y Arts. 12, 124 y 188 Ley N° 548; Cargo Oficial DNA Sucre N° 4301 de 23/11/2026)</b>.",
            st_body,
        ),
        make_pair_plate(
            im_mem5a,
            "Apersonamiento documentado acreditando residencia continua con las niñas desde el 05 de agosto de 2026 y cero notificación",
            im_dna1,
            "Cargo Oficial DNA Sucre N° 4301 (23/11/2026): Intervención tutelar en favor de Cloe (16 años) y Alana (5 años)",
            st_cap=st_cap,
            max_w_cm=7.4,
            max_h_cm=9.4,
        ),
        PageBreak(),
        Paragraph("II. DENUNCIA DE MUTILACIÓN DEL ENVÍO A SALA POR EL JUZGADO 7° CIVIL Y LÁMINA PROBATORIA DE IDENTIDAD DE LAS MENORES.-", st_h2),
        Paragraph(
            "Al elevar obrados de forma incompleta tras más de 144 horas de retención ilegal, el Juzgado 7° Civil <b>mutiló deliberadamente las piezas "
            "relativas a nuestro apersonamiento, las Cédulas de Identidad de mis hijas menores, la Oposición Incidental de Terceros (Art. 427.III–IV CPC) "
            "y los Cargos SIREJ N° 18557391 y N° 18563137</b>. Por ello, presentamos directamente ante esta Sala Superior el legajo íntegro de pruebas "
            "para su verificación inmediata:",
            st_body,
        ),
        make_pair_plate(
            im_ci_1,
            "Acreditación documental de Cédulas de Identidad de Yoselin Rosales (6329000) y las menores Cloe (15735117) y Alana (16509140)",
            ev_3614 if ev_3614.is_file() else im_ci_2,
            "Decreto paralelo impugnado de fs. 3614 (10/11/2026, «rasgos fisonómicos») emitido omitiendo a la DNA Sucre",
            st_cap=st_cap,
            max_w_cm=7.4,
            max_h_cm=9.4,
        ),
        Spacer(1, 5),
        Paragraph("III. POR TANTO (PETITORIO TUTELAR EN SEGUNDA INSTANCIA).-", st_h2),
        Paragraph(
            "<b>PRIMERO.-</b> Tenerme por legalmente apersonada ante esta Sala Civil, Comercial y Social Segunda por derecho propio y en representación "
            "materna de mis hijas menores <b>Cloe Arandia Rosales (16 años)</b> y <b>Alana Gil Rosales (5 años)</b> (Art. 60 CPE y Ley N° 548).<br/>"
            "<b>SEGUNDO.-</b> Ordenar al Juzgado 7° Civil remitir en el día sin mutilación la totalidad de nuestros memoriales y oposiciones retenidos "
            "(Arts. 263.I y 281.II CPC), suspendiendo de inmediato cualquier mandamiento o diligencia por <i>«rasgos fisonómicos»</i> (fs. 3614) por "
            "encontrarse el plazo del <b>Art. 427.II CPC en estricto cero (0)</b> ante la falta absoluta de notificación personal desde el <b>05 de agosto "
            "de 2026</b>, y disponiendo la intervención obligatoria de la <b>Defensoría de la Niñez y Adolescencia de Sucre</b>.<br/>"
            "<b>OTROSÍ ÚNICO.-</b> Adjunto íntegramente las 22 páginas del Expediente Unificado de Cédulas de Identidad, Memoriales de Niñez y Oposición "
            "de Terceros más el Cargo Oficial DNA Sucre N° 4301 (23/11/2026) y Confesión Judicial de fs. 2190–2191. Domicilio telemático en Casillero "
            "SIREJ RPA N° 5571820JCSG y WhatsApp +591 69674560. Será Estricta Justicia.<br/>Sucre, 26 de noviembre de 2026.",
            st_body,
        ),
        Spacer(1, 8),
    ]

    left_cell = make_rl_image_fit(sig_yoselin, 5.0 * cm, 2.4 * cm) if (sig_yoselin and sig_yoselin.is_file()) else Spacer(5.0 * cm, 2.4 * cm)
    story.append(KeepTogether([
        Table([
            [left_cell, make_rl_image_fit(sig_abog, 5.6 * cm, 2.5 * cm)],
            [
                Paragraph("YOSELIN ROSALES BALCÁZAR<br/>C.I. N° 6329000 SC. — Parte / Tercera Opositora<br/>Madre de Cloe (16 años) y Alana (5 años)", st_sign),
                Paragraph("DR. JULIO CÉSAR SAAVEDRA GONZALES<br/>ABOGADO PATROCINANTE<br/>Matrícula RPA N° 5571820JCSG", st_sign),
            ],
        ], colWidths=[7.7 * cm, 7.7 * cm], style=TableStyle([
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, 0), "BOTTOM"),
            ("LINEABOVE", (0, 1), (-1, 1), 0.6, colors.black),
            ("TOPPADDING", (0, 1), (-1, 1), 4),
        ]))
    ]))

    doc.build(story, onFirstPage=on_page_a4_llano, onLaterPages=on_page_a4_llano)

    w = PdfWriter()
    for pg in PdfReader(io.BytesIO(buf.getvalue())).pages:
        w.add_page(pg)

    for titulo, path_p in [
        ("PRUEBA NIÑEZ 01 — CARGO OFICIAL DNA SUCRE N° 4301 (23/11/2026 — CLOE 16 AÑOS Y ALANA 5 AÑOS)", p_dna4301),
        ("PRUEBA NIÑEZ 02 — EXPEDIENTE UNIFICADO DE CARNETS DE IDENTIDAD, RESIDENCIA 05/08/2026 Y OPOSICIÓN (22 PÁGS.)", p_exp_ninez),
        ("PRUEBA NIÑEZ 03 — CONFESIÓN JUDICIAL DE ADJUDICATARIA (FS. 2190–2191) Y SEGUNDO DECRETO DE 22/10/2026", p_au10),
    ]:
        if path_p.is_file():
            for sp in PdfReader(io.BytesIO(make_separator_page_bytes(titulo, f"NUREJ 10147359 · Sala Civil y Social 2ª · {path_p.name}"))).pages:
                w.add_page(sp)
            append_pdf_smart(w, path_p, compress_if_over_mb=1.2, dpi_scale=1.25, q=54)

    suffix = "FIRMADO" if (sig_yoselin and sig_yoselin.is_file()) else "PENDIENTE_FIRMA_YOSELIN"
    out_f = OUT_REV / f"02E_SALA_CIVIL_2__NUREJ_10147359__APERSONAMIENTO_YOSELIN_ROSALES_NINAS_CLOE_Y_ALANA_5_AGOSTO_Y_PRUEBAS_{suffix}.pdf"
    with out_f.open("wb") as f:
        w.write(f)
    shutil.copy2(out_f, ROJA_REV / out_f.name)

    render_pdf_page_img(out_f, 1, ART_DIR / "preview_yoselin_p1.png", scale=1.75)
    render_pdf_page_img(out_f, 2, ART_DIR / "preview_yoselin_p2.png", scale=1.75)
    return out_f


def main() -> int:
    tmp_imgs = BASE_MASTER / "logs" / "tmp_laminas_26nov"
    tmp_imgs.mkdir(parents=True, exist_ok=True)
    sig_lucia_raw = BASE_MASTER / "00_ANEXOS_QR" / "firmas_escaneadas" / "clean_lucia_vargas_firma.png"
    sig_lucia = make_transparent_signature_png(sig_lucia_raw, tmp_imgs / "rgba_lucia.png")
    sig_tapia = make_transparent_signature_png(SIG_TAPIA_RAW, tmp_imgs / "rgba_tapia.png")
    sig_abog  = make_transparent_signature_png(SIG_ABOG_RAW,  tmp_imgs / "rgba_abog.png")

    f_lucia = build_02d_lucia_vargas(tmp_imgs, sig_lucia, sig_tapia, sig_abog)
    mem_lucia_pags = 3
    render_pdf_page_img(f_lucia, 1, ART_DIR / "preview_lucia_p1.png", scale=1.75)
    render_pdf_page_img(f_lucia, mem_lucia_pags, ART_DIR / "preview_lucia_p3_firmas.png", scale=1.75)

    f_yos = build_02e_yoselin_rosales_con_ninas(tmp_imgs, sig_abog, sig_yoselin=None)

    for f in (f_lucia, f_yos):
        mb = f.stat().st_size / (1024 * 1024)
        pags = len(PdfReader(str(f)).pages)
        print(f"  • {f.name} -> {pags} págs. | {mb:.2f} MB {'[OK <= 9.5 MB]' if mb <= 9.5 else '[EXCEDE!]'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
