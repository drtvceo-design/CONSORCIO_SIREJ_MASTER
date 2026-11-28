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
            "<b>1. Ya soy parte identificada en obrados, hoy 27/11/2026 se sorteó Vocal Relatora y soy cliente activa del propio Banco Ganadero S.A.:</b> "
            "Tomando conocimiento del reparto electrónico de hoy <b>27 de noviembre de 2026 a hrs. 08:58:41</b> que designó como Vocal Relatora a la "
            "<b>Dra. Sandra Medrano Bautista (Vocal 1 — Sala Civil 2ª)</b>, acredito que desde el <b>07 de septiembre de 2026 (fs. 1930–1945)</b> "
            "cursan en obrados nuestras Cédulas de Identidad, que el <b>20 de octubre de 2026 "
            "(fs. 2190–2191, Cargo SIREJ N° 18448821)</b> la propia adjudicataria Sra. María Patricia Pinto Cueto confesó judicialmente nuestra "
            "habitación junto a mis dos hijas menores pidiendo oficiar a la DNA, y que en el <b>Segundo Decreto de 22 de octubre de 2026</b> la propia "
            "Jueza 7ª Civil consignó expresamente mi nombre completo y la presencia de mis hijas. Más aún: soy <b>CLIENTE ACTIVA del propio Banco "
            "Ganadero S.A.</b> y el Gerente de Agencia Sucre conoce personalmente que conformo núcleo familiar estable con el Dr. Ignacio Pastor Tapia "
            "Vargas y que habitamos de manera real, continua e ininterrumpida dicha vivienda familiar <b>desde el 05 de agosto de 2026</b>.<br/>"
            "<b>2. Ausencia total de notificación personal o <i>in situ</i> (cómputo en estricto cero «0») y Tenaza Defensorial activa:</b> Pese a vivir allí públicamente con mis "
            "dos hijas menores desde el <b>05 de agosto de 2026</b> y estar plenamente identificada en el proceso, <b>JAMÁS FUI NOTIFICADA PERSONALMENTE "
            "CON NINGUNA RESOLUCIÓN NI CONMINATORIA EN EL INMUEBLE</b> conforme exige imperativamente el <b>Artículo 427 Parágrafo II de la Ley N° 439</b>, "
            "por lo que cualquier supuesto plazo de entrega se encuentra legalmente en <b>estricto cero (0)</b>, resultando nulo de pleno derecho el "
            "decreto paralelo de <b>fs. 3614 (10/11/2026)</b> que pretende practicar notificaciones anónimas por <i>«rasgos fisonómicos»</i> sin presencia "
            "de la <b>Defensoría de la Niñez y Adolescencia (Art. 60 CPE y Arts. 12, 124 y 188 Ley N° 548; Cargo Oficial DNA Sucre N° 4301 de 23/11/2026)</b> "
            "y bajo supervisión abierta de la <b>Defensoría del Pueblo (Caso DP/SSP/19406/2026, Art. 5 nums. 1 y 3 Ley N° 870)</b>.",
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
            "SIREJ RPA N° 5571820JCSG y WhatsApp +591 69674560. Será Estricta Justicia.<br/>Sucre, 27 de noviembre de 2026.",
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


def build_espejos_juzgado7_juzgado14_laboral3_y_magistratura(
    tmp_imgs: Path,
    sig_lucia: Path,
    sig_yoselin: Path,
    sig_tapia: Path,
    sig_marvin: Path,
    sig_abog: Path,
) -> list[Path]:
    """
    Construye en A4 B/N (< 8.5 MB cada uno) con TODAS LAS PRUEBAS DOCUMENTALES Y QR ADJUNTAS:
      1) 02F_JUZGADO_7_CIVIL__NUREJ_10147359: Martirio en Espejo (Dr. Tapia) ante J7° Civil de todo lo radicado en Sala Civil 2ª + Denuncia Ley 025 + SEPREC QR 9W29XVMAN6 + CIC ASFI 1476065720 + VIS 10025 + Auto 1126/26 + Cargos Sala.
      2) 02G_JUZGADO_7_CIVIL__NUREJ_10147359: Reiteración y Puesta en Conocimiento en J7° Civil de Sra. Lucía Vargas Sandoval (80 años, Asiento B-2 USD 50.000) + Pruebas Adulto Mayor + Cargo Sala 18608522.
      3) 02H_JUZGADO_7_CIVIL__NUREJ_10147359: Apersonamiento y Oposición Directa en J7° Civil de Yoselin Rosales Balcázar + niñas Cloe (16) y Alana (5) (Art. 427.II CPC plazo 0 contra fs. 3614) + Cargo DNA 4301 + 22 págs. Carnets + Confesión fs. 2190.
      4) 03C_JUZGADO_14_CIVIL__NUREJ_10122780: Martirio en Espejo en J14° Civil (Lalo Hoffmann — Prelación Hipotecaria USD 90.000 Asiento B-8 QR D0YMRD5UAn07, Congelamiento Bs. 205.000, Intangibilidad 50% y Radicatoria Sala Civil) + Pruebas completas.
      5) 05B_JUZGADO_11_CIVIL__NUREJ_10137921: Martirio en Espejo en J11° Civil (Banco BISA — Impersonería SEPREC 1199706/2026 QR 6MN94L5MM5, AV 674/2.026 y Acumulación Suspensiva Art. 346.IV CPC al J14°) + Pruebas completas.
      6) 06B_JUZGADO_3_TRABAJO__NUREJ_10169733 y 07B_JUZGADO_3_TRABAJO__NUREJ_10209417: Martirio en Espejo en J3° Laboral (Sarah y Carla Loayza — Conminatoria de Subida en el Día y Puesta en Conocimiento de Quejas radicadas en Sala Social 1ª Cargos 18611679 y 18611718, bajo estricta separación societaria VASER LIPO CENTER S.R.L. + Marvin Medrano + Velo Art. 195 C.Com.) + Pruebas QR y AV 131/2026.
      7) 08A_MAGIS_JD2__NUREJ_10215137, 08B_MAGIS_JD1__NUREJ_10216301 y 08C_MAGIS_JD2__NUREJ_10216299: Arrime Sobreviniente y Subsanación Preventiva Unificada con Principio de Informalismo (Art. 7.VII Acuerdo 020/2018), Prueba Trasladada (AV 131/2026) y Códigos QR.
    """
    styles = getSampleStyleSheet()
    st_n = ParagraphStyle("MN", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=14.0, leading=17.5, spaceAfter=4)
    st_d = ParagraphStyle("MD", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=12.5, leading=15.6, spaceAfter=5)
    st_s = ParagraphStyle("MS", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=11.3, leading=14.5, alignment=TA_JUSTIFY, spaceAfter=7)
    st_h = ParagraphStyle("MH", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=11.8, leading=14.8, spaceBefore=6, spaceAfter=3)
    st_b = ParagraphStyle("MB", parent=styles["Normal"], fontName="Helvetica", fontSize=11.5, leading=15.2, alignment=TA_JUSTIFY, spaceAfter=5)
    st_g = ParagraphStyle("MG", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=9.4, leading=12.0, alignment=TA_CENTER)

    CARGOS_HOY = BASE_MASTER / "03_CARGOS_ENVIADOS" / "ENVIOS_26_NOV_2026"
    HOFF_DIR = Path("/Users/kuchimac/Desktop/casos actualizados al 20 de noviembre/LALO HOFFMANN")
    BISA_PRUEBAS = Path(
        "/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS/00_PAQUETES_ORDENADOS_CON_PRUEBAS_Y_CARGOS_26_NOV_2026/"
        "01_BANCO_BISA_NUREJ_10137920__SALA_CIVIL_2DA_Y_JUZGADO_14_FIRMADOS_CON_PRUEBAS/"
        "02_JUZGADO_14_CIVIL__EJECUCION_AUTO_1261_REPOSICION_18583533_SEPREC_Y_ACUMULACION/03_PRUEBAS_ADJUNTAS_EN_ORDEN"
    )
    P_AV131 = Path(
        "/Users/kuchimac/Desktop/casos actualizados al 20 de noviembre/GRENNY BOLLIN VIRUEZ /"
        "12_PRUEBAS_Y_MEMORIALES_LISTOS_IMPRIMIR_PDF_Y_WORD_POR_PROCESO_MAGISTRATURA/"
        "PROCESO_02A_CNS_CARCEL_COACCION_Y_AV_131_2026_NUREJ_10140091/"
        "PRUEBA_01_ESTRELLA_Auto_de_Vista_Firme_131_2026_02_Sep_2026_Coaccion_Carcel_y_Art195_fs_327_329vta.pdf"
    )
    ANEXO_LAB_QR = BASE_MASTER / "00_ANEXOS_QR" / "anexo_laboral_srl_qr.pdf"
    ANEXO_CIV_QR = BASE_MASTER / "00_ANEXOS_QR" / "anexo_civil_qr.pdf"

    creados: list[Path] = []

    def compilar_paquete(nombre_out: str, bloques_story: list, anexos_lista: list[tuple[str, Path]]) -> Path:
        buf = io.BytesIO()
        doc = SimpleDocTemplate(
            buf, pagesize=A4,
            topMargin=5.0 * cm, bottomMargin=2.8 * cm, leftMargin=2.8 * cm, rightMargin=2.8 * cm,
            title=nombre_out,
        )
        doc.build(bloques_story, onFirstPage=on_page_a4_llano, onLaterPages=on_page_a4_llano)
        w = PdfWriter()
        for pg in PdfReader(io.BytesIO(buf.getvalue())).pages:
            w.add_page(pg)
        for tit, pf in anexos_lista:
            if pf and pf.is_file():
                for sp in PdfReader(io.BytesIO(make_separator_page_bytes(tit, f"Archivo verificado: {pf.name[:85]}"))).pages:
                    w.add_page(sp)
                append_pdf_smart(w, pf, compress_if_over_mb=1.0, dpi_scale=1.22, q=52)
        out_p = OUT_REV / nombre_out
        with out_p.open("wb") as fh:
            w.write(fh)
        shutil.copy2(out_p, ROJA_REV / out_p.name)
        creados.append(out_p)
        return out_p

    def tabla_firmas_2(s_izq: Path, txt_izq: str, s_der: Path, txt_der: str) -> KeepTogether:
        return KeepTogether([
            Table([
                [make_rl_image_fit(s_izq, 5.0 * cm, 2.3 * cm), make_rl_image_fit(s_der, 5.3 * cm, 2.4 * cm)],
                [Paragraph(txt_izq, st_g), Paragraph(txt_der, st_g)],
            ], colWidths=[7.7 * cm, 7.7 * cm], style=TableStyle([
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, 0), "BOTTOM"),
                ("LINEABOVE", (0, 1), (-1, 1), 0.6, colors.black),
                ("TOPPADDING", (0, 1), (-1, 1), 4),
            ]))
        ])

    def tabla_firmas_3(s1: Path, t1: str, s2: Path, t2: str, s3: Path, t3: str) -> KeepTogether:
        return KeepTogether([
            Table([
                [make_rl_image_fit(s1, 4.5 * cm, 2.2 * cm), make_rl_image_fit(s2, 4.5 * cm, 2.2 * cm), make_rl_image_fit(s3, 4.9 * cm, 2.3 * cm)],
                [Paragraph(t1, st_g), Paragraph(t2, st_g), Paragraph(t3, st_g)],
            ], colWidths=[5.1 * cm, 5.1 * cm, 5.2 * cm], style=TableStyle([
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, 0), "BOTTOM"),
                ("LINEABOVE", (0, 1), (-1, 1), 0.6, colors.black),
                ("TOPPADDING", (0, 1), (-1, 1), 4),
            ]))
        ])

    EXORDIO_VAR2 = (
        "con el aval y auxilio técnico-pericial del Consorcio Legal y de Peritos de las Asociaciones Accidentales "
        "<b>«ELEUSIS ÍCONO» (EP N° 116/2026, Cert. SEPREC N° 1167778/2026, QR: 901A4BUK1U)</b> y "
        "<b>«PANACEA ÍCONO» (EP N° 117/2026, Cert. SEPREC N° 1167791/2026, QR: 7UX1K2IF0A)</b>, "
        "<b>CASARED S.R.L. (NIT/SEPREC 474366027, QR: RGYC7EFWG7, Poder N° 186/2026 QR: DF8UK6GZOG)</b> y "
        "<b>EL CENTENIAL S.R.L. (NIT/SEPREC 471860025, Cert. SEPREC 1136039/2026, QR: KTAA2YCNIA)</b>, "
        "bajo el patrocinio profesional titular del <b>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG — HABILITADO · ICACH N° 4582)</b>"
    )

    # 0) 12 — JUZGADO 8° CIVIL (NUREJ EXCLUSIVO 10171640 — DOBLE CERROJO CONTRA DECRETO FS. 780 VTA. NOTIFICADO 27/11/2026)
    DIR_NOTIF_J8 = BASE_MASTER / "06_BOVEDA_CAPTURAS_CONGELADAS_26_NOV_2026" / "05_NOTIFICACION_JUZGADO_8_27_NOV_2026"
    p_j8_notif = DIR_NOTIF_J8 / "NOTIFICACION_27_NOV_2026__JUZGADO_8_CIVIL__NUREJ_10171640__FS_775_A_780_VTA_DECRETO_26_NOV_2026.pdf"
    p_j8_sirej = DIR_NOTIF_J8 / "SIREJ_VIVO_10171640_EXPEDIENTE_20261127_1230.pdf"

    def make_story_j8() -> list:
        return [
            HRFlowable(width="100%", thickness=0.9, color="black", spaceAfter=4),
            Paragraph("NUREJ EXCLUSIVO DE LA PRESENTE CAUSA: 10171640 (4° CUERPO · CASA POKONAS)", st_n),
            Paragraph("SEÑOR JUEZ DEL JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL (SUCRE - CHUQUISACA).-", st_d),
            Paragraph(
                "SUMA SIMÉTRICA NUMERADA (ART. 69 CPC): "
                "1. CUMPLE EN FORMA CATEGÓRICA E INEQUÍVOCA LA ACLARACIÓN PREVIA DEL DECRETO DE 26/11/2026 (FS. 780 VTA., NOTIFICADO EL 27/11/2026), "
                "DEJANDO ESTABLECIDO QUE LA TOTALIDAD DE LAS PETICIONES DE FS. 775–780 (CARGO SIREJ N° 18597343) CORRESPONDE ÚNICA Y EXCLUSIVAMENTE "
                "AL PRESENTE PROCESO NUREJ 10171640, HABIÉNDOSE INVOCADO EL AUTO INTERLOCUTORIO N° 1069/2026 DE 26/10/2026 (FS. 669–670) ESTRICTAMENTE "
                "COMO PRUEBA DOCUMENTAL TRASLADADA DE ESTE MISMO ESTRADO (ART. 150 CPC); "
                "2. EXIGE PASE INMEDIATO A DESPACHO Y PRONUNCIAMIENTO DE AUTO INTERLOCUTORIO MOTIVADO REGISTRADO EN LIBRO DE TOMAS DE RAZÓN (ARTS. 210 Y "
                "211 CPC; ART. 115.II CPE) QUE REDUZCA EL EMBARGO EJECUTIVO DEL ASIENTO B-25 AL UN TERCIO (1/3 — 33,33 %) AMPARADO EN EL ASIENTO A-5 "
                "AL 05/05/2023 (ARTS. 1363.I, 1369, 1372.I Y 1374 CC), LIBERANDO Y DISPONIENDO MEDIDA PRECAUTORIA DE NO INNOVAR / STATU QUO SOBRE LOS "
                "DOS TERCIOS (2/3 — 66,66 %) ALODIALES POSTERIORES (ASIENTOS A-6 SINPLU: myEPDJN6hsWs Y A-7; ARTS. 310 Y 326 CPC), CON RESERVA EXPRESA "
                "DE SUSPENSIÓN COACTIVA POR PREJUDICIALIDAD PENAL (AUTO DE VISTA S.C.C. II N° 611/2026 PÁGS. 4 Y 10; AUTO DE VISTA SCCI N° 487/2026 Y "
                "ART. 400.II CPC); "
                "3. DENTRO DEL PLAZO FATAL DE TRES (3) DÍAS HÁBILES, INTERPONE RECURSO DE REPOSICIÓN BAJO ALTERNATIVA DE APELACIÓN EN EFECTO DEVOLUTIVO "
                "(ARTS. 253, 254.I–V, 260.II Y 322 CPC) CONTRA LA CONMINATORIA INTIMIDATORIA DE MULTAS Y LA OMISIÓN DE RESOLVER EL FONDO CAUTELAR DE "
                "FS. 780 VTA. (SC 1207/2003-R, SC 0451/2004-R, SCP 0249/2014-S2 Y ARTS. 8.1 Y 33 LEY N° 387); "
                "4. ACREDITA CON CAPTURA OFICIAL DE HOY 27/11/2026 (HRS. 12:30) LA PERSISTENCIA DEL BLOQUEO INFORMÁTICO EN SIREJ REACT PESE AL OTROSÍ 3° "
                "DE FS. 780 Y AL COMPROBANTE SIREJ-WEB N° 18611727, CONMINANDO VINCULAR EN EL DÍA LA MATRÍCULA RPA N° 5571820JCSG Y ENTREGAR WEB-ID "
                "(ARTS. 82–84 CPC; ARTS. 94.I, 95 Y 121 LEY N° 025; ART. 78.I LEY N° 164 Y SCP 0114/2025-S2).— OTROSÍES.",
                st_s,
            ),
            HRFlowable(width="100%", thickness=0.5, color="black", spaceAfter=6),
            Paragraph(
                f"<b>DR. IGNACIO PASTOR TAPIA VARGAS</b>, mayor de edad, hábil por derecho, con C.I. N° 1115682 CH., Médico Cirujano Plástico "
                f"(Mat. Prof. N° T-677), propietario registral consolidado del 100 % alodial de la Vivienda N° 14 Tipo B de la Urbanización Pokonas "
                f"(Calle Teresa Vda. de Kolle N° 162, Matrícula DD.RR. N° <b>1.01.1.99.0003004</b>, Asiento A-10), actuando por derecho propio como "
                f"ejecutado dentro del <b>ÚNICO PROCESO SIGNADO CON EL NUREJ 10171640 (4° Cuerpo)</b> seguido originalmente por Franklin Pascual Rojas "
                f"Castellón († fallecido el 29/30 de octubre de 2025, Certificado de Defunción a fs. 139) y Miriam Holga Cabrera Verduguez Vda. de Rojas "
                f"(C.I. N° 1060339 CH., NIT unipersonal N° 703457033), {EXORDIO_VAR2}, ante Su Autoridad dentro de término hábil expongo, cumplo, recurro y pido:",
                st_b,
            ),
            Paragraph("I. CUMPLIMIENTO INEQUÍVOCO Y DEFINITIVO DEL «PREVIAMENTE» DE FS. 780 VTA. Y VERDAD JUDICIAL DE LA PRUEBA TRASLADADA (ART. 150 CPC).-", st_h),
            Paragraph(
                "Notificado el día de hoy <b>viernes 27 de noviembre de 2026</b> con el decreto de <b>26 de noviembre de 2026 (fs. 780 vta.)</b> —suscrito "
                "por Su Autoridad junto a la Secretaria Abg. Laura Julián Miguez—, cumplo en el acto y sin margen alguno de ambigüedad con la aclaración "
                "previa exigida: <b>DECLARO Y RATIFICO CATEGÓRICAMENTE QUE EL PRESENTE MEMORIAL Y LA TOTALIDAD ÍNTEGRA DE LAS SOLICITUDES FORMULADAS EN "
                "EL ESCRITO DE FOJAS 775 A 780 (CARGO SIREJ N° 18597343) SE INTERPONEN, TRAMITAN Y DEBEN RESOLVERSE ÚNICA Y EXCLUSIVAMENTE DENTRO DE ESTE "
                "PROCESO SIGNADO CON EL NUREJ 10171640</b>.<br/>"
                "Aclaro con lealtad procesal (Art. 62 CPC) que la cita efectuada en el texto argumentativo respecto al <b>Auto Interlocutorio N° 1069/2026 "
                "de 26 de octubre de 2026 (fojas 669 a 670)</b> dictado por Vuestro propio despacho judicial jamás obedeció a confusión de carátula, sino "
                "estrictamente al instituto legal expreso de la <b>PRUEBA DOCUMENTAL TRASLADADA reglado en el Artículo 150 de la Ley N° 439</b>, por cuanto "
                "dicha resolución pública emanada de Su propia Autoridad certifica con fe pública judicial (Art. 148.I.2 CPC y Art. 1289 CC) que en el "
                "remate protocolizado en el <b>Testimonio Judicial N° 182/2023 de 21/03/2023 (inscrito en el Asiento A-5 el 28/04/2023)</b> el suscrito "
                "<i>«solo se adjudicó una tercera parte del mismo (33,33 %) en lo PRO-INDIVISO, por ende no susceptible de desapoderamiento»</i>.",
                st_b,
            ),
            Paragraph("II. EXIGENCIA DE AUTO INTERLOCUTORIO MOTIVADO SOBRE REDUCCIÓN DE EMBARGO A UN TERCIO (1/3), ESPECIALIDAD HIPOTECARIA (ARTS. 1363.I, 1372.I Y 1374 CC) Y STATU QUO SOBRE LOS 2/3 ALODIALES.-", st_h),
            Paragraph(
                "Despejada en forma absoluta la observación formal previa, <b>queda prohibido por los Artículos 210, 211 y 213 Parágrafo II numeral 3 del CPC "
                "y el Artículo 115 Parágrafo II de la CPE eludir mediante simple providencia el pronunciamiento de fondo</b>:<br/>"
                "<b>1. Imposibilidad jurídica y registral de gravar o embargar el 100 % con base exclusiva en el Asiento A-5 (05/05/2023):</b> Conforme al "
                "tracto sucesivo oficial de la Matrícula DD.RR. N° <b>1.01.1.99.0003004</b>, el día <b>05 de mayo de 2023</b> —fecha de facción del "
                "Testimonio N° 894/2023 ante Notaría N° 2 por préstamo no bancarizado de $us. 30.000,00— el único antecedente dominial invocado en su "
                "Cláusula Quinta era el <b>Asiento A-5 (1/3 pro-indiviso)</b>. Las otras <b>dos terceras partes (2/3 = 66,66 %, valuadas comercialmente en "
                "$us. 270.000,00 dentro del avalúo pericial de $us. 405.000,00)</b> fueron adquiridas libre y alodialmente en instrumentos autónomos: "
                "el segundo tercio mediante <b>Escritura Pública N° 227/2023 (Código SINPLU: myEPDJN6hsWs, Asiento A-6, corroborada por Declaración "
                "Notarial de 23/11/2026 de Germán Edgar Gutiérrez Páez)</b> y el tercer tercio mediante <b>Escritura Pública N° 762/2023 de 08/05/2023 "
                "(inscrita recién el 11/05/2023 en el Asiento A-7)</b>, sin existir adenda hipotecaria alguna sobre dichos 2/3. En consecuencia, por mandato "
                "imperativo del <b>Principio de Especialidad Hipotecaria (Art. 1363.I CC)</b>, <b>Capacidad para Constituir Hipoteca Voluntaria (Art. 1372.I CC)</b>, "
                "<b>Hipoteca Judicial (Art. 1369 CC)</b> e <b>Hipoteca sobre Bienes Indivisos (Art. 1374 CC)</b>, el embargo ejecutivo del <b>Asiento B-25</b> "
                "debe reducirse y circunscribirse estrictamente a la alícuota de <b>UN TERCIO (1/3)</b>.<br/>"
                "<b>2. Sucesión procesal omitida (Art. 31 CPC), facturación cruzada SIAT y llave de Prejudicialidad Penal (Art. 400.II CPC):</b> Se deja "
                "constancia de la defunción del co-ejecutante Franklin Pascual Rojas Castellón (fs. 139, Art. 31.I y III CPC), de la presentación cruzada "
                "el 19/06/2026 de las Facturas Digitales SIAT N° 6 (Bs. 74.648,70) y N° 7 (Bs. 45.337,60) bajo giro comercial «CREDIOFF F & M» sin licencia "
                "ASFI (Arts. 486.II y 491 Ley N° 393; Art. 363 quáter, 337, 346 bis, 199 y 203 CP) y de lo expresamente establecido por el <b>Auto de Vista "
                "S.C.C. II N° 611/2026 de 26/10/2026 (Sala Civil Segunda, Págs. 4 y 10)</b> y el <b>Auto de Vista SCCI N° 487/2026 de 18/09/2026 (Sala Civil "
                "Primera, Cons. IV nums. 5 y 8)</b> respecto a la vía penal habilitada y la suspensión forzosa del <b>Art. 400.II CPC</b>, solicitando entre "
                "tanto <b>medida cautelar de no innovar / statu quo</b> prohibiendo cualquier acto de subasta sobre los dos tercios (2/3) alodiales.",
                st_b,
            ),
            Paragraph("III. RECURSO DE REPOSICIÓN BAJO ALTERNATIVA DE APELACIÓN (ARTS. 253, 254 Y 322 CPC) CONTRA LA CONMINATORIA DE MULTAS Y LA OMISIÓN DE PRONUNCIAMIENTO DE FS. 780 VTA.-", st_h),
            Paragraph(
                "Estando dentro de los tres (3) días hábiles desde la notificación de 27/11/2026 (Art. 254.II CPC), interpongo formal <b>RECURSO DE "
                "REPOSICIÓN BAJO ALTERNATIVA DE APELACIÓN EN EFECTO DEVOLUTIVO INMEDIATO (Arts. 253, 254.I–V, 260.II y 322 CPC)</b> contra el decreto de "
                "<b>fs. 780 vta.</b> en cuanto amenaza con imponer multas pecuniarias y posterga resolver la reducción cautelar del embargo:<br/>"
                "<b>a) Prohibición constitucional de sancionar el ejercicio del derecho a la defensa y de invocar prueba trasladada:</b> La jurisprudencia "
                "vinculante del Tribunal Constitucional (<b>SC 1207/2003-R, SC 0451/2004-R y SCP 0249/2014-S2; Art. 203 CPE</b>) establece que la presentación "
                "de memoriales e invocación de resoluciones públicas conexas constituye ejercicio legítimo de los derechos de petición e impugnación "
                "(Arts. 24, 115.II y 180.II CPE) y jamás falta de respeto ni obstrucción pasible de multa.<br/>"
                "<b>b) Incompetencia absoluta para sancionar disciplinariamente al patrocinio letrado (Art. 122 CPE y Ley N° 387):</b> Conforme al "
                "<b>Artículo 343 Parágrafo III del CPC</b> y los <b>Artículos 8 numeral 1 y 33 de la Ley N° 387 del Ejercicio de la Abogacía</b>, la potestad "
                "disciplinaria sobre el ejercicio profesional es privativa del Tribunal de Honor, siendo nulo de pleno derecho todo apercibimiento punitivo "
                "que busque inhibir la defensa técnica (Art. 105.I y 106.I CPC).",
                st_b,
            ),
            Paragraph("IV. PERSISTENCIA VERIFICADA HOY (27/11/2026 HRS. 12:30) DEL BLOQUEO EN SIREJ REACT Y CONMINATORIA A SECRETARÍA (ARTS. 94 Y 95 LEY N° 025).-", st_h),
            Paragraph(
                "Adjunto captura certificada extraída el día de hoy <b>27 de noviembre de 2026 a hrs. 12:30</b> del portal oficial <code>https://sirej.organojudicial.gob.bo/admin</code> "
                "bajo la sesión autenticada del patrocinante titular <b>RPA N° 5571820JCSG</b>, que demuestra que pese al Otrosí 3° de fs. 780 y al ingreso "
                "electrónico <b>SIREJ-WEB N° 18611727 de 26/11/2026</b>, Secretaría de su juzgado mantiene bloqueado el acceso al <b>NUREJ 10171640</b> "
                "(<i>«Usted no esta registrado como (Patrocinante/Parte) del expediente, consulte con secretaria de juzgado»</i>, <code>id: -999</code>), "
                "vulnerando el deber reglado de los <b>Artículos 94.I, 95 y 121 de la Ley N° 025</b>, <b>Arts. 82–84 del CPC</b> y <b>SCP 0114/2025-S2</b>.",
                st_b,
            ),
            Paragraph("V. POR TANTO: PETITORIO SIMÉTRICO Y CANDADO RECURSIVO.-", st_h),
            Paragraph(
                "<b>PRIMERO.-</b> Tener por cumplida categóricamente la aclaración previa de fs. 780 vta., estableciendo que todo lo impetrado a fs. 775–780 "
                "corresponde exclusivamente al <b>NUREJ 10171640</b>, y disponer pase en el día a despacho para dictar <b>Auto Interlocutorio motivado</b> "
                "(Arts. 210 y 211 CPC) reduciendo el embargo del <b>Asiento B-25 a UN TERCIO (1/3)</b> de la Matrícula 1.01.1.99.0003004, liberando y "
                "disponiendo <i>statu quo</i> de no innovar sobre los <b>dos tercios (2/3) alodiales (Asientos A-6 y A-7)</b>.<br/>"
                "<b>SEGUNDO.-</b> En vía de <b>Reposición</b>, dejar sin efecto la conminatoria de multas de fs. 780 vta.; y en caso de negativa o silencio, "
                "<b>CONCEDER LA APELACIÓN ALTERNATIVA EN EFECTO DEVOLUTIVO INMEDIATO</b> ante la Sala Civil de Turno (Arts. 254.IV, 260.II y 322 CPC).<br/>"
                "<b>TERCERO.-</b> Ordenar por Secretaría que en el día (24 horas) se vincule en <b>SIREJ React</b> al suscrito y a la matrícula "
                "<b>RPA N° 5571820JCSG</b> en todos los módulos del <b>NUREJ 10171640</b> y se franquee la clave <b>Web-ID</b>.<br/>"
                "<b>OTROSÍ ÚNICO.-</b> Adjunto: (1) Legajo íntegro de las 13 fojas notificadas el 27/11/2026 (fs. 775 a 780 vta.); (2) Captura oficial de "
                "bloqueo en SIREJ React de hoy 27/11/2026 hrs. 12:30; y (3) Credencial RPA y Certificados QR del Consorcio (Art. 78.I Ley N° 164). "
                "Domicilio procesal en Calle Colón N° 526 Of. 1 y telemático principal en Casillero SIREJ RPA N° 5571820JCSG, WhatsApp +591 69674560 / "
                "+591 76123237 y Ciudadanía Digital C.I. 1115682 CH. Será Estricta Justicia. Sucre, 27 de noviembre de 2026.",
                st_b,
            ),
            Spacer(1, 6),
        ]

    # Guardar ejemplar limpio en Carpeta Roja para papel y ejemplar firmado + anexos en OUT_REV
    buf_j8_l = io.BytesIO()
    SimpleDocTemplate(buf_j8_l, pagesize=A4, topMargin=5.0 * cm, bottomMargin=2.8 * cm, leftMargin=2.8 * cm, rightMargin=2.8 * cm, title="NUREJ 10171640 JUZGADO 8 CIVIL").build(
        make_story_j8() + [KeepTogether([Table([[Spacer(5.0 * cm, 2.2 * cm), Spacer(5.3 * cm, 2.2 * cm)], [Paragraph("DR. IGNACIO PASTOR TAPIA VARGAS<br/>C.I. N° 1115682 CH. — Ejecutado y Propietario 100%", st_g), Paragraph("DR. JULIO CÉSAR SAAVEDRA GONZALES<br/>ABOGADO PATROCINANTE · RPA N° 5571820JCSG", st_g)]], colWidths=[7.7 * cm, 7.7 * cm], style=TableStyle([("ALIGN", (0, 0), (-1, -1), "CENTER"), ("LINEABOVE", (0, 1), (-1, 1), 0.6, colors.black), ("TOPPADDING", (0, 1), (-1, 1), 4)]))])],
        onFirstPage=on_page_a4_llano, onLaterPages=on_page_a4_llano,
    )
    (ROJA_REV.parent / "ENVIAR_AL_JUZGADO_8_CIVIL_SUCRE__NUREJ_10171640__CUMPLE_ACLARACION_PREVIA_FS780VTA_REPOSICION_CON_APELACION_EXIGE_AUTO_INTERLOCUTORIO_1_TERCIO_Y_ALTA_SIREJ_A4.pdf").write_bytes(buf_j8_l.getvalue())

    compilar_paquete(
        "12_JUZGADO_8_CIVIL__NUREJ_10171640__DOBLE_CERROJO_ACLARACION_PREVIA_FS780VTA_REPOSICION_CON_APELACION_AUTO_INTERLOCUTORIO_1_TERCIO_Y_ALTA_SIREJ_FIRMADO_A4.pdf",
        make_story_j8() + [
            tabla_firmas_2(
                sig_tapia, "DR. IGNACIO PASTOR TAPIA VARGAS<br/>C.I. N° 1115682 CH. — Ejecutado y Propietario 100%",
                sig_abog, "DR. JULIO CÉSAR SAAVEDRA GONZALES<br/>ABOGADO RPA N° 5571820JCSG",
            )
        ],
        [
            ("PRUEBA J8-01 — NOTIFICACIÓN DE 27/11/2026 Y DECRETO IMPUGNADO DE FS. 780 VTA. (NUREJ 10171640)", p_j8_notif),
            ("PRUEBA J8-02 — VERIFICACIÓN VIVA DE BLOQUEO EN SIREJ REACT HOY 27/11/2026 HRS. 12:30 (NUREJ 10171640)", p_j8_sirej),
            ("PRUEBA J8-03 — CREDENCIAL RPA 5571820JCSG Y CERTIFICADOS QR DEL CONSORCIO (ART. 78.I LEY 164)", ANEXO_CIV_QR),
        ],
    )

    # 1) 02F — JUZGADO 7° CIVIL (NUREJ 10147359 — MARTIRIO EN ESPEJO DR. TAPIA CON PRUEBAS)
    c_gan_t1 = next(iter(sorted(CARGOS_HOY.glob("CARGO_SIREJ_10147359_02A_*.pdf"))), None)
    c_gan_ld = next(iter(sorted(CARGOS_HOY.glob("CARGO_SIREJ_10147359_02D_*.pdf"))), None)
    compilar_paquete(
        "02F_JUZGADO_7_CIVIL__NUREJ_10147359__MARTIRIO_ESPEJO_RADICATORIA_SALA_CIVIL_2_SEPREC_QR_9W29XVMAN6_VIS_10025_Y_PRUEBAS_A4.pdf",
        [
            HRFlowable(width="100%", thickness=0.9, color="black", spaceAfter=4),
            Paragraph("NUREJ: 10147359 (EXP. N° 90/2023 · EN ALZADA SALA CIVIL 2ª REG. FS. 3346–3352)", st_n),
            Paragraph("SEÑORA JUEZA PÚBLICO CIVIL Y COMERCIAL N° 7 DE LA CAPITAL (SUCRE - CHUQUISACA).-", st_d),
            Paragraph(
                "SUMA: 1. PONE EN CONOCIMIENTO FORMAL EL SORTEO DE VOCAL RELATORA PRACTICADO HOY 27/11/2026 A HRS. 08:58:41 EN SALA CIVIL "
                "SEGUNDA (DRA. SANDRA MEDRANO BAUTISTA — VOCAL 1), LA RADICATORIA DE LOS TRES TOMOS DE PRUEBAS EN ESPEJO Y QUEJA "
                "(CARGOS SIREJ WEB N° 18608457, 18608463, 18608472 Y 18608522) Y LA INTERPOSICIÓN DE DEMANDA "
                "DISCIPLINARIA AUTÓNOMA POR OPINIÓN ANTICIPADA EN EL AUTO SIMPLE N° 1126/26 (ART. 187.5 LEY N° 025); "
                "2. CONMINA POR ÚLTIMA VEZ A SECRETARÍA A COSER, FOLIAR Y ELEVAR EN EL DÍA SIN MUTILACIÓN LOS SEIS (6) CARGOS SIREJ "
                "POST FS. 3611 (18533324, 18547083, 18557391, 18557439, 18563137 Y 18563152 — ARTS. 259.2, 263.I Y 281.II CPC); "
                "3. EXIGE AUTO INTERLOCUTORIO MOTIVADO DE ORDEN PÚBLICO SOBRE LA CADUCIDAD DE MATRÍCULA 1028421024 AL DEMANDAR (42 DÍAS "
                "Y 722 DÍAS SIN ACTUALIZACIÓN EN 2023–2024, PÁG. 49), REVOCATORIA EXPRESA DEL PODER N° 365/2020 EL 20/05/2025 (PÁG. 40) Y "
                "FIRMA CONJUNTA COPULATIVA «Y» (PÁGS. 23 Y 36 DEL CERTIFICADO SEPREC N° 1199780/2026, QR: 9W29XVMAN6), CRÉDITO VIS N° 10025 "
                "AL 4,00 % (REPORTE CORE 8441 Y CIC-ASFI N° 1476065720; ART. 2.II LEY N° 1670 Y ART. 82.II LEY N° 393), EXTINCIÓN IPSO JURE "
                "DEL TESTIMONIO 110/2008 (ARTS. 1309, 1310.2 Y 1316.2 C.COM.), PREJUDICIALIDAD PENAL (CUD 101102012600430, ART. 400.II CPC) Y "
                "SUSPENSIÓN TOTAL DE FS. 3614 Y DE TODO DESEMBOLSO (ART. 427.II–IV CPC).— OTROSÍ CON PRUEBAS.",
                st_s,
            ),
            HRFlowable(width="100%", thickness=0.5, color="black", spaceAfter=6),
            Paragraph(
                f"<b>DR. IGNACIO PASTOR TAPIA VARGAS</b>, con C.I. N° 1115682 CH., de generales conocidas dentro del proceso coactivo "
                f"<b>NUREJ 10147359</b>, {EXORDIO_VAR2}, ante Su Autoridad con respeto expongo y pido:",
                st_b,
            ),
            Paragraph("I. SORTEO DE VOCAL RELATORA HOY 27/11/2026 (HRS. 08:58:41) Y QUEJA ANTIMUTILACIÓN RADICADA EN SALA CIVIL SEGUNDA (ARTS. 263.I Y 281.II CPC).-", st_h),
            Paragraph(
                "Pongo en conocimiento formal de su despacho que hoy <b>viernes 27 de noviembre de 2026 a hrs. 08:58:41</b> la alzada radicada "
                "ante la <b>Sala Civil, Comercial y Social Segunda (Lugar Secundario 18168009, Reg. Sala fs. 3346–3352)</b> fue sorteada a la "
                "Vocal Relatora <b>Dra. Sandra Medrano Bautista (Vocal 1)</b>, donde ya obran anexados los tres Tomos íntegros del Dossier Espejo "
                "Antimutilación (<b>Cargos SIREJ Web N° 18608457, 18608463, 18608472 y 18608522</b>) y las oposiciones tutelares de la adulta mayor "
                "de 80 años <b>Sra. Lucía Vargas Sandoval (Asiento B-2 por $us. 50.000,00)</b> y de las menores <b>Cloe (16 años)</b> y <b>Alana "
                "(5 años)</b> (<b>Cargo Oficial DNA Sucre N° 4301</b>). Habiéndose retenido ilegalmente el testimonio por más de 144 horas vencido "
                "el plazo fatal de 24 horas del <b>Artículo 263 Parágrafo I del CPC</b> (recaudos al 100 % en Cargos 18547083 y 18557439), exijo que "
                "Secretaría eleve en el día el cuaderno complementario íntegro con los <b>seis (6) Cargos SIREJ post fs. 3611</b> sin cercenar una sola foja.",
                st_b,
            ),
            Paragraph("II. IMPERSONERÍA TRIPLE SEPREC (QR: 9W29XVMAN6), CRÉDITO VIS 10025 AL 4,00 % (CIC-ASFI 1476065720), PREJUDICIALIDAD PENAL Y ART. 427 CPC.-", st_h),
            Paragraph(
                "<b>1.</b> El <b>Certificado Específico SEPREC N° 1199780/2026 (50 págs., QR: 9W29XVMAN6)</b> prueba con fe pública tasada "
                "(Arts. 29.5, 31 y 165 C.Com.; Ley N° 1398; Art. 78.I Ley N° 164 y Art. 148.III CPC): (i) <b>Página 49</b>: Matrícula 1028421024 "
                "vencida 42 días al demandar el 12/07/2023 y 722 días continuos sin actualización en 2023–2024; (ii) <b>Página 40</b>: revocatoria "
                "expresa del <b>Poder N° 365/2020</b> inscrita el <b>20/05/2025</b> (once meses antes del remate de 13/04/2026); y (iii) <b>Páginas "
                "23 y 36</b>: régimen mancomunado de firma conjunta copulativa «Y».<br/>"
                "<b>2.</b> El <b>Reporte Histórico CIC-ASFI N° 1476065720 (corte 30/09/2026)</b> y el <b>Reporte Core 8441</b> prueban el saldo "
                "inalterado de <b>Bs. 450.223,53</b> post-adjudicación de Bs. 994.028,31, la naturaleza regulada de la <b>Operación VIS N° 10025 al "
                "4,00 %</b> (Art. 2.II Ley N° 1670; Arts. 66, 71 y 82.II Ley N° 393; Leyes N° 1294 y 1319; supervisión ASFI T-1501412228), la "
                "extinción <i>ipso jure</i> de la línea <b>Testimonio N° 110/2008</b> (Arts. 1309, 1310.2 y 1316.2 C.Com.), el anatocismo nulo "
                "(Art. 412 CC) y la prejudicialidad penal suspensiva dentro del <b>CUD 101102012600430 (Art. 400.II CPC)</b>.<br/>"
                "<b>3.</b> Bajo la Tenaza Defensorial activa (<b>DNA Sucre Cargo N° 4301</b>, <b>Defensoría del Pueblo DP/SSP/19406/2026</b> y "
                "<b>Adulto Mayor Leyes N° 369 y 223</b>), rige prohibición legal absoluta de ejecutar <b>fs. 3614 («rasgos fisonómicos»)</b> o "
                "desembolsar dineros conforme al <b>Artículo 427 Parágrafos II, III y IV del CPC</b>.",
                st_b,
            ),
            Paragraph("III. PETITORIO CONCRETO.-", st_h),
            Paragraph(
                "<b>PRIMERO.-</b> Tener presente el sorteo de Vocal Relatora hoy 27/11/2026 en Sala Civil Segunda y ordenar por Secretaría la remisión "
                "complementaria íntegra en el día de los 6 Cargos SIREJ retenidos post fs. 3611 (Arts. 263.I y 281.II CPC).<br/>"
                "<b>SEGUNDO.-</b> Pronunciar Auto Interlocutorio motivado en Libro de Tomas de Razón (Arts. 210–211 CPC) sobre el incidente de orden "
                "público de impersonería registral (Poder revocado N° 365/2020, QR: 9W29XVMAN6), disponiendo la suspensión inmediata de toda diligencia "
                "sobre fs. 3614 y del desembolso de fondos (Arts. 400.II y 427.II–IV CPC).<br/>"
                "<b>OTROSÍ ÚNICO.-</b> Adjunto en calidad de prueba documental con validación QR: (1) Certificado SEPREC Matrícula Vencida "
                "(QR: U65DHJSRAA) y Certificado Específico SEPREC N° 1199780/2026 (QR: 9W29XVMAN6); (2) Reporte Histórico CIC-ASFI N° "
                "1476065720 y Respuestas VIS 10025; (3) Auto Simple N° 1126/26 (fs. 3608–3611); y (4) Comprobante Oficial SIREJ Web de "
                "radicatoria en Sala Civil Segunda. Domicilio telemático: RPA 5571820JCSG y WhatsApp +591 69674560. "
                "Será Justicia. Sucre, 27 de noviembre de 2026.",
                st_b,
            ),
            Spacer(1, 6),
            tabla_firmas_2(
                sig_tapia, "DR. IGNACIO PASTOR TAPIA VARGAS<br/>C.I. N° 1115682 CH. — Ejecutado",
                sig_abog, "DR. JULIO CÉSAR SAAVEDRA GONZALES<br/>ABOGADO RPA N° 5571820JCSG",
            ),
        ],
        [
            ("PRUEBA J7-01 — COMPROBANTE OFICIAL SIREJ SALA CIVIL SEGUNDA (26/11/2026)", c_gan_t1),
            ("PRUEBA J7-02 — CERTIFICADO SEPREC MATRÍCULA VENCIDA (QR: U65DHJSRAA)", GAN_DIR / "03_CERTIFICADO_SEPREC_MATRICULA_1028421024_VENCIDA_31_MAY_2023_QR_U65DHJSRAA_2_PAGS.pdf"),
            ("PRUEBA J7-03 — CERTIFICADO ESPECÍFICO SEPREC N° 1199780/2026 (50 PÁGS. · QR: 9W29XVMAN6)", GAN_DIR / "01_CERTIFICADO_ESPECIFICO_SEPREC_1199780_2026_QR_9W29XVMAN6_50_PAGS.pdf"),
            ("PRUEBA J7-04 — REPORTE HISTÓRICO CIC-ASFI N° 1476065720 Y OPERACIÓN VIS 10025", GAN_DIR / "07_REPORTE_HISTORICO_CIC_ASFI_1476065720_CORTE_30_SEP_2026_17_PAGS.pdf"),
            ("PRUEBA J7-05 — RESPUESTAS BGA VIS 10025 Y SUPERVISIÓN ASFI", GAN_DIR / "08_RESPUESTAS_BGA_1RA_INSTANCIA_335739_335990_336103_Y_CORREOS_ASFI_3_PAGS.pdf"),
            ("PRUEBA J7-06 — AUTO SIMPLE N° 1126/26 (FS. 3608–3611, HORA EN BLANCO)", GAN_DIR / "06_AUTO_SIMPLE_1126_26_FS_3608_3611_Y_SELLO_HORA_EN_BLANCO_9_PAGS.pdf"),
        ],
    )

    # 2) 02G — JUZGADO 7° CIVIL (NUREJ 10147359 — SRA. LUCÍA VARGAS SANDOVAL 80 AÑOS ASIENTO B-2 CON PRUEBAS)
    compilar_paquete(
        "02G_JUZGADO_7_CIVIL__NUREJ_10147359__OPOSICION_ESPEJO_ADULTA_MAYOR_LUCIA_VARGAS_ASIENTO_B2_USD50000_Y_PRUEBAS_A4.pdf",
        [
            HRFlowable(width="100%", thickness=0.9, color="black", spaceAfter=4),
            Paragraph("NUREJ: 10147359 (TERCERA ACREEDORA PREFERENTE ASIENTO B-2 · $US. 50.000,00)", st_n),
            Paragraph("SEÑORA JUEZA PÚBLICO CIVIL Y COMERCIAL N° 7 DE LA CAPITAL (SUCRE - CHUQUISACA).-", st_d),
            Paragraph(
                "SUMA: 1. PONE EN CONOCIMIENTO FORMAL SU APERSONAMIENTO Y OPOSICIÓN RADICADOS EN SEGUNDA INSTANCIA ANTE LA SALA "
                "CIVIL SEGUNDA (CARGO SIREJ WEB N° 18608522 DE 26/11/2026) EN TUTELA DE ADULTA MAYOR DE 80 AÑOS CON DISCAPACIDAD "
                "(ARTS. 67–71 CPE; LEYES N° 369 Y N° 223); "
                "2. EXIGE CUMPLIMIENTO ESTRICTO DE LA PROHIBICIÓN DE DESAPODERAMIENTO Y DE ENTREGA DE FONDOS AL BANCO HASTA LA "
                "RESOLUCIÓN FIRME Y PAGO PREFERENTE DE SU HIPOTECA DEL ASIENTO B-2 POR $US. 50.000,00 (ART. 427.III Y IV CPC Y "
                "FS. 3610 VLTA.), MÁS VINCULACIÓN EN LISTA DE PARTES SIREJ REACT (RPA 5571820JCSG).— OTROSÍ CON PRUEBAS.",
                st_s,
            ),
            HRFlowable(width="100%", thickness=0.5, color="black", spaceAfter=6),
            Paragraph(
                "<b>SRA. LUCÍA VARGAS SANDOVAL</b> (adulta mayor de 80 años con discapacidad certificada, titular del crédito "
                "hipotecario preferente del <b>Asiento B-2 por $us. 50.000,00</b> sobre Matrícula 1.01.1.99.0023182), asistida en "
                "tutela familiar (Art. 46 CPC) por mi hijo el <b>Dr. Ignacio Pastor Tapia Vargas</b> y patrocinada por el <b>Dr. Julio "
                "César Saavedra Gonzales (RPA N° 5571820JCSG)</b>, ante Su Autoridad expongo y pido:",
                st_b,
            ),
            Paragraph(
                "Habiendo formalizado mi apersonamiento y denuncia de mutilación de fojas ante la "
                "<b>Sala Civil, Comercial y Social Segunda (Cargo SIREJ Web N° 18608522, hoy 27/11/2026 sorteada a la Vocal Relatora Dra. Sandra Medrano Bautista)</b>, reitero en primera instancia mi "
                "<b>Oposición Incidental de Tercera Acreedora Hipotecaria Preferente (Art. 427 Parágrafos III y IV del CPC)</b> y la "
                "nulidad de las notificaciones clandestinas en tablero de <b>fs. 1801–1804</b> (Arts. 67–71 y 115.II CPE; Leyes N° 369 y N° 223). Conforme al propio reconocimiento de "
                "<b>fs. 3610 vlta. del Auto Simple N° 1126/26</b> y al avalúo judicial firme de <b>$us. 320.332,44</b>, pido a Su Autoridad: <b>PRIMERO.-</b> Ordenar la remisión inmediata "
                "sin recortes de mis memoriales a la Sala Civil Segunda (Arts. 263.I y 281.II CPC) y vincularme en Lista de Partes de SIREJ React con el <b>RPA "
                "N° 5571820JCSG</b>; y <b>SEGUNDO.-</b> Abstenerse bajo responsabilidad legal de librar mandamiento alguno o disponer "
                "pago o retención de fondos sin resolver mediante Auto Interlocutorio firme y cancelar con prelación mi acreencia preferente de <b>$us. "
                "50.000,00 (Asiento B-2)</b>.<br/>"
                "<b>OTROSÍ ÚNICO.-</b> Adjunto Comprobante SIREJ de Sala Civil Segunda, Solicitud Oficial ante Unidad del Adulto Mayor "
                "y Oposición Art. 427.III–IV CPC. Domicilio telemático: RPA 5571820JCSG y WhatsApp +591 69674560. "
                "Será Justicia. Sucre, 27 de noviembre de 2026.",
                st_b,
            ),
            Spacer(1, 6),
            tabla_firmas_3(
                sig_lucia, "SRA. LUCÍA VARGAS SANDOVAL<br/>Adulta Mayor (80 años)<br/>Asiento B-2 ($us. 50.000)",
                sig_tapia, "DR. IGNACIO P. TAPIA VARGAS<br/>C.I. 1115682 CH.<br/>Tutela Familiar (Art. 46 CPC)",
                sig_abog, "DR. JULIO CÉSAR SAAVEDRA G.<br/>ABOGADO RPA 5571820JCSG",
            ),
        ],
        [
            ("PRUEBA AM-01 — COMPROBANTE APERSONAMIENTO EN SALA CIVIL SEGUNDA (26/11/2026)", c_gan_ld),
            ("PRUEBA AM-02 — SOLICITUD TUTELA UNIDAD MUNICIPAL ADULTO MAYOR Y DISCAPACIDAD", DEF_DIR / "ENVIAR_A_LA_UNIDAD_MUNICIPAL_ADULTO_MAYOR_SUCRE__SOLICITUD_CONCRETA_TUTELA_SRA_LUCIA_VARGAS_SANDOVAL_80_ANOS_ASIENTO_B2_NUREJ_10147359_A4.pdf"),
            ("PRUEBA AM-03 — OPOSICIÓN INCIDENTAL DE TERCEROS ART. 427.III–IV CPC", DEF_DIR / "ENVIAR_AL_JUZGADO_7_CIVIL_SUCRE__OPOSICION_INCIDENTAL_TERCEROS_ART_427_III_IV_CPC_ADULTA_MAYOR_ASIENTO_B2_Y_NINAS_CLOE_ALANA_NUREJ_10147359_A4.pdf"),
        ],
    )

    # 3) 02H — JUZGADO 7° CIVIL (NUREJ 10147359 — YOSELIN ROSALES + NIÑAS CLOE Y ALANA EN 1ª INSTANCIA CON PRUEBAS)
    compilar_paquete(
        "02H_JUZGADO_7_CIVIL__NUREJ_10147359__APERSONAMIENTO_Y_OPOSICION_YOSELIN_ROSALES_NINAS_CLOE_Y_ALANA_DNA_4301_Y_PRUEBAS_A4.pdf",
        [
            HRFlowable(width="100%", thickness=0.9, color="black", spaceAfter=4),
            Paragraph("NUREJ: 10147359 (TUTELA SUPERIOR DE LAS NIÑAS CLOE [16] Y ALANA [5] · LEY N° 548)", st_n),
            Paragraph("SEÑORA JUEZA PÚBLICO CIVIL Y COMERCIAL N° 7 DE LA CAPITAL (SUCRE - CHUQUISACA).-", st_d),
            Paragraph(
                "SUMA: 1. RATIFICA APERSONAMIENTO DIRECTO Y OPOSICIÓN TUTELAR MATERNA EN PRIMERA INSTANCIA Y PONE EN CONOCIMIENTO "
                "SU APERSONAMIENTO ANTE LA SALA CIVIL SEGUNDA EN REPRESENTACIÓN DE SUS HIJAS MENORES CLOE ARANDIA ROSALES (16 AÑOS, "
                "C.I. 15735117) Y ALANA GIL ROSALES (5 AÑOS, C.I. 16509140) (ART. 60 CPE; ARTS. 12, 124 Y 188 LEY N° 548); "
                "2. EXIGE NULIDAD Y SUSPENSIÓN INMEDIATA DEL DECRETO PARALELO DE FS. 3614 («RASGOS FISONÓMICOS») POR ENCONTRARSE EL "
                "PLAZO DEL ARTÍCULO 427 PARÁGRAFO II DEL CPC EN ESTRICTO CERO (0) ANTE LA AUSENCIA TOTAL DE NOTIFICACIÓN PERSONAL "
                "PESE A NUESTRA RESIDENCIA CONTINUA DESDE EL 05 DE AGOSTO DE 2026 Y CONDICIÓN DE CLIENTE ACTIVA DEL PROPIO BANCO "
                "GANADERO S.A., DISPONIENDO INTERVENCIÓN DE LA DNA SUCRE (CARGO OFICIAL N° 4301) Y ALTA EN SIREJ REACT (RPA 5571820JCSG).",
                st_s,
            ),
            HRFlowable(width="100%", thickness=0.5, color="black", spaceAfter=6),
            Paragraph(
                "<b>YOSELIN ROSALES BALCÁZAR</b>, con <b>C.I. N° 6329000 SC.</b>, por derecho propio como parte/tercera opositora "
                "ya identificada en obrados (fs. 1930–1945, confesión de adjudicataria de fs. 2190–2191 y Segundo Decreto de 22/10/2026) "
                "y en representación materna de mis hijas menores <b>CLOE ARANDIA ROSALES (16 años)</b> y <b>ALANA GIL ROSALES (5 años)</b>, "
                "con habitación familiar continua desde el <b>05 de agosto de 2026</b> en Condominio Bancario, Lote A-4, Casa N° 103 "
                "(Bajo Tucsupaya, Sucre), patrocinada por el <b>Dr. Julio César Saavedra Gonzales (RPA N° 5571820JCSG)</b>, ante Su "
                "Autoridad con respeto me apersono, me opongo y pido:",
                st_b,
            ),
            Paragraph(
                "<b>1.</b> Pongo en conocimiento formal de Su Autoridad nuestro apersonamiento con legajo íntegro de pruebas presentado "
                "ante la <b>Sala Civil, Comercial y Social Segunda (donde hoy 27/11/2026 a hrs. 08:58:41 salió sorteada como Vocal Relatora la Dra. Sandra Medrano Bautista)</b>, denunciando que pese a residir públicamente en el hogar familiar "
                "con mis dos hijas menores desde el <b>05 de agosto de 2026</b> y ser yo misma <b>CLIENTE ACTIVA del propio Banco Ganadero "
                "S.A.</b> conocida por el Gerente de Agencia Sucre, <b>JAMÁS FUI NOTIFICADA PERSONALMENTE NI IN SITU CON RESOLUCIÓN O "
                "CONMINATORIA ALGUNA</b> conforme exige el <b>Artículo 427 Parágrafo II del CPC</b>, por lo que cualquier cómputo se halla "
                "en <b>estricto cero (0)</b>.<br/>"
                "<b>2.</b> En consecuencia, solicito a Su Autoridad: <b>PRIMERO.-</b> Tenerme por apersonada y vincular mi nombre y el "
                "<b>RPA N° 5571820JCSG</b> en Lista de Partes de SIREJ React; <b>SEGUNDO.-</b> Dejar sin efecto mediante Auto Interlocutorio motivado y suspender toda diligencia "
                "emergente del decreto nulo de <b>fs. 3614 («rasgos fisonómicos»)</b>, dando intervención obligatoria previa a la "
                "<b>Defensoría de la Niñez y Adolescencia de Sucre (Art. 60 CPE y Arts. 12, 124 y 188 Ley N° 548; Cargo Oficial N° 4301 de 23/11/2026)</b> y a la <b>Defensoría del Pueblo (DP/SSP/19406/2026)</b>, y elevando sin mutilación "
                "nuestros memoriales retenidos (Cargos SIREJ 18557391 y 18563137) a Sala Civil Segunda.<br/>"
                "<b>OTROSÍ ÚNICO.-</b> Adjunto Cargo Oficial DNA Sucre N° 4301, Expediente Unificado de 22 páginas (Cédulas de Identidad, "
                "residencia 05/08/2026 y Oposición) y Confesión de fs. 2190–2191. Domicilio telemático: RPA 5571820JCSG y WhatsApp +591 69674560. "
                "Será Justicia. Sucre, 27 de noviembre de 2026.",
                st_b,
            ),
            Spacer(1, 6),
            tabla_firmas_2(
                sig_yoselin, "YOSELIN ROSALES BALCÁZAR<br/>C.I. N° 6329000 SC. — Madre Tutelar<br/>Niñas Cloe (16) y Alana (5)",
                sig_abog, "DR. JULIO CÉSAR SAAVEDRA GONZALES<br/>ABOGADO RPA N° 5571820JCSG",
            ),
        ],
        [
            ("PRUEBA J7-NIÑEZ 01 — CARGO OFICIAL DNA SUCRE N° 4301 (23/11/2026)", GAN_DIR / "09_CARGO_OFICIAL_DNA_SUCRE_NRO_4301_23_NOV_2026_CLOE_Y_ALANA_4_PAGS.pdf"),
            ("PRUEBA J7-NIÑEZ 02 — EXPEDIENTE UNIFICADO CARNETS, RESIDENCIA 05/08/2026 Y OPOSICIÓN (22 PÁGS.)", DEF_DIR / "EXPEDIENTE_UNIFICADO_PRUEBAS_CARNETS_Y_MEMORIALES_NINEZ_CLOE_Y_ALANA_NUREJ_10147359.pdf"),
            ("PRUEBA J7-NIÑEZ 03 — CONFESIÓN JUDICIAL FS. 2190–2191 Y SEGUNDO DECRETO 22/10/2026", GAN_DIR / "10_AUTOS_22_OCT_2026_Y_CONFESION_ADJUDICATARIA_FS_2190_2191_13_PAGS.pdf"),
        ],
    )

    # 4) 03C — JUZGADO 14° CIVIL (NUREJ 10122780 — LALO HOFFMANN PANIAGUA MARTIRIO EN ESPEJO CON PRUEBAS QR)
    c_hoff_t1 = next(iter(sorted(CARGOS_HOY.glob("CARGO_PLATAFORMA_10122780_03A_*.pdf"))), None)
    compilar_paquete(
        "03C_JUZGADO_14_CIVIL__NUREJ_10122780__HOFFMANN_MARTIRIO_ESPEJO_CONGELAMIENTO_BS205000_PRELACION_USD90000_QR_Y_PRUEBAS_A4.pdf",
        [
            HRFlowable(width="100%", thickness=0.9, color="black", spaceAfter=4),
            Paragraph("NUREJ: 10122780 (TERCERÍA DE DERECHO PREFERENTE $US. 90.000,00 — ASIENTO B-8)", st_n),
            Paragraph("SEÑORA JUEZA PÚBLICO CIVIL Y COMERCIAL N° 14 DE LA CAPITAL (SUCRE - CHUQUISACA).-", st_d),
            Paragraph(
                "SUMA: 1. FORMALIZA APERSONAMIENTO TELEMÁTICO Y EXIGE VINCULACIÓN EN EL DÍA DE LA MATRÍCULA RPA N° 5571820JCSG EN "
                "LISTA DE PARTES DE SIREJ REACT (ARTS. 94.I, 95 Y 121 LEY N° 025); "
                "2. PONE EN CONOCIMIENTO FORMAL EL INGRESO ANTE SALA CIVIL DE LOS TOMOS I Y II EN ESPEJO (COMPROBANTES OFICIALES DE "
                "26/11/2026) Y EXIGE REMISIÓN ÍNTEGRA SIN MUTILACIÓN DEL TESTIMONIO DE ALZADA CON LOS 6 BLOQUES DE FS. 441 VTA.–442; "
                "3. EXIGE CONGELAMIENTO ESTRICTO EN EL TECHO REGISTRAL INOPONIBLE DE BS. 205.000,00, RECHAZO DE LA PLANILLA USURARIA "
                "DE BS. 392.088,00 (FS. 435), INTANGIBILIDAD DEL 50 % GANANCIAL Y RESGUARDO DE LA PRELACIÓN HIPOTECARIA DE $US. "
                "90.000,00 DEL ASIENTO B-8 (ESCRITURA PÚBLICA N° 16/2023 · QR DIRNOPLU: D0YMRD5UAn07; ART. 427.III–IV CPC).— OTROSÍ.",
                st_s,
            ),
            HRFlowable(width="100%", thickness=0.5, color="black", spaceAfter=6),
            Paragraph(
                f"<b>DR. IGNACIO PASTOR TAPIA VARGAS</b>, con C.I. N° 1115682 CH., en condición acreditada de <b>Tercerista de Derecho "
                f"Preferente y Acreedor Hipotecario por $us. 90.000,00 inscrito en el Asiento B-8 sobre el 100 % de la Matrícula "
                f"1.01.1.99.0065038</b> (Escritura Pública N° 16/2023 y Poder N° 12/2023 con <b>Código QR DIRNOPLU: D0YMRD5UAn07</b>), "
                f"{EXORDIO_VAR2}, ante Su Autoridad expongo y pido:",
                st_b,
            ),
            Paragraph(
                "<b>1.</b> Verificado hoy <b>27 de noviembre de 2026</b> en el portal oficial SIREJ React que su Secretaría aún mantiene bloqueada "
                "la matrícula <b>RPA N° 5571820JCSG</b> dentro del <b>NUREJ 10122780</b> (<code>id: -999</code>), exijo ordenar en el día dicha alta "
                "informática (Arts. 94.I, 95 y 121 Ley N° 025; SCP 0114/2025-S2) y la remisión íntegra en 24 horas (Arts. 259.2, 263.I y 281.II CPC) "
                "del Testimonio de Alzada concedido el 07/10/2026 con los 6 bloques de fs. 441 vta.–442, poniendo en conocimiento formal el depósito "
                "ante <b>Sala Civil</b> de los Tomos I y II íntegros en espejo (Comprobantes Oficiales de 26/11/2026).<br/>"
                "<b>2.</b> Exijo resolución mediante Auto Interlocutorio motivado (Arts. 210–211 CPC) sobre nuestra impugnación contra la planilla "
                "usuraria y anatocista de <b>Bs. 392.088,00 (fs. 435, Cargo SIREJ 18327508; Arts. 409–414 CC)</b> que vulnera el techo registral "
                "máximo oponible a terceros de <b>Bs. 205.000,00</b> (Principio de Especialidad y Publicidad Registral, Arts. 1360, 1363.I, 1538 y "
                "1545 CC), la intangibilidad del 50 % ganancial y nuestra prelación hipotecaria preferente de <b>$us. 90.000,00 (Asiento B-8, "
                "liquidación de buena fe $us. 110.250,00)</b> con reserva expresa de subrogación legal (Art. 326 CC), quedando prohibido cualquier "
                "remate lesivo o entrega de dineros en perjuicio del tercerista preferente (Art. 427.III–IV CPC).<br/>"
                "<b>PETITORIO.- PRIMERO:</b> Vincular en el día el <b>RPA N° 5571820JCSG</b> en Lista de Partes de SIREJ React, entregar Web-ID y elevar sin "
                "mutilación los 6 bloques de fs. 441 vta. a Sala Civil. <b>SEGUNDO:</b> Congelar mediante Auto Interlocutorio motivado el límite registral en <b>Bs. 205.000,00</b>, "
                "rechazar la planilla de fs. 435 y resguardar la prelación preferente del Asiento B-8 ($us. 90.000,00, QR: D0YMRD5UAn07).<br/>"
                "<b>OTROSÍ ÚNICO.-</b> Adjunto Escritura Pública N° 16/2023 ($us. 90.000 QR: D0YMRD5UAn07), Liquidación de Buena Fe, "
                "Planilla observada de fs. 435 y Comprobante Oficial de Sala Civil. Domicilio telemático: RPA 5571820JCSG "
                "y WhatsApp +591 69674560. Será Justicia. Sucre, 27 de noviembre de 2026.",
                st_b,
            ),
            Spacer(1, 6),
            tabla_firmas_2(
                sig_tapia, "DR. IGNACIO PASTOR TAPIA VARGAS<br/>C.I. 1115682 CH. — Acreedor Asiento B-8 ($us. 90.000)",
                sig_abog, "DR. JULIO CÉSAR SAAVEDRA GONZALES<br/>ABOGADO RPA N° 5571820JCSG",
            ),
        ],
        [
            ("PRUEBA J14-HOFF 01 — COMPROBANTE OFICIAL SALA CIVIL (26/11/2026)", c_hoff_t1),
            ("PRUEBA J14-HOFF 02 — MEMORIAL BASE JUZGADO 14° CONGELAMIENTO BS. 205.000 Y SUBROGACIÓN", HOFF_DIR / "01_MEMORIALES_LIMPIOS_LISTOS_PARA_IMPRIMIR_A4" / "02_ENVIAR_AL_JUZGADO_14_CIVIL_SUCRE__NUREJ_10122780__CONGELAMIENTO_USURA_TECHO_BS205000_INTANGIBILIDAD_50_Y_SUBROGACION_A4.pdf"),
            ("PRUEBA J14-HOFF 03 — ESCRITURA PÚBLICA N° 16/2023 ($US. 90.000 ASIENTO B-8 · QR D0YMRD5UAn07)", HOFF_DIR / "03_TITULO_HIPOTECARIO_USD90000_QR_Y_ACUERDOS" / "01_Escritura_Publica_16_2023_USD90000_y_Poder_12_2023_Cecilia_Avila_QR_D0YMRD5UAn07.pdf"),
            ("PRUEBA J14-HOFF 04 — LIQUIDACIÓN BUENA FE ($US. 110.250) Y PLANILLA OBSERVADA FS. 435", HOFF_DIR / "03_TITULO_HIPOTECARIO_USD90000_QR_Y_ACUERDOS" / "03_Liquidacion_Buena_Fe_USD110250_y_Reserva_Subrogacion_12_Oct_2026.pdf"),
            ("PRUEBA J14-HOFF 05 — PLANILLA USURARIA BS. 392.088 IMPUGNADA (FS. 435)", HOFF_DIR / "05_MEMORIALES_ANTERIORES_Y_PLANILLAS_EXPEDIENTE" / "09_Cargo_SIREJ_18327508_21_Septiembre_2026_fs435_Planilla_Usuraria_Bs392088.pdf"),
        ],
    )

    # 5) 05B — JUZGADO 11° CIVIL (NUREJ 10137921 — BANCO BISA ESPEJO IMPERSONERÍA SEPREC QR 6MN94L5MM5 Y ACUMULACIÓN ART. 346.IV CPC)
    compilar_paquete(
        "05B_JUZGADO_11_CIVIL__NUREJ_10137921__BISA_IMPERSONERIA_SEPREC_1199706_QR_AV_674_2026_Y_SUSPENSION_ACUMULACION_J14_CON_PRUEBAS_A4.pdf",
        [
            HRFlowable(width="100%", thickness=0.9, color="black", spaceAfter=4),
            Paragraph("NUREJ: 10137921 (CONEXO CON PREVENCIÓN PREFERENTE EN JUZGADO 14° NUREJ 10137920)", st_n),
            Paragraph("SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 11 DE LA CAPITAL (SUCRE - CHUQUISACA).-", st_d),
            Paragraph(
                "SUMA: 1. ARRIMA EN PRUEBA TRASLADADA Y CON VALIDACIÓN QR EL CERTIFICADO ESPECÍFICO SEPREC N° 1199706/2026 "
                "(QR: 6MN94L5MM5) Y EL AUTO DE VISTA S.C.C. II N° 674/2.026 DE 26/11/2026, DENUNCIANDO DE ORDEN PÚBLICO LA "
                "AUSENCIA ABSOLUTA DE INSCRIPCIÓN EN SEPREC DEL TESTIMONIO DE PODER N° 29/2026 Y LA BAJA REGISTRAL DE MARTHA "
                "PRADEL EL 17/04/2026 (ARTS. 29.5, 31, 33, 76 Y 165 C.COM.; ART. 432 LEY N° 393; ARTS. 35.II Y 106.I CPC); "
                "2. EXIGE SUSPENSIÓN AUTOMÁTICA DE TODO TRÁMITE EJECUTIVO POR LA DEMANDA DE ACUMULACIÓN RADICADA EN EL JUZGADO "
                "PREVINIENTE 14° CIVIL (NUREJ 10137920, HRS. 15:17 VS. HRS. 15:22:28 — ART. 346.II–IV CPC) Y RESGUARDO DE LA "
                "UNIDAD MÉDICA «CLÍNICA VASER».— OTROSÍ CON PRUEBAS.",
                st_s,
            ),
            HRFlowable(width="100%", thickness=0.5, color="black", spaceAfter=6),
            Paragraph(
                f"<b>DR. IGNACIO PASTOR TAPIA VARGAS</b>, con C.I. N° 1115682 CH., {EXORDIO_VAR2}, dentro del proceso <b>NUREJ 10137921</b> "
                f"seguido por Banco BISA S.A., expongo y pido:",
                st_b,
            ),
            Paragraph(
                "Arrimo en calidad de prueba estatal sobreviniente verificable por lectura óptica QR en tres segundos (Art. 78.I Ley N° 164 y Art. 148.III "
                "CPC) el <b>Certificado Específico SEPREC N° 1199706/2026 de 06/11/2026 (QR: 6MN94L5MM5)</b> —que certifica que dentro "
                "de los 78 registros vigentes de representantes legales de Banco BISA S.A. NO figuran inscritos Juan Rodrigo Bellido "
                "Conchari ni María Eugenia Romay Flores (Testimonio de Poder N° 29/2026 inoponible conforme a los Arts. 29.5, 31, 33, 76 y 165 del Código "
                "de Comercio, Ley N° 1398 y Arts. 124 y 432 de la Ley N° 393) y que Martha Liliana Pradel causó baja el 17/04/2026—, junto "
                "con el <b>Auto de Vista S.C.C. II N° 674/2.026 de 26/11/2026</b> (Sala Civil Segunda) y la ejecución de los Puntos 2 y 3 del <b>Auto Simple N° 1261</b> "
                "y demanda de acumulación preferente radicada ante el <b>Juzgado 14° Civil (NUREJ 10137920, previniente por prelación horaria de las 15:17 frente a las 15:22:28)</b>.<br/>"
                "<b>PETITORIO.- PRIMERO:</b> Pronunciar Auto Interlocutorio motivado declarando de oficio y de orden público (Arts. 35.II, 106.I y 210 CPC) "
                "la ineficacia e impersonería sobrevenida del Poder N° 29/2026 no inscrito en SEPREC (Arts. 29.5 y 165 C.Com. y Art. 432 Ley N° 393). "
                "<b>SEGUNDO:</b> Disponer la <b>suspensión automática e inmediata</b> del trámite del presente proceso en cumplimiento imperativo del "
                "<b>Artículo 346 Parágrafos II al IV del CPC</b> mientras se resuelve la acumulación al Juzgado 14° Civil, resguardando la unidad médica "
                "inembargable «Clínica VASER» (Art. 318.3 CPC) y vinculando en el día el <b>RPA N° 5571820JCSG</b> en SIREJ React.<br/>"
                "<b>OTROSÍ ÚNICO.-</b> Adjunto Certificado SEPREC N° 1199706/2026 (QR: 6MN94L5MM5), Auto de Vista N° 674/2.026 y Cargo "
                "SIREJ de Explicación 24h en Sala Civil 2ª. Domicilio telemático: RPA 5571820JCSG y WhatsApp +591 69674560. Sucre, 27 de noviembre de 2026.",
                st_b,
            ),
            Spacer(1, 6),
            tabla_firmas_2(
                sig_tapia, "DR. IGNACIO PASTOR TAPIA VARGAS<br/>C.I. N° 1115682 CH. — Ejecutado",
                sig_abog, "DR. JULIO CÉSAR SAAVEDRA GONZALES<br/>ABOGADO RPA N° 5571820JCSG",
            ),
        ],
        [
            ("PRUEBA J11-BISA 01 — CERTIFICADO ESPECÍFICO SEPREC N° 1199706/2026 (QR: 6MN94L5MM5)", BISA_PRUEBAS / "Prueba_02__Certificado_Especifico_SEPREC_1199706_2026_Banco_BISA_QR_6MN94L5MM5_4_fs.pdf"),
            ("PRUEBA J11-BISA 02 — AUTO DE VISTA S.C.C. II N° 674/2.026 DE 26/11/2026", BISA_PRUEBAS / "Prueba_01__Auto_de_Vista_SCC_II_674_2026_de_26_Nov_2026_Sala_Civil_2da_3_fs.pdf"),
            ("PRUEBA J11-BISA 03 — DECRETO SALA CIVIL 2ª DE 16/11/2026 Y CARGO EXPLICACIÓN 24H", BISA_PRUEBAS / "Prueba_06__Cargo_Oficial_SIREJ_18611384_de_26_Nov_2026_Explicacion_24h_Sala_Civil_2da_1_fs.pdf"),
        ],
    )

    # 6) 06B y 07B — JUZGADO 3° DEL TRABAJO (SARAH 10169733 Y CARLA 10209417 — MARTIRIO EN ESPEJO CON SEPARACIÓN SOCIETARIA Y PRUEBAS QR)
    c_sarah = CARGOS_HOY / "CARGO_SIREJ_SALA_SOCIAL_1RA_18168005_10169733_20261126_210901.pdf"
    c_carla = CARGOS_HOY / "CARGO_SIREJ_SALA_SOCIAL_1RA_18168005_10209417_20261126_215027_A4_GRIS.pdf"
    for cod_p, nurej_l, actora_l, cargo_ss, cargo_num_ss, detalle_esp in [
        (
            "06B_JUZGADO_3_TRABAJO__NUREJ_10169733__SARAH_LOAYZA_MARTIRIO_ESPEJO_QUEJA_SALA_SOCIAL_18611679_VELO_ART195_Y_PRUEBAS_QR_A4.pdf",
            "10169733",
            "SARAH IRMA LOAYZA ROJAS (CAUSA N° 63/2024)",
            c_sarah,
            "18611679",
            "ejecución inmediata de la nulidad dispuesta en el Auto N° 20/2026, reconocimiento de personería exclusiva del Lic. Marvin Gilmar Medrano Chamoso (Poder N° 224/2026 QR: F37moRvsfJC2 y SEPREC N° 1176350/2026 QR: GX5X12Y891), inejecutabilidad de autos sin número o con NUREJ alterado y cumplimiento del Auto de Vista Firme N° 131/2026 (Art. 195 C.Com.)",
        ),
        (
            "07B_JUZGADO_3_TRABAJO__NUREJ_10209417__CARLA_LOAYZA_MARTIRIO_ESPEJO_QUEJA_SALA_SOCIAL_18611718_COMPULSA_MULTA_1000BS_Y_PRUEBAS_QR_A4.pdf",
            "10209417",
            "CARLA VALERIA LOAYZA REYES ORTIZ (CAUSA N° 47/2026)",
            c_carla,
            "18611718",
            "remisión forzosa en el día de la Compulsa ordenada en el propio Auto de 10/11/2026 y de las alzadas en Efecto Devolutivo inmediato (Art. 130 CPT y Arts. 259.2, 260.I–II y 322 CPC), suspensión legal e inexigibilidad de la multa nula de Bs. 1.000 del Punto SEXTO del Auto N° 639 (impugnada en 19h 06m mediante Cargo SIREJ N° 18563088, Arts. 216 y 398 CPC), confesión espontánea de la actora (Cargo SIREJ N° 18529351, Pág. 1 párr. 2) y cumplimiento del Auto de Vista Firme N° 131/2026",
        ),
    ]:
        compilar_paquete(
            cod_p,
            [
                HRFlowable(width="100%", thickness=0.9, color="black", spaceAfter=4),
                Paragraph(f"NUREJ: {nurej_l} · DEMANDANTE: {actora_l}", st_n),
                Paragraph("SEÑORA JUEZA DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE).-", st_d),
                Paragraph(
                    f"SUMA: 1. APERSONAMIENTO SOCIETARIO EXCLUSIVO DE «VASER LIPO CENTER S.R.L.» (NIT/SEPREC 183728027 · QR: GX5X12Y891, "
                    f"REP. LEGAL LIC. MARVIN GILMAR MEDRANO CHAMOSO, PODER N° 224/2026 QR: F37moRvsfJC2) Y COMPARECENCIA ESTRICTAMENTE AD "
                    f"CAUTELAM BAJO RESERVA EXPRESA DEL VELO SOCIETARIO (ART. 195 C.COM., SCP 0140/2019-S2 Y AUTO DE VISTA FIRME N° 131/2026); "
                    f"2. PONE EN CONOCIMIENTO FORMAL LA QUEJA DIRECTA Y DOSSIER ESPEJO RADICADOS HOY ANTE LA SALA SOCIAL Y ADMINISTRATIVA "
                    f"PRIMERA (CÓDIGO SIREJ-WEB N° {cargo_num_ss} DE 26/11/2026) Y EXIGE REMISIÓN ÍNTEGRA EN EL DÍA SIN MUTILACIÓN DE FOJAS "
                    f"(ARTS. 263.I Y 281.II CPC) MÁS VINCULACIÓN DEL RPA N° 5571820JCSG EN SIREJ REACT.— OTROSÍ CON PRUEBAS QR.",
                    st_s,
                ),
                HRFlowable(width="100%", thickness=0.5, color="black", spaceAfter=6),
                Paragraph(
                    f"<b>1. LIC. MARVIN GILMAR MEDRANO CHAMOSO</b>, C.I. N° 12740296, obrando como único Representante Legal vigente de "
                    f"la razón social empleadora autónoma <b>«VASER LIPO CENTER S.R.L.»</b> (Matrícula SEPREC y NIT N° <b>183728027</b>, "
                    f"Cert. SEPREC N° 1176350/2026 QR: <b>GX5X12Y891</b>; Poder N° 224/2026 QR DIRNOPLU: <b>F37moRvsfJC2</b>, en sucesión "
                    f"legal y registral a Rolando Germán Tapia Vargas, Poder N° 149/2019, Cert. SEPREC N° 1063112/2026 QR: <b>P06LR4CPOY</b>); "
                    f"y <b>2. DR. IGNACIO PASTOR TAPIA VARGAS</b>, C.I. N° 1115682 CH., compareciendo <b>única y exclusivamente bajo reserva "
                    f"expresa del velo societario y separación patrimonial del Artículo 195 del Código de Comercio, Revocatoria N° 173/2022, "
                    f"SCP 0140/2019-S2, SCP 0807/2017-S2, SCP 0684/2023-S4 y Cosa Juzgada del Auto de Vista Firme N° 131/2026 sin asumir "
                    f"legitimación pasiva personal</b>; ambos con el patrocinio del <b>Dr. Julio César Saavedra Gonzales (RPA N° 5571820JCSG)</b>, "
                    f"dentro del <b>NUREJ {nurej_l}</b>, exponemos y pedimos:",
                    st_b,
                ),
                Paragraph(
                    f"Bajo la primacía jerárquica constitucional de los <b>Artículos 410 Parágrafo II, 13.I, 14.IV, 23, 48.IV, 109.I, 115.II, "
                    f"122, 180.I, 203 y 308.I de la CPE</b>, <b>Ley N° 025 (Arts. 15–17 y 94–95)</b> y <b>Código de Comercio (Arts. 5, 25, 29, "
                    f"31, 127, 133, 165 y 195 / Ley N° 1398 SEPREC)</b> por encima del Decreto Ley preconstitucional N° 16896 (CPT), y aplicando "
                    f"la doctrina de anti-preclusión frente a vulneración de garantías y cosa juzgada aparente (<b>SCP 0450/2012, SC 0731/2010-R; "
                    f"Arts. 95.I, 105.II, 106.I, 226.II, 227 y 253.II CPC</b> por remisión del Art. 252 CPT), ponemos en conocimiento formal de "
                    f"su despacho que ha quedado radicada directamente ante la <b>Secretaría de Sala Social y Administrativa Primera (Unidad "
                    f"18168005, Comprobante Oficial SIREJ-WEB N° {cargo_num_ss})</b> nuestra Queja Directa por retención de alzada/compulsa "
                    f"(Arts. 263.I, 279 y 281.II CPC) junto con sus anexos probatorios QR para la {detalle_esp}.<br/>"
                    f"<b>PETITORIO.- PRIMERO:</b> Ordenar por Secretaría la costura, foliación y remisión íntegra en el día a la Sala Social "
                    f"y Administrativa Primera sin cercenar fojas ni bloquear la segunda instancia mediante efecto diferido ilegal o autos en blanco. "
                    f"<b>SEGUNDO:</b> Vincular en el día en Lista de Partes de SIREJ React exclusivamente como empleadora a <b>VASER LIPO CENTER "
                    f"S.R.L.</b> (Lic. Marvin Medrano) y la matrícula <b>RPA N° 5571820JCSG</b> (Arts. 94 y 95 Ley N° 025).<br/>"
                    f"<b>OTROSÍ ÚNICO.-</b> Adjuntamos Comprobante Oficial SIREJ-WEB N° {cargo_num_ss} de Sala Social 1ª, Instrumentales "
                    f"Societarias con Código QR (SEPREC 183728027 y Poder 224/2026) y Auto de Vista Firme N° 131/2026. Domicilio telemático: "
                    f"RPA 5571820JCSG, WhatsApp +591 69674560 y +591 76123237, y Ciudadanía Digital C.I. 1115682. Sucre, 27 de noviembre de 2026.",
                    st_b,
                ),
                Spacer(1, 6),
                tabla_firmas_3(
                    sig_marvin, "LIC. MARVIN G. MEDRANO CHAMOSO<br/>Rep. Legal VASER LIPO CENTER S.R.L.<br/>(NIT/SEPREC 183728027)",
                    sig_tapia, "DR. IGNACIO P. TAPIA VARGAS<br/>C.I. 1115682 CH. · AD CAUTELAM<br/>(Reserva Velo Art. 195 C.Com.)",
                    sig_abog, "DR. JULIO CÉSAR SAAVEDRA G.<br/>ABOGADO RPA 5571820JCSG",
                ),
            ],
            [
                (f"PRUEBA LAB-01 — COMPROBANTE OFICIAL SALA SOCIAL 1ª (SIREJ-WEB {cargo_num_ss})", cargo_ss),
                ("PRUEBA LAB-02 — AUTO DE VISTA FIRME N° 131/2026 DE 02/09/2026 (ART. 195 C.COM. Y RECLUSIÓN)", P_AV131),
                ("PRUEBA LAB-03 — CERTIFICADO SEPREC 183728027 (QR: GX5X12Y891) Y PODER 224/2026 (QR: F37moRvsfJC2)", ANEXO_LAB_QR),
            ],
        )

    # 6B) MARCELA VARGAS (NUREJ 10110331 — SALA SOCIAL 1ª Y JUZGADO 4° LABORAL) Y CAJA NACIONAL ACTUAL (NUREJ 10140091 — SALA SOCIAL 1ª Y JUZGADO 3° LABORAL)
    for cod_mc, nurej_mc, dest_mc, suma_mc, cuerpo_mc in [
        (
            "10A_SALA_SOCIAL_1RA__NUREJ_10110331__MARCELA_VARGAS_EJECUCION_5_LLAVES_AV157_ESPEJO_AV131_SOBRESEIMIENTO_PENAL_Y_QR_A4.pdf",
            "10110331 (CAUSA 30/21 · VOCAL RELATOR DR. ERICK MIRANDA FLORES)",
            "SEÑOR PRESIDENTE Y SEÑORES VOCALES DE LA SALA SOCIAL Y ADMINISTRATIVA PRIMERA DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA.-",
            "SUMA: 1. APERSONAMIENTO SOCIETARIO EXCLUSIVO DE «VASER LIPO CENTER S.R.L.» (NIT/SEPREC 183728027 · QR: GX5X12Y891, REP. LEGAL LIC. MARVIN GILMAR MEDRANO CHAMOSO, PODER N° 224/2026 QR: F37moRvsfJC2) Y COMPARECENCIA AD CAUTELAM BAJO RESERVA DEL VELO SOCIETARIO (ART. 195 C.COM., SCP 0140/2019-S2 Y AV N° 131/2026); 2. ANTE EL SORTEO DE VOCAL RELATOR DE 20/11/2026 Y NOTIFICACIÓN DE 24/11/2026, EXIGE APLICACIÓN ESTRICTA DE LAS 5 LLAVES DEL AUTO DE VISTA N° 157/2026 (11/09/2026) EN ESPEJO CON EL AUTO DE VISTA FIRME N° 131/2026 (02/09/2026), INTEGRACIÓN DE LOS 4 CARGOS SIREJ DE DOBLE ALZADA (18449421, 18489943, 18545685 Y 18551905) Y VALORACIÓN DEL SOBRESEIMIENTO PENAL FIRME (CUD 101102012300920).— OTROSÍ CON PRUEBAS QR.",
            "Compareciendo ante el sorteo de Vocal Relator practicado el <b>20/11/2026 (Dr. Erick Rodrigo Miranda Flores)</b> y providencia notificada el <b>24/11/2026</b>, acreditamos con validación óptica QR en tres segundos (Art. 78.I Ley N° 164) que la única persona jurídica empleadora es <b>VASER LIPO CENTER S.R.L. (NIT/SEPREC 183728027, QR: GX5X12Y891)</b> representada exclusivamente por el <b>Lic. Marvin Gilmar Medrano Chamoso (Poder N° 224/2026, QR: F37moRvsfJC2)</b>.<br/>"
            "<b>PETITORIO.- PRIMERO:</b> Tenernos por apersonados ante esta Sala Social Primera respetando la separación patrimonial del socio cuotista (<b>Art. 195 C.Com.</b>, Revocatoria N° 173/2022 y <b>Auto de Vista Firme N° 131/2026</b>). <b>SEGUNDO:</b> Resolver la Doble Alzada (Cargos SIREJ <b>18449421, 18489943, 18545685 y 18551905</b>) aplicando las 5 Llaves del <b>Auto de Vista N° 157/2026</b> y la verdad material del <b>Sobreseimiento Penal Ejecutoriado de 12/10/2026 (CUD 101102012300920)</b>, anulando cualquier pretensión ejecutiva personal. Domicilio telemático: RPA 5571820JCSG y WhatsApp +591 69674560. Sucre, 27 de noviembre de 2026.",
        ),
        (
            "10B_JUZGADO_4_TRABAJO__NUREJ_10110331__MARCELA_VARGAS_RESGUARDO_DOBLE_ALZADA_VELO_ART195_AV131_AV157_Y_QR_A4.pdf",
            "10110331 (CAUSA N° 30/21 · MARCELA IVONNE VARGAS VARGAS)",
            "SEÑOR(A) JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 4 DE LA CAPITAL (SUCRE).-",
            "SUMA: 1. RATIFICA PERSONERÍA SOCIETARIA EXCLUSIVA DE «VASER LIPO CENTER S.R.L.» (NIT/SEPREC 183728027 · QR: GX5X12Y891, LIC. MARVIN MEDRANO, PODER N° 224/2026) Y RESERVA DEL VELO SOCIETARIO (ART. 195 C.COM., AV FIRME N° 131/2026 Y AV N° 157/2026); 2. PONE EN CONOCIMIENTO RADICATORIA Y SORTEO DE VOCAL RELATOR EN SALA SOCIAL PRIMERA (20/11/2026) DENTRO DE LA DOBLE ALZADA (CARGOS SIREJ 18449421, 18489943, 18545685 Y 18551905) Y EXIGE ABSTENCIÓN DE CUALQUIER MEDIDA CONTRA EL SOCIO CUOTISTA.— OTROSÍ CON PRUEBAS QR.",
            "Ponemos en conocimiento formal que la Doble Alzada (Cargos SIREJ <b>18449421, 18489943, 18545685 y 18551905</b>) se halla sorteada y radicada ante el Vocal Relator de la <b>Sala Social y Administrativa Primera (20/11/2026)</b>.<br/>"
            "<b>PETITORIO.- PRIMERO:</b> Reconocer como único sujeto pasivo empleador a <b>VASER LIPO CENTER S.R.L. (Lic. Marvin Gilmar Medrano Chamoso, QR: GX5X12Y891 y F37moRvsfJC2)</b>, manteniendo indemne la libertad y patrimonio personal del socio cuotista conforme al <b>Art. 195 C.Com., AV N° 131/2026 y AV N° 157/2026</b>. <b>SEGUNDO:</b> Garantizar notificación telemática íntegra en Casillero SIREJ RPA 5571820JCSG y WhatsApp +591 69674560. Sucre, 27 de noviembre de 2026.",
        ),
        (
            "11A_SALA_SOCIAL_1RA__NUREJ_10140091__CNS_COACTIVO_ACTUAL_091_CUMPLIMIENTO_COSA_JUZGADA_AV_131_2026_VELO_ART195_Y_QR_A4.pdf",
            "10140091 (COACTIVO SOCIAL C.N.S. N° 08/2023 · N.C. 01/2022)",
            "SEÑOR PRESIDENTE Y SEÑORES VOCALES DE LA SALA SOCIAL Y ADMINISTRATIVA PRIMERA DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA.-",
            "SUMA: 1. APERSONAMIENTO SOCIETARIO CON VALIDACIÓN QR DE «VASER LIPO CENTER S.R.L.» (NIT/SEPREC 183728027 · QR: GX5X12Y891, LIC. MARVIN MEDRANO, PODER N° 224/2026) Y RESERVA DEL VELO SOCIETARIO (ART. 195 C.COM.); 2. ANTE LA PROVIDENCIA NOTIFICADA EL 23/11/2026, EXIGE CUMPLIMIENTO INMODIFICABLE DE LA COSA JUZGADA DEL AUTO DE VISTA FIRME N° 131/2026 DE 02/09/2026 (FS. 327–329 VTA.), INTANGIBILIDAD DE LA LIBERTAD Y PATRIMONIO DEL SOCIO CUOTISTA Y ENCAUZAMIENTO EXCLUSIVO CONTRA LA PERSONA JURÍDICA.— OTROSÍ CON PRUEBAS QR.",
            "Ante la notificación practicada el <b>23/11/2026</b> en esta Sala Social Primera dentro del <b>NUREJ 10140091 (Coactivo C.N.S. 08/2023)</b>, invocamos la autoridad de Cosa Juzgada del <b>Auto de Vista Firme N° 131/2026 de 02 de septiembre de 2026 (fs. 327–329 vta.)</b> dictado por Vuestra propia Sala en esta misma causa, que dejó sin efecto toda medida coactiva o de apremio personal contra el socio cuotista al amparo del <b>Artículo 195 del Código de Comercio</b>.<br/>"
            "<b>PETITORIO.- PRIMERO:</b> Tener por apersonado al único Representante Legal vigente de <b>VASER LIPO CENTER S.R.L. (Lic. Marvin Gilmar Medrano Chamoso, QR: GX5X12Y891 y F37moRvsfJC2)</b>. <b>SEGUNDO:</b> Hacer cumplir estrictamente la Cosa Juzgada del <b>Auto de Vista Firme N° 131/2026</b> prohibiendo cualquier desviación personal contra Ignacio Pastor Tapia Vargas. Domicilio telemático: RPA 5571820JCSG y WhatsApp +591 69674560. Sucre, 27 de noviembre de 2026.",
        ),
        (
            "11B_JUZGADO_3_TRABAJO__NUREJ_10140091__CNS_COACTIVO_ACTUAL_091_EJECUCION_AV_131_2026_EXCLUSION_SOCIO_ART195_Y_QR_A4.pdf",
            "10140091 (COACTIVO SOCIAL C.N.S. N° 08/2023 · N.C. 01/2022)",
            "SEÑORA JUEZA DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE).-",
            "SUMA: 1. EXIGE EJECUCIÓN ESTRICTA E INMEDIATA DEL AUTO DE VISTA FIRME N° 131/2026 DE 02/09/2026 (FS. 327–329 VTA.), EXCLUSIÓN DEFINITIVA DE COACCIÓN PERSONAL CONTRA EL SOCIO CUOTISTA (ART. 195 C.COM. Y SCP 0140/2019-S2) Y ACTUALIZACIÓN DE LISTA DE PARTES EN SIREJ REACT A NOMBRE EXCLUSIVO DE «VASER LIPO CENTER S.R.L.» (LIC. MARVIN MEDRANO, PODER N° 224/2026 QR: F37moRvsfJC2); 2. PONE EN CONOCIMIENTO DEMANDA DISCIPLINARIA AUTÓNOMA (ART. 188.I.12 Y 10 LEY N° 025).— OTROSÍ CON PRUEBAS QR.",
            "Ante la notificación de <b>23/11/2026</b> en el <b>NUREJ 10140091</b> y advirtiéndose que en Lista de Partes de SIREJ React aún se omite consignar a la persona jurídica empleadora, exigimos el acatamiento inmediato y sin dilación de la Cosa Juzgada del <b>Auto de Vista Firme N° 131/2026 de 02/09/2026 (fs. 327–329 vta.)</b>.<br/>"
            "<b>PETITORIO.- PRIMERO:</b> Registrar como sujeto coactivado exclusivamente a <b>VASER LIPO CENTER S.R.L. (NIT/SEPREC 183728027, Rep. Legal Lic. Marvin Gilmar Medrano Chamoso, QR: GX5X12Y891 y F37moRvsfJC2)</b>, absteniéndose de librar mandamiento, retención o conminatoria personal alguna contra el socio cuotista (<b>Art. 195 C.Com.</b>). <b>SEGUNDO:</b> Tener presente la acción disciplinaria autónoma promovida bajo la Ley N° 025. Domicilio telemático: RPA 5571820JCSG y WhatsApp +591 69674560. Sucre, 27 de noviembre de 2026.",
        ),
    ]:
        compilar_paquete(
            cod_mc,
            [
                HRFlowable(width="100%", thickness=0.9, color="black", spaceAfter=4),
                Paragraph(f"NUREJ: {nurej_mc}", st_n),
                Paragraph(dest_mc, st_d),
                Paragraph(suma_mc, st_s),
                HRFlowable(width="100%", thickness=0.5, color="black", spaceAfter=6),
                Paragraph(
                    "<b>1. LIC. MARVIN GILMAR MEDRANO CHAMOSO</b>, C.I. N° 12740296, único Representante Legal vigente de "
                    "<b>«VASER LIPO CENTER S.R.L.»</b> (NIT/SEPREC <b>183728027</b>, QR: <b>GX5X12Y891</b>; Poder N° 224/2026 QR: "
                    "<b>F37moRvsfJC2</b>); y <b>2. DR. IGNACIO PASTOR TAPIA VARGAS</b>, C.I. N° 1115682 CH., compareciendo <b>única "
                    "y exclusivamente bajo reserva expresa del velo societario (Art. 195 C.Com., Revocatoria N° 173/2022, SCP "
                    "0140/2019-S2 y Auto de Vista Firme N° 131/2026) sin asumir legitimación pasiva personal</b>; ambos con el "
                    "patrocinio del <b>Dr. Julio César Saavedra Gonzales (RPA N° 5571820JCSG)</b>, exponemos y pedimos:",
                    st_b,
                ),
                Paragraph(cuerpo_mc, st_b),
                Spacer(1, 6),
                tabla_firmas_3(
                    sig_marvin, "LIC. MARVIN G. MEDRANO CHAMOSO<br/>Rep. Legal VASER LIPO CENTER S.R.L.<br/>(NIT/SEPREC 183728027)",
                    sig_tapia, "DR. IGNACIO P. TAPIA VARGAS<br/>C.I. 1115682 CH. · AD CAUTELAM<br/>(Reserva Velo Art. 195 C.Com.)",
                    sig_abog, "DR. JULIO CÉSAR SAAVEDRA G.<br/>ABOGADO RPA 5571820JCSG",
                ),
            ],
            [
                ("PRUEBA ESTRELLA 01 — AUTO DE VISTA FIRME N° 131/2026 DE 02/09/2026 (COSA JUZGADA ART. 195 C.COM.)", P_AV131),
                ("PRUEBA ESTATAL QR 02 — CERTIFICADO SEPREC 183728027 (QR: GX5X12Y891) Y PODER 224/2026 (QR: F37moRvsfJC2)", ANEXO_LAB_QR),
            ],
        )

    # 7) 08A, 08B, 08C — MAGISTRATURA ACTIVOS (10215137 JD2 c/ J7°; 10216301 JD1 CON OBSERVACION; 10216299 JD2 PRESENTADO)
    compilar_paquete(
        "08A_MAGIS_JD2__NUREJ_10215137__ARRIME_SOBREVINIENTE_RETENCION_144H_HOJAS_SUELTAS_HORA_EN_BLANCO_Y_CARGOS_SALA_CON_PRUEBAS_A4.pdf",
        [
            HRFlowable(width="100%", thickness=0.9, color="black", spaceAfter=4),
            Paragraph("NUREJ DISCIPLINARIO: 10215137 (TRÁMITE N° 40/2026 · JUZGADO DISCIPLINARIO N° 2)", st_n),
            Paragraph("SEÑOR(A) JUEZ(A) DISCIPLINARIO(A) N° 2 DEL DISTRITO JUDICIAL DE CHUQUISACA — CONSEJO DE LA MAGISTRATURA.-", st_d),
            Paragraph(
                "SUMA: AL AMPARO DEL PRINCIPIO DE INFORMALISMO (ART. 7.VII ACUERDO N° 020/2018 Y ART. 4.L LEY N° 2341) Y VERDAD "
                "MATERIAL (ART. 180.I CPE), ARRIMA PRUEBA DOCUMENTAL SOBREVINIENTE DE VERIFICACIÓN EN TRES SEGUNDOS (RETENCIÓN DE "
                "ALZADA >144 HORAS EN >1.500 HOJAS SUELTAS, CONSTANCIA DE DEVOLUCIÓN CON HORA EN BLANCO EN FS. 3611 Y COMPROBANTES "
                "OFICIALES DE QUEJA ANTE SALA CIVIL SEGUNDA DE 26/11/2026) Y SOLICITA INSPECCIÓN OCULAR DISCIPLINARIA (ART. 197 "
                "LEY N° 025).— OTROSÍ.",
                st_s,
            ),
            HRFlowable(width="100%", thickness=0.5, color="black", spaceAfter=6),
            Paragraph(
                "<b>IGNACIO PASTOR TAPIA VARGAS</b>, con C.I. N° 1115682 CH., compareciendo <b>POR SÍ SOLO Y POR DERECHO PROPIO</b> "
                "(Art. 195.I Ley N° 025 y Art. 43 Acuerdo N° 020/2018), con domicilio real en Condominio Bancario Casa N° 103 (Bajo "
                "Tucsupaya) y procesal en Calle Colón N° 526 Of. 1 de Sucre, patrocinado por el <b>Dr. Julio César Saavedra Gonzales "
                "(RPA N° 5571820JCSG)</b>, dentro del <b>NUREJ 10215137 (Trámite N° 40/2026)</b>, expongo y pido:",
                st_b,
            ),
            Paragraph(
                "En estricta pureza disciplinaria y sin solicitar revisión jurisdiccional alguna (SCP 1840/2013 y SCP 0475/2025-S4), "
                "arrimo como prueba sobreviniente objetiva conforme al <b>Artículo 7 Parágrafos VII y VIII del Acuerdo N° 020/2018</b> "
                "y <b>Artículo 196 Parágrafo II de la Ley N° 025</b>: (1) el registro de devolución a Secretaría con la <b>hora en blanco</b> "
                "en la foja 3611 (10/11/2026); (2) la verificación electrónica en SIREJ React de hoy <b>27 de noviembre de 2026</b> que "
                "demuestra que recién el 26/11/2026 (16:43:38) y hoy <b>27/11/2026 (08:58:41, sorteo a Vocal 1 Sala Civil 2ª)</b> subió un "
                "testimonio incompleto tras más de <b>144 horas de retención ilegal</b> vencidas las 24 horas del Art. 263.I CPC, dejando "
                "retenidos sin elevar los seis (6) Cargos SIREJ post fs. 3611; y (3) el Comprobante Oficial de radicatoria de Queja ante Sala "
                "Civil Segunda (originales en Secretaría del Juzgado 7° Civil, Exp. 90/2023).<br/>"
                "<b>PETITORIO.- ÚNICO:</b> Tener por arrimada la prueba documental sobreviniente y disponer como medida precautoria "
                "disciplinaria (<b>Art. 197.I y II Ley N° 025</b>) la inspección y verificación actuarial del Libro de Tomas de Razón y de remisiones "
                "a Sala Civil Segunda. Domicilio telemático: RPA 5571820JCSG y WhatsApp +591 69674560. Sucre, 27 de noviembre de 2026.",
                st_b,
            ),
            Spacer(1, 6),
            tabla_firmas_2(
                sig_tapia, "DR. IGNACIO PASTOR TAPIA VARGAS<br/>C.I. N° 1115682 CH. — Denunciante por Derecho Propio",
                sig_abog, "DR. JULIO CÉSAR SAAVEDRA GONZALES<br/>ABOGADO RPA N° 5571820JCSG",
            ),
        ],
        [
            ("PRUEBA DISC-01 — COMPROBANTE QUEJA EN SALA CIVIL SEGUNDA (26/11/2026)", c_gan_t1),
            ("PRUEBA DISC-02 — AUTO SIMPLE 1126/26 CON HORA DE ENTREGA EN BLANCO (FS. 3611)", GAN_DIR / "06_AUTO_SIMPLE_1126_26_FS_3608_3611_Y_SELLO_HORA_EN_BLANCO_9_PAGS.pdf"),
            ("PRUEBA DISC-03 — CREDENCIALES Y FE PÚBLICA QR (ART. 78.I LEY 164)", ANEXO_CIV_QR),
        ],
    )

    # 08B (10216301 JD 1° NOTIFICADO HOY 27/11/2026 11:09:30), 08C (10216299 JD 2° FALTA GRAVISIMA) y 08D (10216352 JD 1° RECIBIDO HOY 27/11/2026 11:54:09)
    comp_dir = BASE_MASTER / "01_POR_FIRMAR"
    comps_4 = sorted(comp_dir.glob("MAGISTRATURA_025_COMPLEMENTACION_*_20261126_2242.pdf"))
    for pref_m, nurej_m, jd_num, estado_m, hito_sirej_m in [
        (
            "08B_MAGIS_JD1", "10216301", "1",
            "CON OBSERVACIÓN NOTIFICADA HOY 27/11/2026 A HRS. 11:09:30 — SUBSANACIÓN TEMPESTIVA EN EL DÍA (PLAZO 72H)",
            "notificado electrónicamente el día de hoy <b>viernes 27 de noviembre de 2026 a hrs. 11:09:30</b> con el <b>AUTO (observación) de 26/11/2026 hrs. 12:27:26</b> (plazo hábil de tres días que vence el miércoles 02/12/2026)",
        ),
        (
            "08C_MAGIS_JD2", "10216299", "2",
            "FALTA GRAVÍSIMA C/ DRA. GRENNY BOLLING VIRUEZ · ESTADO PRESENTADO — COMPLEMENTACIÓN PREVENTIVA 72H",
            "verificado hoy <b>27 de noviembre de 2026</b> en SIREJ React como <b>Proceso: FALTA GRAVÍSIMA contra GRENNY BOLLING VIRUEZ</b> (ingresado el 25/11/2026 a hrs. 13:10:14, Estado: PRESENTADO)",
        ),
        (
            "08D_MAGIS_JD1", "10216352", "1",
            "RECEPCIONADO HOY 27/11/2026 A HRS. 11:54:09 — COMPLEMENTACIÓN Y SUBSANACIÓN PREVENTIVA INMEDIATA 72H",
            "recepcionado el día de hoy <b>viernes 27 de noviembre de 2026 a hrs. 11:54:09</b> en este Juzgado Disciplinario N° 1 tras reparto de Plataforma Sucre",
        ),
    ]:
        anexos_m = [(f"COMPLEMENTACIÓN Y SUBSANACIÓN ESPECÍFICA VALIDADA #{idx+1} — {cp.stem}", cp) for idx, cp in enumerate(comps_4)]
        anexos_m.extend([
            ("PRUEBA TRASLADADA ESTRELLA — AUTO DE VISTA FIRME N° 131/2026 DE 02/09/2026", P_AV131),
            ("PRUEBA ESTATAL CON CÓDIGO QR — CERTIFICADO SEPREC 183728027 (QR: GX5X12Y891) Y CREDENCIAL RPA", ANEXO_LAB_QR),
        ])
        compilar_paquete(
            f"{pref_m}__NUREJ_{nurej_m}__SUBSANACION_Y_COMPLEMENTACION_PREVENTIVA_72H_INFORMALISMO_ART7_ACUERDO_020_2018_Y_PRUEBAS_QR_A4.pdf",
            [
                HRFlowable(width="100%", thickness=0.9, color="black", spaceAfter=4),
                Paragraph(f"NUREJ DISCIPLINARIO: {nurej_m} ({estado_m})", st_n),
                Paragraph(f"SEÑOR(A) JUEZ(A) DISCIPLINARIO(A) N° {jd_num} DEL DISTRITO JUDICIAL DE CHUQUISACA — CONSEJO DE LA MAGISTRATURA.-", st_d),
                Paragraph(
                    "SUMA: 1. DENTRO DEL PLAZO HÁBIL DE TRES (3) DÍAS (ARTS. 44.I IN FINE Y 110 DEL ACUERDO N° 020/2018) Y AL AMPARO "
                    "EXPRESO DEL PRINCIPIO DE INFORMALISMO (ART. 7.VII ACUERDO N° 020/2018 Y ART. 4.L LEY N° 2341) Y VERDAD MATERIAL "
                    "(ART. 180.I CPE), FORMALIZA SUBSANACIÓN INTEGRAL TEMPESTIVA, TAXATIVIDAD ESTRICTA 1-A-1 (EXCLUSIVAMENTE EN TIPOS VIGENTES "
                    "DE LA LEY N° 025 SIN NUMERALES EXPULSADOS POR LA SCP 0060/2015, CONTRA LA JUEZA 3ª DEL TRABAJO DRA. GRENNY BOLLING VIRUEZ, "
                    "INTUITU PERSONAE), SEPARACIÓN COMPETENCIAL DE OFICIO (ART. 189 NUMS. 1 Y 2 LEY N° 025) Y SALVAGUARDA DE INDEPENDENCIA "
                    "JURISDICCIONAL (SCP 1840/2013 Y SCP 0475/2025-S4); "
                    "2. ACOMPAÑA EJEMPLARES ESPECÍFICOS DE COMPLEMENTACIÓN DE LAS DEMANDAS AUTÓNOMAS INDIVIDUALES (CNS 10140091, CARLA 10209417, "
                    "PEDRO 10172236 Y SARAH 10169733), ARCHIVO EXACTO DE ORIGINALES (ART. 196.II LEY N° 025), PRUEBA TRASLADADA (AV 131/2026) Y "
                    "DOCUMENTOS CON CÓDIGO QR (ART. 78.I LEY N° 164), EXIGIENDO APERTURA DE PROCESO Y NOTIFICACIÓN TELEMÁTICA AL WHATSAPP +591 "
                    "69674560 Y BUZÓN SIREJ RPA N° 5571820JCSG.— OTROSÍ.",
                    st_s,
                ),
                HRFlowable(width="100%", thickness=0.5, color="black", spaceAfter=6),
                Paragraph(
                    f"<b>IGNACIO PASTOR TAPIA VARGAS</b>, con C.I. N° 1115682 CH., compareciendo <b>POR SÍ SOLO Y POR DERECHO PROPIO</b> "
                    f"(Art. 195.I Ley N° 025 y Art. 43 Acuerdo N° 020/2018), con <b>domicilio real</b> en Condominio Bancario, Lote A-4, "
                    f"Casa N° 103, Zona Bajo Tucsupaya de Sucre, y <b>domicilio procesal físico</b> en Calle Colón N° 526, Planta Baja, "
                    f"Oficina N° 1 de Sucre (Art. 44.I nums. 1–3 Acuerdo N° 020/2018), bajo el patrocinio del <b>Dr. Julio César Saavedra "
                    f"Gonzales (Matrícula RPA N° 5571820JCSG)</b>, dentro del expediente disciplinario <b>NUREJ {nurej_m}</b> ({hito_sirej_m}), "
                    f"con respeto expongo y pido:",
                    st_b,
                ),
                Paragraph(
                    f"Estando plenamente vigente el plazo legal de subsanación de tres (3) días hábiles (Art. 44.I <i>in fine</i> y Art. 110 del "
                    f"Acuerdo N° 020/2018) y al amparo directo del <b>Principio de Informalismo (Art. 7.VII Acuerdo N° 020/2018 y Art. 4 inc. l "
                    f"Ley N° 2341; SCP 0475/2025-S4)</b>, cumplo y formalizo <b>SUBSANACIÓN Y COMPLEMENTACIÓN INTEGRAL</b> para el presente "
                    f"<b>NUREJ {nurej_m}</b>:<br/>"
                    "<b>1) Individualización unipersonal estricta (Art. 184.I y 195.II Ley N° 025):</b> Se denuncia única y exclusivamente a la "
                    "<b>Dra. Grenny Bolling Viruez</b> (Jueza Titular del Juzgado 3° de Partido del Trabajo y Seguridad Social de Sucre, con "
                    "domicilio laboral en el Edificio del TDJ de Chuquisaca, <i>intuitu personae</i>), excluyendo de este proceso a cualquier "
                    "secretario o auxiliar subalterno.<br/>"
                    "<b>2) Taxatividad estricta 1-a-1 y depuración constitucional (SCP 0060/2015, SCP 0140/2012 y SCP 0770/2012):</b> Conforme al "
                    "principio de que 1 NUREJ = 1 Demanda Autónoma y 1 Hecho (tiempo + lugar + modo) = 1 Único Numeral vigente de la Ley N° 025, "
                    "queda expresamente retirada y excluida cualquier invocación dual o referencia a numerales declarados inconstitucionales "
                    "(<b>jamás Art. 186.8 ni Art. 187.3</b>), rigiendo exclusivamente la subsunción unívoca consignada en el ejemplar específico "
                    "aplicable del legajo adjunto (con remisión o desglose competencial de oficio entre Tribunal Colegiado por Art. 188.I y Juez "
                    "Unipersonal por Arts. 187/186 según el <b>Art. 189 numerales 1 y 2 de la Ley N° 025</b>).<br/>"
                    "<b>3) Salvaguarda de independencia jurisdiccional, archivo de originales y fe pública QR:</b> No se pide anular, modificar ni "
                    "revocar resolución laboral alguna (<b>SCP 1840/2013</b>); los originales reposan en Secretaría del Juzgado 3° del Trabajo y "
                    "Sala Social y Administrativa 1ª de Chuquisaca (<b>Art. 196.II Ley N° 025</b>), acompañándose el <b>Auto de Vista Firme N° "
                    "131/2026 de 02/09/2026</b> (Prueba Trasladada) y el <b>Certificado SEPREC N° 1176350/2026 (QR: GX5X12Y891)</b> verificable "
                    "en tres segundos (<b>Art. 78.I Ley N° 164 y D.S. N° 3525</b>).<br/>"
                    f"<b>PETITORIO.- PRIMERO:</b> Tener por cumplida y subsanada tempestivamente toda observación formal en el <b>NUREJ {nurej_m}</b> "
                    "conforme al ejemplar específico aplicable adjunto y dictar <b>Auto de Apertura de Proceso Disciplinario</b> (o disponer el "
                    "trámite colegiado del Art. 189.1 Ley N° 025 cuando se trate de Falta Gravísima). <b>SEGUNDO:</b> Vincular el <b>RPA N° "
                    "5571820JCSG</b> y notificar todo proveído en Casillero SIREJ, WhatsApp <b>+591 69674560</b> y Ciudadanía Digital <b>C.I. "
                    "1115682 CH.</b> Será Justicia. Sucre, 27 de noviembre de 2026.",
                    st_b,
                ),
                Spacer(1, 6),
                tabla_firmas_2(
                    sig_tapia, "DR. IGNACIO PASTOR TAPIA VARGAS<br/>C.I. N° 1115682 CH. — Denunciante por Derecho Propio",
                    sig_abog, "DR. JULIO CÉSAR SAAVEDRA GONZALES<br/>ABOGADO RPA N° 5571820JCSG",
                ),
            ],
            anexos_m,
        )

    # 8) 13 — JUZGADO 11° CIVIL (NUREJ 10208118 — DESALOJO Y REIVINDICACIÓN CASA POKONAS C/ SANTIESTÉVEZ — SKILL_02 + SKILL_06 + 3 FIRMAS)
    p_j11_pok_base = Path(
        "/Users/kuchimac/Desktop/casos actualizados al 20 de noviembre/FRANKLIN ROJAS Y CREDIOFF 23 NOVIEMBRE/"
        "00_IMPRIMIR_Y_PRESENTAR_A4_PDF_Y_WORD/"
        "15_J11_NUREJ_10208118_Impulso_Admision_Blindaje_Antiprejudicialidad_Apelacion_Penal_y_Neutralizacion_PDWP7_23_Nov_2026_A4.pdf"
    )
    compilar_paquete(
        "13_JUZGADO_11_CIVIL__NUREJ_10208118__DESALOJO_POKONAS_PROPIETARIO_100_ALODIAL_SKILL06_COMPENSACION_OFFSET_CASARED_QR_Y_ADMISION_A4.pdf",
        [
            HRFlowable(width="100%", thickness=0.9, color="black", spaceAfter=4),
            Paragraph("NUREJ: 10208118 (ORDINARIO REIVINDICACIÓN Y DESALOJO 100 % CASA POKONAS · MAT. 1.01.1.99.0003004)", st_n),
            Paragraph("SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 11 DE LA CAPITAL (SUCRE - CHUQUISACA).-", st_d),
            Paragraph(
                "SUMA: 1. FORMALIZA Y RATIFICA APERSONAMIENTO CONJUNTO DEL PROPIETARIO REGISTRAL CONSOLIDADO DEL 100 % ALODIAL DE CASA POKONAS "
                "(ASIENTOS A-5, A-6 SINPLU: myEPDJN6hsWs, A-7 Y A-10 DE LA MATRÍCULA N° 1.01.1.99.0003004) Y DEL APODERADO INSCRITO EN SEPREC "
                "LIC. MARVIN GILMAR MEDRANO CHAMOSO (PODER ESPECIAL N° 186/2026 QR: DF8UK6GZOG Y PODER N° 372/2023 SINPLU: FyPew9ZoY5H5) BAJO "
                "PATROCINIO RPA N° 5571820JCSG (ART. 78.I LEY N° 164; SCP 0114/2025-S2); "
                "2. ANTE LOS EVENTOS NOTIFICADOS POR SIREJ-WEB EL 26/11/2026 A HRS. 07:30:18 (SEG. 18605645 Y 18605646, CÉDULA 10208118-7), EXIGE "
                "RECTIFICAR EN LISTA DE PARTES DE SIREJ REACT EL RÓTULO ERRÓNEO «DENUNCIANTE / DENUNCIADO» POR «DEMANDANTE / DEMANDADO»; "
                "3. ACREDITA INEXISTENCIA DE PREJUDICIALIDAD PENAL (SENTENCIA ABSOLUTORIA N° 42/2026 UUID: 3266df96-9844-4cfa-b3fd-a6614bfe885b, "
                "CONFESIÓN DE DOMICILIO REAL PÁG. 25, COBRO PREVIO DEL 61 % USD 49.230,92 PÁG. 35 Y DESCONOCIMIENTO DE FIRMA PDWP7 PÁG. 36), "
                "NULIDAD AD SOLEMNITATEM DE PDWP2 (ARTS. 491.3, 493.I, 549.1, 1429 Y 1430 CC) Y COMPENSACIÓN LÍQUIDA 100 % (DICTÁMENES CASARED "
                "048–056/2026), Y CORROBORACIÓN DEL AUTO INTERLOCUTORIO N° 1069/2026 (JUZGADO 8° CIVIL), SOLICITANDO EMITIR EN EL DÍA AUTO DE "
                "ADMISIÓN DEFINITIVO, MEDIDAS CAUTELARES Y CITACIÓN CON HABILITACIÓN DE DÍAS Y HORAS INHÁBILES (ARTS. 105, 1453 Y 1538 CC; ARTS. "
                "121, 210, 310, 326 Y 363 CPC).— OTROSÍ CON PRUEBAS QR.",
                st_s,
            ),
            HRFlowable(width="100%", thickness=0.5, color="black", spaceAfter=6),
            Paragraph(
                f"<b>1. DR. IGNACIO PASTOR TAPIA VARGAS</b>, con C.I. N° 1115682 CH., en condición acreditada de <b>único propietario registral "
                f"consolidado del cien por ciento (100 %) alodial de Casa Pokonas (Matrícula DD.RR. N° 1.01.1.99.0003004, Calle Teresa Vda. de "
                f"Kolle N° 162, Asiento A-10)</b>; y <b>2. LIC. MARVIN GILMAR MEDRANO CHAMOSO</b>, con C.I. N° 12740296, Apoderado inscrito en "
                f"SEPREC (<b>Poder Especial N° 186/2026 QR: DF8UK6GZOG</b> y <b>Poder N° 372/2023 SINPLU: FyPew9ZoY5H5</b>), {EXORDIO_VAR2}, "
                f"dentro del proceso ordinario <b>NUREJ 10208118</b> seguido contra <b>Jaime Eduardo Santiestévez Padilla (C.I. 1113100-1V CH.)</b>, "
                f"exponemos y solicitamos:",
                st_b,
            ),
            Paragraph(
                "<b>1. Titularidad 100 % alodial e improcedencia de falsa prejudicialidad penal:</b> Ratificando el <b>Cargo SIREJ N° 18449446 "
                "(20/10/2026)</b> y tomando conocimiento de la notificación SIREJ-Web de <b>26/11/2026 hrs. 07:30:18 (Seg. 18605645 y 18605646)</b>, "
                "acreditamos que nuestro dominio exclusivo del 100 % en el <b>Asiento A-10</b> suma tres títulos públicos intachables: <b>Asiento A-5</b> "
                "(Testimonio Judicial N° 182/2023, 1/3), <b>Asiento A-6</b> (EP N° 227/2023 SINPLU: <b>myEPDJN6hsWs</b>, 1/3 alodial) y <b>Asiento A-7</b> "
                "(EP N° 762/2023, 1/3 alodial), cuya plena autonomía fue certificada por el <b>Auto Interlocutorio N° 1069/2026 de 26/10/2026</b> "
                "(Juzgado 8° Civil, fs. 669–670, Prueba Trasladada Art. 150 CPC). El proceso penal entre terceros (<b>Sentencia Absolutoria N° 42/2026 "
                "de 16/10/2026, UUID: 3266df96-9844-4cfa-b3fd-a6614bfe885b</b>) jamás cuestiona nuestros asientos registrales y, por el contrario, "
                "prueba judicialmente el domicilio real del demandado en <b>Calle Teresa Kolle N° 162</b> y su ocupación gratuita (pág. 25), su cobro "
                "previo del 61 % por $us. 49.230,92 (pág. 35), su desconocimiento jurado de firma en <code>PDWP7</code> (pág. 36) y la nulidad absoluta "
                "de pleno derecho de <code>PDWP2</code> por falta de Escritura Pública e inscripción en DD.RR. (<b>Arts. 491.3, 493.I, 549.1, 1429 y "
                "1430 CC</b>, extinguido además por compensación líquida <i>off-set</i> según Dictámenes Periciales CASARED N° 048–056/2026).<br/>"
                "<b>2. PETITORIO.- PRIMERO:</b> Tenernos por conjuntamente apersonados y ordenar por Secretaría rectificar en 24 horas en Lista de "
                "Partes de SIREJ React el rótulo a <b>DEMANDANTE / DEMANDADO</b> e incorporar al apoderado con QR y Web-ID (Arts. 94 y 95 Ley N° 025). "
                "<b>SEGUNDO:</b> Pronunciar en el día el <b>AUTO DE ADMISIÓN DEFINITIVO</b> de la demanda ordinaria de Reivindicación y Desalojo "
                "(Arts. 105 y 1453 CC; Arts. 210 y 363 CPC), disponiendo Anotación Preventiva y Prohibición de Innovar (Arts. 310 y 326 CPC) y "
                "ordenando la <b>Citación con habilitación de días y horas inhábiles (Art. 121 CPC)</b> en Calle Teresa Vda. de Kolle N° 162.<br/>"
                "<b>OTROSÍ ÚNICO.-</b> Adjuntamos Desarrollo Técnico-Probatorio Unificado del NUREJ 10208118 e Instrumentales con Código QR "
                "(DF8UK6GZOG, FyPew9ZoY5H5, RGYC7EFWG7 y RPA 5571820JCSG). Domicilio telemático: RPA 5571820JCSG y WhatsApp +591 69674560. "
                "Será Justicia. Sucre, 27 de noviembre de 2026.",
                st_b,
            ),
            Spacer(1, 6),
            tabla_firmas_3(
                sig_tapia, "DR. IGNACIO P. TAPIA VARGAS<br/>C.I. 1115682 CH. — Propietario 100 %<br/>Demandante (Mat. 1.01.1.99.0003004)",
                sig_marvin, "LIC. MARVIN G. MEDRANO CHAMOSO<br/>Apoderado SEPREC CASARED S.R.L.<br/>(Poder 186/2026 QR: DF8UK6GZOG)",
                sig_abog, "DR. JULIO CÉSAR SAAVEDRA G.<br/>ABOGADO RPA 5571820JCSG",
            ),
        ],
        [
            ("PRUEBA J11-POKONAS 01 — IMPULSO TÉCNICO DE ADMISIÓN, ANTIPREJUDICIALIDAD Y NEUTRALIZACIÓN PDWP2/PDWP7", p_j11_pok_base),
            ("PRUEBA J11-POKONAS 02 — CREDENCIAL RPA 5571820JCSG Y CERTIFICADOS QR DEL CONSORCIO (ART. 78.I LEY 164)", ANEXO_CIV_QR),
        ],
    )

    # 9) 14 — JUZGADO 3° DE FAMILIA (NUREJ 10121458 — PALACIOS: ALZADA SUSPENSIVA AUTO 169 FS. 1794, CONFESIÓN 20 CASOS Y ALTA SIREJ)
    PAL_ANX = Path("/Users/kuchimac/Desktop/casos actualizados al 20 de noviembre/PALACIOS 23 NOV/00_IMPRESIONES_MEMORIAL_Y_PRUEBAS_20_CASOS")
    p_pal_mem = PAL_ANX / "01_MEMORIAL_PARA_IMPRIMIR__ENVIAR_AL_JUZGADO_3_DE_FAMILIA_SUCRE__NUREJ_10121458__Expresa_Conminatoria_72h_20_Casos_Prueba_Constituida_A4.pdf"
    p_pal_rec = PAL_ANX / "02_PRUEBAS_ANEXAS_INDIVIDUALES_01_AL_11" / "ANEXO_01_Nota_Oficial_Entrega_Recaudos_Apelacion_23_Nov_2026_Juzgado_3_Familia_1fs.pdf"
    p_pal_c2  = PAL_ANX / "02_PRUEBAS_ANEXAS_INDIVIDUALES_01_AL_11" / "ANEXO_04_Segunda_Confesion_Escrita_Inexistencia_Iguala_fs1793_y_Auto_169_4fs.pdf"
    compilar_paquete(
        "14_JUZGADO_3_FAMILIA__NUREJ_10121458__PALACIOS_ALZADA_SUSPENSIVA_AUTO_169_CONFESION_20_CASOS_PRUEBA_TRASLADADA_Y_ALTA_SIREJ_A4.pdf",
        [
            HRFlowable(width="100%", thickness=0.9, color="black", spaceAfter=4),
            Paragraph("NUREJ: 10121458 (EXP. N° 83/2019 · 9° CUERPO · CONCEDIDO EN EFECTO SUSPENSIVO AUTO N° 169 FS. 1794)", st_n),
            Paragraph("SEÑOR(A) JUEZ PÚBLICO DE FAMILIA N° 3 DE LA CAPITAL (SUCRE - CHUQUISACA).-", st_d),
            Paragraph(
                "SUMA: 1. FORMALIZA APERSONAMIENTO TELEMÁTICO Y EXIGE VINCULACIÓN EN EL DÍA DE LA MATRÍCULA RPA N° 5571820JCSG Y WEB-ID EN "
                "TODOS LOS MÓDULOS DE SIREJ REACT (ARTS. 94.I, 95 Y 121 LEY N° 025; ART. 78.I LEY N° 164; SCP 0114/2025-S2); "
                "2. HACE VALER LA PÉRDIDA TOTAL DE COMPETENCIA EJECUTIVA POR EL EFECTO SUSPENSIVO CONCEDIDO EN EL AUTO DEFINITIVO N° 169/2026 "
                "(FS. 1794, CON RECAUDOS PROVISTOS EL 23/11/2026 — ARTS. 259.1 Y 263.I CPC), EXIGIENDO REMISIÓN ÍNTEGRA EN 24 HORAS A LA SALA "
                "DE FAMILIA SIN RECORTES; "
                "3. DEJA CONSTANCIA DE VERDAD JUDICIAL Y PRUEBA TRASLADADA CONSTITUIDA (ARTS. 150 Y 157.III CPC) SOBRE EL DECRETO DE REVOCATORIA "
                "DE 08/10/2026 (FS. 1748), EL AUTO DEFINITIVO FIRME N° 154/2026 (FS. 1767–1768 VTA.) Y LA DOBLE CONFESIÓN JUDICIAL ESPONTÁNEA DE "
                "ORLANDO OMAR PALACIOS TERRAZAS (FS. 1752 CARGO 18443063 Y FS. 1793 CARGO 18533387) RESPECTO A LA INEXISTENCIA DE IGUALA ESCRITA "
                "Y EL ABANDONO DE LOS 20 PROCESOS (PATROCINIO INFIEL ART. 176/177 CP Y LEY N° 387), MÁS EXTENSIÓN DE TESTIMONIOS / CERTIFICACIONES "
                "INCLUYENDO EL AVALÚO HOMOLOGADO DE BAJO TUCSUPAYA ($US. 320.332,44).— OTROSÍ CON PRUEBAS.",
                st_s,
            ),
            HRFlowable(width="100%", thickness=0.5, color="black", spaceAfter=6),
            Paragraph(
                f"<b>DR. IGNACIO PASTOR TAPIA VARGAS</b>, con C.I. N° 1115682 CH., {EXORDIO_VAR2}, dentro del 9° Cuerpo del proceso "
                f"familiar signado con el <b>NUREJ 10121458 (Exp. N° 83/2019 — Incidente promovido por el exabogado revocado Orlando Omar "
                f"Palacios Terrazas, RPA 4980513OOPT)</b>, ante Su Autoridad con respeto expongo y pido:",
                st_b,
            ),
            Paragraph(
                "<b>1. Pérdida de competencia por Efecto Suspensivo (Auto N° 169/2026, fs. 1794) y obligación de remisión en 24 horas:</b> "
                "Dictado el <b>Auto Definitivo N° 169/2026 (fs. 1794)</b> que concedió alzada en el <b>EFECTO SUSPENSIVO (Art. 259 numeral 1 "
                "del CPC)</b> y provistos los recaudos de ley mediante Nota Oficial recepcionada el <b>23/11/2026</b>, la competencia ejecutiva "
                "de primera instancia sobre la pretensión incidental ha quedado legalmente suspendida, correspondiendo que Secretaría eleve en "
                "el día y sin mutilación el expediente/cuerpo respectivo a la <b>Sala de Familia, Niñez y Adolescencia de Chuquisaca (Arts. "
                "263.I y 281.II CPC; Arts. 24 y 180.II CPE)</b>.<br/>"
                "<b>2. Verdad judicial constituida y Prueba Trasladada (Arts. 150 y 157.III CPC):</b> Obran firmes en este 9° Cuerpo el "
                "<b>Decreto de 08/10/2026 (fs. 1748, revocatoria de patrocinio)</b>, el <b>Auto Definitivo Firme N° 154/2026 (fs. 1767–1768 vta., "
                "que conminó acreditar iguala escrita y alcance de servicios)</b> y las dos <b>confesiones judiciales espontáneas</b> suscritas "
                "por Orlando Omar Palacios Terrazas el <b>19/10/2026 (fs. 1752, Cargo SIREJ 18443063)</b> y el <b>09/11/2026 (fs. 1793, Cargo "
                "SIREJ 18533387)</b> reconociendo carecer de iguala escrita y haber dejado de asistir a los 20 procesos desde junio de 2026 "
                "(habilitando las acciones penales y disciplinarias bajo los Arts. 176/177 y 335 CP, Ley N° 387 y SCP 0450/2012).<br/>"
                "<b>3. PETITORIO.- PRIMERO:</b> Ordenar en el día la vinculación informática en <b>SIREJ React</b> del suscrito y de la "
                "matrícula <b>RPA N° 5571820JCSG</b> (hoy bloqueada con <code>id: -999</code>) y la remisión íntegra a Sala de Familia bajo "
                "el efecto suspensivo del Auto N° 169/2026. <b>SEGUNDO:</b> Franquear por Secretaría fotocopias legalizadas / certificaciones "
                "con validación para <b>Prueba Trasladada (Art. 150 CPC)</b> de fs. 1748, 1752, 1767–1768 vta., 1793 y 1794, así como del "
                "avalúo judicial firme del inmueble de Bajo Tucsupaya ($us. 320.332,44).<br/>"
                "<b>OTROSÍ ÚNICO.-</b> Adjunto Conminatoria 72h sobre los 20 casos, Nota de Entrega de Recaudos de 23/11/2026, Segunda Confesión "
                "de fs. 1793 + Auto N° 169 (fs. 1794) y Credencial RPA/QR. Domicilio telemático: RPA 5571820JCSG y WhatsApp +591 69674560. "
                "Será Justicia. Sucre, 27 de noviembre de 2026.",
                st_b,
            ),
            Spacer(1, 6),
            tabla_firmas_2(
                sig_tapia, "DR. IGNACIO PASTOR TAPIA VARGAS<br/>C.I. N° 1115682 CH. — Parte Principal",
                sig_abog, "DR. JULIO CÉSAR SAAVEDRA GONZALES<br/>ABOGADO RPA N° 5571820JCSG",
            ),
        ],
        [
            ("PRUEBA FAM3-01 — MEMORIAL DE CONMINATORIA 72H E INVENTARIO DE LOS 20 CASOS (NUREJ 10121458)", p_pal_mem),
            ("PRUEBA FAM3-02 — NOTA OFICIAL DE ENTREGA DE RECAUDOS DE ALZADA SUSPENSIVA (23/11/2026)", p_pal_rec),
            ("PRUEBA FAM3-03 — SEGUNDA CONFESIÓN JUDICIAL ESPONTÁNEA (FS. 1793) Y AUTO N° 169 (FS. 1794)", p_pal_c2),
            ("PRUEBA FAM3-04 — CREDENCIAL RPA 5571820JCSG Y CERTIFICADOS QR DEL CONSORCIO", ANEXO_CIV_QR),
        ],
    )

    # 10) 15 — MAGISTRATURA CONTROL Y FISCALIZACIÓN / JUZGADO DISCIPLINARIO DE TURNO (REMISIONES DE OFICIO ART. 17.IV LEY 025 E INSPECCIÓN IN SITU)
    compilar_paquete(
        "15_MAGIS_CONTROL_Y_FISCALIZACION__REMISIONES_OFICIO_ART_17_IV_LEY_025_AV_131_165_167_674_E_INSPECCION_SECRETARIAS_J7_J8_J3_A4.pdf",
        [
            HRFlowable(width="100%", thickness=0.9, color="black", spaceAfter=4),
            Paragraph("CONTROL Y FISCALIZACIÓN / JUZGADO DISCIPLINARIO DE TURNO — ART. 17.IV Y ART. 187.8 LEY N° 025", st_n),
            Paragraph(
                "SEÑOR(A) ENCARGADO(A) DISTRITAL DE CONTROL Y FISCALIZACIÓN Y SEÑOR(A) JUEZ(A) DISCIPLINARIO(A) DE TURNO DE CHUQUISACA "
                "— CONSEJO DE LA MAGISTRATURA.-",
                st_d,
            ),
            Paragraph(
                "SUMA: 1. AL AMPARO DE LOS ARTÍCULOS 24, 115 Y 180.I DE LA CPE Y ARTÍCULOS 17 PARÁGRAFO IV, 184, 187 NUMERAL 8, 188 PARÁGRAFO I, "
                "195 Y 197 DE LA LEY N° 025, SOLICITA CERTIFICACIÓN OFICIAL EN 72 HORAS SOBRE LA RECEPCIÓN, MATRICULACIÓN NUREJ Y SORTEO "
                "DISCIPLINARIO DE LAS REMISIONES DE ANTECEDENTES DE OFICIO ORDENADAS EN LOS AUTOS DE VISTA N° 131/2026 (02/09/2026), N° 165/2026 "
                "Y N° 167/2026 (SALA SOCIAL Y ADMINISTRATIVA) Y AUTO DE VISTA S.C.C. II N° 674/2.026 DE 26/11/2026 (SALA CIVIL SEGUNDA); "
                "2. SOLICITA CONSTITUCIÓN E INSPECCIÓN OCULAR IN SITU DE CONTROL Y FISCALIZACIÓN EN LAS SECRETARÍAS DEL JUZGADO 8° CIVIL (BLOQUEO "
                "INFORMÁTICO CONTINUADO EN SIREJ REACT PESE A APERSONAMIENTO VERIFICADO HOY 27/11/2026 HRS. 12:30), JUZGADO 7° CIVIL (MUTILACIÓN "
                "DE 6 CARGOS POST FS. 3611 Y HORA EN BLANCO EN FS. 3611) Y JUZGADO 3° DEL TRABAJO (RETENCIÓN DE ALZADAS Y COMPULSAS Y EXCLUSIÓN "
                "EN SIREJ DE LA RAZÓN SOCIAL EMPLEADORA).— OTROSÍES CON PRUEBAS.",
                st_s,
            ),
            HRFlowable(width="100%", thickness=0.5, color="black", spaceAfter=6),
            Paragraph(
                "<b>IGNACIO PASTOR TAPIA VARGAS</b>, mayor de edad, hábil por derecho, con C.I. N° 1115682 CH. (Ciudadanía Digital Ley N° 1080), "
                "compareciendo <b>POR SÍ SOLO Y POR DERECHO PROPIO</b> (Art. 24 CPE; Art. 195.I Ley N° 025 y Art. 43 Acuerdo N° 020/2018), con "
                "domicilio real en Condominio Bancario Casa N° 103 (Zona Bajo Tucsupaya) y procesal en Calle Colón N° 526, Planta Baja, Oficina "
                "N° 1 de Sucre, asistido por el <b>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG)</b>, ante Vuestras Autoridades "
                "con todo respeto expongo y pido:",
                st_b,
            ),
            Paragraph(
                "<b>I. SEGUIMIENTO REGLADO DE LAS REMISIONES DE OFICIO DEL ARTÍCULO 17 PARÁGRAFO IV DE LA LEY N° 025.-</b> El <b>Artículo 17 "
                "Parágrafo IV de la Ley N° 025</b> dispone imperativamente que en caso de nulidad de obrados o constatación de graves "
                "irregularidades funcionales, el tribunal de alzada remitirá de oficio antecedentes al Consejo de la Magistratura para su "
                "procesamiento disciplinario. Habiéndose dictado por la Sala Social y Administrativa de Chuquisaca los <b>Autos de Vista N° "
                "131/2026 de 02/09/2026 (que declaró persecución indebida, exceso ritual manifiesto y 22 días de reclusión ilegítima en el "
                "Penal de San Roque), N° 165/2026 y N° 167/2026</b>, así como el <b>Auto de Vista S.C.C. II N° 674/2.026 de 26/11/2026</b> de "
                "la Sala Civil Segunda, solicitamos se certifique oficialmente el número de ingreso, NUREJ asignado y Juzgado Disciplinario "
                "sorteado respecto a cada una de dichas remisiones, o en su defecto se active su inmediata matriculación de oficio con copia "
                "de las resoluciones auténticas que adjuntamos.<br/>"
                "<b>II. SOLICITUD DE CONSTITUCIÓN E INSPECCIÓN IN SITU EN SECRETARÍAS EN FLAGRANCIA ADMINISTRATIVA CONTINUADA (ARTS. 187.8 Y "
                "197 LEY N° 025).-</b> Sin pedir revisión jurisdiccional alguna (SCP 1840/2013), denunciamos como anomalías administrativas "
                "objetivas verificables <i>in situ</i> hoy <b>27 de noviembre de 2026</b>: <b>(a) Secretaría del Juzgado 8° Público Civil</b>: "
                "mantiene bloqueado el acceso telemático en SIREJ React (<code>id: -999</code>, captura adjunta de hoy hrs. 12:30) pese a "
                "solicitud física (fs. 780) y electrónica (SIREJ-WEB 18611727), incumpliendo los Arts. 94 y 95 Ley N° 025; <b>(b) Secretaría "
                "del Juzgado 7° Público Civil</b>: asentó devolución con hora en blanco en fs. 3611 y omitió coser y elevar los 6 memoriales "
                "con cargo SIREJ posteriores a fs. 3611; y <b>(c) Secretaría del Juzgado 3° del Trabajo</b>: retiene la remisión de compulsa y "
                "alzadas y omite registrar en Lista de Partes a la persona jurídica empleadora.<br/>"
                "<b>III. PETITORIO.- PRIMERO:</b> Expedir en 72 horas certificación escrita sobre el ingreso, NUREJ y estado de las remisiones "
                "de oficio emergentes de los <b>Autos de Vista N° 131/2026, 165/2026, 167/2026 y 674/2.026</b> (Art. 24 CPE y Art. 17.IV Ley "
                "N° 025), o disponer su inmediata matriculación y sorteo. <b>SEGUNDO:</b> Disponer que personal de <b>Control y Fiscalización</b> "
                "se constituya <i>in situ</i> en las Secretarías referidas para labrar acta de verificación objetiva de libros, costuras y "
                "registros SIREJ (Arts. 94, 95, 187.8 y 197 Ley N° 025), vinculando el <b>RPA N° 5571820JCSG</b>.<br/>"
                "<b>OTROSÍ ÚNICO.-</b> Adjunto Auto de Vista Firme N° 131/2026, Auto de Vista S.C.C. II N° 674/2.026, Captura Viva de Bloqueo "
                "SIREJ de hoy 27/11/2026 hrs. 12:30 y Credenciales QR (Art. 78.I Ley N° 164). Domicilio procesal en Calle Colón N° 526 Of. 1 y "
                "telemático en Casillero SIREJ RPA N° 5571820JCSG, WhatsApp +591 69674560 y Ciudadanía Digital C.I. 1115682 CH. "
                "Será Estricta Justicia. Sucre, 27 de noviembre de 2026.",
                st_b,
            ),
            Spacer(1, 6),
            tabla_firmas_2(
                sig_tapia, "DR. IGNACIO PASTOR TAPIA VARGAS<br/>C.I. N° 1115682 CH. — Peticionante por Derecho Propio",
                sig_abog, "DR. JULIO CÉSAR SAAVEDRA GONZALES<br/>ABOGADO RPA N° 5571820JCSG",
            ),
        ],
        [
            ("PRUEBA CF-01 — AUTO DE VISTA FIRME N° 131/2026 DE 02/09/2026 (SALA SOCIAL — PERSECUCIÓN Y RECLUSIÓN ILEGÍTIMA)", P_AV131),
            ("PRUEBA CF-02 — AUTO DE VISTA S.C.C. II N° 674/2.026 DE 26/11/2026 (SALA CIVIL SEGUNDA)", BISA_PRUEBAS / "Prueba_01__Auto_de_Vista_SCC_II_674_2026_de_26_Nov_2026_Sala_Civil_2da_3_fs.pdf"),
            ("PRUEBA CF-03 — VERIFICACIÓN VIVA DE BLOQUEO INFORMÁTICO EN SIREJ REACT HOY 27/11/2026 HRS. 12:30", p_j8_sirej),
            ("PRUEBA CF-04 — CREDENCIAL RPA 5571820JCSG Y CERTIFICADOS CON CÓDIGO QR (ART. 78.I LEY 164)", ANEXO_CIV_QR),
        ],
    )

    return creados


def main() -> int:
    tmp_imgs = BASE_MASTER / "logs" / "tmp_laminas_26nov"
    tmp_imgs.mkdir(parents=True, exist_ok=True)
    sig_lucia_raw = BASE_MASTER / "00_ANEXOS_QR" / "firmas_escaneadas" / "clean_lucia_vargas_firma.png"
    sig_yos_raw   = BASE_MASTER / "00_ANEXOS_QR" / "firmas_escaneadas" / "clean_yoselin_rosales_firma.png"
    sig_marv_raw  = BASE_MASTER / "00_ANEXOS_QR" / "firmas_escaneadas" / "clean_marvin_rubrica.png"

    sig_lucia  = make_transparent_signature_png(sig_lucia_raw, tmp_imgs / "rgba_lucia.png")
    sig_yos    = make_transparent_signature_png(sig_yos_raw,   tmp_imgs / "rgba_yoselin.png")
    sig_marvin = make_transparent_signature_png(sig_marv_raw,  tmp_imgs / "rgba_marvin.png")
    sig_tapia  = make_transparent_signature_png(SIG_TAPIA_RAW, tmp_imgs / "rgba_tapia.png")
    sig_abog   = make_transparent_signature_png(SIG_ABOG_RAW,  tmp_imgs / "rgba_abog.png")

    f_lucia = build_02d_lucia_vargas(tmp_imgs, sig_lucia, sig_tapia, sig_abog)
    f_yos   = build_02e_yoselin_rosales_con_ninas(tmp_imgs, sig_abog, sig_yoselin=sig_yos)
    nuevos  = build_espejos_juzgado7_juzgado14_laboral3_y_magistratura(
        tmp_imgs, sig_lucia, sig_yos, sig_tapia, sig_marvin, sig_abog
    )

    for f in [f_lucia, f_yos] + nuevos:
        mb = f.stat().st_size / (1024 * 1024)
        pags = len(PdfReader(str(f)).pages)
        print(f"  • {f.name} -> {pags} págs. | {mb:.2f} MB {'[OK <= 9.5 MB]' if mb <= 9.5 else '[EXCEDE!]'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
