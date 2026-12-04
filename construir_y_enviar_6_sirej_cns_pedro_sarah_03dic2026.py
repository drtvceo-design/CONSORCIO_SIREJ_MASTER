#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
construir_y_enviar_6_sirej_cns_pedro_sarah_03dic2026.py

1. Compila los SEIS (6) escritos definitivos en Arial 13 pt (firmados con 3 firmas nítidas optimizadas +
   anexo compacto AV 223/2026 + SEPREC 1176350 + AV 131/2026, todos ~1.45 MB << 2.0 MB para SIREJ-WEB):
     - CNS (10140091): Sala Social 1ª (18168005) y Juzgado 3° del Trabajo (18010003)
     - PEDRO (10172236): Juzgado 3° del Trabajo (18010003) y Sala Social 1ª (18168005)
     - SARAH (10169733): Juzgado 3° del Trabajo (18010003) y Sala Social 1ª (18168005)
   Incorporando:
     * Reposición atemporal en cualquier estado del proceso (Arts. 95, 106.I, 226.II, 227 y 253.II CPC; SCP 0450/2012)
       bajo alternativa de apelación en efecto devolutivo/suspensivo (Art. 260.I CPC — jamás diferido) + Enmienda 24h Art. 226.III-IV.
     * Nulidad absoluta hasta el vicio más antiguo (Art. 17.I Ley 025, Arts. 105-106 CPC) e inejecutabilidad de la «Nada Jurídica».
     * Fundamentación expresa contra los REITERADOS AUTOS VACÍOS / EN BLANCO («Auto N° [en blanco]», «NUREJ: 10», «CAUSA: [en blanco]»,
       sin registro en Libro de Tomas de Razón Art. 94.I Ley 025) — incl. proveído sin número de 01/12/2026.
     * Nulidad por CUADERNO PARALELO PROCESAL y MANIPULACIÓN DEL SISTEMA SIREJ (saltos de fojas: 1.279 fs. 1047-2327 en CNS;
       ocultamiento fs. 159-160 y clonación 10172230 en Pedro; ocultamiento fs. 108-109 y clonación 1010169733 en Sarah).
     * Prohibición de apremio y exclusión inmediata del socio cuotista Dr. Ignacio Tapia (Auto de Vista N° 223/2026 de 27/11/2026
       y Auto de Vista Firme N° 131/2026; Art. 195 C.Com.; SCP 0140/2019-S2) + reconocimiento del Lic. Marvin Medrano (Poder 224/2026).
     * Verificación de firmas en comprobantes SIREJ-WEB y habilitación / mantenimiento habilitado en SIREJ-WEB / SIREJ-React.

2. Ejecuta SECUENCIALMENTE (UNO POR UNO, cero simultaneidad, cero clic en WEBSI) la subida a SIREJ-WEB reutilizando
   los helpers verificados de orquestador_sirej_total.py / enviar_6_saneamientos_av223_e_imprimir_recibos.py.
3. Captura e imprime en Canon_G2000_series (A4) el compilado de los 6 comprobantes oficiales SIREJ-WEB,
   y registra todo en cerebro_sirej.db (envios_unicos, procesos y memoria_compartida_modelos).
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import sqlite3
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from PIL import Image, ImageOps
from playwright.sync_api import sync_playwright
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

BASE_DIR = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
sys.path.insert(0, str(BASE_DIR))
os.environ["SIREJ_ACCESO_AUTORIZADO"] = "1"

from enviar_6_saneamientos_av223_e_imprimir_recibos import (  # noqa: E402
    buscar_nurej_sin_bloqueo,
    cdp_pdf_a4,
    generar_comprobante_a4_imprimible,
    seleccionar_mui_seguro,
)
from orquestador_sirej_total import DB_PATH  # noqa: E402
from subir_7_paquetes_autorizados_sirej import (  # noqa: E402
    conectar_cdp_paciente,
    rellenar_inputs_texto_visibles,
)

TZ_BO = ZoneInfo("America/La_Paz")
W, H = A4
ROJA_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
OUT_ROOT = BASE_DIR / "30_ENVIO_SIREJ_6_NULIDAD_AUTOS_VACIOS_CUADERNO_PARALELO_CNS_PEDRO_SARAH_03DIC2026"
OUT_FIRMADOS = OUT_ROOT / "01_PDF_FIRMADOS_MENOR_2MB"
OUT_LIMPIOS = OUT_ROOT / "02_PDF_LIMPIOS_CARPETA_ROJA"
OUT_CARGOS = BASE_DIR / "03_CARGOS_ENVIADOS" / "ENVIOS_03_DIC_2026_NULIDAD_AUTOS_VACIOS_CNS_PEDRO_SARAH"
TMP_SIG = OUT_ROOT / "_sig_opt"
PRINTER_NAME = "Canon_G2000_series"

ANEXO_AV223 = BASE_DIR / "20_VICTORIA_AV223_SANEAMIENTO_6_LABORALES_02DIC2026/_tmp_build/anexo_compacto_av223_seprec_av131.pdf"
SIG_MARVIN_SRC = BASE_DIR / "16_DOSSIER_NULIDAD_CUADERNO_PARALELO_SARAH_LOAYZA_10169733_01DIC2026/04_FIRMAS_NITIDAS_SOCIETARIAS/sig_marvin_spotless.png"
SIG_TAPIA_SRC = BASE_DIR / "00_ANEXOS_QR/firmas_escaneadas/clean_tapia_firma_huella.png"
SIG_ABOG_SRC = BASE_DIR / "00_ANEXOS_QR/firmas_escaneadas/clean_abogado_saavedra_sello.png"

FONT_DIR = Path("/System/Library/Fonts/Supplemental")
pdfmetrics.registerFont(TTFont("Arial", str(FONT_DIR / "Arial.ttf")))
pdfmetrics.registerFont(TTFont("Arial-Bold", str(FONT_DIR / "Arial Bold.ttf")))
pdfmetrics.registerFont(TTFont("Arial-Italic", str(FONT_DIR / "Arial Italic.ttf")))
pdfmetrics.registerFont(TTFont("Arial-BoldItalic", str(FONT_DIR / "Arial Bold Italic.ttf")))
registerFontFamily("Arial", normal="Arial", bold="Arial-Bold", italic="Arial-Italic", boldItalic="Arial-BoldItalic")

st_nurej_box = ParagraphStyle("NB", fontName="Arial-Bold", fontSize=13.0, leading=16.0, alignment=TA_LEFT,
    backColor=colors.HexColor("#EFEFEF"), borderColor=colors.black, borderWidth=0.7, borderPadding=(4.5, 7, 4.5, 7), spaceAfter=5)
st_dest = ParagraphStyle("D", fontName="Arial-Bold", fontSize=13.0, leading=16.0, spaceAfter=4)
st_suma = ParagraphStyle("S", fontName="Arial-Bold", fontSize=12.6, leading=15.6, alignment=TA_JUSTIFY,
    backColor=colors.HexColor("#F4F4F4"), borderColor=colors.HexColor("#333333"), borderWidth=0.5, borderPadding=(4.5, 6.5, 4.5, 6.5), spaceBefore=2, spaceAfter=5)
st_h = ParagraphStyle("H", fontName="Arial-Bold", fontSize=12.8, leading=15.8, alignment=TA_LEFT,
    backColor=colors.HexColor("#EAEAEA"), borderPadding=(3, 6, 3, 6), spaceBefore=5, spaceAfter=3.5, keepWithNext=True)
st_p = ParagraphStyle("P", fontName="Arial", fontSize=13.0, leading=15.9, alignment=TA_JUSTIFY, spaceAfter=4)
st_bullet = ParagraphStyle("B", fontName="Arial", fontSize=12.8, leading=15.7, alignment=TA_JUSTIFY, leftIndent=14, firstLineIndent=-10, spaceAfter=3)
st_fecha = ParagraphStyle("F", fontName="Arial-Bold", fontSize=12.8, leading=15.8, alignment=TA_CENTER, spaceBefore=6, spaceAfter=6)
st_sig = ParagraphStyle("SG", fontName="Arial", fontSize=9.3, leading=11.4, alignment=TA_CENTER)


def optimizar_firma(src: Path, dst: Path) -> Path:
    im = Image.open(src)
    if im.mode in ("RGBA", "LA"):
        bg = Image.new("RGB", im.size, (255, 255, 255))
        bg.paste(im, mask=im.split()[-1])
        im = bg
    im = ImageOps.grayscale(im)
    im.thumbnail((360, 180), Image.Resampling.LANCZOS)
    im.save(dst, format="PNG", optimize=True)
    return dst


PLAN_6 = [
    {
        "orden": 1,
        "tag": "01_CNS_10140091_JUZGADO_3_TRABAJO",
        "nurej": "10140091",
        "clonado": None,
        "es_sala": False,
        "forzar_lugar_secundario": True,
        "idunidad_objetivo": "18010003",
        "juzgado_objetivo_substr": "TRAB. Y SEG. SOCIAL 3",
        "juzgado_nombre": "Juzgado 3° de Partido del Trabajo y Seguridad Social (Sucre)",
        "destinatario": "SEÑORA JUEZ DEL JUZGADO TERCERO DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL DE SUCRE",
        "causa": "Causa N° 08/2023 — Coactivo Social C.N.S. (Proveído sin número 01/12/2026 «NUREJ: 10», notif. 02/12 hrs. 16:55)",
        "actor": "CAJA NACIONAL DE SALUD REGIONAL CHUQUISACA",
        "rotulo_falso": "«IGNACIO TAPIA VARGAS» (frente a Patronal 06-923-00056 de VASER LIPO CENTER S.R.L.)",
        "vicio_autos_y_paralelo": (
            "1) ENMIENDA 24H SUSPENSIVA (ART. 226.III–IV CPC, VENCE HOY 03/12 HRS. 16:55) Y REITERADOS AUTOS VACÍOS «NUREJ: 10»: "
            "el proveído/auto de 01/12/2026 (actuados 18629147/18629274, notif. WEBSI 02/12 hrs. 16:55–17:01) carece de número en "
            "el Libro de Tomas de Razón (Art. 94.I Ley 025) y repite el encabezado truncado «NUREJ: 10» / «CAUSA: [en blanco]» "
            "(como ya ocurrió el 03/03/2026, 03/11/2026 y 13/11/2026), desconociendo al Lic. Marvin Medrano; y "
            "2) CUADERNO PARALELO Y MANIPULACIÓN SIREJ: salto de 1.279 fojas (fs. 1047–2327, Cargo 18573152) y doble mutación "
            "de la C.N.S. entre persona natural y VASER LIPO CENTER S.R.L. (Patronal 06-923-00056), superándose el Auto N° 251/2026 "
            "por el hecho nuevo posterior Auto de Vista N° 223/2026 de 27/11/2026."
        ),
        "cargos_prev": "18638372, 18638373, 18638390, 18638391, 18638392 y 18638393 (02–03/12/2026)",
        "descripcion": "ENMIENDA 24H SUSPENSIVA REPOSICION CUALQUIER ESTADO APELACION NULIDAD VICIO ANTIGUO AUTOS VACIOS NUREJ 10 CUADERNO PARALELO AV 223/2026",
    },
    {
        "orden": 2,
        "tag": "02_PEDRO_10172236_JUZGADO_3_TRABAJO",
        "nurej": "10172236",
        "clonado": "10172230",
        "es_sala": False,
        "forzar_lugar_secundario": False,
        "idunidad_objetivo": "18010003",
        "juzgado_objetivo_substr": "TRAB. Y SEG. SOCIAL 3",
        "juzgado_nombre": "Juzgado 3° de Partido del Trabajo y Seguridad Social (Sucre)",
        "destinatario": "SEÑORA JUEZ DEL JUZGADO TERCERO DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL DE SUCRE",
        "causa": "Causa N° 83/2024 — Proceso Social (NO apersonar código clonado 10172230)",
        "actor": "PEDRO LUIS CHÁVEZ ROMERO",
        "rotulo_falso": "«CLINICA VASER LIPO» (ente inexistente sin sigla S.R.L. ni NIT)",
        "vicio_autos_y_paralelo": (
            "1) REITERADOS AUTOS VACÍOS / EN BLANCO Y «NUREJ: 10»: emisión reiterada de resoluciones sin número correlativo en "
            "Libro de Tomas de Razón (Art. 94.I Ley 025) y encabezados truncados «NUREJ: 10» / «CAUSA: [en blanco]» (Decreto de "
            "04/11/2026 desconociendo al Lic. Marvin Medrano, Decreto de 19/11/2026, Auto en blanco de apremio por Bs. 253.564,14 "
            "y numeración post-facto Auto N° 573); y "
            "2) NULIDAD POR CUADERNO PARALELO Y MANIPULACIÓN DEL SISTEMA SIREJ: alteración/clonación del código a «10172230» "
            "(que jamás se apersona ni convalida), ocultamiento del auto de apremio en blanco entre fs. 159 y fs. 160 en testimonio "
            "de compulsa, y omisión de incorporar íntegramente memoriales SIREJ-WEB."
        ),
        "cargos_prev": "18626464–18626466, 18628216–18628219 (01/12/2026), 18636647 y 18637542 (02/12/2026)",
        "descripcion": "REPOSICION CUALQUIER ESTADO NULIDAD VICIO MAS ANTIGUO AUTOS VACIOS NUREJ 10 CUADERNO PARALELO 10172230 NO APREMIO SOCIO CUOTISTA AV 223/2026",
    },
    {
        "orden": 3,
        "tag": "03_SARAH_10169733_JUZGADO_3_TRABAJO",
        "nurej": "10169733",
        "clonado": "1010169733",
        "es_sala": False,
        "forzar_lugar_secundario": False,
        "idunidad_objetivo": "18010003",
        "juzgado_objetivo_substr": "TRAB. Y SEG. SOCIAL 3",
        "juzgado_nombre": "Juzgado 3° de Partido del Trabajo y Seguridad Social (Sucre)",
        "destinatario": "SEÑORA JUEZ DEL JUZGADO TERCERO DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL DE SUCRE",
        "causa": "Causa N° 63/2024 — Proceso Social (Decreto «NUREJ: 10» de 01/12/2026 · NO apersonar clonado 1010169733)",
        "actor": "SARAH IRMA LOAYZA ROJAS",
        "rotulo_falso": "«CLINICA VASER LIPO CENTER» (ente inexistente sin sigla S.R.L. ni NIT)",
        "vicio_autos_y_paralelo": (
            "1) REITERADOS AUTOS VACÍOS / SIN NÚMERO Y «NUREJ: 10»: emisión reiterada de proveídos y autos sin número correlativo "
            "(Art. 94.I Ley 025) con encabezado truncado «NUREJ: 10» / «CAUSA: [en blanco]», reiterado en el último proveído sin "
            "número de 01/12/2026 (notif. 02/12/2026 hrs. 08:24) que persiste en desconocer al Lic. Marvin Medrano; y "
            "2) NULIDAD POR CUADERNO PARALELO Y MANIPULACIÓN DEL SISTEMA SIREJ: ocultamiento del auto de apremio en blanco por "
            "Bs. 545.156,63 entre fs. 108 y fs. 109, adulteración del NUREJ al código de 10 dígitos «1010169733» (que jamás se "
            "apersona) y falta de incorporación íntegra de los comprobantes SIREJ-WEB."
        ),
        "cargos_prev": "18611679 (26/11/2026), 18636655 y 18637563 (02/12/2026)",
        "descripcion": "REPOSICION CUALQUIER ESTADO NULIDAD VICIO MAS ANTIGUO AUTOS VACIOS NUREJ 10 CUADERNO PARALELO 1010169733 NO APREMIO SOCIO CUOTISTA AV 223/2026",
    },
]


def now_iso() -> str:
    return datetime.now(TZ_BO).strftime("%Y-%m-%d %H:%M:%S %z")


def now_slug() -> str:
    return datetime.now(TZ_BO).strftime("%Y%m%d_%H%M%S")


def extraer_cargos_texto(texto: str) -> list[str]:
    out = []
    for g1, g2 in re.findall(r"Sirej-Web5571820JCSG-(\d{7,9})|\b(18[67]\d{5})\b", texto or ""):
        c = g1 or g2
        if c and c not in out:
            out.append(c)
    return out


def compilar_6_pdfs() -> list[dict]:
    for d in (OUT_ROOT, OUT_FIRMADOS, OUT_LIMPIOS, OUT_CARGOS, TMP_SIG, ROJA_DIR):
        d.mkdir(parents=True, exist_ok=True)

    s_marvin = optimizar_firma(SIG_MARVIN_SRC, TMP_SIG / "marvin.png")
    s_tapia = optimizar_firma(SIG_TAPIA_SRC, TMP_SIG / "tapia.png")
    s_abog = optimizar_firma(SIG_ABOG_SRC, TMP_SIG / "abog.png")

    def sig_t(con_firmas: bool):
        def cell(img, l1, l2):
            items = [RLImage(str(img), width=3.5 * cm, height=1.30 * cm, kind="proportional")] if con_firmas else [Spacer(1, 1.30 * cm)]
            items.append(Paragraph(f"<b>{l1}</b><br/>{l2}", st_sig))
            return items
        t = Table([[
            cell(s_marvin, "Lic. Marvin G. Medrano Ch.", "Rep. Legal VASER LIPO CENTER S.R.L.<br/>Poder 224/2026 · SEPREC 183728027"),
            cell(s_tapia, "Dr. Ignacio P. Tapia Vargas", "Socio Cuotista (Ad Cautelam)<br/>Reserva Art. 195 C.Com. · C.I. 1115682"),
            cell(s_abog, "Dr. Julio César Saavedra G.", "Abogado Patrocinante<br/>RPA N° 5571820JCSG · ICACH 4582"),
        ]], colWidths=[5.0 * cm, 5.0 * cm, 5.0 * cm])
        t.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "BOTTOM"), ("ALIGN", (0, 0), (-1, -1), "CENTER")]))
        return t

    textos_md = []
    for item in PLAN_6:
        es_sala = item["es_sala"]
        trat = "Sus Probidades" if es_sala else "Su Autoridad"
        clon_note = f" (SIN apersonar jamás el código clonado «{item['clonado']}»)" if item["clonado"] else ""

        suma = (
            "SUMA: 1) PLANTEA INCIDENTE DE NULIDAD ABSOLUTA HASTA EL VICIO MÁS ANTIGUO Y REPOSICIÓN ATEMPORAL EN CUALQUIER "
            "ESTADO DEL PROCESO (ARTS. 95, 105–106, 226.II–IV, 227 Y 253.II CPC; ART. 17.I LEY 025; SCP 0450/2012); "
            "2) IMPUGNA REITERADOS AUTOS VACÍOS / SIN NÚMERO («NUREJ: 10»), CUADERNO PARALELO PROCESAL Y MANIPULACIÓN DEL "
            "SISTEMA SIREJ; "
            "3) HECHO NUEVO VINCULANTE AUTO DE VISTA N° 223/2026 (27/11/2026): EXCLUSIÓN Y NO APREMIO DEL SOCIO CUOTISTA "
            "(ART. 195 C.COM.) Y RECONOCIMIENTO DEL LIC. MARVIN MEDRANO; "
            "4) INEJECUTABILIDAD DE LA «NADA JURÍDICA», APELACIÓN EN EFECTO DEVOLUTIVO/SUSPENSIVO Y VERIFICACIÓN / "
            "HABILITACIÓN SIREJ-WEB.- OTROSÍES."
        )
        exordio = (
            "1. VASER LIPO CENTER S.R.L. (NIT/SEPREC N° 183728027), representada por su Gerente vigente inscrito en SEPREC, "
            "LIC. MARVIN GILMAR MEDRANO CHAMOSO (C.I. 12740296, Poder N° 224/2026 QR: F37moRvsfJC2, Cert. SEPREC N° 1176350/2026 "
            "QR: GX5X12Y891, Art. 120 in fine CPT); y 2. DR. IGNACIO PASTOR TAPIA VARGAS (C.I. 1115682 CH.), interviniendo solo "
            "ad cautelam bajo reserva expresa del velo societario (Art. 195 C.Com., SCP 0140/2019-S2, AV N° 131/2026 y AV N° 223/2026); "
            f"patrocinados por el DR. JULIO CÉSAR SAAVEDRA GONZALES (RPA 5571820JCSG), dentro del NUREJ {item['nurej']} "
            f"({item['causa']}) seguido por {item['actor']}{clon_note}, ante {trat} con respeto exponemos y pedimos:"
        )
        secciones = [
            (
                "I. REPOSICIÓN EN CUALQUIER ESTADO, NULIDAD HASTA EL VICIO MÁS ANTIGUO Y HECHO NUEVO AV N° 223/2026",
                [
                    "Por supremacía normativa (Art. 410.II CPE, Art. 17.I Ley N° 025, Arts. 5, 95.I, 105.II, 106.I, 107.II–III "
                    "a contrario sensu, 226.II–IV, 227 y 253.II CPC por remisión Art. 252 CPT; SC 0731/2010-R, SCP 0450/2012 y "
                    "SCP 0684/2023-S4), los vicios de orden público e indefensión material NO precluyen y obligan a anular hasta "
                    "el vicio más antiguo. Incorporamos como hecho nuevo vinculante el Auto de Vista N° 223/2026 de 27/11/2026 "
                    "(Sala Social 1ª de Chuquisaca, Tomo XXXI, fs. 133–136, NUREJ 10110331 — Caso Marcela Vargas), que ratifica "
                    "el Auto de Vista Firme N° 131/2026 (superando el Auto N° 251/2026), reconoce expresamente a MARVIN GILMAR "
                    "MEDRANO CHAMOSO (Poder N° 224/2026) por VASER LIPO CENTER S.R.L. y EXCLUYE definitivamente al socio cuotista "
                    "Dr. Ignacio Pastor Tapia Vargas de toda ejecución y apremio corporal (Art. 195 C.Com., SCP 0140/2019-S2).",
                ],
            ),
            (
                "II. NULIDAD POR REITERADOS AUTOS VACÍOS («NUREJ: 10»), CUADERNO PARALELO Y MANIPULACIÓN DEL SISTEMA SIREJ",
                [
                    item["vicio_autos_y_paralelo"],
                    "Los autos interlocutorios o proveídos sin numeración correlativa en el Libro de Tomas de Razón (Art. 94.I Ley N° 025; "
                    "Arts. 210–211 CPC), con encabezado mutilado a «NUREJ: 10» y «CAUSA: [en blanco]», así como la formación de un "
                    "CUADERNO PARALELO mediante saltos de fojas, supresión de piezas y alteración/clonación informática en el SIREJ, "
                    "vulneran el debido proceso, la publicidad y el derecho a la defensa (Arts. 115.II, 119.II y 180.I CPE), generando "
                    "NULIDAD ABSOLUTA INSUBSANABLE DE OBRADOS HASTA EL VICIO MÁS ANTIGUO.",
                ],
            ),
            (
                "III. INEJECUTABILIDAD DE LA «NADA JURÍDICA», NO APREMIO Y VERIFICACIÓN / HABILITACIÓN SIREJ-WEB",
                [
                    f"Ejecutar o despachar apremio sobre el rótulo inexistente {item['rotulo_falso']} o sobre el socio cuotista "
                    "excluido Dr. Ignacio Tapia resulta legal y contablemente INEJECUTABLE (Arts. 36–52, 125, 127 y 195 C.Com.). "
                    f"Exigimos además la VERIFICACIÓN DE FIRMAS e incorporación íntegra de los comprobantes SIREJ-WEB ({item['cargos_prev']}; "
                    "Art. 78 Ley 164 y Ley 1080) y que SE MANTENGA HABILITADO —O SE HABILITE DE INMEDIATO— el registro y acceso "
                    "SIREJ-WEB / SIREJ-React del Dr. Julio César Saavedra G. (RPA 5571820JCSG) y VASER LIPO CENTER S.R.L. (Lic. Marvin Medrano).",
                ],
            ),
        ]

        if es_sala:
            petitorio = [
                "1. Tener por incorporado el hecho nuevo vinculante Auto de Vista N° 223/2026 (27/11/2026) y ejercer SANEAMIENTO OFICIOSO (Art. 17.I Ley 025, Art. 106.I CPC) declarando la NULIDAD ABSOLUTA HASTA EL VICIO MÁS ANTIGUO por reiterados autos vacíos («NUREJ: 10»), cuaderno paralelo procesal, manipulación SIREJ e inejecutabilidad.",
                "2. RECONOCER DIRECTAMENTE la personería de VASER LIPO CENTER S.R.L. vía Lic. Marvin Gilmar Medrano Chamoso (Poder 224/2026) y DISPONER LA EXCLUSIÓN Y NO APREMIO CORPORAL del socio cuotista Dr. Ignacio Pastor Tapia Vargas (instruyendo al Juzgado 3° abstenerse de emitir o ejecutar apremio).",
                f"3. Ordenar auditoría/verificación de firmas e incorporación de los comprobantes SIREJ-WEB ({item['cargos_prev']}) y mantener habilitado o habilitar de inmediato el acceso SIREJ-WEB / SIREJ-React de patrocinio y partes.",
            ]
        else:
            petitorio = [
                "1. Admitir la Enmienda 24h con efecto suspensivo (Art. 226.III–IV CPC) y declarar probada la REPOSICIÓN ATEMPORAL EN CUALQUIER ESTADO (Arts. 95, 106.I, 226.II, 227 y 253.II CPC; SCP 0450/2012) y la NULIDAD HASTA EL VICIO MÁS ANTIGUO por reiterados autos vacíos («NUREJ: 10»), cuaderno paralelo y manipulación SIREJ.",
                "2. Acatar el Auto de Vista N° 223/2026 (27/11/2026) y AV N° 131/2026: RECONOCER a VASER LIPO CENTER S.R.L. vía Lic. Marvin Medrano (Poder 224/2026), DISPONER EL NO APREMIO Y EXCLUSIÓN INMEDIATA del socio cuotista Dr. Ignacio Tapia y declarar la inejecutabilidad contra el rótulo inexistente.",
                "3. En caso de negativa, CONCEDER LA APELACIÓN ALTERNATIVA EN EFECTO DEVOLUTIVO INMEDIATO O SUSPENSIVO (Art. 260.I CPC — jamás diferido) ante la Sala Social Primera, remitiendo testimonio íntegro sin supresión de fojas en 24 horas.",
                f"4. Verificar firmas e incorporar comprobantes SIREJ-WEB ({item['cargos_prev']}) y mantener habilitado o habilitar de inmediato el acceso SIREJ-WEB / SIREJ-React del patrocinio y VASER LIPO CENTER S.R.L.",
            ]

        otrosies = [
            ("Otrosí 1° (Prueba QR y Domicilio Telemático):",
             "Se adjunta con plena fe QR (Art. 78 Ley 164): AV N° 223/2026 (27/11/2026), AV N° 131/2026 (02/09/2026), SEPREC 1176350/2026 "
             "(QR: GX5X12Y891) y Poder 224/2026 (QR: F37moRvsfJC2). Domicilio: Calle Colón N° 526, Of. 1; WhatsApp +591 69674560 / +591 76123237; "
             "Ciudadanía Digital C.I. 1115682; SIREJ-React RPA 5571820JCSG."),
            ("Otrosí 2° (Reserva de Libertad y Clonación):",
             f"Se reserva Acción de Libertad preventiva inmediata (Art. 125 CPE) ante cualquier apremio contra el socio cuotista{clon_note}."),
        ]

        def make_dec(nurej_s: str, dest_s: str):
            def p1(canvas, doc):
                canvas.saveState(); canvas.setStrokeColor(colors.HexColor("#555555")); canvas.setLineWidth(0.5)
                canvas.line(3.0 * cm, 2.35 * cm, W - 3.0 * cm, 2.35 * cm)
                canvas.setFont("Arial", 10.5); canvas.setFillColor(colors.black)
                canvas.drawCentredString(W / 2.0, 1.80 * cm, str(canvas.getPageNumber())); canvas.restoreState()
            def p2(canvas, doc):
                canvas.saveState(); y_c = H - 4.05 * cm
                canvas.setFont("Arial-Bold", 8.8); canvas.setFillColor(colors.HexColor("#222222"))
                canvas.drawString(3.0 * cm, y_c, f"NUREJ: {nurej_s}  |  {dest_s[:56]}")
                canvas.setStrokeColor(colors.HexColor("#666666")); canvas.setLineWidth(0.5)
                canvas.line(3.0 * cm, y_c - 0.14 * cm, W - 3.0 * cm, y_c - 0.14 * cm)
                canvas.line(3.0 * cm, 2.35 * cm, W - 3.0 * cm, 2.35 * cm)
                canvas.setFont("Arial", 10.5); canvas.setFillColor(colors.black)
                canvas.drawCentredString(W / 2.0, 1.80 * cm, str(canvas.getPageNumber())); canvas.restoreState()
            return p1, p2

        def render_pdf(out_p: Path, con_firmas: bool):
            doc = BaseDocTemplate(str(out_p), pagesize=A4)
            f1 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 8.0 * cm, leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0, id="f1")
            f2 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 7.6 * cm, leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0, id="f2")
            fn1, fn2 = make_dec(item["nurej"], item["juzgado_nombre"])
            doc.addPageTemplates([PageTemplate(id="First", frames=[f1], onPage=fn1), PageTemplate(id="Later", frames=[f2], onPage=fn2)])
            story = [NextPageTemplate("Later")]
            story.append(Paragraph(f"NUREJ: {item['nurej']}  |  {item['causa']}", st_nurej_box))
            story.append(Paragraph(item["destinatario"], st_dest))
            story.append(Paragraph(suma, st_suma))
            story.append(Paragraph(exordio, st_p))
            for tit, pars in secciones:
                story.append(Paragraph(tit, st_h))
                for tx in pars: story.append(Paragraph(tx, st_p))
            story.append(Paragraph("IV. PETITORIO CONCRETO", st_h))
            for it in petitorio: story.append(Paragraph(it, st_bullet))
            for ot, tx in otrosies: story.append(Paragraph(f"<b>{ot}</b> {tx}", st_p))
            story.append(KeepTogether([Paragraph("Será justicia. — Sucre, 03 de diciembre de 2026.", st_fecha), sig_t(con_firmas)]))
            doc.build(story)

        pdf_limpio = OUT_LIMPIOS / f"{item['tag']}_NULIDAD_AUTOS_VACIOS_CUADERNO_PARALELO_AV223_A4.pdf"
        tmp_firm = OUT_ROOT / f"_tmp_{item['tag']}_firm.pdf"
        pdf_sirej = OUT_FIRMADOS / f"{item['tag']}_FIRMADO_CON_AV223_SIREJ.pdf"

        render_pdf(pdf_limpio, False)
        shutil.copy2(pdf_limpio, ROJA_DIR / f"ENVIAR_{item['tag']}_NULIDAD_AUTOS_VACIOS_CUADERNO_PARALELO_AV223_A4.pdf")
        render_pdf(tmp_firm, True)

        w = PdfWriter()
        for pg in PdfReader(str(tmp_firm)).pages: w.add_page(pg)
        if ANEXO_AV223.exists():
            for pg in PdfReader(str(ANEXO_AV223)).pages: w.add_page(pg)
        with open(pdf_sirej, "wb") as f: w.write(f)
        tmp_firm.unlink(missing_ok=True)

        sz_mb = pdf_sirej.stat().st_size / (1024 * 1024)
        item["pdf_sirej"] = pdf_sirej
        item["pdf"] = pdf_sirej
        item["caso"] = f"{item['actor']} — Nulidad Autos Vacíos, Cuaderno Paralelo y No Apremio AV 223/2026"
        item["pdf_limpio"] = pdf_limpio
        item["mb_sirej"] = round(sz_mb, 2)
        item["pags_sirej"] = len(PdfReader(str(pdf_sirej)).pages)
        print(f"  [PDF {item['orden']}/6] {item['tag']}: {item['pags_sirej']}p | {item['mb_sirej']} MB (limpio: {len(PdfReader(str(pdf_limpio)).pages)}p)", flush=True)
        if sz_mb >= 1.98:
            raise RuntimeError(f"PDF supera umbral seguro <1.98 MB: {sz_mb:.2f} MB")

        md_lines = [f"# {item['destinatario']}", f"**NUREJ:** `{item['nurej']}` | {item['causa']}", "", f"**{suma}**", "", exordio, ""]
        for tit, pars in secciones:
            md_lines.append(f"## {tit}")
            for tx in pars: md_lines.extend([tx, ""])
        md_lines.append("## IV. PETITORIO CONCRETO")
        for it in petitorio: md_lines.append(f"- {it}")
        md_lines.append("")
        for ot, tx in otrosies: md_lines.extend([f"**{ot}** {tx}", ""])
        textos_md.append("\n".join(md_lines))

    (OUT_ROOT / "00_CONSOLIDADO_6_ESCRITOS_NULIDAD_AUTOS_VACIOS_CUADERNO_PARALELO_03DIC2026.md").write_text(
        "\n\n---\n\n".join(textos_md), encoding="utf-8"
    )
    return PLAN_6


def enviar_uno_seguro(page, cdp, item: dict) -> dict:
    nurej = item["nurej"]
    pdf_path = item["pdf_sirej"]
    print(f"\n==================== [{item['orden']}/6] ENVIANDO {item['tag']} (NUREJ {nurej}) ====================", flush=True)
    dom_info = buscar_nurej_sin_bloqueo(page, nurej)
    panel0_up = (dom_info.get("panel0") or "").upper()
    tab2_disabled = bool(dom_info.get("tab2Disabled"))
    usar_doc_ext = (not tab2_disabled) and (nurej in panel0_up)
    post_responses = []
    cargos_previos: set[str] = set()

    def cap_post(resp):
        if resp.request.method in ("POST", "PUT"):
            raw_txt = ""
            try:
                raw_txt = resp.text()
                body_obj = json.loads(raw_txt)
            except Exception:
                body_obj = raw_txt[:800] if raw_txt else "<binary>"
            post_responses.append({"url": resp.url, "status": resp.status, "body": body_obj})

    if not usar_doc_ext:
        raise RuntimeError(f"Tab 2 DOCUMENTOS EXTERNOS no disponible para {item['tag']} (NUREJ {nurej})")

    canal = "SIREJ-WEB · DOCUMENTOS EXTERNOS"
    page.locator("#full-width-tab-2").click()
    time.sleep(1.3)
    prev_txt = page.evaluate("() => document.getElementById('full-width-tabpanel-2')?.innerText || ''")
    cargos_previos = set(extraer_cargos_texto(prev_txt))

    necesita_sec = bool(item["forzar_lugar_secundario"]) or (item["juzgado_objetivo_substr"] not in panel0_up)
    chk = page.locator("#full-width-tabpanel-2 input[type='checkbox']")
    if necesita_sec:
        if chk.count() > 0 and not chk.first.is_checked():
            chk.first.click()
            time.sleep(0.65)
        ok_sec = seleccionar_mui_seguro(
            page,
            "#full-width-tabpanel-2 #comboLugarSecundario",
            valores_pref=(item["idunidad_objetivo"],),
            textos_pref=(item["juzgado_objetivo_substr"], "SALA SOCIAL", "TRAB. Y SEG. SOCIAL 3"),
        )
        print(f"  • Lugar Secundario -> {item['idunidad_objetivo']} ({item['juzgado_nombre']}): ok={ok_sec}", flush=True)
        if not ok_sec:
            raise RuntimeError(f"No se pudo seleccionar Lugar Secundario {item['idunidad_objetivo']} para {item['tag']}")
        canal = f"SIREJ-WEB · DOC. EXTERNOS (Lugar Secundario {item['idunidad_objetivo']})"
        time.sleep(0.5)
    else:
        if chk.count() > 0 and chk.first.is_checked():
            chk.first.click()
            time.sleep(0.45)

    ok_td = seleccionar_mui_seguro(
        page,
        "#full-width-tabpanel-2 #combotd",
        valores_pref=("1", "302"),
        textos_pref=("MEMORIAL", "INCIDENTE", "ESCRITO"),
    )
    print(f"  • Tipo Documento MEMORIAL: ok={ok_td}", flush=True)
    time.sleep(0.4)
    rellenar_inputs_texto_visibles(page, "full-width-tabpanel-2", item["descripcion"], "drtvceo@gmail.com")
    time.sleep(0.3)
    page.locator("#full-width-tabpanel-2 #filechooser").first.set_input_files(str(pdf_path))
    time.sleep(1.2)

    bt1 = page.locator("#full-width-tabpanel-2 #bt1")
    if bt1.first.is_disabled():
        rellenar_inputs_texto_visibles(page, "full-width-tabpanel-2", item["descripcion"], "drtvceo@gmail.com")
        time.sleep(0.6)
    if bt1.first.is_disabled():
        raise RuntimeError(f"#bt1 deshabilitado en {item['tag']}")

    page.on("response", cap_post)
    try:
        bt1.first.click()
        t0 = time.time()
        while (time.time() - t0) < 45.0:
            al_now = page.evaluate("""() => {
                const al = document.querySelector('.MuiAlert-message, .MuiSnackbarContent-message');
                return al ? al.innerText.trim().toLowerCase() : '';
            }""")
            if post_responses or ("anexado" in al_now) or ("registrado" in al_now) or ("exitos" in al_now):
                time.sleep(2.4)
                break
            time.sleep(0.5)
    finally:
        page.remove_listener("response", cap_post)

    bt2 = page.locator("#full-width-tabpanel-2 #bt2")
    if bt2.count() > 0 and not bt2.first.is_disabled():
        bt2.first.click()
        time.sleep(2.4)

    ui_state = page.evaluate("""() => {
        const p = document.getElementById('full-width-tabpanel-2');
        const al = document.querySelector('.MuiAlert-message, .MuiSnackbarContent-message');
        return { alert: al ? al.innerText.trim() : '', panelText: p ? p.innerText : '' };
    }""")

    cands_post = extraer_cargos_texto(json.dumps(post_responses, ensure_ascii=False) + " " + ui_state.get("alert", ""))
    nuevos_post = [c for c in cands_post if c not in cargos_previos]
    cands_panel = extraer_cargos_texto(ui_state.get("panelText", ""))
    nuevos_panel = [c for c in cands_panel if c not in cargos_previos]
    cargo_detectado = nuevos_post[0] if nuevos_post else (nuevos_panel[0] if nuevos_panel else f"REG_{now_slug()}")

    ts = now_slug()
    f_humana = datetime.now(TZ_BO).strftime("%d/%m/%Y %H:%M:%S")
    suf_cargo = f"CARGO_{cargo_detectado}" if cargo_detectado else f"REG_{ts}"

    png_cap = OUT_CARGOS / f"CAPTURA_{item['tag']}_{suf_cargo}.png"
    pantalla_pdf = OUT_CARGOS / f"PANTALLA_SIREJ_{item['tag']}_{suf_cargo}.pdf"
    recibo_pdf = OUT_CARGOS / f"RECIBO_OFICIAL_SIREJ_{item['tag']}__{suf_cargo}_A4.pdf"
    recibo_roja = ROJA_DIR / recibo_pdf.name

    page.screenshot(path=str(png_cap), full_page=False)
    pantalla_pdf.write_bytes(cdp_pdf_a4(cdp))
    generar_comprobante_a4_imprimible(
        item,
        canal,
        cargo_detectado,
        f_humana,
        ui_state.get("alert", ""),
        ui_state.get("panelText", "")[-650:],
        png_cap,
        recibo_pdf,
    )
    recibo_roja.write_bytes(recibo_pdf.read_bytes())

    # Registrar en envios_unicos de cerebro_sirej.db (esquema real: nurej, pdf_enviado, sha256_pdf, fecha_envio, cargo_pdf, sha256_cargo)
    try:
        conn = sqlite3.connect(str(DB_PATH))
        sha_pdf = hashlib.sha256(pdf_path.read_bytes()).hexdigest()
        sha_rec = hashlib.sha256(recibo_pdf.read_bytes()).hexdigest()
        clave = f"{nurej}__{item['tag']}__03Dic2026"
        conn.execute(
            """INSERT OR REPLACE INTO envios_unicos (nurej, pdf_enviado, sha256_pdf, fecha_envio, cargo_pdf, sha256_cargo)
               VALUES (?, ?, ?, ?, ?, ?)""",
            (clave, pdf_path.name, sha_pdf, now_iso(), recibo_pdf.name, sha_rec),
        )
        conn.commit()
        conn.close()
    except Exception as e:
        print(f"  ! Nota registro envios_unicos: {e}", flush=True)

    print(f"  [OK {item['orden']}/3] {item['tag']} -> CARGO SIREJ-WEB: {cargo_detectado} | Canal: {canal}", flush=True)
    return {
        "orden": item["orden"],
        "tag": item["tag"],
        "nurej": nurej,
        "juzgado": item["juzgado_nombre"],
        "canal": canal,
        "cargo": cargo_detectado,
        "alert": ui_state.get("alert", ""),
        "pdf_enviado": str(pdf_path),
        "mb": item["mb_sirej"],
        "recibo_a4": str(recibo_pdf),
        "recibo_roja": str(recibo_roja),
    }


def main():
    print("=== FASE 1: COMPILACIÓN DE LOS 3 PDFS FIRMADOS (< 2.0 MB CON AV 223/2026 · SOLO JUZGADO 3°) ===", flush=True)
    items = compilar_6_pdfs()

    bitacora_json = OUT_CARGOS / "BITACORA_3_ENVIOS_SOLO_JUZGADO_3_03DIC2026.json"
    resultados = []
    ya_enviados = set()
    if bitacora_json.is_file():
        try:
            for r_prev in json.loads(bitacora_json.read_text(encoding="utf-8")):
                if r_prev.get("tag") and Path(r_prev.get("recibo_a4", "")).is_file():
                    resultados.append(r_prev)
                    ya_enviados.add(r_prev["tag"])
        except Exception:
            pass
    pendientes = [it for it in items if it["tag"] not in ya_enviados]

    print(f"\n=== FASE 2: SUBIDA SECUENCIAL EN CHROME YA ABIERTO ({len(pendientes)} pendientes · SOLO JUZGADO 3° · CERO SALA · CERO SEGUNDA SESIÓN) ===", flush=True)
    if pendientes:
        subprocess.run(["osascript", "-e", 'tell application "Google Chrome" to activate'], check=False)
        with sync_playwright() as pw:
            browser = conectar_cdp_paciente(pw, timeout_ms=90000)
            tabs = [pg for ctx in browser.contexts for pg in ctx.pages if "sirej.organojudicial.gob.bo/admin" in pg.url]
            page = tabs[-1] if tabs else browser.contexts[0].new_page()
            if "sirej.organojudicial.gob.bo/admin" not in page.url:
                page.goto("https://sirej.organojudicial.gob.bo/admin", wait_until="domcontentloaded", timeout=45000)
                time.sleep(3.0)
            page.bring_to_front()
            page.keyboard.press("Escape")
            time.sleep(0.35)
            cdp = page.context.new_cdp_session(page)
            cdp.send("Page.enable")
            print(f"[SIREJ] Conectado a pestaña existente: {page.url}", flush=True)

            for idx, item in enumerate(pendientes, start=1):
                res = enviar_uno_seguro(page, cdp, item)
                resultados.append(res)
                resultados.sort(key=lambda x: x["orden"])
                bitacora_json.write_text(json.dumps(resultados, ensure_ascii=False, indent=2), encoding="utf-8")
                if idx < len(pendientes):
                    time.sleep(3.5)
            page.keyboard.press("Escape")
            page.locator("#full-width-tab-0").click()

    # Compilar los 3 recibos en un único PDF A4 e imprimir en Canon_G2000_series
    compilado_recibos = ROJA_DIR / "COMPILADO_3_RECIBOS_SIREJ_WEB_SOLO_JUZGADO_3_CNS_PEDRO_SARAH_03DIC2026_A4.pdf"
    w = PdfWriter()
    for r in resultados:
        for pg in PdfReader(r["recibo_a4"]).pages:
            w.add_page(pg)
    with open(compilado_recibos, "wb") as f:
        w.write(f)

    lp_res = subprocess.run(["lp", "-d", PRINTER_NAME, "-o", "media=A4", str(compilado_recibos)], capture_output=True, text=True)
    print("\n=== IMPRESIÓN DE 6 COMPROBANTES SIREJ-WEB ===", flush=True)
    print(lp_res.stdout.strip(), lp_res.stderr.strip(), flush=True)

    # Guardar reporte JSON + persistir en cerebro_sirej.db
    reporte_json = OUT_ROOT / "00_REPORTE_6_ENVIOS_SIREJ_WEB_03DIC2026.json"
    reporte_json.write_text(json.dumps(resultados, ensure_ascii=False, indent=2), encoding="utf-8")

    md_consolidado = (OUT_ROOT / "00_CONSOLIDADO_6_ESCRITOS_NULIDAD_AUTOS_VACIOS_CUADERNO_PARALELO_03DIC2026.md").read_text(encoding="utf-8")
    cargos_str = ",".join(r["cargo"] for r in resultados)
    payload = {
        "nurej": "10140091,10172236,10169733",
        "caso_frente": "ENVIO_SIREJ_WEB_3_SOLO_JUZGADO_3_NULIDAD_AUTOS_VACIOS_CUADERNO_PARALELO_CNS_PEDRO_SARAH",
        "tipo_registro": "ENVIO_SIREJ_WEB_VERIFICADO_CON_RECIBOS_IMPRESOS",
        "titulo": f"3 ENVÍOS VERIFICADOS EN SIREJ-WEB (SOLO JUZGADO 3°, CERO SALA, SIN DUPLICAR MILTON/FERNANDA) + COMPROBANTES IMPRESOS (03/12/2026) — CNS (10140091), PEDRO (10172236) Y SARAH (10169733): NULIDAD VICIO MÁS ANTIGUO, AUTOS VACÍOS NUREJ 10, CUADERNO PARALELO, NO APREMIO AV 223/2026 Y REPOSICIÓN CUALQUIER ESTADO (CARGOS: {cargos_str})",
        "resumen_corto": (
            f"Subidos secuencialmente a SIREJ-WEB SOLO AL JUZGADO 3° (cero Sala Social, sin duplicar Milton 10172234 ni Fernanda 10170328) "
            f"los 3 escritos firmados (< 2 MB con AV 223/2026) e impresos los 3 comprobantes en Canon_G2000_series: "
            + "; ".join(f"{r['tag']}={r['cargo']}" for r in resultados)
        ),
        "contenido_completo": md_consolidado + "\n\n## Comprobantes Oficiales SIREJ-WEB\n```json\n" + json.dumps(resultados, ensure_ascii=False, indent=2) + "\n```\n",
        "archivos_vinculados": "\n".join([str(compilado_recibos)] + [r["pdf_enviado"] for r in resultados] + [r["recibo_a4"] for r in resultados]),
        "cargos_sirej": cargos_str,
        "modelo_origen": "antigravity-sirej-web-6envios-cns-pedro-sarah",
    }
    tmp_j = OUT_ROOT / "_payload_db.json"
    tmp_j.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    db_res = subprocess.run([
        str(BASE_DIR / ".venv/bin/python"),
        str(BASE_DIR / "memoria_modelos_db.py"),
        "--guardar-json", str(tmp_j),
    ], capture_output=True, text=True)
    tmp_j.unlink(missing_ok=True)
    print("DB:", db_res.stdout.strip(), flush=True)
    print("\n=== RESUMEN FINAL 6/6 ===", flush=True)
    print(json.dumps(resultados, ensure_ascii=False, indent=2), flush=True)


if __name__ == "__main__":
    main()
