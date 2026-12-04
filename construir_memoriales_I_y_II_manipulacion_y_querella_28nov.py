#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
construir_memoriales_I_y_II_manipulacion_y_querella_28nov.py

Genera y exporta en formato forense A4 (PDF blanco/negro/escala de grises < 9.0 MB + Word .docx editable),
con firmas gráficas nítidas incrustadas (Dr. Ignacio Pastor Tapia Vargas + Dr. Julio César Saavedra Gonzales)
y los 6 bloques probatorios completos integrados (incluyendo las boletas SIREJ de hoy 28/11/2026), los tres (3)
paquetes definitivos:
  09. SALA SOCIAL PRIMERA (NUREJ 10110331) — Memorial I: Incidente Autónomo de Nulidad y Saneamiento.
  10. JUZGADO 4° DEL TRABAJO (NUREJ 10110331) — Memorial I Espejo (Cumplimiento Otrosí 4°).
  11. FISCALÍA DEPARTAMENTAL DE CHUQUISACA (JUSTICIA LIBRE) — Memorial II: Denuncia y Querella Penal (Art. 363 bis CP y conexos).
"""

from __future__ import annotations

import io
import json
import shutil
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm as DocxCm, Pt as DocxPt, RGBColor
import pypdfium2 as pdfium
from PIL import Image, ImageOps
from pypdf import PdfReader, PdfWriter
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (
    KeepTogether,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

from construir_2_incidentes_gemelos_dos_cuadernos_10110331 import (
    append_pdf_as_gray_a4,
    clean_crisp_signature_png,
    make_on_page,
    make_separator_page,
    rl_img_fit,
    strip_html,
)

BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
ANX_10110331 = BASE / "00_ANEXOS_QR" / "10110331"
FIRMAS_DIR = BASE / "00_FIRMAS_GRAFICAS"
EXP_J4 = BASE / "04_EXPEDIENTES_SIREJ" / "02_LABORAL_CNS" / "10110331_Marcela_Lab4"
ACTS_J4 = EXP_J4 / "AUTOS_DE_VISTA_Y_APELACIONES_20261127"
DOSSIER_J4 = EXP_J4 / "DOSSIER_PRUEBAS_MAGISTRATURA_MANIPULACION_SIREJ_Y_PRUEBAS_NO_SUBIDAS"
AV_DIR = BASE / "04_EXPEDIENTES_ACTUALIZADOS" / "02_LABORAL_CNS" / "00_AUTOS_DE_VISTA_SALA_SOCIAL_2026" / "01_PDFS_ORIGINALES"

RED_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
UNICA_DIR = RED_DIR / "00_COMPROBANTES_MAGISTRATURA_Y_MEMORIAL_CON_BOLETAS_28_NOV"
MIRROR_MASTER_DIR = BASE / "11_PAQUETE_MAESTRO_PARA_MANDAR_MARCELA_28_NOV_2026" / "00_COMPROBANTES_MAGISTRATURA_Y_MEMORIAL_CON_BOLETAS_28_NOV"
OUT_WORK_DIR = BASE / "02_FIRMADOS_LISTOS" / "MEMORIALES_I_Y_II_28_NOV_2026"
TMP_DIR = OUT_WORK_DIR / "_tmp_sigs"


def build_anexos_list() -> list[tuple[str, str, list[tuple[Path, int | None]]]]:
    """Construye los 6 bloques probatorios exactos verificando su existencia en disco."""
    anexos = [
        (
            "ANEXO 01 — PERSONERÍA SOCIETARIA SEPREC (QR: GX5X12Y891), PODER N° 224/2026 (QR: F37moRvsfJC2) Y AUTO DE VISTA FIRME N° 131/2026",
            "Certificado Oficial SEPREC N° 1176350/2026, primeras 3 páginas con QR del Testimonio de Poder N° 224/2026 y Auto de Vista Firme N° 131/2026 (Cosa Juzgada Art. 195 C.Com.).",
            [
                (ANX_10110331 / "11__CERTIFICADO_MATRICULA_COMERCIO_SEPREC_1176350_2026_VASER_LIPO_CENTER_SRL_MARVIN_MEDRANO_QR_GX5X12Y891.pdf", None),
                (ANX_10110331 / "12__DOSSIER_SEPREC_QR_VASER_LIPO_CENTER_SRL_REPRESENTANTE_LEGAL_MARVIN_GILMAR_MEDRANO_CHAMOSO_PODER_224_2026_QR_F37moRvsfJC2.pdf", 3),
                (AV_DIR / "01__AV_131_2026__02_SEP_2026__NUREJ_10140091_CNS1.pdf", None),
            ],
        ),
        (
            "ANEXO 02 — SCREENSHOT FORENSE DE 5 ARCHIVOS EN CERO BYTES (0 B) Y BOLETA FÍSICA CARGO SIREJ N° 18316833 (PFRG1 F:6 D:1)",
            "Volcado pericial del servidor SIREJ acreditando 5 memoriales de la defensa en 0 bytes frente al 100% de escritos adversos sin firma, y boleta física Cargo 18316833 alterada a Secretaria-AICM0.",
            [
                (ANX_10110331 / "21_SCREENSHOT_FORENSE_VOLCADO_SIREJ_0BYTES_Y_AUSENTES.png", None),
                (ANX_10110331 / "16_BOLETA_CARGO_SIREJ_18316833_18_SEP_2026_FISICO_PFRG1_VS_WEB_0BYTES.jpg", None),
            ],
        ),
        (
            "ANEXO 03 — BOLETAS FÍSICAS CARGO SIREJ N° 18545685 (12/11), N° 18551905 (13/11 F:12 D:31) Y N° 18597483 (24/11 SALA SOCIAL 1ª F:4 D:97)",
            "Comprobantes de recaudos pagados en 17 horas, recurso suspensivo Art. 254.III CPC con 31 pruebas QR y Dossier Espejo de 97 anexos radicado en Sala Social Primera.",
            [
                (DOSSIER_J4 / "05_CARGOS_SIREJ_Y_SELLOS_FOTOGRAFICOS" / "SELLO_CARGO_SIREJ_18545685_12_NOV_2026_11H13_F1_D0_CUMPLIMIENTO_RECAUDOS_1RA_APELACION.jpg", None),
                (DOSSIER_J4 / "05_CARGOS_SIREJ_Y_SELLOS_FOTOGRAFICOS" / "SELLO_CARGO_SIREJ_18551905_13_NOV_2026_11H40_F12_D31_2DA_APELACION_PENDIENTE_CONCESION.jpg", None),
                (ANX_10110331 / "15_BOLETA_CARGO_SIREJ_18597483_24_NOV_2026_SALA_SOCIAL_1RA_F4_D97.jpg", None),
            ],
        ),
        (
            "ANEXO 04 — AUTO DE 10/11/2026 (>415 FS.), DECRETO DE 13/11/2026 Y NOTA DE RECEPCIÓN EN SALA SOCIAL A SOLO FS. 131 (~285 FS. CERCENADAS)",
            "Prueba material del cercenamiento de ~285 fojas en el Testimonio de Apelación y de la orden incumplida de certificar el Libro de Tomas de Razón.",
            [
                (ACTS_J4 / "ACT_370_10-11-2026_18_56_21_AUTO_-__Sirej-AUTO_-_10-11-2026_18_56_21.pdf", None),
                (ACTS_J4 / "ACT_377_13-11-2026_16_55_36_DECRETO_-__Sirej-DECRETO_-_13-11-2026_16_55_36.pdf", None),
                (ACTS_J4 / "ACT_386_18-11-2026_09_20_28_DECRETO_-__Sirej-DECRETO_-_18-11-2026_09_20_28.pdf", None),
            ],
        ),
        (
            "ANEXO 05 — DECRETO 24/09 (FS. 1829-1840), AUTO 16/06 (CARÁTULA AJENA), DECRETO 27/11 12:48 EN BLANCO, MEMORIAL SIN FIRMA Y AUTO 27/11 ALLANAMIENTO",
            "Evidencia de salto ficticio de 500 fojas, auto en blanco con nombre de causa ajena («Fernanda Salzar Serrano»), decreto sin Juzgado ni NUREJ, memorial adverso sin firma de Marcela Vargas y Auto en blanco de 27/11/2026 sobre dirección falsa Calle Colón N° 2056.",
            [
                (ANX_10110331 / "18_SIREJ_DECRETO_24_SEP_2026_SALTO_FOJAS_1829_1840_NIEGA_ANEXOS.pdf", None),
                (ANX_10110331 / "19_SIREJ_AUTO_16_JUN_2026_BLANCO_FERNANDA_SALZAR_SERRANO.pdf", 1),
                (ANX_10110331 / "17_SIREJ_DECRETO_27_NOV_2026_12_48_02_JUZGADO_Y_NUREJ_EN_BLANCO.pdf", None),
                (ANX_10110331 / "03_MEMORIAL_TARRAGA_Y_CUETO_PAG2_SIN_FIRMA_DE_MARCELA_VARGAS_RECIBIDO_18_NOV_2026.jpg", None),
                (ANX_10110331 / "04_AUTO_EN_BLANCO_27_NOV_2026_ORDENA_ALLANAMIENTO_EN_CALLE_COLON_2056_Y_DIAS_INHABILES.jpg", None),
            ],
        ),
        (
            "ANEXO 06 — BOLETAS OFICIALES SIREJ DE LAS 3 DENUNCIAS ANTE EL CONSEJO DE LA MAGISTRATURA (28/11/2026)",
            "Las tres (3) boletas definitivas emitidas por Plataforma SIREJ Sucre (hrs. 03:45:43, 03:46:06 y 03:46:28) y el consolidado rotulado de hoy 28 de noviembre de 2026.",
            [
                (UNICA_DIR / "01_BOLETA_COMPROBANTE_MAGISTRATURA_01_SECRETARIA_J4_ART_187_16_A4.pdf", None),
                (UNICA_DIR / "02_BOLETA_COMPROBANTE_MAGISTRATURA_02_JUEZA_J4_DESTITUCION_ART_188_I_12_A4.pdf", None),
                (UNICA_DIR / "03_BOLETA_COMPROBANTE_MAGISTRATURA_03_JUEZA_J4_ASIMETRIA_ART_187_14_A4.pdf", None),
                (UNICA_DIR / "00_IMPRESO_HOY_LAS_6_BOLETAS_SIREJ_ENTREGADAS_28_NOV_2026_ROTULADAS_A4.pdf", 3),
            ],
        ),
    ]
    for _tit, _desc, items in anexos:
        for fp, _mp in items:
            if not fp.is_file():
                raise FileNotFoundError(f"Archivo probatorio faltante: {fp}")
    return anexos


def get_memorial_I_items(es_espejo_j4: bool) -> dict:
    if es_espejo_j4:
        header_dest = (
            "SEÑORA JUEZA DE PARTIDO CUARTO DEL TRABAJO Y SEGURIDAD SOCIAL DE LA CAPITAL (SUCRE — CHUQUISACA).—"
        )
        mirror_note = (
            "[COPIA ESPEJO DE SANEAMIENTO AUTÓNOMO Y CONOCIMIENTO RECÍPROCO DEL INCIDENTE RADICADO EN SALA SOCIAL PRIMERA — "
            "CUMPLIMIENTO DEL OTROSÍ 4° DE LAS TRES DENUNCIAS DISCIPLINARIAS ANTE EL CONSEJO DE LA MAGISTRATURA]"
        )
        cintilla = "NUREJ: 10110331 · JUZGADO 4° TRABAJO (ESPEJO) · INCIDENTE NULIDAD Y SUSPENSIÓN"
        box_top = "NUREJ: 10110331 · CAUSA N° 30/21 · JUZGADO 4° DEL TRABAJO (COPIA ESPEJO DE INCIDENTE RADICADO ANTE SALA SOCIAL 1ª)"
    else:
        header_dest = (
            "SEÑORES PRESIDENTE Y VOCALES DE LA SALA SOCIAL, ADMINISTRATIVA, CONTENCIOSA Y CONTENCIOSA ADMINISTRATIVA "
            "PRIMERA DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA (VOCAL RELATOR SORTEADO EL 20/11/2026: "
            "DR. ERICK RODRIGO MIRANDA FLORES).—"
        )
        mirror_note = (
            "[CON COPIA ESPEJO DE SANEAMIENTO AUTÓNOMO Y CONOCIMIENTO RECÍPROCO AL JUZGADO DE PARTIDO CUARTO DEL TRABAJO "
            "Y SEGURIDAD SOCIAL DE LA CAPITAL]"
        )
        cintilla = "NUREJ: 10110331 · SALA SOCIAL 1ª · INCIDENTE NULIDAD, MANIPULACIÓN SIREJ Y SUSPENSIÓN"
        box_top = "NUREJ: 10110331 · CAUSA N° 30/21 · SALA SOCIAL PRIMERA (VOCAL RELATOR DR. ERICK MIRANDA FLORES)"

    membrete = (
        "<b>CONSORCIO JURÍDICO CORPORATIVO \"ELEUSIS ICONO\" &amp; \"PANACEA ICONO\"</b><br/>"
        "DEFENSA CONSTITUCIONAL, SOCIETARIA Y AUDITORÍA FORENSE TELEMÁTICA<br/>"
        "Calle Colón N° 526, Planta Baja, Oficina N° 1 — Sucre, Bolivia"
    )
    ficha = (
        "• <b>NUREJ:</b> 10110331<br/>"
        "• <b>CAUSA SOCIAL:</b> N° 30/21 (Cuerpo 7mo — En Grado de Apelación Radicada el 18/11/2026, Sorteada el 20/11/2026 hrs. 11:55:19 y con Dossier Espejo de 97 Anexos bajo Cargo SIREJ N° 18597483 de 24/11/2026)<br/>"
        "• <b>DEMANDANTE EN ORIGEN:</b> Marcela Ivonne Vargas Vargas<br/>"
        "• <b>RÓTULO DEMANDADO EN CARÁTULA VICIADA (\"NADA JURÍDICA\"):</b> \"Clínica Vaser Lipo Center\" (Siendo la única persona jurídica real VASER LIPO CENTER S.R.L., Matrícula SEPREC y NIT N° 183728027, representada exclusivamente por el Lic. Marvin Gilmar Medrano Chamoso)<br/>"
        "• <b>INCIDENTISTA EN DEFENSA MATERIAL CONSTITUCIONAL:</b> Dr. Ignacio Pastor Tapia Vargas (C.I. N° 1115682 CH. — Socio Cuotista No Administrador desde abril de 2019, amparado por el Art. 195 del Código de Comercio y el Auto de Vista Firme N° 131/2026)"
    )
    suma = (
        "<b>SUMA:</b><br/>"
        "<b>1.</b> PROMUEVE INCIDENTE AUTÓNOMO DE NULIDAD ABSOLUTA Y SANEAMIENTO PROCESAL DE OFICIO POR MANIPULACIÓN INFORMÁTICA DEL SISTEMA SIREJ («DOS CUADERNOS»), ARCHIVOS DEFENSIVOS DESTRUIDOS EN CERO BYTES (0 B), ALTERACIÓN DE OPERADOR DE PLATAFORMA, RESOLUCIONES FANTASMA FUERA DE SISTEMA Y DIEZ AUTOS EN BLANCO SIN ASIENTO EN EL LIBRO DE TOMAS DE RAZÓN (ARTS. 115.II, 122 Y 180.I CPE; ART. 17.I, 94.I, 95 Y 121 LEY N° 025; ARTS. 105, 106.I Y 154 LEY N° 439; LEY N° 164 Y LEY N° 1080).<br/>"
        "<b>2.</b> DENUNCIA MUTILACIÓN MATERIAL DE APROXIMADAMENTE DOSCIENTAS OCHENTA Y CINCO (~285) FOJAS EN EL TESTIMONIO DE APELACIÓN REMITIDO A SOLO FS. 131 FRENTE A MÁS DE 415 FOJAS ORDENADAS, SALTO FICTICIO DE FOLIACIÓN A FS. 1829-1840 Y ASIMETRÍA PROCESAL EXTREMA AL IMPULSAR DOCE (12) MEMORIALES ADVERSOS SIN FIRMA DE LA ACTORA MIENTRAS SE SILENCIAN LOS RECURSOS DE LA DEFENSA (ARTS. 62.I.1, 69.I, 72, 99, 101 Y 265 CPC; ART. 119.I CPE).<br/>"
        "<b>3.</b> ACUSA USURPACIÓN Y ACTUACIÓN CON COMPETENCIA LEGALMENTE SUSPENDIDA Y PERDIDA EN EL AUTO EN BLANCO S/N DE 27 DE NOVIEMBRE DE 2026 (ORDEN DE APREMIO CON ALLANAMIENTO Y HABILITACIÓN DE DÍAS Y HORAS INHÁBILES EN DIRECCIÓN INEXISTENTE «CALLE COLÓN N° 2056»), Y SOLICITA MEDIDA URGENTE DE SUSPENSIÓN INMEDIATA DE EJECUCIÓN E INEJECUTABILIDAD POR FALSEDAD E INAUTENTICIDAD DOCUMENTAL E INMUNIDAD SOCIETARIA (ARTS. 23.I, 25.I Y 122 CPE; ARTS. 154.II, 254.III, 336 Y 400.II LEY N° 439; ART. 195 C.COM.; AUTO DE VISTA FIRME N° 131/2026).<br/>"
        "<b>4.</b> CUMPLE EL OTROSÍ CUARTO DE COMUNICACIÓN INSTITUCIONAL ADJUNTANDO LAS BOLETAS OFICIALES SIREJ IMPRESAS HOY 28 DE NOVIEMBRE DE 2026 DE LAS TRES (3) DENUNCIAS DISCIPLINARIAS AUTÓNOMAS ANTE EL CONSEJO DE LA MAGISTRATURA, Y SOLICITA AUDITORÍA DE LOGS, INTEGRACIÓN DE TESTIMONIO Y REMISIÓN AL MINISTERIO PÚBLICO (ART. 154.III CPC Y ART. 188.II LEY N° 025).— OTROSÍES.—"
    )
    exordio = (
        "<b>DR. IGNACIO PASTOR TAPIA VARGAS</b>, de nacionalidad boliviana, mayor de edad, hábil por derecho, de profesión Médico Cirujano Plástico con Matrícula Profesional N° T-677, con Cédula de Identidad N° 1115682 CH., domiciliado procesalmente en Calle Colón N° 526, Planta Baja, Oficina N° 1 de esta ciudad de Sucre; compareciendo en ejercicio directo de mi defensa material y técnica por hallarse comprometidos mis derechos fundamentales a la libertad personal, inviolabilidad de domicilio, igualdad procesal y debido proceso (Artículos 23 Parágrafo I, 24, 25 Parágrafo I, 115 Parágrafos I y II, 119 Parágrafos I y II y 180 Parágrafo I de la Constitución Política del Estado), en mi estricta condición registral de socio cuotista no administrador desvinculado de toda representación legal desde abril de 2019 —dejando acreditado mediante <b>Certificado Oficial de Actualización de Matrícula de Comercio SEPREC N° 1176350/2026</b> (Trámite N° 222854/2026, Código QR de verificación estatal: <b>GX5X12Y891</b>) y <b>Testimonio de Poder Especial N° 224/2026</b> (Código QR SINPLU: <b>F37moRvsfJC2</b>) que la única persona jurídica real <b>VASER LIPO CENTER S.R.L.</b> (Matrícula SEPREC y NIT N° 183728027) posee personalidad y patrimonio propios representados exclusivamente por su Gerente Legal Lic. Marvin Gilmar Medrano Chamoso—, asistido por mi Abogado Patrocinante <b>Dr. Julio César Saavedra Gonzales</b> (Matrícula RPA N° 5571820JCSG, ICACH N° 4582), ante las probas autoridades de este Tribunal de Garantías Ordinarias con absoluto respeto comparezco, expongo, impugno y solicito:"
    )

    sections = [
        ("h", "I. EFICACIA PROBATORIA PLENA DE LA AUDITORÍA FORENSE DEL SISTEMA SIREJ Y DEBER IMPERATIVO DE SANEAMIENTO DE OFICIO SIN PRECLUSIÓN"),
        ("p",
         "Por mandato directo de los <b>Artículos 109 Parágrafo I, 115 Parágrafo II y 180 Parágrafo I de la Constitución Política del Estado</b>, en concordancia con el <b>Artículo 17 Parágrafo I y Artículo 30 numeral 11 de la Ley N° 025 del Órgano Judicial</b> y los <b>Artículos 105 Parágrafo II y 106 Parágrafo I de la Ley N° 439</b> (aplicables por remisión expresa del Artículo 252 del Código Procesal del Trabajo), los Tribunales de Segunda Instancia y jueces ordinarios tienen la obligación constitucional ineludible de revisar de oficio el proceso y declarar la nulidad de todo acto que lesione el orden público, usurpe competencia o provoque indefensión material absoluta, no operando jamás la preclusión ni la convalidación frente a vías de hecho, alteración informática de registros públicos o mutilación de piezas procesales (doctrina vinculante de las Sentencias Constitucionales <b>SC 0731/2010-R, SCP 0332/2012, SCP 0876/2012 y SCP 1662/2012</b>)."),
        ("p",
         "Asimismo, al amparo del <b>Artículo 78 Parágrafo I de la Ley N° 164 General de Telecomunicaciones y Tecnologías de Información y Comunicación</b>, de los <b>Artículos 4, 7, 8 Parágrafo II y 9 de la Ley N° 1080 de Ciudadanía Digital de 11 de julio de 2018 (Decreto Supremo N° 3525)</b>, de los <b>Artículos 144 Parágrafo II, 147, 148 Parágrafo III y 150 numeral 4 de la Ley N° 439</b>, y de la ratio decidendi vinculante de la Sentencia Constitucional Plurinacional <b>SCP 0114/2025-S2</b>, las capturas periciales del portal oficial <i>sirej.organojudicial.gob.bo</i>, el volcado técnico de los archivos alojados en el servidor judicial, los sellos físicos de Plataforma con código de barras y los certificados estatales con Código QR gozan de plena fe probatoria y verificación objetiva inmediata sin requerir formalismos ritualistas."),

        ("h", "II. (AL NUMERAL 1 DE LA SUMA): PRUEBA OBJETIVA DE LA MANIPULACIÓN INFORMÁTICA DEL SISTEMA SIREJ, DESTRUCCIÓN DE MEMORIALES EN CERO BYTES (0 B) Y EMISIÓN DE DECRETOS Y AUTOS EN BLANCO O FANTASMA"),
        ("p",
         "La auditoría forense ejecutada sobre los <b>trescientos tres (303) archivos PDF</b> descargados del módulo SIREJ Web del proceso <b>NUREJ 10110331</b> (184 piezas únicas) y sobre las exportaciones horarias del portal oficial del Órgano Judicial de fecha 27 de noviembre de 2026 demuestra con exactitud matemática que en el Juzgado de Partido Cuarto del Trabajo de Sucre (operadoras SIREJ: Jueza Dra. Olga Valda Guzmán [<b>OVG00</b>] y Secretaria Abg. Carla A. Ramírez Sánchez [<b>RCC00</b> / módulo <b>Secretaria-AICM0</b>]) se ha perpetrado una alteración sistemática de datos informáticos para conformar <b>«Dos Cuadernos»</b> paralelos e incompatibles entre sí:"),
        ("p",
         "<b>1. Cinco (5) archivos digitales de la defensa vaciados y subidos literalmente en CERO BYTES (0 B):</b> Mientras la totalidad de los memoriales de la parte ejecutante obran íntegros y legibles en el servidor, cinco (5) registros informáticos de descargos y memoriales de esta defensa fueron subidos destruidos con peso exacto de cero bytes (0 B):<br/>"
         "a) <i>Sirej-RECEP.DOC.EXT.(INFORMES)-OGP-MAIR1-1752946214-04-2026 15_40_03.pdf</i> (0 bytes);<br/>"
         "b) <i>Sirej-RECEP.DOC.EXT.(MEMORIAL)-OGP-TFM02-1770684015-05-2026 11_58_09.pdf</i> (0 bytes);<br/>"
         "c) <i>Sirej-RECEP.DOC.EXT.(MEMORIAL)-Secretaria-AICM0-1830467316-09-2026 11_26_28.pdf</i> (0 bytes);<br/>"
         "d) <i>Sirej-RECEP.DOC.EXT.(MEMORIAL)-Secretaria-AICM0-1831683318-09-2026 10_52_21 (1).pdf</i> (0 bytes); y<br/>"
         "e) <i>Sirej-RECEP.DOC.EXT.(MEMORIAL)-Secretaria-AICM0-1831683318-09-2026 10_52_21.pdf</i> (0 bytes)."),
        ("p",
         "<b>2. Alteración informática del asiento oficial de Plataforma en el Cargo SIREJ N° 18316833:</b> El contraste directo entre la boleta física original con código de barras en poder de esta parte y el registro informático del servidor acredita que el memorial ingresado el 18 de septiembre de 2026 a horas 10:52:21 bajo el <b>Cargo SIREJ N° 18316833</b> fue recibido legalmente en ventanilla de Plataforma Sucre por el funcionario receptor <b>«PFRG1»</b> con seis fojas y un documento adjunto («F:6 D:1»); sin embargo, dentro del sistema informático del despacho dicho ingreso fue alterado a «Secretaria-AICM0» y su contenido digital fue reemplazado por dos archivos vacíos de 0 bytes."),
        ("p",
         "<b>3. Nueve (9) plantillas PDF en blanco (cero caracteres de texto) y supresión informática de recursos suspensivos y recaudos pagados:</b> Obran cargados en el servidor dos decretos vacíos de apenas 789 bytes (de 27/07/2026) y ocho archivos de notificación en blanco de 912 bytes sin un solo carácter de texto (notificaciones 10110331-107, 108, 109, 120 y 121). Paralelamente, fueron omitidos y excluidos del repositorio digital de actuados los recursos determinantes de esta defensa: el <b>Cargo SIREJ N° 18260472</b> (07/09/2026, reposición contra primera conminatoria); el <b>Cargo SIREJ N° 18545685</b> (12/11/2026 hrs. 11:13:46, pago oportuno de recaudos en 17 horas y solicitud de certificación de Tomas de Razón); el <b>Cargo SIREJ N° 18551905</b> (13/11/2026 hrs. 11:40:05, F:12 D:31, recurso de reposición con apelación alternativa e incidente de inejecutabilidad con 31 pruebas QR en 56 páginas); la sincronización del <b>Cargo SIREJ N° 18597483</b> (24/11/2026 hrs. 16:18:18, F:4 D:97 ante esta Sala Social Primera); y el resguardo telemático <b>SIREJ-WEB código 10B</b> de 27/11/2026 a horas 06:49:14 en la pestaña Documentos Externos."),
        ("p",
         "<b>4. Desincronización horaria y notificación de resoluciones fantasma inexistentes en la tabla oficial de ACTUADOS SIREJ:</b> El cotejo pericial entre el corte exportado del portal oficial SIREJ a horas 12:32 del viernes 27 de noviembre de 2026 y el corte nocturno del mismo día comprueba: (i) que el memorial adverso N° 18567312 (17/11/2026 hrs. 18:24:07) no figuraba en el corte de las 12:32 y apareció insertado recién por la noche; (ii) que la Boleta de Notificación <b>*10110331-129*</b> de 19/11/2026 (hrs. 18:18:57) dio por notificado en secretaría un supuesto «DECRETO de 18-11-2026» sobre el MEMORIAL-18551905 que <b>NO EXISTE</b> en los 406 actuados registrados en la tabla oficial del SIREJ; y (iii) que las Boletas <b>*10110331-133*</b> y <b>*10110331-134*</b> de 27/11/2026 (hrs. 15:44:10) notificaron un supuesto «AUTO de 27-11-2026» que tampoco existe cargado como actuado en el sistema informático oficial."),
        ("p",
         "<b>5. Diez (10) Autos en blanco sin registro en el Libro de Tomas de Razón y Decreto de 27/11/2026 con JUZGADO y NUREJ en blanco:</b> Pese a que en el Auto N° 491/2026 de 20 de julio de 2026 el despacho numeraba regularmente sus resoluciones, la Jueza A quo suscribió diez (10) Autos sucesivos con el número correlativo en blanco («Auto N° /2026», incluyendo los de 16/06/2026 con carátula de proceso ajeno «FERNANDA SALZAR SERRANO», los subidos con fecha futura de 18-&gt;21/09/2026 y 14-&gt;16/10/2026, y los de 26/10/2026, 10/11/2026 y 27/11/2026), desobedeciendo Secretaría desde el 13 de noviembre de 2026 su propia orden escrita de certificar el Libro de Tomas de Razón, y culminando el 27 de noviembre de 2026 a horas 12:48:02 con la subida de un Decreto oficial SIREJ cuyos campos «JUZGADO:» y «NUREJ:» se encuentran totalmente en blanco, en flagrante violación de los <b>Artículos 94 Parágrafo I, 95 y 121 de la Ley N° 025</b> y de los <b>Artículos 210 y 213 de la Ley N° 439</b>."),

        ("h", "III. (AL NUMERAL 2 DE LA SUMA): MUTILACIÓN DOCUMENTAL DE ~285 FOJAS EN EL TESTIMONIO ELEVADO A ESTA SALA Y ASIMETRÍA PROCESAL EXTREMA («HABLAR AL AIRE»)"),
        ("p",
         "<b>1. Cercenamiento material de aproximadamente doscientas ochenta y cinco (~285) fojas en el Testimonio de Apelación:</b> Mediante Auto de 10 de noviembre de 2026 (página 2), al conceder la apelación alternativa en efecto devolutivo, el propio Juzgado 4° ordenó textualmente fraccionar el Testimonio de Alzada con las piezas procesales de «fs. 3-18, 88-97, 265-270, 709-722, 1297-1300, 1035-1406, incluida la presente resolución y las diligencias de notificación», extensión que supera las <b>cuatrocientas quince (415) fojas útiles</b>. Aunque esta parte proveyó los recaudos en apenas diecisiete (17) horas mediante <b>Cargo SIREJ N° 18545685 de 12/11/2026</b> (además de hallarse ya cubiertos los <b>Timbres Electrónicos N° 17740213 y N° 17935763</b> de las apelaciones retenidas de 15/05/2026, 22/05/2026 y 16/06/2026 a fs. 1313-1315), el 16 de noviembre de 2026 a horas 16:53 Secretaría del Juzgado 4° remitió a esta Sala Social Primera un Testimonio cercenado de apenas ciento treinta y un fojas (<b>Fs. 131</b>), conforme certifica la nota actuarial de recepción de 18 de noviembre de 2026 (hrs. 09:20:28), suprimiendo deliberadamente ~285 fojas esenciales donde cursan los certificados QR del SEPREC, los poderes registrados y los incidentes de orden público, buscando inducir en error a este Tribunal de Alzada e impedir el control revisor íntegro previsto en los <b>Artículos 62 Parágrafo I numeral 1, 99, 101 y 265 de la Ley N° 439</b>."),
        ("p",
         "<b>2. Salto ficticio de 500 fojas en el Decreto de 24/09/2026 y falsedad ideológica para negar certificados estatales con Código QR:</b> En el Decreto de 24 de septiembre de 2026, el Juzgado de origen inventó una foliación paralela inexistente («fs. 1829, 1830-1833 y 1835-1840», en un expediente que en octubre retornó a fs. 1353) afirmando falsamente «no se adjunta ninguna documentación» cuando en el propio repositorio obran digitalizados los certificados QR del SEPREC (Cargo SIREJ N° 18334605, 6 páginas) y el Testimonio de Poder Especial N° 224/2026 (Cargo SIREJ N° 18383489, 19 páginas), falsedad repetida idénticamente en el Decreto de 13 de noviembre de 2026 respecto al Cargo SIREJ N° 18545685."),
        ("p",
         "<b>3. Asimetría procesal absoluta entre las partes (violación flagrante del Artículo 119 Parágrafo I de la CPE):</b> El examen de los 303 archivos PDF revela un doble estándar incompatible con el Estado Constitucional de Derecho:<br/>"
         "<b>a) Trato privilegiado a doce (12) memoriales adversos nulos por falta de firma de la actora:</b> Los doce escritos presentados durante el año 2026 por los abogados Edwin Tárraga Gutiérrez y Humberto Cueto (Cargos SIREJ N° 17319971 al N° 18567312, incluyendo el memorial de 17-18 de noviembre de 2026 con el que se pidió allanamiento) carecen en su totalidad de la firma manuscrita o digital de la demandante Marcela Ivonne Vargas Vargas y no acompañan poder notarial especial que supla su suscripción personal, violando expresamente los <b>Artículos 35, 38, 42, 69 Parágrafo I y 72 del Código Procesal Civil</b>; pese a ello, el 100 % fue escaneado íntegro y despachado en apenas nueve (9) días hasta librar orden de allanamiento.<br/>"
         "<b>b) Silenciamiento sistemático de los medios de defensa:</b> En contrapartida, la Apelación Fundamentada de 07/05/2026 (<b>Cargo SIREJ N° 17662089</b>) contra la liquidación de Bs. 111.426,31 jamás fue concedida ni mencionada en el Auto de 22/05/2026; la Oposición Ejecutiva de 17/09/2026 (<b>Cargo SIREJ N° 18311141</b>) jamás fue resuelta; la rebeldía y preclusión de la actora certificada por el propio Auto de 16/10/2026 (fs. 1358-1360) y ratificada por el Cargo N° 18449421 (fs. 1384-1389) fue suprimida en el Por Tanto del Auto s/n de 26/10/2026; y el Recurso de Reposición bajo Alternativa de Apelación e Incidente de Nulidad e Inejecutabilidad de 13/11/2026 (<b>Cargo SIREJ N° 18551905</b>, F:12 D:31, con 31 pruebas QR, incluyendo el Decreto de Ejecutoria de Sobreseimiento Penal de 12/10/2026 en el <b>CUD 101102012300920</b>, la Resolución Fiscal de 14/07/2026 en el <b>CUD 101102012600364</b> que registra a la actora con «Ocupación: Estudiante» y la Declaración Jurada con huella dactilar de Fernanda Salazar Serrano de 10/07/2024 sobre la inexistencia de médicos de planta) fue silenciado durante catorce (14) días para ejecutar apremio a espaldas de esta Sala."),

        ("h", "IV. (AL NUMERAL 3 DE LA SUMA): NULIDAD CONSTITUCIONAL POR COMPETENCIA SUSPENDIDA Y PERDIDA (ART. 122 CPE Y ART. 254.III CPC) Y SUSPENSIÓN INMEDIATA DEL AUTO DE ALLANAMIENTO DE 27/11/2026 (ARTS. 154 Y 400.II CPC Y ART. 195 C.COM.)"),
        ("p",
         "El Auto en blanco s/n de fecha 27 de noviembre de 2026 —mediante el cual la Jueza Cuarta del Trabajo dispuso fuera de la tabla ACTUADOS SIREJ librar nuevo Mandamiento de Apremio con facultad de allanamiento domiciliario y habilitación de días y horas inhábiles— adolece de nulidad constitucional absoluta de pleno derecho e inejecutabilidad manifiesta por cuatro causales concurrentes:"),
        ("p",
         "<b>1. Competencia legalmente suspendida ope legis (Art. 254.III CPC) y prevención abierta ante esta Sala Social Primera (Art. 122 CPE):</b> Habiéndose interpuesto en tiempo hábil el 13 de noviembre de 2026 (Cargo SIREJ N° 18551905) Recurso de Reposición con Alternativa de Apelación e Incidente de Inejecutabilidad sin que hasta el 27 de noviembre de 2026 exista Auto Interlocutorio que lo resuelva, el <b>Artículo 254 Parágrafo III de la Ley N° 439</b> establece de modo imperativo que «La interposición del recurso suspenderá la ejecución de la resolución impugnada mientras penda su resolución». Aunado a ello, radicada la alzada en esta Sala el 18/11/2026, sorteada a Vocal Relator el 20/11/2026 (hrs. 11:55:19) e ingresado el Dossier Espejo de 97 anexos el 24/11/2026 (Cargo SIREJ N° 18597483), todo acto coercitivo innovativo dictado por la Jueza inferior con competencia suspendida es nulo de pleno derecho por mandato del <b>Artículo 122 de la Constitución Política del Estado</b>."),
        ("p",
         "<b>2. Convalidación ilegal de ejecución policial prematura en menos de 24 horas:</b> El numeral 1.- del propio Auto de 27/11/2026 confiesa que el Mandamiento de Apremio N° 32/2026 fue ejecutado policialmente por el Sgto. 2° Sergio Cuéllar Téllez el jueves 12 de noviembre de 2026 a horas 10:00, cuando el Auto de 10/11/2026 recién había sido notificado el miércoles 11 de noviembre de 2026 a horas 16:06, esto es, antes de cumplirse siquiera dieciocho (18) horas de su notificación y quebrantando el plazo legal de impugnación de tres días hábiles."),
        ("p",
         "<b>3. Violación de la inviolabilidad de domicilio sobre dirección falsa e inexistente («Calle Colón N° 2056»):</b> Vulnerando el <b>Artículo 25 Parágrafo I de la CPE</b> (y el estándar constitucional de orden fundada), el Auto s/n de 27/11/2026 autoriza irrumpir por la fuerza en días y horas inhábiles en «Calle Colón N° 2056», numeración inexistente y ajena al domicilio legal inscrito en el SEPREC de VASER LIPO CENTER S.R.L. ubicado en <b>Calle Colón N° 526, Oficina N° 1</b> (QR: GX5X12Y891), exponiendo a terceros y unidades médicas legalmente constituidas a una vía de hecho inconstitucional (SCP 0998/2012)."),
        ("p",
         "<b>4. Causal expresa de suspensión de ejecución por falsedad material/ideológica e inmunidad patrimonial societaria (Arts. 154.II y 400.II CPC, Art. 195 C.Com. y Auto de Vista Firme N° 131/2026):</b> Estando formalmente denunciada en el curso del proceso la falsedad material e ideológica, supresión informática y mutilación de los actuados ejecutivos (<b>Artículos 154 Parágrafo II y 400 Parágrafo II de la Ley N° 439</b>), y habiendo ya establecido con autoridad de Cosa Juzgada esta misma Sala Social y Administrativa de Chuquisaca en su <b>Auto de Vista N° 131/2026 de 2 de septiembre de 2026</b> (en plena concordancia con la SCP 0140/2019-S2 y el Artículo 195 del Código de Comercio) que constituye persecución indebida librar mandamiento de apremio corporal contra el Dr. Ignacio Pastor Tapia Vargas por obligaciones de VASER LIPO CENTER S.R.L. posteriores a su cese registral de 2019, corresponde disponer de inmediato la suspensión provisional de toda orden de apremio y allanamiento."),

        ("h", "V. PETITORIO CONCRETO Y EXIGENCIA DE AUTO INTERLOCUTORIO / AUTO DE VISTA MOTIVADO"),
        ("p",
         "Por todo lo expuesto, al amparo de los Artículos 23.I, 24, 25.I, 115.I-II, 119.I-II, 122, 180.I-II y 203 de la CPE; Artículos 17.I-II, 30.11, 94.I, 95, 121 y 188.II de la Ley N° 025; Artículos 62.I.1, 69.I, 72, 105, 106.I, 144.II, 148.III, 154, 210, 254.III, 265, 336 y 400.II de la Ley N° 439 (por Art. 252 CPT); Artículo 195 del Código de Comercio; Ley N° 164 y Ley N° 1080, <b>SOLICITO EXPRESAMENTE</b>:"),
        ("p",
         "<b>PRIMERO (ADMISIÓN E INTEGRACIÓN INMEDIATA DE LAS ~285 FOJAS MUTILADAS).—</b> Se admita el presente Incidente Autónomo de Nulidad Absoluta y Saneamiento Procesal por Manipulación Informática, Mutilación Documental y Asimetría Procesal, conminando en el día bajo responsabilidad penal a Secretaría del Juzgado 4° del Trabajo a remitir e integrar la totalidad de las fojas cercenadas del Testimonio de Apelación (&gt;415 fojas ordenadas frente a las Fs. 131 remitidas) junto con las alzadas previas con recaudos pagados (Timbres N° 17740213, N° 17935763 y Cargo N° 18545685), teniéndose entretanto por reconstruido el acervo probatorio con el Dossier Espejo de 97 anexos ya radicado bajo Cargo SIREJ N° 18597483.<br/>"
         "<b>SEGUNDO (SUSPENSIÓN PRECAUTORIA INMEDIATA DE LA ORDEN DE APREMIO Y ALLANAMIENTO DE 27/11/2026).—</b> Como medida urgente de tutela del debido proceso, libertad personal e inviolabilidad de domicilio (Arts. 23.I, 25.I y 122 CPE y Arts. 154.II, 254.III, 320.4, 336 y 400.II CPC), se ordene en el día la <b>SUSPENSIÓN INMEDIATA Y RECOJO SIN EFECTO</b> del Auto en blanco s/n de 27 de noviembre de 2026 y de cualquier Mandamiento de Apremio o Allanamiento con habilitación de días y horas inhábiles librado sobre «Calle Colón N° 2056» o Calle Colón N° 526 contra Ignacio Pastor Tapia Vargas.<br/>"
         "<b>TERCERO (DECLARATORIA DE NULIDAD ABSOLUTA Y SANEAMIENTO DE OFICIO).—</b> Mediante Resolución Motivada se declare PROBADO el incidente y la NULIDAD ABSOLUTA de los actuados viciados por manipulación informática de los «Dos Cuadernos», de los proveídos recaídos sobre memoriales adversos carentes de firma de la demandante Marcela Ivonne Vargas Vargas (Arts. 69.I y 72 CPC) y de los Autos en blanco s/n de 26/10/2026, 10/11/2026 (Párrafo Segundo) y 27/11/2026, disponiendo la exclusión definitiva del socio cuotista no administrador conforme al Artículo 195 del Código de Comercio y al Auto de Vista Firme N° 131/2026, y ordenando el despacho expreso de todos los recursos omitidos de la defensa (Cargos N° 17662089, 18311141, 18545685 y 18551905).<br/>"
         "<b>CUARTO (CUMPLIMIENTO DEL OTROSÍ 4° — CONOCIMIENTO DE LAS TRES DENUNCIAS DISCIPLINARIAS DE 28/11/2026).—</b> Se tenga presente en calidad de prueba pública sobreviniente —sin invadir la autonomía disciplinaria (SCP 1840/2013 y SCP 0475/2025-S4)— las Boletas Oficiales de Recepción SIREJ impresas hoy 28 de noviembre de 2026 (hrs. 03:45:43, 03:46:06 y 03:46:28, con prevención de hrs. 02:27:15, 02:27:39 y 02:28:03) correspondientes a las tres (3) denuncias disciplinarias autónomas instauradas ante el Consejo de la Magistratura de Chuquisaca bajo los Artículos 187 numeral 16, 188 Parágrafo I numeral 12 y 187 numeral 14 de la Ley N° 025.<br/>"
         "<b>QUINTO (REMISIÓN OBLIGATORIA DE ANTECEDENTES AL MINISTERIO PÚBLICO).—</b> En cumplimiento imperativo del Artículo 154 Parágrafo III de la Ley N° 439 y del Artículo 188 Parágrafo II de la Ley N° 025, se disponga la remisión de copias legalizadas al Ministerio Público por los indicios fehacientes de Manipulación Informática (Art. 363 bis CP), Alteración de Datos Informáticos (Art. 363 ter CP), Supresión de Documento Público (Art. 202 CP), Falsedad Material e Ideológica (Arts. 198 y 199 CP) y Prevaricato (Art. 173 CP)."),
        ("p",
         "<b>OTROSÍ PRIMERO (AUDITORÍA FORENSE DE LOGS INMUTABLES DEL SERVIDOR SIREJ).—</b> Al amparo del Artículo 144 Parágrafo II de la Ley N° 439 y de la Ley N° 164, solicito oficiar a la Jefatura Departamental de Servicios Informáticos del TDJ de Chuquisaca y a la Dirección Nacional de Informática del Consejo de la Magistratura (servidor <i>ojsirejch.oj.gob.bo</i>) para que remitan reporte certificado de logs inmutables (usuario, IP, fecha, hora, minuto, segundo y peso en bytes) de los operadores OVG00, RCC00, AICM0, PFRG1 y MGAR0 en el NUREJ 10110331 entre el 01/04/2026 y el 28/11/2026, certificando los cinco archivos en 0 bytes, la modificación del Cargo 18316833 y la inexistencia del Decreto de 18/11/2026 y del Auto de 27/11/2026 en la tabla de actuados.<br/>"
         "<b>OTROSÍ SEGUNDO (ACOMPAÑA PRUEBA DOCUMENTAL E INFORMÁTICA PRECONSTITUIDA CON VERIFICACIÓN QR Y HASH SHA-256).—</b> Adjunto en calidad de prueba preconstituida (Art. 180.I CPE, Art. 78 Ley N° 164 y SCP 0114/2025-S2): 1) Certificado SEPREC N° 1176350/2026 (QR: GX5X12Y891), Poder N° 224/2026 (QR: F37moRvsfJC2) y Auto de Vista Firme N° 131/2026 de 02/09/2026; 2) Capturas forenses del volcado de 303 PDFs SIREJ Web acreditando los 5 archivos en 0 bytes, las 9 plantillas en blanco y los cargos ausentes; 3) Boletas físicas originales con código de barras de los Cargos SIREJ N° 18316833 (PFRG1 F:6 D:1), N° 18545685 (12/11/2026), N° 18551905 (13/11/2026 F:12 D:31) y N° 18597483 (24/11/2026 F:4 D:97); 4) Auto de 10/11/2026 (&gt;415 fs.), Decreto de 13/11/2026 y Nota de recepción actuarial de 18/11/2026 a Fs. 131; 5) Cortes horarios SIREJ de 27/11/2026 (12:32 vs. noche), Boletas 129, 133 y 134, Decreto de 24/09/2026 (fs. 1829-1840), Auto de 16/06/2026 («Fernanda Salzar Serrano»), Decreto de 27/11/2026 hrs. 12:48:02 sin Juzgado ni NUREJ, Memorial adverso sin firma de Marcela Vargas (17-18/11/2026) y Auto s/n de 27/11/2026; y 6) Boletas Oficiales SIREJ impresas hoy 28/11/2026 (Hojas 1, 2 y 3 con rótulo y hash SHA-256) de las tres denuncias disciplinarias ante el Consejo de la Magistratura.<br/>"
         "<b>OTROSÍ TERCERO (FRANQUEO DE COPIAS LEGALIZADAS DE DECLARACIÓN JURADA COMO PRUEBA TRASLADADA).—</b> Solicito que por Secretaría se extiendan copias legalizadas de la Declaración Jurada Voluntaria con huella dactilar de Fernanda Salazar Serrano de 10 de julio de 2024 cursante en los anexos del Cargo SIREJ N° 18551905 y del Dossier Cargo N° 18597483, a efectos de su producción como prueba trasladada conforme al Artículo 147 de la Ley N° 439 en las causas conexas pertinentes.<br/>"
         "<b>OTROSÍ CUARTO (DOMICILIO PROCESAL FÍSICO Y TELEMÁTICO VINCULANTE Y AUTORIZACIÓN EN VENTANILLA).—</b> Señalo domicilio procesal físico en Calle Colón N° 526, Planta Baja, Oficina N° 1 de la ciudad de Sucre, y ratifico como domicilio telemático obligatorio el Buzón Judicial Hermes/SIREJ del Abogado Patrocinante RPA N° 5571820JCSG, mi Buzón de Ciudadanía Digital vinculado a la C.I. N° 1115682 CH. y la línea oficial de WhatsApp +591 69674560 (Ley N° 164 y Ley N° 1080), autorizando a Iván Luna Arias (C.I. N° 5632989 CH.) y/o Marvin Gilmar Medrano Chamoso (C.I. N° 12740296) para el seguimiento y recojo de recaudos o copias en barandilla.<br/><br/>"
         "Será Justicia.<br/>Sucre, 28 de noviembre de 2026."),
    ]
    return {
        "cintilla": cintilla,
        "box_top": box_top,
        "membrete": membrete,
        "dest": header_dest,
        "mirror_note": mirror_note,
        "ficha": ficha,
        "suma": suma,
        "exordio": exordio,
        "sections": sections,
    }


def get_memorial_II_items() -> dict:
    cintilla = "FISCALÍA CHUQUISACA · QUERELLA PENAL ART. 363 BIS CP Y PREVARICATO (NUREJ 10110331)"
    box_top = "MINISTERIO PÚBLICO · FISCALÍA DEPARTAMENTAL DE CHUQUISACA · QUERELLA PENAL AUTÓNOMA (ART. 363 BIS CP Y CONEXOS)"
    membrete = (
        "<b>CONSORCIO JURÍDICO CORPORATIVO \"ELEUSIS ICONO\" &amp; \"PANACEA ICONO\"</b><br/>"
        "DEFENSA PENAL ESTRATÉGICA Y AUDITORÍA FORENSE DIGITAL<br/>"
        "Calle Colón N° 526, Planta Baja, Oficina N° 1 — Sucre, Bolivia"
    )
    dest = "SEÑOR FISCAL DEPARTAMENTAL DE CHUQUISACA Y/O SEÑOR FISCAL DE MATERIA ESPECIALIZADO EN DELITOS DE CORRUPCIÓN PÚBLICA EN TURNO DE LA CAPITAL (SUCRE).—"
    ficha = (
        "• <b>VÍA PROCESAL:</b> Denuncia y Querella Penal de Acción Pública (Arts. 284 y 290 del Código de Procedimiento Penal; Art. 184 Parágrafo II de la Ley N° 025; Ley N° 004 y Ley N° 1390).<br/>"
        "• <b>QUERELLANTE Y VÍCTIMA DIRECTA:</b> Dr. Ignacio Pastor Tapia Vargas (C.I. N° 1115682 CH.).<br/>"
        "• <b>DENUNCIADAS Y QUERELLADAS:</b> 1) Dra. Olga Valda Guzmán (Jueza de Partido 4° del Trabajo y Seguridad Social de Sucre — Usuaria SIREJ: OVG00); 2) Abg. Carla A. Ramírez Sánchez (Secretaria del Juzgado de Partido 4° del Trabajo y Seguridad Social de Sucre — Usuaria SIREJ: RCC00); y 3) Coautores, cómplices o partícipes que resultaren identificados en los logs de auditoría del módulo «Secretaria-AICM0».<br/>"
        "• <b>DELITOS EN CONCURSO REAL E IDEAL (ARTS. 44 Y 45 CP):</b> Manipulación Informática (Art. 363 bis CP), Alteración, Acceso y Uso Indebido de Datos Informáticos (Art. 363 ter CP), Supresión o Destrucción de Documento Público (Art. 202 CP), Falsedad Material e Ideológica Agravada en Instrumento Público (Arts. 198 y 199 párrafo segundo CP), Prevaricato (Art. 173.I y III CP), Resoluciones Contrarias a la Constitución y a las Leyes (Art. 153 CP), Incumplimiento de Deberes (Art. 154 CP), Negativa o Retardo de Justicia (Art. 177 CP) y Obstrucción de la Justicia (Art. 32 Ley N° 004)."
    )
    suma = (
        "<b>SUMA:</b><br/>"
        "INTERPONE DENUNCIA Y QUERELLA PENAL DE ORDEN PÚBLICO POR MANIPULACIÓN INFORMÁTICA DEL SISTEMA JUDICIAL SIREJ (CINCO MEMORIALES DEFENSIVOS VACIADOS EN CERO BYTES, ALTERACIÓN DE OPERADOR RECEPTOR DE PLATAFORMA, OCULTAMIENTO DE RECURSOS Y RESOLUCIONES FANTASMA), MUTILACIÓN DE ~285 FOJAS EN TESTIMONIO DE ALZADA, ASIMETRÍA PROCESAL SOBRE DOCE ESCRITOS ADVERSOS SIN FIRMA DE PARTE Y EMISIÓN DE AUTO EN BLANCO S/N DE 27/11/2026 ORDENANDO ALLANAMIENTO EN DIRECCIÓN FALSA CON COMPETENCIA SUSPENDIDA; ACOMPAÑA PRUEBAS PRECONSTITUIDAS Y BOLETAS SIREJ DE 28/11/2026; SOLICITA CONGELAMIENTO Y EXTRACCIÓN FORENSE DE LOGS DEL SERVIDOR SIREJ, INSPECCIÓN OCULAR CON SECUESTRO PREVENTIVO DEL LIBRO DE TOMAS DE RAZÓN Y CERTIFICACIÓN FISCAL DE PREJUDICIALIDAD PENAL (ART. 400.II CPC).— OTROSÍES.—"
    )

    sections = [
        ("h", "I. IDENTIFICACIÓN DEL QUERELLANTE Y DOMICILIOS (ART. 290 NUMS. 1 Y 2 CPP)"),
        ("p",
         "<b>DR. IGNACIO PASTOR TAPIA VARGAS</b>, mayor de edad, hábil por derecho, de nacionalidad boliviana, Médico Cirujano Plástico (Mat. Prof. N° T-677), con Cédula de Identidad N° 1115682 CH., con domicilio real en Condominio Bancario, Lote A-4, Casa N° 103, Zona Bajo Tucsupaya y domicilio procesal en Calle Colón N° 526, Planta Baja, Oficina N° 1 de esta ciudad de Sucre, Buzón de Ciudadanía Digital activo C.I. N° 1115682 (Ecosistema Justicia Libre) y línea telemática WhatsApp +591 69674560; compareciendo en calidad de víctima y querellante por derecho propio (Artículos 11, 76 numeral 1, 78, 284 y 290 del Código de Procedimiento Penal, modificado por Ley N° 1173 y Ley N° 1226), asistido por mi Abogado Patrocinante <b>Dr. Julio César Saavedra Gonzales</b> (RPA N° 5571820JCSG, ICACH N° 4582), ante su Autoridad Fiscal expongo y formulo querella criminal:"),

        ("h", "II. INDIVIDUALIZACIÓN DE LAS SINDICADAS Y LUGAR DE FUNCIONES (ART. 290 NUM. 4 CPP)"),
        ("p",
         "1. <b>DRA. OLGA VALDA GUZMÁN</b>, mayor de edad, Jueza del Juzgado de Partido Cuarto de Trabajo, Seguridad Social, Administrativo, Coactivo Fiscal y Tributario de la Capital (operadora del sistema SIREJ bajo usuario «<b>OVG00</b>»), con domicilio laboral en el Edificio del Tribunal Departamental de Justicia de Chuquisaca (Calle Bolívar / Av. Venezuela, Sucre).<br/>"
         "2. <b>ABG. CARLA A. RAMÍREZ SÁNCHEZ</b>, mayor de edad, Secretaria Abogada y custodia legal del expediente físico, libros y módulo informático local del mismo Juzgado de Partido Cuarto del Trabajo de Sucre (operadora del sistema SIREJ bajo usuario «<b>RCC00</b>»), con idéntico domicilio laboral en esta ciudad de Sucre; ampliable de oficio contra quien operó la credencial «Secretaria-AICM0» según bitácora del servidor judicial."),

        ("h", "III. RELACIÓN CIRCUNSTANCIADA Y CRONOLÓGICA DE LOS HECHOS DELICTIVOS (ART. 290 NUM. 4 CPP)"),
        ("p",
         "Dentro de la Causa Social N° 30/21 (registro informático <b>NUREJ 10110331</b>) seguida por Marcela Ivonne Vargas Vargas ante el Juzgado 4° del Trabajo de Sucre —proceso girado irregularmente contra el rótulo inexistente «Clínica Vaser Lipo Center» pese a que la única entidad societaria real es VASER LIPO CENTER S.R.L. (Matrícula SEPREC y NIT N° 183728027, QR: GX5X12Y891), de la cual me desvinculé como representante legal en abril de 2019 quedando únicamente como socio cuotista protegido por el Artículo 195 del Código de Comercio y por la Cosa Juzgada del Auto de Vista N° 131/2026 de 02/09/2026—, las sindicadas ejecutaron durante la gestión 2026 y con consumación agravada entre el 10 y el 27 de noviembre de 2026 una operación concertada de sabotaje informático, falsedad documental, cercenamiento físico de fojas y prevaricato:"),
        ("p",
         "<b>HECHO PRIMERO (Manipulación informática del servidor SIREJ, vaciado en 0 bytes y alteración de cargo de Plataforma — Arts. 363 bis y 363 ter CP):</b> A fin de anular materialmente mi defensa e impedir que el Tribunal de Alzada revise mis descargos con código QR, desde el módulo local del Juzgado 4° del Trabajo se alteró el procesamiento y almacenamiento de datos del expediente electrónico NUREJ 10110331 en el servidor SIREJ:<br/>"
         "a) Cinco (5) archivos PDF correspondientes a escritos e informes de mi defensa (Cargos N° 17529462 de 14/04/2026, N° 17706840 de 15/05/2026, N° 18304673 de 16/09/2026 y dos registros del Cargo N° 18316833 de 18/09/2026 hrs. 10:52:21) fueron subidos vaciados en <b>CERO BYTES (0 B)</b>, inutilizando por completo su lectura electrónica, mientras el 100 % de los doce (12) memoriales de los abogados de la parte contraria (todos sin firma de la demandante Marcela Vargas) fueron digitalizados completos;<br/>"
         "b) En el Cargo SIREJ N° 18316833 de 18/09/2026 (hrs. 10:52:21), cuya boleta física original con código de barras acredita recepción en Plataforma Sucre por el operador «PFRG1» con seis fojas y un anexo («F:6 D:1»), se alteró informáticamente el origen de recepción a «Secretaria-AICM0» sustituyendo el documento por archivos de 0 bytes;<br/>"
         "c) Se cargaron nueve (9) archivos PDF en blanco con cero caracteres de texto (decretos de 789 bytes y notificaciones 107, 108, 109, 120 y 121 de 912 bytes) y se suprimieron de la vista de actuados los recursos suspensivos y pagos de recaudos de la defensa (Cargos SIREJ N° 18260472, N° 18545685 de 12/11/2026, N° 18551905 de 13/11/2026 F:12 D:31, N° 18597483 de 24/11/2026 F:4 D:97 y envío SIREJ-WEB 10B de 27/11/2026 hrs. 06:49:14); y<br/>"
         "d) Entre las 12:32 y la noche del 27 de noviembre de 2026 se manipuló la tabla del portal oficial SIREJ haciendo aparecer recién en la noche el escrito adverso N° 18567312, habiéndose generado además las Boletas *10110331-129* (19/11/2026) y *10110331-133/134* (27/11/2026) sobre un supuesto «DECRETO 18-11-2026» y un «AUTO 27-11-2026» totalmente inexistentes en los 406 actuados del sistema SIREJ."),
        ("p",
         "<b>HECHO SEGUNDO (Mutilación de ~285 fojas en el Testimonio de Apelación y falsedad ideológica en decretos y autos en blanco — Arts. 198, 199 y 202 CP):</b> Pese a que el Auto de 10 de noviembre de 2026 ordenó fraccionar Testimonio de Apelación con más de cuatrocientas quince (&gt;415) fojas especificadas (fs. 3-18, 88-97, 265-270, 709-722, 1297-1300 y 1035-1406) y esta parte pagó los recaudos en 17 horas (Cargo SIREJ N° 18545685 de 12/11/2026), el 16 de noviembre de 2026 la Secretaria sindicada Abg. Carla A. Ramírez Sánchez (RCC00) remitió a la Sala Social Primera un Testimonio cercenado de solo ciento treinta y un fojas (Fs. 131, certificado el 18/11/2026), ocultando y suprimiendo ~285 fojas donde obraban los certificados QR del SEPREC y mis recursos. Simultáneamente, la Jueza Dra. Olga Valda Guzmán insertó declaraciones falsas en documentos públicos (Decreto de 24/09/2026 con fojas ficticias «fs. 1829-1840» y Decreto de 13/11/2026) aseverando que «no se evidencia la adjunción de documentación alguna» cuando los certificados SEPREC QR (Cargo 18334605) y el Poder N° 224/2026 (Cargo 18383489) ya obraban escaneados, y emitió diez (10) Autos con número en blanco sin registro en el Libro de Tomas de Razón, además del Decreto de 27/11/2026 (hrs. 12:48:02) con los campos «JUZGADO» y «NUREJ» en blanco, negándose Secretaría a expedir la certificación del Libro de Tomas de Razón ordenada desde el 13/11/2026."),
        ("p",
         "<b>HECHO TERCERO (Asimetría dolosa sobre 12 escritos sin firma de la actora y Prevaricato sin competencia ordenando allanamiento en dirección falsa el 27/11/2026 — Arts. 153, 154, 173 y 177 CP y Art. 32 Ley 004):</b> Mientras las sindicadas silenciaron mis apelaciones y oposiciones (Cargos N° 17662089 de 07/05/2026, N° 18311141 de 17/09/2026 y durante 14 días el Recurso suspensivo Cargo N° 18551905 de 13/11/2026) y entregaron a la policía el Mandamiento N° 32/2026 antes de 24 horas de notificado (12/11/2026 tras notificación de 11/11/2026 hrs. 16:06), tramitaron con celeridad ilícita doce (12) escritos sin firma de la demandante Marcela Ivonne Vargas Vargas (en violación de los Arts. 69.I y 72 CPC) y, el 27 de noviembre de 2026, la Jueza Dra. Olga Valda Guzmán —estando su competencia legalmente suspendida por el Artículo 254 Parágrafo III del CPC y radicada y sorteada la alzada en la Sala Social Primera desde el 18 y 20 de noviembre de 2026— dictó clandestinamente fuera de SIREJ un Auto en blanco s/n ordenando Mandamiento de Apremio con allanamiento domiciliario y habilitación de días y horas inhábiles sobre una numeración falsa («Calle Colón N° 2056», siendo el domicilio SEPREC Calle Colón N° 526) contra un socio cuotista amparado por el Artículo 195 del Código de Comercio y el Auto de Vista Firme N° 131/2026."),

        ("h", "IV. SUBSUNCIÓN TÍPICA PENAL EN CONCURSO REAL E IDEAL (ARTS. 44 Y 45 CP)"),
        ("p",
         "Las conductas descritas se subsumen objetiva y dolosamente en: <b>1) Manipulación Informática y Alteración y Uso Indebido de Datos Informáticos (Artículos 363 bis y 363 ter del Código Penal)</b>, por adulterar la indexación del servidor SIREJ, vaciar en 0 bytes cinco memoriales defensivos, alterar el operador receptor PFRG1 a Secretaria-AICM0 y ocultar resoluciones y cargos para torcer el resultado procesal; <b>2) Supresión o Destrucción de Documento Público (Artículo 202 CP)</b>, por cercenar ~285 fojas del Testimonio de Apelación ordenado a &gt;415 fojas reduciéndolo a Fs. 131; <b>3) Falsedad Material y Falsedad Ideológica Agravada por Funcionario Público (Artículos 198 y 199 párrafo segundo CP)</b>, por insertar en decretos judiciales negaciones falsas sobre documentos QR escaneados, inventar fojas ficticias (fs. 1829-1840) y emitir diez autos sin asiento en Toma de Razón y decretos sin Juzgado ni NUREJ; y <b>4) Prevaricato, Resoluciones Contrarias a la Constitución y a las Leyes, Incumplimiento de Deberes, Negativa o Retardo de Justicia y Obstrucción de la Justicia (Artículos 173 Parágrafos I y III, 153, 154 y 177 CP, y Artículo 32 de la Ley N° 004, mod. por Ley N° 1390; SCP 0995/2016-S3 y AS 438/2019-RRC)</b>, al dictar orden coercitiva de allanamiento domiciliario contra texto expreso de los Artículos 25.I y 122 de la CPE, Artículos 69.I, 72 y 254.III del CPC y Artículo 195 del Código de Comercio."),

        ("h", "V. OFRECIMIENTO DE PRUEBA Y DILIGENCIAS INVESTIGATIVAS URGENTES (ART. 290 NUMS. 5 Y 6 CPP)"),
        ("p",
         "Acompaño en calidad de prueba documental e informática lícitamente obtenida (Art. 216 CPP, Art. 78 Ley N° 164 y Ley N° 1080): 1) Certificado SEPREC N° 1176350/2026 (QR: GX5X12Y891), Poder N° 224/2026 (QR: F37moRvsfJC2) y Auto de Vista Firme N° 131/2026; 2) Capturas forenses del volcado de 303 PDFs SIREJ Web (5 archivos en 0 bytes, 9 PDFs vacíos y recursos borrados); 3) Boletas físicas originales con código de barras Cargos N° 18316833 (PFRG1 F:6 D:1), N° 18545685, N° 18551905 (F:12 D:31, incluyendo Ejecutoria de Sobreseimiento CUD 101102012300920 de 12/10/2026, Resolución Fiscal CUD 101102012600364 y Declaración Jurada de Fernanda Salazar Serrano de 10/07/2024) y N° 18597483 (F:4 D:97); 4) Auto de 10/11/2026 (&gt;415 fs.), Decreto de 13/11/2026 y Nota de recepción en Sala Social de 18/11/2026 a Fs. 131; 5) Cortes horarios SIREJ de 27/11/2026 (12:32 vs. noche), Boletas 129, 133 y 134, Auto de 16/06/2026 («Fernanda Salzar Serrano»), Decreto de 24/09/2026 (fs. 1829-1840), Decreto de 27/11/2026 12:48:02 en blanco, Memorial sin firma de Marcela Vargas de 17-18/11/2026 y Auto en blanco s/n de allanamiento de 27/11/2026; y 6) Las seis (6) Boletas Oficiales SIREJ entregadas e impresas hoy 28 de noviembre de 2026 (con rótulo y hash SHA-256: Hojas 1 a 3 definitivas de hrs. 03:45:43, 03:46:06 y 03:46:28 y Hojas 4 a 6 de prevención) ante el Consejo de la Magistratura."),

        ("h", "VI. PETITORIO PENAL CONCRETO"),
        ("p",
         "Por lo expuesto, al amparo de los Artículos 24, 115 y 225 de la CPE, Artículos 284, 289, 290 y 300 del CPP, Ley N° 260 y Ley N° 004, <b>SOLICITO A SU AUTORIDAD FISCAL</b>:"),
        ("p",
         "<b>PRIMERO.— ADMITIR</b> la presente Denuncia y Querella Penal e informar el inicio de investigaciones al Juez de Instrucción Anticorrupción en Turno dentro de las veinticuatro (24) horas de ley contra la <b>Dra. Olga Valda Guzmán</b> y la <b>Abg. Carla A. Ramírez Sánchez</b> por los delitos de Manipulación Informática (Art. 363 bis CP), Alteración de Datos Informáticos (Art. 363 ter CP), Supresión de Documento Público (Art. 202 CP), Falsedad Material e Ideológica (Arts. 198 y 199 CP), Prevaricato (Art. 173 CP), Resoluciones Contrarias a la CPE y las Leyes (Art. 153 CP), Incumplimiento de Deberes (Art. 154 CP), Negativa o Retardo de Justicia (Art. 177 CP) y Obstrucción de la Justicia (Art. 32 Ley N° 004).<br/>"
         "<b>SEGUNDO (CONGELAMIENTO Y EXTRACCIÓN PERICIAL DE LOGS SIREJ).—</b> Emitir en el día Requerimiento Fiscal Conminatorio (Art. 218 CPP y Art. 14 Ley N° 004) a la Jefatura Departamental de Servicios Informáticos del TDJ de Chuquisaca y a la Dirección Nacional de Informática del Consejo de la Magistratura para el congelamiento, copia espejo forense y entrega de los logs de base de datos del servidor <i>ojsirejch.oj.gob.bo</i> sobre el NUREJ 10110331 (usuarios OVG00, RCC00, AICM0, PFRG1 y MGAR0) con designación de perito informático del IDIF.<br/>"
         "<b>TERCERO (REGISTRO E INSPECCIÓN OCULAR CON SECUESTRO DEL LIBRO DE TOMAS DE RAZÓN).—</b> Disponer inspección ocular inmediata en Secretaría del Juzgado 4° del Trabajo de Sucre para verificar físicamente las fojas reales del expediente NUREJ 10110331 y proceder al secuestro o extracción de copias autenticadas en el acto del Libro de Tomas de Razón de la gestión 2026 respecto a los diez autos sin numeración."),
        ("p",
         "<b>OTROSÍ PRIMERO (CERTIFICACIÓN Y OFICIO FISCAL URGENTE DE PREJUDICIALIDAD PENAL — ART. 400.II CPC).—</b> Habiéndose abierto persecución penal sobre la autenticidad informática y falsedad material e ideológica de los actuados de ejecución de la Causa N° 30/21 (NUREJ 10110331), solicito franquear en el día Certificación de Inicio de Investigación y librar Oficio Fiscal Directo a la Sala Social y Administrativa Primera de Chuquisaca a los fines de suspensión previstos en el Artículo 400 Parágrafo II del Código Procesal Civil y Artículo 1289 Parágrafo II del Código Civil.<br/>"
         "<b>OTROSÍ SEGUNDO (MEDIDAS DE PROTECCIÓN CONTRA REPRESALIAS Y DOMICILIO TELEMÁTICO).—</b> Al amparo del Artículo 17 de la Ley N° 004 y Artículo 22 de la Ley N° 974, solicito medidas de protección a favor del suscrito querellante frente a la orden ilegal de allanamiento librada sin competencia el 27/11/2026, señalando domicilio procesal en Calle Colón N° 526, Planta Baja, Oficina N° 1 de Sucre, Buzón de Ciudadanía Digital / Justicia Libre C.I. N° 1115682 CH. (y RPA N° 5571820JCSG) y línea oficial WhatsApp +591 69674560.<br/><br/>"
         "Será Justicia.<br/>Sucre, 28 de noviembre de 2026."),
    ]
    return {
        "cintilla": cintilla,
        "box_top": box_top,
        "membrete": membrete,
        "dest": dest,
        "mirror_note": "",
        "ficha": ficha,
        "suma": suma,
        "exordio": "",
        "sections": sections,
    }


def render_memorial_pdf_bytes(spec: dict, sig_tapia: Path, sig_abog: Path, role_tapia_lbl: str) -> bytes:
    styles = getSampleStyleSheet()
    st_mem = ParagraphStyle("MM", parent=styles["Normal"], fontName="Times-Bold", fontSize=10.0, leading=13.0, alignment=TA_CENTER)
    st_box = ParagraphStyle("BX", parent=styles["Normal"], fontName="Times-Bold", fontSize=11.4, leading=14.4, alignment=TA_CENTER)
    st_dest = ParagraphStyle("DT", parent=styles["Normal"], fontName="Times-Bold", fontSize=12.2, leading=15.5, alignment=TA_LEFT, spaceBefore=6, spaceAfter=3)
    st_mir = ParagraphStyle("MR", parent=styles["Normal"], fontName="Times-Bold", fontSize=10.4, leading=13.2, alignment=TA_CENTER, spaceAfter=6)
    st_ficha = ParagraphStyle("FC", parent=styles["Normal"], fontName="Times-Roman", fontSize=10.8, leading=14.0, alignment=TA_JUSTIFY)
    st_suma = ParagraphStyle("SM", parent=styles["Normal"], fontName="Times-Bold", fontSize=11.2, leading=14.6, alignment=TA_JUSTIFY)
    st_h2 = ParagraphStyle("H2", parent=styles["Normal"], fontName="Times-Bold", fontSize=11.5, leading=14.4, alignment=TA_LEFT)
    st_body = ParagraphStyle("BD", parent=styles["Normal"], fontName="Times-Roman", fontSize=12.5, leading=16.5, alignment=TA_JUSTIFY, spaceAfter=6)
    st_sig = ParagraphStyle("SG", parent=styles["Normal"], fontName="Times-Bold", fontSize=10.0, leading=12.8, alignment=TA_CENTER)

    def make_box(html_txt: str, st_p: ParagraphStyle, bg: str = "#EFEFEF", brd: float = 0.75) -> Table:
        return Table(
            [[Paragraph(html_txt, st_p)]],
            colWidths=[15.0 * cm],
            style=TableStyle([
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor(bg)),
                ("BOX", (0, 0), (-1, -1), brd, colors.black),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ("LEFTPADDING", (0, 0), (-1, -1), 7),
                ("RIGHTPADDING", (0, 0), (-1, -1), 7),
            ]),
        )

    story = [
        make_box(spec["membrete"], st_mem, bg="#FFFFFF", brd=0.6),
        Spacer(1, 5),
        make_box(spec["box_top"], st_box, bg="#EAEAEA", brd=1.0),
        Paragraph(spec["dest"], st_dest),
    ]
    if spec["mirror_note"]:
        story.append(Paragraph(spec["mirror_note"], st_mir))
    story.append(make_box(spec["ficha"], st_ficha, bg="#F8F8F8", brd=0.6))
    story.append(Spacer(1, 6))
    story.append(make_box(spec["suma"], st_suma, bg="#F2F2F2", brd=0.8))
    story.append(Spacer(1, 6))
    if spec["exordio"]:
        story.append(Paragraph(spec["exordio"], st_body))

    for kind, txt in spec["sections"]:
        if kind == "h":
            tbl_h = make_box(txt, st_h2, bg="#EAEAEA", brd=0.6)
            tbl_h.spaceBefore = 7
            tbl_h.spaceAfter = 5
            story.append(tbl_h)
        else:
            story.append(Paragraph(txt, st_body))

    firmas_tbl = KeepTogether([
        Spacer(1, 8),
        Table(
            [
                [rl_img_fit(sig_tapia, 5.4 * cm, 2.3 * cm), rl_img_fit(sig_abog, 5.6 * cm, 2.3 * cm)],
                [
                    Paragraph(role_tapia_lbl, st_sig),
                    Paragraph("DR. JULIO CÉSAR SAAVEDRA GONZALES<br/>ABOGADO PATROCINANTE<br/>RPA N° 5571820JCSG — ICACH N° 4582", st_sig),
                ],
            ],
            colWidths=[7.5 * cm, 7.5 * cm],
            style=TableStyle([
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, 0), "BOTTOM"),
                ("LINEABOVE", (0, 1), (-1, 1), 0.65, colors.black),
                ("TOPPADDING", (0, 1), (-1, 1), 4),
            ]),
        ),
    ])
    story.append(firmas_tbl)

    buf = io.BytesIO()
    on_f, on_l = make_on_page(spec["cintilla"])
    SimpleDocTemplate(
        buf,
        pagesize=A4,
        topMargin=5.0 * cm,
        bottomMargin=3.0 * cm,
        leftMargin=3.0 * cm,
        rightMargin=3.0 * cm,
        title=spec["cintilla"],
    ).build(story, onFirstPage=on_f, onLaterPages=on_l)
    return buf.getvalue()


def assemble_pdf_with_anexos(
    mem_bytes: bytes,
    anexos: list[tuple[str, str, list[tuple[Path, int | None]]]],
    scale: float,
    quality: int,
) -> tuple[bytes, int, int]:
    wr = PdfWriter()
    mem_r = PdfReader(io.BytesIO(mem_bytes))
    mem_pages = len(mem_r.pages)
    for pg in mem_r.pages:
        wr.add_page(pg)

    anx_pages = 0
    for idx_a, (anx_tit, anx_desc, anx_files) in enumerate(anexos, start=1):
        sep_b = make_separator_page(f"SEPARADOR PROBATORIO {idx_a:02d}", anx_tit, anx_desc)
        wr.add_page(PdfReader(io.BytesIO(sep_b)).pages[0])
        anx_pages += 1
        for fp, max_p in anx_files:
            anx_pages += append_pdf_as_gray_a4(wr, fp, max_pages=max_p, scale=scale, quality=quality)

    out_b = io.BytesIO()
    wr.write(out_b)
    return out_b.getvalue(), mem_pages, anx_pages


def build_docx_file(
    out_docx: Path,
    spec: dict,
    sig_tapia: Path,
    sig_abog: Path,
    role_tapia_lbl: str,
    anexos: list[tuple[str, str, list[tuple[Path, int | None]]]],
) -> None:
    d = docx.Document()
    sec = d.sections[0]
    sec.page_width = DocxCm(21.0)
    sec.page_height = DocxCm(29.7)
    sec.top_margin = DocxCm(5.0)
    sec.bottom_margin = DocxCm(3.0)
    sec.left_margin = DocxCm(3.0)
    sec.right_margin = DocxCm(3.0)
    sec.different_first_page_header_footer = True

    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rh = hdr.add_run(spec["cintilla"])
    rh.bold = True
    rh.font.name = "Times New Roman"
    rh.font.size = DocxPt(9.0)
    rh.font.color.rgb = RGBColor(0, 0, 0)

    def add_p(txt: str, bold: bool = False, italic: bool = False, size: float = 12.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
        p = d.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_after = DocxPt(6)
        r = p.add_run(txt)
        r.bold = bold
        r.italic = italic
        r.font.name = "Times New Roman"
        r.font.size = DocxPt(size)
        r.font.color.rgb = RGBColor(0, 0, 0)
        return p

    def add_box(txt: str, bold: bool = True, size: float = 11.2, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
        t = d.add_table(rows=1, cols=1)
        t.style = "Table Grid"
        p0 = t.rows[0].cells[0].paragraphs[0]
        p0.alignment = align
        r0 = p0.add_run(strip_html(txt))
        r0.bold = bold
        r0.font.name = "Times New Roman"
        r0.font.size = DocxPt(size)
        r0.font.color.rgb = RGBColor(0, 0, 0)

    add_box(spec["membrete"], bold=True, size=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_box(spec["box_top"], bold=True, size=11.5, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_p(spec["dest"], bold=True, size=12.5, align=WD_ALIGN_PARAGRAPH.LEFT)
    if spec["mirror_note"]:
        add_p(spec["mirror_note"], bold=True, size=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_box(spec["ficha"], bold=False, size=11.0, align=WD_ALIGN_PARAGRAPH.JUSTIFY)
    add_box(spec["suma"], bold=True, size=11.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY)
    if spec["exordio"]:
        add_p(strip_html(spec["exordio"]), size=12.5)

    for kind, txt in spec["sections"]:
        if kind == "h":
            add_p(strip_html(txt), bold=True, size=12.0, align=WD_ALIGN_PARAGRAPH.LEFT)
        else:
            add_p(strip_html(txt), size=12.5)

    ts = d.add_table(rows=2, cols=2)
    for idx_f, (sp, lbl) in enumerate([
        (sig_tapia, role_tapia_lbl),
        (sig_abog, "DR. JULIO CÉSAR SAAVEDRA GONZALES\nABOGADO PATROCINANTE\nRPA N° 5571820JCSG — ICACH N° 4582"),
    ]):
        pf = ts.rows[0].cells[idx_f].paragraphs[0]
        pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf.add_run().add_picture(str(sp), width=DocxCm(5.0))
        pl = ts.rows[1].cells[idx_f].paragraphs[0]
        pl.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rl = pl.add_run(strip_html(lbl))
        rl.bold = True
        rl.font.name = "Times New Roman"
        rl.font.size = DocxPt(9.8)

    for idx_a, (anx_tit, anx_desc, anx_files) in enumerate(anexos, start=1):
        d.add_page_break()
        add_p(f"SEPARADOR PROBATORIO {idx_a:02d} — {anx_tit}", bold=True, size=12.5, align=WD_ALIGN_PARAGRAPH.CENTER)
        add_p(anx_desc, italic=True, size=11.0, align=WD_ALIGN_PARAGRAPH.JUSTIFY)
        for fp, max_p in anx_files:
            if fp.suffix.lower() in (".jpg", ".jpeg", ".png"):
                im_g = ImageOps.autocontrast(ImageOps.exif_transpose(Image.open(fp)).convert("L"), cutoff=0.6)
                if max(im_g.size) > 1300:
                    sc = 1300.0 / max(im_g.size)
                    im_g = im_g.resize((int(im_g.width * sc), int(im_g.height * sc)), Image.Resampling.LANCZOS)
                jb = io.BytesIO()
                im_g.save(jb, format="JPEG", quality=60, optimize=True)
                jb.seek(0)
                pi = d.add_paragraph()
                pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
                pi.add_run().add_picture(jb, width=DocxCm(14.5))
            else:
                pdf_d = pdfium.PdfDocument(str(fp))
                tot = len(pdf_d) if max_p is None else min(len(pdf_d), max_p)
                for i in range(tot):
                    im_g = ImageOps.autocontrast(pdf_d[i].render(scale=1.35).to_pil().convert("L"), cutoff=0.6)
                    jb = io.BytesIO()
                    im_g.save(jb, format="JPEG", quality=58, optimize=True)
                    jb.seek(0)
                    pi = d.add_paragraph()
                    pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    pi.add_run().add_picture(jb, width=DocxCm(14.5))
                pdf_d.close()

    out_docx.parent.mkdir(parents=True, exist_ok=True)
    d.save(str(out_docx))


def main() -> dict:
    for d in (RED_DIR, UNICA_DIR, MIRROR_MASTER_DIR, OUT_WORK_DIR, TMP_DIR):
        d.mkdir(parents=True, exist_ok=True)

    sig_tapia = clean_crisp_signature_png(FIRMAS_DIR / "firma_ignacio_limpia.png", TMP_DIR / "sig_tapia_crisp.png", despeckle=False)
    sig_abog = clean_crisp_signature_png(FIRMAS_DIR / "firma_abogado_limpia.png", TMP_DIR / "sig_abog_crisp.png", despeckle=False)
    anexos = build_anexos_list()

    paquetes = [
        (
            "09",
            "09_ENVIAR_A_LA_SALA_SOCIAL_PRIMERA_CHUQUISACA__NUREJ_10110331__MEMORIAL_I_INCIDENTE_MANIPULACION_INFORMATICA_MUTILACION_Y_SUSPENSION_FIRMADO_CON_PRUEBAS_A4",
            get_memorial_I_items(es_espejo_j4=False),
            "DR. IGNACIO PASTOR TAPIA VARGAS<br/>C.I. N° 1115682 CH. — Mat. T-677<br/>DEFENSA MATERIAL Y TÉCNICA",
        ),
        (
            "10",
            "10_ENVIAR_AL_JUZGADO_4_TRABAJO_SUCRE__NUREJ_10110331__MEMORIAL_I_ESPEJO_INCIDENTE_MANIPULACION_INFORMATICA_MUTILACION_Y_SUSPENSION_FIRMADO_CON_PRUEBAS_A4",
            get_memorial_I_items(es_espejo_j4=True),
            "DR. IGNACIO PASTOR TAPIA VARGAS<br/>C.I. N° 1115682 CH. — Mat. T-677<br/>DEFENSA MATERIAL Y TÉCNICA",
        ),
        (
            "11",
            "11_ENVIAR_A_LA_FISCALIA_DEPARTAMENTAL_CHUQUISACA__JUSTICIA_LIBRE__MEMORIAL_II_QUERELLA_PENAL_MANIPULACION_INFORMATICA_ART_363_BIS_PREVARICATO_FIRMADO_CON_PRUEBAS_A4",
            get_memorial_II_items(),
            "DR. IGNACIO PASTOR TAPIA VARGAS<br/>C.I. N° 1115682 CH. — QUERELLANTE",
        ),
    ]

    resultados = {}
    for cod, base_name, spec, role_lbl in paquetes:
        mem_bytes = render_memorial_pdf_bytes(spec, sig_tapia, sig_abog, role_lbl)

        pdf_bytes, mem_p, anx_p = assemble_pdf_with_anexos(mem_bytes, anexos, scale=1.55, quality=62)
        if len(pdf_bytes) / (1024 * 1024) >= 8.95:
            pdf_bytes, mem_p, anx_p = assemble_pdf_with_anexos(mem_bytes, anexos, scale=1.35, quality=52)
        if len(pdf_bytes) / (1024 * 1024) >= 8.95:
            pdf_bytes, mem_p, anx_p = assemble_pdf_with_anexos(mem_bytes, anexos, scale=1.20, quality=44)

        mb_pdf = len(pdf_bytes) / (1024 * 1024)
        if mb_pdf >= 9.4:
            raise RuntimeError(f"{base_name}.pdf supera 9.4 MB ({mb_pdf:.2f} MB)")

        p_unica_pdf = UNICA_DIR / f"{base_name}.pdf"
        p_roja_pdf = RED_DIR / f"{base_name}.pdf"
        p_mirror_pdf = MIRROR_MASTER_DIR / f"{base_name}.pdf"
        p_work_pdf = OUT_WORK_DIR / f"{base_name}.pdf"
        for dst in (p_unica_pdf, p_roja_pdf, p_mirror_pdf, p_work_pdf):
            dst.write_bytes(pdf_bytes)

        p_unica_docx = UNICA_DIR / f"{base_name}.docx"
        build_docx_file(p_unica_docx, spec, sig_tapia, sig_abog, role_lbl, anexos)
        p_mirror_docx = MIRROR_MASTER_DIR / f"{base_name}.docx"
        p_work_docx = OUT_WORK_DIR / f"{base_name}.docx"
        for dst_d in (p_mirror_docx, p_work_docx):
            shutil.copy2(p_unica_docx, dst_d)

        total_pages = len(PdfReader(io.BytesIO(pdf_bytes)).pages)
        resultados[cod] = {
            "pdf": str(p_unica_pdf),
            "roja_pdf": str(p_roja_pdf),
            "docx": str(p_unica_docx),
            "memorial_pages": mem_p,
            "anexos_pages": anx_p,
            "total_pages": total_pages,
            "pdf_mb": round(mb_pdf, 2),
            "docx_mb": round(p_unica_docx.stat().st_size / (1024 * 1024), 2),
        }
        print(
            f"[OK {cod}] {base_name} -> mem={mem_p}p + anex={anx_p}p = {total_pages}p A4 "
            f"| PDF: {mb_pdf:.2f} MB | DOCX: {resultados[cod]['docx_mb']:.2f} MB",
            flush=True,
        )

    (OUT_WORK_DIR / "MANIFIESTO_MEMORIALES_I_Y_II_28_NOV_2026.json").write_text(
        json.dumps(resultados, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    return resultados


if __name__ == "__main__":
    main()
