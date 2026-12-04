#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
actualizar_paquete_magistratura_asimetria_sirej_28_nov_2026.py

Analiza exhaustivamente el directorio de descarga directa del usuario:
  /Users/kuchimac/Desktop/bancos/sirej web/marcela 
(303 archivos descargados = 184 piezas base únicas: 35 memoriales/informes,
54 autos/decretos/planillas y 95 boletas de notificación)

Y COMPLEMENTA Y RECOMPILA en formato A4 estricto B/N y Escala de Grises
(Página 1: 5,0 cm margen superior libre; Páginas 2+: 4,6 cm; 3,0 cm laterales e
inferior; 12,5 pt justificado; CERO código 10110331 en títulos/SUMA/cabecera/petitorio)
tanto la PRIMERA DENUNCIA (01 - Secretaria) como las DENUNCIAS 02 y 03 (Jueza 4ª)
y la DENUNCIA 04 (Vocal Sala Social 1ª), más un DICTAMEN/MATRIZ FORENSE INTEGRAL
sobre la DISCREPANCIA, UNILATERALIDAD, ASIMETRÍA Y MANIPULACIÓN DEL SIREJ WEB
con tipificación exacta en los Artículos 186, 187 y 188 (I y II) de la Ley N° 025.
"""

from __future__ import annotations

import hashlib
import os
from pathlib import Path
from PIL import Image
from pypdf import PdfReader, PdfWriter

import construir_4_denuncias_magistratura_separadas_por_delito as base_gen

BASE_MASTER = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
WEB_MARCELA_DIR = Path("/Users/kuchimac/Desktop/bancos/sirej web/marcela ")
ROJA_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
OUT_DIR = BASE_MASTER / "07_PAQUETES_MAGISTRATURA_SEPARADOS_30_21_27_NOV_2026"
SOLO_DIR = OUT_DIR / "01_SOLO_MEMORIALES_Y_DOCX"
VIRT_DIR = OUT_DIR / "02_VIRTUALES_FIRMADOS_CON_PRUEBAS_MENOR_9MB"

# PDF de 27-11-2026 12:48:02 con JUZGADO: [en blanco] y NUREJ: [en blanco]
PDF_DEC_27_1248 = WEB_MARCELA_DIR / "Sirej-DECRETO (-)27-11-2026 12_48_02 (2).pdf"
# PDF de 18-09-2026 subido a las 18:09:43 pero fechado 21 de septiembre de 2026
PDF_AUTO_18_09 = WEB_MARCELA_DIR / "Sirej-AUTO (-)18-09-2026 18_09_43.pdf"
# PDF de 16-06-2026 con encabezado ajeno "FERNANDA SALZAR SERRANO"
PDF_AUTO_16_06 = WEB_MARCELA_DIR / "Sirej-AUTO (-)16-06-2026 18_40_22.pdf"
# PDF de 17-11-2026 (Cargo 18567312) donde Pag 1 es el Mandamiento N° 32/2026
PDF_MEM_18567312 = WEB_MARCELA_DIR / "Sirej-RECEP.DOC.EXT.(MEMORIAL)-OGP-TFM02-1856731217-11-2026 18_24_07.pdf"


def build_complemented_specs(imgs: dict[str, Path]) -> list[dict]:
    specs = base_gen.build_specs(imgs)
    d1, d2, d3, d4 = specs[0], specs[1], specs[2], specs[3]

    # -------------------------------------------------------------------------
    # COMPLEMENTACIÓN QUIRÚRGICA DE LA PRIMERA DENUNCIA (01 - SECRETARIA J4)
    # -------------------------------------------------------------------------
    d1["suma"] = (
        "<b>SUMA.- FORMULA Y COMPLEMENTA DENUNCIA DISCIPLINARIA AUTÓNOMA CONTRA LA SECRETARIA DEL JUZGADO CUARTO DEL "
        "TRABAJO DE SUCRE POR FALTA GRAVE TIPIFICADA EN EL ARTÍCULO 187 NUMERAL 16 DE LA LEY N° 025 (CON CONCURRENCIA "
        "SISTEMÁTICA DE LOS ARTÍCULOS 187 NUMERAL 10 Y 186 NUMERALES 6 Y 7 LEY N° 025: [1] DISCREPANCIA, UNILATERALIDAD "
        "Y ASIMETRÍA EN LA CARGA DEL PORTAL SIREJ WEB — 100% DE ESCRITOS DE LA ACTORA DIGITALIZADOS FRENTE AL BORRADO "
        "TOTAL DE LOS CARGOS DE DEFENSA 18260472, 18545685, 18551905 Y 18611748/10B, ARCHIVO 18316833 EN 0 BYTES, "
        "CERCENAMIENTO DE 12 REVERSOS EN CARGO 18324008 Y 8 CÉDULAS VACÍAS DE 912 BYTES —; [2] AMPUTACIÓN DE ~285 FOJAS "
        "EN TESTIMONIO DE ALZADA [>415 FS. -> FS. 131]; [3] ENTREGA PREMATURA EN <24H DEL MANDAMIENTO N° 32/2026; "
        "[4] OMISIÓN DE CERTIFICACIÓN DEL LIBRO DE TOMAS DE RAZÓN; Y [5] DECRETO DE 27/11/2026 12:48:02 CON JUZGADO Y "
        "NUREJ EN BLANCO Y NOTIFICACIÓN FANTASMA DE RESOLUCIONES INEXISTENTES EN SIREJ); SOLICITA AUDITORÍA FORENSE DE "
        "LOGS (ART. 183.IV.4 LEY 025) Y REMISIÓN AL MINISTERIO PÚBLICO (ART. 188.II LEY 025).</b>"
    )

    # Añadir Hecho 5 e integrar la Auditoría de los 303 archivos de /Desktop/bancos/sirej web/marcela
    d1["sections"][1]["items"].append(
        (
            "p",
            "<b>HECHO 5 (COMPLEMENTACIÓN POR AUDITORÍA FORENSE DIRECTA DE LOS 303 ARCHIVOS DESCARGADOS DEL PORTAL SIREJ WEB: "
            "UNILATERALIDAD 100% A FAVOR DE LA ACTORA, ARCHIVOS DE 0 BYTES Y 789/912 BYTES, Y DECRETO DE 27/11/2026 12:48:02 "
            "CON JUZGADO Y NUREJ EN BLANCO):</b> Del volcado íntegro de los <b>303 archivos PDF</b> disponibles en el portal "
            "SIREJ Web del expediente (184 piezas únicas: 35 memoriales/informes, 54 autos/decretos/planillas y 95 boletas), "
            "se comprueba matemáticamente una <b>manipulación unilateral y asimétrica del registro informático</b> bajo "
            "responsabilidad directa de Secretaría (Arts. 94.I y 95.I numerales 1, 3, 5, 6 y 12 de la Ley N° 025; Art. 100 "
            "CPC; Art. 78.I Ley N° 164; Arts. 4, 7, 8.II y 9 Ley N° 1080):<br/>"
            "• <b>1) Unilateralidad 100% a favor de la parte demandante vs. desaparición selectiva de los recursos de la defensa:</b> "
            "El <b>100% de los diez (10) memoriales presentados por los abogados de la actora en 2026</b> (Cargos 17319971, "
            "17321618, 17401718, 17536161, 17605753, 17665892, 17864444, 18031545, 18221295, 18298406, 18390415 y 18567312) "
            "se encuentran <b>íntegramente escaneados, legibles y descargables</b> en SIREJ Web. En cambio, respecto a la parte "
            "demandada, Secretaría <b>omitió y suprimió del visor público los cuatro (4) memoriales de impugnación más críticos "
            "de septiembre y noviembre de 2026</b>: (i) el <b>Cargo SIREJ N° 18260472 (07/09/2026 10:11:55)</b> de reposición "
            "contra la primera conminatoria; (ii) el <b>Cargo SIREJ N° 18545685 (12/11/2026 11:13:46)</b> que acredita el pago "
            "de recaudos de alzada en 17 horas y exige Certificación del Libro de Tomas de Razón; (iii) el <b>Cargo SIREJ N° "
            "18551905 (13/11/2026 11:40:05, F:12 D:31, 56 páginas)</b> que contiene la 2ª Apelación y el Incidente de Nulidad "
            "contra el apremio con 31 pruebas QR/penales (cuya interposición suspende la ejecución por el Art. 254.III CPC); y "
            "(iv) los ingresos telemáticos <b>SIREJ-WEB N° 18611748 (10A y 10B de 27/11/2026 06:47 y 06:49)</b>.<br/>"
            "• <b>2) Archivos corruptos en 0 bytes, mutilación del 50% de páginas (caras pares) y 9 archivos vacíos de 789/912 bytes:</b> "
            "El memorial de defensa <b>Sirej-RECEP.DOC.EXT.(MEMORIAL)-Secretaria-AICM0-18316833 (18/09/2026 10:52:21)</b> —que "
            "aporta el Certificado de Estructura Societaria de VASER LIPO CENTER S.R.L.— fue subido en <b>0 bytes (archivo "
            "totalmente vacío en todas sus descargas)</b>; los archivos base de los cargos <b>17529462, 17706840 y 18304673</b> "
            "presentan descargas truncadas en <b>0 bytes</b>; el memorial de defensa <b>Cargo SIREJ N° 18324008 (21/09/2026, "
            "fs. 208-219 vlta., 24 caras)</b> fue escaneado únicamente en sus <b>12 anversos omitiendo los 12 reversos (50% "
            "mutilado)</b>; el archivo <b>Sirej-DECRETO (-)27-07-2026 09_27_28.pdf (789 bytes)</b> y <b>ocho (8) boletas de "
            "notificación</b> (<i>notificacion-10110331-57, 58, 67, 107, 108, 109, 120 y 121.pdf</i>, de <b>912 bytes</b> cada "
            "una) son <b>plantillas PDF totalmente en blanco con 0 caracteres de texto</b>.<br/>"
            "• <b>3) Emisión del archivo «Sirej-DECRETO (-)27-11-2026 12_48_02 (2).pdf» con JUZGADO y NUREJ en blanco el mismo "
            "día del allanamiento oculto:</b> En la descarga directa del portal obra el archivo <i>Sirej-DECRETO (-)27-11-2026 "
            "12_48_02 (2).pdf</i> (62.089 bytes), cuyo encabezado oficial reza literalmente: <b>«TRIBUNAL DEPARTAMENTAL DE "
            "JUSTICIA DE CHUQUISACA. JUZGADO: [EN BLANCO] / NUREJ: [EN BLANCO] / Sucre, 27 de noviembre de 2026. Al I.- Se "
            "tiene presente y acumúlese a sus antecedentes. Al II y III.- A la resolución a emitirse»</b>; mientras que el "
            "Auto en blanco de la misma fecha 27/11/2026 que ordena el allanamiento en la dirección falsa Calle Colón N° 2056 "
            "<b>jamás fue subido a la pestaña ACTUADOS de SIREJ Web</b>.",
        )
    )

    # Añadir lámina adicional en Denuncia 01 mostrando el Decreto 27/11/2026 12:48:02 con JUZGADO/NUREJ en blanco y el Auto 16/06/2026 con nombre ajeno
    d1["sections"][2]["items"].append(
        (
            "pair",
            (
                imgs["dec27_1248"],
                "Lámina 3A: Archivo «Sirej-DECRETO (-)27-11-2026 12_48_02.pdf» descargado de SIREJ Web con «JUZGADO: [en blanco]» y «NUREJ: [en blanco]».",
                imgs["auto18_09"],
                "Lámina 3B: Archivo «Sirej-AUTO (-)18-09-2026 18_09_43.pdf» con «Auto N°: /2026» en blanco, cargado el 18/09 pero fechado 21/09/2026 (3 días en el futuro).",
                "EVIDENCIA 03 — DESCONTROL Y MANIPULACIÓN DE REGISTROS SIREJ WEB (ENCABEZADOS EN BLANCO Y ANACRONISMO)",
            ),
        )
    )

    # -------------------------------------------------------------------------
    # COMPLEMENTACIÓN QUIRÚRGICA DE LA TERCERA DENUNCIA (03 - JUEZA ASIMETRÍA)
    # -------------------------------------------------------------------------
    d3["suma"] = (
        "<b>SUMA.- FORMULA Y COMPLEMENTA DENUNCIA DISCIPLINARIA AUTÓNOMA POR FALTA GRAVE CONTRA LA JUEZA CUARTA DEL TRABAJO "
        "DE SUCRE TIPIFICADA EN EL ARTÍCULO 187 NUMERAL 14 DE LA LEY N° 025 (EN CONCURRENCIA CON LOS ARTÍCULOS 187 NUMERALES "
        "2 Y 9 Y 186 NUMERALES 6, 7 Y 8 DE LA LEY N° 025: OMISIÓN, RETARDO Y ASIMETRÍA PROCESAL EXTREMA VERIFICADA EN LOS "
        "303 ARCHIVOS DE SIREJ WEB — IMPULSO EN 9 DÍAS DEL MEMORIAL DE LA ACTORA CARGO 18567312 SIN FIRMA DE MARCELA VARGAS, "
        "CON NUREJ ERRÓNEO 10110337 Y DEVOLUCIÓN PREMATURA DEL MANDAMIENTO N° 32/2026 EJECUTADO A <24H, FRENTE AL BLOQUEO, "
        "BORRADO EN SIREJ WEB Y FALTA DE RESOLUCIÓN DE LOS CARGOS DE DEFENSA 18545685 DE 12/11, 18551905 DE 13/11 Y 18611748/10B, "
        "MÁS EMISIÓN DE DIEZ [10] AUTOS EN BLANCO SIN TOMA DE RAZÓN, DECRETO DE 27/11/2026 12:48:02 SIN JUZGADO NI NUREJ Y "
        "OMISIÓN DE ACCIÓN DISCIPLINARIA CONTRA SECRETARÍA); SOLICITA SUSPENSIÓN (ART. 208.II LEY 025), AUDITORÍA DE LOGS Y "
        "REMISIÓN AL MINISTERIO PÚBLICO (ART. 188.II LEY 025).</b>"
    )

    d3["sections"][1]["items"].append(
        (
            "p",
            "<b>3. Prueba documental directa en el archivo descargado «Sirej-RECEP.DOC.EXT.(MEMORIAL)-OGP-TFM02-1856731217-11-2026 "
            "18_24_07.pdf» y serie sistemática de diez (10) Autos en Blanco y resoluciones anacrónicas:</b> La inspección "
            "forense de los archivos descargados del portal SIREJ Web revela que el archivo PDF del <b>Cargo 18567312 (4 páginas, "
            "2.373.849 bytes)</b> inicia en su Página 1 con el propio <b>Mandamiento de Apremio N° 32/2026</b> diligenciado en "
            "calle por el Sgto. 2° Sergio Cuéllar Téllez desde el <b>jueves 12 de noviembre de 2026</b> (escribiendo falsamente "
            "<i>«miércoles 12»</i> cuando el Auto de 10/11 recién había sido notificado el miércoles 11/11 a hrs. 16:06/17:49 y "
            "solo consignando <i>«no fue habido»</i>), seguido de un memorial rotulado con número erróneo <b>«Nurej: 10110337»</b> "
            "y <b>suscrito únicamente por los abogados Edwin Tárraga y Humberto Cueto SIN FIRMA de Marcela Ivonne Vargas Vargas</b>. "
            "Mientras la Jueza denunciada ocultó en SIREJ Web el <b>Cargo 18545685 (12/11/2026)</b> y el <b>Cargo 18551905 "
            "(13/11/2026, 56 págs.)</b>, el día <b>27/11/2026 a hrs. 12:48:02</b> emitió el decreto <i>Sirej-DECRETO (-)27-11-2026 "
            "12_48_02 (2).pdf</i> con los campos <b>«JUZGADO: [en blanco]»</b> y <b>«NUREJ: [en blanco]»</b> diciendo <i>«Al II y "
            "III.- A la resolución a emitirse»</i>, y acto seguido firmó fuera de SIREJ el <b>décimo (10°) Auto en blanco de "
            "27/11/2026</b> ordenando allanamiento en la dirección falsa <b>Calle Colón N° 2056</b> (nacida de un error de tipeo "
            "en la boleta <i>notificacion-10110331-62.pdf</i> de 15/04/2026 frente al domicilio real SEPREC Calle Colón N° 526), "
            "acumulando además en SIREJ Web autos con encabezado de otro proceso (<i>Sirej-AUTO (-)16-06-2026 18_40_22.pdf</i> "
            "a nombre de <i>«FERNANDA SALZAR SERRANO»</i>) y autos subidos 3 días antes de la fecha que ostentan (<i>Sirej-AUTO "
            "(-)18-09-2026 18_09_43.pdf</i> fechado <i>«21 de septiembre de 2026»</i> y <i>Sirej-AUTO (-)14-10-2026 19_40_03.pdf</i> "
            "fechado <i>«16 de octubre de 2026»</i>), sin promover acción disciplinaria alguna contra su personal auxiliar "
            "(Art. 187 num. 2 Ley N° 025).",
        )
    )

    d3["sections"][2]["items"].append(
        (
            "pair",
            (
                imgs["auto16_06"],
                "Lámina 2A: Archivo «Sirej-AUTO (-)16-06-2026 18_40_22.pdf» con «AUTO N° /2026» en blanco y demandante ajena «FERNANDA SALZAR SERRANO».",
                imgs["dec27_1248"],
                "Lámina 2B: Archivo «Sirej-DECRETO (-)27-11-2026 12_48_02.pdf» emitido sin JUZGADO ni NUREJ horas antes del allanamiento oculto.",
                "EVIDENCIA 02 — AUTOS EN BLANCO CON ENCABEZADO AJENO Y DECRETO DE 27/11/2026 SIN JUZGADO NI NUREJ",
            ),
        )
    )

    return [d1, d2, d3, d4]


def append_pruebas_to_pdf(memorial_bytes: bytes, extra_pdfs: list[Path], out_path: Path) -> tuple[int, float]:
    writer = PdfWriter()
    r_main = PdfReader(base_gen.io.BytesIO(memorial_bytes))
    for p in r_main.pages:
        writer.add_page(p)
    for ep in extra_pdfs:
        if ep.exists() and ep.stat().st_size > 0:
            try:
                r_ext = PdfReader(str(ep))
                for p in r_ext.pages:
                    writer.add_page(p)
            except Exception:
                pass
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with open(out_path, "wb") as f:
        writer.write(f)
    mb = out_path.stat().st_size / (1024 * 1024)
    return len(writer.pages), mb


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    SOLO_DIR.mkdir(parents=True, exist_ok=True)
    VIRT_DIR.mkdir(parents=True, exist_ok=True)
    ROJA_DIR.mkdir(parents=True, exist_ok=True)
    base_gen.TMP_DIR.mkdir(parents=True, exist_ok=True)

    imgs = {
        "act370": base_gen.render_pdf_gray_png(base_gen.EV_ACT_370, 2, "01_act370_p2", scale=2.1),
        "act386": base_gen.render_pdf_gray_png(base_gen.EV_ACT_386, 1, "02_act386_p1", scale=2.1),
        "cas258": base_gen.render_pdf_gray_png(base_gen.EV_CAS_258, 1, "03_cas258_p1", scale=2.1),
        "docext": base_gen.to_gray_png(base_gen.EV_DOC_EXT_PNG, "04_doc_ext_sirej", max_w=1500),
        "auto27": base_gen.to_gray_png(base_gen.EV_AUTO_27_NOV_JPG, "05_auto_27_nov", max_w=1400),
        "cargo18551905": base_gen.to_gray_png(base_gen.EV_CARGO_18551905_JPG, "06_cargo_18551905", max_w=1400),
        "tarragap2": base_gen.to_gray_png(base_gen.EV_TARRAGA_P2_JPG, "07_tarraga_p2_sin_firma", max_w=1400),
        "act377": base_gen.render_pdf_gray_png(base_gen.EV_ACT_377, 1, "08_act377_p1", scale=2.1),
        "act394": base_gen.render_pdf_gray_png(base_gen.EV_ACT_394, 1, "09_act394_p1", scale=2.1),
        "wa157": base_gen.to_gray_png(base_gen.EV_WA_AV157_JPG, "10_wa_av157", max_w=1200),
        "av157p4": base_gen.render_pdf_gray_png(base_gen.AV_157_PDF, 4, "11_av157_p4", scale=2.1),
        "dec27_1248": base_gen.render_pdf_gray_png(PDF_DEC_27_1248, 1, "12_dec27_1248_p1", scale=2.1),
        "auto18_09": base_gen.render_pdf_gray_png(PDF_AUTO_18_09, 1, "13_auto18_09_p1", scale=2.1),
        "auto16_06": base_gen.render_pdf_gray_png(PDF_AUTO_16_06, 1, "14_auto16_06_p1", scale=2.1),
    }

    for k, p in imgs.items():
        with Image.open(p) as im:
            assert im.mode == "L", f"Imagen {k} no está en escala de grises: {im.mode}"

    specs = build_complemented_specs(imgs)

    # Anexos PDF en escala de grises / originales limpios para paquete CON_PRUEBAS
    anexos_por_slug = {
        "01_SECRETARIA_J4_TRABAJO": [
            base_gen.EV_ACT_370,
            base_gen.EV_ACT_386,
            base_gen.EV_ACT_377,
            base_gen.EV_CAS_258,
            PDF_DEC_27_1248,
            PDF_AUTO_18_09,
        ],
        "02_JUEZA_J4_TRABAJO_DESTITUCION_188_I_12": [
            base_gen.EV_ACT_370,
            base_gen.EV_ACT_386,
            PDF_DEC_27_1248,
        ],
        "03_JUEZA_J4_TRABAJO_ASIMETRIA_187_14": [
            base_gen.EV_ACT_377,
            base_gen.EV_CAS_258,
            PDF_DEC_27_1248,
            PDF_AUTO_16_06,
            PDF_AUTO_18_09,
        ],
        "04_VOCAL_SALA_SOCIAL_1RA_RETENCION_63_DIAS_187_9": [
            base_gen.EV_ACT_394,
            base_gen.AV_157_PDF,
        ],
    }

    short_con_pruebas_names = {
        "01_SECRETARIA_J4_TRABAJO": "ENVIAR_AL_CONSEJO_MAGISTRATURA_SUCRE__01_SECRETARIA_J4_TRABAJO__ART_187_16_CON_PRUEBAS_A4.pdf",
        "02_JUEZA_J4_TRABAJO_DESTITUCION_188_I_12": "ENVIAR_AL_CONSEJO_MAGISTRATURA_SUCRE__02_JUEZA_J4_TRABAJO__DESTITUCION_ART_188_I_12_CON_PRUEBAS_A4.pdf",
        "03_JUEZA_J4_TRABAJO_ASIMETRIA_187_14": "ENVIAR_AL_CONSEJO_MAGISTRATURA_SUCRE__03_JUEZA_J4_TRABAJO__ASIMETRIA_ART_187_14_CON_PRUEBAS_A4.pdf",
        "04_VOCAL_SALA_SOCIAL_1RA_RETENCION_63_DIAS_187_9": "ENVIAR_AL_CONSEJO_MAGISTRATURA_SUCRE__04_VOCAL_SALA_SOCIAL_1RA__RETENCION_63_DIAS_ART_187_9_CON_PRUEBAS_A4.pdf",
    }

    for spec in specs:
        fname = spec["filename"]
        pdf_bytes = base_gen.build_a4_pdf_bytes(base_gen.render_story(spec), fname, spec["cintilla_p2"])

        p_roja_solo = ROJA_DIR / f"{fname}.pdf"
        p_solo_pdf = SOLO_DIR / f"{fname}.pdf"
        p_solo_docx = SOLO_DIR / f"{fname}.docx"
        p_out_docx = OUT_DIR / f"{fname}.docx"

        p_roja_solo.write_bytes(pdf_bytes)
        p_solo_pdf.write_bytes(pdf_bytes)
        base_gen.build_docx_file(spec, p_solo_docx)
        base_gen.build_docx_file(spec, p_out_docx)

        base_gen.verify_spec_and_pdf(spec, p_roja_solo)

        # Generar también el PDF consolidado CON_PRUEBAS (< 9 MB) en OUT_DIR y en ROJA_DIR
        cp_name = short_con_pruebas_names[spec["slug"]]
        p_cp_out = OUT_DIR / cp_name
        p_cp_roja = ROJA_DIR / cp_name
        n_cp, mb_cp = append_pruebas_to_pdf(pdf_bytes, anexos_por_slug[spec["slug"]], p_cp_out)
        p_cp_roja.write_bytes(p_cp_out.read_bytes())

        n_solo = len(PdfReader(str(p_roja_solo)).pages)
        print(f"[OK] {fname}.pdf -> {n_solo} págs A4 ({p_roja_solo.stat().st_size/1024:.1f} KB) | CON_PRUEBAS: {n_cp} págs ({mb_cp:.2f} MB)")


if __name__ == "__main__":
    main()
