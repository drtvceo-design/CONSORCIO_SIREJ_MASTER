#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Denuncia disciplinaria autónoma e individual (Ley N° 025, Art. 187 num. 5) contra la
Dra. M. Betty Nogales Bohórquez por opinión anticipada en el Auto Simple N° 1126/26 de 10/11/2026.
Formato llano clásico A4 (sin cuadros), firmas Dr. Tapia + Dr. Saavedra, dossier probatorio anexo.
SOLO GENERA PARA REVISIÓN. NO SUBE NADA.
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
from reportlab.platypus import (BaseDocTemplate, Frame, HRFlowable, KeepTogether, NextPageTemplate,
                                PageTemplate, Paragraph, Spacer, Table, TableStyle)

from construir_3_paquetes_virtuales_firmados import (ART_DIR, SIG_ABOG_RAW, SIG_TAPIA_RAW, append_pdf_smart,
                                                     make_rl_image_fit, make_separator_page_bytes,
                                                     make_transparent_signature_png, render_pdf_page_img)

BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
OUT_DIR = BASE / "07_PAQUETES_MAGISTRATURA_ORDENADOS_26_NOV_2026"
ROJA_REV = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS/01_LISTOS_REVISION_ENVIO_VIRTUAL_26_NOV_2026")
GAN = Path("/Users/kuchimac/Mi unidad/00_DOSSIER_QR_SALA_CIVIL_SEGUNDA_BANCO_GANADERO_NUREJ_10147359")
P_AUTO1126 = GAN / "06_AUTO_SIMPLE_1126_26_FS_3608_3611_Y_SELLO_HORA_EN_BLANCO_9_PAGS.pdf"
P_SEPREC = GAN / "01_CERTIFICADO_ESPECIFICO_SEPREC_1199780_2026_QR_9W29XVMAN6_50_PAGS.pdf"
P_LEGAJO = GAN / "05_LEGAJO_CARGOS_SIREJ_OFICIALES_NUREJ_10147359_AL_21_NOV_2026_14_PAGS.pdf"
P_AV131 = Path("/Users/kuchimac/Desktop/casos actualizados al 20 de noviembre/GRENNY BOLLIN VIRUEZ /"
               "12_PRUEBAS_Y_MEMORIALES_LISTOS_IMPRIMIR_PDF_Y_WORD_POR_PROCESO_MAGISTRATURA/"
               "PROCESO_02A_CNS_CARCEL_COACCION_Y_AV_131_2026_NUREJ_10140091/"
               "PRUEBA_01_ESTRELLA_Auto_de_Vista_Firme_131_2026_02_Sep_2026_Coaccion_Carcel_y_Art195_fs_327_329vta.pdf")
P_ACTUADOS = BASE / "06_BOVEDA_CAPTURAS_CONGELADAS_26_NOV_2026/01_CIVIL_BANCARIO/10147359_Ganadero_J7/03_10147359_ACTUADOS_COMPLETOS.pdf"
P_RECHAZO = Path("/Users/kuchimac/Desktop/casos actualizados al 20 de noviembre/banco ganadero 23 noviembre/"
                 "banco ganadero nuevo al mes de nopviembre 10/magistratura rechaza .pdf")

NOMBRE = ("ENVIAR_AL_JUZGADO_DISCIPLINARIO_DE_TURNO_SUCRE__DENUNCIA_NUEVA_JUEZA_BETTY_NOGALES_"
          "ART_187_NUM_5_OPINION_ANTICIPADA_AUTO_1126_26_A4.pdf")

W, H = A4
st_nurej = ParagraphStyle("N", fontName="Helvetica-Bold", fontSize=15.5, leading=19.5, spaceAfter=6)
st_dest = ParagraphStyle("D", fontName="Helvetica-Bold", fontSize=14, leading=17.5, spaceAfter=8)
st_suma = ParagraphStyle("S", fontName="Helvetica-Bold", fontSize=14, leading=17.5, alignment=TA_JUSTIFY, spaceAfter=8)
st_h = ParagraphStyle("H", fontName="Helvetica-Bold", fontSize=14.5, leading=18, spaceBefore=10, spaceAfter=2, alignment=TA_LEFT)
st_b = ParagraphStyle("B", fontName="Helvetica", fontSize=13, leading=17.0, alignment=TA_JUSTIFY, spaceAfter=6)
st_q = ParagraphStyle("Q", parent=st_b, leftIndent=1.0 * cm, rightIndent=0.6 * cm, fontName="Helvetica-Oblique")
st_sig = ParagraphStyle("G", fontName="Helvetica-Bold", fontSize=10.5, leading=13.5, alignment=TA_CENTER)


def titulo(txt):
    return [Paragraph(txt, st_h), HRFlowable(width="100%", thickness=0.5, color=colors.black, spaceAfter=6)]


def pie(c, d):
    c.saveState()
    c.setLineWidth(0.5)
    c.line(3.0 * cm, 2.3 * cm, W - 3.0 * cm, 2.3 * cm)
    c.setFont("Helvetica", 11)
    c.drawCentredString(W / 2.0, 1.7 * cm, str(d.page))
    if d.page > 1:
        c.line(3.0 * cm, H - 4.3 * cm, W - 3.0 * cm, H - 4.3 * cm)
    c.restoreState()


def story(sig_tapia, sig_abog):
    s = [
        HRFlowable(width="100%", thickness=0.9, color=colors.black, spaceAfter=7),
        Paragraph("SEÑOR(A) JUEZ(A) DISCIPLINARIO(A) DE TURNO DEL DISTRITO JUDICIAL DE CHUQUISACA "
                  "— CONSEJO DE LA MAGISTRATURA.-", st_dest),
        Paragraph("SUMA: DENUNCIA DISCIPLINARIA AUTÓNOMA E INDIVIDUAL POR FALTA GRAVE DEL ARTÍCULO 187 "
                  "NUMERAL 5 DE LA LEY N° 025 CONTRA LA DRA. M. BETTY NOGALES BOHÓRQUEZ, JUEZA PÚBLICA CIVIL Y "
                  "COMERCIAL N° 7 DE LA CAPITAL, POR EMITIR OPINIÓN ANTICIPADA EN EL AUTO SIMPLE N° 1126/26 DE "
                  "10 DE NOVIEMBRE DE 2026 (FS. 3608 A 3611).— OTROSÍES.", st_suma),
        HRFlowable(width="100%", thickness=0.5, color=colors.black, spaceAfter=9),
        Paragraph("<b>IGNACIO PASTOR TAPIA VARGAS</b>, mayor de edad, hábil por derecho, con C.I. N° 1115682 Ch., "
                  "ejecutado dentro del proceso coactivo civil signado con el NUREJ 10147359 (Exp. N° 90/2023), "
                  "seguido por Banco Ganadero S.A., con el patrocinio del abogado <b>Dr. Julio César Saavedra "
                  "Gonzales (Matrícula RPA N° 5571820JCSG)</b>, al amparo del Artículo 195 de la Ley N° 025 del "
                  "Órgano Judicial, ante Su Autoridad con respeto denuncio y pido:", st_b),
    ]

    s += titulo("I. IDENTIFICACIÓN DE LA SERVIDORA JUDICIAL DENUNCIADA")
    s += [Paragraph(
        "Denuncio única y exclusivamente a la <b>Dra. M. Betty Nogales Bohórquez</b>, Jueza Pública Civil y "
        "Comercial N° 7 de la Capital (Sucre), en su condición de autoridad que suscribe el <b>Auto Simple "
        "N° 1126/26 de 10 de noviembre de 2026</b>, cursante de fs. 3608 a 3611 del NUREJ 10147359 y registrado "
        "en el Libro de Tomas de Razón a fs. 1226 a 1232. No se denuncia a ningún otro servidor en este escrito "
        "(Art. 184.I de la Ley N° 025).", st_b)]

    s += titulo("II. HECHO ÚNICO DENUNCIADO: TIEMPO, LUGAR Y MODO")
    s += [
        Paragraph("<b>1. Tiempo y lugar.</b> El 10 de noviembre de 2026, en el Juzgado Público Civil y Comercial "
                  "N° 7 de la Capital, dentro del NUREJ 10147359, mediante una sola resolución: el Auto Simple "
                  "N° 1126/26 (fs. 3608 a 3611).", st_b),
        Paragraph("<b>2. Primer acto: admite el incidente y ordena su traslado.</b> En la fs. 3608 (anverso), "
                  "punto «Al II», la denunciada dispuso textualmente:", st_b),
        Paragraph("«Al II.- Por deducido el incidente de nulidad de notificaciones clandestinas, traslado al "
                  "ejecutante por el plazo de tres días.»", st_q),
        Paragraph("Con ello asumió la tramitación de ese incidente y quedó llamada a decidirlo una vez vencido el "
                  "traslado. El incidente cuestiona la validez de papeletas de notificación del proceso, entre "
                  "ellas la de fs. 306 (así se precisó en el punto 4 del recurso de reposición de 16 de noviembre "
                  "de 2026, Cargo SIREJ N° 18557439).", st_b),
        Paragraph("<b>3. Segundo acto, en la misma resolución: decide de antemano lo que acababa de admitir.</b> "
                  "Sin esperar el vencimiento del traslado que ella misma ordenó y sin dictar la resolución que "
                  "corresponde al incidente, en el numeral 2 de la fs. 3608 vuelta la denunciada dio por válida "
                  "y eficaz la notificación de fs. 306 y computó desde ella la preclusión:", st_b),
        Paragraph("«2. El auto interlocutorio de fecha 25 de febrero de 2026 de fs. 297-303 vlta., fue puesto en "
                  "conocimiento del ejecutado Ignacio Pastor Tapia Vargas en fecha 02 de marzo de 2026, como sale "
                  "acto de comunicación procesal de fs. 306 de obrados, teniendo plazo para presentar el recurso de "
                  "reposición con alternativa de apelación hasta el día jueves 05 de marzo de 2026 (…)»", st_q),
        Paragraph("Sobre esa base, en el punto «Al IV punto 4.2. núm. 7)» de la fs. 3608, invocó la preclusión y "
                  "el Art. 1514 del Código Civil (caducidad) para rechazar la reposición.", st_b),
        Paragraph("<b>4. Circunstancia objetiva que hace grave el prejuzgamiento.</b> La Sala Social y "
                  "Administrativa del Tribunal Departamental de Justicia de Chuquisaca, en el <b>Auto de Vista "
                  "N° 131/2026 de 2 de septiembre de 2026</b> (pág. 5, fs. 329), dejó constancia de lo siguiente:", st_b),
        Paragraph("«consta en antecedentes la documentación de la Acción de Libertad (NUREJ 102200842) que acredita "
                  "que el apelante estuvo privado de su libertad física en el Penal de San Roque desde el 12 de "
                  "febrero hasta el 5 de marzo de 2026 (…)»", st_q),
        Paragraph("Es decir, la notificación de 2 de marzo de 2026 y todo el plazo que la Jueza tuvo por vencido "
                  "el 5 de marzo de 2026 transcurrieron mientras el ejecutado estaba privado de libertad. Esa era "
                  "precisamente una de las cuestiones del incidente que la denunciada había admitido, y que zanjó "
                  "anticipadamente en el mismo acto.", st_b),
    ]

    s += titulo("III. SUBSUNCIÓN EN EL ARTÍCULO 187 NUMERAL 5 DE LA LEY N° 025")
    s += [
        Paragraph("El Artículo 187 de la Ley N° 025 dispone: «Son faltas graves y causales de suspensión cuando: "
                  "(…) 5. Emita opinión anticipadamente sobre asuntos que está llamado a decidir (…)». Concurren "
                  "sus elementos:", st_b),
        Paragraph("<b>a) Sujeto:</b> la denunciada es jueza en ejercicio, responsable disciplinariamente por el "
                  "desempeño de sus funciones (Art. 184.I de la Ley N° 025).", st_b),
        Paragraph("<b>b) Asunto que está llamada a decidir:</b> el incidente de nulidad de notificaciones que ella "
                  "misma admitió y puso en traslado en el punto «Al II» de la fs. 3608.", st_b),
        Paragraph("<b>c) Opinión anticipada:</b> en la misma resolución, antes de vencer el traslado y sin resolver "
                  "el incidente, declaró eficaz la notificación de fs. 306 y aplicó preclusión desde ella (fs. 3608 "
                  "vuelta, numeral 2).", st_b),
        Paragraph("El hecho resulta del propio texto de la resolución, en dos párrafos sucesivos. No requiere "
                  "interpretar el derecho ni valorar prueba: basta leer la fs. 3608 y su vuelta.", st_b),
    ]

    s += titulo("IV. CONTEXTO: TRATO DIFERENCIADO ENTRE LAS PARTES (ART. 3 NUM. 3 LEY N° 025)")
    s += [
        Paragraph("El Artículo 3 numeral 3 de la Ley N° 025 define la imparcialidad como resolver «sin prejuicio, "
                  "discriminación o trato diferenciado». Lo expongo únicamente como contexto que explica la "
                  "gravedad del hecho, no como cargo autónomo:", st_b),
        Paragraph("<b>a)</b> Según el <b>Certificado Específico SEPREC N° 1199780/2026</b> (Trámite N° 254699/2026, "
                  "solicitado el 06/11/2026, código de seguridad QR 9W29XVMAN6), pág. 40, el Poder N° 365/2020 de "
                  "los apoderados del Banco fue revocado por Escritura N° 334/2025 de 03/04/2025, inscrita el "
                  "<b>20/05/2025</b>; y según la pág. 45, el Banco recién inscribió un nuevo Poder N° 29/2026 a favor "
                  "de los mismos apoderados el <b>26/02/2026</b>, es decir, mientras el ejecutado estaba en prisión.", st_b),
        Paragraph("<b>b)</b> Según la pág. 49 del mismo certificado, la matrícula N° 1028421024 del Banco no registra "
                  "ninguna «Actualización de Matrícula de Comercio» en 2023 ni en 2024; la primera es de "
                  "22/05/2025. Según el registro SIREJ, la demanda ingresó el 12/07/2023 y la Sentencia Inicial "
                  "se dictó el 17/07/2023.", st_b),
        Paragraph("<b>c)</b> Frente a esa situación registral del Banco, que no consta haya sido objeto de control, "
                  "al ejecutado se le aplicó preclusión por un plazo que corrió íntegramente durante su reclusión. "
                  "El Artículo 124 de la Ley N° 025 prevé que los plazos «podrán declararse en suspenso (…) por "
                  "circunstancias de fuerza mayor que hicieran imposible la realización del acto pendiente».", st_b),
    ]

    s += titulo("V. DELIMITACIÓN: INDEPENDENCIA JUDICIAL Y HECHO NUEVO")
    s += [
        Paragraph("<b>1.</b> No pido a Su Autoridad que revise el cómputo de plazos ni la validez de las "
                  "notificaciones: esas cuestiones siguen pendientes ante la propia jurisdicción civil, en el "
                  "incidente admitido (fs. 3608, «Al II») y en la apelación concedida en el mismo Auto (fs. 3610). "
                  "Lo que se denuncia es una conducta funcional: haber decidido de antemano un incidente que la "
                  "propia denunciada acababa de admitir.", st_b),
        Paragraph("<b>2.</b> El hecho es de 10 de noviembre de 2026. Es posterior y distinto a los examinados en el "
                  "Exp. N° 45/2026 (NUREJ 10214583, Resolución EOA N° 07/2026 de 29/10/2026), que se refieren a "
                  "otros actos. No pido acumulación alguna (Art. 184.III de la Ley N° 025).", st_b),
    ]

    s += titulo("VI. PETITORIO")
    s += [
        Paragraph("Por lo expuesto, pido a Su Autoridad:", st_b),
        Paragraph("<b>PRIMERO.-</b> Admitir la presente denuncia contra la Dra. M. Betty Nogales Bohórquez por la "
                  "falta grave del Artículo 187 numeral 5 de la Ley N° 025.", st_b),
        Paragraph("<b>SEGUNDO.-</b> Previo el trámite de ley, declararla probada e imponer la sanción del "
                  "Artículo 208.II de la Ley N° 025, o la que en derecho corresponda.", st_b),
    ]

    s += titulo("OTROSÍES")
    s += [
        Paragraph("<b>OTROSÍ PRIMERO (PRUEBA).-</b> Adjunto: <b>(1)</b> Auto Simple N° 1126/26 de 10/11/2026 "
                  "(fs. 3608 a 3611) en reproducción fotográfica; <b>(2)</b> Auto de Vista N° 131/2026 de 02/09/2026 "
                  "(fs. 327 a 329 vta.); <b>(3)</b> legajo de cargos SIREJ del NUREJ 10147359 al 21/11/2026, que "
                  "incluye el Cargo N° 18557439; <b>(4)</b> Certificado Específico SEPREC N° 1199780/2026 (50 págs., "
                  "QR 9W29XVMAN6); <b>(5)</b> impresión oficial de los actuados SIREJ del NUREJ 10147359 de "
                  "26/11/2026; <b>(6)</b> págs. 1 y 20 de la Resolución EOA N° 07/2026, para acreditar que el hecho "
                  "aquí denunciado es distinto. Los originales obran en el Juzgado Público Civil y Comercial N° 7 "
                  "de la Capital, NUREJ 10147359 (Art. 195.II Ley N° 025).", st_b),
        Paragraph("<b>OTROSÍ SEGUNDO.-</b> Si Su Autoridad advirtiera que los hechos configuran conducta delictiva, "
                  "pido se aplique el Artículo 188.II de la Ley N° 025.", st_b),
    ]
    cierre = [
        Paragraph("<b>OTROSÍ TERCERO (DOMICILIO).-</b> Señalo domicilio procesal en Calle Colón N° 526, Planta Baja, "
                  "Oficina N° 1 de esta ciudad; buzón electrónico SIREJ del abogado RPA N° 5571820JCSG; y "
                  "WhatsApp +591 69674560.", st_b),
        Paragraph("Será Justicia.<br/>Sucre, 26 de noviembre de 2026.", st_b),
        Spacer(1, 6),
    ]
    firmas = Table([
        [make_rl_image_fit(sig_tapia, 5.2 * cm, 2.6 * cm), make_rl_image_fit(sig_abog, 5.4 * cm, 2.6 * cm)],
        [Paragraph("DR. IGNACIO PASTOR TAPIA VARGAS<br/>C.I. N° 1115682 Ch.<br/>DENUNCIANTE", st_sig),
         Paragraph("DR. JULIO CÉSAR SAAVEDRA GONZALES<br/>ABOGADO PATROCINANTE<br/>Matrícula RPA N° 5571820JCSG", st_sig)],
    ], colWidths=[7.5 * cm, 7.5 * cm])
    firmas.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, 0), "BOTTOM"),
        ("LINEABOVE", (0, 1), (0, 1), 0.6, colors.black), ("LINEABOVE", (1, 1), (1, 1), 0.6, colors.black),
        ("LEFTPADDING", (0, 0), (-1, -1), 8), ("RIGHTPADDING", (0, 0), (-1, -1), 8), ("TOPPADDING", (0, 1), (-1, 1), 4),
    ]))
    s.append(KeepTogether(cierre + [firmas]))
    return s


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    tmp = OUT_DIR / "_tmp"
    tmp.mkdir(exist_ok=True)
    sig_t = make_transparent_signature_png(SIG_TAPIA_RAW, tmp / "rgba_tapia.png")
    sig_a = make_transparent_signature_png(SIG_ABOG_RAW, tmp / "rgba_abog.png")

    buf = io.BytesIO()
    doc = BaseDocTemplate(buf, pagesize=A4, title="Denuncia disciplinaria Art. 187.5 Ley 025 — Auto 1126/26")
    f1 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 5.0 * cm - 3.0 * cm, id="f1", leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
    f2 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 4.6 * cm - 3.0 * cm, id="f2", leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
    doc.addPageTemplates([PageTemplate(id="P1", frames=[f1], onPage=pie, autoNextPageTemplate="P2"),
                          PageTemplate(id="P2", frames=[f2], onPage=pie)])
    doc.build(story(sig_t, sig_a))
    mem = PdfReader(io.BytesIO(buf.getvalue()))
    n_mem = len(mem.pages)

    w = PdfWriter()
    for p in mem.pages:
        w.add_page(p)

    # Extracto pág. 1 y 20 de la Resolución EOA 07/2026
    rr = PdfReader(str(P_RECHAZO))
    rech_w = PdfWriter()
    for i in (0, 19):
        rech_w.add_page(rr.pages[i])
    p_rech = tmp / "rechazo_eoa_07_2026_p1_p20.pdf"
    with p_rech.open("wb") as fh:
        rech_w.write(fh)

    anexos = [
        ("ANEXO 1 — AUTO SIMPLE N° 1126/26 DE 10/11/2026 (FS. 3608 A 3611)", P_AUTO1126),
        ("ANEXO 2 — AUTO DE VISTA N° 131/2026 DE 02/09/2026 (FS. 327 A 329 VTA.)", P_AV131),
        ("ANEXO 3 — LEGAJO DE CARGOS SIREJ NUREJ 10147359 AL 21/11/2026", P_LEGAJO),
        ("ANEXO 4 — CERTIFICADO ESPECÍFICO SEPREC N° 1199780/2026 (QR 9W29XVMAN6)", P_SEPREC),
        ("ANEXO 5 — ACTUADOS SIREJ NUREJ 10147359 (IMPRESIÓN OFICIAL 26/11/2026)", P_ACTUADOS),
        ("ANEXO 6 — RESOLUCIÓN EOA N° 07/2026, PÁGS. 1 Y 20 (HECHOS DISTINTOS)", p_rech),
    ]
    for titulo_a, path in anexos:
        for sp in PdfReader(io.BytesIO(make_separator_page_bytes(titulo_a, f"Denuncia disciplinaria nueva c/ Jueza M. Betty Nogales Bohórquez · {path.name[:70]}"))).pages:
            w.add_page(sp)
        append_pdf_smart(w, path, compress_if_over_mb=1.3, dpi_scale=1.3, q=55)

    out = OUT_DIR / NOMBRE
    with out.open("wb") as fh:
        w.write(fh)
    ROJA_REV.mkdir(parents=True, exist_ok=True)
    shutil.copy2(out, ROJA_REV / NOMBRE)
    for i in range(1, n_mem + 1):
        render_pdf_page_img(out, i, ART_DIR / f"denuncia_betty_p{i}.png", scale=1.6)
    total = len(PdfReader(str(out)).pages)
    print(f"OK {out.name} | memorial {n_mem} págs | total {total} págs | {out.stat().st_size/1024/1024:.2f} MB")


if __name__ == "__main__":
    main()
