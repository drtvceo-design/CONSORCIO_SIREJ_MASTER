#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Memorial: pone en conocimiento estudio preliminar privado y pide pericia documentológica judicial.
Solo compila PDF A4 limpio + DOCX en Carpeta Roja. No envía nada.
Uso: python memorial_pericia_documentologica.py [NUREJ]"""
import shutil
import sys
from pathlib import Path

BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
sys.path.insert(0, str(BASE))
import construir_y_enviar_6_sirej_cns_pedro_sarah_03dic2026 as M  # noqa: E402
from reportlab.lib import colors  # noqa: E402
from reportlab.lib.pagesizes import A4  # noqa: E402
from reportlab.lib.units import cm  # noqa: E402
from reportlab.platypus import BaseDocTemplate, Frame, NextPageTemplate, PageTemplate, Paragraph, Spacer, Table, TableStyle, KeepTogether  # noqa: E402

CASOS = {
    "10215380": ("Cobro de deuda — VASER LIPO CENTER S.R.L. c/ Sarah Irma Loayza Rojas y María Cecilia García Loayza",
                 "SEÑORA JUEZ DEL JUZGADO PÚBLICO CIVIL Y COMERCIAL DÉCIMO TERCERO DE LA CAPITAL",
                 "Juzgado 13° Civil y Comercial (Sucre)"),
    "10110331": ("Causa N° 30/21 — Marcela Ivonne Vargas Vargas c/ VASER LIPO CENTER S.R.L.",
                 "SEÑORA JUEZ DEL JUZGADO CUARTO DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL DE SUCRE",
                 "Juzgado 4° del Trabajo (Sucre)"),
}
NUREJ = sys.argv[1] if len(sys.argv) > 1 else "10215380"
CAUSA, DEST, JUZ = CASOS[NUREJ]
OUT = BASE / "33_PERICIA_DOCUMENTOLOGICA_JUDICIAL_04DIC2026"
W, H = A4

SUMA = ("SUMA: PONE EN CONOCIMIENTO LA EXISTENCIA DE UN ESTUDIO TÉCNICO PRELIMINAR PRIVADO EN CURSO; "
        "SOLICITA PERICIA DOCUMENTOLÓGICA JUDICIAL SOBRE DOCUMENTOS ORIGINALES CON COSTAS A CARGO DE LA PARTE QUE "
        "CUESTIONA SU AUTENTICIDAD; OFRECE DEPÓSITO DE ORIGINALES.- OTROSÍES.")
EXORDIO_CIVIL = ("VASER LIPO CENTER S.R.L. (NIT/SEPREC N° 183728027), parte demandante, por su Representante Legal LIC. MARVIN GILMAR "
           "MEDRANO CHAMOSO (C.I. 12740296, Poder N° 224/2026, Cert. SEPREC N° 1176350/2026), con el patrocinio del DR. JULIO CÉSAR "
           f"SAAVEDRA GONZALES (RPA 5571820JCSG), dentro del NUREJ {NUREJ} ({CAUSA}), ante Su Autoridad con respeto exponemos y pedimos:")
EXORDIO = ("1. VASER LIPO CENTER S.R.L. (NIT/SEPREC N° 183728027), por su Representante Legal LIC. MARVIN GILMAR MEDRANO CHAMOSO "
           "(C.I. 12740296, Poder N° 224/2026, Cert. SEPREC N° 1176350/2026); y 2. DR. IGNACIO PASTOR TAPIA VARGAS (C.I. 1115682 CH.), "
           "solo ad cautelam, sin ser representante de la sociedad (Art. 195 C.Com.); patrocinados por el DR. JULIO CÉSAR SAAVEDRA "
           f"GONZALES (RPA 5571820JCSG), dentro del NUREJ {NUREJ} ({CAUSA}), ante Su Autoridad con respeto exponemos y pedimos:")
ES_CIVIL = NUREJ == "10215380"
if ES_CIVIL:
    EXORDIO = EXORDIO_CIVIL
SECCIONES = [
    ("I. ESTUDIO TÉCNICO PRELIMINAR PRIVADO EN CURSO", [
        "Ponemos en conocimiento de Su Autoridad que, desde el año 2025, se encuentra en curso un estudio técnico preliminar de carácter "
        "privado, en materia de documentoscopía, sobre veinte (20) documentos: once (11) del denominado Grupo I, de fechas comprendidas entre "
        "2022 y septiembre de 2024" + (", entre ellos los documentos de reconocimiento de deuda firmados por las demandadas que sustentan el presente cobro" if NUREJ == "10215380" else "") + ", y nueve (9) documentos de comparación de firmantes del Grupo II.",
        "Dicho estudio no ha concluido ni ha sido legalizado por falta de medios económicos, razón por la cual NO se lo ofrece en este acto "
        "como prueba ni se pide que se le asigne valor alguno. Se lo menciona únicamente para que conste su existencia, reservando su "
        "presentación cuando cuente con la identificación del profesional responsable, su firma y la legalización o apostilla que corresponda "
        "conforme al Convenio de La Haya de 1961 sobre la supresión de la legalización de documentos públicos extranjeros.",
    ]),
    ("II. NECESIDAD DE UNA PERICIA JUDICIAL", [
        "Siendo la autenticidad y la fecha cierta de esos documentos un punto controvertido, corresponde que su verificación se efectúe con "
        "plena validez procesal, mediante perito designado por Su Autoridad, con intervención y control de ambas partes, conforme a las normas "
        "de la prueba pericial de la Ley N° 439 (Arts. 193 y siguientes)" + ("" if NUREJ == "10215380" else ", aplicables por remisión del Art. 252 del Código Procesal del Trabajo") + ", "
        "y en resguardo de la verdad material (Art. 180.I CPE).",
        "Se propone que la pericia sea practicada por el Instituto de Investigaciones Forenses (IDIF) o, en su defecto, por perito documentólogo "
        "inscrito que Su Autoridad designe, sobre los documentos ORIGINALES, que esta parte ofrece depositar en Secretaría bajo cadena de custodia.",
    ]),
    ("III. OFRECIMIENTO DE LA IMPRESORA COMO FUENTE INDUBITADA", [
        "Para que el perito cuente con una fuente de comparación cierta, esta parte ofrece depositar en Secretaría, bajo cadena de custodia, "
        "la impresora láser HP LaserJet Professional P1102w con la que se habrían emitido los documentos, acompañando el documento que acredita "
        "su tenencia y adquisición, y la información de su número de serie.",
        "Se pide que el perito obtenga de dicho equipo impresiones de prueba indubitadas en presencia de las partes, y que sobre ellas compare "
        "la composición del tóner y las marcas mecánicas propias del equipo (defectos del cilindro y del rodillo fusor) con las de los documentos "
        "cuestionados, considerando la evolución del desgaste del equipo y los cambios de cartucho ocurridos desde las fechas de emisión.",
    ]),
    ("IV. PUNTOS DE PERICIA PROPUESTOS", [
        "1) Determinar si en cada documento el texto impreso fue estampado antes o después de la firma manuscrita y de la huella dactilar.",
        "2) Determinar si los documentos se llenaron sobre hojas previamente firmadas en blanco.",
        "3) Establecer si los documentos provienen de una misma fuente de impresión y si esta corresponde a la impresora HP LaserJet Professional P1102w depositada, por comparación con impresiones de prueba indubitadas.",
        "4) Establecer si las características de la tinta y del soporte son compatibles con las fechas que consignan.",
        "5) Cualquier otro punto que Su Autoridad o la parte contraria estimen pertinente.",
    ]),
    ("V. COSTAS DE LA PERICIA", [
        ("Siendo las demandadas quienes ponen en duda la autenticidad de las firmas de los documentos de deuda, se solicita" if NUREJ == "10215380" else "Siendo la parte contraria quien pone en duda la autenticidad de dichos documentos, se solicita") + " que el costo de la pericia sea cubierto "
        "por ella o, subsidiariamente, que se difiera su imposición a la resolución final como parte de las costas, sin que la falta de medios "
        "de esta parte impida la averiguación de la verdad.",
    ]),
]
PETITORIO = [
    "1. Tener presente la existencia del estudio técnico preliminar privado en curso, sin asignarle valor probatorio en este acto, con reserva de su presentación debidamente legalizada.",
    "2. Disponer la producción de PERICIA DOCUMENTOLÓGICA JUDICIAL por el IDIF o por perito designado por Su Autoridad, sobre los documentos originales y los puntos propuestos, con notificación y control de la parte contraria.",
    "3. Disponer que el costo de la pericia corra a cargo de la parte que cuestiona la autenticidad o, subsidiariamente, diferir su imposición a la resolución final.",
    "4. Señalar día y hora para el depósito de los originales y de la impresora HP LaserJet Professional P1102w en Secretaría bajo cadena de custodia, y disponer que el perito obtenga impresiones de prueba indubitadas en presencia de las partes.",
]
OTROSIES = [
    ("Otrosí 1°:", "Se ofrece depositar los documentos originales y la impresora HP LaserJet Professional P1102w, con el documento que acredita su tenencia y su número de serie, en Secretaría en el día y hora que se señale."),
    ("Otrosí 2° (Domicilio):", "Calle Colón N° 526, Of. 1, Sucre; WhatsApp +591 69674560 / +591 76123237; Ciudadanía Digital C.I. 1115682; SIREJ RPA 5571820JCSG."),
]


def build(firmado: bool = False):
    OUT.mkdir(parents=True, exist_ok=True)
    nombre = f"ENVIAR_AL_{JUZ.split('(')[0].strip().upper().replace(' ', '_').replace('°', '')}_{NUREJ}_PERICIA_DOCUMENTOLOGICA_JUDICIAL_A4"
    pdf = OUT / (f"{nombre}_FIRMADO_SIREJ.pdf" if firmado else f"{nombre}.pdf")

    def p1(c, d):
        c.saveState(); c.setStrokeColor(colors.HexColor("#555555")); c.setLineWidth(0.5)
        c.line(3 * cm, 2.35 * cm, W - 3 * cm, 2.35 * cm); c.setFont("Arial", 10.5)
        c.drawCentredString(W / 2, 1.8 * cm, str(c.getPageNumber())); c.restoreState()

    def p2(c, d):
        c.saveState(); y = H - 4.05 * cm; c.setFont("Arial-Bold", 8.8)
        c.drawString(3 * cm, y, f"NUREJ: {NUREJ}  |  {JUZ}")
        c.setStrokeColor(colors.HexColor("#666666")); c.setLineWidth(0.5)
        c.line(3 * cm, y - 0.14 * cm, W - 3 * cm, y - 0.14 * cm); c.line(3 * cm, 2.35 * cm, W - 3 * cm, 2.35 * cm)
        c.setFont("Arial", 10.5); c.drawCentredString(W / 2, 1.8 * cm, str(c.getPageNumber())); c.restoreState()

    doc = BaseDocTemplate(str(pdf), pagesize=A4)
    doc.addPageTemplates([
        PageTemplate(id="First", frames=[Frame(3 * cm, 3 * cm, W - 6 * cm, H - 8 * cm, 0, 0, 0, 0)], onPage=p1),
        PageTemplate(id="Later", frames=[Frame(3 * cm, 3 * cm, W - 6 * cm, H - 7.6 * cm, 0, 0, 0, 0)], onPage=p2)])
    st = [NextPageTemplate("Later"), Paragraph(f"NUREJ: {NUREJ}  |  {CAUSA}", M.st_nurej_box), Paragraph(DEST, M.st_dest),
          Paragraph(SUMA, M.st_suma), Paragraph(EXORDIO, M.st_p)]
    for t, ps in SECCIONES:
        st.append(Paragraph(t, M.st_h)); st += [Paragraph(x, M.st_p) for x in ps]
    st.append(Paragraph("VI. PETITORIO", M.st_h)); st += [Paragraph(x, M.st_bullet) for x in PETITORIO]
    st += [Paragraph(f"<b>{a}</b> {b}", M.st_p) for a, b in OTROSIES]
    from reportlab.platypus import Image as RLImage
    sig_dir = OUT / "_sig"; sig_dir.mkdir(exist_ok=True)
    imgs = {"Lic. Marvin G. Medrano Ch.": M.optimizar_firma(M.SIG_MARVIN_SRC, sig_dir / "m.png"),
            "Dr. Ignacio P. Tapia Vargas": M.optimizar_firma(M.SIG_TAPIA_SRC, sig_dir / "t.png"),
            "Dr. Julio César Saavedra G.": M.optimizar_firma(M.SIG_ABOG_SRC, sig_dir / "a.png")}
    def cel(a, b):
        top = RLImage(str(imgs[a]), width=3.5 * cm, height=1.3 * cm, kind="proportional") if firmado else Spacer(1, 1.3 * cm)
        return [top, Paragraph(f"<b>{a}</b><br/>{b}", M.st_sig)]
    fila = [cel("Lic. Marvin G. Medrano Ch.", "Rep. Legal VASER LIPO CENTER S.R.L.")]
    if not ES_CIVIL:
        fila.append(cel("Dr. Ignacio P. Tapia Vargas", "Ad cautelam, no representante"))
    fila.append(cel("Dr. Julio César Saavedra G.", "Abogado · RPA 5571820JCSG"))
    firmas = Table([fila], colWidths=[15 * cm / len(fila)] * len(fila))
    firmas.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "BOTTOM"), ("ALIGN", (0, 0), (-1, -1), "CENTER")]))
    st.append(KeepTogether([Paragraph("Será justicia. — Sucre, 04 de diciembre de 2026.", M.st_fecha), firmas]))
    doc.build(st)
    if firmado:
        print(pdf)
        return pdf
    shutil.copy2(pdf, M.ROJA_DIR / pdf.name)

    from docx import Document
    from docx.shared import Pt
    d = Document(); d.styles["Normal"].font.name = "Arial"; d.styles["Normal"].font.size = Pt(13)
    for t in (f"NUREJ: {NUREJ} | {CAUSA}", DEST, SUMA):
        d.add_paragraph().add_run(t).bold = True
    d.add_paragraph(EXORDIO)
    for t, ps in SECCIONES:
        d.add_paragraph().add_run(t).bold = True
        for x in ps: d.add_paragraph(x)
    d.add_paragraph().add_run("VI. PETITORIO").bold = True
    for x in PETITORIO: d.add_paragraph(x)
    for a, b in OTROSIES:
        p = d.add_paragraph(); p.add_run(a + " ").bold = True; p.add_run(b)
    d.add_paragraph("Será justicia. — Sucre, 04 de diciembre de 2026.")
    docx = OUT / f"{nombre}.docx"; d.save(str(docx)); shutil.copy2(docx, M.ROJA_DIR / docx.name)
    print(pdf, docx, sep="\n")


if __name__ == "__main__":
    build()
