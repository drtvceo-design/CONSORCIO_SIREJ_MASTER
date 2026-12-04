#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Genera la estructura (Markdown y PDF A4) del memorial NUREJ 10216050."""
from __future__ import annotations

import shutil
import sys
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import (
    BaseDocTemplate,
    Frame,
    NextPageTemplate,
    PageTemplate,
    Paragraph,
)

DIR_32 = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER/32_CNS_10216050_EXCEPCION_NULIDAD_PRUEBAS_03DIC2026")
sys.path.insert(0, str(DIR_32))
import memorial_contundente_v2 as V  # noqa: E402

W, H = A4
MD_OUT = DIR_32 / "ESTRUCTURA_MEMORIAL_10216050.md"
PDF_OUT = DIR_32 / "ESTRUCTURA_MEMORIAL_10216050_JUZGADO_4_TRABAJO_A4.pdf"
PDF_ROJA = V.C.M.ROJA_DIR / PDF_OUT.name

RECURSOS_SIGUIENTES = [
    "Enmienda y complementación en 24 horas (Art. 226 CPC) apenas se practique notificación formal válida.",
    "Reposición con alternativa de apelación en efecto suspensivo o devolutivo inmediato (nunca diferido).",
    "Provisión de recaudos dentro de las 48 horas si se concede alzada en efecto devolutivo.",
    "Queja directa o compulsa ante la Sala Social 1ª si se deniega la apelación, se restringe el efecto o se retiene el testimonio.",
    "Acción de Libertad inmediata si se libra o ejecuta mandamiento de apremio contra el socio excluido.",
    "Acción de Amparo Constitucional si persiste el desacato a los Autos de Vista 131/2026 y 223/2026.",
    "Denuncia disciplinaria ante el Consejo de la Magistratura por autos sin número y retención o cuaderno paralelo.",
    "Queja ante la ASUSS contra la CNS por cobro mediante Tasa de Oficio sin trabajadores ni exhibición de planillas.",
    "Solicitud administrativa de baja o suspensión patronal ante la CNS con efecto retroactivo a marzo de 2022.",
]


def resumen_25_palabras(pars: list[str]) -> str:
    texto = " ".join(pars[0].split()) if pars else ""
    palabras = texto.split()
    if len(palabras) <= 25:
        return texto
    return " ".join(palabras[:25]) + "..."


def construir_markdown() -> str:
    n_pet = V._rom(len(V.C.SECCIONES) + 1)
    lineas = [
        "# Estructura del Memorial (NUREJ 10216050)",
        "",
        "## Encabezado y Partes",
        "- **NUREJ:** 10216050 (Exp. N° 03/26, Coactivo Social C.N.S., Bs. 48.561,19)",
        "- **Juzgado:** Juzgado 4° de Partido del Trabajo y Seguridad Social de Sucre",
        "- **Parte 1 (Empleador societario):** VASER LIPO CENTER S.R.L. (NIT/SEPREC 183728027), representada por Lic. Marvin Gilmar Medrano Chamoso (C.I. 12740296, Poder N° 224/2026, Cert. SEPREC N° 1176350/2026).",
        "- **Parte 2 (Socio ad cautelam):** Dr. Ignacio Pastor Tapia Vargas (C.I. 1115682 CH.), comparece solo ad cautelam, no representante, bajo reserva Art. 195 C.Com., AV 131/2026 y AV 223/2026.",
        "- **Abogado patrocinante:** Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG, ICACH 4582).",
        "",
        "## SUMA",
        V.C.SUMA,
        "",
        "## Estructura por Secciones",
    ]
    for idx, (tit, pars) in enumerate(V.C.SECCIONES, start=1):
        lineas.append(f"{idx}. **{tit}:** {resumen_25_palabras(pars)}")
    lineas.append(
        f"{len(V.C.SECCIONES) + 1}. **{n_pet}. PETITORIO CONCRETO:** Solicitudes concretas de exclusión definitiva, nulidad, excepciones, compensación, conminatoria de exhibición en 48 horas, oficios, no apremio y habilitación SIREJ-WEB."
    )
    lineas.extend(["", f"## {n_pet}. Petitorio Concreto"])
    for p in V.C.PETITORIO:
        lineas.append(f"- {p}")
    lineas.extend(["", "## Otrosíes"])
    for ot, tx in V.C.OTROSIES:
        lineas.append(f"- **{ot}** {tx}")
    lineas.extend(["", "## Recursos siguientes"])
    for rec in RECURSOS_SIGUIENTES:
        lineas.append(f"- {rec}")
    lineas.append("")
    return "\n".join(lineas)


def construir_pdf() -> None:
    V.C.M.ROJA_DIR.mkdir(parents=True, exist_ok=True)
    M = V.C.M
    n_pet = V._rom(len(V.C.SECCIONES) + 1)

    st_h_sm = ParagraphStyle(
        "HSM",
        parent=M.st_h,
        fontSize=10.5,
        leading=12.8,
        spaceBefore=4,
        spaceAfter=2,
    )
    st_p_sm = ParagraphStyle(
        "PSM",
        parent=M.st_p,
        fontSize=9.8,
        leading=12.0,
        spaceAfter=2.2,
    )
    st_b_sm = ParagraphStyle(
        "BSM",
        parent=M.st_bullet,
        fontSize=9.5,
        leading=11.6,
        leftIndent=11,
        firstLineIndent=-8,
        spaceAfter=1.8,
    )
    st_suma_sm = ParagraphStyle(
        "SUMASM",
        parent=M.st_suma,
        fontSize=9.6,
        leading=11.8,
        spaceAfter=3,
    )
    st_box_sm = ParagraphStyle(
        "BOXSM",
        parent=M.st_nurej_box,
        fontSize=10.8,
        leading=13.2,
        spaceAfter=3,
    )

    def p1(canvas, doc):
        canvas.saveState()
        canvas.setStrokeColor(colors.HexColor("#555555"))
        canvas.setLineWidth(0.5)
        canvas.line(3.0 * cm, 2.35 * cm, W - 3.0 * cm, 2.35 * cm)
        canvas.setFont("Arial", 10.0)
        canvas.setFillColor(colors.black)
        canvas.drawCentredString(W / 2.0, 1.80 * cm, str(canvas.getPageNumber()))
        canvas.restoreState()

    def p2(canvas, doc):
        canvas.saveState()
        y_c = H - 4.05 * cm
        canvas.setFont("Arial-Bold", 8.8)
        canvas.setFillColor(colors.HexColor("#222222"))
        canvas.drawString(3.0 * cm, y_c, "ESTRUCTURA MEMORIAL | NUREJ: 10216050 | Juzgado 4° del Trabajo (Sucre)")
        canvas.setStrokeColor(colors.HexColor("#666666"))
        canvas.setLineWidth(0.5)
        canvas.line(3.0 * cm, y_c - 0.14 * cm, W - 3.0 * cm, y_c - 0.14 * cm)
        canvas.line(3.0 * cm, 2.35 * cm, W - 3.0 * cm, 2.35 * cm)
        canvas.setFont("Arial", 10.0)
        canvas.setFillColor(colors.black)
        canvas.drawCentredString(W / 2.0, 1.80 * cm, str(canvas.getPageNumber()))
        canvas.restoreState()

    doc = BaseDocTemplate(str(PDF_OUT), pagesize=A4)
    f1 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 8.0 * cm, leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0, id="f1")
    f2 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 7.6 * cm, leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0, id="f2")
    doc.addPageTemplates([PageTemplate(id="First", frames=[f1], onPage=p1), PageTemplate(id="Later", frames=[f2], onPage=p2)])

    story = [
        NextPageTemplate("Later"),
        Paragraph("ESTRUCTURA DEL MEMORIAL | NUREJ: 10216050 | Exp. N° 03/26", st_box_sm),
        Paragraph(
            "<b>Juzgado:</b> Juzgado 4° de Partido del Trabajo y Seguridad Social de Sucre<br/>"
            "<b>Partes:</b> VASER LIPO CENTER S.R.L. (NIT/SEPREC 183728027) vía Lic. Marvin Gilmar Medrano Chamoso (C.I. 12740296, Poder 224/2026); "
            "Dr. Ignacio Pastor Tapia Vargas solo ad cautelam (no representante, reserva Art. 195 C.Com., AV 131/2026 y AV 223/2026); "
            "Abogado: Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG).",
            st_p_sm,
        ),
        Paragraph(V.C.SUMA, st_suma_sm),
        Paragraph("ESTRUCTURA DE SECCIONES (16 BLOQUES)", st_h_sm),
    ]
    for idx, (tit, pars) in enumerate(V.C.SECCIONES, start=1):
        story.append(Paragraph(f"{idx}. <b>{tit}:</b> {resumen_25_palabras(pars)}", st_b_sm))
    story.append(
        Paragraph(
            f"{len(V.C.SECCIONES) + 1}. <b>{n_pet}. PETITORIO CONCRETO:</b> Solicitudes de exclusión, nulidad, excepciones, compensación, exhibición en 48 horas, oficios, no apremio y habilitación SIREJ-WEB.",
            st_b_sm,
        )
    )

    story.append(Paragraph(f"{n_pet}. PETITORIO CONCRETO", st_h_sm))
    for p in V.C.PETITORIO:
        story.append(Paragraph(p, st_b_sm))

    story.append(Paragraph("OTROSÍES", st_h_sm))
    for ot, tx in V.C.OTROSIES:
        story.append(Paragraph(f"<b>{ot}</b> {tx}", st_b_sm))

    story.append(Paragraph("RECURSOS SIGUIENTES", st_h_sm))
    for i, rec in enumerate(RECURSOS_SIGUIENTES, start=1):
        story.append(Paragraph(f"{i}. {rec}", st_b_sm))

    doc.build(story)
    shutil.copy2(PDF_OUT, PDF_ROJA)


def main() -> None:
    MD_OUT.write_text(construir_markdown(), encoding="utf-8")
    construir_pdf()
    print(f"MD: {MD_OUT}")
    print(f"PDF: {PDF_OUT}")
    print(f"PDF Carpeta Roja: {PDF_ROJA}")


if __name__ == "__main__":
    main()
