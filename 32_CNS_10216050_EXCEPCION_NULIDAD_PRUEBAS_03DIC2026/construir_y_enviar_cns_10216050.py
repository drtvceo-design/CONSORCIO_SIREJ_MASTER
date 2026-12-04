#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CNS 10216050 (Juzgado 4 Trabajo, Exp. 03/26): Excepcion + Incidente de Nulidad + Pruebas + Conminatoria.
Reutiliza los helpers verificados de construir_y_enviar_6_sirej_cns_pedro_sarah_03dic2026.py.
Uso:  python este.py --compilar   (solo PDF, no envia)
      python este.py --enviar     (compila y sube por SIREJ-WEB, cero WEBSI)
"""
from __future__ import annotations

import json
import shutil
import subprocess
import sys
import time
from pathlib import Path

BASE_DIR = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
sys.path.insert(0, str(BASE_DIR))
import construir_y_enviar_6_sirej_cns_pedro_sarah_03dic2026 as M  # noqa: E402
from pypdf import PdfReader, PdfWriter  # noqa: E402
from reportlab.lib.pagesizes import A4  # noqa: E402
from reportlab.lib.units import cm  # noqa: E402
from reportlab.platypus import (BaseDocTemplate, Frame, Image as RLImage, KeepTogether,  # noqa: E402
                                NextPageTemplate, PageTemplate, Paragraph, Spacer, Table, TableStyle)

OUT = BASE_DIR / "32_CNS_10216050_EXCEPCION_NULIDAD_PRUEBAS_03DIC2026"
TMP_SIG = OUT / "_sig"
MUTAB = Path("/Users/kuchimac/.gemini/antigravity/brain/3a873218-9b90-4c18-b586-5fe98877c63f/scratch/cns_drive/MUTABILIDAD_CNS.pdf")
W, H = A4

ITEM = {
    "orden": 1,
    "tag": "01_CNS_10216050_JUZGADO_4_TRABAJO",
    "nurej": "10216050",
    "clonado": None,
    "es_sala": False,
    "forzar_lugar_secundario": False,
    "idunidad_objetivo": "18010004",
    "juzgado_objetivo_substr": "TRAB. Y SEG. SOCIAL 4",
    "juzgado_nombre": "Juzgado 4° de Partido del Trabajo y Seguridad Social (Sucre)",
    "actor": "CAJA NACIONAL DE SALUD REGIONAL CHUQUISACA",
    "caso": "CNS c/ VASER LIPO CENTER S.R.L. (Exp. 03/26) — Excepción, Nulidad, Pruebas y Conminatoria de Exhibición",
    "cargos_prev": "",
    "descripcion": "EXCEPCION INCIDENTE NULIDAD AUTO S/N 26/11/2026 PRUEBAS CERO TRABAJADORES DESDE MARZO 2022 CONMINATORIA EXHIBICION PLANILLAS AV 223/2026 AV 131/2026",
}

SUMA = (
    "SUMA: 1) OPONE EXCEPCIONES COACTIVAS (INEXISTENCIA DE OBLIGACIÓN, FALTA DE FUERZA EJECUTIVA DEL TÍTULO Y FALTA DE LEGITIMACIÓN PASIVA); "
    "2) PLANTEA INCIDENTE DE NULIDAD DEL AUTO SIN NÚMERO DE 26/11/2026 Y DE LAS MEDIDAS CONTRA PERSONA NATURAL; "
    "3) PRESENTA PRUEBAS; 4) CONMINATORIA DE EXHIBICIÓN DE PLANILLAS, NOMBRES Y C.I. EN 48 HORAS Y OFICIOS; "
    "5) RESERVA DE NO NOTIFICACIÓN TÁCITA.- OTROSÍES."
)
EXORDIO = (
    "1. VASER LIPO CENTER S.R.L. (NIT/SEPREC N° 183728027), por su Representante Legal vigente LIC. MARVIN GILMAR MEDRANO CHAMOSO "
    "(C.I. 12740296, Poder N° 224/2026 QR: F37moRvsfJC2, Cert. SEPREC N° 1176350/2026 QR: GX5X12Y891, Art. 120 in fine CPT); y "
    "2. DR. IGNACIO PASTOR TAPIA VARGAS (C.I. 1115682 CH.), que comparece SOLO ad cautelam, SIN ser representante de la empresa, bajo reserva expresa "
    "del Art. 195 C.Com., SCP 0140/2019-S2, AV N° 131/2026 y AV N° 223/2026; patrocinados por el DR. JULIO CÉSAR SAAVEDRA GONZALES (RPA 5571820JCSG), "
    "en el NUREJ 10216050 (Exp. N° 03/26, Coactivo Social, Nota de Cargo N° 233-0011/2026, Bs. 48.561,19) seguido por la CAJA NACIONAL DE SALUD, "
    "ante Su Autoridad con respeto exponemos y pedimos:"
)
SECCIONES = [
    ("I. LA CNS NO PRUEBA TRABAJADOR ALGUNO: SU PROPIO ERP CONFIESA «ÚLTIMA COTIZACIÓN MARZO 2022»", [
        "La Nota de Cargo reclama 38 meses (jul/2023 a ago/2026) por «Tasa de Oficio», es decir, por un supuesto presuntivo. No se identifica ni UN SOLO trabajador "
        "dependiente (nombre, C.I., aviso de afiliación, planilla, boleta o atención médica). En las citaciones administrativas a las que se asistió jamás se exhibió una planilla.",
        "La propia CNS aportó al legajo CITE ARS-293/2026 (fs. 009 y 011; INF-UJCS 034/2026 fs. 029; TCR-312-082/26 fs. 014) las capturas de su sistema ERP (erp.cns.salud.bo, "
        "impresas el 13/08/2026) donde consta «Última Cotización: 788.96 MARZO 2022». Marzo de 2022 es el mes de la Sentencia de Divorcio (18/03/2022, NUREJ 10121458); "
        "luego vino la Revocatoria de Poder N° 173/2022 (15/06/2022, Notaría Amelia Acho) y el Acta de 22/09/2022. Desde entonces la sociedad está en división patrimonial, "
        "con NIT 183728027 SIN MOVIMIENTO y matrícula SEPREC mantenida al día solo para concluir esa división; los ambientes de Calle Colón N° 526 se particionaron y alquilan "
        "a terceros, lo que es un arrendamiento civil y no una relación laboral. Cero dependientes desde marzo de 2022.",
        "La liquidación adjunta a la demanda es además materialmente inconsistente: fila «2032 NOVIEMBRE», cifra truncada «,74» en 2025 agosto, diferencia de 409,38 UFV "
        "(14.366,62 frente a 13.957,24) y cobro de febrero y marzo de 2026.",
    ]),
    ("II. NULIDAD DEL AUTO SIN NÚMERO DE 26/11/2026 (ID 18610870) Y DE LAS MEDIDAS CONTRA PERSONA NATURAL", [
        "El auto carece de numeración en el Libro de Tomas de Razón (Art. 94.I Ley 025), y concede medidas ASFI, Derechos Reales y Tránsito contra «IGNACIO PASTOR TAPIA VARGAS, "
        "C.I. 1115682», cuando la propia demanda (pág. 2) declara que no persigue bienes personales (contradicción interna). El demandado es VASER LIPO CENTER S.R.L., persona "
        "jurídica distinta de sus socios (Art. 195 C.Com.).",
        "La Sala Social 1ª, en el Auto de Vista Firme N° 131/2026 (02/09/2026), excluyó al socio cuotista y declaró nula de pleno derecho (Art. 477 CC) toda obligación, firma o cobro "
        "arrancado durante la detención del 12/02/2026 al 05/03/2026; y en el Auto de Vista N° 223/2026 (27/11/2026, Tomo XXXI, fs. 133-136, NUREJ 10110331, de este mismo Juzgado) "
        "ratificó esa exclusión y dirigió todo trámite a VASER LIPO CENTER S.R.L. por el Lic. Marvin Medrano. Cobrar febrero y marzo de 2026 y congelar cuentas personales desacata ambos autos.",
        "Los pagos ya realizados no se desconocen: Bs. 15.000 se aplicaron en el coactivo NUREJ 10156331 (deuda original Bs. 10.134,87, con restitución pendiente) y Bs. 10.000 fueron "
        "depositados el 04/09/2026 en el NUREJ 10140091, además de Bs. 4.000 y Bs. 3.000 de 2022 reconocidos por la CNS (CITE UCJ-156/25). Procede la compensación.",
    ]),
    ("III. CONMINATORIA DE EXHIBICIÓN Y OFICIOS", [
        "Conforme a los Arts. 147, 150 y 157.III CPC (por remisión del Art. 252 CPT), se pide conminar a la CNS a exhibir en 48 horas: nombre completo y C.I. de cada supuesto trabajador, "
        "aviso de afiliación, planillas de sueldos y toda atención médica prestada en el periodo reclamado, bajo apercibimiento de tener por inexistente la relación laboral. "
        "Se pide oficiar al SIN (NIT sin movimiento), a la Gestora Pública de la Seguridad Social (aportes) y al Ministerio de Trabajo (ROE y planillas) para informar si existió algún dependiente desde marzo de 2022.",
    ]),
    ("IV. RESERVA DE NO NOTIFICACIÓN TÁCITA", [
        "Esta presentación NO constituye notificación tácita ni consentimiento del Auto sin número de 26/11/2026 ni de las diligencias previas, cuyos vicios se denuncian; "
        "el plazo, de computarse, lo es desde la notificación personal válida de un auto numerado y registrado.",
    ]),
]
PETITORIO = [
    "1. Admitir las excepciones coactivas y declarar la inexistencia de la obligación y la inhabilidad del título (Nota de Cargo N° 233-0011/2026).",
    "2. Declarar la NULIDAD del Auto sin número de 26/11/2026 (ID 18610870) y dejar sin efecto de inmediato toda medida contra el Dr. Ignacio Pastor Tapia Vargas, oficiando a ASFI, Derechos Reales y Tránsito (Art. 195 C.Com.; AV 131/2026; AV 223/2026).",
    "3. Reconocer a VASER LIPO CENTER S.R.L. por el Lic. Marvin Gilmar Medrano Chamoso (Poder 224/2026; SEPREC 1176350/2026) y tener por ad cautelam la comparecencia del socio.",
    "4. Disponer la conminatoria de exhibición en 48 horas y los oficios al SIN, Gestora Pública y Ministerio de Trabajo.",
    "5. Subsidiariamente, reposición con alternativa de apelación en efecto devolutivo o suspensivo (Art. 260.I CPC), remitiendo testimonio íntegro en 24 horas.",
]
OTROSIES = [
    ("Otrosí 1° (Prueba):",
     "Se adjuntan: P-1 AV N° 223/2026 (27/11/2026), AV N° 131/2026 (02/09/2026), SEPREC 1176350/2026 y Poder 224/2026 (con QR); P-2 extracto (pp. 17-20) del memorial presentado el 02/12/2026 "
     "en el NUREJ 10140091 que transcribe las fs. 009 y 011 del legajo CNS ARS-293/2026 («Última Cotización: 788.96 MARZO 2022»). Se ofrecen además, para su incorporación: "
     "Revocatoria 173/2022, Sentencia de Divorcio de 18/03/2022, Actas 22/09/2022 y constancia SIAT de NIT sin movimiento, y se pide a la CNS exhibir los originales de las capturas ERP."),
    ("Otrosí 2° (Domicilio telemático):",
     "Calle Colón N° 526, Of. 1; WhatsApp +591 69674560 / +591 76123237; Ciudadanía Digital C.I. 1115682; SIREJ RPA 5571820JCSG."),
    ("Otrosí 3° (Reserva):", "Se reserva denuncia ante ASUSS, Consejo de la Magistratura y acciones constitucionales ante cualquier ejecución contra el socio cuotista."),
]


def _rom(n):
    r = ""
    for v, sym in ((10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")):
        while n >= v:
            r += sym; n -= v
    return r


def compilar() -> Path:
    for d in (OUT, TMP_SIG, M.ROJA_DIR):
        d.mkdir(parents=True, exist_ok=True)
    s_m = M.optimizar_firma(M.SIG_MARVIN_SRC, TMP_SIG / "m.png")
    s_t = M.optimizar_firma(M.SIG_TAPIA_SRC, TMP_SIG / "t.png")
    s_a = M.optimizar_firma(M.SIG_ABOG_SRC, TMP_SIG / "a.png")

    def sig(con):
        def cell(img, l1, l2):
            it = [RLImage(str(img), width=3.5 * cm, height=1.3 * cm, kind="proportional")] if con else [Spacer(1, 1.3 * cm)]
            it.append(Paragraph(f"<b>{l1}</b><br/>{l2}", M.st_sig))
            return it
        t = Table([[cell(s_m, "Lic. Marvin G. Medrano Ch.", "Rep. Legal VASER LIPO CENTER S.R.L.<br/>Poder 224/2026 · SEPREC 183728027"),
                    cell(s_t, "Dr. Ignacio P. Tapia Vargas", "Socio Cuotista (Ad Cautelam, no representante)<br/>Reserva Art. 195 C.Com. · C.I. 1115682"),
                    cell(s_a, "Dr. Julio César Saavedra G.", "Abogado Patrocinante<br/>RPA N° 5571820JCSG · ICACH 4582")]],
                  colWidths=[5 * cm] * 3)
        t.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "BOTTOM"), ("ALIGN", (0, 0), (-1, -1), "CENTER")]))
        return t

    def render(path: Path, con: bool):
        doc = BaseDocTemplate(str(path), pagesize=A4)
        f1 = Frame(3 * cm, 3 * cm, W - 6 * cm, H - 8 * cm, leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0, id="f1")
        f2 = Frame(3 * cm, 3 * cm, W - 6 * cm, H - 7.6 * cm, leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0, id="f2")
        p1, p2 = _dec()
        doc.addPageTemplates([PageTemplate(id="First", frames=[f1], onPage=p1), PageTemplate(id="Later", frames=[f2], onPage=p2)])
        st = [NextPageTemplate("Later")]
        st.append(Paragraph("NUREJ: 10216050  |  Exp. N° 03/26 — Coactivo Social C.N.S. c/ VASER LIPO CENTER S.R.L.", M.st_nurej_box))
        st.append(Paragraph("SEÑORA JUEZ DEL JUZGADO CUARTO DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL DE SUCRE", M.st_dest))
        st.append(Paragraph(SUMA, M.st_suma))
        st.append(Paragraph(EXORDIO, M.st_p))
        for tit, pars in SECCIONES:
            st.append(Paragraph(tit, M.st_h))
            for tx in pars:
                st.append(Paragraph(tx, M.st_p))
        st.append(Paragraph(_rom(len(SECCIONES) + 1) + ". PETITORIO CONCRETO", M.st_h))
        for it in PETITORIO:
            st.append(Paragraph(it, M.st_bullet))
        for ot, tx in OTROSIES:
            st.append(Paragraph(f"<b>{ot}</b> {tx}", M.st_p))
        st.append(KeepTogether([Paragraph("Será justicia. — Sucre, 04 de diciembre de 2026.", M.st_fecha), sig(con)]))
        doc.build(st)

    def _dec():
        from reportlab.lib import colors
        def p1(c, d):
            c.saveState(); c.setStrokeColor(colors.HexColor("#555555")); c.setLineWidth(0.5)
            c.line(3 * cm, 2.35 * cm, W - 3 * cm, 2.35 * cm); c.setFont("Arial", 10.5)
            c.drawCentredString(W / 2, 1.8 * cm, str(c.getPageNumber())); c.restoreState()
        def p2(c, d):
            c.saveState(); y = H - 4.05 * cm
            c.setFont("Arial-Bold", 8.8); c.drawString(3 * cm, y, "NUREJ: 10216050  |  Juzgado 4° del Trabajo (Sucre)")
            c.setStrokeColor(colors.HexColor("#666666")); c.setLineWidth(0.5)
            c.line(3 * cm, y - 0.14 * cm, W - 3 * cm, y - 0.14 * cm); c.line(3 * cm, 2.35 * cm, W - 3 * cm, 2.35 * cm)
            c.setFont("Arial", 10.5); c.drawCentredString(W / 2, 1.8 * cm, str(c.getPageNumber())); c.restoreState()
        return p1, p2

    limpio = OUT / "ENVIAR_AL_JUZGADO_4_TRABAJO_10216050_EXCEPCION_NULIDAD_PRUEBAS_A4.pdf"
    tmp = OUT / "_tmp_firm.pdf"
    render(limpio, False)
    shutil.copy2(limpio, M.ROJA_DIR / limpio.name)
    render(tmp, True)
    w = PdfWriter()
    for pg in PdfReader(str(tmp)).pages:
        w.add_page(pg)
    if M.ANEXO_AV223.exists():
        for pg in PdfReader(str(M.ANEXO_AV223)).pages:
            w.add_page(pg)
    mr = PdfReader(str(MUTAB))
    for i in range(16, 20):  # paginas 17-20
        w.add_page(mr.pages[i])
    final = OUT / "10216050_FIRMADO_CON_PRUEBAS_SIREJ.pdf"
    with open(final, "wb") as f:
        w.write(f)
    tmp.unlink(missing_ok=True)
    mb = final.stat().st_size / 1048576
    ITEM.update({"pdf_sirej": final, "pdf": final, "pdf_limpio": limpio, "mb_sirej": round(mb, 2), "pags_sirej": len(PdfReader(str(final)).pages)})
    print(f"PDF final: {final} | {ITEM['pags_sirej']}p | {mb:.2f} MB", flush=True)
    if mb >= 1.85:
        raise RuntimeError(f"PDF excede 1.85 MB: {mb:.2f}")
    return final


def enviar():
    from playwright.sync_api import sync_playwright
    M.OUT_CARGOS.mkdir(parents=True, exist_ok=True)
    subprocess.run(["osascript", "-e", 'tell application "Google Chrome" to activate'], check=False)
    with sync_playwright() as pw:
        browser = M.conectar_cdp_paciente(pw, timeout_ms=90000)
        tabs = [pg for ctx in browser.contexts for pg in ctx.pages if "sirej.organojudicial.gob.bo/admin" in pg.url]
        page = tabs[-1] if tabs else browser.contexts[0].new_page()
        if "sirej.organojudicial.gob.bo/admin" not in page.url:
            page.goto("https://sirej.organojudicial.gob.bo/admin", wait_until="domcontentloaded", timeout=45000)
            time.sleep(3)
        page.bring_to_front(); page.keyboard.press("Escape"); time.sleep(0.35)
        cdp = page.context.new_cdp_session(page); cdp.send("Page.enable")
        res = M.enviar_uno_seguro(page, cdp, ITEM)
    (OUT / "REPORTE_ENVIO_10216050.json").write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    compilar()
    if "--enviar" in sys.argv:
        enviar()
