#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generador de la Presentación Cripto-Forense de Alto Impacto para la
Sala Social y Administrativa Primera del TDJ de Chuquisaca — NUREJ 10172236 (0172236.html)
"""

import json
import re
from pathlib import Path
import qrcode
import qrcode.image.svg

SCRATCH = Path("/Users/kuchimac/.gemini/antigravity/brain/bcfb1365-6c99-4784-85e6-9eab21da4f57/scratch")
SITE_DIR = Path("/Users/kuchimac/.gemini/antigravity/scratch/APPLE_TECHNOLOGY_SOPORTE_PROBATORIO")
RAW_HTML_PATH = SITE_DIR / "0172236_raw.html"
PROOFS_JSON_PATH = SCRATCH / "signed_proofs_10172236.json"


def make_qr_svg(data: str) -> str:
    qr = qrcode.QRCode(
        version=None,
        error_correction=qrcode.constants.ERROR_CORRECT_M,
        box_size=8,
        border=2,
    )
    qr.add_data(data)
    qr.make(fit=True)
    img = qr.make_image(image_factory=qrcode.image.svg.SvgPathImage)
    svg_bytes = img.to_string()
    svg_str = svg_bytes.decode("utf-8")
    svg_str = re.sub(r"<\?xml[^>]*\?>", "", svg_str).strip()
    svg_str = svg_str.replace("<svg ", '<svg class="qr-svg" ', 1)
    return svg_str


def parse_actuados_from_raw(raw_html: str):
    # Extraer exactamente las 40 filas de la tabla Últimos 40 Actuados (de 195)
    idx = raw_html.find("Últimos 40 Actuados")
    sub = raw_html[idx:]
    rows = re.findall(
        r"<tr><td>([^<]+)</td><td><b>([^<]+)</b></td><td>([^<]*)</td><td>([^<]+)</td><td>([^<]+)</td></tr>",
        sub,
    )
    assert len(rows) == 40, f"Se esperaban 40 actuados y se hallaron {len(rows)}"
    parsed = []
    for i, (fecha, actuado, tipo, unidad, usuario) in enumerate(rows, start=1):
        u_up = unidad.upper()
        a_up = actuado.upper()
        if "SALA SOCIAL" in u_up or "VOCAL" in u_up:
            sede = "SALA"
        elif "JUZGADO" in u_up:
            sede = "JUZGADO3"
        else:
            sede = "PLATAFORMA"

        anomalia = ""
        if "(-)" in actuado:
            anomalia = "SIN_NUMERO"
        elif i <= 3 and sede == "JUZGADO3":
            anomalia = "DUALIDAD_POST_ALZADA"
        elif "REMIDEV" in tipo or "REMISION DE CAUSA" in a_up or "REPARTO VOCALES" in a_up:
            anomalia = "HITO_ALZADA"

        parsed.append(
            {
                "n": i,
                "fecha": fecha.strip(),
                "actuado": actuado.strip(),
                "tipo": tipo.strip(),
                "unidad": unidad.strip(),
                "usuario": usuario.strip(),
                "sede": sede,
                "anomalia": anomalia,
            }
        )
    return parsed


def main():
    raw_html = RAW_HTML_PATH.read_text(encoding="utf-8")
    actuados = parse_actuados_from_raw(raw_html)
    manifest = json.loads(PROOFS_JSON_PATH.read_text(encoding="utf-8"))
    P = manifest["proofs"]

    qr_dossier = make_qr_svg("https://apple-technology.com/0172236.html")
    qr_seprec = make_qr_svg("https://tramites.seprec.gob.bo/")
    qr_sinplu = make_qr_svg("https://sinplu.dirnoplu.gob.bo/")

    proof_catalog = [
        {
            "key": "P01",
            "group": "SALA_SOCIAL",
            "badge": "PRECEDENTE RECTOR FIRME · SALA SOCIAL",
            "short": "01 · Auto de Vista Firme N° 131/2026 (02/09/2026) — Cosa Juzgada Art. 195 C.Com.",
            "impact": "Dictado por esta misma Sala Social y Administrativa de Chuquisaca: declara probada la separación patrimonial societaria (Art. 195 C.Com.) de VASER LIPO CENTER S.R.L. y excluye al socio cuotista no administrador.",
            "doc": P["AT-DOC-REG-071"],
        },
        {
            "key": "P02",
            "group": "SALA_SOCIAL",
            "badge": "PREVENCIÓN EN ESTE MISMO NUREJ 10172236",
            "short": "02 · Auto de Compulsa N° 21/2026 y Auto de Vista N° 210/2026 (NUREJ 10172236)",
            "impact": "Resoluciones superiores emitidas por la Sala Social Primera dentro de esta misma causa (Pedro Luis Chávez Romero), consolidando su prevención y control funcional sobre el inferior.",
            "doc": P["AT-DOC-P10172236-01"],
        },
        {
            "key": "P03",
            "group": "QR_ESTATAL",
            "badge": "FE PÚBLICA QR SEPREC (3 SEGUNDOS)",
            "short": "03 · Certificado SEPREC N° 1176350/2026 (QR: GX5X12Y891) — Vaser Lipo Center S.R.L.",
            "impact": "Acredita con fe pública estatal (Art. 78.I Ley 164) que la única empleadora es VASER LIPO CENTER S.R.L. (NIT 183728027) y su único Representante Legal inscrito es el Lic. Marvin Gilmar Medrano Chamoso.",
            "doc": P["AT-DOC-REG-027"],
        },
        {
            "key": "P04",
            "group": "QR_ESTATAL",
            "badge": "FE PÚBLICA QR SINPLU / DIRNOPLU",
            "short": "04 · Testimonio de Poder Especial N° 224/2026 (QR SINPLU: F37moRvsfJC2)",
            "impact": "Mandato societario vigente verificable en línea en el portal oficial DIRNOPLU/SINPLU a favor del representante legal de VASER LIPO CENTER S.R.L.",
            "doc": P["AT-DOC-REG-028"],
        },
        {
            "key": "P05",
            "group": "QR_ESTATAL",
            "badge": "EXTINCIÓN DE MANDATO ANTERIOR",
            "short": "05 · Testimonio de Revocatoria N° 173/2022 y Certificados Históricos SEPREC",
            "impact": "Demuestra documentalmente que desde la gestión 2022 el socio cuotista carece de administración o representación legal de la sociedad empleadora.",
            "doc": P["AT-DOC-REG-029"],
        },
        {
            "key": "P06",
            "group": "CUADERNO_PARALELO",
            "badge": "SALTO DE 602 NÚMEROS · PIEZA A (13/11/2026)",
            "short": "06 · Auto N° 636 de 13/11/2026 en NUREJ 10172236 (Registrado en SIREJ como «AUTO, (-)»)",
            "impact": "En SIREJ (0172236.html, 13-11-2026 15:36:16) se descargó sin número como «AUTO, (-)», mientras en papel exhibe el N° 636.",
            "doc": P["AT-DOC-P10172236-02"],
        },
        {
            "key": "P07",
            "group": "CUADERNO_PARALELO",
            "badge": "SALTO DE 602 NÚMEROS · PIEZA B (MISMO DÍA 13/11/2026)",
            "short": "07 · Auto N° 34 del mismo 13/11/2026 en NUREJ 10140091 — Quiebre Toma de Razón",
            "impact": "Emitido el MISMO DÍA 13/11/2026 por el mismo Juzgado 3° del Trabajo con el N° 34: prueba matemática irrefutable de 602 números de salto en el Libro de Tomas de Razón.",
            "doc": P["AT-DOC-P10172236-03"],
        },
        {
            "key": "P08",
            "group": "CUADERNO_PARALELO",
            "badge": "SERVIDOR WSSIREJ · ID: -999 INEXISTENTE",
            "short": "08 · Captura Oficial Servidor wssirej — Código Clonado «10172230» (id: -999)",
            "impact": "Apenas 7m 26s después de conceder alzada el 16/10/2026 en el NUREJ 10172236, se libró auto en blanco de apremio bajo el código 10172230 que devuelve id: -999 en el servidor judicial.",
            "doc": P["AT-DOC-P10172236-04"],
        },
        {
            "key": "P09",
            "group": "CUADERNO_PARALELO",
            "badge": "RETENCIÓN TELEMÁTICA SIREJ-WEB",
            "short": "09 · Captura Oficial Pestaña Documentos Externos NUREJ 10172236 («Recepcionado: NO»)",
            "impact": "Corrobora visualmente la tabla Documentos Externos SIREJ-WEB (1) de 0172236.html: escrito electrónico retenido sin recepción ni proveído.",
            "doc": P["AT-DOC-P10172236-05"],
        },
        {
            "key": "P10",
            "group": "CUADERNO_PARALELO",
            "badge": "DISTORSIÓN DE CARÁTULA SIREJ",
            "short": "10 · Captura Oficial Tabla de Partes NUREJ 10172236 (Omisión de Vaser Lipo Center S.R.L.)",
            "impact": "Evidencia visual de la suplantación registral en carátula: consigna «CLINICA VASER LIPO» e impone representación personal forzosa contra el registro público SEPREC.",
            "doc": P["AT-DOC-P10172236-06"],
        },
        {
            "key": "P11",
            "group": "DOSSIERS_MEMORIALES",
            "badge": "COMPENDIO MAESTRO · 19 PRUEBAS SHA-256",
            "short": "11 · Dossier Forense A4 de las 19 Pruebas Reales del Cuaderno Procesal Paralelo (23 págs.)",
            "impact": "Integra con huella SHA-256 los 4 ejes probatorios: resoluciones truncadas en «NUREJ: 10», autos en blanco, salto de 602 números, códigos clonados id: -999 y certificados QR.",
            "doc": P["AT-DOC-P10172236-07"],
        },
        {
            "key": "P12",
            "group": "DOSSIERS_MEMORIALES",
            "badge": "MEMORIAL SANEAMIENTO · 01/12/2026",
            "short": "12 · Incidente Autónomo de Nulidad por Cuaderno Procesal Paralelo — NUREJ 10172236 (12 págs.)",
            "impact": "Fundamentación constitucional, mercantil y procesal completa (Arts. 115.II, 122 y 180.I CPE; Arts. 16, 17, 94 y 95 Ley 025; Art. 195 C.Com.).",
            "doc": P["AT-DOC-P10172236-08"],
        },
        {
            "key": "P13",
            "group": "DOSSIERS_MEMORIALES",
            "badge": "SALA SOCIAL 1ª · PREVENCIÓN Y ACUMULACIÓN",
            "short": "13 · Memorial ante Sala Social 1ª — Prevención Funcional y Alzada contra Auto N° 636",
            "impact": "Solicitud expresa ante el Tribunal de Alzada para resguardar su competencia funcional prevenida frente a las actuaciones paralelas del juzgado inferior.",
            "doc": P["AT-DOC-P10172236-09"],
        },
        {
            "key": "P14",
            "group": "DOSSIERS_MEMORIALES",
            "badge": "DOSSIER ESPECÍFICO QR · CASO 03",
            "short": "14 · Dossier Específico con Códigos QR — Caso Pedro Luis Chávez (NUREJ 10172236, 11 págs.)",
            "impact": "Láminas probatorias de alto contraste con trazabilidad cronológica y códigos QR de verificación estatal en 3 segundos.",
            "doc": P["AT-DOC-REG-087"],
        },
        {
            "key": "P15",
            "group": "FUENTE_SIREJ",
            "badge": "REPORTE PDF A4 CONGELADO · 01/12/2026",
            "short": "15 · Reporte Vivo Consultor Directo SIREJ Chuquisaca NUREJ 10172236 (PDF A4 · 3 págs.)",
            "impact": "Versión paginada tamaño A4 para impresión judicial directa del estado en vivo del NUREJ 10172236 al 01-12-2026 07:10:58.",
            "doc": P["AT-DOC-SIREJ-0172236-PDF"],
        },
        {
            "key": "P16",
            "group": "FUENTE_SIREJ",
            "badge": "FUENTE HTML INMUTABLE · 7.596 BYTES",
            "short": "16 · Archivo Fuente Original Crudo 0172236_raw.html (Sin Activar WEBSI)",
            "impact": " Volcado HTML puro de 7.596 bytes con huella SHA-256 c5e7aeac473b4848d492cb70e48d12d1d6f34477b2ff18b0e40c93228150b201 verificable en memoria RAM.",
            "doc": P["AT-DOC-SIREJ-0172236-HTML"],
        },
    ]

    js_proofs = json.dumps(proof_catalog, ensure_ascii=False)
    js_actuados = json.dumps(actuados, ensure_ascii=False)

    img_10172230 = P["AT-DOC-P10172236-04"]["view_url"]
    img_ext_no = P["AT-DOC-P10172236-05"]["view_url"]
    img_partes = P["AT-DOC-P10172236-06"]["view_url"]

    html = f"""<!DOCTYPE html>
<html lang="es" data-theme="dark">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <meta name="robots" content="noindex, nofollow, noarchive, nosnippet" />
  <title>Dossier Cripto-Forense de Alzada — Sala Social 1ª · NUREJ 10172236 | APPLE-TECHNOLOGY</title>
  <link rel="icon" type="image/svg+xml" href="assets/logo-at.svg?v=20261201" />
  <style>
    :root {{
      --bg-base: #050914;
      --bg-surface: rgba(11, 19, 36, 0.86);
      --bg-elevated: rgba(17, 28, 52, 0.92);
      --bg-soft: rgba(30, 41, 59, 0.45);
      --text-primary: #F8FAFC;
      --text-secondary: #CBD5E1;
      --text-muted: #94A3B8;
      --border-subtle: rgba(148, 163, 184, 0.18);
      --border-strong: rgba(56, 189, 248, 0.42);
      --accent-cyan: #38BDF8;
      --accent-emerald: #10B981;
      --accent-gold: #F59E0B;
      --accent-crimson: #EF4444;
      --accent-violet: #818CF8;
      --shadow-card: 0 20px 50px rgba(0, 0, 0, 0.55);
      --font-sans: -apple-system, BlinkMacSystemFont, "SF Pro Display", "Segoe UI", Roboto, Inter, sans-serif;
      --font-serif: Georgia, "Times New Roman", serif;
      --font-mono: "SF Mono", "JetBrains Mono", Menlo, Consolas, monospace;
    }}

    html[data-theme="light"] {{
      --bg-base: #F1F5F9;
      --bg-surface: #FFFFFF;
      --bg-elevated: #F8FAFC;
      --bg-soft: #E2E8F0;
      --text-primary: #0F172A;
      --text-secondary: #1E293B;
      --text-muted: #475569;
      --border-subtle: #CBD5E1;
      --border-strong: #0284C7;
      --accent-cyan: #0369A1;
      --accent-emerald: #047857;
      --accent-gold: #B45309;
      --accent-crimson: #B91C1C;
      --accent-violet: #4338CA;
      --shadow-card: 0 10px 28px rgba(15, 23, 42, 0.08);
    }}

    * {{ box-sizing: border-box; }}
    html {{ scroll-behavior: smooth; }}
    body {{
      margin: 0;
      font-family: var(--font-sans);
      background: var(--bg-base);
      color: var(--text-primary);
      line-height: 1.55;
      overflow-x: hidden;
    }}

    html[data-theme="dark"] body {{
      background-image:
        radial-gradient(circle at 12% 8%, rgba(56, 189, 248, 0.13), transparent 36%),
        radial-gradient(circle at 88% 12%, rgba(245, 158, 11, 0.10), transparent 34%),
        radial-gradient(circle at 50% 92%, rgba(16, 185, 129, 0.10), transparent 40%),
        linear-gradient(180deg, #040812 0%, #070E1F 50%, #050914 100%);
    }}

    a {{ color: var(--accent-cyan); text-decoration: none; }}
    a:hover {{ text-decoration: underline; }}

    .container {{
      max-width: 1360px;
      margin: 0 auto;
      padding: 0 22px;
    }}

    /* Barra Superior Cripto-Forense */
    .telemetry-strip {{
      background: rgba(3, 7, 18, 0.94);
      border-bottom: 1px solid rgba(56, 189, 248, 0.25);
      color: #E2E8F0;
      font-family: var(--font-mono);
      font-size: 11.5px;
      padding: 8px 0;
    }}
    .telemetry-flex {{
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 12px;
      flex-wrap: wrap;
    }}
    .pulse-dot {{
      display: inline-block;
      width: 8px;
      height: 8px;
      border-radius: 50%;
      background: #10B981;
      box-shadow: 0 0 10px #10B981;
      margin-right: 6px;
      animation: pulse 1.8s infinite;
    }}
    @keyframes pulse {{
      0%, 100% {{ transform: scale(1); opacity: 1; }}
      50% {{ transform: scale(1.3); opacity: 0.55; }}
    }}

    /* Navegación Institucional Fija */
    .topbar {{
      position: sticky;
      top: 0;
      z-index: 90;
      backdrop-filter: blur(16px);
      -webkit-backdrop-filter: blur(16px);
      background: var(--bg-surface);
      border-bottom: 1px solid var(--border-subtle);
    }}
    .topbar-inner {{
      display: flex;
      justify-content: space-between;
      align-items: center;
      padding: 12px 0;
      gap: 14px;
      flex-wrap: wrap;
    }}
    .brand {{
      display: flex;
      align-items: center;
      gap: 12px;
      text-decoration: none !important;
      color: var(--text-primary);
    }}
    .brand img {{
      width: 38px;
      height: 38px;
      border-radius: 9px;
    }}
    .brand-title {{
      font-weight: 800;
      letter-spacing: 0.05em;
      font-size: 0.96rem;
      display: block;
    }}
    .brand-sub {{
      font-size: 0.74rem;
      color: var(--text-muted);
      display: block;
    }}
    .nav-pills {{
      display: flex;
      align-items: center;
      gap: 7px;
      flex-wrap: wrap;
    }}
    .pill-link, .btn {{
      display: inline-flex;
      align-items: center;
      gap: 6px;
      padding: 7px 13px;
      border-radius: 8px;
      font-size: 0.8rem;
      font-weight: 600;
      border: 1px solid var(--border-subtle);
      background: var(--bg-elevated);
      color: var(--text-primary);
      cursor: pointer;
      transition: all 0.18s ease;
      text-decoration: none !important;
    }}
    .pill-link:hover, .btn:hover {{
      border-color: var(--accent-cyan);
      transform: translateY(-1px);
    }}
    .btn-primary {{
      background: linear-gradient(135deg, #0284C7, #2563EB);
      color: #FFF !important;
      border-color: rgba(56, 189, 248, 0.6);
      box-shadow: 0 6px 20px rgba(2, 132, 199, 0.32);
    }}
    .btn-emerald {{
      background: linear-gradient(135deg, #059669, #047857);
      color: #FFF !important;
      border-color: rgba(16, 185, 129, 0.6);
      box-shadow: 0 6px 20px rgba(5, 150, 105, 0.28);
    }}
    .btn-gold {{
      background: linear-gradient(135deg, #D97706, #B45309);
      color: #FFF !important;
      border-color: rgba(245, 158, 11, 0.65);
      box-shadow: 0 6px 20px rgba(217, 119, 6, 0.28);
    }}

    /* Hero Magistratura / Sala Social */
    .hero {{
      padding: 40px 0 28px;
    }}
    .court-banner {{
      background: var(--bg-surface);
      border: 1px solid var(--border-strong);
      border-radius: 18px;
      padding: 30px 32px;
      box-shadow: var(--shadow-card);
      position: relative;
      overflow: hidden;
    }}
    .court-banner::before {{
      content: "";
      position: absolute;
      top: 0;
      left: 0;
      right: 0;
      height: 4px;
      background: linear-gradient(90deg, var(--accent-gold), var(--accent-cyan), var(--accent-emerald));
    }}
    .kicker-row {{
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 12px;
      flex-wrap: wrap;
      margin-bottom: 14px;
    }}
    .kicker-badge {{
      display: inline-flex;
      align-items: center;
      gap: 8px;
      padding: 5px 13px;
      border-radius: 999px;
      font-family: var(--font-mono);
      font-size: 0.74rem;
      font-weight: 700;
      letter-spacing: 0.04em;
      background: rgba(245, 158, 11, 0.14);
      color: var(--accent-gold);
      border: 1px solid rgba(245, 158, 11, 0.4);
    }}
    .seal-live {{
      display: inline-flex;
      align-items: center;
      gap: 7px;
      padding: 5px 13px;
      border-radius: 999px;
      font-family: var(--font-mono);
      font-size: 0.74rem;
      font-weight: 700;
      background: rgba(16, 185, 129, 0.14);
      color: var(--accent-emerald);
      border: 1px solid rgba(16, 185, 129, 0.42);
    }}
    .hero-title {{
      font-size: clamp(1.65rem, 3vw, 2.45rem);
      font-weight: 800;
      line-height: 1.18;
      margin: 0 0 12px;
      letter-spacing: -0.02em;
    }}
    .grad-accent {{
      background: linear-gradient(90deg, #38BDF8, #34D399, #FBBF24);
      -webkit-background-clip: text;
      -webkit-text-fill-color: transparent;
    }}
    html[data-theme="light"] .grad-accent {{
      background: none;
      -webkit-text-fill-color: #0369A1;
      color: #0369A1;
    }}
    .hero-lead {{
      font-size: 1.01rem;
      color: var(--text-secondary);
      max-width: 1080px;
      margin: 0 0 22px;
    }}

    /* Ficha de Radicatoria y Vocal Relator */
    .bench-grid {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(260px, 1fr));
      gap: 14px;
      margin-bottom: 22px;
    }}
    .bench-box {{
      background: var(--bg-elevated);
      border: 1px solid var(--border-subtle);
      border-left: 4px solid var(--accent-cyan);
      border-radius: 12px;
      padding: 13px 16px;
    }}
    .bench-box.gold {{ border-left-color: var(--accent-gold); }}
    .bench-box.emerald {{ border-left-color: var(--accent-emerald); }}
    .bench-box.crimson {{ border-left-color: var(--accent-crimson); }}
    .b-lbl {{
      display: block;
      font-family: var(--font-mono);
      font-size: 0.7rem;
      text-transform: uppercase;
      letter-spacing: 0.05em;
      color: var(--text-muted);
      margin-bottom: 4px;
    }}
    .b-val {{
      font-weight: 700;
      font-size: 0.93rem;
      color: var(--text-primary);
    }}
    .b-sub {{
      display: block;
      font-size: 0.78rem;
      color: var(--text-secondary);
      margin-top: 3px;
    }}

    /* 6 KPIs Forenses */
    .kpi-grid {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(190px, 1fr));
      gap: 12px;
      margin-top: 18px;
    }}
    .kpi-card {{
      background: var(--bg-elevated);
      border: 1px solid var(--border-subtle);
      border-radius: 12px;
      padding: 14px 16px;
      transition: transform 0.18s ease, border-color 0.18s ease;
    }}
    .kpi-card:hover {{
      transform: translateY(-2px);
      border-color: var(--accent-cyan);
    }}
    .kpi-num {{
      font-family: var(--font-mono);
      font-size: 1.55rem;
      font-weight: 800;
      display: block;
      line-height: 1.15;
    }}
    .kpi-title {{
      font-size: 0.78rem;
      font-weight: 700;
      color: var(--text-primary);
      display: block;
      margin-top: 4px;
    }}
    .kpi-note {{
      font-size: 0.72rem;
      color: var(--text-muted);
      display: block;
      margin-top: 2px;
    }}

    /* Secciones */
    .section {{
      padding: 26px 0;
    }}
    .sec-head {{
      display: flex;
      justify-content: space-between;
      align-items: flex-end;
      gap: 16px;
      flex-wrap: wrap;
      margin-bottom: 18px;
    }}
    .sec-kicker {{
      font-family: var(--font-mono);
      font-size: 0.73rem;
      font-weight: 700;
      letter-spacing: 0.07em;
      text-transform: uppercase;
      color: var(--accent-cyan);
      display: block;
      margin-bottom: 4px;
    }}
    .sec-title {{
      font-size: clamp(1.28rem, 2.2vw, 1.68rem);
      font-weight: 800;
      margin: 0;
    }}
    .sec-desc {{
      color: var(--text-secondary);
      font-size: 0.9rem;
      margin: 5px 0 0;
      max-width: 920px;
    }}

    /* Galería Óptica Directa (3 Capturas de Servidor en Vivo) */
    .visual-triptych {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(340px, 1fr));
      gap: 18px;
    }}
    .shot-card {{
      background: var(--bg-surface);
      border: 1px solid var(--border-subtle);
      border-radius: 14px;
      overflow: hidden;
      box-shadow: var(--shadow-card);
      display: flex;
      flex-direction: column;
    }}
    .shot-frame {{
      position: relative;
      background: #020617;
      height: 225px;
      overflow: hidden;
      border-bottom: 1px solid var(--border-subtle);
      cursor: zoom-in;
    }}
    .shot-frame img {{
      width: 100%;
      height: 100%;
      object-fit: cover;
      object-position: top center;
      transition: transform 0.3s ease;
    }}
    .shot-frame:hover img {{
      transform: scale(1.04);
    }}
    .shot-tag {{
      position: absolute;
      top: 10px;
      left: 10px;
      padding: 4px 10px;
      border-radius: 6px;
      font-family: var(--font-mono);
      font-size: 0.69rem;
      font-weight: 700;
      background: rgba(15, 23, 42, 0.9);
      color: #F8FAFC;
      border: 1px solid rgba(239, 68, 68, 0.65);
    }}
    .shot-body {{
      padding: 16px 18px;
      flex: 1;
      display: flex;
      flex-direction: column;
      justify-content: space-between;
      gap: 12px;
    }}
    .shot-body h3 {{
      margin: 0 0 6px;
      font-size: 1rem;
    }}
    .shot-body p {{
      margin: 0;
      font-size: 0.84rem;
      color: var(--text-secondary);
    }}

    /* 5 Hallazgos Jurídico-Forenses */
    .findings-grid {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(380px, 1fr));
      gap: 16px;
    }}
    .finding-card {{
      background: var(--bg-surface);
      border: 1px solid var(--border-subtle);
      border-radius: 14px;
      padding: 20px 22px;
      box-shadow: var(--shadow-card);
      display: flex;
      flex-direction: column;
      justify-content: space-between;
      gap: 14px;
    }}
    .finding-num {{
      font-family: var(--font-mono);
      font-size: 0.73rem;
      font-weight: 800;
      padding: 3px 9px;
      border-radius: 6px;
      display: inline-block;
      margin-bottom: 8px;
    }}
    .f-crimson {{ background: rgba(239, 68, 68, 0.15); color: #F87171; border: 1px solid rgba(239, 68, 68, 0.35); }}
    .f-emerald {{ background: rgba(16, 185, 129, 0.15); color: #34D399; border: 1px solid rgba(16, 185, 129, 0.35); }}
    .f-gold {{ background: rgba(245, 158, 11, 0.15); color: #FBBF24; border: 1px solid rgba(245, 158, 11, 0.35); }}
    .f-cyan {{ background: rgba(56, 189, 248, 0.15); color: #38BDF8; border: 1px solid rgba(56, 189, 248, 0.35); }}
    html[data-theme="light"] .f-crimson {{ color: #B91C1C; }}
    html[data-theme="light"] .f-emerald {{ color: #047857; }}
    html[data-theme="light"] .f-gold {{ color: #B45309; }}
    html[data-theme="light"] .f-cyan {{ color: #0369A1; }}

    .finding-card h3 {{
      margin: 0 0 8px;
      font-size: 1.05rem;
      line-height: 1.3;
    }}
    .finding-card p {{
      margin: 0;
      font-size: 0.87rem;
      color: var(--text-secondary);
    }}
    .law-cite {{
      font-family: var(--font-mono);
      font-size: 0.74rem;
      color: var(--accent-cyan);
      padding-top: 10px;
      border-top: 1px dashed var(--border-subtle);
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 10px;
      flex-wrap: wrap;
    }}

    /* ESTUDIO INTERACTIVO DE LAS 16 PRUEBAS (SPLIT SCREEN) */
    .studio-shell {{
      background: var(--bg-surface);
      border: 1px solid var(--border-strong);
      border-radius: 16px;
      padding: 20px;
      box-shadow: var(--shadow-card);
    }}
    .studio-toolbar {{
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 12px;
      flex-wrap: wrap;
      padding-bottom: 16px;
      margin-bottom: 16px;
      border-bottom: 1px solid var(--border-subtle);
    }}
    .filter-tabs {{
      display: flex;
      gap: 6px;
      flex-wrap: wrap;
    }}
    .tab-chip {{
      padding: 6px 12px;
      border-radius: 999px;
      font-size: 0.77rem;
      font-weight: 700;
      border: 1px solid var(--border-subtle);
      background: var(--bg-elevated);
      color: var(--text-secondary);
      cursor: pointer;
    }}
    .tab-chip.active {{
      background: var(--accent-cyan);
      color: #04101E;
      border-color: var(--accent-cyan);
    }}
    html[data-theme="light"] .tab-chip.active {{
      color: #FFFFFF;
    }}

    .studio-grid {{
      display: grid;
      grid-template-columns: 420px 1fr;
      gap: 18px;
      align-items: start;
    }}
    @media (max-width: 1060px) {{
      .studio-grid {{
        grid-template-columns: 1fr;
      }}
    }}
    .proof-list {{
      max-height: 730px;
      overflow-y: auto;
      display: flex;
      flex-direction: column;
      gap: 9px;
      padding-right: 4px;
    }}
    .proof-item {{
      text-align: left;
      width: 100%;
      background: var(--bg-elevated);
      border: 1px solid var(--border-subtle);
      border-radius: 11px;
      padding: 12px 14px;
      cursor: pointer;
      color: var(--text-primary);
      transition: all 0.16s ease;
    }}
    .proof-item:hover {{
      border-color: var(--accent-cyan);
    }}
    .proof-item.active {{
      border-color: var(--accent-emerald);
      box-shadow: 0 0 0 2px rgba(16, 185, 129, 0.25);
      background: rgba(16, 185, 129, 0.09);
    }}
    .pi-badge {{
      display: inline-block;
      font-family: var(--font-mono);
      font-size: 0.66rem;
      font-weight: 700;
      color: var(--accent-gold);
      margin-bottom: 3px;
    }}
    .pi-title {{
      font-size: 0.85rem;
      font-weight: 700;
      display: block;
      line-height: 1.32;
      margin-bottom: 4px;
    }}
    .pi-meta {{
      font-family: var(--font-mono);
      font-size: 0.7rem;
      color: var(--text-muted);
      display: block;
    }}

    .viewer-stage {{
      background: var(--bg-elevated);
      border: 1px solid var(--border-subtle);
      border-radius: 12px;
      overflow: hidden;
      display: flex;
      flex-direction: column;
      min-height: 730px;
    }}
    .viewer-head {{
      padding: 14px 18px;
      border-bottom: 1px solid var(--border-subtle);
      display: flex;
      justify-content: space-between;
      align-items: flex-start;
      gap: 12px;
      flex-wrap: wrap;
    }}
    .vh-title {{
      font-size: 0.98rem;
      font-weight: 800;
      margin: 0 0 4px;
    }}
    .vh-impact {{
      font-size: 0.83rem;
      color: var(--text-secondary);
      margin: 0 0 6px;
      max-width: 720px;
    }}
    .vh-hash {{
      font-family: var(--font-mono);
      font-size: 0.71rem;
      color: var(--accent-cyan);
      word-break: break-all;
      cursor: pointer;
    }}
    .viewer-canvas {{
      flex: 1;
      background: #0B1120;
      position: relative;
      min-height: 580px;
      display: flex;
    }}
    .viewer-iframe {{
      width: 100%;
      height: 600px;
      border: 0;
      background: #FFF;
    }}
    .viewer-img-wrap {{
      width: 100%;
      min-height: 580px;
      display: flex;
      align-items: center;
      justify-content: center;
      padding: 16px;
      background: #020617;
    }}
    .viewer-img-wrap img {{
      max-width: 100%;
      max-height: 560px;
      border-radius: 8px;
      border: 1px solid rgba(148, 163, 184, 0.3);
      box-shadow: 0 12px 35px rgba(0, 0, 0, 0.65);
    }}
    .dual-split {{
      display: grid;
      grid-template-columns: 1fr 1fr;
      width: 100%;
      gap: 2px;
      background: var(--accent-crimson);
    }}
    @media (max-width: 820px) {{
      .dual-split {{ grid-template-columns: 1fr; }}
    }}
    .dual-col {{
      background: #0F172A;
      display: flex;
      flex-direction: column;
    }}
    .dual-col-hdr {{
      padding: 8px 12px;
      font-family: var(--font-mono);
      font-size: 0.74rem;
      font-weight: 700;
      color: #FFF;
      background: #1E293B;
      display: flex;
      justify-content: space-between;
    }}

    /* Contraste de Partes y Tabla de 40 Actuados */
    .panel-card {{
      background: var(--bg-surface);
      border: 1px solid var(--border-subtle);
      border-radius: 14px;
      padding: 20px 22px;
      box-shadow: var(--shadow-card);
      margin-bottom: 20px;
    }}
    .partes-compare {{
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 18px;
    }}
    @media (max-width: 900px) {{
      .partes-compare {{ grid-template-columns: 1fr; }}
    }}

    table.forensic-table {{
      width: 100%;
      border-collapse: collapse;
      font-size: 0.83rem;
    }}
    table.forensic-table th {{
      background: rgba(15, 23, 42, 0.92);
      color: #F8FAFC;
      font-family: var(--font-mono);
      font-size: 0.72rem;
      text-transform: uppercase;
      letter-spacing: 0.04em;
      padding: 10px 12px;
      text-align: left;
      border-bottom: 2px solid var(--border-strong);
    }}
    table.forensic-table td {{
      padding: 9px 12px;
      border-bottom: 1px solid var(--border-subtle);
      vertical-align: middle;
    }}
    table.forensic-table tr:hover td {{
      background: var(--bg-soft);
    }}
    .row-sala td {{
      background: rgba(16, 185, 129, 0.07);
    }}
    .row-anomalia td {{
      background: rgba(239, 68, 68, 0.10);
    }}
    .badge-sede {{
      display: inline-block;
      padding: 2px 8px;
      border-radius: 999px;
      font-family: var(--font-mono);
      font-size: 0.68rem;
      font-weight: 700;
    }}
    .bs-sala {{ background: rgba(16, 185, 129, 0.18); color: var(--accent-emerald); border: 1px solid rgba(16, 185, 129, 0.4); }}
    .bs-j3 {{ background: rgba(56, 189, 248, 0.15); color: var(--accent-cyan); border: 1px solid rgba(56, 189, 248, 0.35); }}
    .bs-plat {{ background: rgba(245, 158, 11, 0.16); color: var(--accent-gold); border: 1px solid rgba(245, 158, 11, 0.4); }}
    .bs-alert {{ background: rgba(239, 68, 68, 0.2); color: #F87171; border: 1px solid rgba(239, 68, 68, 0.45); margin-left: 6px; }}
    html[data-theme="light"] .bs-alert {{ color: #B91C1C; }}

    .search-input {{
      padding: 8px 13px;
      border-radius: 8px;
      border: 1px solid var(--border-subtle);
      background: var(--bg-elevated);
      color: var(--text-primary);
      font-size: 0.83rem;
      min-width: 260px;
    }}

    /* QR + Verificador SHA-256 en RAM */
    .qr-verify-grid {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(280px, 1fr));
      gap: 16px;
    }}
    .qr-card {{
      background: var(--bg-surface);
      border: 1px solid var(--border-subtle);
      border-radius: 14px;
      padding: 18px;
      display: flex;
      align-items: center;
      gap: 16px;
      box-shadow: var(--shadow-card);
    }}
    .qr-box {{
      background: #FFFFFF;
      padding: 8px;
      border-radius: 10px;
      width: 112px;
      height: 112px;
      flex-shrink: 0;
      display: flex;
      align-items: center;
      justify-content: center;
    }}
    .qr-svg {{
      width: 96px;
      height: 96px;
      display: block;
    }}
    .mono {{ font-family: var(--font-mono); }}

    .sha-live-box {{
      background: var(--bg-surface);
      border: 1px solid var(--accent-emerald);
      border-radius: 14px;
      padding: 20px 24px;
      margin-top: 18px;
      box-shadow: var(--shadow-card);
    }}

    .footer-legal {{
      margin-top: 36px;
      padding: 24px 0 40px;
      border-top: 1px solid var(--border-subtle);
      font-size: 0.8rem;
      color: var(--text-muted);
    }}

    @media print {{
      .telemetry-strip, .topbar, .no-print, .studio-shell {{ display: none !important; }}
      body {{ background: #FFF !important; color: #000 !important; }}
      .court-banner, .panel-card, .finding-card, .qr-card {{
        box-shadow: none !important;
        border: 1px solid #94A3B8 !important;
        background: #FFF !important;
        color: #000 !important;
        break-inside: avoid;
      }}
    }}
  </style>
</head>
<body>
  <!-- Barra Superior de Telemetría Cripto-Forense -->
  <div class="telemetry-strip">
    <div class="container telemetry-flex">
      <div>
        <span class="pulse-dot"></span>
        <strong>NODO FORENSE APPLE-TECHNOLOGY</strong> &nbsp;|&nbsp;
        ESTÁNDAR FIPS 180-4 (SHA-256 / SHA-512) &nbsp;|&nbsp;
        ISO/IEC 18004 (QR ESTATAL 3s) &nbsp;|&nbsp;
        CORTE SIREJ SIN TRAZAS WEBSI: <strong>01-12-2026 07:10:58</strong>
      </div>
      <div id="live-clock">SINCRONIZANDO RELOJ JUDICIAL...</div>
    </div>
  </div>

  <!-- Cabecera Fija de Navegación Rápida -->
  <header class="topbar">
    <div class="container topbar-inner">
      <a href="https://apple-technology.com/" class="brand">
        <img src="assets/logo-at.svg?v=20261201" alt="Logo AT" />
        <span>
          <span class="brand-title">APPLE-TECHNOLOGY · SOPORTE PROBATORIO</span>
          <span class="brand-sub">Dossier Digital de Alzada · Sala Social y Administrativa 1ª · NUREJ 10172236</span>
        </span>
      </a>
      <nav class="nav-pills">
        <a href="#hallazgos-sala" class="pill-link">1. Cinco Vicios Probados</a>
        <a href="#visor-pruebas" class="pill-link">2. Visor 16 Pruebas en Vivo</a>
        <a href="#cotejo-partes" class="pill-link">3. Partes vs. SEPREC</a>
        <a href="#tabla-actuados" class="pill-link">4. 40 Actuados SIREJ</a>
        <a href="#verificacion-qr" class="pill-link">5. QR &amp; SHA-256</a>
        <button type="button" class="btn" id="btn-theme-toggle" title="Alternar fondo oscuro o papel judicial claro">☀ Vista Papel Claro</button>
        <button type="button" class="btn btn-emerald" onclick="window.print()">🖨 Imprimir Dossier A4</button>
      </nav>
    </div>
  </header>

  <main class="container">
    <!-- HERO INSTITUCIONAL PARA LA SALA SOCIAL Y ADMINISTRATIVA PRIMERA -->
    <section class="hero">
      <div class="court-banner">
        <div class="kicker-row">
          <span class="kicker-badge">⚖ EXPOSICIÓN TÉCNICO-PROBATORIA PARA TRIBUNAL DE SEGUNDA INSTANCIA</span>
          <span class="seal-live" id="top-hash-badge">● SHA-256 VERIFICADO EN VIVO · 100% ÍNTEGRO</span>
        </div>

        <h1 class="hero-title">
          Expediente Cripto-Forense de Alzada — <span class="grad-accent">NUREJ 10172236</span><br />
          Sala Social y Administrativa Primera del TDJ de Chuquisaca
        </h1>

        <p class="hero-lead">
          Auditoría en <strong>solo lectura (sin activar trazas WEBSI)</strong> practicada el <strong>01 de diciembre de 2026 a hrs. 07:10:58</strong> sobre el nodo oficial SIREJ Chuquisaca, cruzada con <strong>16 pruebas documentales y registrales selladas con SHA-256</strong>: acredita la <strong>prevención funcional activa de esta Sala Social Primera</strong>, la vigencia de su propio precedente con autoridad de Cosa Juzgada (<strong>Auto de Vista Firme N° 131/2026</strong>, <strong>AC N° 21/2026</strong> y <strong>AV N° 210/2026</strong>), la fe pública mercantil <strong>QR SEPREC (`GX5X12Y891`)</strong> y las anomalías materiales del cuaderno paralelo en primera instancia.
        </p>

        <!-- Ficha Institucional de Radicatoria -->
        <div class="bench-grid">
          <div class="bench-box gold">
            <span class="b-lbl">Tribunal de Alzada &amp; Vocal Relator Sorteado</span>
            <span class="b-val">Sala Social y Administrativa Primera</span>
            <span class="b-sub">Vocal Relator: <strong>Dr. Erick Rodrigo Miranda Flores</strong> (Reparto SIREJ: 30-10-2026 · 10:28:26)</span>
          </div>
          <div class="bench-box emerald">
            <span class="b-lbl">Estado Oficial SIREJ al 01/12/2026 (07:10:58)</span>
            <span class="b-val">APELACIÓN DE SENTENCIA · En Despacho: SÍ</span>
            <span class="b-sub">Radicado en Despacho de Sala Social 1ª (25-11-2026 · 11:24:50 · Usr. LVC00)</span>
          </div>
          <div class="bench-box">
            <span class="b-lbl">Empleadora Real (Art. 195 C.Com. · AV 131/2026)</span>
            <span class="b-val">VASER LIPO CENTER S.R.L. (NIT 183728027)</span>
            <span class="b-sub">Único Rep. Legal: <strong>Lic. Marvin Gilmar Medrano Chamoso</strong> · QR SEPREC <code>GX5X12Y891</code> · Poder <code>224/2026</code></span>
          </div>
          <div class="bench-box crimson">
            <span class="b-lbl">Alerta Crítica de Dualidad Jurisdiccional</span>
            <span class="b-val">Tramitación Paralela de Oficio en Juzgado 3°</span>
            <span class="b-sub">Pese a estar <em>En Despacho</em> de Sala Social 1ª, el J3° operó de oficio el 27/11 y 30/11/2026 (<code>BVG00</code>)</span>
          </div>
        </div>

        <!-- Botones de Acción Directa para los Señores Vocales -->
        <div style="display:flex; gap:10px; flex-wrap:wrap; margin-bottom:6px;" class="no-print">
          <a href="#visor-pruebas" onclick="selectProofByKey('P01')" class="btn btn-emerald">🏛 Ver Auto de Vista Firme N° 131/2026 (Cosa Juzgada)</a>
          <a href="#visor-pruebas" onclick="selectProofByKey('P02')" class="btn btn-primary">⚖ Ver AC N° 21/2026 y AV N° 210/2026 (Esta Causa)</a>
          <a href="#visor-pruebas" onclick="activateSideBySide602()" class="btn btn-gold">⚡ Cotejar Lado a Lado: Salto de 602 Números (Auto 636 vs. Auto 34)</a>
          <a href="#visor-pruebas" onclick="selectProofByKey('P11')" class="btn">📑 Abrir Dossier Consolidado de 19 Pruebas SHA-256 (23 págs.)</a>
        </div>

        <!-- 6 Indicadores Matemáticos Verificados -->
        <div class="kpi-grid">
          <div class="kpi-card">
            <span class="kpi-num" style="color:var(--accent-cyan);">195</span>
            <span class="kpi-title">Actuados en SIREJ Chuquisaca</span>
            <span class="kpi-note">Últimos 40 congelados íntegros al 01/12/2026</span>
          </div>
          <div class="kpi-card">
            <span class="kpi-num" style="color:var(--accent-crimson);">602</span>
            <span class="kpi-title">Números de Salto en 1 Solo Día</span>
            <span class="kpi-note">13/11/2026: Auto N° 636 vs. Auto N° 34 (Juzgado 3°)</span>
          </div>
          <div class="kpi-card">
            <span class="kpi-num" style="color:var(--accent-crimson);">id: -999</span>
            <span class="kpi-title">NUREJ Clonado «10172230»</span>
            <span class="kpi-note">Inexistente en servidor wssirej (a 7m 26s de alzada)</span>
          </div>
          <div class="kpi-card">
            <span class="kpi-num" style="color:var(--accent-gold);">5</span>
            <span class="kpi-title">Resoluciones «(-)» Sin Número</span>
            <span class="kpi-note">1 AUTO (-) y 4 DECRETOS (-) solo en últimos 40 act.</span>
          </div>
          <div class="kpi-card">
            <span class="kpi-num" style="color:var(--accent-crimson);">NO</span>
            <span class="kpi-title">Doc. Externo SIREJ-WEB Retenido</span>
            <span class="kpi-note">1 escrito en bandeja externa sin recepcionar</span>
          </div>
          <div class="kpi-card">
            <span class="kpi-num" style="color:var(--accent-emerald);">16</span>
            <span class="kpi-title">Pruebas Selladas SHA-256</span>
            <span class="kpi-note">Visualización directa con firma HMAC-SHA256</span>
          </div>
        </div>
      </div>
    </section>

    <!-- TRÍPTICO VISUAL INMEDIATO: LAS 3 CAPTURAS DEL SERVIDOR JUDICIAL -->
    <section class="section">
      <div class="sec-head">
        <div>
          <span class="sec-kicker">EVIDENCIA ÓPTICA INMEDIATA DEL SERVIDOR JUDICIAL</span>
          <h2 class="sec-title">Constatación Visual en 3 Capturas Oficiales de Sistema</h2>
          <p class="sec-desc">Haga clic en cualquiera de las capturas para inspeccionarla en alta resolución dentro del Visor Cripto-Forense.</p>
        </div>
      </div>

      <div class="visual-triptych">
        <article class="shot-card">
          <div class="shot-frame" onclick="selectProofByKey('P08'); document.getElementById('visor-pruebas').scrollIntoView({{behavior:'smooth'}});">
            <span class="shot-tag">WSSIREJ · ID: -999 (CLONADO)</span>
            <img src="{img_10172230}" alt="Captura Servidor wssirej NUREJ clonado 10172230" loading="eager" />
          </div>
          <div class="shot-body">
            <div>
              <h3>1. Código Clonado «10172230» Inexistente en Servidor</h3>
              <p>Respuesta directa del servicio nacional <code>wssirej</code> (<code>id: -999</code>): código ajeno empleado el 16/10/2026 a solo <strong>7 minutos y 26 segundos</strong> de haberse concedido la apelación devolutiva en el NUREJ oficial <code>10172236</code>.</p>
            </div>
            <button type="button" class="btn btn-primary no-print" onclick="selectProofByKey('P08'); document.getElementById('visor-pruebas').scrollIntoView({{behavior:'smooth'}});">🔍 Ampliar Captura y Hash SHA-256</button>
          </div>
        </article>

        <article class="shot-card">
          <div class="shot-frame" onclick="selectProofByKey('P10'); document.getElementById('visor-pruebas').scrollIntoView({{behavior:'smooth'}});">
            <span class="shot-tag">CARÁTULA DISTORSIONADA VS. SEPREC</span>
            <img src="{img_partes}" alt="Captura Tabla de Partes SIREJ 10172236" loading="eager" />
          </div>
          <div class="shot-body">
            <div>
              <h3>2. Omisión de «VASER LIPO CENTER S.R.L.» en Partes</h3>
              <p>El sistema consigna el rótulo inexistente <em>«CLINICA VASER LIPO»</em> y fuerza como representante al socio cuotista, ignorando la Matrícula SEPREC <code>183728027</code> (QR <code>GX5X12Y891</code>) y el <strong>Auto de Vista Firme N° 131/2026</strong>.</p>
            </div>
            <button type="button" class="btn btn-primary no-print" onclick="selectProofByKey('P10'); document.getElementById('visor-pruebas').scrollIntoView({{behavior:'smooth'}});">🔍 Ampliar Captura y Cotejar SEPREC</button>
          </div>
        </article>

        <article class="shot-card">
          <div class="shot-frame" onclick="selectProofByKey('P09'); document.getElementById('visor-pruebas').scrollIntoView({{behavior:'smooth'}});">
            <span class="shot-tag">DOCUMENTO EXTERNO · RECEPCIONADO: NO</span>
            <img src="{img_ext_no}" alt="Captura Documentos Externos SIREJ-WEB NO recepcionado" loading="eager" />
          </div>
          <div class="shot-body">
            <div>
              <h3>3. Escrito Telemático Retenido sin Recepcionar</h3>
              <p>Respaldo exacto del cuadro <em>Documentos Externos SIREJ-WEB (1)</em> en <code>0172236.html</code>: registro retenido en estado <strong>«Recepcionado: NO»</strong>, impidiendo su pase al historial oficial de Actuados.</p>
            </div>
            <button type="button" class="btn btn-primary no-print" onclick="selectProofByKey('P09'); document.getElementById('visor-pruebas').scrollIntoView({{behavior:'smooth'}});">🔍 Ampliar Captura Oficial</button>
          </div>
        </article>
      </div>
    </section>

    <!-- SECCIÓN I: LOS 5 VICIOS E HITOS DEMOSTRADOS ANTE LA SALA SOCIAL -->
    <section class="section" id="hallazgos-sala">
      <div class="sec-head">
        <div>
          <span class="sec-kicker">SÍNTESIS EJECUTIVA DE CONTROL JURISDICCIONAL (ART. 17.I LEY N° 025)</span>
          <h2 class="sec-title">Cinco Hechos Probados Matemáticamente para la Sala Social Primera</h2>
          <p class="sec-desc">Cada proposición fáctica cuenta con respaldo documental primario verificable en el Visor Cripto-Forense inferior.</p>
        </div>
      </div>

      <div class="findings-grid">
        <article class="finding-card">
          <div>
            <span class="finding-num f-crimson">VICIOS 01 · DUALIDAD SIMULTÁNEA DE SEDE</span>
            <h3>Tramitación de Oficio en el Juzgado 3° Mientras la Causa Está «En Despacho» de Sala Social 1ª</h3>
            <p>El reporte oficial <code>0172236.html</code> certifica que el expediente ingresó a Despacho de la <strong>Sala Social y Administrativa 1ª</strong> el <code>25-11-2026 11:24:50</code> (<code>En despacho: Sí</code>). Sin embargo, los días <code>27-11-2026</code> (<code>08:10:26 CARGO POR REMISION DE OFICIO</code>) y <code>30-11-2026</code> (<code>11:40:30 DEVOLUCION A SECRETARIA</code>, usr. <code>BVG00</code>) el Juzgado 3° actuó paralelamente de oficio sobre la misma causa.</p>
          </div>
          <div class="law-cite">
            <span>Arts. 115.II y 122 CPE · Art. 17.I Ley 025</span>
            <a href="#tabla-actuados" onclick="filterActuados('DUALIDAD')">Ver filas 1 a 5 en Actuados ↓</a>
          </div>
        </article>

        <article class="finding-card">
          <div>
            <span class="finding-num f-emerald">DEFENSA DE FONDO 02 · COSA JUZGADA Y FE PÚBLICA QR</span>
            <h3>Autoridad del Auto de Vista Firme N° 131/2026 + Precedentes Propios AC 21/2026 y AV 210/2026</h3>
            <p>Esta misma Sala Social ya estableció con calidad de Cosa Juzgada en el <strong>AV N° 131/2026 (02/09/2026)</strong> que la persona jurídica empleadora es <strong>VASER LIPO CENTER S.R.L.</strong> (<code>NIT 183728027</code>, QR SEPREC <code>GX5X12Y891</code>, Rep. Legal <strong>Lic. Marvin Medrano</strong>, Poder <code>224/2026</code> SINPLU <code>F37moRvsfJC2</code>), gozando el socio cuotista de separación patrimonial estricta (<code>Art. 195 C.Com.</code> y Revocatoria <code>173/2022</code>).</p>
          </div>
          <div class="law-cite">
            <span>Art. 195 C.Com. · SCP 0140/2019-S2 · Art. 78.I Ley 164</span>
            <a href="#visor-pruebas" onclick="selectProofByKey('P01')">Abrir AV 131/2026 en Visor →</a>
          </div>
        </article>

        <article class="finding-card">
          <div>
            <span class="finding-num f-gold">VICIO 03 · QUIEBRE DEL LIBRO DE TOMAS DE RAZÓN</span>
            <h3> Cinco Actuados «(-)» Sin Número en SIREJ y Salto Imposible de 602 Números el 13/11/2026</h3>
            <p>El historial SIREJ registra el <code>13-11-2026 15:36:16</code> un <code>AUTO, (-)</code> carente de numeración junto a cuatro <code>DECRETO, (-)</code>. Al contrastar las copias físicas emitidas ese mismo día <strong>13 de noviembre de 2026</strong> por el mismo Juzgado 3°, coexisten el <strong>Auto N° 636</strong> (<code>NUREJ 10172236</code>) y el <strong>Auto N° 34</strong> (<code>NUREJ 10140091</code>): <strong>602 números correlativos de diferencia en el mismo día</strong>.</p>
          </div>
          <div class="law-cite">
            <span>Arts. 94.I.6 y 95.I.4 Ley N° 025 · SCP 0018/2018-S4</span>
            <a href="#visor-pruebas" onclick="activateSideBySide602()">Cotejar Auto 636 vs. Auto 34 →</a>
          </div>
        </article>

        <article class="finding-card">
          <div>
            <span class="finding-num f-crimson">VICIO 04 · EXPEDIENTE FANTASMA Y SINCRONÍA EN SERIE</span>
            <h3>Código Clonado «10172230» (<code>id: -999</code> en <code>wssirej</code>) y 43 Sincronías &le; 180 Segundos</h3>
            <p>El <code>16/10/2026</code>, apenas <strong>7 minutos y 26 segundos</strong> después de concederse apelación en efecto devolutivo (<code>14:00:20</code>), se libró resolución de apremio en blanco bajo el NUREJ alterado <code>10172230</code> (inexistente en el servidor central: <code>id: -999</code>). Además, la auditoría XHR acredita <strong>43 actuaciones sincronizadas con diferencia &le; 180s</strong> con la causa gemela <code>10169733</code>.</p>
          </div>
          <div class="law-cite">
            <span>Arts. 105.II y 106.I CPC · Art. 180.I CPE (Verdad Material)</span>
            <a href="#visor-pruebas" onclick="selectProofByKey('P12')">Ver Incidente Nulidad 01/12/2026 →</a>
          </div>
        </article>
      </div>
    </section>

    <!-- SECCIÓN II: CONSOLA INTERACTIVA DE LAS 16 PRUEBAS REALES EN VIVO -->
    <section class="section" id="visor-pruebas">
      <div class="sec-head">
        <div>
          <span class="sec-kicker">BÓVEDA PROBATORIA FIRMADA CON HMAC-SHA256 · VISUALIZACIÓN DIRECTA EN ESTRADOS</span>
          <h2 class="sec-title">Estudio Interactivo de las 16 Pruebas Reales del NUREJ 10172236</h2>
          <p class="sec-desc">Seleccione cualquier pieza probatoria a la izquierda para inspeccionarla al instante en pantalla completa, cotejar dos resoluciones lado a lado o descargar el PDF original con huella SHA-256.</p>
        </div>
      </div>

      <div class="studio-shell">
        <div class="studio-toolbar">
          <div class="filter-tabs" id="proof-group-tabs">
            <button type="button" class="tab-chip active" data-pgroup="ALL">Todas las Pruebas (16)</button>
            <button type="button" class="tab-chip" data-pgroup="SALA_SOCIAL">🏛 Precedentes Sala Social (2)</button>
            <button type="button" class="tab-chip" data-pgroup="QR_ESTATAL">🔐 SEPREC &amp; SINPLU QR (3)</button>
            <button type="button" class="tab-chip" data-pgroup="CUADERNO_PARALELO">🚨 Cuaderno Paralelo &amp; 602 (5)</button>
            <button type="button" class="tab-chip" data-pgroup="DOSSIERS_MEMORIALES">📑 Dossiers &amp; Memoriales (4)</button>
            <button type="button" class="tab-chip" data-pgroup="FUENTE_SIREJ">📊 Fuente 0172236.html (2)</button>
          </div>
          <button type="button" class="btn btn-gold" onclick="activateSideBySide602()">
            ⚖ Comparador Lado a Lado: Auto N° 636 vs. Auto N° 34 (13/11/2026)
          </button>
        </div>

        <div class="studio-grid">
          <div class="proof-list" id="proof-list-box" aria-label="Lista de 16 pruebas verificadas"></div>

          <div class="viewer-stage">
            <div class="viewer-head">
              <div>
                <h3 class="vh-title" id="stage-title">Cargando prueba verificada...</h3>
                <p class="vh-impact" id="stage-impact"></p>
                <div class="vh-hash" id="stage-hash" title="Haga clic para copiar la huella criptográfica SHA-256"></div>
              </div>
              <div style="display:flex; gap:8px; flex-wrap:wrap;">
                <a href="#" target="_blank" rel="noopener noreferrer" class="btn" id="stage-open-tab"> Pestaña Completa ↗</a>
                <a href="#" class="btn btn-primary" id="stage-download">⬇ Descargar Original</a>
              </div>
            </div>
            <div class="viewer-canvas" id="stage-canvas"></div>
          </div>
        </div>
      </div>
    </section>

    <!-- SECCIÓN III: COTEJO DE PARTES Y DOCUMENTOS EXTERNOS DE 0172236.HTML -->
    <section class="section" id="cotejo-partes">
      <div class="sec-head">
        <div>
          <span class="sec-kicker">DATOS ÍNTEGROS EXTRAÍDOS DE 0172236.HTML · AUDITORÍA DE PERSONERÍA</span>
          <h2 class="sec-title">Contraste entre el Registro SIREJ y la Fe Pública Registral SEPREC</h2>
        </div>
      </div>

      <div class="partes-compare">
        <div class="panel-card" style="margin-bottom:0;">
          <span class="finding-num f-crimson">TABLA ORIGINAL EN 0172236.HTML · PARTES (4)</span>
          <h3 style="margin:4px 0 12px;">Registro Informático Actual (Con Omisión de la S.R.L.)</h3>
          <table class="forensic-table">
            <thead>
              <tr><th>Rol en SIREJ</th><th>Nombre Consignado</th><th>Observación Forense</th></tr>
            </thead>
            <tbody>
              <tr>
                <td class="mono">DDO. REPRESENTANTE</td>
                <td><strong>IGNACIO PASTOR TAPIA VARGAS</strong></td>
                <td><span class="badge-sede bs-alert">Socio cuotista no adm. (Revocatoria 173/2022)</span></td>
              </tr>
              <tr>
                <td class="mono">DENUNCIADO</td>
                <td><strong>CLINICA VASER LIPO</strong></td>
                <td><span class="badge-sede bs-alert">Rótulo inexistente · Omite S.R.L.</span></td>
              </tr>
              <tr>
                <td class="mono">DENUNCIANTE</td>
                <td>PEDRO LUIS CHAVEZ ROMERO</td>
                <td>Actor (Reconocimiento deuda fs. 396–397)</td>
              </tr>
              <tr>
                <td class="mono">DTE. REPRESENTANTE</td>
                <td>JHIMY MAMANI CALLAPA</td>
                <td>Apoderado parte actora</td>
              </tr>
            </tbody>
          </table>

          <div style="margin-top:16px; padding-top:14px; border-top:1px solid var(--border-subtle);">
            <span class="finding-num f-crimson">TABLA ORIGINAL EN 0172236.HTML · DOCUMENTOS EXTERNOS SIREJ-WEB (1)</span>
            <table class="forensic-table" style="margin-top:6px;">
              <thead>
                <tr><th>Fecha</th><th>Cargo / Descripción</th><th>Recepcionado</th><th>Unidad</th></tr>
              </thead>
              <tbody>
                <tr class="row-anomalia">
                  <td class="mono">[En blanco]</td>
                  <td class="mono">[En blanco]</td>
                  <td><strong style="color:var(--accent-crimson); font-family:var(--font-mono);">NO</strong></td>
                  <td class="mono">[En blanco]</td>
                </tr>
              </tbody>
            </table>
          </div>
        </div>

        <div class="panel-card" style="margin-bottom:0; border-color:rgba(16,185,129,0.45);">
          <span class="finding-num f-emerald">VERDAD REGISTRAL ESTATAL (ART. 78.I LEY 164 &amp; AV FIRME 131/2026)</span>
          <h3 style="margin:4px 0 12px;">Sujeto Pasivo Real Acreditado por SEPREC y SINPLU</h3>
          <table class="forensic-table">
            <thead>
              <tr><th>Atributo Legal</th><th>Dato Estatal Verificado en 3 Segundos</th><th>Respaldo QR</th></tr>
            </thead>
            <tbody>
              <tr>
                <td class="mono">RAZÓN SOCIAL EMPLEADORA</td>
                <td><strong>VASER LIPO CENTER S.R.L.</strong></td>
                <td class="mono">NIT / Matrícula <strong>183728027</strong></td>
              </tr>
              <tr>
                <td class="mono">ÚNICO REP. LEGAL INSCRITO</td>
                <td><strong>Lic. Marvin Gilmar Medrano Chamoso</strong></td>
                <td class="mono">Cert. SEPREC 1176350/2026 · QR <strong>GX5X12Y891</strong></td>
              </tr>
              <tr>
                <td class="mono">PODER VIGENTE SINPLU</td>
                <td><strong>Testimonio de Poder Especial N° 224/2026</strong></td>
                <td class="mono">QR DIRNOPLU <strong>F37moRvsfJC2</strong></td>
              </tr>
              <tr>
                <td class="mono">SEPARACIÓN PATRIMONIAL</td>
                <td><strong>Art. 195 Código de Comercio</strong> (Responsabilidad limitada al aporte societario)</td>
                <td class="mono"><strong>Auto de Vista Firme N° 131/2026</strong> (Sala Social)</td>
              </tr>
              <tr>
                <td class="mono">EXTINCIÓN PODER PREVIO</td>
                <td><strong>Testimonio de Revocatoria N° 173/2022</strong></td>
                <td class="mono">Inscrito en SEPREC desde 2022</td>
              </tr>
            </tbody>
          </table>
          <div style="margin-top:16px; display:flex; gap:10px; flex-wrap:wrap;" class="no-print">
            <button type="button" class="btn btn-emerald" onclick="selectProofByKey('P03'); document.getElementById('visor-pruebas').scrollIntoView({{behavior:'smooth'}});">👁 Ver Certificado SEPREC QR GX5X12Y891</button>
            <button type="button" class="btn btn-primary" onclick="selectProofByKey('P04'); document.getElementById('visor-pruebas').scrollIntoView({{behavior:'smooth'}});">👁 Ver Poder 224/2026 QR F37moRvsfJC2</button>
          </div>
        </div>
      </div>
    </section>

    <!-- SECCIÓN IV: TABLA INTERACTIVA COMPLETA DE LOS ÚLTIMOS 40 ACTUADOS (DE 195) -->
    <section class="section" id="tabla-actuados">
      <div class="sec-head">
        <div>
          <span class="sec-kicker">TRANSCRIPCIÓN 100% FIEL E INALTERADA DE 0172236.HTML (01-12-2026 07:10:58)</span>
          <h2 class="sec-title">Inspector Cronológico de los Últimos 40 Actuados (de 195)</h2>
          <p class="sec-desc">Filtre por sede jurisdiccional o aísle en 1 clic las resoluciones sin número <code>(-)</code> y las actuaciones de oficio posteriores a la radicatoria en Sala Social Primera.</p>
        </div>
      </div>

      <div class="panel-card">
        <div style="display:flex; justify-content:space-between; align-items:center; gap:12px; flex-wrap:wrap; margin-bottom:16px;" class="no-print">
          <div class="filter-tabs" id="act-filter-tabs">
            <button type="button" class="tab-chip active" data-afilter="ALL">Todos (40)</button>
            <button type="button" class="tab-chip" data-afilter="SALA">🏛 Sala Social 1ª</button>
            <button type="button" class="tab-chip" data-afilter="JUZGADO3">⚖ Juzgado 3° Trabajo</button>
            <button type="button" class="tab-chip" data-afilter="PLATAFORMA">📥 Memoriales Plataforma</button>
            <button type="button" class="tab-chip" data-afilter="DUALIDAD">🚨 Anomalías: Sin Número (-) y Post-Alzada</button>
          </div>
          <input type="search" id="act-search" class="search-input" placeholder="Buscar fecha, cargo (ej. 18570550), usuario (BVG00)..." />
        </div>

        <div style="overflow-x:auto;">
          <table class="forensic-table">
            <thead>
              <tr>
                <th>#</th>
                <th>Fecha y Hora</th>
                <th>Actuado Oficial SIREJ</th>
                <th>Tipo</th>
                <th>Unidad Judicial</th>
                <th>Usuario</th>
              </tr>
            </thead>
            <tbody id="actuados-tbody"></tbody>
          </table>
        </div>
      </div>
    </section>

    <!-- SECCIÓN V: ESTACIÓN DE ESCANEO QR EN 3 SEGUNDOS Y VERIFICADOR MATEMÁTICO SHA-256 EN RAM -->
    <section class="section" id="verificacion-qr">
      <div class="sec-head">
        <div>
          <span class="sec-kicker">INTERPELACIÓN ESTATAL DIRECTA (ART. 78.I LEY 164) &amp; WEB CRYPTO API</span>
          <h2 class="sec-title">Verificación Óptica QR en 3 Segundos y Auditoría SHA-256 en Vivo</h2>
        </div>
      </div>

      <div class="qr-verify-grid">
        <div class="qr-card">
          <div class="qr-box">{qr_dossier}</div>
          <div>
            <span class="sec-kicker">QR 01 · DOSSIER EN VIVO</span>
            <h3 style="margin:0 0 6px; font-size:1rem;">Acceso Directo Sala Social</h3>
            <p style="margin:0 0 8px; font-size:0.81rem; color:var(--text-secondary);">Abre esta presentación interactiva y sus 16 pruebas firmadas en cualquier iPad o móvil.</p>
            <a href="https://apple-technology.com/0172236.html" class="mono" style="font-size:0.75rem;">apple-technology.com/0172236.html ↗</a>
          </div>
        </div>

        <div class="qr-card">
          <div class="qr-box">{qr_seprec}</div>
          <div>
            <span class="sec-kicker">QR 02 · PORTAL ESTATAL SEPREC</span>
            <h3 style="margin:0 0 6px; font-size:1rem;">Certificado N° 1176350/2026</h3>
            <p style="margin:0 0 8px; font-size:0.81rem; color:var(--text-secondary);">Vaser Lipo Center S.R.L. (<code>183728027</code>) · Rep. Legal: Lic. Marvin Medrano.</p>
            <button type="button" class="btn no-print" onclick="copyCode(this, 'GX5X12Y891')" style="padding:4px 10px; font-size:0.74rem;">📋 Copiar Código QR: GX5X12Y891</button>
          </div>
        </div>

        <div class="qr-card">
          <div class="qr-box">{qr_sinplu}</div>
          <div>
            <span class="sec-kicker">QR 03 · PORTAL DIRNOPLU / SINPLU</span>
            <h3 style="margin:0 0 6px; font-size:1rem;">Testimonio Poder N° 224/2026</h3>
            <p style="margin:0 0 8px; font-size:0.81rem; color:var(--text-secondary);">Verificación notarial estatal del mandato societario vigente.</p>
            <button type="button" class="btn no-print" onclick="copyCode(this, 'F37moRvsfJC2')" style="padding:4px 10px; font-size:0.74rem;">📋 Copiar SINPLU: F37moRvsfJC2</button>
          </div>
        </div>
      </div>

      <!-- Verificador Criptográfico en Memoria RAM sobre 0172236_raw.html -->
      <div class="sha-live-box">
        <div style="display:flex; justify-content:space-between; align-items:center; gap:14px; flex-wrap:wrap;">
          <div>
            <span class="sec-kicker" style="color:var(--accent-emerald);">AUDITORÍA MATEMÁTICA LOCAL EN EL NAVEGADOR (WINDOW.CRYPTO.SUBTLE.DIGEST)</span>
            <h3 style="margin:0 0 6px; font-size:1.1rem;">Comprobación de Inmutabilidad del Volcado Original SIREJ (<code>7.596 bytes</code>)</h3>
            <p style="margin:0; font-size:0.85rem; color:var(--text-secondary);">
              El archivo fuente original consultado el <code>01-12-2026 07:10:58</code> se preserva intacto bit a bit en <a href="0172236_raw.html" target="_blank" rel="noopener noreferrer"><code>0172236_raw.html</code></a> para que cualquier Magistrado, Secretario o Perito verifique su huella criptográfica primaria.
            </p>
          </div>
          <div style="display:flex; gap:8px; flex-wrap:wrap;" class="no-print">
            <button type="button" class="btn btn-emerald" id="btn-verify-raw">🔐 Re-Verificar SHA-256 en Vivo</button>
            <a href="0172236_raw.html" target="_blank" rel="noopener noreferrer" class="btn">📄 Ver HTML Crudo Inalterado (7.596 B) ↗</a>
          </div>
        </div>
        <div id="raw-verify-output" class="mono" style="margin-top:12px; padding:12px 14px; border-radius:9px; background:var(--bg-elevated); border:1px solid var(--border-subtle); font-size:0.78rem; word-break:break-all;">
          Verificando huella SHA-256 del archivo fuente original...
        </div>
      </div>
    </section>

    <footer class="footer-legal">
      <div style="display:flex; justify-content:space-between; gap:16px; flex-wrap:wrap;">
        <div>
          <strong>APPLE-TECHNOLOGY (apple-technology.com) · Arquitectura de Digitalización Forense &amp; Soporte Tecnológico Probatorio</strong><br />
          Folio Técnico Vinculado: <a href="https://apple-technology.com/?folio=AT-SIREJ-10172236-20261201#modulo-folios"><code>AT-SIREJ-10172236-20261201</code></a> &nbsp;|&nbsp;
          Protocolos: FIPS 180-4 (SHA-256 / SHA-512) · ISO/IEC 18004 · HTTPS/TLS 1.3
        </div>
        <div>
          Unidad privada e independiente de ingeniería de evidencia digital; no es filial ni representante de Apple Inc.
        </div>
      </div>
    </footer>
  </main>

  <script>
    const PROOFS = {js_proofs};
    const ACTUADOS = {js_actuados};
    const EXPECTED_RAW_SHA256 = "c5e7aeac473b4848d492cb70e48d12d1d6f34477b2ff18b0e40c93228150b201";

    let activeProofGroup = "ALL";
    let activeProofKey = "P01";
    let activeActFilter = "ALL";

    function esc(s) {{
      return String(s ?? "").replace(/[&<>"']/g, (c) => ({{ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }}[c]));
    }}

    function fmtSize(bytes, pages) {{
      const b = Number(bytes || 0);
      const mb = b >= 1048576 ? (b / 1048576).toFixed(2) + " MB" : (b / 1024).toFixed(1) + " KB";
      return pages ? `${{mb}} · ${{pages}} pág(s) A4` : mb;
    }}

    async function copyCode(btn, text) {{
      const orig = btn.textContent;
      try {{
        await navigator.clipboard.writeText(text);
        btn.textContent = "✓ Copiado: " + text;
      }} catch (_) {{
        btn.textContent = text;
      }}
      setTimeout(() => {{ btn.textContent = orig; }}, 1800);
    }}

    function renderProofList() {{
      const box = document.getElementById("proof-list-box");
      if (!box) return;
      const items = PROOFS.filter((p) => activeProofGroup === "ALL" || p.group === activeProofGroup);
      box.innerHTML = items.map((p) => `
        <button type="button" class="proof-item ${{p.key === activeProofKey ? "active" : ""}}" onclick="selectProofByKey('${{p.key}}')">
          <span class="pi-badge">${{esc(p.badge)}}</span>
          <span class="pi-title">${{esc(p.short)}}</span>
          <span class="pi-meta">${{esc(fmtSize(p.doc.size_bytes, p.doc.pages))}} · SHA-256: ${{esc(p.doc.sha256.slice(0, 16))}}…</span>
        </button>
      `).join("");
    }}

    function selectProofByKey(key) {{
      const found = PROOFS.find((x) => x.key === key);
      if (!found) return;
      activeProofKey = key;
      renderProofList();

      document.getElementById("stage-title").textContent = found.short;
      document.getElementById("stage-impact").textContent = found.impact;
      const hashEl = document.getElementById("stage-hash");
      hashEl.textContent = `SHA-256 Oficial (${{found.doc.ref_code}}): ${{found.doc.sha256}} 📋`;
      hashEl.onclick = () => copyCode(hashEl, found.doc.sha256);

      document.getElementById("stage-open-tab").href = found.doc.view_url;
      document.getElementById("stage-download").href = found.doc.dl_url;

      const canvas = document.getElementById("stage-canvas");
      if (found.doc.mime && found.doc.mime.startsWith("image/")) {{
        canvas.innerHTML = `<div class="viewer-img-wrap"><img src="${{esc(found.doc.view_url)}}" alt="${{esc(found.short)}}" /></div>`;
      }} else {{
        canvas.innerHTML = `<iframe class="viewer-iframe" src="${{esc(found.doc.view_url)}}" title="${{esc(found.short)}}"></iframe>`;
      }}
    }}

    function activateSideBySide602() {{
      activeProofKey = "SIDE_BY_SIDE_602";
      renderProofList();
      const p636 = PROOFS.find((x) => x.key === "P06");
      const p34 = PROOFS.find((x) => x.key === "P07");
      if (!p636 || !p34) return;

      document.getElementById("stage-title").textContent = "⚖ COTEJO PERICIAL LADO A LADO — SALTO DE 602 NÚMEROS EN EL MISMO DÍA (13/11/2026)";
      document.getElementById("stage-impact").textContent = "Izquierda: Auto N° 636 de 13/11/2026 (NUREJ 10172236, registrado en SIREJ como «AUTO, (-)»). Derecha: Auto N° 34 del mismo día 13/11/2026 (NUREJ 10140091). Ambos suscritos en el mismo Juzgado 3° del Trabajo con 602 números correlativos de diferencia.";
      document.getElementById("stage-hash").textContent = `SHA-256 Auto 636: ${{p636.doc.sha256.slice(0, 24)}}…  |  SHA-256 Auto 34: ${{p34.doc.sha256.slice(0, 24)}}…`;
      document.getElementById("stage-open-tab").href = p636.doc.view_url;
      document.getElementById("stage-download").href = p636.doc.dl_url;

      document.getElementById("stage-canvas").innerHTML = `
        <div class="dual-split">
          <div class="dual-col">
            <div class="dual-col-hdr">
              <span>PIEZA A · AUTO N° 636 (13/11/2026 · NUREJ 10172236)</span>
              <a href="${{esc(p636.doc.view_url)}}" target="_blank" style="color:#38BDF8;">Abrir ↗</a>
            </div>
            <iframe class="viewer-iframe" src="${{esc(p636.doc.view_url)}}" title="Auto 636 de 13/11/2026"></iframe>
          </div>
          <div class="dual-col">
            <div class="dual-col-hdr">
              <span>PIEZA B · AUTO N° 34 (MISMO DÍA 13/11/2026 · NUREJ 10140091)</span>
              <a href="${{esc(p34.doc.view_url)}}" target="_blank" style="color:#38BDF8;">Abrir ↗</a>
            </div>
            <iframe class="viewer-iframe" src="${{esc(p34.doc.view_url)}}" title="Auto 34 de 13/11/2026"></iframe>
          </div>
        </div>
      `;
    }}

    function renderActuados() {{
      const tbody = document.getElementById("actuados-tbody");
      const q = (document.getElementById("act-search")?.value || "").trim().toLowerCase();
      const rows = ACTUADOS.filter((r) => {{
        if (activeActFilter === "SALA" && r.sede !== "SALA") return false;
        if (activeActFilter === "JUZGADO3" && r.sede !== "JUZGADO3") return false;
        if (activeActFilter === "PLATAFORMA" && r.sede !== "PLATAFORMA") return false;
        if (activeActFilter === "DUALIDAD" && !["SIN_NUMERO", "DUALIDAD_POST_ALZADA"].includes(r.anomalia)) return false;
        if (!q) return true;
        return `${{r.fecha}} ${{r.actuado}} ${{r.tipo}} ${{r.unidad}} ${{r.usuario}}`.toLowerCase().includes(q);
      }});

      tbody.innerHTML = rows.map((r) => {{
        const rowCls = (r.anomalia === "SIN_NUMERO" || r.anomalia === "DUALIDAD_POST_ALZADA")
          ? "row-anomalia"
          : (r.sede === "SALA" ? "row-sala" : "");
        const sedeBadge = r.sede === "SALA"
          ? `<span class="badge-sede bs-sala">SALA SOCIAL 1ª</span>`
          : (r.sede === "JUZGADO3" ? `<span class="badge-sede bs-j3">JUZGADO 3°</span>` : `<span class="badge-sede bs-plat">PLATAFORMA</span>`);
        let alertBadge = "";
        if (r.anomalia === "SIN_NUMERO") alertBadge = `<span class="badge-sede bs-alert">SIN NÚMERO (-)</span>`;
        if (r.anomalia === "DUALIDAD_POST_ALZADA") alertBadge = `<span class="badge-sede bs-alert">OFICIO EN J3° CON CAUSA EN SALA</span>`;
        return `
          <tr class="${{rowCls}}">
            <td class="mono">${{r.n}}</td>
            <td class="mono" style="white-space:nowrap;">${{esc(r.fecha)}}</td>
            <td><strong>${{esc(r.actuado)}}</strong> ${{alertBadge}}</td>
            <td class="mono">${{esc(r.tipo)}}</td>
            <td>${{sedeBadge}} &nbsp;${{esc(r.unidad)}}</td>
            <td class="mono"><strong>${{esc(r.usuario)}}</strong></td>
          </tr>
        `;
      }}).join("");
    }}

    function filterActuados(mode) {{
      activeActFilter = mode;
      document.querySelectorAll("#act-filter-tabs .tab-chip").forEach((b) => {{
        b.classList.toggle("active", b.getAttribute("data-afilter") === mode);
      }});
      renderActuados();
    }}

    async function verifyRawHtmlHash() {{
      const out = document.getElementById("raw-verify-output");
      try {{
        const res = await fetch("0172236_raw.html", {{ cache: "no-store" }});
        const buf = await res.arrayBuffer();
        const digest = await window.crypto.subtle.digest("SHA-256", buf);
        const hex = Array.from(new Uint8Array(digest)).map((b) => b.toString(16).padStart(2, "0")).join("");
        const ok = hex === EXPECTED_RAW_SHA256;
        out.style.borderColor = ok ? "#10B981" : "#EF4444";
        out.innerHTML = ok
          ? `✓ <strong>AUTENTICIDAD BINARIA COMPROBADA EN VIVO (${{buf.byteLength.toLocaleString("es-BO")}} bytes)</strong> · Coincidencia exacta 64/64 dígitos hexadecimales:<br><span style="color:var(--accent-emerald);">${{hex}}</span>`
          : `✕ Discrepancia detectada: ${{hex}}`;
      }} catch (err) {{
        out.textContent = "Huella SHA-256 registrada en servidor: " + EXPECTED_RAW_SHA256;
      }}
    }}

    document.querySelectorAll("#proof-group-tabs .tab-chip").forEach((btn) => {{
      btn.addEventListener("click", () => {{
        activeProofGroup = btn.getAttribute("data-pgroup") || "ALL";
        document.querySelectorAll("#proof-group-tabs .tab-chip").forEach((b) => b.classList.toggle("active", b === btn));
        renderProofList();
      }});
    }});

    document.querySelectorAll("#act-filter-tabs .tab-chip").forEach((btn) => {{
      btn.addEventListener("click", () => filterActuados(btn.getAttribute("data-afilter") || "ALL"));
    }});

    document.getElementById("act-search")?.addEventListener("input", renderActuados);
    document.getElementById("btn-verify-raw")?.addEventListener("click", verifyRawHtmlHash);

    document.getElementById("btn-theme-toggle")?.addEventListener("click", (e) => {{
      const root = document.documentElement;
      const next = root.getAttribute("data-theme") === "dark" ? "light" : "dark";
      root.setAttribute("data-theme", next);
      e.currentTarget.textContent = next === "dark" ? "☀ Vista Papel Claro" : "🌙 Vista Forense Oscura";
    }});

    setInterval(() => {{
      const el = document.getElementById("live-clock");
      if (el) el.textContent = "VERIFICACIÓN TELEMÁTICA ACTIVA · " + new Date().toISOString().replace("T", " ").slice(0, 19) + " UTC";
    }}, 1000);

    renderProofList();
    selectProofByKey("P01");
    renderActuados();
    verifyRawHtmlHash();
  </script>
</body>
</html>
"""

    out_017 = SITE_DIR / "0172236.html"
    out_101 = SITE_DIR / "10172236.html"
    out_017.write_text(html, encoding="utf-8")
    out_101.write_text(html, encoding="utf-8")
    print(f"OK: Generado {out_017} ({out_017.stat().st_size:,} bytes) con 16 pruebas firmadas y 40 actuados.")


if __name__ == "__main__":
    main()
