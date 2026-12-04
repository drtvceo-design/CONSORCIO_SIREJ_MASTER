#!/usr/bin/env python3
"""
Generador de Micrositios BISA (10137920 / 10137921) + Líneas de Tiempo Ganadero/BISA en apple-technology.com
+ 11 Memoriales Individualizados con Códigos QR Reales separados estrictamente por Juzgado y por Sala (A4 PDF + DOCX)
Incluye:
- Sarah (10169733): Sala Social 1ª + Juzgado 3° Trabajo
- Carla (10209417): Sala Social 1ª + Juzgado 3° Trabajo
- Pedro (10172236): Sala Social 1ª + Juzgado 3° Trabajo (Complementación, Enmienda, Rectificación de hojas Auto 674 + Pago/Provisión Recaudos Art. 259.2 CPC + QR Pruebas)
- Banco Ganadero (10147359 J7° + 10147359 Sala Civil 2ª + 10151264 J14°): SEPREC 1199780/2026 QR 9W29XVMAN6, Informe Apple Tech y Líneas de Tiempo
- Banco BISA (10137920 J14° + 10137921 J11°): SEPREC 1199706/2026 QR 6MN94L5MM5, Auto 1261, Prevención 15:17 vs 15:22, Informe Apple Tech y Líneas de Tiempo
"""
from __future__ import annotations

import base64
import html
import io
import json
import shutil
import subprocess
import tempfile
from datetime import datetime
from pathlib import Path

import qrcode
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt, RGBColor
from pypdf import PdfReader

BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
AT_DIR = Path("/Users/kuchimac/.gemini/antigravity/scratch/APPLE_TECHNOLOGY_SOPORTE_PROBATORIO")
OUT_ROOT = BASE / "18_SISTEMA_QR_APPLE_TECHNOLOGY_DOBLE_CUADERNO_02DIC2026"
SEDE_PDF = OUT_ROOT / "02_MEMORIALES_SEPARADOS_POR_SEDE_A4_PDF"
SEDE_DOCX = OUT_ROOT / "02_MEMORIALES_SEPARADOS_POR_SEDE_DOCX"
RED_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
AUDIOS_SRC = BASE / "reportes_auditoria" / "AUDIOS_AVA_POR_NUREJ"
CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"

for d in (SEDE_PDF, SEDE_DOCX, AT_DIR / "assets" / "audios"):
    d.mkdir(parents=True, exist_ok=True)

CLOUD = json.loads((OUT_ROOT / "cloud_links_verificados.json").read_text(encoding="utf-8"))
DRIVE_HUB = CLOUD["drive_hub_url"]
COLAB_URL = CLOUD["colab_url"]
DRIVE_CARLA_SARAH = CLOUD["drive_carla_sarah_url"]
DRIVE_GANADERO_J14 = CLOUD["drive_ganadero_j14_url"]
SIREJ_OFFICIAL = "https://sirej.organojudicial.gob.bo/"
SEPREC_URL = "https://tramites.seprec.gob.bo/"
SINPLU_URL = "https://sinplu.dirnoplu.gob.bo/"
FOLIO_MAESTRO_URL = "https://apple-technology.com/?folio=AT-MX-SOP-2026-1126"
HUB_URL = "https://apple-technology.com/doble-cuaderno.html"

CORP_CONSULTORA = (
    "APPLE TECHNOLOGY (https://apple-technology.com · Folio Maestro AT-MX-SOP-2026-1126), "
    "Consultora Externa Tecnológica, Pericial y de Custodia Cripto-Forense de "
    "VASER LIPO CENTER S.R.L. (NIT/SEPREC 183728027 · QR GX5X12Y891 · Poder 224/2026 SINPLU F37moRvsfJC2), "
    "EL CENTENIAL S.R.L. (NIT/SEPREC 471860025 · Cert. SEPREC 1136039/2026 · QR KTAA2YCNIA) y "
    "CASA RED S.R.L. / CASARED S.R.L. (NIT/SEPREC 474366027 · QR RGYC7EFWG7 · Poder 186/2026 · QR DF8UK6GZOG)"
)

# 1. Copiar audios reales de Banco BISA (10137920 y 10137921)
for src_n, dst_n in [
    ("38_NUREJ_10137920_BISA_J14.mp3", "audio_10137920_bisa_j14.mp3"),
    ("26_NUREJ_10137921_BISA_J11.mp3", "audio_10137921_bisa_j11.mp3"),
]:
    sp = AUDIOS_SRC / src_n
    if sp.exists():
        shutil.copy2(sp.resolve(), AT_DIR / "assets" / "audios" / dst_n)
        print(f"  ✓ Audio BISA copiado: {dst_n}")


def qr_data_uri(url: str, box_size: int = 5) -> str:
    qr = qrcode.QRCode(version=None, error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=box_size, border=2)
    qr.add_data(url)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white").convert("RGB")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode("ascii")


def save_qr_png(url: str, path: Path) -> Path:
    qr = qrcode.QRCode(version=None, error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=8, border=2)
    qr.add_data(url)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white").convert("RGB")
    img.save(path, format="PNG")
    return path


WEB_CSS = """
:root{--bg:#070b14;--panel:#0f172a;--border:rgba(148,163,184,.24);--text:#f1f5f9;--muted:#94a3b8;--cyan:#38bdf8;--emerald:#34d399;--amber:#fbbf24;}
*{box-sizing:border-box}body{margin:0;font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Arial,sans-serif;background:radial-gradient(circle at top right,#102040 0%,var(--bg) 52%);color:var(--text);line-height:1.55}
a{color:var(--cyan);text-decoration:none}a:hover{text-decoration:underline}
.wrap{max-width:1120px;margin:0 auto;padding:18px 16px 56px}
.topbar{display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:10px;padding:12px 16px;border:1px solid var(--border);border-radius:14px;background:rgba(15,23,42,.9);margin-bottom:18px}
.brand{font-weight:800;font-size:1rem;color:#fff}
.badge{display:inline-block;padding:4px 10px;border-radius:999px;font-size:.78rem;font-weight:700;border:1px solid rgba(52,211,153,.45);background:rgba(16,185,129,.14);color:var(--emerald)}
.badge-cyan{border-color:rgba(56,189,248,.45);background:rgba(56,189,248,.14);color:var(--cyan)}
.badge-amber{border-color:rgba(251,191,36,.45);background:rgba(251,191,36,.14);color:var(--amber)}
.hero,.card{background:rgba(15,23,42,.92);border:1px solid var(--border);border-radius:16px;padding:18px;margin-bottom:16px}
h1{margin:8px 0 10px;font-size:clamp(1.3rem,3vw,1.95rem);color:#fff}h2{margin:0 0 10px;font-size:1.18rem;color:#fff}h3{margin:0 0 6px;font-size:1rem;color:var(--cyan)}
.lead{color:#cbd5e1;margin:0 0 10px;font-size:.96rem}
.btn-row{display:flex;flex-wrap:wrap;gap:10px;margin-top:10px}
.btn{display:inline-flex;align-items:center;gap:6px;padding:9px 13px;border-radius:10px;font-weight:700;font-size:.86rem}
.btn-primary{background:#0284c7;color:#fff}.btn-emerald{background:#059669;color:#fff}.btn-glass{background:rgba(30,41,59,.88);color:#e2e8f0;border:1px solid var(--border)}
.tl-table{width:100%;border-collapse:collapse;font-size:.88rem;margin-top:8px}
.tl-table th,.tl-table td{border:1px solid var(--border);padding:8px 9px;vertical-align:top;text-align:left}
.tl-table th{background:rgba(30,41,59,.95);color:var(--cyan)}
.proof-item{background:rgba(15,23,42,.88);border:1px solid var(--border);border-left:4px solid var(--cyan);border-radius:12px;padding:12px 15px;margin-bottom:10px}
.audio-box{background:rgba(16,185,129,.1);border:1px solid rgba(52,211,153,.38);border-radius:12px;padding:14px;margin-bottom:14px}
audio{width:100%;margin-top:6px}
.qr-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:12px;margin-top:10px}
.qr-card{background:#0b1222;border:1px solid var(--border);border-radius:12px;padding:12px;text-align:center}
.qr-card img{width:130px;height:130px;background:#fff;padding:6px;border-radius:8px}
.footer{margin-top:24px;padding-top:12px;border-top:1px solid var(--border);font-size:.8rem;color:var(--muted);text-align:center}
"""


def build_bisa_page(nurej_main: str, sede_txt: str, audio_main: str, audio_gemelo: str) -> str:
    page_u = f"https://apple-technology.com/{nurej_main}.html"
    timeline = [
        ("26/01/2023 · 15:17:18", "NUREJ 10137920 (J14° Civil · idseg 10592875)", "Ingreso PREVIO por Plataforma Sucre (5 minutos antes que el J11°). Consagra la PREVENCIÓN JURISDICCIONAL del Juzgado 14° Civil."),
        ("26/01/2023 · 15:22:28", "NUREJ 10137921 (J11° Civil · idexp 343203)", "Ingreso posterior del proceso gemelo de Banco BISA S.A. con contrato mutilado al 50%."),
        ("13/10/2026 y 28/10/2026", "Decreto 13/10 y Auto Simple N° 1261 (fs. 539 · J14°)", "Órdenes firmes de fase de liquidación (Puntos 2, 3 y 4) pendientes de ejecución inmediata en J14°."),
        ("Nov 2026 (SEPREC)", "Certificado Específico SEPREC N° 1199706/2026 (QR: 6MN94L5MM5)", "Acredita Matrícula 1020149020, baja registral y acefalía de representación inscrita de Banco BISA S.A. en Sucre con revocatoria automática."),
        ("01/12/2026 · 12:19:40", "NUREJ 10137920 (idseg 18628127 · VVA00)", "Recepción oficial en Juzgado 14° Civil del expediente devuelto de Sala Civil Segunda (329 actuados verificados en SIREJ Solo Lectura) y pase a Secretaría 15:38."),
        ("01–02/12/2026", "Bloque Ofensivo BISA (J11° + J14° + ASFI + Fiscalía)", "Despliegue de prueba cruzada 10137921 ↔ 10137920, denuncia regulatoria ASFI Ley N° 393 y custodia QR Apple Technology."),
    ]
    tl_rows = "\n".join(f"<tr><td><strong>{html.escape(f)}</strong></td><td>{html.escape(a)}</td><td>{html.escape(d)}</td></tr>" for f, a, d in timeline)
    qrs = [
        (f"Micrositio BISA {nurej_main}", page_u),
        ("Certificado SEPREC QR (6MN94L5MM5)", SEPREC_URL),
        ("Consultora Apple Technology", FOLIO_MAESTRO_URL),
        ("Cuaderno Colab SHA-256", COLAB_URL),
        ("Portal Oficial SIREJ Bolivia", SIREJ_OFFICIAL),
    ]
    qr_html = "\n".join(
        f'<div class="qr-card"><img src="{qr_data_uri(u)}" alt="QR"/><div style="font-weight:700;font-size:.85rem;margin-top:6px;">{html.escape(t)}</div><div style="font-size:.74rem;margin-top:4px;"><a href="{html.escape(u)}" target="_blank">Abrir ↗</a></div></div>'
        for t, u in qrs
    )
    return f"""<!DOCTYPE html>
<html lang="es"><head><meta charset="utf-8"/><meta name="viewport" content="width=device-width,initial-scale=1"/>
<meta name="robots" content="noindex,nofollow"/>
<title>NUREJ {nurej_main} — Banco BISA S.A. (SEPREC 1199706/2026, Informe y Línea de Tiempo QR) | Apple Technology</title>
<style>{WEB_CSS}</style></head><body><div class="wrap">
  <div class="topbar">
    <div class="brand">🍎 APPLE TECHNOLOGY · Auditoría Forense Banco BISA S.A. (SEPREC + Informe + Línea de Tiempo)</div>
    <div><a class="btn btn-glass" href="doble-cuaderno.html">← Hub Multi-Causa</a> <a class="btn btn-primary" href="{SIREJ_OFFICIAL}" target="_blank">⚖ SIREJ Oficial ↗</a></div>
  </div>
  <div class="hero">
    <span class="badge">NUREJ {nurej_main} · SEPREC QR: 6MN94L5MM5</span>
    <span class="badge badge-cyan">BANCO BISA S.A. (MATRÍCULA 1020149020)</span>
    <span class="badge badge-amber">329 ACTUADOS SIREJ AUDITADOS</span>
    <h1>Banco BISA S.A. — NUREJ {nurej_main} ({html.escape(sede_txt)})</h1>
    <p class="lead"><strong>Consultora Externa Tecnológica:</strong> {html.escape(CORP_CONSULTORA)}.</p>
    <p class="lead"><strong>Causas Gemelas Cruzadas:</strong> <code>NUREJ 10137920</code> (Juzgado 14° Civil · Prevención <code>26/01/2023 15:17:18</code> · devuelto de Sala Civil 2ª el <code>01/12/2026 12:19:40</code>) &harr; <code>NUREJ 10137921</code> (Juzgado 11° Civil · <code>15:22:28</code> · contrato mutilado al 50%).</p>
    <div class="btn-row">
      <a class="btn btn-primary" href="{SIREJ_OFFICIAL}" target="_blank">⚖ Constatar en SIREJ Oficial ↗</a>
      <a class="btn btn-emerald" href="{SEPREC_URL}" target="_blank">🏛 Validar SEPREC QR 6MN94L5MM5 ↗</a>
      <a class="btn btn-glass" href="{DRIVE_HUB}" target="_blank">📁 Bóveda Drive ↗</a>
      <a class="btn btn-glass" href="{COLAB_URL}" target="_blank">📓 Cuaderno Colab SHA-256 ↗</a>
      <a class="btn btn-glass" href="10137920.html">J14° (10137920)</a>
      <a class="btn btn-glass" href="10137921.html">J11° (10137921)</a>
    </div>
  </div>

  <div class="audio-box">
    <h3>🎧 Audios Explicativos Forenses (Juzgado 14° Civil y Juzgado 11° Civil — Banco BISA S.A.)</h3>
    <div style="font-size:.86rem;color:#d1fae5;margin-top:6px;"><strong>Audio Principal ({nurej_main}):</strong></div>
    <audio controls preload="metadata" src="{html.escape(audio_main)}"></audio>
    <div style="font-size:.86rem;color:#d1fae5;margin-top:8px;"><strong>Audio Proceso Gemelo Cruzado:</strong></div>
    <audio controls preload="metadata" src="{html.escape(audio_gemelo)}"></audio>
  </div>

  <div class="card">
    <h2>🏛 Informe Técnico SEPREC N° 1199706/2026 (QR: 6MN94L5MM5) y Auditoría Apple Technology</h2>
    <div class="proof-item"><strong>1. Acefalía de Representación Inscrita de Banco BISA S.A. en Sucre (SEPREC 1199706/2026 · QR 6MN94L5MM5):</strong> El Certificado Específico estatal verifica la Matrícula <code>1020149020</code>, acreditando baja registral y revocatoria automática de representación en plaza Sucre, viciando de nulidad absoluta la personería ejecutante.</div>
    <div class="proof-item"><strong>2. Prevención Jurisdiccional Exacta (15:17:18 vs. 15:22:28 del 26/01/2023):</strong> El contraste de marcas de tiempo oficiales de SIREJ acredita que el <code>NUREJ 10137920</code> (J14° Civil) previno 5 minutos y 10 segundos antes que el <code>NUREJ 10137921</code> (J11° Civil), imponiendo acumulación y prohibición de doble ejecución.</div>
    <div class="proof-item"><strong>3. Ejecución Inmediata del Auto Simple N° 1261 (fs. 539, Puntos 2, 3 y 4) y Contrato Mutilado al 50% (Ley N° 393):</strong> Habiéndose devuelto el <code>10137920</code> de Sala Civil Segunda el <code>01/12/2026 hrs. 12:19:40</code>, corresponde el cumplimiento inmediato de las órdenes firmes de liquidación, auditoría regulatoria ASFI y tutela penal.</div>
    <div class="proof-item"><strong>4. Espejo SIREJ Actualizado Periódicamente + Constatación en Vivo:</strong> Con cualquier dispositivo móvil se verifica este informe, el certificado SEPREC (<code>6MN94L5MM5</code>) y se accede en 1 clic a <code>sirej.organojudicial.gob.bo</code> para constatar en tiempo real los 329 actuados oficiales.</div>
  </div>

  <div class="card">
    <h2>⏱ Línea de Tiempo Forense Verificada (SIREJ Solo Lectura vs. Actuados Físicos)</h2>
    <table class="tl-table">
      <thead><tr><th style="width:22%;">Fecha / Hora</th><th style="width:28%;">Hito / Registro SIREJ / SEPREC</th><th>Alcance Probatorio y Jurídico</th></tr></thead>
      <tbody>{tl_rows}</tbody>
    </table>
  </div>

  <div class="card">
    <h2>📱 Códigos QR de Acceso Rápido (Celular / Tablet / PC)</h2>
    <div class="qr-grid">{qr_html}</div>
  </div>
  <div class="footer">Apple Technology (https://apple-technology.com) · Consultora Externa de VASER LIPO CENTER S.R.L., EL CENTENIAL S.R.L. y CASA RED S.R.L. · Folio AT-MX-SOP-2026-1126 · {datetime.now().strftime('%d/%m/%Y %H:%M')} BOT</div>
</div></body></html>"""


# 2. Publicar 10137920.html y 10137921.html + añadir Línea de Tiempo + Informe SEPREC a 10147359.html + actualizar doble-cuaderno.html, index.html y app.js
(AT_DIR / "10137920.html").write_text(
    build_bisa_page("10137920", "Juzgado Público Civil y Comercial N° 14 de Sucre · Prevención 15:17:18", "assets/audios/audio_10137920_bisa_j14.mp3", "assets/audios/audio_10137921_bisa_j11.mp3"),
    encoding="utf-8",
)
(AT_DIR / "10137921.html").write_text(
    build_bisa_page("10137921", "Juzgado Público Civil y Comercial N° 11 de Sucre · Contrato Mutilado 50% y SEPREC 1199706/2026", "assets/audios/audio_10137921_bisa_j11.mp3", "assets/audios/audio_10137920_bisa_j14.mp3"),
    encoding="utf-8",
)
print("  ✓ 10137920.html y 10137921.html (Banco BISA S.A.) generados")

# Enriquecer 10147359.html con Línea de Tiempo explícita SIREJ vs Papel e Informe SEPREC 1199780/2026 si no existe aún
g7_path = AT_DIR / "10147359.html"
g7_html = g7_path.read_text(encoding="utf-8")
if "Línea de Tiempo Cronológica SIREJ vs. Cuaderno Paralelo (Banco Ganadero" not in g7_html:
    tl_ganadero = """
  <div class="card" style="margin-bottom:16px;">
    <h2>⏱ Línea de Tiempo Cronológica SIREJ vs. Cuaderno Paralelo (Banco Ganadero S.A. — SEPREC 1199780/2026)</h2>
    <table style="width:100%;border-collapse:collapse;font-size:0.88rem;margin-top:8px;">
      <thead><tr style="background:rgba(30,41,59,0.95);color:#38bdf8;"><th style="border:1px solid rgba(148,163,184,0.25);padding:7px;">Fecha</th><th style="border:1px solid rgba(148,163,184,0.25);padding:7px;">Hito Verificado (SIREJ / SEPREC / Papel)</th><th style="border:1px solid rgba(148,163,184,0.25);padding:7px;">Prueba de Nulidad Absoluta</th></tr></thead>
      <tbody>
        <tr><td style="border:1px solid rgba(148,163,184,0.25);padding:7px;"><strong>12/07/2023</strong></td><td style="border:1px solid rgba(148,163,184,0.25);padding:7px;">Demanda inicial Banco Ganadero (Matrícula 1028421024)</td><td style="border:1px solid rgba(148,163,184,0.25);padding:7px;">Cert. SEPREC N° 1199780/2026 Pág. 49: 42 días de matrícula caduca al demandar y 722 días continuos sin actualización.</td></tr>
        <tr><td style="border:1px solid rgba(148,163,184,0.25);padding:7px;"><strong>20/05/2025</strong></td><td style="border:1px solid rgba(148,163,184,0.25);padding:7px;">Revocatoria expresa del Poder N° 365/2020 (SEPREC Pág. 40)</td><td style="border:1px solid rgba(148,163,184,0.25);padding:7px;">11 meses ANTES del remate de 13/04/2026; firma conjunta copulativa «Y» (Págs. 23 y 36). Impersonería insubsanable.</td></tr>
        <tr><td style="border:1px solid rgba(148,163,184,0.25);padding:7px;"><strong>10–17/11/2026</strong></td><td style="border:1px solid rgba(148,163,184,0.25);padding:7px;">6 Cargos Físicos (18533324, 18547083, 18557391, 18557439, 18563137, 18563152)</td><td style="border:1px solid rgba(148,163,184,0.25);padding:7px;">Ocultados fuera de ACTUADOS (agujero negro 11–24/11/2026). Cargo 18547083 (13/11) suspendió plazos bajo Art. 226.IV CPC.</td></tr>
        <tr><td style="border:1px solid rgba(148,163,184,0.25);padding:7px;"><strong>25–27/11/2026</strong></td><td style="border:1px solid rgba(148,163,184,0.25);padding:7px;">Radicatoria Sala 2ª (Auto inexistente 1133/2026) + 10 SIREJ-WEB idactuado -1101 + Cargo 18615912</td><td style="border:1px solid rgba(148,163,184,0.25);padding:7px;">17 escritos retenidos vs. pase exprés en 25 segundos del memorial 18610753 de ex-apoderados sin mandato; invisibilización de Yoselin Rosales (2 niñas, DNA Cargo 4301) y Sra. Lucía Vargas (80 años, Asiento B-2 USD 50.000).</td></tr>
      </tbody>
    </table>
  </div>
"""
    g7_html = g7_html.replace('<div class="card" style="margin-bottom:16px;">\n    <h2>📂 Pruebas Explicadas', tl_ganadero + '\n  <div class="card" style="margin-bottom:16px;">\n    <h2>📂 Pruebas Explicadas', 1)
    g7_path.write_text(g7_html, encoding="utf-8")
    print("  ✓ 10147359.html enriquecido con Línea de Tiempo SIREJ + SEPREC 1199780/2026")

# Actualizar doble-cuaderno.html, index.html y app.js con Banco BISA (10137920 y 10137921)
hub_p = AT_DIR / "doble-cuaderno.html"
hub_h = hub_p.read_text(encoding="utf-8")
if "10137920.html" not in hub_h:
    bisa_card = """<div class="card">
          <div style="display:flex; justify-content:space-between; gap:8px; align-items:center; flex-wrap:wrap;">
            <span class="badge">NUREJ 10137920 / 10137921</span>
            <span class="badge badge-cyan">Civil / Comercial / Bancario</span>
          </div>
          <h3 style="margin-top:10px;">Banco BISA S.A. — SEPREC 1199706/2026 (QR 6MN94L5MM5), Auto 1261 y Línea de Tiempo (329 Actuados)</h3>
          <p style="font-size:0.86rem; color:#cbd5e1; margin:6px 0;"><strong>Sede:</strong> Juzgado 14° Civil (Prevención 15:17:18) y Juzgado 11° Civil (15:22:28)</p>
          <p style="font-size:0.85rem; color:#94a3b8; margin:6px 0;">Acefalía de representación inscrita de Banco BISA en Sucre (SEPREC 1199706/2026), devolución de Sala Civil 2ª el 01/12/2026 hrs. 12:19:40, Auto Simple N° 1261 (fs. 539) y contrato mutilado al 50%.</p>
          <div style="margin:10px 0;"><audio controls preload="none" src="assets/audios/audio_10137920_bisa_j14.mp3"></audio></div>
          <div class="btn-row">
            <a class="btn btn-primary" href="10137920.html">📱 BISA J14° (10137920) ↗</a>
            <a class="btn btn-glass" href="10137921.html">📱 BISA J11° (10137921) ↗</a>
          </div>
        </div>"""
    hub_h = hub_h.replace('  <div class="card" style="margin-top:18px;">\n    <h2>➕ Causas Adicionales', bisa_card + '\n  </div>\n\n  <div class="card" style="margin-top:18px;">\n    <h2>➕ Causas Adicionales', 1)
    # Fix closing grid div cleanly (we inserted right before closing </div> of grid if we target it properly)
    hub_h = hub_h.replace('</div>\n\n  <div class="card" style="margin-top:18px;">\n    <h2>➕ Causas Adicionales', f'{bisa_card}\n  </div>\n\n  <div class="card" style="margin-top:18px;">\n    <h2>➕ Causas Adicionales', 1)
    hub_p.write_text(hub_h, encoding="utf-8")

idx_p = AT_DIR / "index.html"
idx_h = idx_p.read_text(encoding="utf-8")
if "10137920.html" not in idx_h:
    idx_h = idx_h.replace(
        '<a class="btn btn-glass" href="10151264.html">🏦 Ganadero J14° · 10151264</a>',
        '<a class="btn btn-glass" href="10151264.html">🏦 Ganadero J14° · 10151264</a>\n            <a class="btn btn-glass" href="10137920.html">🏛 Banco BISA J14°/J11° · 10137920</a>',
        1,
    )
    idx_p.write_text(idx_h, encoding="utf-8")

app_p = AT_DIR / "app.js"
app_s = app_p.read_text(encoding="utf-8")
if '"AT-SIREJ-10137920-20261202"' not in app_s:
    bisa_folios = """    "AT-SIREJ-10137920-20261202": {
      folio: "AT-SIREJ-10137920-20261202",
      tituloCert: "INFORME SEPREC 1199706/2026 Y LÍNEA DE TIEMPO — BANCO BISA S.A. (NUREJ 10137920 Y 10137921)",
      estado: "AUDITADO EN SOLO LECTURA (329 ACTUADOS SIREJ · SEPREC QR 6MN94L5MM5)",
      fechaEmision: "02 de diciembre de 2026 — Juzgados 14° y 11° Civil de Sucre",
      entidadBeneficiaria: "Expedientes Gemelos Banco BISA S.A. NUREJ 10137920 (J14° · Prevención 15:17:18) y NUREJ 10137921 (J11° · 15:22:28)",
      representacion: "Dr. Ignacio Pastor Tapia Vargas · Soporte Técnico Apple Technology y Consorcio Eleusis (Casa Red S.R.L. & El Centenial S.R.L.)",
      infraestructura: "Micrositios QR 10137920.html y 10137921.html · Audios AVA · Google Drive · Cuaderno Colab SHA-256",
      protocolos: "Certificado Específico SEPREC N° 1199706/2026 (QR 6MN94L5MM5) · Auto Simple 1261 fs. 539 · Ley N° 393",
      resultadoCalidad: "100% Verificable desde Celular vía QR y Constatación Directa en SIREJ Oficial",
      controles: ["SEPREC 6MN94L5MM5: OK", "329 ACTUADOS SIREJ: OK", "PREVENCIÓN J14° 15:17: OK", "AUDIOS + DRIVE + COLAB: OK"],
      reportUrl: "10137920.html",
      aliases: ["AT-SIREJ-10137920-20261202", "10137920", "10137921", "BISA-10137920", "BISA-10137921"]
    },
"""
    app_s = app_s.replace('    "AT-SIREJ-10151264-20261202": {', bisa_folios + '    "AT-SIREJ-10151264-20261202": {', 1)
    app_p.write_text(app_s, encoding="utf-8")
print("  ✓ doble-cuaderno.html, index.html y app.js actualizados con Banco BISA S.A.")


# 3. Construir los 11 Memoriales Individualizados por Sede (Juzgado vs. Sala)
def firmas_laboral() -> str:
    return """
      <td style="width:33%;"><div class="linea"></div><strong>Lic. Marvin Gilmar Medrano Chamoso</strong><br/>Rep. Legal VASER LIPO CENTER S.R.L.<br/>NIT/SEPREC 183728027 · Poder 224/2026</td>
      <td style="width:34%;"><div class="linea"></div><strong>Dr. Ignacio Pastor Tapia Vargas</strong><br/>C.I. 1115682 · <em>Ad cautelam</em><br/>Reserva Art. 195 C.Com. / AV 131/2026</td>
      <td style="width:33%;"><div class="linea"></div><strong>Dr. Julio César Saavedra Gonzales</strong><br/>ABOGADO PATROCINANTE<br/>RPA 5571820JCSG</td>
    """


def firmas_civil() -> str:
    return """
      <td style="width:50%;"><div class="linea"></div><strong>Dr. Ignacio Pastor Tapia Vargas</strong><br/>C.I. 1115682 CH. · Por derecho propio<br/>Soporte Consorcio Eleusis (Casa Red &amp; El Centenial S.R.L.)</td>
      <td style="width:50%;"><div class="linea"></div><strong>Dr. Julio César Saavedra Gonzales</strong><br/>ABOGADO PATROCINANTE<br/>RPA 5571820JCSG</td>
    """


EXORDIO_LAB = (
    "<strong>MARVIN GILMAR MEDRANO CHAMOSO</strong> (C.I. 12740296), Representante Legal exclusivo de la persona jurídica empleadora "
    "<strong>VASER LIPO CENTER S.R.L.</strong> (NIT/SEPREC 183728027 · Cert. SEPREC N° 1176350/2026 QR <code>GX5X12Y891</code> · Poder N° 224/2026 QR SINPLU <code>F37moRvsfJC2</code>), "
    "y <strong>DR. IGNACIO PASTOR TAPIA VARGAS</strong> (C.I. 1115682 CH.), interviniendo <strong>únicamente <em>ad cautelam</em> bajo reserva expresa del velo societario y separación patrimonial absoluta</strong> "
    "(Art. 195 C.Com., SCP 0140/2019-S2 y Auto de Vista Firme N° 131/2026 de 02/09/2026)"
)
EXORDIO_CIV = (
    "<strong>DR. IGNACIO PASTOR TAPIA VARGAS</strong> (C.I. 1115682 CH.), por derecho propio, con soporte técnico-pericial de la Consultora Externa "
    "<strong>APPLE TECHNOLOGY</strong> (<code>apple-technology.com</code> · Folio <code>AT-MX-SOP-2026-1126</code>) y respaldo corporativo del Holding Consorcio Eleusis "
    "(<strong>CASA RED S.R.L.</strong> NIT 474366027 QR <code>RGYC7EFWG7</code> y <strong>EL CENTENIAL S.R.L.</strong> NIT 471860025 QR <code>KTAA2YCNIA</code>)"
)

DOCS_11 = [
    # 1. SARAH -> SALA SOCIAL 1ª
    {
        "fname": "ENVIAR_A_LA_SALA_SOCIAL_1RA__NUREJ_10169733__SARAH_LOAYZA_MEMORIAL_QR_APPLE_TECH",
        "box_top": "NUREJ LEGÍTIMO: 10169733 (CAUSA 63/2024 · IDEXP 391955) · EXCLUSIÓN CLONADO 1010169733 · SALA SOCIAL 1ª",
        "cintilla": "SALA SOCIAL 1ª · NUREJ 10169733 (SARAH LOAYZA) · PRUEBAS ABUNDANTES QR APPLE TECHNOLOGY",
        "dest": "SEÑORES VOCALES DE LA SALA SOCIAL, ADMINISTRATIVA, CONTENCIOSA Y CONTENCIOSA ADMINISTRATIVA PRIMERA DEL T.D.J. DE CHUQUISACA.-",
        "suma": "I. PRESENTA Y COMPLEMENTA PRUEBA ABUNDANTE EXPLICADA UNO POR UNO CON ACCESO MÓVIL QR EN APPLE-TECHNOLOGY.COM/10169733.HTML (DOBLE CUADERNO PROCESAL, CLONACIÓN 1010169733 Y AUTO 515/2026).<br/>II. ACREDITA CONSULTORA EXTERNA APPLE TECHNOLOGY (VASER LIPO CENTER S.R.L., EL CENTENIAL S.R.L. Y CASA RED S.R.L.), AUDIOS, DRIVE, COLAB Y CONSTATACIÓN EN VIVO EN SIREJ.<br/>III. EXIGE PREVENCIÓN DE SALA, EJECUCIÓN DEL AUTO DE COMPULSA N° 20/2026 Y AUTO DE VISTA FIRME N° 131/2026. OTROSÍES.-",
        "exordio": f"{EXORDIO_LAB}, dentro del proceso social seguido por <strong>Sarah Irma Loayza Rojas</strong> (<strong>NUREJ 10169733</strong>, con prohibición absoluta de apersonamiento sobre el código clonado <strong>1010169733</strong>), ante su Sala decimos y pedimos:",
        "objeto": "Habiéndose ingresado el Incidente Espejo con 20 pruebas SHA-256 bajo <strong>Cargo SIREJ-WEB N° 18631806 (02/12/2026 hrs. 00:02:40 · 35 págs.)</strong> en conexión con el Cargo previo N° 18611679 y el espejo en Juzgado 3° (Cargo N° 18631805), ponemos a disposición inmediata de su Sala el acceso móvil universal mediante Códigos QR a las 20 láminas escaneadas, 203 actuados SIREJ auténticos (idexpediente=391955), audio explicativo, Google Drive y Cuaderno Google Colab, a fin de que los Sres. Vocales constaten en 3 segundos la existencia de 14 fracturas del Doble Cuaderno y la nulidad absoluta del código clonado 1010169733 (id -999).",
        "petitorio": "1) Tener por incorporada la prueba abundante, audios, Drive, Colab y Códigos QR en <code>apple-technology.com/10169733.html</code>; 2) Ordenar por Secretaría de Sala la constatación directa en SIREJ oficial (10169733 vs. clonado 1010169733); y 3) Emitir resolución de alzada haciendo prevalecer el Auto de Compulsa N° 20/2026 y la Cosa Juzgada del Auto de Vista Firme N° 131/2026 (separación societaria Art. 195 C.Com.).",
        "portal_url": "https://apple-technology.com/10169733.html",
        "qrs": [("Portal QR Sarah 10169733", "https://apple-technology.com/10169733.html"), ("Consultora Apple Tech", FOLIO_MAESTRO_URL), ("Drive Sarah & Cargos", DRIVE_CARLA_SARAH), ("Colab SHA-256 + SIREJ", COLAB_URL)],
        "pruebas": [
            ("S-01", "203 Actuados SIREJ (10169733) vs. Clonado 1010169733 (id -999)", "Constatable en vivo en sirej.organojudicial.gob.bo", "Prueba irrebatible de clonación procesal fuera de sistema.", "Portal 10169733.html (6.06 MB)"),
            ("S-02", "6 Decretos «NUREJ: 10» y 4 Autos en Blanco sin Número", "Cuaderno Físico Juzgado 3°", "Demuestra ruptura de correlatividad del Libro de Tomas de Razón.", "20 láminas HD SHA-256"),
            ("S-03", "Cargo Sala 1ª N° 18631806 (02/12/2026) + Cargo 18611679 + Auto 20/2026", "Prevención Funcional Sala Social 1ª", "Acredita depósito antimutilación íntegro y desacato del inferior al Auto 515/2026.", "Comprobante SIREJ + Drive"),
            ("S-04", "SEPREC 1176350/2026 (GX5X12Y891), SINPLU Poder 224/2026 y AV 131/2026", "Fe Pública Estatal QR + Audio Explicativo", "Consagra la inejecutabilidad contra el socio cuotista bajo Art. 195 C.Com.", "Verificación móvil en 3 seg."),
        ],
        "firmas": firmas_laboral(),
    },
    # 2. SARAH -> JUZGADO 3° TRABAJO
    {
        "fname": "ENVIAR_AL_JUZGADO_3_TRABAJO__NUREJ_10169733__SARAH_LOAYZA_MEMORIAL_QR_APPLE_TECH",
        "box_top": "NUREJ LEGÍTIMO: 10169733 (CAUSA 63/2024 · IDEXP 391955) · EXCLUSIÓN CLONADO 1010169733 · JUZGADO 3° TRABAJO",
        "cintilla": "JUZGADO 3° TRABAJO · NUREJ 10169733 (SARAH LOAYZA) · PRUEBAS ABUNDANTES QR APPLE TECHNOLOGY",
        "dest": "SEÑORA JUEZ PÚBLICO DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE — CHUQUISACA).-",
        "suma": "I. AMPLÍA Y EXHIBE PRUEBA ABUNDANTE EXPLICADA UNO POR UNO CON ACCESO MÓVIL QR EN APPLE-TECHNOLOGY.COM/10169733.HTML (DOBLE CUADERNO PROCESAL Y CLONACIÓN 1010169733).<br/>II. ACREDITA CONSULTORA EXTERNA APPLE TECHNOLOGY (VASER LIPO CENTER S.R.L., EL CENTENIAL S.R.L. Y CASA RED S.R.L.), AUDIOS, DRIVE, COLAB Y CONSTATACIÓN EN SIREJ.<br/>III. EXIGE AUTO INTERLOCUTORIO MOTIVADO, SANEAMIENTO DE FOJAS Y PROHIBICIÓN DE APREMIO ILEGAL. OTROSÍES.-",
        "exordio": f"{EXORDIO_LAB}, dentro del proceso social seguido por <strong>Sarah Irma Loayza Rojas</strong> (<strong>NUREJ 10169733</strong>, prohibiendo todo traslado al clonado <strong>1010169733</strong>), ante su probidad decimos y pedimos:",
        "objeto": "En complementación al Incidente de Nulidad por Doble Cuaderno con 20 pruebas ingresado bajo <strong>Cargo SIREJ-WEB N° 18631805 (02/12/2026 hrs. 00:02:18 · 36 págs.)</strong> y su espejo en Sala Social 1ª (<strong>Cargo N° 18631806</strong>), acompañamos acceso móvil universal por Códigos QR a todas las piezas explicadas una por una, audio explicativo, Google Drive y Cuaderno Colab para que Secretaría constate en el portal SIREJ oficial los 203 actuados reales frente a los 6 decretos truncados «NUREJ: 10», 4 autos sin número y el código clonado 1010169733.",
        "petitorio": "1) Tener por arrimadas las pruebas explicadas y Códigos QR verificables en 3 segundos; 2) Disponer por Secretaría constatación en vivo en SIREJ y foliación íntegra sin mutilaciones; y 3) Dictar Auto Interlocutorio motivado anulando las actuaciones paralelas y dejando sin efecto toda medida coercitiva contra persona natural ajena a la empleadora (Art. 195 C.Com. y AV 131/2026).",
        "portal_url": "https://apple-technology.com/10169733.html",
        "qrs": [("Portal QR Sarah 10169733", "https://apple-technology.com/10169733.html"), ("Consultora Apple Tech", FOLIO_MAESTRO_URL), ("Drive Sarah & Cargos", DRIVE_CARLA_SARAH), ("Colab SHA-256 + SIREJ", COLAB_URL)],
        "pruebas": [
            ("S-01", "Cargo SIREJ-WEB N° 18631805 (J3° · 36 págs.) y Espejo Sala 1ª N° 18631806", "Plataforma SIREJ-WEB 02/12/2026", "Acredita ingreso íntegro con 20 pruebas SHA-256 sin mutilaciones.", "SHA-256 1b05d0d7...a2f00b5"),
            ("S-02", "Contraste 203 Actuados SIREJ (10169733) vs. 1010169733 (id -999)", "Constatable en vivo en SIREJ", "Demuestra inexistencia legal del código clonado y 14 fracturas del doble cuaderno.", "Portal 10169733.html + Colab"),
            ("S-03", "6 Decretos «NUREJ: 10», 4 Autos en Blanco y Mandamiento de Apremio Viciado", "Escaneos HD explicados uno por uno", "Acredita nulidad absoluta insubsanable bajo Arts. 105, 106.I y 253.II CPC.", "20 láminas + Audio explicativo"),
            ("S-04", "SEPREC 1176350/2026 (GX5X12Y891), SINPLU Poder 224/2026 y AV Firme 131/2026", "Fe Pública Estatal QR", "Separación patrimonial absoluta de VASER LIPO CENTER S.R.L. (Art. 195 C.Com.).", "Verificación móvil en 3 seg."),
        ],
        "firmas": firmas_laboral(),
    },
    # 3. CARLA -> SALA SOCIAL 1ª
    {
        "fname": "ENVIAR_A_LA_SALA_SOCIAL_1RA__NUREJ_10209417__CARLA_LOAYZA_MEMORIAL_QR_APPLE_TECH",
        "box_top": "NUREJ: 10209417 (CAUSA 47/2026 · IDEXP 447836) · SALA SOCIAL 1ª · PREVENCIÓN, COMPULSA Y DOBLE CUADERNO",
        "cintilla": "SALA SOCIAL 1ª · NUREJ 10209417 (CARLA LOAYZA) · PRUEBAS ABUNDANTES QR APPLE TECHNOLOGY",
        "dest": "SEÑORES VOCALES DE LA SALA SOCIAL, ADMINISTRATIVA, CONTENCIOSA Y CONTENCIOSA ADMINISTRATIVA PRIMERA DEL T.D.J. DE CHUQUISACA.-",
        "suma": "I. PRESENTA Y AMPLÍA PRUEBA ABUNDANTE EXPLICADA UNO POR UNO CON ACCESO MÓVIL QR EN APPLE-TECHNOLOGY.COM/10209417.HTML (DOBLE CUADERNO PROCESAL, BLOQUEO POR EFECTO DIFERIDO Y COMPULSA).<br/>II. ACREDITA CONSULTORA EXTERNA APPLE TECHNOLOGY (VASER LIPO CENTER S.R.L., EL CENTENIAL S.R.L. Y CASA RED S.R.L.), AUDIOS, DRIVE, COLAB Y CONSTATACIÓN EN VIVO EN SIREJ.<br/>III. EXIGE REMISION INMEDIATA DE COMPULSA, REVOCATORIA DEL EFECTO DIFERIDO Y NULIDAD DE MULTA AUTOCONTRADICTORIA DE BS. 1.000. OTROSÍES.-",
        "exordio": f"{EXORDIO_LAB}, dentro del proceso social seguido por <strong>Carla Valeria Loayza Reyes Ortiz</strong> (<strong>NUREJ 10209417</strong>), ante su Sala decimos y pedimos:",
        "objeto": "Habiéndose ingresado el Incidente Espejo con 20 pruebas SHA-256 bajo <strong>Cargo SIREJ-WEB N° 18631804 (02/12/2026 hrs. 00:01:57 · 41 págs.)</strong>, en articulación con el Cargo previo Sala 1ª N° 18611718 y el espejo en Juzgado 3° (<strong>Cargo N° 18631803</strong>), sometemos a conocimiento móvil instantáneo QR de su Sala los 144 actuados SIREJ (estado falso «CON SENTENCIA»), los 4 autos en blanco, 7 actuados truncados «NUREJ: 10», el uso abusivo del efecto diferido (Art. 260.III CPC violando Art. 130 CPT y Art. 322 CPC), la Compulsa ordenada el 10/11/2026 y la multa retroactiva autocontradictoria de Bs. 1.000 (Auto 639), todo con audio explicativo, Drive y Colab.",
        "petitorio": "1) Tener por incorporadas las pruebas abundantes y Códigos QR en <code>apple-technology.com/10209417.html</code>; 2) Ordenar al Juzgado 3° del Trabajo la remisión en el día de la Compulsa ordenada el 10/11/2026 y de las apelaciones concedidas en efecto devolutivo (Art. 130 CPT, Art. 260.I–II y Art. 322 CPC); y 3) Dejar sin efecto la multa de Bs. 1.000 del Punto 6° del Auto 639 y aplicar en espejo el Auto de Vista Firme N° 131/2026.",
        "portal_url": "https://apple-technology.com/10209417.html",
        "qrs": [("Portal QR Carla 10209417", "https://apple-technology.com/10209417.html"), ("Consultora Apple Tech", FOLIO_MAESTRO_URL), ("Drive Carla & Cargos", DRIVE_CARLA_SARAH), ("Colab SHA-256 + SIREJ", COLAB_URL)],
        "pruebas": [
            ("C-01", "Cargo Sala 1ª N° 18631804 (41 págs.) + Cargo J3° N° 18631803 + 144 Actuados SIREJ", "Servidor SIREJ Chuquisaca (idexp 447836)", "Demuestra estado falso «CON SENTENCIA» e inexistencia en SIREJ de la inspección de 16/10/2026.", "SHA-256 76c3ad33...febea756"),
            ("C-02", "4 Autos en Blanco (26/08, 26/08, 28/10, 10/11) y 7 Actuados «NUREJ: 10»", "Escaneos HD + Auto 638 (13/11/2026)", "Prueba objetiva de Doble Cuaderno Procesal y bloqueo ilegal a segunda instancia vía efecto diferido.", "Portal 10209417.html + Audio"),
            ("C-03", "Autocontradicción Autos 638/639 (Multa Bs. 1.000) y Complementación Cargo 18563088 (19h06m)", "Art. 226.III–IV, 216 y 398 CPC", "Multa impuesta retroactivamente por un recurso concedido en el Punto 5° del mismo Auto 639; ejecutoria suspendida.", "Cargo 18563088 (17/11/2026)"),
            ("C-04", "Confesión Espontánea Actora (Cargo 18529351) + SEPREC GX5X12Y891 + AV Firme 131/2026", "Art. 157.III CPC y Art. 195 C.Com.", "La actora confiesa la persona jurídica diferenciada y su representante legal inscrito.", "Verificación móvil en 3 seg."),
        ],
        "firmas": firmas_laboral(),
    },
    # 4. CARLA -> JUZGADO 3° TRABAJO
    {
        "fname": "ENVIAR_AL_JUZGADO_3_TRABAJO__NUREJ_10209417__CARLA_LOAYZA_MEMORIAL_QR_APPLE_TECH",
        "box_top": "NUREJ: 10209417 (CAUSA 47/2026 · IDEXP 447836) · JUZGADO 3° TRABAJO · PRUEBAS ABUNDANTES Y QR",
        "cintilla": "JUZGADO 3° TRABAJO · NUREJ 10209417 (CARLA LOAYZA) · PRUEBAS ABUNDANTES QR APPLE TECHNOLOGY",
        "dest": "SEÑORA JUEZ PÚBLICO DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE — CHUQUISACA).-",
        "suma": "I. AMPLÍA Y EXHIBE PRUEBA ABUNDANTE EXPLICADA UNO POR UNO CON ACCESO MÓVIL QR EN APPLE-TECHNOLOGY.COM/10209417.HTML (DOBLE CUADERNO PROCESAL, 144 ACTUADOS SIREJ Y CARGO 18563088).<br/>II. ACREDITA CONSULTORA EXTERNA APPLE TECHNOLOGY (VASER LIPO CENTER S.R.L., EL CENTENIAL S.R.L. Y CASA RED S.R.L.), AUDIOS, DRIVE, COLAB Y CONSTATACIÓN EN VIVO EN SIREJ.<br/>III. EXIGE RESOLUCIÓN MOTIVADA DE COMPLEMENTACIÓN/ENMIENDA (18563088), REMISION DE COMPULSA Y ANULACIÓN DE MULTA BS. 1.000. OTROSÍES.-",
        "exordio": f"{EXORDIO_LAB}, dentro del proceso social seguido por <strong>Carla Valeria Loayza Reyes Ortiz</strong> (<strong>NUREJ 10209417</strong>), ante su probidad decimos y pedimos:",
        "objeto": "En complementación al Incidente de Nulidad por Doble Cuaderno con 20 pruebas ingresado bajo <strong>Cargo SIREJ-WEB N° 18631803 (01/12/2026 hrs. 23:59:07 · 42 págs.)</strong> y su paralelo en Sala Social 1ª (<strong>Cargo N° 18631804</strong>), adjuntamos acceso móvil QR directo a las pruebas explicadas una por una, audio explicativo, Drive y Colab, exigiendo pronunciamiento expreso y motivado sobre el Cargo N° 18563088 (17/11/2026, 19h06m), saneamiento del estado falso «CON SENTENCIA» y elevación inmediata de la Compulsa ordenada el 10/11/2026.",
        "petitorio": "1) Tener por incorporadas las pruebas explicadas y Códigos QR en <code>apple-technology.com/10209417.html</code>; 2) Ordenar por Secretaría constatación en vivo en SIREJ y despacho inmediato del Cargo N° 18563088 y de la Compulsa de 10/11/2026; y 3) Emitir Auto Interlocutorio motivado dejando sin efecto la multa de Bs. 1.000 (suspensión legal Art. 226.IV y 398 CPC) y reconociendo la personería exclusiva de VASER LIPO CENTER S.R.L.",
        "portal_url": "https://apple-technology.com/10209417.html",
        "qrs": [("Portal QR Carla 10209417", "https://apple-technology.com/10209417.html"), ("Consultora Apple Tech", FOLIO_MAESTRO_URL), ("Drive Carla & Cargos", DRIVE_CARLA_SARAH), ("Colab SHA-256 + SIREJ", COLAB_URL)],
        "pruebas": [
            ("C-01", "Cargo J3° N° 18631803 (42 págs.) y Paralelo Sala 1ª N° 18631804", "SIREJ-WEB 01–02/12/2026", "Ingreso íntegro de Incidente + 20 pruebas SHA-256 sin hojas en blanco.", "SHA-256 0f8b0017...a70f2272"),
            ("C-02", "Cargo N° 18563088 (17/11/2026 10:00:18 · 19h06m tras notificación 16/11 14:54)", "Art. 226.III–IV CPC · 12 págs.", "Explica/enmienda Auto 638 («NUREJ: 10») y Auto 639 (corte palabra «no» y duplicación Punto 5°) y suspende multa.", "Cargo sellado + 20 láminas"),
            ("C-03", "Autos 638 y 639 Posfechados (Grabados 12/11 · Fechados 13/11) + 4 Autos en Blanco", "SIREJ 144 actuados vs. Papel", "Demuestra Doble Cuaderno Procesal y autocontradicción flagrante del Punto 6° del Auto 639.", "Portal 10209417.html + Audio"),
            ("C-04", "Confesión Espontánea Cargo 18529351 + SEPREC GX5X12Y891 + SINPLU F37moRvsfJC2", "Art. 157.III CPC y Art. 195 C.Com.", "Ratifica exclusividad societaria de VASER LIPO CENTER S.R.L. y AV Firme 131/2026.", "Verificación móvil en 3 seg."),
        ],
        "firmas": firmas_laboral(),
    },
    # 5. PEDRO -> SALA SOCIAL 1ª
    {
        "fname": "ENVIAR_A_LA_SALA_SOCIAL_1RA__NUREJ_10172236__PEDRO_CHAVEZ_MEMORIAL_QR_APPLE_TECH_Y_AUTO674",
        "box_top": "NUREJ LEGÍTIMO: 10172236 (CAUSA 83/2024 · IDEXP 395860) · SALA SOCIAL 1ª · VOCAL RELATOR DR. ERICK R. MIRANDA FLORES",
        "cintilla": "SALA SOCIAL 1ª · NUREJ 10172236 (PEDRO CHÁVEZ) · AUTO 674, ALERTA ANTIMUTILACIÓN Y QR APPLE TECH",
        "dest": "SEÑOR PRESIDENTE Y SEÑORES VOCALES DE LA SALA SOCIAL, ADMINISTRATIVA, CONTENCIOSA Y CONTENCIOSA ADMINISTRATIVA PRIMERA DEL T.D.J. DE CHUQUISACA (VOCAL RELATOR SORTEADO: DR. ERICK RODRIGO MIRANDA FLORES).-",
        "suma": "I. APERSONAMIENTO Y AMPLIACIÓN DE PRUEBA ABUNDANTE EXPLICADA UNO POR UNO CON ACCESO MÓVIL QR EN APPLE-TECHNOLOGY.COM/10172236.HTML (AUTO INTERLOCUTORIO N° 674 DE 30/11/2026, ALERTA ROJA ANTIMUTILACIÓN Y DOBLE CARRIL SIREJ).<br/>II. ACREDITA CONSULTORA EXTERNA APPLE TECHNOLOGY (VASER LIPO CENTER S.R.L., EL CENTENIAL S.R.L. Y CASA RED S.R.L.), AUDIOS, DRIVE, COLAB Y CONSTATACIÓN EN VIVO EN SIREJ.<br/>III. DEPOSITA ESPEJO DE LAS 3 FRANJAS RECORTADAS EN EL PUNTO 7° DEL AUTO 674 Y BLINDA CONFESIONES FAVORABLES (PUNTOS 2° Y 3°). OTROSÍES.-",
        "exordio": f"{EXORDIO_LAB}, dentro del proceso social seguido por <strong>Pedro Luis Chávez Romero</strong> (<strong>NUREJ 10172236</strong>, con exclusión absoluta del código clonado <strong>10172230</strong> y reserva expresa de vicios sobrevinientes de la Pág. 3 del AV N° 210/2026), ante su Sala decimos y pedimos:",
        "objeto": "Habiéndose concedido nueva apelación alternativa en el <strong>Punto Séptimo del Auto Interlocutorio N° 674 de 30/11/2026</strong> (cargado en SIREJ el <code>01/12/2026 hrs. 10:00:15</code>, <code>idseg=18626473/18615201</code>) y registrado nuestros envíos bajo Cargos <code>18626468–72</code> y <code>18628220–22</code>, elevamos a conocimiento móvil inmediato QR de la Sala el Dossier Espejo Antimutilación de las <strong>3 franjas esenciales recortadas al cortar el Testimonio en fs. 656</strong> (Auto apelado N° 636 de 13/11/2026, Título de Reconocimiento de Deuda con huella dactilar de fs. 396–397 por Bs. 46.567,00 omitido en el salto 299→568, y Auto s/n de apremio de 16/10/2026 + Recurso Cargo OGP 18570550), más el salto de 602 números (Auto 636 vs. Auto 34 el mismo 13/11/2026).",
        "petitorio": "1) Tener por apersonada a la parte recurrente bajo prevención del Vocal Relator Dr. Erick Rodrigo Miranda Flores y por incorporados los Códigos QR en <code>apple-technology.com/10172236.html</code> (<code>0172236.html</code>); 2) Disponer el control antimutilación del Testimonio de Alzada del Auto N° 674 exigiendo la inclusión íntegra del Auto apelado N° 636 y de fs. 396–397; y 3) Mantener firmes las confesiones favorables de los Puntos 2° y 3° del Auto 674 y revocar las actuaciones nulas con aplicación del AV Firme 131/2026.",
        "portal_url": "https://apple-technology.com/10172236.html",
        "qrs": [("Portal QR Pedro 10172236", "https://apple-technology.com/10172236.html"), ("Consultora Apple Tech", FOLIO_MAESTRO_URL), ("Bóveda Drive Hub", DRIVE_HUB), ("Colab SHA-256 + SIREJ", COLAB_URL)],
        "pruebas": [
            ("P-01", "Auto Interlocutorio N° 674 (30/11/2026 · Cargado 01/12 10:00:15 · idseg 18615201/18626473)", "6 págs. SIREJ · Concesión Punto 7°", "Concede apelación pero recorta 3 franjas al cortar en fs. 656, omite firmas/asiento en pág. 6 y contiene confesiones favorables en Puntos 2° y 3°.", "Portal 10172236.html + Vault"),
            ("P-02", "Auto Apelado N° 636 (13/11/2026 · idseg 18553138) vs. Auto N° 34 del Mismo Día", "Salto imposible de 602 números", "El propio Auto apelado quedó insólitamente excluido del testimonio; acredita fractura del Libro de Tomas de Razón.", "Autos 636 y 34 en Apple Tech"),
            ("P-03", "Título Ejecutivo de Reconocimiento de Deuda fs. 396–397 (10/07/2024 · Bs. 46.567,00)", "Firma y huella dactilar del actor", "Omitido en el recorte/salto de fojas 299→568 del Auto 674; prueba sustancial para compensación y liquidación.", "Lámina HD zoom + Audio AVA"),
            ("P-04", "Constancia SIREJ Congelada (195 Actuados · 0172236.html) + Recurso Cargo 18570550 + SEPREC QR", "SHA-256 c5e7aeac... + GX5X12Y891", "Acredita doble carril Sala/Juzgado, exclusión de clonado 10172230 y separación societaria Art. 195 C.Com.", "Verificación móvil en 3 seg."),
        ],
        "firmas": firmas_laboral(),
    },
    # 6. PEDRO -> JUZGADO 3° TRABAJO (COMPLEMENTACIÓN, ENMIENDA, RECTIFICACIÓN HOJAS AUTO 674 + PAGO/PROVISIÓN RECAUDOS ART. 259.2 CPC + QR PRUEBAS)
    {
        "fname": "ENVIAR_AL_JUZGADO_3_TRABAJO__NUREJ_10172236__PEDRO_CHAVEZ_COMPLEMENTACION_ENMIENDA_RECTIFICACION_AUTO674_RECAUDOS_Y_QR",
        "box_top": "NUREJ LEGÍTIMO: 10172236 (CAUSA 83/2024) · PLAZO FATAL 24H (ART. 226.III CPC) Y 48H RECAUDOS (ART. 259.2 CPC) · AUTO N° 674",
        "cintilla": "JUZGADO 3° TRABAJO · NUREJ 10172236 (PEDRO CHÁVEZ) · COMPLEMENTACIÓN/ENMIENDA AUTO 674 + RECAUDOS + QR",
        "dest": "SEÑORA JUEZ PÚBLICO DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE — CHUQUISACA).-",
        "suma": "I. DENTRO DEL PLAZO FATAL DE 24 HORAS (ART. 226.III–IV CPC, SIN NUEVA REPOSICIÓN CONFORME AL ART. 254.IV CPC) SOLICITA EXPLICACIÓN, COMPLEMENTACIÓN, ENMIENDA Y RECTIFICACIÓN DE FOJAS RECORTADAS EN EL PUNTO SÉPTIMO DEL AUTO INTERLOCUTORIO N° 674 (INTEGRACIÓN DE AUTO APELADO N° 636, DEUDA FS. 396–397, AUTO APREMIO 16/10 Y RECURSO CARGO 18570550; SUBSANACIÓN DE FIRMAS/ASIENTO PÁG. 6 Y VOCABLO «ESCRITURA» PÁG. 5).<br/>II. CUMPLE EN PLAZO FATAL DE 48 HORAS CON PROVISIÓN Y PAGO DE RECAUDOS DE LEY PARA TESTIMONIO DE ALZADA (ART. 259 NUM. 2 CPC) Y EXIGE REMISIÓN EN 24 HORAS (ART. 263.I CPC).<br/>III. INCORPORA PRUEBAS ABUNDANTES CON CÓDIGOS QR EN APPLE-TECHNOLOGY.COM/10172236.HTML (CONSULTORA EXTERNA APPLE TECHNOLOGY), AUDIOS, DRIVE, COLAB Y BLINDAJE DE PUNTOS 2° Y 3°. OTROSÍES.-",
        "exordio": f"{EXORDIO_LAB}, dentro del proceso social seguido por <strong>Pedro Luis Chávez Romero</strong> (<strong>NUREJ 10172236</strong>, excluyendo estrictamente el clonado <strong>10172230</strong>), ante su probidad con respeto decimos y pedimos:",
        "objeto": "Habiéndose cargado en SIREJ el <strong>01/12/2026 a hrs. 10:00:15</strong> el <strong>Auto Interlocutorio N° 674 de 30/11/2026</strong> (<code>idseg=18626473/18615201</code>) que en su <strong>Punto Séptimo</strong> concede nuestra apelación alternativa, formulamos <strong>SIN interponer nueva reposición (Art. 254.IV CPC)</strong>: <strong>(A) EXPLICACIÓN, COMPLEMENTACIÓN, ENMIENDA Y RECTIFICACIÓN (Art. 226.III–IV CPC)</strong> por el recorte arbitrario de fojas que corta el Testimonio en <code>fs. 656</code> y excluye el propio <strong>Auto apelado N° 636 de 13/11/2026</strong>, el <strong>Título Ejecutivo de Reconocimiento de Deuda con huella dactilar de fs. 396–397</strong> (salto 299→568), el <strong>Auto s/n de apremio de 16/10/2026</strong> y el <strong>Recurso íntegro de 18/11/2026 (Cargo OGP 18570550)</strong>, así como la omisión de firmas/asiento en pág. 6 y el error material «Escritura» en pág. 5; <strong>(B) PROVISIÓN Y PAGO EXPRESO DE RECAUDOS DE LEY (Art. 259 num. 2 CPC)</strong> poniendo a disposición de Secretaría la totalidad de timbres/valores y copias del Testimonio íntegro para impedir cualquier declaración ilegal de deserción o ejecutoria; y <strong>(C) INCORPORACIÓN DE PRUEBAS ABUNDANTES CON ACCESO MÓVIL QR</strong> en <code>apple-technology.com/10172236.html</code>.",
        "petitorio": "1) Complementar, enmendar y rectificar el Punto Séptimo del Auto N° 674 ordenando la inclusión obligatoria e íntegra en el Testimonio de Alzada del Auto apelado N° 636 (13/11/2026), fs. 396–397 (Deuda con huella), Auto de apremio de 16/10/2026, Recurso íntegro Cargo 18570550, actuaciones posteriores y subsanación material de págs. 5 y 6, manteniendo incólumes las declaraciones favorables de los Puntos 2° y 3°; 2) Tener por oportunamente provistos y pagados los recaudos de ley dentro de las 48 horas del Art. 259 num. 2 CPC (conminando a Secretaría a liquidar cualquier remanente arancelario en el acto y remitir el Testimonio en 24 horas bajo Art. 263.I CPC); y 3) Tener por incorporadas las pruebas explicadas, audio, Drive, Colab y Códigos QR en <code>apple-technology.com/10172236.html</code>.",
        "portal_url": "https://apple-technology.com/10172236.html",
        "qrs": [("Portal QR Pedro 10172236", "https://apple-technology.com/10172236.html"), ("Consultora Apple Tech", FOLIO_MAESTRO_URL), ("Bóveda Drive Hub", DRIVE_HUB), ("Colab SHA-256 + SIREJ", COLAB_URL)],
        "pruebas": [
            ("P-01", "Auto Interlocutorio N° 674 (30/11/2026 · Cargado 01/12/2026 10:00:15)", "Art. 226.III–IV CPC · 24 horas", "Acredita recorte de 3 franjas esenciales al cortar en fs. 656, error «Escritura» (pág. 5) y falta de firmas/asiento (pág. 6).", "idseg 18615201 / 18626473"),
            ("P-02", "Integración Forzosa: Auto Apelado N° 636 (13/11/2026) + Deuda fs. 396–397 + Apremio 16/10 + Cargo 18570550", "Piezas sin las cuales la Sala no puede resolver", "Su exclusión mutilaría el derecho a recurrir (Art. 180.II CPE); se depositan también vía QR y Dossier Espejo.", "Tomos I y II en 10172236.html"),
            ("P-03", "Provisión y Pago de Recaudos de Ley (Art. 259 num. 2 CPC · 48 horas)", "Constancia de recaudos y copias completas", "Bloquea cualquier caducidad o deserción y activa el plazo fatal de 24 horas para remisión a Sala (Art. 263.I CPC).", "Cargos 18628220–22 + Ventanilla"),
            ("P-04", "Auditoría SIREJ 195 Actuados (0172236.html) + Auto 636 vs. Auto 34 + SEPREC GX5X12Y891", "Consultora Apple Technology + Audio AVA", "Verificable desde cualquier celular en 3 seg. y constatable en vivo en sirej.organojudicial.gob.bo.", "SHA-256 c5e7aeac..."),
        ],
        "firmas": firmas_laboral(),
    },
    # 7. BANCO GANADERO -> JUZGADO 7° CIVIL (10147359)
    {
        "fname": "ENVIAR_AL_JUZGADO_7_CIVIL__NUREJ_10147359__BANCO_GANADERO_MEMORIAL_SEPREC_INFORME_LINEA_TIEMPO_QR",
        "box_top": "NUREJ: 10147359 (EXP. 90/2023 · IDEXP 357571) · JUZGADO 7° CIVIL · SEPREC 1199780/2026, INFORME Y LÍNEA DE TIEMPO QR",
        "cintilla": "JUZGADO 7° CIVIL · NUREJ 10147359 (BANCO GANADERO) · SEPREC 9W29XVMAN6, INFORME Y LÍNEA DE TIEMPO QR",
        "dest": "SEÑORA JUEZ PÚBLICO CIVIL Y COMERCIAL N° 7 DE LA CAPITAL (SUCRE — CHUQUISACA).-",
        "suma": "I. AMPLÍA INCIDENTE DE NULIDAD POR CUADERNO PARALELO CON PRUEBA ABUNDANTE EXPLICADA UNO POR UNO: CERTIFICADO ESPECÍFICO SEPREC N° 1199780/2026 (QR 9W29XVMAN6), INFORME TÉCNICO APPLE TECHNOLOGY Y LÍNEA DE TIEMPO SIREJ VS. PAPEL.<br/>II. ACREDITA CONSULTORA EXTERNA APPLE TECHNOLOGY (VASER LIPO CENTER S.R.L., EL CENTENIAL S.R.L. Y CASA RED S.R.L.), ACCESO MÓVIL QR EN APPLE-TECHNOLOGY.COM/10147359.HTML, AUDIO, DRIVE, COLAB Y CONSTATACIÓN EN VIVO EN SIREJ.<br/>III. EXIGE SANEAMIENTO DE 17 RECURSOS OCULTADOS, SUSPENSIÓN POR ART. 226.IV CPC Y PREJUDICIALIDAD PENAL (CUD 101102012600430). OTROSÍES.-",
        "exordio": f"{EXORDIO_CIV}, dentro del proceso ejecutivo/coactivo seguido por <strong>Banco Ganadero S.A.</strong> (<strong>NUREJ 10147359</strong> · Exp. 90/2023 · Bajo Tucsupaya Lote A-4), ante su probidad decimos y pedimos:",
        "objeto": "Complementamos la prueba documental, informática, auditiva y audiovisual de la nulidad absoluta por Cuaderno Paralelo (12 divergencias SIREJ vs. papel y 17 escritos/recursos retenidos fuera de ACTUADOS), destacando en primer término el <strong>Certificado Específico SEPREC N° 1199780/2026 (50 págs. · QR estatal <code>9W29XVMAN6</code>)</strong> —que prueba la revocatoria del Poder N° 365/2020 el 20/05/2025 (11 meses antes del remate), 722 días continuos de matrícula caduca y exigencia de firma conjunta «Y»—, el <strong>Informe Técnico Forense de Apple Technology</strong> y la <strong>Línea de Tiempo completa SIREJ vs. Cuaderno de Papel</strong> accesibles desde cualquier celular vía QR en <code>apple-technology.com/10147359.html</code>.",
        "petitorio": "1) Tener por incorporados el Certificado SEPREC N° 1199780/2026, el Informe Técnico Apple Technology, la Línea de Tiempo SIREJ y los Códigos QR; 2) Disponer constatación directa en SIREJ y volcado inmediato de los 17 escritos ocultados (6 cargos físicos 18533324–18563152 y 10 SIREJ-WEB idactuado -1101); y 3) Emitir Auto Interlocutorio motivado declarando nulidad por impersonería y cuaderno paralelo, suspendiendo toda medida de desapoderamiento por prejudicialidad penal (Art. 400.II CPC · CUD 101102012600430) y tutela de niñez y adulto mayor.",
        "portal_url": "https://apple-technology.com/10147359.html",
        "qrs": [("Portal QR Ganadero 10147359", "https://apple-technology.com/10147359.html"), ("SEPREC QR 9W29XVMAN6", SEPREC_URL), ("Consultora Apple Tech", FOLIO_MAESTRO_URL), ("Colab SHA-256 + SIREJ", COLAB_URL)],
        "pruebas": [
            ("G-01", "Certificado Específico SEPREC N° 1199780/2026 (50 págs. · QR 9W29XVMAN6)", "Pág. 40 revocatoria Poder 365/2020 (20/05/2025) · Pág. 49 722 días caduca · Págs. 23/36 firma «Y»", "Destruye de raíz la personería de los ex-apoderados del Banco 11 meses antes del remate de 13/04/2026.", "Cargo 18533324 + QR SEPREC"),
            ("G-02", "Informe Técnico Apple Technology (AT-MX-SOP-2026-1126) y Línea de Tiempo SIREJ vs. Papel", "12 divergencias + 17 recursos ocultados vs. 25 seg. memorial 18610753", "Acredita trato asimétrico y ruptura de unicidad registral verificable en vivo en sirej.organojudicial.gob.bo.", "Portal 10147359.html + Audio"),
            ("G-03", "Complementación Cargo 18547083 (13/11/2026) + Recaudos 18557439 + Queja Retención >144h", "Arts. 226.IV, 259.2 y 263.I CPC", "Suspensión legal de plazos sobre Auto 1126/26 (hora en blanco) y retención ilegal de testimonio en >1.500 hojas sueltas.", "6 cargos físicos + 10 SIREJ-WEB"),
            ("G-04", "Reporte CIC ASFI 1476065720 + Operación VIS 10025 (4%) + CUD 101102012600430 + DNA 4301 / Adulto Mayor", "Arts. 67–71 CPE, Ley 393, Ley 548, Ley 369 y Art. 400.II CPC", "Saldo inalterado Bs. 450.223,53 tras adjudicación de Bs. 994.028,31 y protección constitucional reforzada.", "Verificación móvil en 3 seg."),
        ],
        "firmas": firmas_civil(),
    },
    # 8. BANCO GANADERO -> SALA CIVIL SEGUNDA (10147359)
    {
        "fname": "ENVIAR_A_LA_SALA_CIVIL_2DA__NUREJ_10147359__BANCO_GANADERO_MEMORIAL_SEPREC_INFORME_LINEA_TIEMPO_QR",
        "box_top": "NUREJ: 10147359 · REG. SALA CIVIL 2ª FS. 3346–3352 (VOCAL RELATORA DRA. SANDRA MEDRANO BAUTISTA) · SEPREC, INFORME Y LÍNEA DE TIEMPO QR",
        "cintilla": "SALA CIVIL 2ª · NUREJ 10147359 (BANCO GANADERO) · SEPREC 9W29XVMAN6, INFORME Y LÍNEA DE TIEMPO QR",
        "dest": "SEÑORES VOCALES DE LA SALA CIVIL, COMERCIAL Y SOCIAL SEGUNDA DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA (REG. SALA FS. 3346–3352).-",
        "suma": "I. DEPOSITA Y AMPLÍA PRUEBA ABUNDANTE EXPLICADA UNO POR UNO CON ACCESO MÓVIL QR EN APPLE-TECHNOLOGY.COM/10147359.HTML: SEPREC N° 1199780/2026 (QR 9W29XVMAN6), INFORME TÉCNICO APPLE TECHNOLOGY Y LÍNEA DE TIEMPO SIREJ VS. PAPEL.<br/>II. SANEAMIENTO DE RADICATORIA DE 25/11/2026 (AUTO INEXISTENTE N° 1133/2026) Y QUEJA DIRECTA POR RETENCIÓN DE 17 RECURSOS Y TESTIMONIO (ARTS. 263.I Y 281.II CPC).<br/>III. ACREDITA CONSULTORA EXTERNA APPLE TECHNOLOGY (VASER LIPO CENTER S.R.L., EL CENTENIAL S.R.L. Y CASA RED S.R.L.), AUDIOS, DRIVE, COLAB Y CONSTATACIÓN EN VIVO EN SIREJ. OTROSÍES.-",
        "exordio": f"{EXORDIO_CIV}, dentro del recurso de alzada y prevención registrada a <strong>Reg. Sala fs. 3346–3352</strong> del proceso seguido por <strong>Banco Ganadero S.A.</strong> (<strong>NUREJ 10147359</strong>), ante su Sala decimos y pedimos:",
        "objeto": "En resguardo de la verdad material y ante la <strong>Radicatoria de 25/11/2026</strong> (que cita un inexistente «Auto N° 1133/2026 de 03/11 fs. 50 vta.» con JUZGADO y NUREJ en blanco) y el ocultamiento de <strong>17 recursos/escritos</strong> (incluyendo 5 envíos SIREJ-WEB a Sala 2ª retenidos con <code>idactuado=-1101</code> y el Cargo físico autógrafo <code>18615912</code> de 27/11/2026), entregamos a los Sres. Vocales acceso móvil QR en 3 segundos al <strong>Certificado Específico SEPREC N° 1199780/2026 (QR 9W29XVMAN6)</strong>, <strong>Informe Técnico Apple Technology</strong> y <strong>Línea de Tiempo SIREJ vs. Papel</strong> en <code>apple-technology.com/10147359.html</code>.",
        "petitorio": "1) Tener por incorporados el Certificado SEPREC N° 1199780/2026, el Informe Técnico, la Línea de Tiempo y los Códigos QR; 2) Sanear la Radicatoria de 25/11/2026 y ordenar bajo Arts. 263.I y 281.II CPC la elevación íntegra e inmediata de los 17 recursos y fojas cercenadas del Juzgado 7° Civil; y 3) Declarar la nulidad de obrados por impersonería registral (Poder 365/2020 revocado el 20/05/2025) y fractura del debido proceso.",
        "portal_url": "https://apple-technology.com/10147359.html",
        "qrs": [("Portal QR Ganadero 10147359", "https://apple-technology.com/10147359.html"), ("SEPREC QR 9W29XVMAN6", SEPREC_URL), ("Consultora Apple Tech", FOLIO_MAESTRO_URL), ("Colab SHA-256 + SIREJ", COLAB_URL)],
        "pruebas": [
            ("G-01", "Certificado SEPREC N° 1199780/2026 (50 págs. · QR 9W29XVMAN6)", "Revocatoria Poder 365/2020 el 20/05/2025 + 722 días caduca + firma «Y»", "Prueba estatal irrefutable que invalida la actuación del Banco en alzada y remate.", "Validación QR 3 seg."),
            ("G-02", "Radicatoria de 25/11/2026 (Auto inexistente 1133/2026) y 17 Escritos Ocultados", "5 SIREJ-WEB Sala 2ª (18608457..18615281) + Cargo autógrafo 18615912", "Contrasta con el pase exprés en 25 segundos del memorial 18610753 de ex-apoderados sin mandato.", "Portal 10147359.html + Audio"),
            ("G-03", "Informe Técnico Apple Technology y Línea de Tiempo SIREJ vs. Papel", "Consultora Externa Folio AT-MX-SOP-2026-1126", "Demuestra 12 divergencias verificables directamente en sirej.organojudicial.gob.bo.", "Drive + Colab SHA-256"),
            ("G-04", "Sujetos Invisibilizados (Yoselin Rosales + 2 niñas DNA 4301; Sra. Lucía Vargas 80 años Asiento B-2)", "Arts. 67–71 CPE y Art. 427.II–IV CPC", "Exige control de legalidad de oficio bajo Art. 17.I Ley N° 025.", "20 láminas HD SHA-256"),
        ],
        "firmas": firmas_civil(),
    },
    # 9. BANCO GANADERO -> JUZGADO 14° CIVIL (10151264)
    {
        "fname": "ENVIAR_AL_JUZGADO_14_CIVIL__NUREJ_10151264__BANCO_GANADERO_MEMORIAL_SEPREC_INFORME_LINEA_TIEMPO_QR",
        "box_top": "NUREJ: 10151264 · JUZGADO 14° CIVIL (UNIDAD 18266014) · CARGO SIREJ-WEB N° 18631800 · SEPREC, INFORME Y LÍNEA DE TIEMPO QR",
        "cintilla": "JUZGADO 14° CIVIL · NUREJ 10151264 (BANCO GANADERO) · SEPREC 9W29XVMAN6, CARGO 18631800 E INFORME QR",
        "dest": "SEÑORA JUEZ PÚBLICO CIVIL Y COMERCIAL N° 14 DE LA CAPITAL (SUCRE — CHUQUISACA).-",
        "suma": "I. COMPLEMENTA INCIDENTE TRIPLE DE NULIDAD (CARGO SIREJ-WEB N° 18631800 · 39 PÁGS.) CON ACCESO MÓVIL QR EN APPLE-TECHNOLOGY.COM/10151264.HTML: CERTIFICADO SEPREC N° 1199780/2026 (QR 9W29XVMAN6), INFORME TÉCNICO APPLE TECHNOLOGY Y LÍNEA DE TIEMPO.<br/>II. ACREDITA CONSULTORA EXTERNA APPLE TECHNOLOGY (VASER LIPO CENTER S.R.L., EL CENTENIAL S.R.L. Y CASA RED S.R.L.), AUDIO EXPLICATIVO, DRIVE, COLAB Y CONSTATACIÓN EN VIVO EN SIREJ.<br/>III. EXIGE AUTO INTERLOCUTORIO MOTIVADO, NULIDAD POR PODER REVOCADO Y BLOQUEO DE OFICIO DE REMANENTES. OTROSÍES.-",
        "exordio": f"{EXORDIO_CIV}, dentro del proceso ejecutivo seguido por <strong>Banco Ganadero S.A.</strong> (<strong>NUREJ 10151264</strong>), ante su probidad decimos y pedimos:",
        "objeto": "Habiéndose recepcionado en plataforma oficial el <strong>Cargo SIREJ-WEB N° 18631800 (01/12/2026 hrs. 23:21:08 · 39 págs.: Incidente Triple + 19 Pruebas SHA-256)</strong>, acompañamos el acceso móvil universal por Códigos QR en <code>apple-technology.com/10151264.html</code> al <strong>Certificado Específico SEPREC N° 1199780/2026 (QR 9W29XVMAN6)</strong>, <strong>Informe Técnico Apple Technology</strong>, <strong>Línea de Tiempo</strong>, <strong>Audio explicativo</strong>, <strong>Google Drive</strong> y <strong>Cuaderno Colab</strong>, acreditando la revocatoria del Poder 365/2020, falsa hipoteca/seguros bajo Ley N° 393, espejo BISA y prueba de fuerza mayor/San Roque.",
        "petitorio": "1) Tener por incorporados el Certificado SEPREC N° 1199780/2026, el Informe Técnico Apple Technology, la Línea de Tiempo y los Códigos QR; 2) Ordenar constatación directa en SIREJ y despacho inmediato del Cargo N° 18631800; y 3) Emitir Auto Interlocutorio motivado declarando nulidad absoluta por falta de personería y vulneración de la Ley N° 393.",
        "portal_url": "https://apple-technology.com/10151264.html",
        "qrs": [("Portal QR Ganadero 10151264", "https://apple-technology.com/10151264.html"), ("SEPREC QR 9W29XVMAN6", SEPREC_URL), ("Drive Cargo 18631800", DRIVE_GANADERO_J14), ("Colab SHA-256 + SIREJ", COLAB_URL)],
        "pruebas": [
            ("T-01", "Cargo Oficial SIREJ-WEB N° 18631800 (01/12/2026 23:21:08 · 39 págs.)", "Juzgado 14° Civil (Unidad 18266014)", "Recepción íntegra del Incidente Triple de Nulidad (18 págs.) + 19 Pruebas (21 págs.).", "Drive 1sasT3cf... + Comprobante"),
            ("T-02", "Certificado Específico SEPREC N° 1199780/2026 (50 págs. · QR 9W29XVMAN6)", "Revocatoria Poder 365/2020 y 722 días matrícula caduca", "Prueba estatal de impersonería sobreviniente en ambos procesos del Banco Ganadero.", "Validación QR 3 seg."),
            ("T-03", "Auditoría Ley N° 393 (Falsa Hipoteca, Seguros, Espejo BISA) y Prueba San Roque", "Informe Apple Technology + Audio AVA", "Acredita indefensión material y conexidad directa con NUREJ 10147359.", "Portal 10151264.html + Colab"),
        ],
        "firmas": firmas_civil(),
    },
    # 10. BANCO BISA -> JUZGADO 14° CIVIL (10137920)
    {
        "fname": "ENVIAR_AL_JUZGADO_14_CIVIL__NUREJ_10137920__BANCO_BISA_MEMORIAL_SEPREC_INFORME_LINEA_TIEMPO_QR",
        "box_top": "NUREJ: 10137920 (IDEXP 343201) · JUZGADO 14° CIVIL · SEPREC 1199706/2026 (QR 6MN94L5MM5), AUTO 1261 Y LÍNEA DE TIEMPO 329 ACTUADOS",
        "cintilla": "JUZGADO 14° CIVIL · NUREJ 10137920 (BANCO BISA) · SEPREC 6MN94L5MM5, INFORME Y LÍNEA DE TIEMPO QR",
        "dest": "SEÑORA JUEZ PÚBLICO CIVIL Y COMERCIAL N° 14 DE LA CAPITAL (SUCRE — CHUQUISACA).-",
        "suma": "I. PRESENTA PRUEBA ABUNDANTE EXPLICADA UNO POR UNO CON ACCESO MÓVIL QR EN APPLE-TECHNOLOGY.COM/10137920.HTML: CERTIFICADO ESPECÍFICO SEPREC N° 1199706/2026 (QR 6MN94L5MM5), INFORME TÉCNICO APPLE TECHNOLOGY Y LÍNEA DE TIEMPO DE 329 ACTUADOS SIREJ.<br/>II. HABIÉNDOSE DEVUELTO EL EXPEDIENTE DE SALA CIVIL 2ª EL 01/12/2026 (HRS. 12:19:40 · IDSEG 18628127), EXIGE EJECUCIÓN INMEDIATA DEL DECRETO DE 13/10/2026 Y AUTO SIMPLE N° 1261 (FS. 539, PUNTOS 2, 3 Y 4) Y ATRACCIÓN POR PREVENCIÓN DEL GEMELO 10137921.<br/>III. ACREDITA CONSULTORA EXTERNA APPLE TECHNOLOGY (VASER LIPO CENTER S.R.L., EL CENTENIAL S.R.L. Y CASA RED S.R.L.), AUDIOS, DRIVE, COLAB Y CONSTATACIÓN EN VIVO EN SIREJ. OTROSÍES.-",
        "exordio": f"{EXORDIO_CIV}, dentro del proceso ejecutivo seguido por <strong>Banco BISA S.A.</strong> (<strong>NUREJ 10137920</strong> · idexpediente 343201, proceso con prevención jurisdiccional del 26/01/2023 hrs. 15:17:18), ante su probidad decimos y pedimos:",
        "objeto": "Habiéndose recibido en su juzgado el <strong>01/12/2026 a hrs. 12:19:40</strong> (<code>idseg=18628127</code>, usuaria <code>VVA00</code>) el expediente devuelto de Sala Civil Segunda y pasado a Secretaría a hrs. 15:38, acompañamos mediante acceso móvil QR en <code>apple-technology.com/10137920.html</code> la <strong>Línea de Tiempo verificada de los 329 actuados oficiales SIREJ</strong>, el <strong>Certificado Específico SEPREC N° 1199706/2026 (QR <code>6MN94L5MM5</code> · Matrícula <code>1020149020</code>)</strong> que acredita baja registral y acefalía de representación inscrita de Banco BISA S.A. en Sucre, el <strong>Informe Técnico Apple Technology</strong>, la prueba cruzada del proceso gemelo <strong>NUREJ 10137921</strong> (Juzgado 11° Civil) y <strong>dos audios explicativos</strong>.",
        "petitorio": "1) Tener por incorporados el Certificado SEPREC N° 1199706/2026, el Informe Técnico Apple Technology, la Línea de Tiempo de 329 actuados y los Códigos QR; 2) Ejecutar de inmediato las órdenes firmes del Decreto de 13/10/2026 y Auto Simple N° 1261 de 28/10/2026 (fs. 539, Puntos 2, 3 y 4) y disponer la atracción por prevención del NUREJ 10137921 (15:17:18 vs. 15:22:28); y 3) Emitir Auto Interlocutorio motivado sobre la acefalía registral de Banco BISA S.A. en Sucre.",
        "portal_url": "https://apple-technology.com/10137920.html",
        "qrs": [("Portal QR BISA 10137920", "https://apple-technology.com/10137920.html"), ("SEPREC QR 6MN94L5MM5", SEPREC_URL), ("Consultora Apple Tech", FOLIO_MAESTRO_URL), ("Colab SHA-256 + SIREJ", COLAB_URL)],
        "pruebas": [
            ("B-01", "Certificado Específico SEPREC N° 1199706/2026 (QR 6MN94L5MM5 · Matrícula 1020149020)", "Fe Pública Estatal SEPREC", "Acredita baja registral y acefalía de representación inscrita de Banco BISA S.A. en Sucre con revocatoria automática.", "Validación móvil 3 seg."),
            ("B-02", "Línea de Tiempo Oficial SIREJ (329 Actuados · 10137920_completo_vivo.json)", "Prevención 26/01/2023 15:17:18 · Devolución 01/12/2026 12:19:40", "Demuestra prioridad temporal exacta frente al J11° (15:22:28) y habilita ejecución inmediata del Auto 1261.", "Portal 10137920.html + Colab"),
            ("B-03", "Decreto de 13/10/2026 y Auto Simple N° 1261 de 28/10/2026 (fs. 539, Puntos 2, 3 y 4)", "Órdenes Firmes de Liquidación", "Impone cumplimiento inmediato sin dilación ni doble ejecución paralela.", "Prueba cruzada J14°/J11°"),
            ("B-04", "Informe Técnico Apple Technology + Audios Explicativos (10137920 y 10137921) + Denuncias ASFI/Fiscalía", "Ley N° 393 · Folio AT-MX-SOP-2026-1126", "Accesible desde cualquier teléfono celular con constatación directa en sirej.organojudicial.gob.bo.", "Audios MP3 + Drive Hub"),
        ],
        "firmas": firmas_civil(),
    },
    # 11. BANCO BISA -> JUZGADO 11° CIVIL (10137921)
    {
        "fname": "ENVIAR_AL_JUZGADO_11_CIVIL__NUREJ_10137921__BANCO_BISA_MEMORIAL_SEPREC_INFORME_LINEA_TIEMPO_QR",
        "box_top": "NUREJ: 10137921 (IDEXP 343203) · JUZGADO 11° CIVIL · SEPREC 1199706/2026 (QR 6MN94L5MM5), CONTRATO MUTILADO 50% Y PREVENCIÓN J14°",
        "cintilla": "JUZGADO 11° CIVIL · NUREJ 10137921 (BANCO BISA) · SEPREC 6MN94L5MM5, INFORME Y LÍNEA DE TIEMPO QR",
        "dest": "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 11 DE LA CAPITAL (SUCRE — CHUQUISACA).-",
        "suma": "I. RATIFICA Y AMPLÍA INCIDENTE DE NULIDAD ABSOLUTA SOBREVINIENTE CON PRUEBA ABUNDANTE EXPLICADA UNO POR UNO Y ACCESO MÓVIL QR EN APPLE-TECHNOLOGY.COM/10137921.HTML: SEPREC N° 1199706/2026 (QR 6MN94L5MM5), CONTRATO MUTILADO AL 50%, INFORME APPLE TECHNOLOGY Y LÍNEA DE TIEMPO SIREJ.<br/>II. EXIGE DECLINATORIA Y ACUMULACIÓN POR PREVENCIÓN AL JUZGADO 14° CIVIL (NUREJ 10137920 · 15:17:18 VS. 15:22:28 DEL 26/01/2023).<br/>III. ACREDITA CONSULTORA EXTERNA APPLE TECHNOLOGY (VASER LIPO CENTER S.R.L., EL CENTENIAL S.R.L. Y CASA RED S.R.L.), AUDIOS, DRIVE, COLAB Y CONSTATACIÓN EN VIVO EN SIREJ. OTROSÍES.-",
        "exordio": f"{EXORDIO_CIV}, dentro del proceso ejecutivo seguido por <strong>Banco BISA S.A.</strong> (<strong>NUREJ 10137921</strong> · idexpediente 343203), ante su probidad decimos y pedimos:",
        "objeto": "En respaldo de nuestro ataque integral recalibrado, incorporamos el acceso móvil universal por Códigos QR en <code>apple-technology.com/10137921.html</code> al <strong>Certificado Específico SEPREC N° 1199706/2026 (QR <code>6MN94L5MM5</code>)</strong> que demuestra la acefalía registral de Banco BISA S.A. en Sucre, la <strong>Línea de Tiempo SIREJ verificada</strong> que prueba la prevención del Juzgado 14° Civil (<code>15:17:18</code> vs. <code>15:22:28</code> del 26/01/2023), la mutilación al 50% del contrato base de ejecución bajo la Ley N° 393, el <strong>Informe Técnico Apple Technology</strong> y los <strong>audios explicativos</strong> reproducibles desde cualquier celular.",
        "petitorio": "1) Tener por incorporados el Certificado SEPREC N° 1199706/2026, el Informe Técnico Apple Technology, la Línea de Tiempo SIREJ y los Códigos QR; 2) Disponer constatación directa en SIREJ oficial y declarar la nulidad absoluta por falta de personería inscrita y contrato mutilado; y 3) Ordenar la remisión y acumulación por prevención al Juzgado 14° Civil (NUREJ 10137920), emitiendo Auto Interlocutorio motivado.",
        "portal_url": "https://apple-technology.com/10137921.html",
        "qrs": [("Portal QR BISA 10137921", "https://apple-technology.com/10137921.html"), ("SEPREC QR 6MN94L5MM5", SEPREC_URL), ("Consultora Apple Tech", FOLIO_MAESTRO_URL), ("Colab SHA-256 + SIREJ", COLAB_URL)],
        "pruebas": [
            ("B-01", "Certificado Específico SEPREC N° 1199706/2026 (QR 6MN94L5MM5 · Matrícula 1020149020)", "Fe Pública Estatal SEPREC", "Acredita baja registral y revocatoria automática de representación de Banco BISA S.A. en Sucre.", "Validación QR 3 seg."),
            ("B-02", "Línea de Tiempo SIREJ de Prevención (10137920 a hrs. 15:17:18 vs. 10137921 a hrs. 15:22:28)", "26/01/2023 · Plataforma Sucre", "Impone acumulación obligatoria al Juzgado 14° Civil para evitar resoluciones contradictorias y doble cobro.", "Portal 10137921.html + Colab"),
            ("B-03", "Contrato Mutilado al 50%, Infracciones Ley N° 393 y Denuncias ASFI / Fiscalía", "Bóveda BISA 01/12/2026", "Inhabilita la fuerza ejecutiva del título y activa tutela regulatoria y penal.", "Informe Apple Technology"),
            ("B-04", "Audios Explicativos (10137921 y 10137920), Google Drive y Constatación Directa SIREJ", "Acceso Móvil Universal QR", "Reproducible en cualquier celular y verificable en vivo en sirej.organojudicial.gob.bo.", "Audios MP3 + Drive Hub"),
        ],
        "firmas": firmas_civil(),
    },
]


def render_html_mem(m: dict) -> str:
    qr_tds = "\n".join(
        f"""<td style="width:25%; text-align:center; vertical-align:top; border:0.8pt solid #000; padding:5pt;">
          <img src="{qr_data_uri(u, box_size=4)}" style="width:90pt; height:90pt;"/><br/>
          <strong style="font-size:8.8pt;">{html.escape(t)}</strong><br/>
          <span style="font-size:7.6pt; word-break:break-all;">{html.escape(u)}</span>
        </td>"""
        for t, u in m["qrs"]
    )
    p_rows = "\n".join(
        f"""<tr>
          <td style="width:9%; font-weight:bold; text-align:center;">{html.escape(c)}</td>
          <td style="width:29%;"><strong>{html.escape(t)}</strong><br/><span style="font-size:9.3pt;">{html.escape(s)}</span></td>
          <td style="width:44%;">{html.escape(d)}</td>
          <td style="width:18%; font-size:9pt;">{html.escape(h)}</td>
        </tr>"""
        for c, t, s, d, h in m["pruebas"]
    )
    return f"""<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"/><style>
  @page {{ size: A4 portrait; margin: 45mm 26mm 26mm 26mm;
    @top-center {{ content: "{html.escape(m['cintilla'])}"; font-family: "Times New Roman", Times, serif; font-size: 8.6pt; color: #222; border-bottom: 0.6pt solid #444; padding-bottom: 2mm; margin-bottom: 3mm; }}
    @bottom-center {{ content: counter(page); font-family: "Times New Roman", Times, serif; font-size: 11pt; color: #000; }}
  }}
  @page :first {{ margin: 50mm 26mm 26mm 26mm; @top-center {{ content: none; }} }}
  body {{ font-family: "Times New Roman", Times, serif; font-size: 12pt; line-height: 1.26; color: #000; text-align: justify; margin: 0; }}
  .box-top {{ border: 1.5pt solid #000; background: #ececec; padding: 5pt 8pt; text-align: center; font-weight: bold; font-size: 11pt; margin-bottom: 8pt; }}
  .dest {{ font-weight: bold; text-transform: uppercase; text-align: left; margin-bottom: 7pt; font-size: 11.8pt; }}
  .suma {{ margin-left: 28%; border-left: 2pt solid #000; padding-left: 7pt; font-weight: bold; font-size: 11pt; margin-bottom: 8pt; line-height: 1.2; }}
  h2 {{ background: #e5e5e5; border-left: 3pt solid #000; padding: 4pt 7pt; font-size: 11.2pt; text-transform: uppercase; margin: 9pt 0 5pt 0; page-break-after: avoid; }}
  p {{ margin: 0 0 5.5pt 0; }}
  table {{ width: 100%; border-collapse: collapse; margin: 5pt 0 8pt 0; font-size: 10pt; }}
  th, td {{ border: 0.8pt solid #000; padding: 4pt 5pt; vertical-align: top; }}
  th {{ background: #e2e2e2; text-align: left; font-weight: bold; }}
  .qr-table {{ page-break-inside: avoid; }}
  .firmas {{ width: 100%; border-collapse: collapse; margin-top: 18pt; page-break-inside: avoid; }}
  .firmas td {{ border: none; text-align: center; vertical-align: bottom; padding: 20pt 5pt 3pt 5pt; font-size: 10.2pt; }}
  .linea {{ border-top: 1pt solid #000; width: 92%; margin: 0 auto 3pt auto; }}
</style></head><body>
  <div class="box-top">{html.escape(m['box_top'])}</div>
  <div class="dest">{html.escape(m['dest'])}</div>
  <div class="suma">{m['suma']}</div>
  <p>{m['exordio']}</p>
  <h2>I. FUNDAMENTACIÓN ESPECÍFICA Y OBJETO PROCESAL</h2>
  <p>{m['objeto']}</p>
  <h2>II. CONSULTORA EXTERNA «APPLE TECHNOLOGY», ACCESO MÓVIL QR Y CONSTATACIÓN EN VIVO EN SIREJ</h2>
  <p>La custodia digital, sellado criptográfico <code>SHA-256</code> y publicación verificable por código QR cuenta con soporte de la <strong>Consultora Externa Tecnológica «APPLE TECHNOLOGY»</strong> (<code>https://apple-technology.com</code> · <strong>Folio AT-MX-SOP-2026-1126</strong>), consultora externa de <strong>VASER LIPO CENTER S.R.L.</strong> (<code>NIT 183728027</code> · <code>QR GX5X12Y891</code>), <strong>EL CENTENIAL S.R.L.</strong> (<code>NIT 471860025</code> · <code>QR KTAA2YCNIA</code>) y <strong>CASA RED S.R.L.</strong> (<code>NIT 474366027</code> · <code>QR RGYC7EFWG7</code>). Desde <strong>cualquier dispositivo móvil</strong> (iOS/Android/PC) se accede en 3 segundos a pruebas explicadas una por una, <strong>audios explicativos</strong>, <strong>videos</strong>, <strong>Google Drive</strong> y <strong>Cuaderno Colab</strong>. El espejo SIREJ se actualiza periódicamente en Solo Lectura con fecha/hora exacta y provee acceso directo al portal oficial <code>https://sirej.organojudicial.gob.bo</code> para constatación inmediata en tiempo real (Art. 78.I Ley N° 164, Ley N° 1080, Art. 148.III CPC).</p>
  <h2>III. CÓDIGOS QR DE ACCESO REFERENCIAL DIRECTO (VERIFICACIÓN EN 3 SEGUNDOS)</h2>
  <table class="qr-table"><tr>{qr_tds}</tr></table>
  <h2>IV. PRUEBAS EXPLICADAS UNO POR UNO (SEPREC, AUTOS, COMPLEMENTACIONES, ENMIENDAS Y LÍNEA DE TIEMPO)</h2>
  <table><thead><tr><th>Cód.</th><th>Prueba / Actuado</th><th>Explicación Fáctica y Jurídica</th><th>Respaldo / SHA-256</th></tr></thead><tbody>{p_rows}</tbody></table>
  <h2>V. PETITORIO Y OTROSÍES</h2>
  <p>Por lo expuesto, pedimos respetuosamente: {m['petitorio']}</p>
  <p><strong>OTROSÍ 1° (RESERVA MULTIMEDIA).-</strong> Reservamos ampliación continua de nuevos autos, complementaciones, enmiendas, audios y videos en <code>{html.escape(m['portal_url'])}</code> y Google Drive.</p>
  <p><strong>OTROSÍ 2° (DOMICILIO TELEMÁTICO).-</strong> Ratificamos domicilio SIREJ, Ciudadanía Digital <strong>C.I. 1115682</strong>, patrocinio del <strong>Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG)</strong> y WhatsApp <strong>+591 69674560</strong> / <strong>+591 76123237</strong>.</p>
  <p style="text-align:center; font-weight:bold; margin-top:8pt;">Sucre, 02 de diciembre de 2026</p>
  <table class="firmas"><tr>{m['firmas']}</tr></table>
</body></html>"""


def write_docx_mem(m: dict, out_docx: Path) -> None:
    doc = Document()
    for sec in doc.sections:
        sec.page_width = Cm(21.0); sec.page_height = Cm(29.7)
        sec.top_margin = Cm(4.8); sec.bottom_margin = Cm(2.5); sec.left_margin = Cm(2.5); sec.right_margin = Cm(2.5)
    def add_p(txt, bold=False, size=12, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
        p = doc.add_paragraph(); p.alignment = align; p.paragraph_format.space_after = Pt(4)
        r = p.add_run(txt); r.font.name = "Times New Roman"; r.font.size = Pt(size); r.bold = bold; r.font.color.rgb = RGBColor(0,0,0)
    import re
    clean = lambda s: re.sub(r"<[^>]+>", "", s.replace("<br/>", "\n"))
    add_p(m["box_top"], True, 11, WD_ALIGN_PARAGRAPH.CENTER)
    add_p(m["dest"], True, 12, WD_ALIGN_PARAGRAPH.LEFT)
    add_p(clean(m["suma"]), True, 11)
    add_p(clean(m["exordio"]))
    add_p("I. FUNDAMENTACIÓN ESPECÍFICA Y OBJETO PROCESAL", True, 12)
    add_p(clean(m["objeto"]))
    add_p("II. CONSULTORA EXTERNA APPLE TECHNOLOGY, ACCESO MÓVIL QR Y CONSTATACIÓN EN VIVO EN SIREJ", True, 12)
    add_p(f"Auditoría y custodia SHA-256 por {CORP_CONSULTORA}. Acceso móvil universal en 3 seg. a pruebas, audios, videos, Drive y Colab, con constatación directa en https://sirej.organojudicial.gob.bo.")
    tbl_qr = doc.add_table(rows=1, cols=len(m["qrs"])); tbl_qr.style = "Table Grid"
    with tempfile.TemporaryDirectory() as td:
        for i, (t, u) in enumerate(m["qrs"]):
            qp = save_qr_png(u, Path(td) / f"q_{i}.png")
            c = tbl_qr.cell(0, i); p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run().add_picture(str(qp), width=Cm(3.1))
            p2 = c.add_paragraph(); p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p2.add_run(f"{t}\n{u}"); r.font.name = "Times New Roman"; r.font.size = Pt(8)
    add_p("III. PRUEBAS EXPLICADAS UNO POR UNO", True, 12)
    tbl = doc.add_table(rows=1 + len(m["pruebas"]), cols=4); tbl.style = "Table Grid"
    for i, h in enumerate(["Cód.", "Prueba / Actuado", "Explicación", "Respaldo"]): tbl.cell(0, i).text = h
    for ri, (c, t, s, d, h) in enumerate(m["pruebas"], 1):
        tbl.cell(ri, 0).text = c; tbl.cell(ri, 1).text = f"{t} ({s})"; tbl.cell(ri, 2).text = d; tbl.cell(ri, 3).text = h
    add_p("IV. PETITORIO Y OTROSÍES", True, 12)
    add_p(clean(m["petitorio"]) + f"\nOTROSÍ 1°.- Reserva multimedia en {m['portal_url']}.\nOTROSÍ 2°.- Domicilio telemático SIREJ, C.I. 1115682, Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG), WhatsApp +591 69674560 / +591 76123237.")
    add_p("Sucre, 02 de diciembre de 2026", True, 12, WD_ALIGN_PARAGRAPH.CENTER)
    doc.save(str(out_docx))


manifest = []
with tempfile.TemporaryDirectory() as td:
    td = Path(td)
    for m in DOCS_11:
        hp = td / f"{m['fname']}.html"
        hp.write_text(render_html_mem(m), encoding="utf-8")
        out_pdf = SEDE_PDF / f"{m['fname']}_A4.pdf"
        out_docx = SEDE_DOCX / f"{m['fname']}.docx"
        subprocess.run([CHROME, "--headless=new", "--disable-gpu", "--no-sandbox", "--no-pdf-header-footer", f"--print-to-pdf={out_pdf}", f"file://{hp}"], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        write_docx_mem(m, out_docx)
        n = len(PdfReader(str(out_pdf)).pages)
        shutil.copy2(out_pdf, RED_DIR / out_pdf.name)
        manifest.append({"fname": out_pdf.name, "pages": n, "pdf": str(out_pdf), "docx": str(out_docx)})
        print(f"  ✓ [{n} págs.] {out_pdf.name}")

(OUT_ROOT / "manifest_11_memoriales_por_sede.json").write_text(json.dumps(manifest, indent=2, ensure_ascii=False), encoding="utf-8")
print(f"\n=== 11 MEMORIALES SEPARADOS POR SEDE + BISA QR COMPLETADOS ===")
