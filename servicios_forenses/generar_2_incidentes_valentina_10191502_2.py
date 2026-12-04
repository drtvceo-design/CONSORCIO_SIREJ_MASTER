#!/usr/bin/env python3
"""
Generador de los 2 Incidentes Autónomos de Nulidad + Reposición/Apelación/Alzada para Valentina Gonzales (NUREJ 10191502-2, conexos 10191502-1 y 10191502 · Juzgado 7° Civil de Sucre):
  1. INCIDENTE 1: Nulidad Absoluta por Indefensión Material y Falta de Comunicación Telemática (VASER LIPO CENTER S.R.L. + Dr. Ignacio Pastor Tapia Vargas ad cautelam) con Reposición, Apelación en Subsidio y Alzada.
  2. INCIDENTE 2: Nulidad Absoluta por Falta de Legitimación Pasiva e Impersonería Jurídica («Todo es Empresa VASER LIPO CENTER S.R.L. — Solo Soy Socio Cuotista Art. 195 C.Com.») con Reposición, Apelación en Subsidio y Alzada.
Además publica el micrositio móvil QR https://apple-technology.com/10191502-2.html con los 3 audios AVA de Valentina.
"""
from __future__ import annotations

import base64
import html
import io
import json
import re
import shutil
import subprocess
import tempfile
from datetime import datetime
from pathlib import Path

import numpy as np
import qrcode
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt, RGBColor
from PIL import Image
from pypdf import PdfReader

BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
AT_DIR = Path("/Users/kuchimac/.gemini/antigravity/scratch/APPLE_TECHNOLOGY_SOPORTE_PROBATORIO")
OUT_DIR = BASE / "19_VALENTINA_GONZALES_10191502_2_DOS_INCIDENTES_NULIDAD_02DIC2026"
RED_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
AUDIOS_SRC = BASE / "reportes_auditoria" / "AUDIOS_AVA_POR_NUREJ"
SIG_DIR = BASE / "16_DOSSIER_NULIDAD_CUADERNO_PARALELO_SARAH_LOAYZA_10169733_01DIC2026" / "04_FIRMAS_NITIDAS_SOCIETARIAS"
CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"

for d in (OUT_DIR / "PDF_A4_FIRMA_AUTOGRAFA", OUT_DIR / "PDF_A4_FIRMADOS_SIREJ_WEB", OUT_DIR / "DOCX_EDITABLES", AT_DIR / "assets" / "audios"):
    d.mkdir(parents=True, exist_ok=True)

CLOUD = json.loads((BASE / "18_SISTEMA_QR_APPLE_TECHNOLOGY_DOBLE_CUADERNO_02DIC2026" / "cloud_links_verificados.json").read_text(encoding="utf-8"))
DRIVE_HUB = CLOUD["drive_hub_url"]
COLAB_URL = CLOUD["colab_url"]
FOLIO_URL = "https://apple-technology.com/?folio=AT-MX-SOP-2026-1126"
PORTAL_VAL = "https://apple-technology.com/10191502-2.html"
SEPREC_URL = "https://tramites.seprec.gob.bo/"
SINPLU_URL = "https://sinplu.dirnoplu.gob.bo/"
SIREJ_URL = "https://sirej.organojudicial.gob.bo/"


def img_uri(p: Path) -> str:
    return "data:image/png;base64," + base64.b64encode(p.read_bytes()).decode("ascii")


SIG_MARVIN = img_uri(SIG_DIR / "sig_marvin_spotless.png")
SIG_TAPIA = img_uri(SIG_DIR / "sig_tapia_spotless.png")
SIG_ABOG = img_uri(SIG_DIR / "sig_abogado_spotless.png")


def qr_uri(url: str, box_size: int = 4) -> str:
    qr = qrcode.QRCode(version=None, error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=box_size, border=2)
    qr.add_data(url)
    qr.make(fit=True)
    buf = io.BytesIO()
    qr.make_image(fill_color="black", back_color="white").convert("RGB").save(buf, format="PNG")
    return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode("ascii")


def save_qr_png(url: str, path: Path) -> Path:
    qr = qrcode.QRCode(version=None, error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=8, border=2)
    qr.add_data(url)
    qr.make(fit=True)
    qr.make_image(fill_color="black", back_color="white").convert("RGB").save(path, format="PNG")
    return path


# 1. Copiar los 3 audios reales de Valentina Gonzales a apple-technology.com/assets/audios/
for src_n, dst_n in [
    ("18_NUREJ_10191502-2_Valentina_Gonzales_J7.mp3", "audio_10191502_2_valentina_j7.mp3"),
    ("17_NUREJ_10191502-1_Valentina_Gonzales_Cautelar_J7.mp3", "audio_10191502_1_valentina_cautelar.mp3"),
    ("16_NUREJ_10191502_Valentina_Gonzales_Base_J7.mp3", "audio_10191502_valentina_base.mp3"),
]:
    sp = AUDIOS_SRC / src_n
    if sp.exists():
        shutil.copy2(sp.resolve(), AT_DIR / "assets" / "audios" / dst_n)
        print(f"  ✓ Audio Valentina copiado: {dst_n}")

# 2. Construir micrositio móvil QR https://apple-technology.com/10191502-2.html
WEB_CSS = """
:root{--bg:#070b14;--border:rgba(148,163,184,.24);--text:#f1f5f9;--muted:#94a3b8;--cyan:#38bdf8;--emerald:#34d399;--amber:#fbbf24;}
*{box-sizing:border-box}body{margin:0;font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Arial,sans-serif;background:radial-gradient(circle at top right,#102040 0%,var(--bg) 52%);color:var(--text);line-height:1.55}
a{color:var(--cyan);text-decoration:none}a:hover{text-decoration:underline}
.wrap{max-width:1120px;margin:0 auto;padding:18px 16px 56px}
.topbar{display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:10px;padding:12px 16px;border:1px solid var(--border);border-radius:14px;background:rgba(15,23,42,.9);margin-bottom:18px}
.brand{font-weight:800;font-size:1rem;color:#fff}
.badge{display:inline-block;padding:4px 10px;border-radius:999px;font-size:.78rem;font-weight:700;border:1px solid rgba(52,211,153,.45);background:rgba(16,185,129,.14);color:var(--emerald)}
.badge-cyan{border-color:rgba(56,189,248,.45);background:rgba(56,189,248,.14);color:var(--cyan)}
.badge-amber{border-color:rgba(251,191,36,.45);background:rgba(251,191,36,.14);color:var(--amber)}
.hero,.card{background:rgba(15,23,42,.92);border:1px solid var(--border);border-radius:16px;padding:18px;margin-bottom:16px}
h1{margin:8px 0 10px;font-size:clamp(1.3rem,3vw,1.9rem);color:#fff}h2{margin:0 0 10px;font-size:1.15rem;color:#fff}h3{margin:0 0 6px;font-size:1rem;color:var(--cyan)}
.lead{color:#cbd5e1;margin:0 0 10px;font-size:.95rem}
.btn-row{display:flex;flex-wrap:wrap;gap:10px;margin-top:10px}
.btn{display:inline-flex;align-items:center;gap:6px;padding:9px 13px;border-radius:10px;font-weight:700;font-size:.86rem}
.btn-primary{background:#0284c7;color:#fff}.btn-emerald{background:#059669;color:#fff}.btn-glass{background:rgba(30,41,59,.88);color:#e2e8f0;border:1px solid var(--border)}
.proof-item{background:rgba(15,23,42,.88);border:1px solid var(--border);border-left:4px solid var(--cyan);border-radius:12px;padding:12px 15px;margin-bottom:10px}
.audio-box{background:rgba(16,185,129,.1);border:1px solid rgba(52,211,153,.38);border-radius:12px;padding:14px;margin-bottom:14px}
audio{width:100%;margin-top:6px}
.qr-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:12px;margin-top:10px}
.qr-card{background:#0b1222;border:1px solid var(--border);border-radius:12px;padding:12px;text-align:center}
.qr-card img{width:130px;height:130px;background:#fff;padding:6px;border-radius:8px}
.footer{margin-top:24px;padding-top:12px;border-top:1px solid var(--border);font-size:.8rem;color:var(--muted);text-align:center}
"""

qrs_web = [
    ("Portal QR Valentina 10191502-2", PORTAL_VAL),
    ("SEPREC VASER (GX5X12Y891)", SEPREC_URL),
    ("SINPLU Poder 224/2026 (F37moRvsfJC2)", SINPLU_URL),
    ("Consultora Apple Tech", FOLIO_URL),
    ("Portal Oficial SIREJ Bolivia", SIREJ_URL),
]
qr_web_html = "\n".join(
    f'<div class="qr-card"><img src="{qr_uri(u, 5)}" alt="QR"/><div style="font-weight:700;font-size:.85rem;margin-top:6px;">{html.escape(t)}</div><div style="font-size:.74rem;margin-top:4px;"><a href="{html.escape(u)}" target="_blank">Abrir ↗</a></div></div>'
    for t, u in qrs_web
)

val_html = f"""<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"/><meta name="viewport" content="width=device-width,initial-scale=1"/>
<meta name="robots" content="noindex,nofollow"/>
<title>NUREJ 10191502-2 — Valentina Gonzales | Nulidad Indefensión Telemática y Velo Societario Art. 195 C.Com. | Apple Technology</title>
<style>{WEB_CSS}</style></head><body><div class="wrap">
  <div class="topbar">
    <div class="brand">🍎 APPLE TECHNOLOGY · Auditoría Forense NUREJ 10191502-2 (Conexos 10191502-1 y 10191502)</div>
    <div><a class="btn btn-glass" href="doble-cuaderno.html">← Hub Multi-Causa</a> <a class="btn btn-primary" href="{SIREJ_URL}" target="_blank">⚖ SIREJ Oficial ↗</a></div>
  </div>
  <div class="hero">
    <span class="badge">NUREJ 10191502-2 · JUZGADO 7° CIVIL SUCRE</span>
    <span class="badge badge-cyan">SEPARACIÓN SOCIETARIA ART. 195 C.COM.</span>
    <span class="badge badge-amber">SOLO SOCIO CUOTISTA · TODO ES EMPRESA</span>
    <h1>María Valentina Gonzales Ugarte — NUREJ 10191502-2 (idexp 443550)</h1>
    <p class="lead"><strong>Empresa Demandada Exclusiva:</strong> <strong>VASER LIPO CENTER S.R.L.</strong> (<code>NIT/SEPREC 183728027</code> · Capital Suscrito <code>Bs. 1.355.200,00</code> · Objeto Social: <em>SERVICIO DE SALUD EN CLINICA</em> · Cert. SEPREC <code>1176350/2026</code> <code>QR GX5X12Y891</code> · Representante Legal Exclusivo <strong>Lic. Marvin Gilmar Medrano Chamoso</strong>, <code>Poder N° 224/2026</code> <code>QR SINPLU F37moRvsfJC2</code>, sucesor registral de <strong>Rolando Germán Tapia Vargas</strong> <code>Poder 149/2019</code> <code>QR P06LR4CPOY</code>).</p>
    <p class="lead"><strong>Posición del Dr. Ignacio Pastor Tapia Vargas:</strong> <strong>ÚNICAMENTE SOCIO CUOTISTA NO ADMINISTRADOR</strong> — jamás fue representante legal ni al <code>16/06/2026</code>, ni al <code>09/10/2026</code>, ni hoy (<code>Art. 195 C.Com.</code>, <code>SCP 0140/2019-S2</code>, <code>AV Firme 131/2026</code>).</p>
    <div class="btn-row">
      <a class="btn btn-primary" href="{SIREJ_URL}" target="_blank">⚖ Constatar en SIREJ Oficial ↗</a>
      <a class="btn btn-emerald" href="{SEPREC_URL}" target="_blank">🏛 Validar SEPREC GX5X12Y891 / P06LR4CPOY ↗</a>
      <a class="btn btn-glass" href="{SINPLU_URL}" target="_blank">📜 Validar SINPLU F37moRvsfJC2 ↗</a>
      <a class="btn btn-glass" href="{DRIVE_HUB}" target="_blank">📁 Bóveda Google Drive ↗</a>
      <a class="btn btn-glass" href="{COLAB_URL}" target="_blank">📓 Cuaderno Colab SHA-256 ↗</a>
    </div>
  </div>
  <div class="audio-box">
    <h3>🎧 Audios Explicativos Forenses (Expedientes 10191502-2 Principal, 10191502-1 Cautelar y 10191502 Base)</h3>
    <div style="font-size:.86rem;color:#d1fae5;"><strong>1. Proceso Principal Ordinario (10191502-2 · Juzgado 7° Civil):</strong></div>
    <audio controls preload="metadata" src="assets/audios/audio_10191502_2_valentina_j7.mp3"></audio>
    <div style="font-size:.86rem;color:#d1fae5;margin-top:6px;"><strong>2. Cuaderno Cautelar (10191502-1 · Cargo Apersonamiento 18611726):</strong></div>
    <audio controls preload="none" src="assets/audios/audio_10191502_1_valentina_cautelar.mp3"></audio>
    <div style="font-size:.86rem;color:#d1fae5;margin-top:6px;"><strong>3. Expediente Base (10191502 · Cargo Apersonamiento 18611725):</strong></div>
    <audio controls preload="none" src="assets/audios/audio_10191502_valentina_base.mp3"></audio>
  </div>
  <div class="card">
    <h2>⚖ Doble Incidente de Nulidad con Reposición, Apelación en Subsidio y Alzada</h2>
    <div class="proof-item"><strong>INCIDENTE 1 — Indefensión Material y Falta de Comunicación Telemática (VASER LIPO CENTER S.R.L. + Dr. Ignacio Tapia):</strong> Omisión total de comunicación vía WhatsApp (<code>+591 69674560</code> / <code>+591 76123237</code>) y plataforma SIREJ-WEB respecto del <strong>Auto de 11/11/2026</strong> (término probatorio secreto de 6 días), <strong>Acta de Audiencia Preliminar de 12/11/2026</strong> (diferida al <code>14/12/2026 hrs. 10:30</code>) y <strong>Decreto de 17/11/2026 (KEJQ0)</strong>, más Cargos de Apersonamiento <code>18611724 / 18611725 / 18611726</code> (26/11/2026).</div>
    <div class="proof-item"><strong>INCIDENTE 2 — Falta de Legitimación Pasiva e Impersonería Jurídica («Todo es Empresa · Solo Soy Socio Cuotista» + Prueba Trasladada Banco Ganadero 10147359 y Confesión Provocada):</strong> La demanda versa íntegramente sobre servicios médicos/clínicos de la sociedad comercial <strong>VASER LIPO CENTER S.R.L.</strong> (<code>NIT 183728027</code>). Se acredita con fe pública estatal SEPREC (<code>1063112/2026 QR P06LR4CPOY</code> y <code>1176350/2026 QR GX5X12Y891</code>) y SINPLU (<code>Poder 224/2026 QR F37moRvsfJC2</code>) que el Dr. Ignacio Pastor Tapia Vargas <strong>NO era ni es representante legal</strong> ni al <code>16/06/2026</code> ni al <code>09/10/2026</code>, invocando como <strong>Prueba Trasladada del propio Juzgado 7° Civil</strong> el caso <strong>Banco Ganadero S.A. (NUREJ 10147359 · SEPREC 1199780/2026 QR 9W29XVMAN6)</strong>, <strong>Banco BISA S.A. (SEPREC 1199706/2026 QR 6MN94L5MM5)</strong> y el <strong>AV Firme 131/2026</strong>, junto con solicitud de <strong>Confesión Judicial Provocada (Arts. 157–161 CPC)</strong> y traslado probatorio recíproco (Art. 150.4 CPC).</div>
  </div>
  <div class="card">
    <h2>📱 Códigos QR de Verificación Inmediata en 3 Segundos</h2>
    <div class="qr-grid">{qr_web_html}</div>
  </div>
  <div class="footer">Apple Technology (https://apple-technology.com) · Consultora Externa de VASER LIPO CENTER S.R.L., EL CENTENIAL S.R.L. y CASA RED S.R.L. · Folio AT-MX-SOP-2026-1126 · {datetime.now().strftime('%d/%m/%Y %H:%M')} BOT</div>
</div></body></html>"""

(AT_DIR / "10191502-2.html").write_text(val_html, encoding="utf-8")

# Actualizar doble-cuaderno.html y app.js con 10191502-2
hub_p = AT_DIR / "doble-cuaderno.html"
hub_h = hub_p.read_text(encoding="utf-8")
if "10191502-2.html" not in hub_h:
    hub_h = hub_h.replace(
        "<strong>NUREJ 10191502-2</strong> (Valentina Gonzales · Juzgado 7° Civil)",
        '<a href="10191502-2.html"><strong>NUREJ 10191502-2 (Valentina Gonzales · Juzgado 7° Civil · Portal QR + 3 Audios ↗)</strong></a>',
    )
    hub_p.write_text(hub_h, encoding="utf-8")

app_p = AT_DIR / "app.js"
app_s = app_p.read_text(encoding="utf-8")
if '"AT-SIREJ-10191502-20261202"' not in app_s:
    v_folio = """    "AT-SIREJ-10191502-20261202": {
      folio: "AT-SIREJ-10191502-20261202",
      tituloCert: "AUDITORÍA FORENSE Y DOBLE INCIDENTE DE NULIDAD — VALENTINA GONZALES NUREJ 10191502-2 (JUZGADO 7° CIVIL)",
      estado: "AUDITADO EN SOLO LECTURA (CARGOS APERSONAMIENTO 18611724 / 18611725 / 18611726)",
      fechaEmision: "02 de diciembre de 2026 — Juzgado Público Civil y Comercial N° 7 de Sucre",
      entidadBeneficiaria: "VASER LIPO CENTER S.R.L. (NIT 183728027 · QR GX5X12Y891 · Poder 224/2026 SINPLU F37moRvsfJC2) — Exclusión Socio Cuotista Art. 195 C.Com.",
      representacion: "Lic. Marvin Gilmar Medrano Chamoso (Rep. Legal exclusivo) · Dr. Ignacio Tapia ad cautelam solo socio cuotista · Patrocinio Dr. Julio César Saavedra (RPA 5571820JCSG)",
      infraestructura: "Micrositio QR 10191502-2.html · 3 Audios AVA · Google Drive · Cuaderno Colab SHA-256",
      protocolos: "Nulidad por Indefensión Telemática (Auto 11/11, Acta 12/11, Decreto 17/11) + Nulidad por Falta de Legitimación Pasiva e Impersonería Jurídica",
      resultadoCalidad: "100% Verificable desde Celular vía QR y Constatación Directa en SIREJ Oficial",
      controles: ["SEPREC GX5X12Y891: OK", "SEPREC P06LR4CPOY: OK", "SINPLU F37moRvsfJC2: OK", "3 AUDIOS AVA: OK"],
      reportUrl: "10191502-2.html",
      aliases: ["AT-SIREJ-10191502-20261202", "10191502-2", "10191502", "VALENTINA-10191502"]
    },
"""
    app_s = app_s.replace('    "AT-SIREJ-10137920-20261202": {', v_folio + '    "AT-SIREJ-10137920-20261202": {', 1)
    app_p.write_text(app_s, encoding="utf-8")
print("  ✓ 10191502-2.html, doble-cuaderno.html y app.js actualizados")


# 3. Construir los 2 Incidentes Completos de Valentina Gonzales (PDF A4 limpio + PDF A4 firmado + DOCX editable)
def firmas_bloque(signed: bool) -> str:
    s_m = f'<img src="{SIG_MARVIN}" style="height:46pt;display:block;margin:0 auto -4pt;"/>' if signed else '<div style="height:34pt;"></div>'
    s_t = f'<img src="{SIG_TAPIA}" style="height:46pt;display:block;margin:0 auto -4pt;"/>' if signed else '<div style="height:34pt;"></div>'
    s_a = f'<img src="{SIG_ABOG}" style="height:46pt;display:block;margin:0 auto -4pt;"/>' if signed else '<div style="height:34pt;"></div>'
    return f"""
      <td style="width:33%;">{s_m}<div class="linea"></div><strong>Lic. Marvin Gilmar Medrano Chamoso</strong><br/>C.I. 12740296 · Rep. Legal Exclusivo<br/><strong>VASER LIPO CENTER S.R.L.</strong><br/>NIT/SEPREC 183728027 · Poder 224/2026</td>
      <td style="width:34%;">{s_t}<div class="linea"></div><strong>Dr. Ignacio Pastor Tapia Vargas</strong><br/>C.I. 1115682 CH. · <em>Ad cautelam</em><br/><strong>ÚNICAMENTE SOCIO CUOTISTA</strong><br/>Reserva Art. 195 C.Com. / AV 131/2026</td>
      <td style="width:33%;">{s_a}<div class="linea"></div><strong>Dr. Julio César Saavedra Gonzales</strong><br/>ABOGADO PATROCINANTE<br/>RPA 5571820JCSG<br/>WhatsApp +591 69674560 / 76123237</td>
    """


QRS_VAL = [
    ("Portal QR Valentina 10191502-2", PORTAL_VAL),
    ("SEPREC VASER (GX5X12Y891)", SEPREC_URL),
    ("SINPLU Poder 224/2026", SINPLU_URL),
    ("Consultora Apple Tech + Colab", COLAB_URL),
]

INCIDENTS = [
    {
        "slug": "ENVIAR_AL_JUZGADO_7_CIVIL__NUREJ_10191502-2__VALENTINA_INCIDENTE_01_NULIDAD_INDEFENSION_FALTA_COMUNICACION_TELEMATICA_REPOSICION_APELACION_ALZADA",
        "box_top": "NUREJ: 10191502-2 (IDEXP 443550 · CONEXOS 10191502-1 Y 10191502) · JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 7 DE SUCRE · INCIDENTE 1 DE 2",
        "cintilla": "NUREJ 10191502-2 (VALENTINA GONZALES) · INCIDENTE 1: NULIDAD POR INDEFENSIÓN TELEMÁTICA + REPOSICIÓN, APELACIÓN Y ALZADA",
        "dest": "SEÑORA JUEZ PÚBLICO EN LO CIVIL Y COMERCIAL N° 7 DE LA CAPITAL (SUCRE — CHUQUISACA).-",
        "suma": (
            "I. PROMUEVE INCIDENTE AUTÓNOMO DE NULIDAD ABSOLUTA DE NOTIFICACIONES Y OBRADOS POR INDEFENSIÓN MATERIAL Y FALTA DE COMUNICACIÓN TELEMÁTICA "
            "(TANTO RESPECTO A LA EMPRESA <strong>VASER LIPO CENTER S.R.L.</strong> COMO AL SOCIO CUOTISTA <strong>DR. IGNACIO PASTOR TAPIA VARGAS</strong> — AUTO DE 11/11/2026, ACTA DE AUDIENCIA PRELIMINAR DE 12/11/2026 Y DECRETO DE 17/11/2026).<br/>"
            "II. EXIGE REPOSICIÓN ÍNTEGRA DEL TÉRMINO PROBATORIO DE 6 DÍAS, SUSPENSIÓN INMEDIATA DE LA AUDIENCIA PRELIMINAR DEL 14/12/2026 Y HABILITACIÓN OBLIGATORIA DE NOTIFICACIÓN TELEMÁTICA VÍA WHATSAPP (+591 69674560 / +591 76123237) Y SIREJ-WEB.<br/>"
            "III. EXIGE AUTO INTERLOCUTORIO EXPRESO Y MOTIVADO Y FORMULA SIMULTÁNEAMENTE RECURSO DE REPOSICIÓN BAJO ALTERNATIVA DE APELACIÓN Y ALZADA (ARTS. 253, 254, 259, 260 Y RESERVA DE COMPULSA ART. 279 CPC).<br/>"
            "IV. ACREDITA SEPARACIÓN SOCIETARIA («TODO ES EMPRESA · SOLO ES SOCIO CUOTISTA», ART. 195 C.COM.) Y PRUEBAS VERIFICABLES POR QR EN APPLE-TECHNOLOGY.COM/10191502-2.HTML. OTROSÍES.-"
        ),
        "sections": [
            ("I. COMPARECENCIA DIFERENCIADA Y RESERVA EXPRESA DEL VELO SOCIETARIO (TODO ES EMPRESA · SOLO SOCIO CUOTISTA)",
             "<p><strong>1. Comparecencia de la Empresa Demandada:</strong> <strong>MARVIN GILMAR MEDRANO CHAMOSO</strong>, mayor de edad, hábil por derecho, con C.I. N° <strong>12740296</strong>, en calidad de único <strong>Representante Legal vigente</strong> de la persona jurídica <strong>VASER LIPO CENTER S.R.L.</strong> (Matrícula SEPREC y NIT N° <strong>183728027</strong>, Capital Suscrito Bs. 1.355.200,00, Testimonio N° 0653/11 de 13/04/2011, Objeto Social: <em>«SERVICIO DE SALUD EN CLINICA»</em>, domicilio Av. Colón N° 526, Edificio VASER LIPO CENTER), personería acreditada con fe pública estatal mediante <strong>Testimonio de Poder N° 224/2026</strong> (QR DIRNOPLU/SINPLU <code>F37moRvsfJC2</code>) y <strong>Certificado de Actualización de Matrícula SEPREC N° 1176350/2026</strong> (22/09/2026, QR <code>GX5X12Y891</code>, vigente hasta 31/05/2027), en sucesión registral directa de <strong>Rolando Germán Tapia Vargas</strong> (Poder N° 149/2019, Cert. SEPREC N° 1063112/2026 QR <code>P06LR4CPOY</code>).</p>"
             "<p><strong>2. Comparecencia <em>Ad Cautelam</em> del Socio Cuotista:</strong> <strong>DR. IGNACIO PASTOR TAPIA VARGAS</strong>, con C.I. N° <strong>1115682 CH.</strong>, interviniendo <strong>únicamente <em>ad cautelam</em> en su condición exclusiva de SOCIO CUOTISTA NO ADMINISTRADOR</strong> de <strong>VASER LIPO CENTER S.R.L.</strong>, sin asumir representación societaria alguna ni convalidar su indebida inclusión personal, bajo reserva expresa e irrenunciable de la separación patrimonial y velo societario consagrados por el <strong>Art. 195 del Código de Comercio</strong>, la <strong>SCP 0140/2019-S2</strong> y el <strong>Auto de Vista Firme N° 131/2026</strong> de 02/09/2026, dentro del proceso ordinario de comprobación de contrato verbal seguido por <strong>María Valentina Gonzales Ugarte</strong> (<strong>NUREJ 10191502-2</strong>, conexos <strong>10191502-1</strong> y <strong>10191502</strong>).</p>"),
            ("II. HECHOS QUE CONFIGURAN INDEFENSIÓN ABSOLUTA Y FALTA DE COMUNICACIÓN TELEMÁTICA (EMPRESA Y SOCIO CUOTISTA)",
             "<p><strong>1. Ausencia Total de Comunicación Telemática a la Empresa y al Socio Cuotista:</strong> Pese a regir imperativamente la notificación telemática, electrónica y mediante mensajería instantánea oficial (Arts. 73, 78, 82 y 84 del CPC; Art. 78.I Ley N° 164; Ley N° 1080; Ley N° 1173; y domicilios telemáticos registrados en los <strong>Cargos de Apersonamiento SIREJ-WEB N° 18611724 [10191502-2], N° 18611725 [10191502] y N° 18611726 [10191502-1] de 26/11/2026</strong> con líneas WhatsApp <strong>+591 69674560</strong> y <strong>+591 76123237</strong> y Ciudadanía Digital <strong>C.I. 1115682</strong>), su despacho y la Oficialía de Diligencias/Secretaría (<code>KEJQ0</code>) <strong>OMITIERON</strong> practicar notificación telemática efectiva tanto a <strong>VASER LIPO CENTER S.R.L.</strong> (en la persona de su Representante Legal inscrito en SEPREC, <strong>Lic. Marvin Gilmar Medrano Chamoso</strong>) como al <strong>Dr. Ignacio Pastor Tapia Vargas</strong>.</p>"
             "<p><strong>2. Actuados Secretos que Cercenan el Derecho Constitucional a la Defensa (Art. 115.II CPE):</strong> Como consecuencia directa de dicha incomunicación telemática se produjeron tres actuaciones gravemente lesivas a espaldas de la defensa:<br/>"
             "<strong>a) Auto de 11 de noviembre de 2026</strong> (cargado el 12/11/2026 sin aviso WhatsApp ni notificación telemática real): abre un término probatorio fatal de <strong>seis (6) días</strong> para probar que al 16/06/2026 y 09/10/2026 el Dr. Ignacio Pastor Tapia Vargas no era ni es representante legal de VASER LIPO CENTER S.R.L., sino el Lic. Marvin Gilmar Medrano Chamoso; al no ser comunicado telemáticamente, se pretendió hacer correr clandestinamente el plazo probatorio en estado de indefensión absoluta.<br/>"
             "<strong>b) Acta de Audiencia Preliminar de 12 de noviembre de 2026 (hrs. 10:30):</strong> se instala consignando erróneamente a la demandada como <em>«CLÍNICA VASER LIPO CENTER S.R.L. representado por Ignacio Pastor Tapia Vargas»</em>, se certifica como «ausente» al supuesto representante legal pese a no existir notificación telemática válida ni citación al representante inscrito en SEPREC, y se difiere la Audiencia Preliminar <strong>por única vez para el lunes 14 de diciembre de 2026 a hrs. 10:30</strong> bajo apercibimiento.<br/>"
             "<strong>c) Decreto de 17 de noviembre de 2026</strong> (notificado por <code>KEJQ0</code> sin comunicación telemática efectiva): autoriza unilateralmente a la parte demandante a diligenciar los oficios del 11/11/2026 mientras los Cargos de Apersonamiento <code>18611724 / 18611725 / 18611726</code> y la defensa telemática permanecían ignorados.</p>"
             "<p><strong>3. Agravante Constitucional — Privación de Libertad en Penal San Roque (12/02/2026 al 05/03/2026):</strong> Además, toda notificación o actuación practicada durante la privación de libertad física del Dr. Ignacio Pastor Tapia Vargas en el Penal de San Roque (22 días corridos acreditados con piezas oficiales SIREJ NUREJ 10170321 y Policía Boliviana) adolece igualmente de nulidad absoluta por fuerza mayor e indefensión objetiva (Art. 115.II CPE y SCP 0450/2012).</p>"),
            ("III. FUNDAMENTACIÓN JURÍDICA DE LA NULIDAD, ANTI-PRECLUSIÓN Y PRINCIPIO DE TRASCENDENCIA",
             "<p>Conforme a los <strong>Arts. 115.II, 119.II, 180.I y 410.II de la CPE</strong>, <strong>Arts. 15, 16 y 17 de la Ley N° 025</strong> y <strong>Arts. 5, 73, 78, 82, 84, 105, 106.I y 253.II del CPC (Ley N° 439)</strong>, el régimen de nulidades procesales exige anular de oficio o a pedido de parte en cualquier estado del proceso todo acto procesal que, por omisión de comunicación legal y telemática, haya colocado a las partes en <strong>indefensión material efectiva</strong> (<em>principio de trascendencia</em>, <code>SCP 0427/2013</code>, <code>SCP 0450/2012</code> y <code>SCP 0332/2012</code>). Ningún plazo probatorio (menos el de 6 días del Auto de 11/11/2026) ni ningún señalamiento «por única vez» (14/12/2026) puede producir efectos jurídicos válidos si la empresa demandada (<strong>VASER LIPO CENTER S.R.L.</strong>) y el socio cuotista jamás fueron comunicados telemáticamente.</p>"
             "<p><strong>Aclaración de Fondo (Todo es Empresa · Solo Socio Cuotista):</strong> Sin perjuicio del Incidente autónomo paralelo de Falta de Legitimación Pasiva e Impersonería Jurídica, dejamos expresamente establecido que toda la controversia recae sobre la sociedad comercial <strong>VASER LIPO CENTER S.R.L.</strong> (NIT 183728027), donde el Dr. Ignacio Pastor Tapia Vargas es únicamente socio cuotista no administrador (Art. 195 C.Com.), adjuntando desde ya <em>ad cautelam</em> los certificados estatales QR SEPREC (<code>GX5X12Y891</code> y <code>P06LR4CPOY</code>) y SINPLU (<code>F37moRvsfJC2</code>) que prueban de plano el punto fijado en el Auto de 11/11/2026.</p>"),
            ("IV. CONSULTORA EXTERNA «APPLE TECHNOLOGY», ACCESO MÓVIL QR (3 SEG.) Y CONSTATACIÓN EN VIVO EN SIREJ",
             "<p>Toda la prueba documental, certificaciones estatales SEPREC/SINPLU, capturas SIREJ, <strong>3 audios explicativos MP3</strong>, Google Drive y Cuaderno Google Colab SHA-256 se hallan custodiados por la Consultora Externa Tecnológica <strong>APPLE TECHNOLOGY</strong> (<code>https://apple-technology.com</code> · Folio <code>AT-MX-SOP-2026-1126</code>, consultora de <strong>VASER LIPO CENTER S.R.L.</strong>, <strong>EL CENTENIAL S.R.L.</strong> y <strong>CASA RED S.R.L.</strong>). Escaneando con cualquier celular los códigos QR de abajo se accede en 3 segundos a <code>https://apple-technology.com/10191502-2.html</code> y en 1 clic al portal oficial <code>https://sirej.organojudicial.gob.bo</code> para constatación en tiempo real (Art. 78.I Ley N° 164 y Art. 148.III CPC).</p>"),
            ("V. PETITORIO PRINCIPAL + RECURSO DE REPOSICIÓN, APELACIÓN EN SUBSIDIO Y ALZADA",
             "<p>Por lo expuesto, solicitamos respetuosamente a su probidad emitir <strong>AUTO INTERLOCUTORIO EXPRESO Y DEBIDAMENTE MOTIVADO</strong> disponiendo:</p>"
             "<p><strong>1. NULIDAD ABSOLUTA DE NOTIFICACIONES Y OBRADOS POR INDEFENSIÓN TELEMÁTICA:</strong> Declarar la nulidad de las notificaciones practicadas sin comunicación telemática efectiva (WhatsApp y SIREJ-WEB) respecto del <strong>Auto de 11/11/2026</strong>, <strong>Acta de Audiencia Preliminar de 12/11/2026</strong> y <strong>Decreto de 17/11/2026</strong>, tanto para <strong>VASER LIPO CENTER S.R.L.</strong> (vía su Representante Legal <strong>Lic. Marvin Gilmar Medrano Chamoso</strong>) como para el socio cuotista <strong>Dr. Ignacio Pastor Tapia Vargas</strong>.</p>"
             "<p><strong>2. REPOSICIÓN DEL TÉRMINO PROBATORIO Y SUSPENSIÓN DE AUDIENCIA DEL 14/12/2026:</strong> Reponer íntegramente el término probatorio de seis (6) días a partir de la notificación telemática legal, teniendo por acompañada <em>ad cautelam</em> la prueba documental QR SEPREC/SINPLU, y <strong>suspender la Audiencia Preliminar fijada para el lunes 14 de diciembre de 2026 a hrs. 10:30</strong> hasta que se resuelvan con ejecutoria ambos incidentes de nulidad.</p>"
             "<p><strong>3. REGISTRO OBLIGATORIO DE COMUNICACIÓN TELEMÁTICA:</strong> Ordenar a Secretaría y Oficialía de Diligencias que toda futura actuación sea comunicada obligatoriamente a las líneas <strong>WhatsApp +591 69674560 y +591 76123237</strong>, Plataforma SIREJ y Ciudadanía Digital <strong>C.I. 1115682</strong>.</p>"
             "<p><strong>4. RECURSO DE REPOSICIÓN BAJO ALTERNATIVA DE APELACIÓN Y ALZADA (ARTS. 253, 254, 259 Y 260 CPC):</strong> Para el evento improbable de que su autoridad emitiera decreto evasivo, rechazara <em>in limine</em> o declarara improbado el presente incidente, dejamos desde ya formalmente planteado <strong>RECURSO DE REPOSICIÓN CON ALTERNATIVA DE APELACIÓN Y ALZADA</strong> ante la <strong>Sala Civil del Tribunal Departamental de Justicia de Chuquisaca</strong> (en efecto suspensivo/devolutivo inmediato por tratarse de indefensión absoluta y afectación al debido proceso, bajo reserva expresa de <strong>Recurso de Compulsa conforme al Art. 279 CPC</strong>).</p>"),
        ],
        "pruebas": [
            ("V-01", "Auto de 11/11/2026 (Término Probatorio Secreto de 6 Días) y Acta de Audiencia de 12/11/2026", "SIREJ NUREJ 10191502-2 (idexp 443550)", "Acredita carátula errónea atribuyendo representación al socio cuotista, declaración de «ausente» y diferimiento «por única vez» al 14/12/2026 sin aviso telemático.", "Escaneos SIREJ + Portal QR"),
            ("V-02", "Decreto de 17/11/2026 (KEJQ0) y Cargos de Apersonamiento 18611724, 18611725 y 18611726 (26/11/2026)", "SIREJ-WEB · 10191502-2 / -1 / Base", "Demuestra ausencia de comunicación WhatsApp (+591 69674560 / 76123237) y omisión de despacho de nuestros apersonamientos.", "3 Cargos SIREJ-WEB verificados"),
            ("V-03", "Certificado SEPREC N° 1176350/2026 (QR GX5X12Y891) + Poder N° 224/2026 (SINPLU F37moRvsfJC2) + SEPREC 1063112/2026 (QR P06LR4CPOY)", "Fe Pública Estatal QR (3 seg.)", "Acredita que Lic. Marvin Medrano (sucesor de Rolando Tapia) es el único representante legal de VASER LIPO CENTER S.R.L.; Dr. Ignacio Tapia es solo socio cuotista.", "Validación estatal directa"),
            ("V-04", "Portal Móvil QR apple-technology.com/10191502-2.html + 3 Audios Explicativos + Drive + Colab + Constatación SIREJ", "Consultora Externa Apple Technology", "Accesible desde cualquier celular; incluye también prueba de fuerza mayor Penal San Roque (12/02 al 05/03/2026).", "Folio AT-MX-SOP-2026-1126"),
        ],
    },
    {
        "slug": "ENVIAR_AL_JUZGADO_7_CIVIL__NUREJ_10191502-2__VALENTINA_INCIDENTE_02_NULIDAD_FALTA_LEGITIMACION_PASIVA_IMPERSONERIA_JURIDICA_SOCIO_CUOTISTA_REPOSICION_APELACION_ALZADA",
        "box_top": "NUREJ: 10191502-2 (IDEXP 443550 · CONEXOS 10191502-1 Y 10191502) · JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 7 DE SUCRE · INCIDENTE 2 DE 2",
        "cintilla": "NUREJ 10191502-2 (VALENTINA) · INCIDENTE 2: FALTA DE LEGITIMACIÓN PASIVA E IMPERSONERÍA («TODO ES EMPRESA · SOLO SOCIO CUOTISTA»)",
        "dest": "SEÑORA JUEZ PÚBLICO EN LO CIVIL Y COMERCIAL N° 7 DE LA CAPITAL (SUCRE — CHUQUISACA).-",
        "suma": (
            "I. PROMUEVE INCIDENTE AUTÓNOMO DE NULIDAD ABSOLUTA DE OBRADOS POR FALTA DE LEGITIMACIÓN PASIVA E IMPERSONERÍA JURÍDICA INSUBSANABLE "
            "(«TODO ES EMPRESA <strong>VASER LIPO CENTER S.R.L.</strong> — EL DR. IGNACIO PASTOR TAPIA VARGAS ES ÚNICAMENTE SOCIO CUOTISTA NO ADMINISTRADOR», ART. 195 DEL CÓDIGO DE COMERCIO).<br/>"
            "II. ACREDITA CON FE PÚBLICA ESTATAL QR (SEPREC 1176350/2026 QR GX5X12Y891, SEPREC 1063112/2026 QR P06LR4CPOY Y SINPLU PODER 224/2026 QR F37moRvsfJC2) LA CADENA CONTINUA DE REPRESENTACIÓN LEGAL (ROLANDO TAPIA &rarr; LIC. MARVIN MEDRANO), CUMPLIENDO DE PLANO EL PUNTO DE PRUEBA DEL AUTO DE 11/11/2026.<br/>"
            "III. OFRECE PRUEBA TRASLADADA DEL PROPIO JUZGADO 7° CIVIL — CASO BANCO GANADERO S.A. (NUREJ 10147359 · SEPREC 1199780/2026 QR 9W29XVMAN6), BANCO BISA S.A. (SEPREC 1199706/2026 QR 6MN94L5MM5) Y AV FIRME 131/2026 — Y SOLICITA DECLARACIÓN Y CONFESIÓN JUDICIAL PROVOCADA (ARTS. 150.4, 157, 158 Y 161 CPC) CON TRASLADO PROBATORIO RECÍPROCO.<br/>"
            "IV. EXIGE EXCLUSIÓN DEFINITIVA DEL SOCIO CUOTISTA (10191502-2 Y 10191502-1), AUTO INTERLOCUTORIO MOTIVADO Y FORMULA RECURSO DE REPOSICIÓN BAJO ALTERNATIVA DE APELACIÓN Y ALZADA (ARTS. 253, 254, 259, 260 Y COMPULSA ART. 279 CPC). OTROSÍES.-"
        ),
        "sections": [
            ("I. COMPARECENCIA SOCIETARIA DIFERENCIADA (EMPRESA DEMANDADA Y SOCIO CUOTISTA AD CAUTELAM)",
             "<p><strong>1. DR. IGNACIO PASTOR TAPIA VARGAS</strong>, mayor de edad, hábil por derecho, con C.I. N° <strong>1115682 CH.</strong>, compareciendo exclusivamente <em>ad cautelam</em> en su única calidad real de <strong>SOCIO CUOTISTA NO ADMINISTRADOR</strong> de la sociedad comercial <strong>VASER LIPO CENTER S.R.L.</strong>, para oponer y demostrar la <strong>FALTA ABSOLUTA DE LEGITIMACIÓN PASIVA E IMPERSONERÍA JURÍDICA</strong> y exigir su exclusión inmediata y definitiva tanto del cuaderno principal (<strong>NUREJ 10191502-2</strong>) como de toda medida cautelar (<strong>NUREJ 10191502-1</strong>) y expediente base (<strong>NUREJ 10191502</strong>).</p>"
             "<p><strong>2. LIC. MARVIN GILMAR MEDRANO CHAMOSO</strong> (C.I. N° <strong>12740296</strong>), en calidad de único <strong>Representante Legal inscrito y vigente</strong> de <strong>VASER LIPO CENTER S.R.L.</strong> (<code>NIT/SEPREC 183728027</code> · Poder N° <code>224/2026</code> QR SINPLU <code>F37moRvsfJC2</code> · Cert. SEPREC N° <code>1176350/2026</code> QR <code>GX5X12Y891</code>), quien ratifica expresamente que la entidad jurídica demandada jamás fue legalmente citada en la persona de su representante legal inscrito, viciando de nulidad absoluta todo lo obrado.</p>"),
            ("II. «TODO ES EMPRESA VASER LIPO CENTER S.R.L.» — INEXISTENCIA DE RELACIÓN JURÍDICA PERSONAL DEL SOCIO CUOTISTA",
             "<p><strong>1. Naturaleza Íntegramente Empresarial de los Hechos Demandados:</strong> La propia demanda ordinaria de comprobación de contrato verbal y resolución interpuesta por <strong>María Valentina Gonzales Ugarte</strong> está dirigida contra la <strong>CLÍNICA VASER LIPO CENTER S.R.L.</strong> respecto de servicios médicos/estéticos prestados en las instalaciones comerciales de la sociedad (<em>Av. Colón N° 526, Edificio VASER LIPO CENTER</em>). Conforme al <strong>Certificado de Actualización de Matrícula SEPREC N° 1176350/2026</strong> (QR <code>GX5X12Y891</code>), el objeto social legalmente inscrito de <strong>VASER LIPO CENTER S.R.L.</strong> es precisamente <strong><em>«SERVICIO DE SALUD EN CLINICA»</em></strong>, con personalidad jurídica propia, distinta e independiente de la de sus socios (<strong>Arts. 125, 133 y 195 del Código de Comercio</strong>) y patrimonio propio constituido por un Capital Suscrito de <strong>Bs. 1.355.200,00</strong>.</p>"
             "<p><strong>2. Calidad Exclusiva de Socio Cuotista No Administrador (Art. 195 C.Com.):</strong> En una Sociedad de Responsabilidad Limitada (S.R.L.), el <strong>Art. 195 del Código de Comercio</strong> establece con carácter imperativo y de orden público que <strong>la responsabilidad de los socios se limita únicamente al monto de sus aportes</strong>, existiendo separación patrimonial absoluta entre la sociedad y el socio cuotista. El Dr. Ignacio Pastor Tapia Vargas <strong>NO es propietario unipersonal de la clínica, NO es administrador ni representante legal, y NO puede ser demandado ni obligado personalmente por supuestos contratos verbales, reclamos clínicos o resoluciones contra la persona jurídica VASER LIPO CENTER S.R.L.</strong></p>"
             "<p><strong>3. Jurisprudencia Constitucional y Cosa Juzgada Vinculante:</strong> Esta separación societaria inquebrantable ha sido ratificada en forma vinculante por la <strong>Sentencia Constitucional Plurinacional N° 0140/2019-S2</strong> y declarada con autoridad de Cosa Juzgada en el propio Distrito de Chuquisaca mediante el <strong>Auto de Vista Firme N° 131/2026 de 02 de septiembre de 2026</strong>, que prohíbe dirigir ejecuciones, citaciones o responsabilidades de <strong>VASER LIPO CENTER S.R.L.</strong> contra la persona natural o patrimonio personal del socio cuotista Dr. Ignacio Pastor Tapia Vargas.</p>"),
            ("III. IMPERSONERÍA JURÍDICA INSUBSANABLE Y PRUEBA PLENA DEL PUNTO FIJADO EN EL AUTO DE 11/11/2026",
             "<p><strong>1. Cadena Registral Continua e Ininterrumpida en SEPREC y SINPLU (Fe Pública Estatal QR):</strong> El Auto de 11/11/2026 fijó como punto de prueba acreditar que al <strong>16 de junio de 2026</strong> y al <strong>09 de octubre de 2026</strong> el Dr. Ignacio Pastor Tapia Vargas <strong>no era ni es representante legal de VASER LIPO CENTER S.R.L.</strong>, sino el Lic. Marvin Gilmar Medrano Chamoso. Dicha verdad material queda probada de manera <strong>plena, irrefutable y verificable en 3 segundos vía QR</strong> mediante los registros públicos del Estado Plurinacional de Bolivia:<br/>"
             "• <strong>Periodo anterior (2019 hasta 2026):</strong> El Representante Legal inscrito en SEPREC era <strong>Rolando Germán Tapia Vargas</strong> (C.I. 3625110 CH.), según <strong>Testimonio de Poder N° 149/2019</strong> y <strong>Certificado SEPREC N° 1063112/2026 (QR <code>P06LR4CPOY</code>)</strong>.<br/>"
             "• <strong>Periodo vigente (sucesión directa hasta el 31/05/2027):</strong> El único Representante Legal inscrito es el <strong>Lic. Marvin Gilmar Medrano Chamoso</strong> (C.I. 12740296), según <strong>Testimonio de Poder N° 224/2026 (QR DIRNOPLU/SINPLU <code>F37moRvsfJC2</code>)</strong> debidamente registrado en el <strong>Certificado de Actualización de Matrícula SEPREC N° 1176350/2026 de 22/09/2026 (QR <code>GX5X12Y891</code>)</strong>.</p>"
             "<p><strong>2. Nulidad Absoluta por Defectuosa Representación y Citación (Arts. 35, 52, 105, 106.I y 128.I num. 3 CPC):</strong> Queda demostrado matemáticamente que el Dr. Ignacio Pastor Tapia Vargas <strong>NUNCA ostentó la representación legal de VASER LIPO CENTER S.R.L.</strong> ni el 16/06/2026, ni el 09/10/2026, ni al instalarse la Audiencia Preliminar del 12/11/2026 donde el juzgado lo caratuló ilegalmente como «representante legal». Citar a una sociedad comercial en la persona de un socio cuotista sin mandato inscrito viola el <strong>Art. 35, Art. 52 y Art. 128.I num. 3 del CPC</strong> y el <strong>Art. 115.II de la CPE</strong>, generando nulidad absoluta insubsanable que corta el procedimiento respecto a la persona natural indebidamente vinculada y anula todo lo actuado sin citación válida a la empresa en la persona del <strong>Lic. Marvin Gilmar Medrano Chamoso</strong>.</p>"),
            ("IV. EJEMPLOS CONCRETOS DE IMPERSONERÍA JURÍDICA Y FALTA DE LEGITIMACIÓN PASIVA, PRUEBA TRASLADADA DEL PROPIO JUZGADO 7° CIVIL (BANCO GANADERO S.A. — NUREJ 10147359) Y DECLARACIÓN / CONFESIÓN JUDICIAL PROVOCADA",
             "<p><strong>1. Principio de Igualdad ante la Ley y Criterio Uniforme SEPREC dentro del Mismo Juzgado 7° Civil (Arts. 14.II, 115.II y 180.I CPE; Art. 150.4 CPC):</strong> Para demostrar que la impersonería jurídica y la falta de legitimación pasiva no son meras formalidades sino <strong>presupuestos procesales de orden público insubsanables</strong> que se acreditan exclusivamente mediante el Registro de Comercio (<strong>SEPREC</strong>) y el Sistema Notarial (<strong>SINPLU</strong>), invocamos y ofrecemos formalmente como <strong>EJEMPLOS PROBATORIOS CONCRETOS Y PRUEBA TRASLADADA</strong> los siguientes procesos vigentes en su propio despacho y en el Distrito Judicial de Chuquisaca:</p>"
             "<p><strong>• EJEMPLO 1 — PRUEBA TRASLADADA DIRECTA DEL PROPIO JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 7 DE SUCRE (BANCO GANADERO S.A. · NUREJ 10147359, Exp. N° 90/2023):</strong> En el mismo despacho a cargo de su probidad obra bajo <strong>Cargo SIREJ N° 18533324 (10/11/2026)</strong> el <strong>Certificado Específico SEPREC N° 1199780/2026 (50 págs. · QR estatal <code>9W29XVMAN6</code>)</strong>, el cual demuestra de modo irrefutable la <strong>impersonería jurídica absoluta</strong> de los ex-apoderados de Banco Ganadero S.A. por: (i) <strong>Pág. 40:</strong> revocatoria expresa del Poder N° 365/2020 inscrita el 20/05/2025 (11 meses antes del remate de 13/04/2026); (ii) <strong>Pág. 49:</strong> 722 días continuos sin actualización de la Matrícula 1028421024; y (iii) <strong>Págs. 23 y 36:</strong> requisito incumplido de firma conjunta copulativa «Y». <strong>Exigimos aplicación idéntica e indivisible de la fe pública del SEPREC:</strong> así como en el NUREJ 10147359 nadie puede actuar sin mandato vigente inscrito en SEPREC, en el presente NUREJ 10191502-2 tampoco puede atribuirse representación ni legitimación pasiva de <strong>VASER LIPO CENTER S.R.L.</strong> a quien el SEPREC demuestra que NO es representante legal sino únicamente socio cuotista. Solicitamos expresamente el <strong>traslado probatorio recíproco (Art. 150.4 CPC)</strong> entre el <strong>NUREJ 10147359</strong> y el <strong>NUREJ 10191502-2</strong>, de modo que la prueba, declaración, confesión y resolución emitida sobre fe pública SEPREC e impersonería en esta causa surta plena eficacia como <strong>prueba trasladada vinculante</strong> en el proceso <strong>Banco Ganadero S.A. (NUREJ 10147359 y NUREJ 10151264)</strong> y viceversa.</p>"
             "<p><strong>• EJEMPLO 2 — PRUEBA TRASLADADA DE LEGITIMACIÓN PASIVA SOCIETARIA (AUTO DE VISTA FIRME N° 131/2026 Y CONFESIÓN ESPONTÁNEA CARGO SIREJ N° 18529351 EN NUREJ 10209417):</strong> En la causa social NUREJ 10209417 (Cargo SIREJ N° 18529351 de 09/11/2026, pág. 1, párr. 2) la propia parte actora confesó espontáneamente (Art. 157.III CPC) la existencia diferenciada de <em>«la persona jurídica de su clínica y su representante legal»</em>, y el Tribunal Departamental mediante <strong>Auto de Vista Firme N° 131/2026 (02/09/2026)</strong> consagró con Cosa Juzgada la imposibilidad de confundir a <strong>VASER LIPO CENTER S.R.L.</strong> con el socio cuotista Dr. Ignacio Pastor Tapia Vargas (Art. 195 C.Com. y SCP 0140/2019-S2).</p>"
             "<p><strong>• EJEMPLO 3 — PRUEBA TRASLADADA BANCARIA DE IMPERSONERÍA REGISTRAL (BANCO BISA S.A. · NUREJ 10137920 Y 10137921):</strong> Acreditada mediante <strong>Certificado Específico SEPREC N° 1199706/2026 (QR <code>6MN94L5MM5</code>)</strong> que prueba baja registral y acefalía de representación inscrita en plaza Sucre, confirmando que la personería societaria se prueba única y exclusivamente con certificado SEPREC vigente.</p>"
             "<p><strong>2. Solicitud Expresa de Declaración y Confesión Judicial Provocada (Arts. 157, 158 y 161 CPC) con Eficacia de Prueba Trasladada:</strong> Al amparo de los Arts. 157, 158 y 161 del CPC, solicitamos que se cite y emplace a la demandante <strong>María Valentina Gonzales Ugarte</strong> —y se disponga por Secretaría la incorporación como <strong>Prueba Trasladada</strong> de los antecedentes del <strong>NUREJ 10147359 (Banco Ganadero S.A.)</strong> que cursan en su propio Juzgado 7° Civil— para que <strong>DECLARE Y CONFIESE expresamente</strong> sobre los siguientes puntos: <strong>1)</strong> Que los servicios estéticos y el supuesto contrato verbal se gestionaron en las instalaciones comerciales de la persona jurídica <strong>CLÍNICA VASER LIPO CENTER S.R.L.</strong> (Av. Colón N° 526, Edificio VASER LIPO CENTER) con participación de su personal (incluida la co-demandada Lorena Martínez); <strong>2)</strong> Que conoce que la titular comercial de la clínica es la sociedad <strong>VASER LIPO CENTER S.R.L.</strong> (NIT 183728027) y no una empresa unipersonal del Dr. Ignacio Pastor Tapia Vargas; <strong>3)</strong> Que jamás verificó ni acreditó mandato inscrito en SEPREC a favor del Dr. Ignacio Pastor Tapia Vargas para el 16/06/2026 ni el 09/10/2026; y <strong>4)</strong> Que se franquee testimonio/certificación de dicha declaración, confesión y del Auto Interlocutorio que se dicte para su incorporación como <strong>PRUEBA TRASLADADA RECÍPROCA</strong> en el expediente <strong>NUREJ 10147359 (Banco Ganadero S.A. — mismo Juzgado 7° Civil)</strong> y en el <strong>NUREJ 10151264 (Juzgado 14° Civil)</strong>.</p>"),
            ("V. CONSULTORA EXTERNA «APPLE TECHNOLOGY», VERIFICACIÓN MÓVIL QR Y CONSTATACIÓN EN VIVO EN SIREJ",
             "<p>La cadena registral SEPREC/SINPLU (<code>GX5X12Y891</code>, <code>P06LR4CPOY</code>, <code>F37moRvsfJC2</code>), la prueba trasladada de Banco Ganadero S.A. (<code>apple-technology.com/10147359.html</code> · <code>SEPREC 9W29XVMAN6</code>) y Banco BISA S.A. (<code>apple-technology.com/10137920.html</code> · <code>SEPREC 6MN94L5MM5</code>), el Auto de Vista Firme N° 131/2026, los <strong>3 audios explicativos MP3</strong>, Google Drive y el Cuaderno Colab SHA-256 están disponibles desde <strong>cualquier teléfono celular</strong> escaneando los códigos QR hacia <code>https://apple-technology.com/10191502-2.html</code>, bajo custodia de la Consultora Externa Tecnológica <strong>APPLE TECHNOLOGY</strong> (Folio <code>AT-MX-SOP-2026-1126</code>, consultora de <strong>VASER LIPO CENTER S.R.L.</strong>, <strong>EL CENTENIAL S.R.L.</strong> y <strong>CASA RED S.R.L.</strong>), con enlace directo al portal oficial <code>https://sirej.organojudicial.gob.bo</code> para constatación en vivo (Art. 78.I Ley N° 164 y Art. 148.III CPC).</p>"),
            ("VI. PETITORIO PRINCIPAL + CONFESIÓN PROVOCADA + PRUEBA TRASLADADA RECÍPROCA + REPOSICIÓN, APELACIÓN Y ALZADA",
             "<p>Por lo expuesto, solicitamos respetuosamente a su probidad dictar <strong>AUTO INTERLOCUTORIO EXPRESO Y MOTIVADO</strong> disponiendo:</p>"
             "<p><strong>1. DECLARAR PROBADA LA FALTA DE LEGITIMACIÓN PASIVA DEL SOCIO CUOTISTA:</strong> Reconocer que toda la relación jurídica alegada corresponde exclusivamente a la empresa <strong>VASER LIPO CENTER S.R.L.</strong> (NIT 183728027) y que el <strong>Dr. Ignacio Pastor Tapia Vargas</strong> es <strong>únicamente socio cuotista no administrador</strong> (Art. 195 C.Com., SCP 0140/2019-S2 y AV Firme 131/2026), disponiendo su <strong>exclusión inmediata y definitiva</strong> de la causa principal (<strong>NUREJ 10191502-2</strong>), cuaderno cautelar (<strong>10191502-1</strong>) y expediente base (<strong>10191502</strong>), con levantamiento de cualquier medida precautoria o anotación sobre su patrimonio personal.</p>"
             "<p><strong>2. DECLARAR PROBADA LA IMPERSONERÍA JURÍDICA Y NULIDAD ABSOLUTA DE OBRADOS:</strong> Al comprobarse con fe pública SEPREC/SINPLU que el Dr. Ignacio Pastor Tapia Vargas jamás fue representante legal ni al 16/06/2026 ni al 09/10/2026, anular todo lo actuado desde la citación defectuosa, dejar sin efecto la carátula errónea del Acta de 12/11/2026 y <strong>suspender la Audiencia Preliminar del 14/12/2026</strong>, ordenando que toda actuación futura contra la persona jurídica se entienda exclusivamente con su Representante Legal inscrito <strong>Lic. Marvin Gilmar Medrano Chamoso</strong>.</p>"
             "<p><strong>3. RECEPCIONAR DECLARACIÓN / CONFESIÓN PROVOCADA Y ORDENAR PRUEBA TRASLADADA RECÍPROCA (ARTS. 150.4, 157 Y 158 CPC):</strong> Admitir como <strong>Prueba Trasladada del propio Juzgado 7° Civil</strong> el Certificado SEPREC N° 1199780/2026 (QR <code>9W29XVMAN6</code>) y actuados de impersonería del proceso <strong>Banco Ganadero S.A. (NUREJ 10147359)</strong>, convocar a la demandante a <strong>declaración y confesión judicial provocada</strong> bajo los 4 puntos propuestos, y ordenar por Secretaría la extensión de <strong>copias legalizadas / testimonio de prueba trasladada recíproca</strong> de lo declarado, confesado y resuelto sobre fe pública SEPREC e impersonería para su inmediata incorporación en los procesos <strong>Banco Ganadero S.A. (NUREJ 10147359 y NUREJ 10151264)</strong>.</p>"
             "<p><strong>4. RECURSO DE REPOSICIÓN BAJO ALTERNATIVA DE APELACIÓN Y ALZADA (ARTS. 253, 254, 259 Y 260 CPC):</strong> Para el caso eventual de negativa, decreto evasivo o resolución adversa, dejamos expresamente interpuesto <strong>RECURSO DE REPOSICIÓN CON ALTERNATIVA DE APELACIÓN Y ALZADA</strong> ante la <strong>Sala Civil del Tribunal Departamental de Justicia de Chuquisaca</strong> (exigiendo concesión en <strong>EFECTO SUSPENSIVO / DEVOLUTIVO INMEDIATO</strong> conforme al <strong>Art. 260.I y II CPC</strong> por afectar la personería, legitimación pasiva y cortar el procedimiento respecto al socio cuotista, con reserva expresa de <strong>Recurso de Compulsa conforme al Art. 279 CPC</strong>).</p>"),
        ],
        "pruebas": [
            ("L-01", "Certificado de Actualización de Matrícula SEPREC N° 1176350/2026 (22/09/2026 · QR GX5X12Y891)", "Matrícula/NIT 183728027 · Vigente al 31/05/2027", "Prueba fe pública estatal: VASER LIPO CENTER S.R.L. tiene Capital Bs. 1.355.200, objeto «SERVICIO DE SALUD EN CLINICA» y único Rep. Legal Lic. Marvin Gilmar Medrano Chamoso.", "Verificable en 3 seg. QR SEPREC"),
            ("L-02", "Testimonio de Poder N° 224/2026 (QR SINPLU F37moRvsfJC2) y Certificado SEPREC N° 1063112/2026 (QR P06LR4CPOY · Poder 149/2019)", "Sucesión Registral Rolando Tapia &rarr; Marvin Medrano", "Prueba de plano el punto fijado en el Auto de 11/11/2026: ni el 16/06/2026 ni el 09/10/2026 el Dr. Ignacio Tapia fue representante legal.", "Fe Pública Estatal DIRNOPLU/SEPREC"),
            ("L-03", "Auto de Vista Firme N° 131/2026 (02/09/2026) y SCP 0140/2019-S2 (Art. 195 Código de Comercio)", "Cosa Juzgada Distrital y Precedente Constitucional", "Prohíbe confundir la persona jurídica VASER LIPO CENTER S.R.L. con el socio cuotista no administrador.", "Portal 10191502-2.html + Drive"),
            ("L-04", "Auto de 11/11/2026, Acta de Audiencia de 12/11/2026, Decreto 17/11/2026 y Cargos 18611724–18611726", "SIREJ NUREJ 10191502-2 / -1 / Base", "Evidencia la carátula ilegal que atribuye representación societaria al socio cuotista y la tramitación en indefensión.", "3 Audios AVA + Colab SHA-256"),
            ("L-05", "PRUEBA TRASLADADA DEL MISMO JUZGADO 7° CIVIL — Banco Ganadero S.A. (NUREJ 10147359 · Cert. SEPREC N° 1199780/2026 QR 9W29XVMAN6) y Banco BISA (SEPREC 1199706/2026 QR 6MN94L5MM5)", "Art. 150.4 CPC · Cargo 18533324 · Portal 10147359.html", "Ejemplo vinculante de impersonería por Poder 365/2020 revocado (Pág. 40) y 722 días matrícula caduca (Pág. 49) en el mismo Juzgado 7° Civil; se exige criterio uniforme SEPREC y traslado recíproco de la confesión provocada (Arts. 157–161 CPC).", "https://apple-technology.com/10147359.html"),
        ],
    },
]


def render_incident_html(inc: dict, signed: bool) -> str:
    qr_tds = "\n".join(
        f"""<td style="width:25%; text-align:center; vertical-align:top; border:0.8pt solid #000; padding:4.5pt;">
          <img src="{qr_uri(u)}" style="width:86pt; height:86pt;"/><br/>
          <strong style="font-size:8.6pt;">{html.escape(t)}</strong><br/>
          <span style="font-size:7.4pt; word-break:break-all;">{html.escape(u)}</span>
        </td>"""
        for t, u in QRS_VAL
    )
    sec_html = "\n".join(f"<h2>{html.escape(t)}</h2>\n{body}" for t, body in inc["sections"])
    p_rows = "\n".join(
        f"""<tr>
          <td style="width:8%; font-weight:bold; text-align:center;">{html.escape(c)}</td>
          <td style="width:30%;"><strong>{html.escape(t)}</strong><br/><span style="font-size:9pt;">{html.escape(s)}</span></td>
          <td style="width:44%;">{html.escape(d)}</td>
          <td style="width:18%; font-size:8.8pt;">{html.escape(h)}</td>
        </tr>"""
        for c, t, s, d, h in inc["pruebas"]
    )
    return f"""<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"/><style>
  @page {{ size: A4 portrait; margin: 45mm 25mm 25mm 25mm;
    @top-center {{ content: "{html.escape(inc['cintilla'])}"; font-family: "Times New Roman", Times, serif; font-size: 8.4pt; color: #222; border-bottom: 0.6pt solid #444; padding-bottom: 2mm; margin-bottom: 3mm; }}
    @bottom-center {{ content: counter(page); font-family: "Times New Roman", Times, serif; font-size: 11pt; color: #000; }}
  }}
  @page :first {{ margin: 50mm 25mm 25mm 25mm; @top-center {{ content: none; }} }}
  body {{ font-family: "Times New Roman", Times, serif; font-size: 12pt; line-height: 1.25; color: #000; text-align: justify; margin: 0; }}
  .box-top {{ border: 1.5pt solid #000; background: #ececec; padding: 5pt 8pt; text-align: center; font-weight: bold; font-size: 10.6pt; margin-bottom: 7pt; }}
  .dest {{ font-weight: bold; text-transform: uppercase; text-align: left; margin-bottom: 7pt; font-size: 11.6pt; }}
  .suma {{ margin-left: 26%; border-left: 2pt solid #000; padding-left: 7pt; font-weight: bold; font-size: 10.7pt; margin-bottom: 8pt; line-height: 1.19; }}
  h2 {{ background: #e5e5e5; border-left: 3pt solid #000; padding: 4pt 7pt; font-size: 10.9pt; text-transform: uppercase; margin: 9pt 0 5pt 0; page-break-after: avoid; }}
  p {{ margin: 0 0 5.5pt 0; }}
  table {{ width: 100%; border-collapse: collapse; margin: 5pt 0 7pt 0; font-size: 9.8pt; }}
  th, td {{ border: 0.8pt solid #000; padding: 4pt 5pt; vertical-align: top; }}
  th {{ background: #e2e2e2; text-align: left; font-weight: bold; }}
  .qr-table {{ page-break-inside: avoid; }}
  .firmas {{ width: 100%; border-collapse: collapse; margin-top: 12pt; page-break-inside: avoid; }}
  .firmas td {{ border: none; text-align: center; vertical-align: bottom; padding: 6pt 4pt 3pt 4pt; font-size: 9.6pt; }}
  .linea {{ border-top: 1pt solid #000; width: 92%; margin: 2pt auto 3pt auto; }}
</style></head><body>
  <div class="box-top">{html.escape(inc['box_top'])}</div>
  <div class="dest">{html.escape(inc['dest'])}</div>
  <div class="suma">{inc['suma']}</div>
  {sec_html}
  <h2>ANEXO QR — CÓDIGOS QR DE ACCESO MÓVIL DIRECTO (VERIFICACIÓN EN 3 SEGUNDOS)</h2>
  <table class="qr-table"><tr>{qr_tds}</tr></table>
  <h2>ANEXO PROBATORIO — INVENTARIO EXPLICADO DE PRUEBAS DOCUMENTALES Y REGISTROS ESTATALES</h2>
  <table><thead><tr><th>Cód.</th><th>Prueba / Documento</th><th>Qué Acredita en Derecho</th><th>Respaldo / QR</th></tr></thead><tbody>{p_rows}</tbody></table>
  <p><strong>OTROSÍ 1° (PRUEBA DOCUMENTAL Y DIGITAL).-</strong> Acompañamos y ofrecemos los Certificados SEPREC (<code>1176350/2026 QR GX5X12Y891</code> y <code>1063112/2026 QR P06LR4CPOY</code>), Testimonio de Poder N° <code>224/2026</code> (<code>QR SINPLU F37moRvsfJC2</code>), Auto de Vista Firme N° <code>131/2026</code>, piezas SIREJ de <code>11/11</code>, <code>12/11</code> y <code>17/11/2026</code>, Cargos <code>18611724–18611726</code> y acceso móvil QR en <code>https://apple-technology.com/10191502-2.html</code>.</p>
  <p><strong>OTROSÍ 2° (DOMICILIO PROCESAL TELEMÁTICO Y PATROCINIO).-</strong> Señalamos y ratificamos domicilio procesal telemático obligatorio en Plataforma SIREJ, Ciudadanía Digital <strong>C.I. 1115682</strong>, líneas <strong>WhatsApp +591 69674560</strong> y <strong>+591 76123237</strong> y patrocinio del <strong>Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG)</strong>.</p>
  <p style="text-align:center; font-weight:bold; margin-top:8pt;">Sucre, 02 de diciembre de 2026</p>
  <table class="firmas"><tr>{firmas_bloque(signed)}</tr></table>
</body></html>"""


def write_docx(inc: dict, out_docx: Path) -> None:
    doc = Document()
    for sec in doc.sections:
        sec.page_width = Cm(21.0); sec.page_height = Cm(29.7)
        sec.top_margin = Cm(4.8); sec.bottom_margin = Cm(2.5); sec.left_margin = Cm(2.5); sec.right_margin = Cm(2.5)
    clean = lambda s: re.sub(r"<[^>]+>", "", s.replace("<br/>", "\n").replace("</p><p>", "\n\n"))
    def add_p(txt, bold=False, size=12, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
        p = doc.add_paragraph(); p.alignment = align; p.paragraph_format.space_after = Pt(4)
        r = p.add_run(txt); r.font.name = "Times New Roman"; r.font.size = Pt(size); r.bold = bold; r.font.color.rgb = RGBColor(0,0,0)
    add_p(inc["box_top"], True, 11, WD_ALIGN_PARAGRAPH.CENTER)
    add_p(inc["dest"], True, 12, WD_ALIGN_PARAGRAPH.LEFT)
    add_p(clean(inc["suma"]), True, 11)
    for t, body in inc["sections"]:
        add_p(t, True, 12)
        add_p(clean(body))
    add_p("VI. CÓDIGOS QR DE ACCESO MÓVIL DIRECTO", True, 12)
    tbl_qr = doc.add_table(rows=1, cols=len(QRS_VAL)); tbl_qr.style = "Table Grid"
    with tempfile.TemporaryDirectory() as td:
        for i, (t, u) in enumerate(QRS_VAL):
            qp = save_qr_png(u, Path(td) / f"q_{i}.png")
            c = tbl_qr.cell(0, i); p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run().add_picture(str(qp), width=Cm(3.1))
            p2 = c.add_paragraph(); p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p2.add_run(f"{t}\n{u}"); r.font.name = "Times New Roman"; r.font.size = Pt(8)
    add_p("VII. INVENTARIO EXPLICADO DE PRUEBAS", True, 12)
    tbl = doc.add_table(rows=1 + len(inc["pruebas"]), cols=4); tbl.style = "Table Grid"
    for i, h in enumerate(["Cód.", "Prueba", "Qué Acredita", "Respaldo"]): tbl.cell(0, i).text = h
    for ri, (c, t, s, d, h) in enumerate(inc["pruebas"], 1):
        tbl.cell(ri, 0).text = c; tbl.cell(ri, 1).text = f"{t} ({s})"; tbl.cell(ri, 2).text = d; tbl.cell(ri, 3).text = h
    add_p("OTROSÍ 1°.- Se ofrecen y adjuntan pruebas SEPREC/SINPLU QR, SIREJ y https://apple-technology.com/10191502-2.html.\nOTROSÍ 2°.- Domicilio telemático SIREJ, C.I. 1115682, WhatsApp +591 69674560 / +591 76123237, Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG).")
    add_p("Sucre, 02 de diciembre de 2026", True, 12, WD_ALIGN_PARAGRAPH.CENTER)
    doc.save(str(out_docx))


manifest = []
with tempfile.TemporaryDirectory() as td:
    td = Path(td)
    for inc in INCIDENTS:
        out_clean = OUT_DIR / "PDF_A4_FIRMA_AUTOGRAFA" / f"{inc['slug']}_A4.pdf"
        out_signed = OUT_DIR / "PDF_A4_FIRMADOS_SIREJ_WEB" / f"{inc['slug']}_FIRMADO_SIREJ_A4.pdf"
        out_docx = OUT_DIR / "DOCX_EDITABLES" / f"{inc['slug']}.docx"

        for signed, dst in ((False, out_clean), (True, out_signed)):
            hp = td / f"{inc['slug']}_{'sig' if signed else 'cln'}.html"
            hp.write_text(render_incident_html(inc, signed), encoding="utf-8")
            subprocess.run([CHROME, "--headless=new", "--disable-gpu", "--no-sandbox", "--no-pdf-header-footer", f"--print-to-pdf={dst}", f"file://{hp}"], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)

        write_docx(inc, out_docx)
        # Verificar margen superior 50mm blanco puro en Pág. 1 y cero páginas en blanco
        n = len(PdfReader(str(out_clean)).pages)
        pref = td / inc["slug"][:20]
        subprocess.run(["pdftoppm", "-png", "-r", "100", str(out_clean), str(pref)], check=True)
        imgs = sorted(td.glob(f"{inc['slug'][:20]}-*.png"))
        im1 = np.array(Image.open(imgs[0]).convert("RGB"))
        top_lum = float(im1[:int(im1.shape[0] * (48.0 / 297.0))].mean())
        blanks = [i for i, p in enumerate(imgs, 1) if (np.array(Image.open(p).convert("RGB")).mean(axis=2) < 245).mean() < 0.002]
        assert top_lum >= 254.5 and not blanks, f"Falla visual: top_lum={top_lum}, blanks={blanks}"

        shutil.copy2(out_clean, RED_DIR / out_clean.name)
        manifest.append({
            "slug": inc["slug"],
            "pages": n,
            "top_lum": round(top_lum, 1),
            "pdf_autografa": str(out_clean),
            "pdf_firmado_sirej": str(out_signed),
            "pdf_carpeta_roja": str(RED_DIR / out_clean.name),
            "docx": str(out_docx),
        })
        print(f"  ✓ [{n} págs. | top_lum={top_lum:.1f}] {out_clean.name}")

(OUT_DIR / "manifest_valentina_2_incidentes.json").write_text(json.dumps(manifest, indent=2, ensure_ascii=False), encoding="utf-8")
print("\n=== 2 INCIDENTES VALENTINA + MICROSITIO QR 10191502-2 COMPLETADOS ===")
