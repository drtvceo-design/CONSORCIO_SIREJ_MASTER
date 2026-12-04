#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
construir_incidentes_nulidad_cuaderno_paralelo_sarah_10169733.py

Genera el paquete cripto-forense DEFINITIVO (estándar 01/12/2026 espejo de Carla 10209417)
del caso SARAH IRMA LOAYZA ROJAS (NUREJ legítimo 10169733 vs. código clonado inexistente
«1010169733» · Causa N° 63/2024 · idexpediente=391955 · 203 actuados SIREJ ·
Juzgado 3° del Trabajo idunidad=18010003 y Sala Social 1ª idunidad=18168005):

  1. Prueba Madre S-01 (extracción viva de los 203 actuados de idexpediente=391955,
     estado contradictorio «APELACION DE SENTENCIA» vs. Decreto 19/11 «ejecución de sentencia»,
     Sentencia real de 24/02/2025 vs. Planilla que cita «Sentencia N° 60/2024»,
     recepcionado=false en 203/203, idnotificacion=-999 en 203/203, actuadosexternos=0).
  2. Auditoría Forense de Piezas Faltantes, Anexos de Otrosíes y Duplicados SHA-256.
  3. INCIDENTE AUTÓNOMO DE NULIDAD POR DOBLE CUADERNO PROCESAL — JUZGADO 3° DEL TRABAJO
     (12 divergencias probadas, peaje inconstitucional Bs. 320.- «previo a la presentación de
     memoriales posteriores», cita de norma inexistente «art. 23 num. 7 CPC», falsas referencias
     a «Ministerio de la Presidencia» y «Ministerio de Gobierno», 6 Decretos «NUREJ: 10»,
     4 Autos en Blanco, clonado «1010169733» id=-999, deuda con huella Bs. 163.305 fs. 393-395
     y velo societario Art. 195 C.Com. / AV Firme 131/2026):
       - Carpeta Roja A4 + 01_POR_FIRMAR (limpio con espacio para firma autógrafa azul)
       - 02_FIRMADOS_LISTOS/ENVIO_SARAH_DOBLE_CUADERNO_10169733_01DIC2026/ (3 firmas nítidas <1.8 MB)
       - Word .docx editable
  4. INCIDENTE ESPEJO DE NULIDAD, SANEAMIENTO DE OFICIO Y CONMINATORIA DE REMISIÓN DEL AUTO N° 515
     — SALA SOCIAL Y ADMINISTRATIVA PRIMERA (Carpeta Roja A4 + Firmado SIREJ-WEB + .docx).
  5. DOSSIER CRIPTO-FORENSE DE 20 PRUEBAS REALES SHA-256 (S-01 a S-20, incluyendo el 5to Decreto
     «NUREJ: 10» de 18/11/2026 y la Pericia Documentoscópica): Unificado Carpeta Roja +
     2 Tomos < 1.8 MB listos para SIREJ-WEB.

Aislamiento estricto Juzgado 3° Laboral (cero mezcla con otros juzgados).
CERO envíos automáticos a SIREJ sin orden expresa.
"""

from __future__ import annotations

import base64
from collections import defaultdict
import hashlib
import html
import json
import os
import shutil
import subprocess
import unicodedata
from pathlib import Path

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm as DocxCm, Pt as DocxPt
import numpy as np
import pypdfium2 as pdfium
import qrcode
from PIL import Image, ImageOps
from pypdf import PdfReader
from scipy import ndimage

BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
POR_FIRMAR = BASE / "01_POR_FIRMAR" / "SARAH_LOAYZA_10169733_DOBLE_CUADERNO_PROCESAL_01DIC2026"
SYM_PF_DIR = POR_FIRMAR / "02_LEGAJO_20_PRUEBAS_ORIGINALES_SYMLINKS"

VAULT = BASE / "16_DOSSIER_NULIDAD_CUADERNO_PARALELO_SARAH_LOAYZA_10169733_01DIC2026"
SYM_DIR = VAULT / "01_ACOPIO_ORIGINAL_SYMLINKS_SHA256"
GRAY_DIR = VAULT / "02_LAMINAS_GRISES_A4_ALTO_CONTRASTE"
ZOOM_DIR = VAULT / "03_LAMINAS_ZOOM_PORTAL_HTML"
SIGS_DIR = VAULT / "04_FIRMAS_NITIDAS_SOCIETARIAS"
DOCX_DIR = VAULT / "05_WORD_DOCX_EDITABLES_CON_PRUEBAS_Y_FIRMAS"
HTML_DIR = VAULT / "06_HTML_FUENTE_IMPRESION_A4"

OUT_SIREJ = BASE / "02_FIRMADOS_LISTOS" / "ENVIO_SARAH_DOBLE_CUADERNO_10169733_01DIC2026"
OUT_SIREJ_LEGACY = BASE / "02_FIRMADOS_LISTOS" / "ENVIO_SARAH_10169733_01DIC2026"
RED_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
CHROME_BIN = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"

for d in (
    POR_FIRMAR, SYM_PF_DIR, VAULT, SYM_DIR, GRAY_DIR, ZOOM_DIR,
    SIGS_DIR, DOCX_DIR, HTML_DIR, OUT_SIREJ, OUT_SIREJ_LEGACY, RED_DIR,
):
    d.mkdir(parents=True, exist_ok=True)


def sha256_file(p: Path) -> str:
    h = hashlib.sha256()
    with p.open("rb") as f:
        for b in iter(lambda: f.read(65536), b""):
            h.update(b)
    return h.hexdigest()


def b64_img(p: Path, mime: str = "image/png") -> str:
    return f"data:{mime};base64," + base64.b64encode(p.read_bytes()).decode("ascii")


def clean_signature_cc(src: Path, dst: Path, min_cc_pixels: int = 80) -> Path:
    im = Image.open(src).convert("RGBA")
    arr = np.array(im, dtype=np.uint8)
    lum = (0.299 * arr[:, :, 0] + 0.587 * arr[:, :, 1] + 0.114 * arr[:, :, 2]).astype(np.uint8)
    ink = (lum < 225) & (arr[:, :, 3] >= 30)
    if min_cc_pixels > 0:
        labeled, nfeat = ndimage.label(ink)
        if nfeat > 0:
            sizes = ndimage.sum(ink, labeled, range(1, nfeat + 1))
            keep = np.where(sizes >= min_cc_pixels)[0] + 1
            ink = np.isin(labeled, keep)
    dark = np.clip((lum.astype(np.float32) * 0.22), 0, 255).astype(np.uint8)
    out = np.zeros_like(arr)
    out[:, :, 0] = np.where(ink, dark, 255)
    out[:, :, 1] = np.where(ink, dark, 255)
    out[:, :, 2] = np.where(ink, dark, 255)
    out[:, :, 3] = np.where(ink, 255, 0)
    ys, xs = np.where(ink)
    if len(xs) > 0 and len(ys) > 0:
        x0, x1 = max(0, int(xs.min()) - 8), min(out.shape[1], int(xs.max()) + 8)
        y0, y1 = max(0, int(ys.min()) - 8), min(out.shape[0], int(ys.max()) + 8)
        out = out[y0:y1, x0:x1]
    Image.fromarray(out, mode="RGBA").save(dst, format="PNG", optimize=True)
    return dst


def make_qr_png(text: str, dst: Path) -> Path:
    qr = qrcode.QRCode(version=2, error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=8, border=2)
    qr.add_data(text)
    qr.make(fit=True)
    qr.make_image(fill_color="black", back_color="white").convert("L").save(dst, format="PNG", optimize=True)
    return dst


def find_by_nfc_name(filename: str) -> Path:
    for root in (BASE, Path("/Users/kuchimac/Desktop")):
        for p in root.rglob("*"):
            if p.is_file() and unicodedata.normalize("NFC", p.name) == filename:
                return p.resolve()
    raise FileNotFoundError(f"No se encontró: {filename}")


def pdf_page_count(p: Path) -> int:
    if p.suffix.lower() != ".pdf":
        return 1
    try:
        return len(PdfReader(str(p)).pages)
    except Exception:
        doc = pdfium.PdfDocument(str(p))
        n = len(doc)
        doc.close()
        return n


def render_proof_plates(
    src: Path,
    page_1based: int,
    gray_dst: Path,
    zoom_dst: Path,
    gray_max_w: int = 920,
    gray_quality: int = 64,
) -> None:
    if src.suffix.lower() == ".pdf":
        doc = pdfium.PdfDocument(str(src))
        idx = max(0, min(len(doc) - 1, page_1based - 1))
        pil = doc[idx].render(scale=1.9).to_pil().convert("RGB")
        doc.close()
    else:
        pil = Image.open(src).convert("RGB")

    # Zoom nítido para Portal HTML
    w, h = pil.size
    max_w = 1240
    pil_z = pil.resize((max_w, int(h * max_w / w)), Image.Resampling.LANCZOS) if w > max_w else pil.copy()
    pil_z.save(zoom_dst, format="JPEG", quality=80, optimize=True)

    # Lámina escala de grises puro A4 de alto contraste optimizada para mantener Tomos I y II < 1.55 MB
    g = ImageOps.autocontrast(pil.convert("L"), cutoff=1)
    gw, gh = g.size
    if gw > gray_max_w:
        g = g.resize((gray_max_w, int(gh * gray_max_w / gw)), Image.Resampling.LANCZOS)
    g.save(gray_dst, format="JPEG", quality=gray_quality, optimize=True)


def chrome_html_to_pdf(html_path: Path, out_pdf: Path) -> dict:
    cmd = [
        CHROME_BIN,
        "--headless=new",
        "--disable-gpu",
        "--user-data-dir=/tmp/chrome_sarah_a4_profile_v2",
        "--no-pdf-header-footer",
        f"--print-to-pdf={out_pdf}",
        f"file://{html_path.resolve()}",
    ]
    subprocess.run(cmd, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    doc = pdfium.PdfDocument(str(out_pdf))
    n_pages = len(doc)
    blanks = []
    arr_p1 = np.array(doc[0].render(scale=1.5).to_pil().convert("L"))
    top_min = int(arr_p1[: int(arr_p1.shape[0] * 0.155), :].min())
    for i in range(n_pages):
        ap = np.array(doc[i].render(scale=0.8).to_pil().convert("L"))
        body = ap[int(ap.shape[0] * 0.17) : int(ap.shape[0] * 0.88), :]
        if (body < 240).sum() < 40:
            blanks.append(i + 1)
    doc.close()
    sz = out_pdf.stat().st_size
    b64_len = ((sz + 2) // 3) * 4
    return {
        "path": str(out_pdf),
        "pages": len(PdfReader(str(out_pdf)).pages),
        "bytes": sz,
        "mb": round(sz / (1024 * 1024), 3),
        "b64_len": b64_len,
        "sha256": sha256_file(out_pdf),
        "p1_top_band_min_lum": top_min,
        "blanks": blanks,
    }


def build_s01_extraccion_sirej_pdf(out_pdf: Path) -> Path:
    """Compila la Prueba Madre S-01 (2 págs. A4 B/N) con los 203 actuados reales de idexpediente=391955."""
    xhr_path = BASE / "04_EXPEDIENTES_SIREJ/02_LABORAL_CNS/10169733_Sarah_Lab3/capturas_vivas_20261129_142706/xhr_verificado_10169733_id_391955.json"
    xhr = json.loads(xhr_path.read_text(encoding="utf-8"))
    seg = xhr["xhr_raw"]["seguimiento"]
    eh = xhr["xhr_raw"]["expedientehilo"]
    partes = xhr["xhr_raw"]["partes"]
    ext = xhr["xhr_raw"].get("actuadosexternos", [])
    notifs = xhr["xhr_raw"].get("seguimientonotificacion", [])
    xhr_sha = sha256_file(xhr_path)

    key_indices = [1, 12, 25, 47, 57, 68, 88, 89, 94, 95, 105, 107, 124, 129, 134, 139, 155, 156, 164, 165, 168, 169, 177, 178, 183, 186, 187, 191, 194, 196, 198, 201, 203]
    rows_html = []
    for idx in key_indices:
        if 1 <= idx <= len(seg):
            r = seg[idx - 1]
            rows_html.append(
                f"<tr><td><strong>{idx:03d}</strong></td>"
                f"<td><code>{html.escape(str(r.get('fecha','')))}</code></td>"
                f"<td><code>{r.get('idseguimientoexpediente')}</code></td>"
                f"<td><code>{r.get('idactuado')}</code></td>"
                f"<td>{html.escape(str(r.get('actuado','')))}</td>"
                f"<td>{html.escape(str(r.get('codigousuario','')))}</td>"
                f"<td>{html.escape(str(r.get('unidad','')))} ({r.get('idunidad')})</td></tr>"
            )

    partes_txt = " | ".join(f"{p['nombre'].strip()} [{p['tipo']}, id={p['id']}]" for p in partes)
    s01_html = HTML_DIR / "S01_extraccion_viva_sirej_203_actuados_10169733.html"
    s01_html.write_text(f"""<!DOCTYPE html>
<html lang="es"><head><meta charset="UTF-8"><style>
@page {{ size: 210mm 297mm; margin: 22mm 16mm 18mm 16mm; }}
body {{ font-family: "Times New Roman", serif; font-size: 9.2pt; color: #000; background: #fff; margin: 0; }}
.hdr {{ border: 1.3pt solid #000; background: #efefef; padding: 6pt 8pt; text-align: center; margin-bottom: 7pt; }}
.hdr h1 {{ font-size: 11.4pt; margin: 0; text-transform: uppercase; }}
.hdr p {{ font-size: 8.6pt; margin: 2pt 0 0 0; }}
.meta {{ border: 0.8pt solid #222; background: #f9f9f9; padding: 5pt 7pt; margin-bottom: 7pt; font-size: 8.5pt; line-height: 1.32; }}
table {{ width: 100%; border-collapse: collapse; font-size: 7.7pt; line-height: 1.18; }}
th, td {{ border: 0.6pt solid #222; padding: 2.3pt 3.5pt; text-align: left; vertical-align: top; }}
th {{ background: #e2e2e2; font-weight: bold; text-transform: uppercase; }}
code {{ font-family: "Courier New", monospace; font-size: 7.5pt; }}
</style></head><body>
<div class="hdr">
  <h1>PRUEBA MADRE S-01 — EXTRACCIÓN CRIPTO-FORENSE OFICIAL SERVIDOR SIREJ CHUQUISACA (203 ACTUADOS)</h1>
  <p>Nodo: <code>ojsirejch.oj.gob.bo:8012</code> · NUREJ Legítimo: <strong>10169733</strong> · Causa N° 63/2024 · <code>idexpediente=391955</code> · SHA-256 XHR: <code>{xhr_sha[:32]}...</code></p>
</div>
<div class="meta">
  <strong>CABECERA OFICIAL DEL SERVIDOR (<code>expedientehilo</code>):</strong>
  <code>estado = "{html.escape(str(eh.get('estado','')).strip())}"</code> (CONTRADICE el Decreto de 19/11/2026 que afirma «ejecución de sentencia») ·
  <code>idunidad = {eh.get('idunidad')}</code> (Juzgado 3° Trabajo) · <code>idlugarsecundario = {eh.get('idlugarsecundario')}</code> · <code>idunidadseg = {eh.get('idunidadseg')}</code> ·
  <code>casillero = {eh.get('casillero')}</code> · <code>despacho = {eh.get('despacho')}</code> · <code>fechahoraregistro = {eh.get('fechahoraregistro')}</code>.<br/>
  <strong>INDICADORES FORENSES DE ANOMALÍA:</strong> Total <code>seguimiento = {len(seg)}</code> filas · <code>recepcionado = False</code> en <strong>{sum(1 for r in seg if not r.get('recepcionado'))}/{len(seg)}</strong> filas · <code>idnotificacion = -999</code> en <strong>{sum(1 for r in seg if r.get('idnotificacion') == -999)}/{len(seg)}</strong> filas · <code>actuadosexternos = {html.escape(json.dumps(ext))}</code> (<strong>CERO documentos externos</strong> pese a Cargos <code>18611679</code> y <code>06B</code>) · <code>seguimientonotificacion = {len(notifs)}</code> · Matrícula validada en servidor: <code>RPA 5571820JCSG</code>.<br/>
  <strong>TABLA PARTES REGISTRADA EN SERVIDOR:</strong> {html.escape(partes_txt)} (OMITE a <strong>VASER LIPO CENTER S.R.L.</strong> NIT/SEPREC 183728027 y a su único Rep. Legal <strong>Lic. Marvin Gilmar Medrano Chamoso</strong>).
</div>
<table>
  <thead><tr><th style="width:5%">N°</th><th style="width:16%">Fecha / Hora Servidor</th><th style="width:10%">idseg</th><th style="width:6%">idact</th><th style="width:28%">Actuado Oficial en SIREJ</th><th style="width:7%">Usr</th><th style="width:28%">Unidad Jurisdiccional</th></tr></thead>
  <tbody>{''.join(rows_html)}</tbody>
</table>
</body></html>""", encoding="utf-8")
    chrome_html_to_pdf(s01_html, out_pdf)
    return out_pdf


CSS_FORENSE_A4 = """
@page {
  size: 210mm 297mm;
  margin-top: 46mm;
  margin-bottom: 30mm;
  margin-left: 30mm;
  margin-right: 30mm;
  @top-center {
    content: "__CINTILLA__";
    font-family: "Times New Roman", Times, Georgia, serif;
    font-size: 8.6pt;
    color: #222222;
    vertical-align: bottom;
    border-bottom: 0.6pt solid #666666;
    padding-bottom: 2mm;
    margin-bottom: 3mm;
    width: 100%;
    text-align: center;
  }
  @bottom-center {
    content: counter(page);
    font-family: "Times New Roman", Times, Georgia, serif;
    font-size: 11pt;
    color: #000000;
    vertical-align: top;
    border-top: 0.6pt solid #888888;
    padding-top: 2.5mm;
    margin-top: 2mm;
    width: 100%;
  }
}
@page :first {
  margin-top: 50mm;
  margin-bottom: 30mm;
  margin-left: 30mm;
  margin-right: 30mm;
  @top-center { content: none; }
}
* { box-sizing: border-box; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
body {
  margin: 0; padding: 0;
  font-family: "Times New Roman", Times, Georgia, serif;
  font-size: 12.2pt; line-height: 1.38; color: #000000; background: #ffffff;
  text-align: justify; orphans: 3; widows: 3;
}
.nurej-box {
  border: 1.3pt solid #000000; background: #f2f2f2;
  padding: 6pt 10pt; margin: 0 0 9pt 0; text-align: center; page-break-inside: avoid;
}
.nurej-main { font-size: 12.8pt; font-weight: bold; text-transform: uppercase; margin: 0; }
.nurej-sub { font-size: 9.8pt; color: #222222; margin: 2pt 0 0 0; }
.destinatario {
  font-size: 12.4pt; font-weight: bold; text-transform: uppercase; text-align: left;
  margin: 8pt 0 7pt 0; page-break-after: avoid;
}
.qr-box {
  border: 1pt solid #111111; background: #f5f5f5; padding: 5.5pt 8pt; margin: 0 0 8pt 0;
  display: table; width: 100%; page-break-inside: avoid;
}
.suma-box {
  border: 0.9pt solid #333333; border-left: 3.5pt solid #000000; background: #f6f6f6;
  padding: 6.5pt 9.5pt; margin: 6pt 0 10pt 0; font-size: 11.1pt; line-height: 1.32;
}
.suma-title { font-weight: bold; text-transform: uppercase; text-decoration: underline; }
.titulo-sec {
  background: #eaeaea; border-left: 3.5pt solid #000000; border-bottom: 0.7pt solid #333333;
  padding: 4.5pt 8pt; margin: 11pt 0 6.5pt 0;
  font-size: 11.6pt; font-weight: bold; text-transform: uppercase; text-align: left;
  page-break-inside: avoid; page-break-after: avoid;
}
p { margin: 0 0 6.5pt 0; }
ol, ul { margin: 4pt 0 8pt 18pt; padding: 0; }
li { margin-bottom: 4.5pt; text-align: justify; }
table.forense {
  width: 100%; border-collapse: collapse; margin: 6pt 0 9pt 0; font-size: 9.4pt; line-height: 1.24;
}
table.forense th, table.forense td {
  border: 0.7pt solid #333333; padding: 3.8pt 5pt; text-align: left; vertical-align: top;
}
table.forense th { background: #e4e4e4; font-weight: bold; text-transform: uppercase; font-size: 8.9pt; }
code { font-family: "Courier New", Courier, monospace; font-size: 8.8pt; background: #efefef; padding: 0 2pt; }
.alerta-box {
  border: 0.9pt solid #222222; background: #f4f4f4; padding: 6pt 9pt; margin: 7pt 0 8pt 0;
  font-size: 11.1pt; page-break-inside: avoid;
}
.firmas-table { width: 100%; border-collapse: collapse; margin-top: 12pt; page-break-inside: avoid; }
.firmas-table td { width: 33.33%; text-align: center; vertical-align: bottom; padding: 2pt 4pt; border: none; }
.sig-img { height: 22mm; max-width: 44mm; object-fit: contain; display: block; margin: 0 auto 2pt auto; }
.sig-space { height: 22mm; }
.sig-line { border-top: 0.9pt solid #000000; padding-top: 3pt; font-size: 9.2pt; font-weight: bold; }
.sig-rol { font-size: 8.3pt; color: #222222; line-height: 1.18; }
"""


DIVERGENCIAS_12_DATA = [
    (
        "DIVERGENCIA 01<br/>Estado Informático Contradictorio «APELACION DE SENTENCIA» vs. «Ejecución» y Tabla PARTES",
        "La cabecera oficial del servidor <code>ojsirejch.oj.gob.bo:8012</code> (<code>idexpediente=391955</code>, <strong>Prueba S-01</strong>) registra <code>estado = «APELACION DE SENTENCIA»</code>, <code>idnotificacion = -999</code> y <code>recepcionado = false</code> en los 203 actuados. En <code>PARTES</code> (<strong>Prueba S-02</strong>) inscribe solo el rótulo comercial sin personería <code>CLINICA VASER LIPO CENTER</code> (id=1826929) e <code>IGNACIO PASTOR TAPIA VARGAS</code> (id=1826930), omitiendo a <code>VASER LIPO CENTER S.R.L.</code> y al <code>Lic. Marvin Medrano</code>.",
        "Contradictoriamente, el 4to Auto en Blanco de 16/10/2026 (<strong>S-12</strong>) y el 6to Decreto <code>NUREJ: 10</code> de 19/11/2026 (<strong>S-17</strong>) afirman <em>«la causa se encuentra en ejecución de sentencia»</em> y ordenan seguirla en <code>SIREJ Web</code>. Además, el Auto s/n de 15/09/2026 (<strong>S-07</strong>) ordenó pagar a <em>«Vaser Lipo Center S.R.L., a través de su representante legal»</em>, pero el 19/11/2026 (<strong>S-17</strong>) declara que <em>«Marvin Gilmar Medrano Chamos [sic] no es parte»</em>."
    ),
    (
        "DIVERGENCIA 02<br/>Planilla de fs. 394 con Sentencia Ajena de 2024 (vs. Sentencia Real 24/02/2025) y Supresión de Bs. 163.305,00",
        "En el servidor SIREJ la única Sentencia de esta causa se dictó el <strong>24-02-2025 09:58:01</strong> (Actuado N° [057], <code>idseg=15069372</code>, año <strong>2025</strong>). El 27-08-2026 (Actuado N° [107], <code>idseg=18219924</code>, usr=GGJJ0) se asienta <code>PLANILLA DE LIQUIDACION (-)</code> sin número.",
        "La Planilla física de <code>fs. 394</code> (<strong>Prueba S-05</strong>) invoca por superposición de plantilla una <strong>Sentencia ajena N° 60/2024</strong> (año 2024), fija <strong>Bs. 545.156,64</strong> (discordante incluso con los Bs. 545.156,63 del apremio de 16/10) y suprime el Reconocimiento de Deuda con huella de Sarah y Cecilia Loayza por <strong>Bs. 163.305,00</strong> (10/07/2024, <code>fs. 393–395</code>, radicado en <code>NUREJ 10215380</code>, <strong>S-06</strong>)."
    ),
    (
        "DIVERGENCIA 03<br/>1er Auto en Blanco (15/09/2026) y Secuestro >60 Días de la Alzada Concedida en Auto N° 515",
        "Actuado [124] (15-09-2026 11:00:25, <code>idseg=18297764</code>): <code>AUTO, (conminatoria de pago)</code> sin número. Actuado [139] (23-09-2026 12:27:02, <code>idseg=18336400</code>): <code>AUTO, (-)</code> sin número.",
        "En papel se emite el <strong>1er Auto en Blanco</strong> (<code>Auto N° [vacío]</code> de 15/09/2026, <strong>S-07</strong>). Además, pese a que el <code>Auto N° 515</code> de 23/09/2026 (<code>fs. 455–457v</code>) concedió apelación en efecto devolutivo y se pagaron recaudos el 30/09/2026 —confirmado por la propia Sala en el <strong>Auto N° 20/2026</strong> (<code>fs. 613–614</code>, <strong>S-11</strong>)— el Juzgado retiene el testimonio hace más de 60 días violando el plazo fatal de 24h del Art. 263.I CPC."
    ),
    (
        "DIVERGENCIA 04<br/>1er y 2do Decretos Mutilados «NUREJ: 10» (18/09 y 21/09/2026) en Sincronía de 17s con 10172236",
        "Actuado [129] (18-09-2026 09:15:36, <code>idseg=18315398</code>) y Actuado [134] (21-09-2026 09:45:16, <code>idseg=18322868</code>, dictado en ráfaga a solo <strong>17 segundos</strong> de <code>NUREJ 10172236</code>): <code>DECRETO (-)</code>.",
        "En el cuaderno físico (<strong>Prueba S-08</strong>) se emiten con encabezado amputado <code>NUREJ: 10 | CAUSA: [en blanco]</code> y frase inconclusa (<em>«Solo con resoluciones d...»</em>), repitiendo el patrón de 5 alteraciones de causa (<code>62/2024, 62/2014, 63/224, 70/2024, 63/2014</code>) y truncamiento a 7 dígitos (<code>1016933</code>) auditados en Pericia (<strong>S-20</strong>)."
    ),
    (
        "DIVERGENCIA 05<br/>2do y 3er Autos en Blanco (29/09/2026) y Clonación de 10 Dígitos «1010169733» (wssirej id: -999)",
        "Actuados [155] (29-09-2026 11:42:28, <code>idseg=18359586</code>: <code>COMPULSA (-)</code>) y [156] (11:59:06, <code>idseg=18359819</code>: <code>AUTO, (-)</code>). La consulta oficial al nodo <code>wssirej</code> (<strong>Prueba S-04</strong>) certifica que <code>1010169733</code> devuelve <strong><code>{\"id\": -999, \"idunidad\": -999}</code> (INEXISTENTE)</strong>.",
        "Emitidos con 16m 38s de diferencia fuera de Toma de Razón (<strong>S-09 y S-10</strong>): el primero sin número ni causa; el segundo <strong>clona el NUREJ a 10 dígitos («1010169733»)</strong>, cita fojas invertidas imposibles (<code>fs. 431-425</code>), impone multa sin cuantía y amenaza en su Punto 4 con denunciar al abogado ante el <strong>«Ministerio de la Presidencia» [sic]</strong>."
    ),
    (
        "DIVERGENCIA 06<br/>4to Auto en Blanco de Apremio (16/10/2026) Dictado 21 Días Antes de Volver de Sala y contra AV 131/2026",
        "Actuado [165] (05-10-2026): expediente recibido en Sala Social 1ª (18168005), donde permanece hasta el <strong>06-11-2026</strong> ([177–178]). Aun así, el 16-10-2026 09:08:48 ([169], <code>idseg=18434091</code>) el Juzgado 3° emite <code>AUTO, (Mandamiento de apremio)</code> sin número.",
        "<strong>4to Auto con Número en Blanco</strong> (<strong>Prueba S-12</strong>): librado 21 días antes de la devolución desde Sala ordenando apremio corporal a la <strong>Cárcel Pública de San Roque</strong> contra el socio cuotista <strong>Dr. Ignacio Tapia</strong> por Bs. 545.156,63, en abierta rebeldía contra la <code>Revocatoria 173/2022</code>, el <strong>Auto de Vista Firme N° 131/2026</strong> (Art. 195 C.Com., <strong>S-20</strong>) y su propio Auto de 15/09/2026 (<strong>S-07</strong>)."
    ),
    (
        "DIVERGENCIA 07<br/>Devolución Opaca sin Auto Publicado (06/11/2026) y Bloqueo de idlugarsecundario=-999",
        "Actuados [177] (06-11-2026 18:09:35, <code>EDM00</code>) y [178] (18:42:42, <code>DGCA1</code>, sincronía de <strong>9 segundos</strong> con <code>10172236</code>): devolución sin asentar ni publicar el Auto de Sala y apagando <code>idlugarsecundario = -999</code> / <code>listalugaressecundarios = []</code>.",
        "Impide al litigante acceder electrónicamente al contenido de la resolución superior y bloquea el envío por selector secundario hacia la Sala Social 1ª, consolidando la asimetría informática del expediente."
    ),
    (
        "DIVERGENCIA 08<br/>3er Decreto «NUREJ: 10» (10/11/2026): Peaje Inconstitucional de Bs. 320.-, Norma Inexistente y Confesión Escrita",
        "Actuado [187] (10-11-2026 15:43:12, <code>idseg=18534513</code>, usr=BVG00) tras Cargos <code>18528624</code> y <code>18533191</code>: <code>DECRETO (-)</code> con PDF interno descargado del servidor (<strong>Prueba S-13</strong>).",
        "Con encabezado <code>NUREJ: 10 | CAUSA: [vacío]</code>: (a) impone el <strong>peaje inconstitucional de Bs. 320.- «previo a la presentación de memoriales posteriores»</strong> (Arts. 24, 115 y 178 CPE); (b) invoca la norma inexistente <strong>«art. 23 numeral 7 del CPC»</strong>; (c) niega valor a los códigos QR contra el Art. 78 Ley 164; (d) suprime la apelación subsidiaria (Art. 254.V CPC); y (e) <strong>confiesa en Otrosí 3° que el socio cuotista no representa a la S.R.L.</strong>"
    ),
    (
        "DIVERGENCIA 09<br/>4to Decreto «NUREJ: 10» (12/11/2026): Falsa Observación al RPA en «Ministerio de Gobierno» [sic]",
        "Actuado [191] (12-11-2026 10:54:38, <code>idseg=18545487</code>, usr=BVG00): <code>DECRETO (-)</code> con PDF interno (<strong>Prueba S-14</strong>), pese a que el propio nodo SIREJ valida <code>expedientematricula: 5571820JCSG</code>.",
        "Con <code>NUREJ: 10 | CAUSA: [vacío]</code>, ordena proceder al desglose de <code>fs. 393–395</code> pero lo frena inventando que el RPA <code>5571820JCSG</code> <em>«no coincide con el registro en el Ministerio de Gobierno»</em> [sic — el RPA pertenece al Ministerio de Justicia y está vigente 2026–2032]."
    ),
    (
        "DIVERGENCIA 10<br/>5to Decreto «NUREJ: 10» (18/11/2026) Silenciando Credencial RPA y Pedido de Certificar «NUREJ: 10»",
        "Actuado [194] (17-11-2026 10:47:34, <code>Cargo 18563595</code>, PDF interno de 9 págs., <strong>Prueba S-15</strong>) acredita Credencial Original RPA y pide en Otrosí 2° certificar por qué salió <code>NUREJ: 10</code>. Actuado [196] (18-11 10:33:33, <code>idseg=18569918</code>): <code>DECRETO (-)</code>.",
        "<strong>5to Decreto Mutilado <code>NUREJ: 10</code></strong> (PDF interno <strong>Prueba S-16</strong>): en una sola línea (<em>«Con carácter previo el firmante por el demandado, acredite personería»</em>) silencia por completo la Credencial RPA cargada en SIREJ, bloquea el desglose de <code>fs. 393–395</code> y rehúsa certificar el error <code>NUREJ: 10</code>."
    ),
    (
        "DIVERGENCIA 11<br/>6to Decreto «NUREJ: 10» (19/11/2026): Manda a «SIREJ Web» y Expulsa al Único Rep. Legal SEPREC",
        "Actuado [198] (18-11-2026 11:28:44, <code>Cargo 18570637</code>: reingreso QR SEPREC/SINPLU) -> Actuado [201] (19-11-2026 15:10:37, <code>idseg=18577756</code>, usr=BVG00): <code>DECRETO, (-)</code> con PDF interno (<strong>Prueba S-17</strong>).",
        "<strong>6to Decreto Mutilado <code>NUREJ: 10</code></strong>: contradice el <code>estado: APELACION DE SENTENCIA</code> afirmando <em>«ejecución de sentencia»</em>, manda hacer seguimiento por <code>SIREJ Web</code> (donde invisibilizan escritos) y excluye al gerente inscrito en SEPREC declarando que <em>«Marvin Gilmar Medrano Chamos no es parte del proceso»</em>."
    ),
    (
        "DIVERGENCIA 12<br/>Invisibilización Total (actuadosexternos = 0) de los Envíos «18611679» y «06B» + 43 Sincronías y Salto 602",
        "Al corte vigente, <code>seguimiento</code> permanece congelado el 20-11-2026 ([203]) y el endpoint <code>actuadosexternos</code> devuelve <strong><code>[{\"idactuado\": 0}]</code></strong> (<strong>Prueba S-03</strong>). Se verifican además <strong>43 sincronías &lt;=180s</strong> con <code>10172236</code> y un salto de <strong>602 números</strong> en Toma de Razón del mismo Juzgado 3° (Auto 636/638 vs. Auto 34 en <code>10140091</code>).",
        "Oculta al 100% fuera de <code>ACTUADOS</code> y <code>DOCUMENTOS EXTERNOS</code> los dos comprobantes oficiales sellados emitidos por el propio sistema SIREJ (<strong>Prueba S-18</strong>): <strong>Cargo SIREJ-WEB N° <code>18611679</code></strong> (26/11/2026 21:09:01 en Sala Social 1ª) y <strong>Comprobante <code>06B</code></strong> (27/11/2026 13:57:09 en Juzgado 3°)."
    ),
]


def build_divergencias_table_html() -> str:
    rows = []
    for c0, c1, c2 in DIVERGENCIAS_12_DATA:
        rows.append(f"<tr><td><strong>{c0}</strong></td><td>{c1}</td><td>{c2}</td></tr>")
    return f"""
<table class="forense">
  <thead>
    <tr>
      <th style="width:22%;">Eje de Fractura</th>
      <th style="width:38%;">Carril A: Registro Oficial Servidor SIREJ (<code>idexpediente=391955</code> · 203 Actuados)</th>
      <th style="width:40%;">Carril B: Actuación Material Contradictoria en Cuaderno Físico Paralelo</th>
    </tr>
  </thead>
  <tbody>{''.join(rows)}</tbody>
</table>"""


def build_pruebas_index_table_html(pruebas: list[dict]) -> str:
    rows = []
    for p in pruebas:
        rows.append(
            f"<tr><td><strong>{p['codigo']}</strong></td>"
            f"<td>{html.escape(p['titulo'])}</td>"
            f"<td><code>{p['sha256'][:16]}...</code> ({p['paginas']} pág.)</td>"
            f"<td>{html.escape(p['valor_probatorio'])}</td></tr>"
        )
    return f"""
<table class="forense">
  <thead>
    <tr>
      <th style="width:8%;">Cód.</th>
      <th style="width:32%;">Pieza Documental / Informática Oficial</th>
      <th style="width:22%;">Huella SHA-256 / Págs.</th>
      <th style="width:38%;">Hecho Probado en el Incidente</th>
    </tr>
  </thead>
  <tbody>{''.join(rows)}</tbody>
</table>"""


def build_firmas_html(sigs_b64: dict[str, str] | None) -> str:
    def cell(key: str, nombre: str, rol: str) -> str:
        top = (
            f'<img class="sig-img" src="{sigs_b64[key]}" alt="Firma {nombre}" />'
            if sigs_b64 is not None
            else '<div class="sig-space"></div>'
        )
        return f"""<td>
      {top}
      <div class="sig-line">{nombre}</div>
      <div class="sig-rol">{rol}</div>
    </td>"""

    return f"""
<p style="text-align:center; font-weight:bold; margin-top:10pt;">Será Estricta Justicia.</p>
<p style="text-align:right; margin-bottom:6pt;">Sucre, 01 de diciembre de 2026.</p>
<table class="firmas-table">
  <tr>
    {cell("marvin", "LIC. MARVIN GILMAR MEDRANO CHAMOSO", "Representante Legal Exclusivo<br/>VASER LIPO CENTER S.R.L. (NIT/SEPREC 183728027)<br/>Poder N° 224/2026 · QR SINPLU F37moRvsfJC2")}
    {cell("tapia", "DR. IGNACIO PASTOR TAPIA VARGAS", "C.I. N° 1115682 Ch. · Comparecencia Ad Cautelam<br/>Reserva Expresa del Velo Societario<br/>(Art. 195 C.Com., Revoc. 173/2022 y AV 131/2026)")}
    {cell("abogado", "DR. JULIO CÉSAR SAAVEDRA GONZALES", "Abogado Patrocinante Habilitado<br/>Matrícula RPA N° 5571820JCSG (2026–2032)<br/>WhatsApp +591 69674560 · +591 76123237")}
  </tr>
</table>"""


EXORDIO_COMUN_HTML = """<p><strong>1. MARVIN GILMAR MEDRANO CHAMOSO</strong>, mayor de edad, hábil por derecho, con C.I. N° 12740296, obrando en mi condición acreditada de único <strong>Representante Legal vigente de la sociedad comercial empleadora «VASER LIPO CENTER S.R.L.»</strong> (Matrícula de Comercio SEPREC y NIT N° <strong>183728027</strong>, Certificado Oficial SEPREC N° 1176350/2026 con Código QR <strong>GX5X12Y891</strong> y Testimonio de Poder Especial N° 224/2026 con Código QR SINPLU <strong>F37moRvsfJC2</strong>, en sucesión registral al Poder N° 149/2019 Cert. QR <strong>PO6LR4CPOY</strong>, Art. 120 <em>in fine</em> CPT); y <strong>2. DR. IGNACIO PASTOR TAPIA VARGAS</strong>, con C.I. N° 1115682 Ch., compareciendo <strong>única y exclusivamente <em>ad cautelam</em> bajo reserva expresa e incondicional del velo societario y separación patrimonial del Artículo 195 del Código de Comercio, Escritura Pública de Revocatoria N° 173/2022 (DIRNOPLU N° 0273873), SCP 0140/2019-S2, SCP 0807/2017-S2, SCP 0684/2023-S4 y Cosa Juzgada del Auto de Vista Firme N° 131/2026 de 02 de septiembre de 2026</strong>, sin asumir jamás legitimación pasiva personal ni convalidar actuación alguna emitida bajo el código clonado inexistente <strong>«1010169733»</strong>, el encabezado truncado <strong>«NUREJ: 10»</strong> ni autos con número en blanco; ambos bajo el patrocinio profesional del <strong>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG vigente 2026–2032, validada en el propio servidor SIREJ y acreditada en original en Cargo N° 18563595)</strong>, dentro de la Causa Social N° 63/2024 seguida por Sarah Irma Loayza Rojas bajo el único <strong>NUREJ legítimo 10169733</strong> (prohibición expresa de apersonamiento en el código fantasma «1010169733»), ante Su Autoridad con todo respeto exponemos, probamos y pedimos:</p>"""


FUNDAMENTOS_COMUN_HTML = """
<div class="titulo-sec">I. FUNDAMENTOS CONSTITUCIONALES Y PROCESALES: PROHIBICIÓN ABSOLUTA DEL «DOBLE CUADERNO PROCESAL» Y PRIMACÍA JERÁRQUICA SOBRE EL CPT (ART. 410.II CPE)</div>

<p>Bajo el principio de supremacía constitucional y jerarquía normativa consagrado en los <strong>Artículos 410 Parágrafo II, 13.I, 14.IV, 23, 24, 48.IV, 52, 109.I, 115.I–II, 117.I, 119.I–II, 122, 123, 178.I, 180.I–II, 203 y 308.I de la Constitución Política del Estado</strong>, las garantías de orden público de la <strong>Ley N° 025 del Órgano Judicial (Arts. 10, 15 al 17, 94, 95 y 121)</strong>, del <strong>Código de Comercio (Arts. 5, 25, 29, 31, 36 al 52, 125, 127, 133, 165 y 195; Ley N° 1398 del SEPREC)</strong>, del <strong>Artículo 78.I de la Ley N° 164</strong> y <strong>Ley N° 1080</strong> se aplican con prelación obligatoria por encima del Decreto Ley preconstitucional N° 16896 (CPT), cuyo propio <strong>Artículo 252</strong> remite supletoriamente a las reglas de formación de expedientes, exhibición, alzada y nulidad del <strong>Código Procesal Civil (Ley N° 439)</strong>.</p>

<p>En el derecho positivo boliviano no existe figura lícita alguna denominada «doble cuaderno» o «cuaderno paralelo». El <strong>Artículo 99 de la Ley N° 439</strong> impone la formación de un <strong>expediente judicial único, indivisible, foliado y estrictamente cronológico</strong>, que debe guardar correspondencia biunívoca exacta con el Libro Diario, el Libro Copiador o de Tomas de Razón (<strong>Art. 95.I numerales 2 y 4 de la Ley N° 025</strong>) y la base de datos informática oficial revestida de presunción legal de autenticidad e integridad (<strong>Art. 121 de la Ley N° 025</strong>). Conforme a la doctrina vinculante de las Sentencias Constitucionales <strong>SC 1845/2004-R, SC 0731/2010-R, SCP 0450/2012 (cosa juzgada aparente), SCP 1662/2012, SCP 0427/2013, SCP 0114/2025-S2 (10/03/2025) y Auto Supremo N° 0007/2025 de la Sala Social del TSJ</strong>, la disociación material entre el servidor <code>SIREJ</code> y el soporte físico mediante un estado procesal contradictorio (<code>APELACION DE SENTENCIA</code> vs. <em>ejecución</em>), la clonación de un código NUREJ inexistente de diez dígitos (<code>1010169733</code>), seis decretos amputados a <code>NUREJ: 10</code>, cuatro autos con número en blanco fuera de Toma de Razón, un peaje pecuniario inconstitucional (<em>«previo a la presentación de memoriales posteriores»</em>) y la invisibilización total de ingresos electrónicos (<code>actuadosexternos = 0</code>) configura un <strong>vicio insubsanable de orden público</strong> no susceptible de preclusión ni convalidación (<strong>Arts. 5, 95.I, 105.II, 106.I, 107.II–III a contrario sensu, 226.II, 227 y 253.II CPC</strong>), revisable de oficio o por vía incidental en cualquier estado del proceso, incluida la fase de ejecución.</p>"""


AGRAVIOS_COMUN_HTML = """
<div class="titulo-sec">III. AGRAVIOS SUSTANCIALES CONSUMADOS MEDIANTE EL DOBLE CUADERNO: APREMIO ILEGAL EN SAN ROQUE, PEAJE INCONSTITUCIONAL DE BS. 320.-, FALSEDADES REGISTRALES Y FRAUDE EN PLANILLA</div>

<p>El doble cuaderno procesal demostrado en el Capítulo II ha sido empleado instrumentalmente para consumar cinco agravios directos e irreparables contra derechos fundamentales: <strong>Primero (Apremio Ilegal en San Roque contra el Socio Cuotista en Desacato a Cosa Juzgada):</strong> Pese a que en su propio Auto en Blanco de 15/09/2026 (<strong>Prueba S-07</strong>) la Jueza ordenó pagar a <em>«Vaser Lipo Center S.R.L., a través de su representante legal»</em> y en el Otrosí 3° del Decreto de 10/11/2026 (<strong>Prueba S-13</strong>) confesó por escrito que <em>«la condición de socio cuotista no otorga facultades de representación»</em>, el 16/10/2026 —veintiún días antes de que el expediente volviera de Sala Social 1ª— libró un <strong>4to Auto con Número en Blanco</strong> (<strong>S-12</strong>) ordenando <strong>Mandamiento de Apremio a la Cárcel Pública de San Roque</strong> contra el socio cuotista <strong>Dr. Ignacio Pastor Tapia Vargas</strong> (mandato revocado en 2022, E.P. N° 173/2022), en rebeldía frontal contra el <strong>Artículo 195 del Código de Comercio, SCP 0140/2019-S2 y el Auto de Vista Firme N° 131/2026 de 02/09/2026</strong> (<strong>S-20</strong>). <strong>Segundo (Clausura Inconstitucional de Ventanilla mediante Peaje de Bs. 320.- y Cita de Norma Inexistente):</strong> En el 3er Decreto <code>NUREJ: 10</code> de 10/11/2026 (<strong>S-13</strong>) se impone un <em>solve et repete</em> abrogado y violatorio de la gratuidad y acceso a la justicia (<strong>Arts. 14.IV, 24, 115.I y 178.I CPE; Art. 10 Ley N° 025</strong>) ordenando depositar Bs. 320.- <em>«previo a la presentación de memoriales posteriores»</em>, invocando un inexistente <strong>«art. 23 numeral 7 del CPC»</strong>, negando eficacia a los códigos QR (contra el Art. 78.I Ley N° 164 y SCP 0114/2025-S2) y suprimiendo la apelación subsidiaria (Art. 254.V CPC). <strong>Tercero (Falsedades Institucionales contra el Patrocinante y Expulsión del Rep. Legal SEPREC):</strong> En el Auto clonado <code>1010169733</code> (<strong>S-10</strong>) se amenaza con denunciar al abogado ante el «Ministerio de la Presidencia» [sic]; en el 4to Decreto <code>NUREJ: 10</code> de 12/11/2026 (<strong>S-14</strong>) se frena el desglose de fs. 393–395 inventando falla del RPA en el «Ministerio de Gobierno» [sic]; en el 5to Decreto <code>NUREJ: 10</code> de 18/11 (<strong>S-16</strong>) se silencia la Credencial Original RPA presentada el 17/11 (<strong>S-15</strong>); y en el 6to Decreto <code>NUREJ: 10</code> de 19/11 (<strong>S-17</strong>) se expulsa al único Gerente inscrito en SEPREC (<strong>S-19</strong>). <strong>Cuarto (Fraude en Planilla de fs. 394 y Retención del Desglose de Deuda Líquida por Bs. 163.305,00):</strong> La Planilla de 27/08/2026 (<strong>S-05</strong>) invoca una <strong>Sentencia ajena N° 60/2024</strong> (cuando en SIREJ la sentencia de esta causa es de <strong>24/02/2025</strong>, Actuado [057]), arroja suma discordante con el apremio (<code>.64</code> vs. <code>.63</code>) y oculta el Reconocimiento de Deuda con impresión dactilar de Sarah y Cecilia Loayza por <strong>Bs. 163.305,00</strong> cursante a <code>fs. 393–395</code> (radicado en <code>NUREJ 10215380</code>, <strong>S-06</strong>). <strong>Quinto (Secuestro >60 Días de Alzada del Auto N° 515 e Invisibilización de Cargos 18611679 y 06B):</strong> Pese a recaudos cubiertos el 30/09/2026 confirmados en el <strong>Auto N° 20/2026</strong> (<strong>S-11</strong>), se incumple el plazo fatal de 24h del Art. 263.I CPC y se borran de <code>actuadosexternos</code> los dos envíos telemáticos oficiales (<strong>S-03 y S-18</strong>).</p>"""


def build_memorial_html(
    *,
    is_sala: bool,
    qr_b64: str,
    sigs_b64: dict[str, str] | None,
    pruebas: list[dict],
    xhr_sha: str,
) -> str:
    if not is_sala:
        cintilla = "NUREJ LEGÍTIMO: 10169733 (CAUSA 63/2024 · IDEXPEDIENTE 391955) — INCIDENTE NULIDAD DOBLE CUADERNO | JUZGADO 3° TRABAJO"
        nurej_main = "NUREJ LEGÍTIMO: 10169733 · CAUSA SOCIAL N° 63/2024 (IDEXPEDIENTE SIREJ: 391955)"
        nurej_sub = "Demandante: Sarah Irma Loayza Rojas · Incidente Autónomo de Nulidad Absoluta por Doble Cuaderno Procesal (Cruce de los 203 Actuados del Servidor SIREJ vs. Cuaderno Físico, Código Clonado «1010169733» y 6 Decretos «NUREJ: 10»)"
        destinatario = "SEÑORA JUEZA DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE - CHUQUISACA).-"
        suma = (
            "1. PROMUEVE INCIDENTE AUTÓNOMO DE NULIDAD ABSOLUTA DE OBRADOS EN CUALQUIER ESTADO DEL PROCESO POR DOBLE CUADERNO PROCESAL "
            "(FRACTURA DE UNICIDAD ENTRE LOS 203 ACTUADOS DEL SERVIDOR SIREJ IDEXPEDIENTE=391955 Y EL CUADERNO FÍSICO: ESTADO CONTRADICTORIO «APELACION DE SENTENCIA», "
            "CÓDIGO CLONADO INEXISTENTE DE 10 DÍGITOS «1010169733» WSSIREJ ID:-999, SEIS DECRETOS MUTILADOS «NUREJ: 10», CUATRO AUTOS CON NÚMERO EN BLANCO, "
            "PLANILLA CON SENTENCIA AJENA N° 60/2024 VS. SENTENCIA REAL DE 24/02/2025 E INVISIBILIZACIÓN TOTAL DE ENVÍOS SIREJ-WEB 18611679 Y 06B); "
            "2. IMPUGNA EL PEAJE INCONSTITUCIONAL DE BS. 320.- «PREVIO A LA PRESENTACIÓN DE MEMORIALES POSTERIORES» Y LA CITA DE NORMA INEXISTENTE «ART. 23 NUM. 7 CPC» (DECRETO 10/11), "
            "ASÍ COMO LAS FALSAS OBSERVACIONES DE «MINISTERIO DE LA PRESIDENCIA» Y «MINISTERIO DE GOBIERNO»; "
            "3. EXIGE ALTA EN «PARTES» DE «VASER LIPO CENTER S.R.L.» Y SU ÚNICO REP. LEGAL LIC. MARVIN MEDRANO (PODER 224/2026 QR), NULIDAD DEL APREMIO EN BLANCO DE 16/10/2026 "
            "(ART. 195 C.COM., REVOC. 173/2022 Y AV FIRME 131/2026), DESGLOSE INMEDIATO DE FS. 393–395 (DEUDA BS. 163.305,00) Y ELEVACIÓN EN 24H DEL TESTIMONIO DEL AUTO N° 515; "
            "4. EXIGE AUTO INTERLOCUTORIO NUMERADO Y MOTIVADO (ARTS. 210–211 CPC), SUSPENSIÓN PROVISIONAL DE APREMIO (ART. 400.II CPC) Y FORMULA EN SUBSIDIO REPOSICIÓN CON APELACIÓN EN EFECTO DEVOLUTIVO INMEDIATO.— OTROSÍES 1° AL 4°."
        )
        petitorio = """
<ol>
  <li><strong>ADMITIR Y RESOLVER MEDIANTE AUTO INTERLOCUTORIO EXPRESO, NUMERADO EN EL LIBRO DE TOMAS DE RAZÓN Y DEBIDAMENTE MOTIVADO (ARTS. 210 Y 211 CPC; PROHIBIDO SIMPLE DECRETO EVASIVO O ENCABEZADO «NUREJ: 10»)</strong>, declarando <strong>PROBADO EL INCIDENTE AUTÓNOMO DE NULIDAD ABSOLUTA DE OBRADOS POR DOBLE CUADERNO PROCESAL</strong> (Arts. 99, 100, 105.II, 106.I y 107.III a contrario sensu CPC por remisión del Art. 252 CPT; Arts. 17.I, 94, 95 y 121 Ley N° 025), <strong>ANULANDO Y DEJANDO SIN VALOR LEGAL:</strong> (a) los seis (6) decretos mutilados a <code>NUREJ: 10 | CAUSA: [vacío]</code> (18/09, 21/09, 10/11 —incluido el peaje inconstitucional de Bs. 320.- y la cita inexistente del art. 23 num. 7 CPC—, 12/11, 18/11 y 19/11/2026); (b) los cuatro (4) Autos con Número en Blanco (15/09, 29/09 x2 —incluido el código clonado inexistente <code>1010169733</code>— y el Auto en blanco de Mandamiento de Apremio de 16/10/2026 dictado 21 días antes de la devolución desde Sala); y (c) la Planilla viciada de <code>fs. 394</code> que cita una Sentencia ajena N° 60/2024 omitiendo la deuda con huella de Bs. 163.305,00.</li>
  <li><strong>ORDENAR EN EL DÍA LA RECTIFICACIÓN DE TABLA «PARTES» Y DE CABECERA EN SIREJ (<code>idexpediente=391955</code>):</strong> (a) incorporar a la única razón social empleadora <strong>VASER LIPO CENTER S.R.L.</strong> (NIT/SEPREC N° 183728027, QR <code>GX5X12Y891</code>) representada únicamente por el <strong>Lic. Marvin Gilmar Medrano Chamoso</strong> (Poder N° 224/2026, QR <code>F37moRvsfJC2</code>); (b) excluir definitivamente de toda ejecución o apremio personal al socio cuotista <strong>Dr. Ignacio Pastor Tapia Vargas</strong> en acatamiento de la Cosa Juzgada del <strong>Auto de Vista Firme N° 131/2026</strong>, <strong>Art. 195 C.Com.</strong>, <code>Revocatoria N° 173/2022</code> y <code>SCP 0140/2019-S2</code>, dejando sin efecto todo mandamiento de apremio librado o pendiente; y (c) sanear la contradicción entre <code>estado: APELACION DE SENTENCIA</code> y los proveídos de ejecución.</li>
  <li><strong>ORDENAR POR SECRETARÍA EN EL TÉRMINO FATAL DE 24 HORAS:</strong> (a) el volcado íntegro a <code>ACTUADOS</code> y <code>DOCUMENTOS EXTERNOS</code> de los envíos oficiales invisibilizados (<code>Cargo SIREJ-WEB N° 18611679</code> de 26/11 y <code>Comprobante 06B</code> de 27/11); (b) la entrega material inmediata del desglose y fotocopias legalizadas de <code>fs. 393–395</code> (Reconocimiento de Deuda con huella por Bs. 163.305,00, <code>NUREJ 10215380</code>) ya ordenado el 12/11 y cumplido con Credencial Original RPA en <code>Cargo 18563595</code>; (c) la elevación en 24h a la Sala Social 1ª del testimonio completo de la apelación en efecto devolutivo concedida en el <strong>Auto N° 515</strong> (recaudos pagados el 30/09/2026 confirmados en el <strong>Auto N° 20/2026</strong>, Art. 263.I CPC); y (d) Certificación literal del Libro de Tomas de Razón 2026 más informe técnico de Jefatura Informática del TDJ sobre los 6 decretos <code>NUREJ: 10</code> y el código clonado <code>1010169733</code>.</li>
  <li><strong>SUSPENSIÓN PROVISIONAL Y RECURSOS SUBSIDIARIOS (ARTS. 253, 254, 259.2, 260.I–II Y 400.II CPC):</strong> Disponer la abstención inmediata de todo acto coactivo o mandamiento de apremio mientras se sustancia la nulidad y falsedad denunciada; y para el negado supuesto de decreto evasivo («estese») o negativa total o parcial, dejamos interpuesto desde ahora <strong>RECURSO DE REPOSICIÓN ATEMPORAL BAJO ALTERNATIVA DE APELACIÓN EN EL EFECTO DEVOLUTIVO INMEDIATO</strong> ante la Sala Social y Administrativa Primera, con protesta formal de Compulsa (Art. 279 CPC).</li>
</ol>"""
    else:
        cintilla = "NUREJ: 10169733 (CAUSA 63/2024 · QUEJA SIREJ-WEB 18611679 · AUTO 20/2026) — INCIDENTE ESPEJO DOBLE CUADERNO | SALA SOCIAL 1ª"
        nurej_main = "NUREJ LEGÍTIMO: 10169733 · PREVENCIÓN SALA SOCIAL 1ª (AUTO N° 20/2026 FS. 613–614 · QUEJA SIREJ-WEB 18611679)"
        nurej_sub = "Demandante: Sarah Irma Loayza Rojas · Incidente Espejo de Nulidad por Doble Cuaderno Procesal, Saneamiento de Oficio (Art. 17.I LOJ), Ejecución de Elevación del Auto N° 515 (Art. 281.II CPC) y Aplicación en Espejo del AV Firme N° 131/2026"
        destinatario = "SEÑORES PRESIDENTE Y VOCALES DE LA SALA SOCIAL Y ADMINISTRATIVA PRIMERA DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA (SUCRE).-"
        suma = (
            "1. EN VÍA DE CONTROL JERÁRQUICO Y SANEAMIENTO DE OFICIO SOBRE LA PREVENCIÓN ABIERTA (AUTO N° 20/2026 FS. 613–614 Y QUEJA DIRECTA SIREJ-WEB N° 18611679 DE 26/11/2026), "
            "PROMUEVE INCIDENTE ESPEJO DE NULIDAD ABSOLUTA POR DOBLE CUADERNO PROCESAL DEMOSTRADO EN LOS 203 ACTUADOS DEL SERVIDOR SIREJ (ESTADO CONTRADICTORIO «APELACION DE SENTENCIA», "
            "CÓDIGO CLONADO INEXISTENTE «1010169733» ID:-999, 6 DECRETOS «NUREJ: 10», PEAJE INCONSTITUCIONAL DE BS. 320.- «PREVIO A LA PRESENTACIÓN DE MEMORIALES POSTERIORES», "
            "4 AUTOS EN BLANCO Y PLANILLA CON SENTENCIA AJENA N° 60/2024 VS. SENTENCIA REAL DE 24/02/2025); "
            "2. DENUNCIA LA INVISIBILIZACIÓN EN ESTA PROPIA SALA DEL CARGO SIREJ-WEB N° 18611679 (DOCUMENTOS EXTERNOS = 0) Y EL SECUESTRO >60 DÍAS DEL TESTIMONIO DEL AUTO N° 515 "
            "PESE A RECAUDOS PAGADOS EL 30/09/2026, SOLICITANDO CONMINATORIA EN EL DÍA (ARTS. 263.I Y 281.II CPC); "
            "3. PIDE APLICACIÓN EN ESPEJO DE LA COSA JUZGADA DEL AUTO DE VISTA FIRME N° 131/2026 (ART. 195 C.COM.) ANULANDO EL APREMIO EN BLANCO DE 16/10/2026 Y RESTITUYENDO AL REP. LEGAL SEPREC "
            "LIC. MARVIN MEDRANO, CON MEDIDA PRECAUTORIA INMEDIATA DE ABSTENCIÓN DE APREMIO.— OTROSÍES 1° AL 4°."
        )
        petitorio = """
<ol>
  <li><strong>ORDENAR POR SECRETARÍA DE CÁMARA EL INMEDIATO VOLCADO A «ACTUADOS» Y PASE A VOCAL RELATOR</strong> del <strong>Cargo Oficial SIREJ-WEB N° <code>18611679</code></strong> (presentado el 26/11/2026 a hrs. 21:09:01 ante esta Sala unidad <code>18168005</code> y hoy invisibilizado en <code>actuadosexternos = 0</code>) conjuntamente con el presente Incidente Espejo y el Dossier de 20 Pruebas <code>SHA-256</code>, disponiendo asimismo la publicación íntegra en SIREJ de los actuados omitidos en la devolución del 06/11/2026.</li>
  <li><strong>CONMINAR EN EL DÍA BAJO APERCIBIMIENTO DE LEY AL JUZGADO 3° DEL TRABAJO (ARTS. 263.I Y 281.II CPC)</strong> a remitir dentro del plazo fatal de veinticuatro (24) horas el Testimonio íntegro y sin mutilación de la apelación en efecto devolutivo concedida en el <strong>Auto N° 515 de 23/09/2026 (fs. 455–457 vta.)</strong> cuyos recaudos fueron oportunamente provistos el 30/09/2026 conforme consta en el <strong>Auto N° 20/2026 (fs. 613–614)</strong> de esta propia Sala, cotejando su contenido con las 20 piezas del Dossier Espejo adjunto para evitar mutilación de fojas.</li>
  <li><strong>EJERCER SANEAMIENTO PROCESAL DE OFICIO (ART. 17.I LEY N° 025 Y ARTS. 105–106.I CPC) Y APLICAR EN ESPEJO EL PRECEDENTE VINCULANTE AUTO DE VISTA FIRME N° 131/2026 (02/09/2026):</strong> Declarar la nulidad absoluta de: (a) el <strong>4to Auto en Blanco de Apremio de 16/10/2026</strong> dictado 21 días antes de la devolución del expediente y contra el socio cuotista protegido por el <strong>Art. 195 del Código de Comercio</strong> y <code>Revocatoria N° 173/2022</code>; (b) los Autos en blanco de 15/09 y 29/09/2026 (incluido el clonado inexistente <code>1010169733</code>); (c) los seis (6) Decretos <code>NUREJ: 10</code> (anulando expresamente el peaje inconstitucional de Bs. 320.- del 10/11 y restituyendo la personería SEPREC de <strong>VASER LIPO CENTER S.R.L.</strong> y <strong>Lic. Marvin Gilmar Medrano Chamoso</strong>); y (d) la Planilla viciada de <code>fs. 394</code> (Sentencia ajena 60/2024), ordenando la entrega inmediata del desglose de <code>fs. 393–395</code> (Bs. 163.305,00).</li>
  <li><strong>MEDIDA PRECAUTORIA DE TUTELA INMEDIATA Y REMISIÓN DE ANTECEDENTES:</strong> Disponer de inmediato la suspensión y prohibición de ejecutar cualquier mandamiento de apremio contra el socio cuotista <strong>Dr. Ignacio Pastor Tapia Vargas</strong> mientras se sustancia el saneamiento y la alzada del Auto N° 515; y oficiar a la Jefatura Departamental de Servicios Informáticos del TDJ, a Control y Fiscalización del Consejo de la Magistratura (Arts. 187–188 Ley N° 025) y al Ministerio Público por los indicios objetivos de Supresión de Documento (Art. 202 CP), Manipulación Informática (Arts. 363 bis/ter CP) y Falsedad Ideológica (Art. 199 CP).</li>
</ol>"""

    css = CSS_FORENSE_A4.replace("__CINTILLA__", cintilla)
    div_table = build_divergencias_table_html()
    pruebas_table = build_pruebas_index_table_html(pruebas)
    firmas = build_firmas_html(sigs_b64)
    title = "INCIDENTE_DOBLE_CUADERNO_10169733_SALA" if is_sala else "INCIDENTE_DOBLE_CUADERNO_10169733_J3"

    return f"""<!DOCTYPE html>
<html lang="es">
<head><meta charset="UTF-8" /><title>{title}</title><style>{css}</style></head>
<body>

<div class="nurej-box">
  <p class="nurej-main">{nurej_main}</p>
  <p class="nurej-sub">{nurej_sub}</p>
</div>

<div class="destinatario">{destinatario}</div>

<div class="qr-box">
  <div style="display:table-cell; width:22mm; vertical-align:middle; text-align:center; padding-right:8pt;">
    <img src="{qr_b64}" style="width:20mm; height:20mm; border:0.6pt solid #000; background:#fff; padding:1.5pt;" alt="QR" />
  </div>
  <div style="display:table-cell; vertical-align:middle; font-size:9.6pt; line-height:1.27; text-align:justify;">
    <strong>TRAZABILIDAD CRIPTO-FORENSE Y VERIFICACIÓN ÓPTICA EN 3 SEGUNDOS (ART. 78.I LEY N° 164, LEY N° 1080 Y SCP 0114/2025-S2):</strong>
    El presente Incidente se sustenta en la extracción íntegra en solo lectura del nodo oficial <code>ojsirejch.oj.gob.bo:8012</code> (<code>idexpediente=391955</code>, <code>203</code> actuados, 5 PDFs internos y 125 notificaciones, SHA-256: <code>{xhr_sha[:24]}...</code>) cotejada contra 20 piezas físicas y estatales verificables por código QR en <code>tramites.seprec.gob.bo</code> (<code>GX5X12Y891</code>) y <code>sinplu.dirnoplu.gob.bo</code> (<code>F37moRvsfJC2</code>).
  </div>
</div>

<div class="suma-box">
  <span class="suma-title">SUMA SIMÉTRICA:</span> {suma}
</div>

{EXORDIO_COMUN_HTML}

{FUNDAMENTOS_COMUN_HTML}

<div class="titulo-sec">II. DEMOSTRACIÓN CRIPTO-FORENSE DEL DOBLE CUADERNO PROCESAL EN EL NUREJ 10169733: LAS DOCE (12) FRACTURAS ENTRE LOS 203 ACTUADOS DE SIREJ Y EL CUADERNO FÍSICO</div>

<p>El cotejo objetivo entre la extracción íntegra del servidor oficial <code>ojsirejch.oj.gob.bo:8012</code> (<code>idexpediente=391955</code>, <code>203</code> actuados, <strong>Prueba S-01</strong>) y las resoluciones físicas e internas de la Causa N° 63/2024 demuestra matemáticamente —sin margen alguno de interpretación subjetiva— la operación de un <strong>doble cuaderno procesal</strong> estructurado en doce (12) divergencias verificables:</p>

{div_table}

<div class="alerta-box">
  <strong>GRAVEDAD PROBATORIA IRREFUTABLE:</strong> La convergencia simultánea de: (i) un servidor oficial marcando <code>estado: APELACION DE SENTENCIA</code> mientras los decretos afirman <em>«ejecución de sentencia»</em>; (ii) una Planilla de <code>fs. 394</code> que invoca una <strong>Sentencia ajena N° 60/2024</strong> cuando en SIREJ la sentencia real es de <strong>24/02/2025</strong>; (iii) un código clonado de 10 dígitos <code>1010169733</code> certificado como <code>id: -999</code> (INEXISTENTE); (iv) un Auto en Blanco de apremio a San Roque librado <strong>21 días antes</strong> de la devolución desde Sala; (v) seis decretos mutilados a <code>NUREJ: 10</code> incluyendo un peaje inconstitucional de Bs. 320.- y la norma inexistente <code>art. 23 num. 7 CPC</code>; y (vi) <code>actuadosexternos = 0</code> pese a los comprobantes sellados <code>18611679</code> y <code>06B</code>, descarta todo error fortuito y prueba un cuaderno procesal paralelo clandestino.
</div>

{AGRAVIOS_COMUN_HTML}

<div class="titulo-sec">IV. ÍNDICE CRIPTO-FORENSE DE LAS VEINTE (20) PRUEBAS ACOMPAÑADAS CON HUELLA SHA-256</div>

{pruebas_table}

<div class="titulo-sec">V. PETITORIO SIMÉTRICO DE ORDEN PÚBLICO</div>

<p>Por todo lo expuesto y probado documental e informáticamente, al amparo de los Artículos 13.I, 14.IV, 23, 24, 48.IV, 52, 109.I, 115.I–II, 117.I, 119.II, 122, 178.I, 180.I–II, 203, 308.I y 410.II de la CPE; Artículos 10, 15 al 17, 94, 95 y 121 de la Ley N° 025; Artículos 29, 31, 133, 165 y 195 del Código de Comercio; Artículo 78.I de la Ley N° 164; y Artículos 5, 95.I, 99, 100, 105.II, 106.I, 107.III, 210, 211, 226.III–IV, 253, 254, 259.2, 260.I–II, 263.I, 279, 281.II y 400.II de la Ley N° 439 (por remisión del Art. 252 CPT), <strong>SOLICITAMOS EXPRESAMENTE:</strong></p>

{petitorio}

<div class="titulo-sec">OTROSÍES</div>

<p><strong>OTROSÍ PRIMERO (ACOMPAÑA DOSSIER CRIPTO-FORENSE DE 20 PRUEBAS PRECONSTITUIDAS CON CÓDIGO QR Y SHA-256).-</strong> Adjuntamos en calidad de prueba documental e informática preconstituida de orden público (Arts. 144.II, 147, 148.III y 150.4 CPC; Art. 78.I Ley N° 164 y SCP 0114/2025-S2) el <strong>Dossier Cripto-Forense de 20 Pruebas (S-01 a S-20)</strong> individualizadas en el Capítulo IV con sus sumas de verificación inalterables SHA-256.</p>

<p><strong>OTROSÍ SEGUNDO (RECAUDOS Y FRANQUEO DE TESTIMONIO ÍNTEGRO SIN MUTILACIÓN).-</strong> Ratificamos los recaudos cubiertos el 30/09/2026 y acompañamos recaudos digitales e impresos para la elevación inmediata del testimonio del Auto N° 515 y del presente incidente, exigiendo que Secretaría se abstenga de cercenar cualquiera de las 20 piezas del Dossier Espejo.</p>

<p><strong>OTROSÍ TERCERO (RESERVA SOCIETARIA Y PROHIBICIÓN DE CONVALIDACIÓN DEL CLONADO «1010169733»).-</strong> Reiteramos que esta comparecencia se efectúa única y exclusivamente dentro del <strong>NUREJ legítimo 10169733</strong> (<code>idexpediente=391955</code>), sin apersonarnos jamás en el registro fantasma inexistente <code>1010169733</code>, sin convalidar ninguno de los 6 decretos <code>NUREJ: 10</code> ni los 4 Autos en blanco, y dejando a salvo la inmunidad personal y patrimonial del socio cuotista (Art. 195 C.Com. y Auto de Vista Firme N° 131/2026).</p>

<p><strong>OTROSÍ CUARTO (DOMICILIO PROCESAL FÍSICO Y TELEMÁTICO OBLIGATORIO).-</strong> Ratificamos domicilio físico en Av. Colón N° 526 / Condominio Bancario Casa N° 103 de Sucre, y <strong>DOMICILIO TELEMÁTICO OBLIGATORIO</strong> en el Casillero Digital SIREJ / Buzón Hermes del abogado patrocinante <strong>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG)</strong>, números de WhatsApp <strong>+591 69674560</strong> y <strong>+591 76123237</strong>, y Ciudadanía Digital <strong>C.I. N° 1115682</strong> (Arts. 72.IV, 82 y 83 CPC).</p>

{firmas}
</body>
</html>"""


def build_dossier_html(pruebas_slice: list[dict], tomo_label: str, qr_b64: str) -> str:
    css = CSS_FORENSE_A4.replace(
        "__CINTILLA__",
        f"NUREJ: 10169733 (SARAH LOAYZA) · DOSSIER FORENSE SHA-256 ({tomo_label}) — JUZGADO 3° TRABAJO Y SALA SOCIAL 1ª",
    )
    idx_rows = []
    for p in pruebas_slice:
        idx_rows.append(
            f"<tr><td><strong>{p['codigo']}</strong></td>"
            f"<td>{html.escape(p['titulo'])}</td>"
            f"<td><code>{p['sha256'][:14]}...</code></td>"
            f"<td style='text-align:center'>{p['paginas']}</td></tr>"
        )
    idx_table = f"""
    <table class="forense" style="font-size:8.4pt; line-height:1.18; margin-top:6pt;">
      <thead><tr><th style="width:9%">Cód.</th><th style="width:65%">Pieza Documental / Informática Incorporada</th><th style="width:18%">SHA-256</th><th style="width:8%">Págs.</th></tr></thead>
      <tbody>{''.join(idx_rows)}</tbody>
    </table>
    <div style="page-break-after:always;"></div>
    """
    cards = []
    for p in pruebas_slice:
        b64_g = b64_img(Path(p["lamina_gris_a4"]), "image/jpeg")
        cards.append(f"""
        <div style="border:1pt solid #000; margin:0 0 10pt 0; page-break-inside:avoid; background:#fff;">
          <div style="background:#e4e4e4; border-bottom:0.8pt solid #000; padding:4pt 7pt; font-size:9.4pt; font-weight:bold;">
            [{p['orden']:02d}/20] {p['codigo']} — {html.escape(p['titulo'])}
          </div>
          <div style="padding:3.5pt 7pt; font-size:8.2pt; background:#f7f7f7; border-bottom:0.5pt solid #666; font-family:'Courier New', monospace; word-break:break-all;">
            SHA-256: {p['sha256']} | Págs. origen: {p['paginas']} (render: pág. {p['pagina_renderizada']}) | Bytes: {p['bytes']:,}
          </div>
          <div style="text-align:center; padding:5pt; background:#ffffff;">
            <img src="{b64_g}" style="max-width:142mm; max-height:146mm; width:auto; height:auto; border:0.5pt solid #444;" alt="{p['codigo']}" />
          </div>
          <div style="padding:4.5pt 8pt; font-size:9.1pt; border-top:0.5pt solid #666; background:#f9f9f9; text-align:justify;">
            <strong>Valor Probatorio Verificado:</strong> {html.escape(p['valor_probatorio'])}
          </div>
        </div>""")
    return f"""<!DOCTYPE html>
<html lang="es"><head><meta charset="UTF-8"><title>DOSSIER_20_PRUEBAS_SARAH_10169733_{tomo_label}</title><style>{css}</style></head>
<body>
<div class="nurej-box">
  <p class="nurej-main">DOSSIER CRIPTO-FORENSE DE 20 PRUEBAS REALES SHA-256 — {tomo_label}</p>
  <p class="nurej-sub">NUREJ Legítimo: 10169733 (Causa N° 63/2024 · idexpediente=391955 · 203 Actuados) · Juzgado 3° del Trabajo y Sala Social 1ª</p>
</div>
<div class="qr-box">
  <div style="display:table-cell; width:22mm; vertical-align:middle; text-align:center; padding-right:8pt;">
    <img src="{qr_b64}" style="width:19mm; height:19mm; border:0.6pt solid #000; padding:1pt;" alt="QR" />
  </div>
  <div style="display:table-cell; vertical-align:middle; font-size:9.2pt; line-height:1.26; text-align:justify;">
    <strong>CADENA DE CUSTODIA INFORMÁTICA Y REGISTRAL (ART. 78.I LEY N° 164 Y SCP 0114/2025-S2):</strong>
    Cada lámina reproduce en escala de grises de alto contraste los documentos originales del nodo <code>ojsirejch.oj.gob.bo:8012</code>, los 5 PDFs internos descargados de SIREJ, comprobantes sellados <code>18611679</code> y <code>06B</code> y certificados estatales SEPREC/SINPLU con código QR, sellados con huella <code>SHA-256</code>.
  </div>
</div>
{idx_table}
{''.join(cards)}
</body></html>"""


def strip_html(s: str) -> str:
    import re
    s = re.sub(r"<br\s*/?>", " — ", s)
    s = re.sub(r"<[^>]+>", "", s)
    return html.unescape(s).strip()


def build_docx_memorial(
    out_docx: Path,
    *,
    is_sala: bool,
    pruebas: list[dict],
    sigs_paths: dict[str, Path],
) -> Path:
    doc = docx.Document()
    cintilla = (
        "NUREJ: 10169733 (QUEJA 18611679 · AUTO 20/2026) — INCIDENTE ESPEJO DOBLE CUADERNO | SALA SOCIAL 1ª"
        if is_sala
        else "NUREJ LEGÍTIMO: 10169733 (CAUSA 63/2024 · IDEXP 391955) — INCIDENTE NULIDAD DOBLE CUADERNO | JUZGADO 3° TRABAJO"
    )
    for sec in doc.sections:
        sec.page_width = DocxCm(21.0)
        sec.page_height = DocxCm(29.7)
        sec.top_margin = DocxCm(4.6)
        sec.bottom_margin = DocxCm(3.0)
        sec.left_margin = DocxCm(3.0)
        sec.right_margin = DocxCm(3.0)
        sec.different_first_page_header_footer = True
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rh = hdr.add_run(cintilla)
        rh.font.name = "Times New Roman"
        rh.font.size = DocxPt(8.6)

    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = DocxPt(12.0)

    p0 = doc.add_paragraph()
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r0 = p0.add_run(
        "NUREJ LEGÍTIMO: 10169733 · PREVENCIÓN SALA SOCIAL 1ª (AUTO N° 20/2026 · QUEJA 18611679)"
        if is_sala
        else "NUREJ LEGÍTIMO: 10169733 · CAUSA SOCIAL N° 63/2024 (IDEXPEDIENTE SIREJ: 391955)"
    )
    r0.bold = True
    r0.font.size = DocxPt(12.6)

    pd = doc.add_paragraph()
    rd = pd.add_run(
        "SEÑORES PRESIDENTE Y VOCALES DE LA SALA SOCIAL Y ADMINISTRATIVA PRIMERA DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA (SUCRE).-"
        if is_sala
        else "SEÑORA JUEZA DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE - CHUQUISACA).-"
    )
    rd.bold = True

    ps = doc.add_paragraph()
    ps.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    rs = ps.add_run(
        "SUMA SIMÉTRICA: INCIDENTE DE NULIDAD ABSOLUTA POR DOBLE CUADERNO PROCESAL (203 ACTUADOS SIREJ VS. FÍSICO: ESTADO CONTRADICTORIO «APELACION DE SENTENCIA», CLONADO INEXISTENTE «1010169733» ID:-999, 6 DECRETOS «NUREJ: 10», PEAJE INCONSTITUCIONAL BS. 320.- Y ART. 23 NUM. 7 CPC INEXISTENTE, 4 AUTOS EN BLANCO, PLANILLA CON SENTENCIA AJENA 60/2024 VS. SENTENCIA REAL 24/02/2025 E INVISIBILIZACIÓN DE 18611679 Y 06B); ALTA DE VASER LIPO CENTER S.R.L. Y MARVIN MEDRANO (PODER 224/2026 QR), NULIDAD DE APREMIO (AV 131/2026), DESGLOSE FS. 393–395 (BS. 163.305) Y ELEVACIÓN EN 24H DEL AUTO N° 515."
    )
    rs.bold = True
    rs.font.size = DocxPt(10.6)

    pe = doc.add_paragraph(strip_html(EXORDIO_COMUN_HTML))
    pe.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    ph1 = doc.add_paragraph()
    ph1.add_run("I. FUNDAMENTOS CONSTITUCIONALES Y PROCESALES").bold = True
    pf1 = doc.add_paragraph(strip_html(FUNDAMENTOS_COMUN_HTML).replace("I. FUNDAMENTOS CONSTITUCIONALES Y PROCESALES: PROHIBICIÓN ABSOLUTA DEL «DOBLE CUADERNO PROCESAL» Y PRIMACÍA JERÁRQUICA SOBRE EL CPT (ART. 410.II CPE)", "").strip())
    pf1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    ph2 = doc.add_paragraph()
    ph2.add_run("II. LAS DOCE (12) DIVERGENCIAS ENTRE LOS 203 ACTUADOS DE SIREJ Y EL CUADERNO FÍSICO").bold = True
    tbl = doc.add_table(rows=1, cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = "Table Grid"
    for i_c, ht in enumerate(("Eje de Fractura", "Carril A: Servidor SIREJ (391955)", "Carril B: Cuaderno Físico Paralelo")):
        tbl.rows[0].cells[i_c].paragraphs[0].add_run(ht).bold = True
    for c0, c1, c2 in DIVERGENCIAS_12_DATA:
        row = tbl.add_row().cells
        row[0].text = strip_html(c0)
        row[1].text = strip_html(c1)
        row[2].text = strip_html(c2)
        for cell in row:
            for p in cell.paragraphs:
                for r in p.runs:
                    r.font.size = DocxPt(8.8)

    ph3 = doc.add_paragraph()
    ph3.add_run("III. AGRAVIOS SUSTANCIALES CONSUMADOS").bold = True
    pa = doc.add_paragraph(strip_html(AGRAVIOS_COMUN_HTML).replace("III. AGRAVIOS SUSTANCIALES CONSUMADOS MEDIANTE EL DOBLE CUADERNO: APREMIO ILEGAL EN SAN ROQUE, PEAJE INCONSTITUCIONAL DE BS. 320.-, FALSEDADES REGISTRALES Y FRAUDE EN PLANILLA", "").strip())
    pa.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    ph4 = doc.add_paragraph()
    ph4.add_run("IV. ÍNDICE DE LAS 20 PRUEBAS SHA-256 (S-01 A S-20)").bold = True
    tp = doc.add_table(rows=1, cols=3)
    tp.alignment = WD_TABLE_ALIGNMENT.CENTER
    tp.style = "Table Grid"
    for i_c, ht in enumerate(("Cód.", "Pieza Oficial / SHA-256", "Valor Probatorio")):
        tp.rows[0].cells[i_c].paragraphs[0].add_run(ht).bold = True
    for pr in pruebas:
        row = tp.add_row().cells
        row[0].text = pr["codigo"]
        row[1].text = f"{pr['titulo']} | SHA-256: {pr['sha256'][:16]}... ({pr['paginas']} pág.)"
        row[2].text = pr["valor_probatorio"]
        for cell in row:
            for p in cell.paragraphs:
                for r in p.runs:
                    r.font.size = DocxPt(8.6)

    ph5 = doc.add_paragraph()
    ph5.add_run("V. PETITORIO SIMÉTRICO Y OTROSÍES").bold = True
    pet_list = (
        [
            "Ordenar volcado inmediato a ACTUADOS y pase a Vocal Relator del Cargo SIREJ-WEB N° 18611679 (26/11/2026) junto al presente Incidente Espejo y Dossier de 20 Pruebas SHA-256.",
            "Conminar en el día al Juzgado 3° del Trabajo (Arts. 263.I y 281.II CPC) a elevar en 24h el Testimonio íntegro del Auto N° 515 (recaudos pagados el 30/09/2026 confirmados en Auto N° 20/2026).",
            "Declarar de oficio (Art. 17.I Ley 025 y AV Firme N° 131/2026) la nulidad absoluta del Auto en blanco de apremio de 16/10/2026, los autos en blanco y clonado 1010169733, los 6 decretos NUREJ: 10 (incluyendo peaje Bs. 320.- y exclusión de Marvin Medrano) y la planilla de fs. 394.",
            "Disponer medida precautoria de prohibición de ejecutar apremio contra el socio cuotista y remitir antecedentes a Informática TDJ, Consejo de la Magistratura y Ministerio Público.",
        ]
        if is_sala
        else [
            "Declarar PROBADO mediante Auto Interlocutorio numerado y motivado el Incidente de Nulidad por Doble Cuaderno Procesal, anulando los 6 decretos NUREJ: 10 (incluido peaje Bs. 320.- y art. 23 num. 7 CPC), los 4 Autos en Blanco (incluido clonado 1010169733 y apremio de 16/10/2026) y la planilla de fs. 394.",
            "Rectificar Tabla PARTES incorporando a VASER LIPO CENTER S.R.L. y Lic. Marvin Medrano (Poder 224/2026 QR), excluyendo definitivamente al socio cuotista Dr. Ignacio Tapia (Art. 195 C.Com. y AV 131/2026) y saneando el estado APELACION DE SENTENCIA.",
            "Volcar a ACTUADOS los envíos 18611679 y 06B, entregar desglose de fs. 393–395 (Bs. 163.305,00), elevar en 24h el testimonio del Auto N° 515 (Auto 20/2026) y certificar Toma de Razón e Informática.",
            "Suspender todo mandamiento (Art. 400.II CPC) y tener interpuesta en subsidio Reposición Atemporal con Apelación en Efecto Devolutivo Inmediato.",
        ]
    )
    for idx_p, item in enumerate(pet_list, 1):
        pp = doc.add_paragraph(f"{idx_p}. {item}")
        pp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    po = doc.add_paragraph(
        "OTROSÍ 1°.- Dossier de 20 Pruebas SHA-256 (S-01 a S-20) con QR 3 segundos. "
        "OTROSÍ 2°.- Recaudos y prohibición de mutilación de fojas. "
        "OTROSÍ 3°.- Reserva societaria Art. 195 C.Com. y prohibición de convalidar clonado 1010169733. "
        "OTROSÍ 4°.- Domicilio físico Av. Colón N° 526 / Condominio Bancario Casa N° 103 y telemático Casillero RPA 5571820JCSG, WhatsApp +591 69674560 / +591 76123237 y Ciudadanía Digital C.I. 1115682.\n"
        "Será Estricta Justicia. Sucre, 01 de diciembre de 2026."
    )
    po.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    tsig = doc.add_table(rows=1, cols=3)
    tsig.alignment = WD_TABLE_ALIGNMENT.CENTER
    for col_i, sk, lbl in (
        (0, "marvin", "LIC. MARVIN G. MEDRANO CHAMOSO\nRep. Legal VASER LIPO CENTER S.R.L.\nPoder 224/2026 · QR GX5X12Y891"),
        (1, "tapia", "DR. IGNACIO P. TAPIA VARGAS\nSocio Cuotista ad cautelam\nReserva Art. 195 C.Com. y AV 131/2026"),
        (2, "abogado", "DR. JULIO CÉSAR SAAVEDRA G.\nABOGADO PATROCINANTE\nMatrícula RPA 5571820JCSG"),
    ):
        cell = tsig.rows[0].cells[col_i]
        pim = cell.paragraphs[0]
        pim.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pim.add_run().add_picture(str(sigs_paths[sk]), width=DocxCm(3.5))
        plb = cell.add_paragraph(lbl)
        plb.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for r in plb.runs:
            r.font.size = DocxPt(8.2)
            r.bold = True

    doc.save(str(out_docx))
    return out_docx


def write_auditoria_faltantes_y_duplicados(pruebas: list[dict], out_md: Path, out_json: Path) -> dict:
    """Ejecuta auditoría formal no destructiva de piezas faltantes, Otrosíes huérfanos y duplicados SHA-256."""
    roots = [
        BASE,
        Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS"),
        Path("/Users/kuchimac/Desktop/Nueva carpeta con ítems/procesos laborales "),
        Path("/Users/kuchimac/Desktop/Nueva carpeta con ítems/casos actualizados al 20 de noviembre"),
        Path("/Users/kuchimac/.gemini/antigravity/scratch/00_PROYECTOS_POR_NUREJ"),
    ]
    seen_real: dict[str, Path] = {}
    by_hash: dict[str, list[str]] = defaultdict(list)
    for r in roots:
        if not r.exists():
            continue
        for f in r.rglob("*"):
            if not f.is_file() or f.is_symlink():
                continue
            pt = str(f).lower()
            if any(k in pt for k in ("10169733", "1010169733", "sarah", "sara loayza", "pericia documentos sara")):
                if f.suffix.lower() in (".pdf", ".docx", ".png", ".jpg", ".jpeg", ".json", ".txt", ".md"):
                    rp = str(f.resolve())
                    if rp in seen_real:
                        continue
                    seen_real[rp] = f
                    by_hash[sha256_file(f)].append(rp)

    dup_groups = {h: ps for h, ps in by_hash.items() if len(ps) > 1}
    anexos_huerfanos = [p["codigo"] for p in pruebas if not Path(p["ruta_original"]).exists()]

    piezas_retenidas_juzgado = [
        {
            "pieza": "Testimonio íntegro de Alzada contra Auto N° 515 (23/09/2026, fs. 455–457 vta.) con recaudos cubiertos el 30/09/2026",
            "estado": "RETENIDO POR JUZGADO 3° (>60 DÍAS)",
            "accion": "Conminatoria 24h (Art. 263.I CPC) y Queja Directa (Art. 281.II CPC) ante Sala Social 1ª con Dossier Espejo."
        },
        {
            "pieza": "Desglose físico y fotocopias legalizadas de fs. 393–395 (Reconocimiento de Deuda con huella por Bs. 163.305,00 -> NUREJ 10215380)",
            "estado": "ORDENADO EL 12/11/2026 · BLOQUEADO POR DECRETOS NUREJ: 10 DEL 12/11 Y 18/11",
            "accion": "Ejecución inmediata en el día (Credencial RPA original ya acreditada en Cargo 18563595 de 17/11)."
        },
        {
            "pieza": "Certificación Literal del Libro Diario y Libro de Tomas de Razón 2026 (causa de los 4 Autos en Blanco, 6 Decretos NUREJ: 10 y salto de 602 números)",
            "estado": "SILENCIADO DESDE OTROSÍ 2° DEL CARGO 18563595 (17/11/2026)",
            "accion": "Exigido en Petitorio 3(d) bajo Art. 24 CPE, Art. 94.I LOJ, SCP 0018/2018-S4 y SCP 0300/2020-S4."
        },
        {
            "pieza": "Resolución o Auto de Sala emitido antes de la devolución opaca del 06/11/2026 (Actuados [177–178])",
            "estado": "NO PUBLICADO EN SIREJ (idlugarsecundario=-999)",
            "accion": "Solicitada publicación íntegra en SIREJ en Petitorio 1 del Incidente Espejo ante Sala Social 1ª."
        },
    ]

    summary = {
        "nurej": "10169733",
        "fecha_auditoria": "2026-12-01",
        "archivos_fisicos_escaneados": len(seen_real),
        "piezas_binarias_unicas_sha256": len(by_hash),
        "grupos_duplicados_sha256": len(dup_groups),
        "anexos_ofrecidos_otrosi_1": len(pruebas),
        "anexos_huerfanos": anexos_huerfanos,
        "piezas_retenidas_por_juzgado": piezas_retenidas_juzgado,
    }
    out_json.write_text(json.dumps(summary, indent=2, ensure_ascii=False), encoding="utf-8")

    md_lines = [
        "# AUDITORÍA FORENSE DE PIEZAS FALTANTES, ANEXOS DE OTROSÍES Y DUPLICADOS SHA-256 — SARAH LOAYZA (`NUREJ 10169733`)",
        "",
        f"- **Fecha de Corte:** `2026-12-01` | **Modo:** No destructivo (cero archivos borrados ni movidos de `Mi unidad` o bóvedas originales)",
        f"- **Archivos físicos auditados:** `{len(seen_real)}` | **Piezas binarias únicas (`SHA-256`):** `{len(by_hash)}` | **Grupos con copias idénticas (`SHA-256`):** `{len(dup_groups)}`",
        f"- **Cotejo de Anexos del Otrosí 1° (Anexos Huérfanos):** **`{len(anexos_huerfanos)}/20` huérfanos (`20/20` piezas íntegras verificadas y con huella `SHA-256`)**",
        "",
        "## 1. Cotejo 1-a-1 de los 20 Anexos Ofrecidos en el Incidente (S-01 a S-20)",
        "| Cód. | Pieza | Págs. | SHA-256 | Estado |",
        "| :--- | :--- | :---: | :--- | :---: |",
    ]
    for p in pruebas:
        md_lines.append(f"| `{p['codigo']}` | {p['titulo']} | {p['paginas']} | `{p['sha256'][:16]}...` | OBRA VERIFICADO |")

    md_lines += [
        "",
        "## 2. Alerta de Piezas Procesales Retenidas o Pendientes de Certificación por el Juzgado 3°",
        "| N° | Pieza Procesal Faltante / Retenida | Estado Verificado | Acción Procesal Activada en el Incidente |",
        "| :---: | :--- | :--- | :--- |",
    ]
    for idx_f, pf in enumerate(piezas_retenidas_juzgado, 1):
        md_lines.append(f"| {idx_f} | {pf['pieza']} | {pf['estado']} | {pf['accion']} |")

    md_lines += [
        "",
        "## 3. Muestra de Grupos con Copias Binarias Idénticas (`SHA-256`, Sin Borrado)",
    ]
    for h, ps in list(dup_groups.items())[:20]:
        md_lines.append(f"- `{h[:12]}` (`{len(ps)}x`): **{Path(ps[0]).name}**")
        for p2 in ps:
            md_lines.append(f"  - `{p2}`")

    out_md.write_text("\n".join(md_lines) + "\n", encoding="utf-8")
    return summary


def main() -> None:
    xhr_path = BASE / "04_EXPEDIENTES_SIREJ/02_LABORAL_CNS/10169733_Sarah_Lab3/capturas_vivas_20261129_142706/xhr_verificado_10169733_id_391955.json"
    xhr_sha = sha256_file(xhr_path)

    # 1. Construir Prueba Madre S-01 (extracción viva de los 203 actuados reales de idexpediente=391955)
    s01_pdf = POR_FIRMAR / "S01_EXTRACCION_VIVA_SIREJ_203_ACTUADOS_10169733_01DIC2026.pdf"
    build_s01_extraccion_sirej_pdf(s01_pdf)

    p_int = BASE / "04_EXPEDIENTES_SIREJ/02_LABORAL_CNS/10169733_Sarah_Lab3/pdfs_internos"
    raw_specs = [
        ("S-01", "Extracción Oficial Servidor SIREJ Chuquisaca (203 Actuados · Estado Contradictorio «APELACION DE SENTENCIA» · Externos=0)", s01_pdf, 1, "Prueba informática madre (idexpediente=391955): certifica estado «APELACION DE SENTENCIA» (contradiciendo el Decreto 19/11), Sentencia real dictada el 24/02/2025 (vs. Planilla que cita 60/2024), recepcionado=false e idnotificacion=-999 en 203/203 filas y actuadosexternos=0."),
        ("S-02", "Captura Viva SIREJ de «EXPEDIENTE Y LISTA DE PARTES» en NUREJ 10169733 (idexpediente=391955)", find_by_nfc_name("01_10169733_EXPEDIENTE_PARTES.png"), 1, "Acredita que SIREJ solo registra el rótulo comercial sin personería «CLINICA VASER LIPO CENTER» e Ignacio Tapia, omitiendo a VASER LIPO CENTER S.R.L. y a su único representante Lic. Marvin Medrano."),
        ("S-03", "Captura Viva SIREJ de «DOCUMENTOS EXTERNOS» Vacía (idactuado=0 pese a Cargos 18611679 y 06B)", find_by_nfc_name("04_10169733_DOCUMENTOS_EXTERNOS.png"), 1, "Demuestra que la bandeja de documentos externos oculta al 100% los dos ingresos telemáticos oficiales con comprobante sellado (26/11 en Sala Social 1ª y 27/11 en Juzgado 3°)."),
        ("S-04", "Consulta Oficial wssirej del Código Clonado de 10 Dígitos «1010169733» → {\"id\": -999, \"idunidad\": -999}", find_by_nfc_name("01_CONSULTA_SIREJ_1010169733.png"), 1, "Certifica informáticamente que el código de 10 dígitos «1010169733» estampado en el 3er Auto en Blanco de 29/09/2026 NO EXISTE en la base de datos del Órgano Judicial."),
        ("S-05", "Planilla de Liquidación de 27/08/2026 (fs. 394) que Invoca Sentencia Ajena N° 60/2024 por Bs. 545.156,64", find_by_nfc_name("PRUEBA_06__Planilla_27_Ago_2026_Fs394_Cita_Sentencia_Ajena_60_2024_Bs545156_64.pdf"), 1, "Demuestra contaminación de plantilla ajena («Sentencia N° 60/2024» cuando en SIREJ la Sentencia de esta causa se dictó el 24/02/2025, Actuado [057]) y omisión de la deuda de Bs. 163.305,00."),
        ("S-06", "Constancia Radicatoria Civil NUREJ 10215380 — Reconocimiento de Deuda con Huella por Bs. 163.305,00 (fs. 393–395)", find_by_nfc_name("PRUEBA_13__Constancia_Radicatoria_Civil_NUREJ_10215380_Deuda_Sarah_Loayza_Bs163305_Fs393_395.pdf"), 1, "Acredita la existencia de la obligación líquida reconocida con impresión dactilar el 10/07/2024 por Sarah y Cecilia Loayza cursante a fs. 393–395, cuyo desglose ordenado el 12/11 fue retenido."),
        ("S-07", "1er Auto con Número en Blanco (15/09/2026 · idseg=18297764) que Ordena Pagar a «Vaser Lipo Center S.R.L.» por su Rep. Legal", find_by_nfc_name("PRUEBA_07__Auto_En_Blanco_15_Sep_2026_Causa_63_2024_Ordena_Pagar_a_VASER_LIPO_CENTER_SRL_Rep_Legal.pdf"), 1, "Emitido sin número de Toma de Razón («Auto Nº [vacío]»); en su parte dispositiva la propia Jueza ordena pagar a «Vaser Lipo Center S.R.L., a través de su representante legal», desmintiendo su Decreto posterior del 19/11."),
        ("S-08", "1er Decreto Mutilado «NUREJ: 10 | CAUSA: [vacío]» de 18/09/2026 (idseg=18315398) con Frase Truncada", find_by_nfc_name("PRUEBA_08A__Decreto_18_Sep_2026_Truncado_NUREJ_10_Causa_En_Blanco_Traslado_Incidente.pdf"), 1, "Inicia la serie de seis decretos emitidos con encabezado mutilado «NUREJ: 10 | CAUSA: [en blanco]» y texto cortado («Solo con resoluciones d...»)."),
        ("S-09", "2do Auto con Número en Blanco y Causa en Blanco de 29/09/2026 (11:42:28 · idseg=18359586 — Concesión Compulsa)", find_by_nfc_name("PRUEBA_08D__Auto_En_Blanco_29_Sep_2026_Causa_En_Blanco_Concesion_Compulsa.pdf"), 1, "Carece de número correlativo de Toma de Razón («Auto N° [vacío]») y de número de expediente («CAUSA: [vacío]»)."),
        ("S-10", "3er Auto con Número en Blanco (29/09/2026 11:59:06 · idseg=18359819) con Clonado «1010169733», Fojas 431-425 y «Min. Presidencia»", find_by_nfc_name("PRUEBA_08C__Auto_En_Blanco_29_Sep_2026_NUREJ_Alterado_10_Digitos_1010169733_Multa_y_Fojas_Invertidas.pdf"), 1, "Adultera el NUREJ a 10 dígitos («1010169733»), deja «Auto N° [vacío]», cita fojas invertidas «fs. 431-425», impone multa sin cuantía y amenaza denunciar al abogado ante el «Ministerio de la Presidencia» [sic]."),
        ("S-11", "Auto de Compulsa N° 20/2026 de Sala Social (09/10/2026 · Tomo XXXI fs. 613–614) — Confirma Alzada Auto N° 515", find_by_nfc_name("PRUEBA_12__Auto_Compulsa_20_2026_Sala_Social_Fs613_614_Certifica_Alzada_Auto515_y_Recaudos_30_Sep_2026.pdf"), 1, "Acredita la prevención de Sala Social 1ª y confirma que la apelación contra el Auto N° 515 (23/09/2026) fue concedida en efecto devolutivo (recaudos pagados el 30/09/2026, testimonio retenido >60 días)."),
        ("S-12", "4to Auto con Número en Blanco (16/10/2026 · idseg=18434091) Ordenando Apremio en San Roque 21 Días Antes de Volver de Sala", find_by_nfc_name("PRUEBA_09B__Auto_En_Blanco_16_Oct_2026_Despacho_48_Horas_Ordena_Apremio_San_Roque_Contra_Ignacio_Tapia.pdf"), 1, "Dictado sin número el 16/10 (estando el proceso en Sala hasta el 06/11) ordenando cárcel en San Roque contra el socio cuotista por Bs. 545.156,63 en desacato al AV Firme N° 131/2026."),
        ("S-13", "3er Decreto «NUREJ: 10» (10/11/2026 · PDF Interno SIREJ idseg=18534513): Peaje Bs. 320.-, «Art. 23 Num. 7 CPC» y Confesión Otrosí 3°", p_int / "SIREJ_10169733_ACTUADO_20261110_780385ac_251eb386.pdf", 1, "Impone peaje inconstitucional de Bs. 320.- «previo a la presentación de memoriales posteriores», cita el inexistente «art. 23 numeral 7 CPC», niega valor a códigos QR y confiesa en Otrosí 3° que el socio cuotista no representa a la S.R.L."),
        ("S-14", "4to Decreto «NUREJ: 10» (12/11/2026 · PDF Interno SIREJ idseg=18545487): Falsa Observación al RPA en «Ministerio de Gobierno»", p_int / "SIREJ_10169733_ACTUADO_20261112_16f812cd_58ad19eb.pdf", 1, "Ordena desglose de fs. 393–395 pero lo paraliza inventando que el RPA 5571820JCSG no coincide con el registro en el «Ministerio de Gobierno» [sic — depende del Ministerio de Justicia y está validado en SIREJ]."),
        ("S-15", "Memorial y Credencial Original RPA 5571820JCSG (2026–2032) en SIREJ (17/11/2026 · Cargo 18563595, Pág. 9)", p_int / "SIREJ_10169733_ACTUADO_20261117_d04c2ff1_e2c74aae.pdf", 9, "Prueba plena cargada en el propio servidor SIREJ: acredita Credencial RPA vigente 2026–2032, recaudos de desglose y Otrosí 2° exigiendo certificar por qué salió «NUREJ: 10»."),
        ("S-16", "5to Decreto «NUREJ: 10» (18/11/2026 · PDF Interno SIREJ idseg=18569918) Silenciando Credencial RPA y Certificación «NUREJ: 10»", p_int / "SIREJ_10169733_ACTUADO_20261118_f95b03e6_369ed444.pdf", 1, "Pese al Cargo 18563595 del día anterior, vuelve a emitir «NUREJ: 10 | CAUSA: [vacío]» y en una sola línea («acredite personería») silencia la Credencial RPA y el pedido de certificar el encabezado mutilado."),
        ("S-17", "6to Decreto «NUREJ: 10» (19/11/2026 · PDF Interno SIREJ idseg=18577756): Contradice Estado SIREJ y Excluye a Marvin Medrano", p_int / "SIREJ_10169733_ACTUADO_20261119_0db3b095_887f8e90.pdf", 1, "Afirma «la causa se encuentra en ejecución de sentencia» (contradiciendo estado APELACION DE SENTENCIA en SIREJ), manda seguir por SIREJ Web y excluye al representante SEPREC Marvin Medrano."),
        ("S-18", "Comprobantes Oficiales SIREJ-WEB Invisibilizados (idactuado=0): Cargo 18611679 (Sala 1ª 26/11) y 06B (Juzgado 3° 27/11)", find_by_nfc_name("CARGO_Y_TICKET_COMPLETO_CON_NUREJ_10169733_SALA_SOCIAL_1RA_18611679.pdf"), 1, "Acredita la recepción electrónica oficial de la Queja Art. 281.II CPC en Sala Social 1ª (18611679) y su Espejo en Juzgado 3° (06B de 27/11 13:57:09), ambos silenciados en actuadosexternos=0."),
        ("S-19", "Certificado SEPREC N° 1176350/2026 (QR: GX5X12Y891) y Poder Especial N° 224/2026 (QR: F37moRvsfJC2 — Marvin Medrano)", find_by_nfc_name("PRUEBA_03__Dossier_SEPREC_1176350_2026_QR_GX5X12Y891_y_Poder_224_2026_QR_F37moRvsfJC2_Rep_Legal_Marvin_Medrano.pdf"), 1, "Acredita con fe pública estatal verificable en 3 segundos (Art. 78 Ley 164) que VASER LIPO CENTER S.R.L. (NIT 183728027) actúa únicamente mediante el Lic. Marvin Gilmar Medrano Chamoso."),
        ("S-20", "Auto de Vista Firme N° 131/2026 (02/09/2026 · Inmunidad Socio Cuotista Art. 195 C.Com.) y Pericia Documentoscópica de Fojas", find_by_nfc_name("PRUEBA_05__Auto_de_Vista_Firme_131_2026_02_Sep_2026_Sala_Social_Inmunidad_Socio_Cuotista_Art195_CCom.pdf"), 1, "Cosa Juzgada de Sala Social de Chuquisaca prohibiendo apremiar al socio cuotista por deudas de una S.R.L., respaldada por la Pericia Documentoscópica (5 alteraciones de causa y NUREJ 1016933)."),
    ]

    # También vincular el Comprobante 06B y Pericia en la bóveda de symlinks para cero anexos huérfanos
    extra_refs = [
        find_by_nfc_name("CARGO_SIREJ_10169733_06B_Juzgado3Lab_Sarah_Espejo_Pruebas_20261127_135709_A4.pdf"),
        find_by_nfc_name("PERICIA DOCUMENTOS SARA .pdf"),
    ]
    for ex in extra_refs:
        for sdir in (SYM_PF_DIR, SYM_DIR):
            dst = sdir / f"ANEXO_COMPLEMENTARIO__{unicodedata.normalize('NFC', ex.name)}"
            if dst.exists() or dst.is_symlink():
                dst.unlink()
            os.symlink(ex, dst)

    pruebas = []
    for idx, (cod, tit, src_p, pg, val) in enumerate(raw_specs, 1):
        clean_nm = unicodedata.normalize("NFC", src_p.name)
        sym_pf = SYM_PF_DIR / f"{idx:02d}__{cod}__{clean_nm}"
        sym_v = SYM_DIR / f"{idx:02d}__{cod}__{clean_nm}"
        for sp in (sym_pf, sym_v):
            if sp.exists() or sp.is_symlink():
                sp.unlink()
            os.symlink(src_p, sp)

        gray_p = GRAY_DIR / f"{idx:02d}_{cod}_gray.jpg"
        zoom_p = ZOOM_DIR / f"{idx:02d}_{cod}_zoom.jpg"
        render_proof_plates(src_p, pg, gray_p, zoom_p, gray_max_w=860, gray_quality=60)
        pruebas.append(
            {
                "orden": idx,
                "codigo": cod,
                "titulo": tit,
                "archivo": clean_nm,
                "ruta_original": str(src_p),
                "symlink": str(sym_pf),
                "lamina_gris_a4": str(gray_p),
                "lamina_zoom_html": str(zoom_p),
                "paginas": pdf_page_count(src_p),
                "pagina_renderizada": pg,
                "bytes": src_p.stat().st_size,
                "sha256": sha256_file(src_p),
                "valor_probatorio": val,
            }
        )

    cat_out_pf = POR_FIRMAR / "00_CATALOGO_20_PRUEBAS_SHA256_SARAH_10169733.json"
    cat_out_v = VAULT / "catalogo_20_pruebas_sha256_10169733.json"
    cat_out_pf.write_text(json.dumps(pruebas, indent=2, ensure_ascii=False), encoding="utf-8")
    cat_out_v.write_text(json.dumps({"nurej": "10169733", "nurej_clonado_impugnado": "1010169733", "idexpediente": 391955, "fecha_corte_auditoria": "2026-12-01", "total_lamina_pruebas": len(pruebas), "pruebas": pruebas}, indent=2, ensure_ascii=False), encoding="utf-8")

    # Auditoría de piezas faltantes y duplicados SHA-256
    aud_md = POR_FIRMAR / "00_AUDITORIA_PIEZAS_FALTANTES_Y_DUPLICADOS_SHA256_SARAH_10169733.md"
    aud_json = POR_FIRMAR / "00_AUDITORIA_PIEZAS_FALTANTES_Y_DUPLICADOS_SHA256_SARAH_10169733.json"
    aud_summary = write_auditoria_faltantes_y_duplicados(pruebas, aud_md, aud_json)
    shutil.copy2(aud_md, VAULT / aud_md.name)
    shutil.copy2(aud_json, VAULT / aud_json.name)

    # Firmas limpias por componentes conexos
    raw_sigs = {
        "marvin": BASE / "00_FIRMAS_GRAFICAS/firma_marvin_limpia.png",
        "tapia": BASE / "00_ANEXOS_QR/firmas_escaneadas/clean_tapia_firma_huella.png",
        "abogado": BASE / "02_FIRMADOS_LISTOS/MEMORIALES_I_Y_II_28_NOV_2026/_tmp_sigs/sig_abog_crisp.png",
    }
    sigs_paths: dict[str, Path] = {}
    sigs_b64: dict[str, str] = {}
    for k, sp in raw_sigs.items():
        dst = SIGS_DIR / f"sig_{k}_spotless.png"
        clean_signature_cc(sp, dst, min_cc_pixels=(135 if k == "marvin" else 45))
        sigs_paths[k] = dst
        sigs_b64[k] = b64_img(dst, "image/png")

    qr_path = VAULT / "qr_verificacion_seprec_GX5X12Y891_10169733.png"
    make_qr_png(
        "VASER LIPO CENTER SRL NIT:183728027 QR_SEPREC:GX5X12Y891 | PODER 224/2026 MARVIN MEDRANO QR_SINPLU:F37moRvsfJC2 | AV FIRME 131/2026 ART.195 | NUREJ 10169733 IDEXP:391955",
        qr_path,
    )
    qr_b64 = b64_img(qr_path, "image/png")

    # 2. Incidentes A4 — Carpeta Roja (espacio firma autógrafa azul) + 01_POR_FIRMAR
    html_j3_clean = POR_FIRMAR / "incidente_j3_10169733.html"
    html_s1_clean = POR_FIRMAR / "incidente_sala_10169733.html"
    html_j3_clean.write_text(build_memorial_html(is_sala=False, qr_b64=qr_b64, sigs_b64=None, pruebas=pruebas, xhr_sha=xhr_sha), encoding="utf-8")
    html_s1_clean.write_text(build_memorial_html(is_sala=True, qr_b64=qr_b64, sigs_b64=None, pruebas=pruebas, xhr_sha=xhr_sha), encoding="utf-8")

    pdf_j3_roja = RED_DIR / "ENVIAR_AL_JUZGADO_3_DEL_TRABAJO_SUCRE__NUREJ_10169733__SARAH_LOAYZA_INCIDENTE_NULIDAD_DOBLE_CUADERNO_PROCESAL_203_ACTUADOS_SIREJ_VS_FISICO_01DIC2026_A4.pdf"
    pdf_s1_roja = RED_DIR / "ENVIAR_A_LA_SALA_SOCIAL_PRIMERA_SUCRE__NUREJ_10169733__SARAH_LOAYZA_INCIDENTE_ESPEJO_DOBLE_CUADERNO_CLONADO_1010169733_Y_REMISION_AUTO515_01DIC2026_A4.pdf"
    info_j3_roja = chrome_html_to_pdf(html_j3_clean, pdf_j3_roja)
    info_s1_roja = chrome_html_to_pdf(html_s1_clean, pdf_s1_roja)
    shutil.copy2(pdf_j3_roja, POR_FIRMAR / pdf_j3_roja.name)
    shutil.copy2(pdf_s1_roja, POR_FIRMAR / pdf_s1_roja.name)

    # 3. Incidentes A4 — Firmados Digitalmente para SIREJ-WEB (< 1.8 MB)
    html_j3_sig = OUT_SIREJ / "incidente_j3_10169733_firmado.html"
    html_s1_sig = OUT_SIREJ / "incidente_sala_10169733_firmado.html"
    html_j3_sig.write_text(build_memorial_html(is_sala=False, qr_b64=qr_b64, sigs_b64=sigs_b64, pruebas=pruebas, xhr_sha=xhr_sha), encoding="utf-8")
    html_s1_sig.write_text(build_memorial_html(is_sala=True, qr_b64=qr_b64, sigs_b64=sigs_b64, pruebas=pruebas, xhr_sha=xhr_sha), encoding="utf-8")

    pdf_j3_sig = OUT_SIREJ / "01_JUZGADO_3_TRABAJO__NUREJ_10169733__SARAH_LOAYZA_INCIDENTE_NULIDAD_DOBLE_CUADERNO_PROCESAL_FIRMADO_QR_A4.pdf"
    pdf_s1_sig = OUT_SIREJ / "01_SALA_SOCIAL_1RA__NUREJ_10169733__SARAH_LOAYZA_INCIDENTE_ESPEJO_DOBLE_CUADERNO_Y_AUTO515_FIRMADO_QR_A4.pdf"
    info_j3_sig = chrome_html_to_pdf(html_j3_sig, pdf_j3_sig)
    info_s1_sig = chrome_html_to_pdf(html_s1_sig, pdf_s1_sig)

    # 4. Dossier 20 Pruebas SHA-256 (Unificado Carpeta Roja + 2 Tomos < 1.8 MB para SIREJ-WEB)
    html_dos_all = HTML_DIR / "dossier_20_pruebas_sarah_unificado_10169733_v2.html"
    html_dos_t1 = HTML_DIR / "dossier_20_pruebas_sarah_tomo1_10169733_v2.html"
    html_dos_t2 = HTML_DIR / "dossier_20_pruebas_sarah_tomo2_10169733_v2.html"
    html_dos_all.write_text(build_dossier_html(pruebas, "EDICIÓN ÍNTEGRA UNIFICADA — 20 PRUEBAS (S-01 A S-20)", qr_b64), encoding="utf-8")
    html_dos_t1.write_text(build_dossier_html(pruebas[:10], "TOMO I DE II — PRUEBAS S-01 A S-10", qr_b64), encoding="utf-8")
    html_dos_t2.write_text(build_dossier_html(pruebas[10:], "TOMO II DE II — PRUEBAS S-11 A S-20", qr_b64), encoding="utf-8")

    pdf_dos_roja = RED_DIR / "ENVIAR_AL_JUZGADO_3_DEL_TRABAJO_Y_SALA_SOCIAL_1RA_SUCRE__NUREJ_10169733__SARAH_LOAYZA_DOSSIER_20_PRUEBAS_SHA256_DOBLE_CUADERNO_PROCESAL_01DIC2026_A4.pdf"
    pdf_t1 = OUT_SIREJ / "02_DOSSIER_20_PRUEBAS_SHA256_NUREJ_10169733_TOMO_I_DE_II_SIREJ_CLONADO_1010169733_PLANILLA_Y_AUTOS_BLANCOS_A4.pdf"
    pdf_t2 = OUT_SIREJ / "03_DOSSIER_20_PRUEBAS_SHA256_NUREJ_10169733_TOMO_II_DE_II_APREMIO_6_NUREJ10_CARGOS_SEPREC_QR_Y_AV131_A4.pdf"
    info_dos_roja = chrome_html_to_pdf(html_dos_all, pdf_dos_roja)
    shutil.copy2(pdf_dos_roja, POR_FIRMAR / pdf_dos_roja.name)
    shutil.copy2(pdf_dos_roja, VAULT / pdf_dos_roja.name)
    info_t1 = chrome_html_to_pdf(html_dos_t1, pdf_t1)
    info_t2 = chrome_html_to_pdf(html_dos_t2, pdf_t2)

    # 5. Word .docx editables
    docx_j3 = POR_FIRMAR / "INCIDENTE_NULIDAD_DOBLE_CUADERNO_PROCESAL__NUREJ_10169733__SARAH_LOAYZA_JUZGADO_3_01DIC2026.docx"
    docx_s1 = POR_FIRMAR / "INCIDENTE_ESPEJO_NULIDAD_DOBLE_CUADERNO_Y_AUTO515__NUREJ_10169733__SARAH_LOAYZA_SALA_SOCIAL_1RA_01DIC2026.docx"
    build_docx_memorial(docx_j3, is_sala=False, pruebas=pruebas, sigs_paths=sigs_paths)
    build_docx_memorial(docx_s1, is_sala=True, pruebas=pruebas, sigs_paths=sigs_paths)
    shutil.copy2(docx_j3, DOCX_DIR / docx_j3.name)
    shutil.copy2(docx_s1, DOCX_DIR / docx_s1.name)

    man = {
        "nurej": "10169733",
        "nurej_clonado_impugnado": "1010169733",
        "causa": "63/2024",
        "idexpediente": 391955,
        "total_actuados_sirej": 203,
        "fecha_compilacion": "2026-12-01",
        "cero_envios_automaticos": True,
        "carpeta_roja_a4": {
            "incidente_juzgado_3": info_j3_roja,
            "incidente_espejo_sala_social_1ra": info_s1_roja,
            "dossier_20_pruebas_unificado": info_dos_roja,
        },
        "lote_firmado_listo_sirej_web": {
            "incidente_juzgado_3_firmado": info_j3_sig,
            "incidente_sala_social_1ra_firmado": info_s1_sig,
            "tomo_I_pruebas": info_t1,
            "tomo_II_pruebas": info_t2,
        },
        "docx_editables": [str(docx_j3), str(docx_s1)],
        "auditoria_faltantes_y_duplicados": aud_summary,
        "total_pruebas_sha256": len(pruebas),
    }
    for mp in (OUT_SIREJ / "manifiesto_doble_cuaderno_10169733.json", POR_FIRMAR / "manifiesto_doble_cuaderno_10169733.json", VAULT / "manifiesto_doble_cuaderno_10169733.json"):
        mp.write_text(json.dumps(man, indent=2, ensure_ascii=False), encoding="utf-8")

    print(json.dumps(man, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
