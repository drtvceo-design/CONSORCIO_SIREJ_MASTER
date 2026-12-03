#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
construir_incidentes_nulidad_cuaderno_paralelo_sarah_10169733.py

Genera el paquete cripto-forense completo del caso SARAH IRMA LOAYZA ROJAS
(NUREJ legítimo 10169733 vs. código clonado inexistente 1010169733 · Causa N° 63/2024 ·
idexpediente=391955 · Juzgado 3° del Trabajo idunidad=18010003 y Sala Social 1ª idunidad=18168005):

  1. Bóveda 20 Pruebas Reales SHA-256 (láminas grises A4 + láminas zoom HTML + symlinks).
  2. INCIDENTE AUTÓNOMO DE NULIDAD EN EL JUZGADO 3° DEL TRABAJO DE SUCRE
     (integrando I.- FUNDAMENTOS JURÍDICOS y II.- ANTECEDENTES Y 12 DIVERGENCIAS SIREJ VS. CUADERNO FÍSICO,
      firmado por Lic. Marvin Medrano por VASER LIPO CENTER S.R.L., Dr. Ignacio Tapia bajo reserva Art. 195 C.Com.,
      y Abog. Julio César Saavedra RPA 5571820JCSG · PDF A4 < 1.8 MB + Carpeta Roja + Word .docx).
  3. INCIDENTE ESPEJO DE NULIDAD, SANEAMIENTO DE OFICIO Y EJECUCIÓN DEL AUTO DE COMPULSA N° 20/2026
     ANTE LA SALA SOCIAL Y ADMINISTRATIVA PRIMERA (PDF A4 < 1.8 MB + Carpeta Roja + Word .docx).
  4. DOSSIER FORENSE DE 20 PRUEBAS SHA-256 (Unificado en Carpeta Roja + 2 Tomos < 1.7 MB para SIREJ-WEB).

Aislamiento estricto Juzgado 3° Laboral (cero mezcla con otros juzgados). Cero envíos automáticos sin orden expresa.
"""

from __future__ import annotations

import base64
import hashlib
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
VAULT = BASE / "16_DOSSIER_NULIDAD_CUADERNO_PARALELO_SARAH_LOAYZA_10169733_01DIC2026"
SYM_DIR = VAULT / "01_ACOPIO_ORIGINAL_SYMLINKS_SHA256"
GRAY_DIR = VAULT / "02_LAMINAS_GRISES_A4_ALTO_CONTRASTE"
ZOOM_DIR = VAULT / "03_LAMINAS_ZOOM_PORTAL_HTML"
SIGS_DIR = VAULT / "04_FIRMAS_NITIDAS_SOCIETARIAS"
DOCX_DIR = VAULT / "05_WORD_DOCX_EDITABLES_CON_PRUEBAS_Y_FIRMAS"
HTML_DIR = VAULT / "06_HTML_FUENTE_IMPRESION_A4"

OUT_SIREJ = BASE / "02_FIRMADOS_LISTOS" / "ENVIO_SARAH_10169733_01DIC2026"
RED_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
CHROME_BIN = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"

for d in (VAULT, SYM_DIR, GRAY_DIR, ZOOM_DIR, SIGS_DIR, DOCX_DIR, HTML_DIR, OUT_SIREJ, RED_DIR):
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


def render_proof_plates(src: Path, page_1based: int, gray_dst: Path, zoom_dst: Path) -> None:
    if src.suffix.lower() == ".pdf":
        doc = pdfium.PdfDocument(str(src))
        idx = max(0, min(len(doc) - 1, page_1based - 1))
        pil = doc[idx].render(scale=2.0).to_pil().convert("RGB")
        doc.close()
    else:
        pil = Image.open(src).convert("RGB")

    # Zoom color/grises nítido para Portal HTML
    w, h = pil.size
    max_w = 1280
    if w > max_w:
        pil_z = pil.resize((max_w, int(h * max_w / w)), Image.Resampling.LANCZOS)
    else:
        pil_z = pil.copy()
    pil_z.save(zoom_dst, format="JPEG", quality=82, optimize=True)

    # Lámina escala de grises puro A4 de alto contraste (<= 1150px ancho para mantener Tomos < 1.6 MB)
    g = ImageOps.autocontrast(pil.convert("L"), cutoff=1)
    gw, gh = g.size
    if gw > 1120:
        g = g.resize((1120, int(gh * 1120 / gw)), Image.Resampling.LANCZOS)
    g.save(gray_dst, format="JPEG", quality=76, optimize=True)


def chrome_html_to_pdf(html_path: Path, out_pdf: Path) -> dict:
    cmd = [
        CHROME_BIN,
        "--headless=new",
        "--disable-gpu",
        "--user-data-dir=/tmp/chrome_sarah_a4_profile",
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
    mb = round(out_pdf.stat().st_size / (1024 * 1024), 3)
    return {
        "path": str(out_pdf),
        "pages": len(PdfReader(str(out_pdf)).pages),
        "bytes": out_pdf.stat().st_size,
        "mb": mb,
        "sha256": sha256_file(out_pdf),
        "p1_top_band_min_lum": top_min,
        "blanks": blanks,
    }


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
* { box-sizing: border-box; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
body {
  margin: 0; padding: 0;
  font-family: "Times New Roman", Times, Georgia, serif;
  font-size: 12.2pt; line-height: 1.44; color: #000000; background: #ffffff; text-align: justify;
}
.nurej-box { border: 1.4pt solid #000; background: #f2f2f2; padding: 6pt 10pt; margin-bottom: 9pt; text-align: center; }
.nurej-main { font-size: 12.6pt; font-weight: bold; letter-spacing: 0.3pt; text-transform: uppercase; }
.nurej-sub { font-size: 9.8pt; color: #1a1a1a; margin-top: 2pt; }
.destinatario { font-size: 12.4pt; font-weight: bold; text-transform: uppercase; text-align: left; margin: 7pt 0; line-height: 1.32; }
.qr-banner { display: table; width: 100%; border: 0.9pt solid #222; background: #f7f7f7; padding: 5pt 8pt; margin-bottom: 9pt; }
.qr-cell-img { display: table-cell; width: 22mm; vertical-align: middle; text-align: center; }
.qr-cell-txt { display: table-cell; vertical-align: middle; padding-left: 7pt; font-size: 9.4pt; line-height: 1.3; text-align: justify; }
.suma-box { border: 1.1pt solid #000; border-left: 4pt solid #000; background: #f4f4f4; padding: 7pt 10pt; margin-bottom: 10pt; font-size: 10.8pt; line-height: 1.35; text-align: justify; }
.sec-hdr { border: 0.9pt solid #000; border-left: 4pt solid #000; background: #eaeaea; padding: 4.5pt 8pt; margin: 11pt 0 6pt 0; font-size: 11.4pt; font-weight: bold; text-transform: uppercase; text-align: left; page-break-after: avoid; }
p { margin: 0 0 7pt 0; }
ol, ul { margin: 3pt 0 8pt 18pt; padding: 0; }
li { margin-bottom: 4.5pt; text-align: justify; }
table.forense { width: 100%; border-collapse: collapse; margin: 6pt 0 9pt 0; font-size: 9.2pt; line-height: 1.26; }
table.forense th, table.forense td { border: 0.7pt solid #111; padding: 3.5pt 4.5pt; vertical-align: top; text-align: left; }
table.forense th { background: #e2e2e2; font-weight: bold; text-transform: uppercase; font-size: 8.6pt; }
code { font-family: "Courier New", Courier, monospace; font-size: 9.2pt; background: #efefef; padding: 0 2pt; }
.mini-plate { border: 0.8pt solid #222; padding: 5pt; margin: 7pt 0; background: #fafafa; page-break-inside: avoid; text-align: center; }
.mini-plate img { max-width: 136mm; max-height: 78mm; width: auto; height: auto; border: 0.5pt solid #555; }
.mini-cap { font-size: 8.8pt; margin-top: 3pt; text-align: justify; color: #111; }
.sig-block { page-break-inside: avoid; margin-top: 12pt; width: 100%; }
.sig-grid { display: table; width: 100%; table-layout: fixed; margin-top: 4pt; }
.sig-cell { display: table-cell; width: 33.33%; text-align: center; vertical-align: bottom; padding: 2pt 4pt; }
.sig-img-wrap { height: 22mm; display: flex; align-items: flex-end; justify-content: center; }
.sig-img-wrap img { max-height: 21mm; max-width: 44mm; width: auto; height: auto; }
.sig-line { border-top: 0.9pt solid #000; margin-top: 2pt; padding-top: 3pt; font-size: 8.4pt; line-height: 1.22; }
"""


BLOQUE_FUNDAMENTOS_JURIDICOS_HTML = """
<div class="sec-hdr">I.-) FUNDAMENTOS JURÍDICOS DE ORDEN PÚBLICO: INEXISTENCIA DE «CUADERNO PARALELO» Y NULIDAD DE OFICIO</div>
<p>En el marco del derecho positivo boliviano, no se encuentra tipificado ni reconocido instituto jurídico lícito alguno bajo la denominación de <strong>«cuaderno paralelo»</strong>. Por el contrario, el ordenamiento normativo vigente establece con carácter imperativo los principios de <strong>unicidad, indivisibilidad, publicidad y foliación cronológica de un expediente judicial único</strong> (Art. 99 de la Ley N° 439, aplicable directamente en materia social por remisión expresa del <strong>Art. 252 del Código Procesal del Trabajo</strong> y supremacía jerárquica del Art. 410.II de la CPE). En la praxis forense, disciplinaria y penal, la expresión «cuaderno procesal paralelo» (o gestión paralela y unilateral del sistema SIREJ) constituye la categorización técnica de una anomalía antijurídica que fractura la correspondencia entre el expediente físico, el Libro Diario y Libro de Tomas de Razón (Art. 95.I nums. 2 y 4 de la Ley N° 025), el registro informático oficial dotado de autenticidad legal (Art. 121 de la Ley N° 025) y los cargos oficiales físicos o telemáticos extendidos a las partes (Art. 78 de la Ley N° 164 y Ley N° 1080):</p>

<table class="forense">
  <thead>
    <tr><th style="width:24%">Denominación Técnica</th><th style="width:22%">Naturaleza Jurídica</th><th style="width:54%">Alcance y Base Normativa Verificada</th></tr>
  </thead>
  <tbody>
    <tr><td><strong>Expediente Judicial Único</strong></td><td>Figura legal obligatoria</td><td>Unidad documental única, foliada y cronológica que se abre con el primer memorial e incorpora sucesivamente toda actuación (Art. 99 CPC por remisión del Art. 252 CPT).</td></tr>
    <tr><td><strong>Testimonio de Alzada / Compulsa</strong></td><td>Pieza derivada lícita</td><td>Copia íntegra franqueada en 24 horas fatales (Art. 263.I CPC) para sustanciar apelaciones devolutivas o compulsas sin ocultar actuados (Arts. 101, 259.2 y 262 CPC).</td></tr>
    <tr><td><strong>Reposición de Expediente</strong></td><td>Saneamiento por extravío</td><td>Único trámite permitido ante pérdida parcial o total de fojas, resuelto por Auto Interlocutorio motivado (Art. 104 CPC).</td></tr>
    <tr><td><strong>Libro Diario y Toma de Razón</strong></td><td>Fe pública secretarial</td><td>Controles obligatorios donde Secretaría asienta pases a despacho y numeración correlativa anual inalterable de autos y sentencias (Art. 95.I nums. 2 y 4 Ley N° 025).</td></tr>
    <tr><td><strong>Cuaderno Procesal Paralelo / SIREJ Unilateral</strong></td><td><strong>Patología ilícita (nulidad y delito)</strong></td><td>Doble contabilidad procesal: invisibilizar envíos SIREJ-WEB (<code>idactuado=0</code>), emitir autos con número en blanco fuera de Toma de Razón y decretos mutilados a <code>NUREJ: 10</code> o clonar códigos inexistentes (<code>1010169733</code>) (Arts. 202, 363 bis, 198, 199, 154 y 173 CP).</td></tr>
  </tbody>
</table>

<p><strong>Jurisprudencia Constitucional Vinculante y Doctrina Legal Aplicable (Art. 203 CPE):</strong> <strong>1) SCP 0114/2025-S2 (10/03/2025) y SCP 0318/2019-S2:</strong> consagran la eficacia obligatoria de los memoriales digitales y códigos ópticos QR (Art. 78 Ley N° 164); excluir o invisibilizar envíos recepcionados vulnera el debido proceso y el acceso a la justicia; <strong>2) SCP 1662/2012 y Auto Supremo N° 0007/2025 (Sala Social TSJ, 10/02/2025):</strong> imponen la Verdad Material (Art. 180.I CPE) y la nulidad implícita o virtual de oficio (Art. 17.I Ley N° 025 y Arts. 105–106.I CPC) en procesos sociales ante lesiones de garantías constitucionales no convalidables (Art. 107.III <em>a contrario sensu</em> CPC); <strong>3) SCP 0450/2012 (cosa juzgada aparente) y SC 0731/2010-R:</strong> establecen que ninguna fase de ejecución adquiere firmeza válida cuando deriva de indefensión o suprime la defensa, habilitando el incidente autónomo de nulidad sin preclusión; <strong>4) SCP 0427/2013, AS 66/2019 y SC 1845/2004-R:</strong> invalidan actuaciones y notificaciones desviadas que impiden ejercer defensa efectiva; y <strong>5) Auto de Vista Firme N° 131/2026 (02/09/2026, Sala Social de Chuquisaca) y SCP 0140/2019-S2:</strong> consagran con autoridad de Cosa Juzgada la separación patrimonial societaria del socio cuotista (Art. 195 del Código de Comercio) y la nulidad de apremios dirigidos contra personas naturales por obligaciones de una S.R.L.</p>
"""


TABLA_12_DIVERGENCIAS_SARAH_HTML = """
<table class="forense">
  <thead>
    <tr><th style="width:17%">Hito / Fecha</th><th style="width:39%">Registro Oficial Servidor SIREJ (<code>10169733</code> · <code>idexpediente=391955</code>)</th><th style="width:44%">Fractura Material en Cuaderno Físico / Paralelo Verificada</th></tr>
  </thead>
  <tbody>
    <tr><td><strong>DIV-01 · Lista Partes vs. SEPREC</strong></td><td>Inscribe el rótulo comercial sin personería <code>CLINICA VASER LIPO CENTER</code> (id=1826929) e <code>IGNACIO PASTOR TAPIA VARGAS</code> (id=1826930), omitiendo a <code>VASER LIPO CENTER S.R.L.</code> y <code>Lic. Marvin Medrano</code>.</td><td>En el Auto s/n de 15/09/2026 (Vistos) la Jueza reconoce al <em>«representante legal de Vaser Lipo Center S.R.L.»</em>, pero en el Decreto <code>NUREJ: 10</code> de 19/11/2026 contradice sus propios actos declarando que <em>«Marvin Gilmar Medrano Chamos no es parte»</em>.</td></tr>
    <tr><td><strong>DIV-02 · 27/08/2026 17:53:08</strong></td><td>Fila [107] (<code>idseg=18219924</code>, usr=GGJJ0): <code>PLANILLA DE LIQUIDACION (-)</code> sin número.</td><td>La planilla de <code>fs. 394</code> por Bs. 545.156,64 invoca por plantilla una <strong>Sentencia ajena N° 60/2024</strong> y suprime el Reconocimiento de Deuda con huella de Sarah y Cecilia Loayza por <strong>Bs. 163.305,00</strong> (<code>10/07/2024</code>, <code>fs. 393–395</code>, radicado en <code>NUREJ 10215380</code>).</td></tr>
    <tr><td><strong>DIV-03 · 15/09 y 23/09/2026</strong></td><td>Fila [124] (<code>idseg=18297764</code>): <code>AUTO, (conminatoria)</code> s/n; Fila [139] (<code>idseg=18336400</code>): <code>AUTO, (-)</code> sin consignar número en tabla.</td><td><strong>1er Auto en Blanco</strong> el 15/09/2026 (<code>Auto Nº [vacío]</code>); y retención por &gt;57 días de la alzada contra el <code>Auto N° 515</code> de 23/09 (<code>fs. 455–457v</code>) pese a recaudos pagados el 30/09 certificados por el <code>Auto de Compulsa N° 20/2026</code>.</td></tr>
    <tr><td><strong>DIV-04 · 18/09 y 21/09/2026</strong></td><td>Fila [129] (<code>idseg=18315398</code>) y Fila [134] (<code>idseg=18322868</code>, dictado en <strong>17s</strong> de sincronía con 10172236): <code>DECRETO (-)</code>.</td><td><strong>1er y 2do Decretos Mutilados</strong> con encabezado <strong><code>NUREJ: 10 | CAUSA: [en blanco]</code></strong> y frase truncada (<em>«Solo con resoluciones d...»</em>).</td></tr>
    <tr><td><strong>DIV-05 · 29/09/2026 11:42 y 11:59</strong></td><td>Filas [155] (<code>18359586</code>) y [156] (<code>18359819</code>). El servidor <code>wssirej</code> certifica para el código de 10 dígitos <code>1010169733</code>: <strong><code>{"id": -999, "idunidad": -999}</code> (INEXISTENTE)</strong>.</td><td><strong>2do y 3er Autos con Número en Blanco</strong>: uno sin Causa y el otro <strong>clonando el NUREJ a 10 dígitos (<code>1010169733</code>)</strong>, citando fojas invertidas (<code>fs. 431-425</code>) e imponiendo multas de Bs. 500 y Bs. 1.000 fuera de Toma de Razón.</td></tr>
    <tr><td><strong>DIV-06 · 16/10/2026 09:08:48</strong></td><td>Fila [165] (05/10): expediente en Sala Social 1ª; Fila [169] (<code>idseg=18434091</code>): <code>AUTO, (Mandamiento de apremio)</code> s/n en sincronía matinal con 10172236.</td><td><strong>4to Auto con Número en Blanco</strong> (intercalado entre <code>fs. 108 y 109</code>) ordenando <strong>apremio en San Roque</strong> contra el socio cuotista Dr. Ignacio Tapia por Bs. 545.156,63, violando el <code>Auto Compulsa 20/2026</code>, la <code>Revocatoria 173/2022</code> y el <code>AV Firme N° 131/2026</code> (Art. 195 C.Com.).</td></tr>
    <tr><td><strong>DIV-07 · 06/11/2026 18:09:35</strong></td><td>Fila [177] (<code>idseg=18523911</code>, EDM00) y [178] (<code>18524340</code>, DGCA1, en sincronía de <strong>9s</strong> con 10172236): devolución sin publicar auto y apagando <code>idlugarsecundario=-999</code>.</td><td>Devolución opaca sin registro digital del auto superior y bloqueo del selector secundario hacia Sala Social 1ª.</td></tr>
    <tr><td><strong>DIV-08 · 10/11/2026 15:43:12</strong></td><td>Fila [187] (<code>idseg=18534513</code>, BVG00) tras memoriales <code>18528624</code> y <code>18533191</code>: <code>DECRETO (-)</code>.</td><td><strong>3er Decreto Mutilado <code>NUREJ: 10 | CAUSA: [en blanco]</code></strong>: rechaza por simple proveído (sin Auto Interlocutorio, Arts. 210–211 CPC) reposición, compensación y niega valor probatorio a los códigos <code>QR</code> contra el Art. 78 Ley N° 164 y SCP 0114/2025-S2.</td></tr>
    <tr><td><strong>DIV-09 · 12/11/2026 10:54:38</strong></td><td>Fila [191] (<code>idseg=18545487</code>, BVG00): <code>DECRETO (-)</code>.</td><td><strong>4to Decreto Mutilado <code>NUREJ: 10 | CAUSA: [en blanco]</code></strong>: frena el desglose de <code>fs. 393–395</code> inventando que el <code>RPA 5571820JCSG</code> <em>«no coincide con el registro en el Ministerio de Gobierno»</em> [sic — depende del Ministerio de Justicia y está validado en SIREJ].</td></tr>
    <tr><td><strong>DIV-10 · 17/11 y 18/11/2026</strong></td><td>Fila [194] (<code>idseg=18563595</code>, 9 págs. en servidor): ingreso de Credencial Original RPA + Otrosí 2° pidiendo certificar <code>NUREJ: 10</code>. Fila [196] (<code>18569918</code>): <code>DECRETO (-)</code>.</td><td><strong>5to Decreto Mutilado <code>NUREJ: 10 | CAUSA: [en blanco]</code></strong>: silencia la Credencial RPA presentada, omite certificar el motivo del <code>NUREJ: 10</code> y exige evasivamente <em>«acredite personería»</em>.</td></tr>
    <tr><td><strong>DIV-11 · 18/11 y 19/11/2026</strong></td><td>Fila [198] (<code>idseg=18570637</code>): reingreso de personería SEPREC/SINPLU QR. Fila [201] (<code>18577756</code>, BVG00): <code>DECRETO, (-)</code>.</td><td><strong>6to Decreto Mutilado <code>NUREJ: 10 | CAUSA: [en blanco]</code></strong>: manda hacer seguimiento por <code>SIREJ Web</code> y declara que <em>«Marvin Gilmar Medrano Chamos no es parte del proceso»</em>, dejando en indefensión absoluta a <code>VASER LIPO CENTER S.R.L.</code>.</td></tr>
    <tr><td><strong>DIV-12 · 26/11 al 01/12/2026</strong></td><td><code>actuadosexternos = []</code> (<strong>VACÍO EN CERO</strong>) y <code>seguimiento</code> congelado en el 20/11/2026; <strong>43 sincronías &lt;=180s</strong> con <code>10172236</code> y salto de <strong>602 números</strong> en Toma de Razón del Juzgado 3° (Auto 636 vs Auto 34 en <code>10140091</code>).</td><td>Oculta e invisibiliza al 100% (<code>idactuado=0</code>) nuestros dos envíos oficiales con comprobante sellado: <strong>Cargo SIREJ-WEB N° <code>18611679</code></strong> (26/11 21:09 en Sala Social 1ª) y <strong>Comprobante <code>06B</code></strong> (27/11 13:57 en Juzgado 3°).</td></tr>
  </tbody>
</table>
"""


def build_firmas_societarias_html(sigs_b64: dict[str, str]) -> str:
    return f"""
    <div class="sig-block">
      <p style="text-align:center; font-weight:bold; margin-bottom:4pt;">Será Estricta Justicia.&nbsp;&nbsp;&nbsp;&nbsp;Sucre, 01 de diciembre de 2026.</p>
      <div class="sig-grid">
        <div class="sig-cell">
          <div class="sig-img-wrap"><img src="{sigs_b64['marvin']}" alt="Firma Marvin Medrano" /></div>
          <div class="sig-line"><strong>LIC. MARVIN GILMAR MEDRANO CHAMOSO</strong><br>C.I. N° 12740296 · ÚNICO REP. LEGAL<br><strong>VASER LIPO CENTER S.R.L.</strong> (NIT/SEPREC 183728027)<br>Poder N° 224/2026 · QR: GX5X12Y891 / F37moRvsfJC2</div>
        </div>
        <div class="sig-cell">
          <div class="sig-img-wrap"><img src="{sigs_b64['tapia']}" alt="Firma Ignacio Tapia" /></div>
          <div class="sig-line"><strong>DR. IGNACIO PASTOR TAPIA VARGAS</strong><br>C.I. N° 1115682 CH. · Socio Cuotista<br>Comparece <em>ad cautelam</em> bajo reserva expresa del<br>velo societario (Art. 195 C.Com. y AV Firme 131/2026)</div>
        </div>
        <div class="sig-cell">
          <div class="sig-img-wrap"><img src="{sigs_b64['abogado']}" alt="Firma Abogado" /></div>
          <div class="sig-line"><strong>DR. JULIO CÉSAR SAAVEDRA GONZALES</strong><br>ABOGADO PATROCINANTE<br>Matrícula RPA N° 5571820JCSG · Vigente 2026–2032</div>
        </div>
      </div>
    </div>
    """


def build_memorial_juzgado3_html(qr_b64: str, sigs_b64: dict[str, str], plates_b64: dict[str, str]) -> str:
    css = CSS_FORENSE_A4.replace(
        "__CINTILLA__",
        "NUREJ LEGÍTIMO: 10169733 (CAUSA 63/2024 · IDEXP 391955) | INCIDENTE NULIDAD CUADERNO PARALELO — JUZGADO 3° TRABAJO",
    )
    firmas = build_firmas_societarias_html(sigs_b64)
    return f"""<!DOCTYPE html>
<html lang="es">
<head><meta charset="UTF-8" /><title>INCIDENTE_NULIDAD_SARAH_JUZGADO3_10169733</title><style>{css}</style></head>
<body>
<div class="nurej-box">
  <div class="nurej-main">NUREJ LEGÍTIMO: 10169733 — CAUSA SOCIAL N° 63/2024 (IDEXPEDIENTE SIREJ: 391955)</div>
  <div class="nurej-sub">Impugnación del Código Clonado Inexistente «1010169733» (wssirej id: -999), 6 Decretos «NUREJ: 10» y 4 Autos con Número en Blanco · En Alzada/Compulsa conexa ante Sala Social 1ª (Auto Compulsa N° 20/2026)</div>
</div>

<div class="destinatario">SEÑORA JUEZA DE PARTIDO TERCERO DEL TRABAJO Y SEGURIDAD SOCIAL DE LA CAPITAL — SUCRE.—</div>

<div class="qr-banner">
  <div class="qr-cell-img"><img src="{qr_b64}" style="width:19mm; height:19mm; border:0.6pt solid #000; padding:1pt;" alt="QR" /></div>
  <div class="qr-cell-txt">
    <strong>VERIFICACIÓN CRIPTOGRÁFICA EN 3 SEGUNDOS (ART. 78.I LEY N° 164, LEY N° 1080 Y SCP 0114/2025-S2):</strong>
    El Código QR adjunto acredita en línea la personería comercial vigente de <strong>VASER LIPO CENTER S.R.L.</strong> (Cert. SEPREC N° <code>1176350/2026</code> · <code>QR: GX5X12Y891</code> · NIT <code>183728027</code>), el <strong>Poder Especial N° 224/2026</strong> del Lic. Marvin Gilmar Medrano Chamoso (<code>QR SINPLU: F37moRvsfJC2</code>), la <code>Revocatoria N° 173/2022</code>, la Credencial <code>RPA 5571820JCSG</code> y las 20 láminas con huella <code>SHA-256</code> del nodo oficial <code>ojsirejch.oj.gob.bo:8012</code>.
  </div>
</div>

<div class="suma-box">
  <strong><u>SUMA SIMÉTRICA:</u></strong>
  <strong>1)</strong> PROMUEVE INCIDENTE AUTÓNOMO DE NULIDAD ABSOLUTA INSUBSANABLE DE ORDEN PÚBLICO POR FRACTURA DE UNICIDAD PROCESAL Y EXISTENCIA PROBADA DE «CUADERNO PROCESAL PARALELO» (ART. 252 CPT CONC. ARTS. 5, 99, 100, 104, 105, 106.I Y 107.III LEY N° 439; ARTS. 17.I, 94.I, 95.I Y 121 LEY N° 025; SCP 0114/2025-S2, SCP 0450/2012 Y AS 0007/2025), ACREDITADO EN DOCE (12) DIVERGENCIAS ENTRE «SIREJ» (<code>IDEXPEDIENTE=391955</code>) Y EL CUADERNO FÍSICO;
  <strong>2)</strong> DENUNCIA SEIS (6) DECRETOS MUTILADOS A «NUREJ: 10 | CAUSA: [EN BLANCO]» (18/09, 21/09, 10/11, 12/11, 18/11 Y 19/11/2026), CUATRO (4) AUTOS CON NÚMERO EN BLANCO FUERA DE TOMA DE RAZÓN, CLONACIÓN DEL CÓDIGO INEXISTENTE DE 10 DÍGITOS «1010169733» (<code>WSSIREJ ID: -999</code>) E INVISIBILIZACIÓN TOTAL DE LOS ENVÍOS «SIREJ-WEB» <code>18611679</code> Y <code>06B</code> (<code>IDACTUADO=0</code>);
  <strong>3)</strong> EXIGE RECONOCIMIENTO PLENO Y ALTA EN «LISTA PARTES» DE «VASER LIPO CENTER S.R.L.» Y SU ÚNICO REPRESENTANTE LEGAL LIC. MARVIN GILMAR MEDRANO CHAMOSO (PODER N° 224/2026 QR), Y NULIDAD RADICAL DEL AUTO EN BLANCO DE APREMIO DE 16/10/2026 CONTRA EL SOCIO CUOTISTA POR COSA JUZGADA DEL AUTO DE VISTA FIRME N° 131/2026 (ART. 195 C.COM.), AUTO DE COMPULSA N° 20/2026 Y DEUDA LÍQUIDA DE BS. 163.305,00 (<code>FS. 393–395</code> · <code>NUREJ 10215380</code>);
  <strong>4)</strong> CONMINA EJECUCIÓN MATERIAL DEL DESGLOSE DE <code>FS. 393–395</code> YA ORDENADO EL 12/11 (HABIÉNDOSE ACREDITADO CREDENCIAL RPA EN CARGO <code>18563595</code>), ELEVACIÓN DEL TESTIMONIO DEL AUTO N° 515 A SALA SOCIAL 1ª Y CERTIFICACIÓN DEL LIBRO DE TOMAS DE RAZÓN;
  <strong>5)</strong> EXIGE RESOLUCIÓN POR AUTO INTERLOCUTORIO NUMERADO Y MOTIVADO (ARTS. 210–211 CPC), INTERPONIENDO EN SUBSIDIO REPOSICIÓN ATEMPORAL CON APELACIÓN ALTERNATIVA EN EFECTO DEVOLUTIVO (ART. 252 CPT Y ARTS. 253–260 CPC) Y SUSPENSIÓN PROVISIONAL DE MANDAMIENTOS (ART. 400.II CPC).— OTROSÍES CON DOSSIER DE 20 PRUEBAS SHA-256.
</div>

<p><strong>1. VASER LIPO CENTER S.R.L.</strong>, sociedad comercial legalmente inscrita en el Registro de Comercio de Bolivia bajo <strong>Matrícula/NIT N° 183728027</strong> (Certificado SEPREC N° <code>1176350/2026</code>, <code>QR: GX5X12Y891</code>), representada única y exclusivamente por su Gerente y Apoderado Legal <strong>LIC. MARVIN GILMAR MEDRANO CHAMOSO</strong> (C.I. N° 12740296, <strong>Poder Especial N° 224/2026</strong> verificable por <code>QR SINPLU: F37moRvsfJC2</code>, Art. 120 <em>in fine</em> CPT), en sucesión registral al Poder N° 149/2019; y <strong>2. DR. IGNACIO PASTOR TAPIA VARGAS</strong> (C.I. N° 1115682 CH.), compareciendo <strong>única y exclusivamente <em>ad cautelam</em> bajo expresa reserva del velo societario</strong> en su condición de socio cuotista no administrador desvinculado de toda representación desde la <strong>Escritura Pública de Revocatoria N° 173/2022</strong> (DIRNOPLU 0273873), amparado por el <strong>Art. 195 del Código de Comercio</strong>, la <strong>SCP 0140/2019-S2</strong> y la Cosa Juzgada del <strong>Auto de Vista Firme N° 131/2026 de 02/09/2026</strong>; patrocinados por el <strong>DR. JULIO CÉSAR SAAVEDRA GONZALES</strong> (Matrícula <strong>RPA N° 5571820JCSG</strong> vigente 2026–2032, acreditada en <code>Cargo 18563595</code>), única y exclusivamente dentro del <strong>NUREJ LEGÍTIMO 10169733 (Causa N° 63/2024, seguida por Sarah Irma Loayza Rojas, sin convalidar jamás el registro fantasma inexistente «1010169733»)</strong>, ante Su Autoridad con respeto exponemos, probamos y pedimos:</p>

{BLOQUE_FUNDAMENTOS_JURIDICOS_HTML}

<div class="sec-hdr">II.-) ANTECEDENTES Y DESARROLLO CRONOLÓGICO DE LOS HECHOS: LAS DOCE (12) DIVERGENCIAS VERIFICADAS ENTRE «SIREJ» Y EL CUADERNO FÍSICO</div>

<p>Practicada al 01/12/2026 la auditoría informática de solo lectura sobre el servidor departamental <code>ojsirejch.oj.gob.bo:8012</code> (<code>idexpediente=391955</code>, 203 actuados en <code>seguimiento</code>, 5 PDFs internos descargados y auditados y 125 registros en pizarra) frente a las piezas notificadas en soporte papel, quedan probadas con certeza matemática <strong>doce (12) fracturas constitutivas de Cuaderno Procesal Paralelo</strong>:</p>

{TABLA_12_DIVERGENCIAS_SARAH_HTML}

<div class="mini-plate">
  <img src="{plates_b64['PRUEBA_S04']}" alt="Consulta 1010169733 id -999" />
  <div class="mini-cap"><strong>Facsímil Probatorio 1 (`PRUEBA_S04` y `PRUEBA_S12`):</strong> Respuesta oficial del servidor <code>wssirej.organojudicial.gob.bo</code> certificando que el código de 10 dígitos <code>1010169733</code> estampado en el Auto en blanco del 29/09/2026 devuelve <code>{{"id": -999, "idunidad": -999}}</code> (INEXISTENTE EN EL ÓRGANO JUDICIAL).</div>
</div>

<div class="mini-plate">
  <img src="{plates_b64['PRUEBA_S18']}" alt="Decreto 19/11/2026 NUREJ 10 excluye Marvin" />
  <div class="mini-cap"><strong>Facsímil Probatorio 2 (`PRUEBA_S18` — PDF oficial interno SIREJ `idseg=18577756` de 19/11/2026):</strong> Emitido por 6ª vez con encabezado mutilado <code>NUREJ: 10 | CAUSA: [en blanco]</code>; ordena seguir el proceso mediante un <code>SIREJ Web</code> donde nuestros escritos están invisibilizados (<code>idactuado=0</code>) y excluye al único Representante Legal inscrito en SEPREC (<em>«Marvin Gilmar Medrano Chamos no es parte»</em>) contradiciendo el propio Auto s/n de 15/09/2026.</div>
</div>

<div class="sec-hdr">III.-) INEJECUTABILIDAD DEL APREMIO EN BLANCO DE 16/10/2026 (ART. 195 C.COM. Y AV 131/2026) Y COMPENSACIÓN LÍQUIDA DE BS. 163.305,00 (FS. 393–395)</div>

<p><strong>1. Cosa Juzgada sobre Separación Patrimonial Societaria:</strong> En este mismo Distrito Judicial, la Sala Social y Administrativa dictó el <strong>Auto de Vista Firme N° 131/2026 de 02/09/2026</strong> estableciendo que las obligaciones sociales recaen exclusivamente sobre el patrimonio de la persona jurídica empleadora (<strong>VASER LIPO CENTER S.R.L.</strong>) y jamás sobre la libertad personal ni los bienes propios del socio cuotista <strong>Dr. Ignacio Pastor Tapia Vargas</strong> (Art. 195 Código de Comercio, Art. 52 y 308 CPE y SCP 0140/2019-S2). Librar mandamiento de apremio a la cárcel de San Roque mediante un <strong>Auto con Número en Blanco (16/10/2026)</strong> contra quien revocó su mandato en 2022 (<code>E.P. N° 173/2022</code>), mientras pendía en Sala el <strong>Auto de Compulsa N° 20/2026</strong>, constituye actuación nula de pleno derecho (Art. 122 CPE y Art. 106.I CPC).</p>

<p><strong>2. Fraude en la Planilla de <code>fs. 394</code> y Deuda Reconocida con Huella Digital por Bs. 163.305,00 (<code>fs. 393–395</code>):</strong> La planilla del 27/08/2026 cita por plantilla una <strong>Sentencia ajena N° 60/2024</strong> y omite deliberadamente el <strong>Documento Privado de Reconocimiento de Deuda suscrito con impresión dactilar el 10/07/2024 por Sarah Irma Loayza Rojas y Cecilia Loayza por Bs. 163.305,00</strong> (cursante a <code>fs. 393–395</code> y radicado en cobro judicial bajo <code>NUREJ 10215380</code>), cuyo desglose ordenado el 12/11/2026 fue indebidamente retenido pese a haberse presentado en original la Credencial <code>RPA 5571820JCSG</code> el 17/11/2026 (<code>Cargo 18563595</code>).</p>

<div class="sec-hdr">IV.-) PETITORIO SIMÉTRICO Y RECURSOS SUBSIDIARIOS</div>

<p>Por lo expuesto y probado documental e informáticamente, solicitamos a Su Autoridad emitir <strong>AUTO INTERLOCUTORIO EXPRESO, NUMERADO EN EL LIBRO DE TOMAS DE RAZÓN Y DEBIDAMENTE MOTIVADO (Arts. 210 y 211 CPC; prohibición de simple proveído evasivo o encabezado «NUREJ: 10»)</strong> disponiendo:</p>
<ol>
  <li><strong>ADMITIR Y DECLARAR PROBADO EL INCIDENTE AUTÓNOMO DE NULIDAD ABSOLUTA POR FRACTURA DE UNICIDAD Y CUADERNO PROCESAL PARALELO</strong> (Art. 252 CPT; Arts. 99, 105 y 106.I CPC; Art. 17.I Ley N° 025), <strong>ANULANDO Y DEJANDO SIN VALOR LEGAL:</strong> (a) los seis (6) decretos mutilados a <code>NUREJ: 10 | CAUSA: [en blanco]</code> (18/09, 21/09, 10/11, 12/11, 18/11 y 19/11/2026); (b) los cuatro (4) Autos con Número en Blanco (15/09, 29/09 x2 —incluido el código clonado inexistente <code>1010169733</code>— y el Auto en blanco de apremio de 16/10/2026); y (c) la planilla viciada de <code>fs. 394</code> que invoca una Sentencia ajena N° 60/2024.</li>
  <li><strong>ORDENAR LA INMEDIATA RECTIFICACIÓN Y ALTA EN «LISTA DE PARTES» DEL SISTEMA SIREJ</strong> incorporando a la única razón social empleadora <strong>VASER LIPO CENTER S.R.L. (NIT/SEPREC 183728027)</strong> representada legalmente por el <strong>Lic. Marvin Gilmar Medrano Chamoso (Poder N° 224/2026 QR)</strong>, excluyendo de toda ejecución o apremio personal al socio cuotista <strong>Dr. Ignacio Pastor Tapia Vargas</strong> en acatamiento del <strong>Art. 195 C.Com.</strong> y del <strong>Auto de Vista Firme N° 131/2026</strong>, dejando sin efecto cualquier mandamiento de apremio librado o pendiente.</li>
  <li><strong>ORDENAR POR SECRETARÍA EN EL DÍA:</strong> (a) el volcado e inscripción en <code>ACTUADOS</code> y <code>DOCUMENTOS EXTERNOS</code> de los envíos oficiales invisibilizados (<code>Cargo SIREJ-WEB N° 18611679</code> de 26/11 y <code>Comprobante 06B</code> de 27/11); (b) la entrega material inmediata del desglose y fotocopias legalizadas de <code>fs. 393–395</code> (Bs. 163.305,00) ya ordenados el 12/11 y cumplidos en <code>Cargo 18563595</code>; (c) la remisión en 24 horas a la Sala Social 1ª del testimonio completo de alzada contra el <code>Auto N° 515</code> conforme al <code>Auto de Compulsa N° 20/2026</code>; y (d) Certificación literal del Libro de Tomas de Razón más oficio a Jefatura Informática del TDJ sobre la generación de los 6 decretos <code>NUREJ: 10</code> y el código <code>1010169733</code>.</li>
  <li><strong>SUSPENSIÓN PROVISIONAL E INTERPOSICIÓN SUBSIDIARIA:</strong> Se disponga la abstención inmediata de todo acto coactivo o restrictivo de libertad mientras se sustancia la nulidad y falsedad denunciada (Art. 400.II CPC); y para el negado supuesto de rechazo o decreto evasivo, <strong>INTERPONEMOS EN SUBSIDIO RECURSO DE REPOSICIÓN ATEMPORAL BAJO ALTERNATIVA DE APELACIÓN EN EFECTO DEVOLUTIVO</strong> (Art. 252 CPT y Arts. 253, 254 y 260 CPC) ante la Sala Social y Administrativa Primera.</li>
</ol>

<p><strong>OTROSÍ PRIMERO (DOSSIER CRIPTO-FORENSE DE 20 PRUEBAS SHA-256 Y CÓDIGOS QR).-</strong> Acompañamos en calidad de prueba documental preconstituida y sobreviniente de verificación óptica en 3 segundos (Art. 78 Ley N° 164 y SCP 0114/2025-S2) el Dossier de 20 Láminas Reales con suma <code>SHA-256</code>.</p>
<p><strong>OTROSÍ SEGUNDO (COMUNICACIÓN ESPEJO A LA SALA SOCIAL PRIMERA).-</strong> Se cursa ejemplar espejo a la Sala Social y Administrativa Primera en resguardo del <code>Auto de Compulsa N° 20/2026</code> y del <code>Cargo SIREJ-WEB N° 18611679</code>.</p>
<p><strong>OTROSÍ TERCERO (DOMICILIO PROCESAL Y TELEMÁTICO).-</strong> Ratificamos Av. Colón N° 526 y domicilio telemático en Casillero SIREJ <strong>RPA N° 5571820JCSG</strong>, <strong>WhatsApp +591 69674560 y +591 76123237</strong> y <strong>Ciudadanía Digital C.I. N° 1115682</strong>.</p>

{firmas}
</body>
</html>"""


def build_memorial_sala_social1_html(qr_b64: str, sigs_b64: dict[str, str], plates_b64: dict[str, str]) -> str:
    css = CSS_FORENSE_A4.replace(
        "__CINTILLA__",
        "NUREJ: 10169733 · PREVENCIÓN SALA SOCIAL 1ª (AUTO COMPULSA N° 20/2026 FS. 613–614) | INCIDENTE NULIDAD Y SANEAMIENTO",
    )
    firmas = build_firmas_societarias_html(sigs_b64)
    return f"""<!DOCTYPE html>
<html lang="es">
<head><meta charset="UTF-8" /><title>INCIDENTE_ESPEJO_SARAH_SALA_SOCIAL1_10169733</title><style>{css}</style></head>
<body>
<div class="nurej-box">
  <div class="nurej-main">NUREJ LEGÍTIMO: 10169733 · REGISTRO DE PREVENCIÓN SALA SOCIAL 1ª: AUTO DE COMPULSA N° 20/2026 (FS. 613–614)</div>
  <div class="nurej-sub">Expediente Origen N° 63/2024 (Juzgado 3° del Trabajo · idexpediente=391955 · idunidad Sala=18168005) · Precedente Rector de Sala: Auto de Vista Firme N° 131/2026 (02/09/2026)</div>
</div>

<div class="destinatario">SEÑOR PRESIDENTE Y SEÑORES VOCALES DE LA SALA SOCIAL Y ADMINISTRATIVA PRIMERA DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA.—</div>

<div class="qr-banner">
  <div class="qr-cell-img"><img src="{qr_b64}" style="width:19mm; height:19mm; border:0.6pt solid #000; padding:1pt;" alt="QR" /></div>
  <div class="qr-cell-txt">
    <strong>VERIFICACIÓN ÓPTICA EN 3 SEGUNDOS ANTE EL TRIBUNAL DE ALZADA (ART. 78.I LEY N° 164 Y SCP 0114/2025-S2):</strong>
    El Código QR acredita en línea la personería comercial de <strong>VASER LIPO CENTER S.R.L.</strong> (<code>QR SEPREC: GX5X12Y891</code>), el <strong>Poder Especial N° 224/2026</strong> del Lic. Marvin Medrano (<code>QR SINPLU: F37moRvsfJC2</code>), la <code>Revocatoria N° 173/2022</code>, el <code>Cargo SIREJ-WEB N° 18611679</code> ingresado ante esta propia Sala el 26/11/2026 y las 20 pruebas con huella <code>SHA-256</code>.
  </div>
</div>

<div class="suma-box">
  <strong><u>SUMA SIMÉTRICA EN SEGUNDA INSTANCIA:</u></strong>
  <strong>1)</strong> PROMUEVE EN SEDE DE ALZADA INCIDENTE DE NULIDAD ABSOLUTA Y SOLICITA SANEAMIENTO PROCESAL DE OFICIO (ART. 17.I LEY N° 025; ART. 252 CPT CONC. ARTS. 99, 105, 106.I Y 281.II LEY N° 439; SCP 0114/2025-S2, SCP 0450/2012 Y AS 0007/2025) POR EXISTENCIA PROBADA DE «CUADERNO PROCESAL PARALELO» EN DOCE (12) DIVERGENCIAS ENTRE EL SERVIDOR «SIREJ» (<code>IDEXPEDIENTE=391955</code>) Y EL CUADERNO FÍSICO DEL JUZGADO 3° DEL TRABAJO;
  <strong>2)</strong> DENUNCIA INVISIBILIZACIÓN INFORMÁTICA (<code>IDACTUADO=0</code>) DEL <code>CARGO SIREJ-WEB N° 18611679</code> PRESENTADO ANTE ESTA PROPIA SALA EL 26/11/2026 (21:09:01) Y APAGADO DE <code>IDLUGARSECUNDARIO=-999</code> TRAS LA DEVOLUCIÓN SIN AUTO PUBLICADO DEL 06/11/2026, EXIGIENDO SU PASE INMEDIATO A VOCAL RELATOR;
  <strong>3)</strong> SOLICITA EJECUCIÓN EFECTIVA DEL <code>AUTO DE COMPULSA N° 20/2026</code> (FS. 613–614) CONMINANDO EN EL DÍA AL JUZGADO 3° (ARTS. 263.I Y 281.II CPC) A REMITIR EL TESTIMONIO ÍNTEGRO DEL <code>AUTO N° 515</code> RETENIDO POR MÁS DE 60 DÍAS PESE A RECAUDOS PAGADOS EL 30/09/2026;
  <strong>4)</strong> PIDE APLICACIÓN EN ESPEJO DEL PRECEDENTE VINCULANTE DE ESTA SALA (<code>AUTO DE VISTA FIRME N° 131/2026</code> DE 02/09/2026, ART. 195 C.COM.) ANULANDO EL AUTO EN BLANCO DE APREMIO DE 16/10/2026, LOS 6 DECRETOS «NUREJ: 10» (INCLUIDA LA EXCLUSIÓN DE MARVIN MEDRANO DEL 19/11) Y EL AUTO CLONADO «1010169733», CON MEDIDA CAUTELAR DE ABSTENCIÓN DE APREMIO.— OTROSÍES CON DOSSIER DE 20 PRUEBAS SHA-256.
</div>

<p><strong>1. VASER LIPO CENTER S.R.L.</strong> (NIT/SEPREC N° <code>183728027</code>, <code>QR: GX5X12Y891</code>), representada legalmente por su único apoderado <strong>LIC. MARVIN GILMAR MEDRANO CHAMOSO</strong> (C.I. N° 12740296, <strong>Poder Especial N° 224/2026</strong>, <code>QR: F37moRvsfJC2</code>); y <strong>2. DR. IGNACIO PASTOR TAPIA VARGAS</strong> (C.I. N° 1115682 CH.), compareciendo únicamente <em>ad cautelam</em> bajo reserva expresa del velo societario (Art. 195 C.Com., Revocatoria N° 173/2022 y <strong>Auto de Vista Firme N° 131/2026</strong>); asistidos por el <strong>DR. JULIO CÉSAR SAAVEDRA GONZALES</strong> (<strong>RPA N° 5571820JCSG</strong>), invocando la prevención jurisdiccional abierta por esta digna Sala mediante el <strong>Auto de Compulsa N° 20/2026 de 09/10/2026 (fs. 613–614)</strong> dentro del <strong>NUREJ 10169733 (Causa N° 63/2024 — Sarah Irma Loayza Rojas)</strong>, con todo respeto exponemos y pedimos:</p>

{BLOQUE_FUNDAMENTOS_JURIDICOS_HTML}

<div class="sec-hdr">II.-) ANTECEDENTES Y HECHOS SOMETIDOS A CONTROL SUPERIOR DE OFICIO (ART. 17.I LEY N° 025): LAS DOCE (12) DIVERGENCIAS Y EL BLOQUEO DE LA ALZADA</div>

<p>Sometemos al deber imperativo de revisión de oficio de este Tribunal de Segunda Instancia (Art. 17.I Ley N° 025 y Art. 106.I CPC) las <strong>doce (12) divergencias probadas</strong> entre el servidor oficial <code>ojsirejch.oj.gob.bo:8012</code> y los actuados del Juzgado 3° del Trabajo, mediante los cuales la Jueza <em>a quo</em> desacató en los hechos el <strong>Auto de Compulsa N° 20/2026</strong> y el <strong>Auto de Vista Firme N° 131/2026</strong> de esta propia Sala:</p>

{TABLA_12_DIVERGENCIAS_SARAH_HTML}

<div class="mini-plate">
  <img src="{plates_b64['PRUEBA_S19']}" alt="Comprobante Oficial SIREJ 18611679 Sala Social 1ra" />
  <div class="mini-cap"><strong>Facsímil Probatorio 1 (`PRUEBA_S19` vs. `PRUEBA_S03`):</strong> Comprobante Oficial emitido por el portal SIREJ del <code>Cargo N° 18611679</code> (26/11/2026 21:09:01) dirigido a <code>SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1. (18168005)</code>. Pese a su recepción electrónica válida, al 01/12/2026 la tabla <code>actuadosexternos</code> devuelve <strong>cero registros</strong> (<code>idactuado=0</code>), impidiendo que los señores Vocales conozcan nuestra Queja y Dossier Espejo.</div>
</div>

<div class="mini-plate">
  <img src="{plates_b64['PRUEBA_S14']}" alt="Auto en blanco de apremio 16/10/2026" />
  <div class="mini-cap"><strong>Facsímil Probatorio 2 (`PRUEBA_S14` — Auto con Número en Blanco de 16/10/2026):</strong> Emitido sin número de Toma de Razón mientras la causa radicaba en esta Sala bajo el <code>Auto de Compulsa N° 20/2026</code>, librando mandamiento de apremio a la cárcel de San Roque contra el socio cuotista Ignacio Tapia en abierta rebeldía contra el <code>Auto de Vista Firme N° 131/2026</code> (Art. 195 C.Com.).</div>
</div>

<div class="sec-hdr">III.-) PETITORIO CONCRETO ANTE EL TRIBUNAL DE ALZADA</div>

<p>Por todo lo expuesto, al amparo de los Arts. 24, 115.II, 122 y 180.I de la CPE, Art. 17.I de la Ley N° 025, Art. 252 del CPT y Arts. 99, 105, 106.I, 263.I y 281.II del CPC, solicitamos respetuosamente a los señores Vocales de la Sala Social y Administrativa Primera:</p>
<ol>
  <li><strong>ORDENAR POR SECRETARÍA DE CÁMARA EL INMEDIATO VOLCADO A «ACTUADOS» Y PASE A VOCAL RELATOR</strong> del <strong>Cargo Oficial SIREJ-WEB N° <code>18611679</code></strong> (ingresado el 26/11/2026 a hrs. 21:09:01 e invisibilizado con <code>idactuado=0</code>) conjuntamente con el presente Incidente Espejo y su Dossier Cripto-Forense de 20 Pruebas <code>SHA-256</code>, disponiendo asimismo la publicación íntegra en SIREJ de cualquier resolución emitida antes de la devolución del 06/11/2026.</li>
  <li><strong>CONMINAR EN EL DÍA BAJO APERCIBIMIENTO DE LEY AL JUZGADO 3° DEL TRABAJO (ARTS. 263.I Y 281.II CPC)</strong> a elevar en el plazo fatal de 24 horas el Testimonio íntegro y sin mutilación correspondiente a la alzada del <strong>Auto N° 515 (fs. 455–457 vta.)</strong> cuyos recaudos fueron oportunamente cubiertos el 30/09/2026 conforme ya certificó esta Sala en el <strong>Auto de Compulsa N° 20/2026 (fs. 613–614)</strong>, integrando los memoriales posteriores (<code>Cargos 18528624, 18533191, 18563595, 18570637 y 06B</code>) y las fojas <code>393–395</code>.</li>
  <li><strong>EJERCER CONTROL DE OFICIO Y EMITIR AUTO DE VISTA ANULATORIO DE SANEAMIENTO</strong> declarando la <strong>nulidad absoluta</strong>: (a) del Auto con Número en Blanco de Mandamiento de Apremio de 16/10/2026 (en aplicación directa de su precedente vinculante <strong>Auto de Vista Firme N° 131/2026</strong> y del Art. 195 del Código de Comercio); (b) de los dos Autos en blanco del 29/09/2026 —incluido el código clonado inexistente de 10 dígitos <code>1010169733</code>— y del Auto en blanco del 15/09/2026; (c) de los seis (6) decretos mutilados a <code>NUREJ: 10 | CAUSA: [en blanco]</code> (incluido el de 19/11/2026 que excluyó ilegalmente al Representante Legal SEPREC <strong>Lic. Marvin Gilmar Medrano Chamoso</strong>); y (d) de la planilla de <code>fs. 394</code> que invoca una Sentencia ajena N° 60/2024 omitiendo la deuda líquida de Bs. 163.305,00 (<code>fs. 393–395</code>).</li>
  <li><strong>DISPONER COMO MEDIDA PRECAUTORIA INMEDIATA DE TUTELA CONSTITUCIONAL</strong> la suspensión y prohibición de ejecutar cualquier mandamiento de apremio contra el socio cuotista <strong>Dr. Ignacio Pastor Tapia Vargas</strong> mientras este Tribunal Superior resuelve el saneamiento procesal y la alzada retenida, ordenando asimismo oficio a Jefatura Informática del TDJ sobre la invisibilización <code>idactuado=0</code> y el código <code>1010169733</code>.</li>
</ol>

<p><strong>OTROSÍ PRIMERO (DOSSIER DE 20 PRUEBAS SHA-256 Y CÓDIGOS QR).-</strong> Adjuntamos el Dossier Cripto-Forense de 20 Láminas Reales con huella <code>SHA-256</code> y validación QR en 3 segundos (Art. 78.I Ley N° 164 y SCP 0114/2025-S2).</p>
<p><strong>OTROSÍ SEGUNDO (EJEMPLAR ESPEJO EN JUZGADO DE ORIGEN).-</strong> Se presenta simultáneamente el Incidente Autónomo ante el Juzgado 3° del Trabajo de Sucre.</p>
<p><strong>OTROSÍ TERCERO (DOMICILIO PROCESAL Y TELEMÁTICO).-</strong> Señalamos Av. Colón N° 526 y domicilio telemático en Casillero SIREJ <strong>RPA N° 5571820JCSG</strong>, <strong>WhatsApp +591 69674560 y +591 76123237</strong> y <strong>Ciudadanía Digital C.I. N° 1115682</strong>.</p>

{firmas}
</body>
</html>"""


def build_dossier_sarah_html(pruebas_slice: list[dict], tomo_label: str, qr_b64: str) -> str:
    css = CSS_FORENSE_A4.replace(
        "__CINTILLA__",
        f"NUREJ: 10169733 (SARAH LOAYZA) · DOSSIER FORENSE SHA-256 ({tomo_label}) — JUZGADO 3° TRABAJO Y SALA SOCIAL 1ª",
    )
    cards_html = []
    for p in pruebas_slice:
        b64_g = b64_img(Path(p["lamina_gris_a4"]), "image/jpeg")
        cards_html.append(f"""
        <div style="border:1pt solid #000; margin:0 0 11pt 0; page-break-inside:avoid; background:#fff;">
          <div style="background:#e4e4e4; border-bottom:0.8pt solid #000; padding:4.5pt 7pt; font-size:9.6pt; font-weight:bold;">
            [{p['orden']:02d}/20] {p['codigo']} — {p['titulo']}
          </div>
          <div style="padding:4pt 7pt; font-size:8.4pt; background:#f7f7f7; border-bottom:0.5pt solid #666; font-family:'Courier New', monospace; word-break:break-all;">
            SHA-256: {p['sha256']} | Pág. renderizada: {p['pagina_renderizada']} | Bytes origen: {p['bytes_original']:,}
          </div>
          <div style="text-align:center; padding:6pt; background:#ffffff;">
            <img src="{b64_g}" style="max-width:142mm; max-height:150mm; width:auto; height:auto; border:0.5pt solid #444;" alt="{p['codigo']}" />
          </div>
          <div style="padding:5pt 8pt; font-size:9.4pt; border-top:0.5pt solid #666; background:#f9f9f9; text-align:justify;">
            <strong>Hecho Probado y Pertinencia Forense:</strong> {p['pertinencia']}
          </div>
        </div>
        """)
    return f"""<!DOCTYPE html>
<html lang="es">
<head><meta charset="UTF-8" /><title>DOSSIER_PRUEBAS_SARAH_10169733_{tomo_label}</title><style>{css}</style></head>
<body>
<div class="nurej-box">
  <div class="nurej-main">DOSSIER CRIPTO-FORENSE DE PRUEBAS REALES SHA-256 — {tomo_label}</div>
  <div class="nurej-sub">NUREJ Legítimo: 10169733 (Causa N° 63/2024 · idexpediente=391955) · Juzgado 3° del Trabajo y Sala Social 1ª (Auto Compulsa N° 20/2026)</div>
</div>
<div class="qr-banner">
  <div class="qr-cell-img"><img src="{qr_b64}" style="width:19mm; height:19mm; border:0.6pt solid #000; padding:1pt;" alt="QR" /></div>
  <div class="qr-cell-txt">
    <strong>CADENA DE CUSTODIA INFORMÁTICA Y REGISTRAL (ART. 78.I LEY N° 164 Y SCP 0114/2025-S2):</strong>
    Cada lámina facsimilar reproduce en escala de grises de alto contraste los archivos originales extraídos en modo solo lectura del nodo <code>ojsirejch.oj.gob.bo:8012</code>, PDFs internos de SIREJ, comprobantes sellados y certificados SEPREC/SINPLU con código QR, sellados con huella <code>SHA-256</code>.
  </div>
</div>
{''.join(cards_html)}
</body>
</html>"""


def build_docx_sarah(
    out_docx: Path,
    destinatario: str,
    cintilla: str,
    suma_txt: str,
    petitorio_items: list[str],
    sigs_paths: dict[str, Path],
    div_rows: list[tuple[str, str, str]],
) -> Path:
    doc = docx.Document()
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
    r0 = p0.add_run("NUREJ LEGÍTIMO: 10169733 — CAUSA N° 63/2024 (IDEXPEDIENTE SIREJ: 391955)")
    r0.bold = True
    r0.font.size = DocxPt(12.8)

    pd = doc.add_paragraph()
    rd = pd.add_run(destinatario)
    rd.bold = True

    ps = doc.add_paragraph()
    ps.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    rs = ps.add_run("SUMA SIMÉTRICA: " + suma_txt)
    rs.bold = True
    rs.font.size = DocxPt(10.8)

    pe = doc.add_paragraph(
        "1. VASER LIPO CENTER S.R.L. (NIT/SEPREC 183728027, QR: GX5X12Y891), representada únicamente por el LIC. MARVIN GILMAR MEDRANO CHAMOSO (C.I. 12740296, Poder N° 224/2026, QR SINPLU: F37moRvsfJC2); y 2. DR. IGNACIO PASTOR TAPIA VARGAS (C.I. 1115682 CH.), compareciendo únicamente ad cautelam bajo reserva expresa del velo societario (Art. 195 C.Com., Revocatoria N° 173/2022 y Auto de Vista Firme N° 131/2026); patrocinados por el DR. JULIO CÉSAR SAAVEDRA GONZALES (RPA N° 5571820JCSG), dentro del NUREJ legítimo 10169733 (Sarah Irma Loayza Rojas), exponemos y pedimos:"
    )
    pe.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    ph1 = doc.add_paragraph()
    ph1.add_run("I.-) FUNDAMENTOS JURÍDICOS").bold = True
    pf1 = doc.add_paragraph(
        "En el derecho positivo boliviano no existe instituto lícito denominado 'cuaderno paralelo'; rige la unicidad, indivisibilidad y cronología del expediente judicial único (Art. 99 Ley N° 439 aplicable por Art. 252 CPT; Arts. 17.I, 94.I, 95.I y 121 Ley N° 025; Art. 78 Ley N° 164; Ley N° 1080; SCP 0114/2025-S2, SCP 1662/2012, AS 0007/2025, SCP 0450/2012, SC 0731/2010-R, SC 1845/2004-R y Auto de Vista Firme N° 131/2026), sancionándose su quebrantamiento con nulidad de oficio (Arts. 105 y 106.I CPC), suspensión ejecutiva (Art. 400.II CPC) y responsabilidad penal/disciplinaria (Arts. 202, 363 bis/ter, 198, 199, 154, 177 y 173 CP; Arts. 186–188 LOJ)."
    )
    pf1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    ph2 = doc.add_paragraph()
    ph2.add_run("II.-) ANTECEDENTES Y LAS DOCE (12) DIVERGENCIAS SIREJ VS. CUADERNO FÍSICO").bold = True

    tbl = doc.add_table(rows=1, cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = "Table Grid"
    for idx_c, htxt in enumerate(("Hito / Fecha", "Registro Oficial SIREJ (10169733)", "Fractura en Cuaderno Paralelo")):
        tbl.rows[0].cells[idx_c].paragraphs[0].add_run(htxt).bold = True
    for c0, c1, c2 in div_rows:
        row = tbl.add_row().cells
        row[0].text = c0
        row[1].text = c1
        row[2].text = c2
        for cell in row:
            for p in cell.paragraphs:
                for r in p.runs:
                    r.font.size = DocxPt(9.2)

    ph3 = doc.add_paragraph()
    ph3.add_run("III.-) PETITORIO").bold = True
    for i_p, item in enumerate(petitorio_items, 1):
        pp = doc.add_paragraph(f"{i_p}. {item}")
        pp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    po = doc.add_paragraph(
        "OTROSÍ 1°.- Adjuntamos Dossier de 20 Pruebas SHA-256 con validación QR en 3 segundos. OTROSÍ 2°.- Ejemplar espejo entre Juzgado 3° y Sala Social 1ª. OTROSÍ 3°.- Domicilio Av. Colón N° 526, Casillero RPA 5571820JCSG, WhatsApp +591 69674560 / +591 76123237 y Ciudadanía Digital C.I. 1115682.\nSerá Estricta Justicia. Sucre, 01 de diciembre de 2026."
    )
    po.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    tsig = doc.add_table(rows=1, cols=3)
    tsig.alignment = WD_TABLE_ALIGNMENT.CENTER
    for col_i, sk, lbl in (
        (0, "marvin", "LIC. MARVIN G. MEDRANO CHAMOSO\nÚnico Rep. Legal VASER LIPO CENTER S.R.L.\nPoder 224/2026 · QR GX5X12Y891"),
        (1, "tapia", "DR. IGNACIO P. TAPIA VARGAS\nSocio Cuotista ad cautelam\nReserva Art. 195 C.Com. y AV 131/2026"),
        (2, "abogado", "DR. JULIO CÉSAR SAAVEDRA G.\nABOGADO PATROCINANTE\nMatrícula RPA 5571820JCSG"),
    ):
        cell = tsig.rows[0].cells[col_i]
        pim = cell.paragraphs[0]
        pim.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pim.add_run().add_picture(str(sigs_paths[sk]), width=DocxCm(3.6))
        plb = cell.add_paragraph(lbl)
        plb.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for r in plb.runs:
            r.font.size = DocxPt(8.4)
            r.bold = True

    doc.save(str(out_docx))
    return out_docx


def main() -> None:
    p_int = BASE / "04_EXPEDIENTES_SIREJ/02_LABORAL_CNS/10169733_Sarah_Lab3/pdfs_internos"
    raw_specs = [
        ("PRUEBA_S01", "BLOQUE I — SERVIDOR SIREJ VS. CÓDIGO CLONADO 1010169733", "Captura Viva SIREJ de «EXPEDIENTE Y LISTA DE PARTES» en NUREJ 10169733 (idexpediente=391955)", find_by_nfc_name("01_10169733_EXPEDIENTE_PARTES.png"), 1, "Acredita que SIREJ solo registra el rótulo sin personería «CLINICA VASER LIPO CENTER» e Ignacio Tapia, omitiendo dar de alta a VASER LIPO CENTER S.R.L. y a su único representante Lic. Marvin Medrano."),
        ("PRUEBA_S02", "BLOQUE I — SERVIDOR SIREJ VS. CÓDIGO CLONADO 1010169733", "Captura Viva SIREJ de «ACTUADOS» (203 filas: autos s/n, sincronías <=180s y devolución 06/11 sin auto)", find_by_nfc_name("03_10169733_ACTUADOS_COMPLETOS.png"), 1, "Demuestra las 203 actuaciones oficiales: 11 autos/planillas sin número en tabla, 43 sincronías operativas con 10172236 y paralización después del 20/11/2026."),
        ("PRUEBA_S03", "BLOQUE I — SERVIDOR SIREJ VS. CÓDIGO CLONADO 1010169733", "Captura Viva SIREJ de «DOCUMENTOS EXTERNOS» Vacía (idactuado=0 pese a envíos 18611679 y 06B)", find_by_nfc_name("04_10169733_DOCUMENTOS_EXTERNOS.png"), 1, "Prueba que la bandeja de documentos externos oculta al 100% los envíos recepcionados el 26/11 (18611679) y 27/11/2026 (06B)."),
        ("PRUEBA_S04", "BLOQUE I — SERVIDOR SIREJ VS. CÓDIGO CLONADO 1010169733", "Consulta y Respuesta Oficial wssirej del Código Clonado «1010169733» → {\"id\": -999, \"idunidad\": -999}", find_by_nfc_name("01_CONSULTA_SIREJ_1010169733.png"), 1, "Prueba informática plena e irrefutable: el código de 10 dígitos «1010169733» usado en el Auto en blanco de 29/09/2026 NO EXISTE en la base de datos del Órgano Judicial."),
        ("PRUEBA_S05", "BLOQUE II — PERSONERÍA SEPREC QR, VELO SOCIETARIO Y DEUDA DE BS. 163.305", "Certificado SEPREC N° 1176350/2026 (QR: GX5X12Y891) y Poder Especial N° 224/2026 (QR: F37moRvsfJC2 — Marvin Medrano)", find_by_nfc_name("PRUEBA_03__Dossier_SEPREC_1176350_2026_QR_GX5X12Y891_y_Poder_224_2026_QR_F37moRvsfJC2_Rep_Legal_Marvin_Medrano.pdf"), 1, "Acredita con fe pública estatal verificable en 3 segundos (Art. 78 Ley 164) que VASER LIPO CENTER S.R.L. actúa únicamente mediante Lic. Marvin Medrano Chamoso."),
        ("PRUEBA_S06", "BLOQUE II — PERSONERÍA SEPREC QR, VELO SOCIETARIO Y DEUDA DE BS. 163.305", "Auto de Vista Firme N° 131/2026 (02/09/2026, Sala Social de Chuquisaca — Inmunidad Art. 195 C.Com.)", find_by_nfc_name("PRUEBA_05__Auto_de_Vista_Firme_131_2026_02_Sep_2026_Sala_Social_Inmunidad_Socio_Cuotista_Art195_CCom.pdf"), 1, "Cosa Juzgada Constitucional y Ordinaria: prohíbe perseguir o apremiar personalmente al socio cuotista Dr. Ignacio Tapia por obligaciones de la S.R.L."),
        ("PRUEBA_S07", "BLOQUE II — PERSONERÍA SEPREC QR, VELO SOCIETARIO Y DEUDA DE BS. 163.305", "Planilla de Liquidación de 27/08/2026 (fs. 394) que invoca Sentencia Ajena N° 60/2024 por Bs. 545.156,64", find_by_nfc_name("PRUEBA_06__Planilla_27_Ago_2026_Fs394_Cita_Sentencia_Ajena_60_2024_Bs545156_64.pdf"), 1, "Demuestra superposición de plantilla ajena («Sentencia N° 60/2024» en lugar de Causa 63/2024) y omisión dolosa de la deuda líquida de Bs. 163.305,00."),
        ("PRUEBA_S08", "BLOQUE II — PERSONERÍA SEPREC QR, VELO SOCIETARIO Y DEUDA DE BS. 163.305", "Constancia Oficial de Radicatoria Civil NUREJ 10215380 — Reconocimiento de Deuda con Huella por Bs. 163.305,00 (fs. 393–395)", find_by_nfc_name("PRUEBA_13__Constancia_Radicatoria_Civil_NUREJ_10215380_Deuda_Sarah_Loayza_Bs163305_Fs393_395.pdf"), 1, "Acredita la obligación líquida y exigible reconocida con impresión dactilar el 10/07/2024 por Sarah y Cecilia Loayza cursante a fs. 393–395."),
        ("PRUEBA_S09", "BLOQUE III — 4 AUTOS EN BLANCO, CLONADO 1010169733 Y APREMIO ILEGAL", "1er Auto con Número en Blanco (15/09/2026 · idseg=18297764) donde la Jueza reconoce al Rep. Legal de Vaser Lipo Center S.R.L.", find_by_nfc_name("PRUEBA_07__Auto_En_Blanco_15_Sep_2026_Causa_63_2024_Ordena_Pagar_a_VASER_LIPO_CENTER_SRL_Rep_Legal.pdf"), 1, "Emitido con «Auto Nº [en blanco]»; en Vistos la propia Jueza reconoce expresamente la comparecencia del representante legal de Vaser Lipo Center S.R.L."),
        ("PRUEBA_S10", "BLOQUE III — 4 AUTOS EN BLANCO, CLONADO 1010169733 Y APREMIO ILEGAL", "1er Decreto Mutilado «NUREJ: 10 | CAUSA: [en blanco]» de 18/09/2026 (idseg=18315398)", find_by_nfc_name("PRUEBA_08A__Decreto_18_Sep_2026_Truncado_NUREJ_10_Causa_En_Blanco_Traslado_Incidente.pdf"), 1, "Inicia la serie de seis proveídos sin NUREJ completo ni número de causa y con redacción truncada («Solo con resoluciones d...»)."),
        ("PRUEBA_S11", "BLOQUE III — 4 AUTOS EN BLANCO, CLONADO 1010169733 Y APREMIO ILEGAL", "2do Auto con Número en Blanco y Causa en Blanco de 29/09/2026 (11:42:28 · idseg=18359586 — Concesión Compulsa)", find_by_nfc_name("PRUEBA_08D__Auto_En_Blanco_29_Sep_2026_Causa_En_Blanco_Concesion_Compulsa.pdf"), 1, "Carece tanto de número correlativo de Toma de Razón («Auto N° [vacío]») como de número de expediente («CAUSA: [vacío]»)."),
        ("PRUEBA_S12", "BLOQUE III — 4 AUTOS EN BLANCO, CLONADO 1010169733 Y APREMIO ILEGAL", "3er Auto con Número en Blanco de 29/09/2026 (11:59:06 · idseg=18359819) con Código Clonado «1010169733» y Fojas Invertidas", find_by_nfc_name("PRUEBA_08C__Auto_En_Blanco_29_Sep_2026_NUREJ_Alterado_10_Digitos_1010169733_Multa_y_Fojas_Invertidas.pdf"), 1, "Adultera el NUREJ a 10 dígitos («1010169733»), deja «Auto N° [en blanco]», cita fojas imposibles «fs. 431-425» e impone multas sin asiento en Toma de Razón."),
        ("PRUEBA_S13", "BLOQUE III — 4 AUTOS EN BLANCO, CLONADO 1010169733 Y APREMIO ILEGAL", "Auto de Compulsa N° 20/2026 de la Sala Social (09/10/2026 · fs. 613–614) que certifica Alzada Auto 515 y Recaudos Pagados", find_by_nfc_name("PRUEBA_12__Auto_Compulsa_20_2026_Sala_Social_Fs613_614_Certifica_Alzada_Auto515_y_Recaudos_30_Sep_2026.pdf"), 1, "Abre la prevención de la Sala Social 1ª y certifica que la apelación contra el Auto N° 515 fue concedida y sus recaudos provistos el 30/09/2026 (retenida >60 días)."),
        ("PRUEBA_S14", "BLOQUE III — 4 AUTOS EN BLANCO, CLONADO 1010169733 Y APREMIO ILEGAL", "4to Auto con Número en Blanco de 16/10/2026 (idseg=18434091) Ordenando Mandamiento de Apremio en San Roque", find_by_nfc_name("PRUEBA_09B__Auto_En_Blanco_16_Oct_2026_Despacho_48_Horas_Ordena_Apremio_San_Roque_Contra_Ignacio_Tapia.pdf"), 1, "Dictado sin número entre fs. 108–109 ordenando apremio en la cárcel de San Roque contra Ignacio Tapia por Bs. 545.156,63 contra el AV 131/2026 y el Auto Compulsa 20/2026."),
        ("PRUEBA_S15", "BLOQUE IV — LOS 4 DECRETOS «NUREJ: 10» DE NOVIEMBRE Y ENVÍOS INVISIBLES", "3er Decreto Mutilado «NUREJ: 10» de 10/11/2026 (PDF interno SIREJ idseg=18534513) que niega eficacia a Códigos QR", p_int / "SIREJ_10169733_ACTUADO_20261110_780385ac_251eb386.pdf", 1, "Rechaza mediante simple decreto sin número reposición y compensación, afirmando contra el Art. 78 Ley 164 que «la existencia de códigos QR no sustituye formalidades»."),
        ("PRUEBA_S16", "BLOQUE IV — LOS 4 DECRETOS «NUREJ: 10» DE NOVIEMBRE Y ENVÍOS INVISIBLES", "4to Decreto Mutilado «NUREJ: 10» de 12/11/2026 (PDF interno SIREJ idseg=18545487) con falsa observación al RPA en «Min. Gobierno»", p_int / "SIREJ_10169733_ACTUADO_20261112_16f812cd_58ad19eb.pdf", 1, "Traba la entrega del desglose de fs. 393–395 inventando que el RPA 5571820JCSG no coincide con el «Ministerio de Gobierno» [sic]."),
        ("PRUEBA_S17", "BLOQUE IV — LOS 4 DECRETOS «NUREJ: 10» DE NOVIEMBRE Y ENVÍOS INVISIBLES", "Memorial y Credencial RPA Original 5571820JCSG en SIREJ (17/11/2026 · Cargo 18563595, Pág. 9 — Otrosí 2° pide certificar NUREJ: 10)", p_int / "SIREJ_10169733_ACTUADO_20261117_d04c2ff1_e2c74aae.pdf", 9, "Prueba plena cargada en el propio servidor SIREJ: acredita RPA vigente 2026–2032, recaudos de desglose fs. 393–395 y pedido expreso de certificar por qué salió «NUREJ: 10»."),
        ("PRUEBA_S18", "BLOQUE IV — LOS 4 DECRETOS «NUREJ: 10» DE NOVIEMBRE Y ENVÍOS INVISIBLES", "6to Decreto Mutilado «NUREJ: 10» de 19/11/2026 (PDF interno SIREJ idseg=18577756) que excluye a Marvin Medrano y manda a SIREJ Web", p_int / "SIREJ_10169733_ACTUADO_20261119_0db3b095_887f8e90.pdf", 1, "Tras silenciar el 18/11 (5to NUREJ: 10) la certificación pedida, el 19/11 vuelve a emitir «NUREJ: 10», manda seguir por SIREJ Web y excluye al representante SEPREC Marvin Medrano."),
        ("PRUEBA_S19", "BLOQUE IV — LOS 4 DECRETOS «NUREJ: 10» DE NOVIEMBRE Y ENVÍOS INVISIBLES", "Comprobante Oficial SIREJ-WEB N° 18611679 (26/11/2026 21:09:01 — Sala Social 1ª 18168005) Invisible en Servidor (idactuado=0)", find_by_nfc_name("CARGO_Y_TICKET_COMPLETO_CON_NUREJ_10169733_SALA_SOCIAL_1RA_18611679.pdf"), 1, "Acredita el ingreso oficial en Sala Social 1ª de la Queja Art. 281.II CPC y 9 anexos QR, hoy completamente ausente de actuadosexternos y seguimiento."),
        ("PRUEBA_S20", "BLOQUE IV — LOS 4 DECRETOS «NUREJ: 10» DE NOVIEMBRE Y ENVÍOS INVISIBLES", "Comprobante Oficial SIREJ-WEB 06B (27/11/2026 13:57:09 — Juzgado 3° del Trabajo 18010003) Invisible en Servidor (idactuado=0)", find_by_nfc_name("CARGO_SIREJ_10169733_06B_Juzgado3Lab_Sarah_Espejo_Pruebas_20261127_135709_A4.pdf"), 1, "Acredita el ingreso oficial en el Juzgado 3° del Memorial Espejo y pruebas QR, igualmente silenciado fuera del expediente electrónico."),
    ]

    pruebas = []
    for idx, (cod, bloq, tit, src_p, pg, pert) in enumerate(raw_specs, 1):
        sym_p = SYM_DIR / f"{idx:02d}__{cod}__{unicodedata.normalize('NFC', src_p.name)}"
        if sym_p.exists() or sym_p.is_symlink():
            sym_p.unlink()
        os.symlink(src_p, sym_p)

        gray_p = GRAY_DIR / f"{idx:02d}_{cod}_gray.jpg"
        zoom_p = ZOOM_DIR / f"{idx:02d}_{cod}_zoom.jpg"
        render_proof_plates(src_p, pg, gray_p, zoom_p)
        pruebas.append(
            {
                "orden": idx,
                "codigo": cod,
                "bloque": bloq,
                "titulo": tit,
                "archivo_original": str(src_p),
                "symlink_boveda": str(sym_p),
                "lamina_gris_a4": str(gray_p),
                "lamina_zoom_html": str(zoom_p),
                "pagina_renderizada": pg,
                "bytes_original": src_p.stat().st_size,
                "sha256": sha256_file(src_p),
                "pertinencia": pert,
            }
        )

    cat_json = {
        "nurej": "10169733",
        "nurej_clonado_impugnado": "1010169733",
        "idexpediente": 391955,
        "juzgado_origen": "JUZGADO DE PARTIDO 3° DEL TRABAJO Y SEGURIDAD SOCIAL DE SUCRE (idunidad=18010003)",
        "sala_alzada": "SALA SOCIAL Y ADMINISTRATIVA PRIMERA DEL TDJ DE CHUQUISACA (idunidad=18168005 · Auto Compulsa 20/2026)",
        "fecha_corte_auditoria": "2026-12-01 13:05:00 -0400",
        "total_lamina_pruebas": len(pruebas),
        "pruebas": pruebas,
    }
    (VAULT / "catalogo_20_pruebas_sha256_10169733.json").write_text(
        json.dumps(cat_json, indent=2, ensure_ascii=False), encoding="utf-8"
    )

    # Firmas societarias limpias por componentes conexos (Marvin + Tapia ad cautelam + Abog. Saavedra)
    raw_sigs = {
        "marvin": BASE / "00_FIRMAS_GRAFICAS/firma_marvin_limpia.png",
        "tapia": BASE / "00_ANEXOS_QR/firmas_escaneadas/clean_tapia_firma_huella.png",
        "abogado": BASE / "02_FIRMADOS_LISTOS/MEMORIALES_I_Y_II_28_NOV_2026/_tmp_sigs/sig_abog_crisp.png",
    }
    sigs_paths = {}
    sigs_b64 = {}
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
    plates_b64 = {p["codigo"]: b64_img(Path(p["lamina_gris_a4"]), "image/jpeg") for p in pruebas}

    # Compilar HTMLs y PDFs A4 (Juzgado 3° y Sala Social 1ª)
    html_j3 = HTML_DIR / "incidente_nulidad_sarah_juzgado3_10169733.html"
    html_s1 = HTML_DIR / "incidente_nulidad_sarah_sala_social1_10169733.html"
    html_j3.write_text(build_memorial_juzgado3_html(qr_b64, sigs_b64, plates_b64), encoding="utf-8")
    html_s1.write_text(build_memorial_sala_social1_html(qr_b64, sigs_b64, plates_b64), encoding="utf-8")

    pdf_j3_sirej = OUT_SIREJ / "01_JUZGADO_3_TRABAJO__NUREJ_10169733__SARAH_LOAYZA_INCIDENTE_NULIDAD_CUADERNO_PARALELO_6_DECRETOS_NUREJ10_4_AUTOS_BLANCOS_CLONADO_1010169733_FIRMADO_QR_A4.pdf"
    pdf_s1_sirej = OUT_SIREJ / "01_SALA_SOCIAL_1RA__NUREJ_10169733__SARAH_LOAYZA_INCIDENTE_ESPEJO_NULIDAD_CUADERNO_PARALELO_SANEAMIENTO_Y_AUTO_COMPULSA_20_2026_FIRMADO_QR_A4.pdf"

    info_j3 = chrome_html_to_pdf(html_j3, pdf_j3_sirej)
    info_s1 = chrome_html_to_pdf(html_s1, pdf_s1_sirej)

    roja_j3 = RED_DIR / "ENVIAR_AL_JUZGADO_3_DEL_TRABAJO_SUCRE__NUREJ_10169733__SARAH_LOAYZA_INCIDENTE_NULIDAD_CUADERNO_PARALELO_6_DECRETOS_NUREJ10_4_AUTOS_EN_BLANCO_CLONADO_1010169733_FIRMADO_QR_01DIC2026_A4.pdf"
    roja_s1 = RED_DIR / "ENVIAR_A_LA_SALA_SOCIAL_PRIMERA_SUCRE__NUREJ_10169733__SARAH_LOAYZA_INCIDENTE_ESPEJO_NULIDAD_CUADERNO_PARALELO_SANEAMIENTO_Y_EJECUCION_AUTO_COMPULSA_20_2026_FIRMADO_QR_01DIC2026_A4.pdf"
    shutil.copy2(pdf_j3_sirej, roja_j3)
    shutil.copy2(pdf_s1_sirej, roja_s1)

    # Dossier de 20 Pruebas SHA-256 (Unificado en Carpeta Roja + 2 Tomos < 1.7 MB para SIREJ-WEB)
    html_dos_all = HTML_DIR / "dossier_20_pruebas_sarah_unificado_10169733.html"
    html_dos_t1 = HTML_DIR / "dossier_20_pruebas_sarah_tomo1_10169733.html"
    html_dos_t2 = HTML_DIR / "dossier_20_pruebas_sarah_tomo2_10169733.html"
    html_dos_all.write_text(build_dossier_sarah_html(pruebas, "EDICIÓN ÍNTEGRA UNIFICADA — 20 PRUEBAS", qr_b64), encoding="utf-8")
    html_dos_t1.write_text(build_dossier_sarah_html(pruebas[:10], "TOMO I DE II — PRUEBAS 01 A 10", qr_b64), encoding="utf-8")
    html_dos_t2.write_text(build_dossier_sarah_html(pruebas[10:], "TOMO II DE II — PRUEBAS 11 A 20", qr_b64), encoding="utf-8")

    roja_dos = RED_DIR / "ENVIAR_AL_JUZGADO_3_DEL_TRABAJO_Y_SALA_SOCIAL_1RA_SUCRE__NUREJ_10169733__SARAH_LOAYZA_DOSSIER_FORENSE_20_PRUEBAS_SIREJ_VS_CUADERNO_PARALELO_01DIC2026_A4.pdf"
    pdf_t1 = OUT_SIREJ / "02_NUREJ_10169733__SARAH_LOAYZA_DOSSIER_20_PRUEBAS_SHA256_TOMO_I_DE_II_SIREJ_CLONADO_QR_Y_DEUDA_163305_A4.pdf"
    pdf_t2 = OUT_SIREJ / "03_NUREJ_10169733__SARAH_LOAYZA_DOSSIER_20_PRUEBAS_SHA256_TOMO_II_DE_II_AUTOS_BLANCOS_6_NUREJ10_Y_CARGOS_A4.pdf"

    info_dos_all = chrome_html_to_pdf(html_dos_all, roja_dos)
    shutil.copy2(roja_dos, VAULT / roja_dos.name)
    info_t1 = chrome_html_to_pdf(html_dos_t1, pdf_t1)
    info_t2 = chrome_html_to_pdf(html_dos_t2, pdf_t2)

    # Word .docx editables
    div_rows = [
        ("DIV-01 Lista Partes", "Solo CLINICA VASER LIPO CENTER e Ignacio Tapia; omite S.R.L. y Marvin Medrano", "Auto 15/09 reconoce Rep. Legal S.R.L., pero Decreto NUREJ:10 de 19/11 dice que Marvin no es parte"),
        ("DIV-02 Planilla 27/08", "idseg=18219924: PLANILLA DE LIQUIDACION (-) s/n", "Fs. 394 cita Sentencia ajena N° 60/2024 y oculta deuda con huella de Bs. 163.305 (fs. 393-395, NUREJ 10215380)"),
        ("DIV-03 Autos 15 y 23/09", "idseg=18297764 y 18336400 sin número en tabla SIREJ", "1er Auto en blanco (15/09) + retención >60d de alzada contra Auto 515 pese a recaudos del 30/09"),
        ("DIV-04 Decretos 18 y 21/09", "idseg=18315398 y 18322868 (sincronía 17s con 10172236)", "1er y 2do Decretos mutilados a NUREJ: 10 y CAUSA en blanco"),
        ("DIV-05 Clonado 29/09", "wssirej certifica para 1010169733: {id: -999, idunidad: -999}", "2do y 3er Autos en blanco: clona NUREJ a 10 dígitos 1010169733, fojas invertidas 431-425 y multas"),
        ("DIV-06 Apremio 16/10", "idseg=18434091 AUTO (Mandamiento de apremio) s/n", "4to Auto en blanco (entre fs. 108-109) libra apremio en San Roque contra socio cuotista contra AV 131/2026 y Compulsa 20/2026"),
        ("DIV-07 Devolución 06/11", "idseg=18523911/4340 en sincronía de 9s; idlugarsecundario=-999", "Devolución desde Sala sin auto publicado en SIREJ y bloqueo del selector secundario"),
        ("DIV-08 Decreto 10/11", "idseg=18534513 DECRETO (-) tras cargos 18528624 y 18533191", "3er Decreto NUREJ: 10 rechaza por simple proveído reposición/compensación y niega valor a códigos QR (Ley 164)"),
        ("DIV-09 Decreto 12/11", "idseg=18545487 DECRETO (-)", "4to Decreto NUREJ: 10 frena desglose fs. 393-395 inventando falla de RPA en 'Ministerio de Gobierno'"),
        ("DIV-10 Decreto 18/11", "Cargo 18563595 (9 págs. Credencial RPA + certif. NUREJ:10) -> 18569918", "5to Decreto NUREJ: 10 silencia RPA y certificación de NUREJ: 10, pidiendo 'acredite personería'"),
        ("DIV-11 Decreto 19/11", "Cargo 18570637 (Poder QR) -> idseg=18577756 DECRETO (-)", "6to Decreto NUREJ: 10 manda a SIREJ Web y excluye a 'Marvin Gilmar Medrano Chamos'"),
        ("DIV-12 Invisibles 26-27/11", "actuadosexternos=[] vacío al 01/12/2026 + 43 sincronías <=180s", "Invisibiliza (idactuado=0) Cargo 18611679 (Sala 1ª) y Comprobante 06B (Juzgado 3°) + salto 602 números Toma de Razón"),
    ]

    docx_j3 = build_docx_sarah(
        DOCX_DIR / "01_INCIDENTE_NULIDAD_CUADERNO_PARALELO_SARAH_JUZGADO_3_TRABAJO_NUREJ_10169733.docx",
        "SEÑORA JUEZA DE PARTIDO TERCERO DEL TRABAJO Y SEGURIDAD SOCIAL DE SUCRE.—",
        "NUREJ: 10169733 (CAUSA 63/2024) | INCIDENTE NULIDAD CUADERNO PARALELO — JUZGADO 3° TRABAJO",
        "INCIDENTE AUTÓNOMO DE NULIDAD ABSOLUTA POR CUADERNO PROCESAL PARALELO EN 12 DIVERGENCIAS (6 DECRETOS NUREJ: 10, 4 AUTOS EN BLANCO, CLONADO 1010169733 ID:-999 E INVISIBILIZACIÓN DE CARGOS 18611679 Y 06B); ALTA DE VASER LIPO CENTER S.R.L. Y MARVIN MEDRANO (PODER 224/2026 QR), NULIDAD DE APREMIO (AV 131/2026), DESGLOSE FS. 393-395 Y REPOSICIÓN CON APELACIÓN EN SUBSIDIO.",
        [
            "Declarar PROBADO el Incidente de Nulidad por Cuaderno Paralelo anulando los 6 decretos NUREJ: 10, los 4 Autos con Número en Blanco (incluido el clonado 1010169733 y el apremio de 16/10/2026) y la planilla de fs. 394.",
            "Incorporar en Lista Partes de SIREJ a VASER LIPO CENTER S.R.L. y Lic. Marvin Medrano (Poder 224/2026 QR), excluyendo de apremio personal al socio cuotista Dr. Ignacio Tapia (Art. 195 C.Com. y AV 131/2026).",
            "Volcar a ACTUADOS los envíos 18611679 y 06B, entregar el desglose de fs. 393-395 (Bs. 163.305), elevar en 24h el testimonio del Auto 515 a Sala Social 1ª (Auto Compulsa 20/2026) y certificar Toma de Razón e Informática.",
            "Suspender todo mandamiento (Art. 400.II CPC) y tener interpuesta en subsidio Reposición Atemporal con Apelación Alternativa en efecto devolutivo.",
        ],
        sigs_paths,
        div_rows,
    )

    docx_s1 = build_docx_sarah(
        DOCX_DIR / "02_INCIDENTE_ESPEJO_NULIDAD_Y_SANEAMIENTO_SARAH_SALA_SOCIAL_1RA_NUREJ_10169733.docx",
        "SEÑOR PRESIDENTE Y SEÑORES VOCALES DE LA SALA SOCIAL Y ADMINISTRATIVA PRIMERA DEL TDJ DE CHUQUISACA.—",
        "NUREJ: 10169733 · PREVENCIÓN SALA SOCIAL 1ª (AUTO COMPULSA 20/2026) | INCIDENTE NULIDAD Y SANEAMIENTO",
        "PROMUEVE EN ALZADA INCIDENTE DE NULIDAD Y SANEAMIENTO DE OFICIO (ART. 17.I LEY 025) POR CUADERNO PARALELO EN 12 DIVERGENCIAS; PASE A RELATOR DEL CARGO 18611679 (IDACTUADO=0), CONMINATORIA ART. 281.II CPC EN EJECUCIÓN DEL AUTO DE COMPULSA N° 20/2026 Y APLICACIÓN EN ESPEJO DEL AV FIRME N° 131/2026 ANULANDO APREMIO EN BLANCO, CLONADO 1010169733 Y 6 DECRETOS NUREJ: 10.",
        [
            "Ordenar el volcado inmediato a ACTUADOS y pase a Vocal Relator del Cargo SIREJ-WEB N° 18611679 (26/11/2026) junto al presente Incidente Espejo y Dossier de 20 Pruebas SHA-256.",
            "Conminar en el día al Juzgado 3° del Trabajo (Arts. 263.I y 281.II CPC) a elevar en 24 horas el testimonio íntegro del Auto N° 515 conforme al Auto de Compulsa N° 20/2026 (fs. 613-614).",
            "Emitir Auto de Vista anulatorio dejando sin efecto el Auto en blanco de apremio de 16/10/2026 (AV Firme 131/2026 y Art. 195 C.Com.), los autos en blanco y clonado 1010169733, los 6 decretos NUREJ: 10 (restituyendo a Marvin Medrano) y la planilla de fs. 394.",
            "Disponer precautoriamente la prohibición de ejecutar cualquier mandamiento de apremio mientras se resuelve la alzada y oficiar a Jefatura Informática del TDJ.",
        ],
        sigs_paths,
        div_rows,
    )

    man = {
        "nurej": "10169733",
        "nurej_clonado_impugnado": "1010169733",
        "fecha_compilacion": "2026-12-01",
        "cero_envios_automaticos": True,
        "juzgado_3_trabajo_18010003": {
            "incidente_firmado_a4": info_j3,
            "copia_carpeta_roja": str(roja_j3),
            "word_editable": str(docx_j3),
        },
        "sala_social_primera_18168005": {
            "incidente_espejo_firmado_a4": info_s1,
            "copia_carpeta_roja": str(roja_s1),
            "word_editable": str(docx_s1),
        },
        "dossier_20_pruebas_sha256": {
            "unificado_carpeta_roja": info_dos_all,
            "tomo_1_sirej_web": info_t1,
            "tomo_2_sirej_web": info_t2,
        },
    }
    (OUT_SIREJ / "manifiesto_firmados_sarah_10169733.json").write_text(json.dumps(man, indent=2, ensure_ascii=False), encoding="utf-8")
    (VAULT / "manifiesto_firmados_sarah_10169733.json").write_text(json.dumps(man, indent=2, ensure_ascii=False), encoding="utf-8")
    print(json.dumps(man, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
