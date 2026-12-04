#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
construir_incidentes_nulidad_cuaderno_paralelo_ganadero_10147359.py

Genera el paquete completo de Incidentes de Nulidad por «Cuaderno Procesal Paralelo»,
Ocultamiento de 17 Recursos Interpuestos e Invisibilización/Exclusión de Actores y Terceros
(Marvin Gilmar Medrano Chamoso, Yoselin Rosales Balcázar + niñas Cloe y Alana, y Sra. Lucía
Vargas Sandoval de 80 años Asiento B-2) para el caso BANCO GANADERO S.A. (NUREJ 10147359):

  1. INCIDENTE AUTÓNOMO DE NULIDAD EN EL JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 7 DE SUCRE
     (PDF A4 B/N + escala de grises en Carpeta Roja y 02_FIRMADOS_LISTOS + Word .docx editable)
  2. INCIDENTE ESPEJO DE NULIDAD Y SANEAMIENTO DE OFICIO EN LA SALA CIVIL, COMERCIAL Y SOCIAL SEGUNDA
     (Reg. Prevención Sala fs. 3346–3352 · Vocal Relatora Dra. Sandra Medrano Bautista)
     (PDF A4 B/N + escala de grises en Carpeta Roja y 02_FIRMADOS_LISTOS + Word .docx editable)
  3. DOSSIER FORENSE DE 20 PRUEBAS REALES SHA-256 (PDF A4 Unificado en Carpeta Roja +
     2 Tomos < 1.8 MB listos para SIREJ-WEB en 02_FIRMADOS_LISTOS).

CERO ENVÍOS AUTOMÁTICOS A SIREJ. Cumplimiento estricto Gates G1–G4.
"""

from __future__ import annotations

import base64
import hashlib
import io
import json
import os
import shutil
import subprocess
from pathlib import Path

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm as DocxCm, Pt as DocxPt, RGBColor
import numpy as np
import pypdfium2 as pdfium
import qrcode
from PIL import Image, ImageOps
from pypdf import PdfReader
from scipy import ndimage

BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
VAULT = BASE / "14_DOSSIER_NULIDAD_CUADERNO_PARALELO_BANCO_GANADERO_10147359_01DIC2026"
SIGS_DIR = VAULT / "04_FIRMAS_NITIDAS_5_INTERVINIENTES"
DOCX_DIR = VAULT / "05_WORD_DOCX_EDITABLES_CON_PRUEBAS_Y_FIRMAS"
HTML_DIR = VAULT / "06_HTML_FUENTE_IMPRESION_A4"
COMP_CORR = VAULT / "00_COMPROBANTES_CORREGIDOS_NUREJ_10147359"

OUT_SIREJ = BASE / "02_FIRMADOS_LISTOS" / "ENVIO_GANADERO_10147359_01DIC2026"
RED_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
CHROME_BIN = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"

for d in [VAULT, SIGS_DIR, DOCX_DIR, HTML_DIR, COMP_CORR, OUT_SIREJ, RED_DIR]:
    d.mkdir(parents=True, exist_ok=True)


def sha256_file(p: Path) -> str:
    h = hashlib.sha256()
    with p.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def clean_signature_cc(src: Path, dst: Path, min_cc_pixels: int = 95) -> Path:
    """Limpia fondo blanco y elimina motas de escaneo por componentes conexos."""
    im = Image.open(src).convert("RGBA")
    arr = np.array(im, dtype=np.uint8)
    lum = (0.299 * arr[:, :, 0] + 0.587 * arr[:, :, 1] + 0.114 * arr[:, :, 2]).astype(np.uint8)
    ink = (lum < 225) & (arr[:, :, 3] >= 30)

    if min_cc_pixels > 0:
        labeled, num_features = ndimage.label(ink)
        if num_features > 0:
            sizes = ndimage.sum(ink, labeled, range(1, num_features + 1))
            keep_labels = np.where(sizes >= min_cc_pixels)[0] + 1
            ink = np.isin(labeled, keep_labels)

    dark_lum = np.clip((lum.astype(np.float32) * 0.22), 0, 255).astype(np.uint8)
    out = np.zeros_like(arr)
    out[:, :, 0] = np.where(ink, dark_lum, 255)
    out[:, :, 1] = np.where(ink, dark_lum, 255)
    out[:, :, 2] = np.where(ink, dark_lum, 255)
    out[:, :, 3] = np.where(ink, 255, 0)

    ys, xs = np.where(ink)
    if len(xs) > 0 and len(ys) > 0:
        x0, x1 = max(0, int(xs.min()) - 8), min(out.shape[1], int(xs.max()) + 8)
        y0, y1 = max(0, int(ys.min()) - 8), min(out.shape[0], int(ys.max()) + 8)
        out = out[y0:y1, x0:x1]

    Image.fromarray(out, mode="RGBA").save(dst, format="PNG", optimize=True)
    return dst


def b64_img(p: Path, mime: str = "image/png") -> str:
    return f"data:{mime};base64," + base64.b64encode(p.read_bytes()).decode("ascii")


def make_qr_png(text: str, dst: Path) -> Path:
    qr = qrcode.QRCode(version=2, error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=8, border=2)
    qr.add_data(text)
    qr.make(fit=True)
    im = qr.make_image(fill_color="black", back_color="white").convert("L")
    im.save(dst, format="PNG", optimize=True)
    return dst


def chrome_html_to_pdf(html_path: Path, out_pdf: Path) -> dict:
    cmd = [
        CHROME_BIN,
        "--headless=new",
        "--disable-gpu",
        "--user-data-dir=/tmp/chrome_ganadero_a4_profile",
        "--no-pdf-header-footer",
        f"--print-to-pdf={out_pdf}",
        f"file://{html_path.resolve()}",
    ]
    subprocess.run(cmd, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)

    # Verificar páginas, margen superior blanco de Pág. 1 (50 mm) y ausencia de páginas en blanco
    doc = pdfium.PdfDocument(str(out_pdf))
    n_pages = len(doc)
    blanks = []
    p1_pil = doc[0].render(scale=1.5).to_pil().convert("L")
    arr_p1 = np.array(p1_pil)
    # Top 46mm out of 297mm (~15.5% of height) must be pure white
    top_band = arr_p1[: int(arr_p1.shape[0] * 0.155), :]
    top_min = int(top_band.min())
    for i in range(n_pages):
        im_p = doc[i].render(scale=0.8).to_pil().convert("L")
        ap = np.array(im_p)
        # Exclude header/footer bands when checking blank body
        body = ap[int(ap.shape[0] * 0.17) : int(ap.shape[0] * 0.88), :]
        if (body < 240).sum() < 40:
            blanks.append(i + 1)
    doc.close()

    r_py = PdfReader(str(out_pdf))
    mb = round(out_pdf.stat().st_size / (1024 * 1024), 3)
    return {
        "path": str(out_pdf),
        "pages": len(r_py.pages),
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
    font-size: 8.8pt;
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
  font-size: 12.3pt; line-height: 1.36; color: #000000; background: #ffffff;
  text-align: justify; orphans: 3; widows: 3;
}
.nurej-box {
  border: 1.3pt solid #000000; background: #f2f2f2;
  padding: 6pt 10pt; margin: 0 0 9pt 0; text-align: center; page-break-inside: avoid;
}
.nurej-main { font-size: 13.2pt; font-weight: bold; text-transform: uppercase; margin: 0; }
.nurej-sub { font-size: 9.8pt; color: #222222; margin: 2pt 0 0 0; }
.destinatario {
  font-size: 12.6pt; font-weight: bold; text-transform: uppercase; text-align: left;
  margin: 8pt 0 8pt 0; page-break-after: avoid;
}
.qr-banner {
  border: 1pt solid #111111; background: #f5f5f5; padding: 5.5pt 8pt; margin: 0 0 9pt 0;
  display: table; width: 100%; page-break-inside: avoid;
}
.qr-cell-img { display: table-cell; width: 24mm; vertical-align: middle; text-align: center; padding-right: 8pt; }
.qr-cell-txt { display: table-cell; vertical-align: middle; font-size: 9.8pt; line-height: 1.26; text-align: justify; }
.suma-box {
  border: 0.8pt solid #333333; border-left: 3pt solid #000000; background: #f6f6f6;
  padding: 7pt 9.5pt; margin: 6pt 0 10pt 0; font-size: 11.2pt; line-height: 1.32;
}
.suma-title { font-weight: bold; text-transform: uppercase; text-decoration: underline; }
.titulo-sec {
  background: #e8e8e8; border-left: 3pt solid #000000; border-bottom: 0.7pt solid #333333;
  padding: 4.5pt 8pt; margin: 11pt 0 6pt 0;
  font-size: 11.9pt; font-weight: bold; text-transform: uppercase; text-align: left;
  page-break-inside: avoid; page-break-after: avoid;
}
.subtitulo {
  font-size: 11.9pt; font-weight: bold; margin: 7pt 0 3.5pt 0; text-align: left;
  page-break-after: avoid;
}
p { margin: 0 0 6pt 0; }
ol, ul { margin: 3.5pt 0 7pt 17pt; padding: 0; }
li { margin-bottom: 4pt; }
table.forense {
  width: 100%; border-collapse: collapse; margin: 7pt 0 9pt 0; font-size: 9.2pt; line-height: 1.22;
}
table.forense th, table.forense td {
  border: 0.65pt solid #333333; padding: 3.5pt 4.5pt; text-align: left; vertical-align: top;
}
table.forense th { background: #e0e0e0; font-weight: bold; text-transform: uppercase; font-size: 8.9pt; }
table.forense tr { page-break-inside: avoid; }
.alerta-box {
  border: 0.9pt solid #222222; background: #f3f3f3; padding: 6pt 8.5pt; margin: 6pt 0 8pt 0;
  font-size: 11.2pt; page-break-inside: avoid;
}
.plate-pair {
  width: 100%; border-collapse: collapse; margin: 7pt 0 8pt 0; page-break-inside: avoid;
}
.plate-pair th {
  background: #e2e2e2; border: 0.7pt solid #222222; padding: 3.5pt 6pt;
  font-size: 9.2pt; font-weight: bold; text-transform: uppercase; text-align: center;
}
.plate-pair td {
  border: 0.65pt solid #333333; padding: 4pt; text-align: center; vertical-align: middle; width: 50%;
  background: #ffffff;
}
.plate-pair td.cap {
  font-size: 8.5pt; line-height: 1.18; font-weight: bold; color: #111111; background: #f7f7f7; vertical-align: top;
}
.plate-pair img {
  max-width: 68mm; max-height: 54mm; width: auto; height: auto; filter: grayscale(100%) contrast(1.06);
}
.firmas-block { page-break-inside: avoid; margin-top: 10pt; }
.firmas-row3 { display: table; width: 100%; table-layout: fixed; margin-top: 4pt; }
.firmas-row2 { display: table; width: 84%; margin: 6pt auto 0 auto; table-layout: fixed; }
.f-cell { display: table-cell; text-align: center; vertical-align: bottom; padding: 0 5pt; }
.f-img-wrap { height: 22mm; display: flex; align-items: flex-end; justify-content: center; margin-bottom: 2pt; }
.f-img-wrap img { max-height: 21mm; max-width: 44mm; width: auto; height: auto; filter: grayscale(100%); }
.f-line { border-top: 0.85pt solid #000000; padding-top: 3pt; }
.f-name { font-weight: bold; font-size: 9.1pt; line-height: 1.15; text-transform: uppercase; }
.f-role { font-size: 8.1pt; color: #222222; line-height: 1.15; }
"""

TABLA_12_DIVERGENCIAS_HTML = """
<table class="forense">
  <thead>
    <tr>
      <th style="width:21%;">Divergencia Forense</th>
      <th style="width:39%;">Dato Oficial en Servidor SIREJ (idexpediente=357571 · ojsirejch.oj.gob.bo:8012)</th>
      <th style="width:40%;">Realidad Contradictoria en el Cuaderno Procesal Físico y Testimonio de Alzada</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <td><strong>DIVERGENCIA 01<br/>Ocultamiento y exclusión de Marvin Medrano (id=2135709)</strong></td>
      <td>• En <code>xhr_raw.partes</code> (<code>01_10147359_EXPEDIENTE.png</code>) consta inscrito oficialmente <strong>MARVIN GILMAR MEDRANO CHAMOSO</strong> como <strong>TERCERO (id=2135709)</strong>.</td>
      <td>• En <code>Auto (-)</code> de 24/06/2026 (19:46:56) la Jueza adultera su nombre a <em>«Marvin Climar Medrano Chamoso»</em> y rechaza <code>fs. 796–797</code> pese a sus Poderes con Código QR (Art. 78.I Ley 164); Secretaría le bloquea acceso en barandilla (17/11/2026) y lo omite en el 100% de las cédulas <code>230–239</code>.</td>
    </tr>
    <tr>
      <td><strong>DIVERGENCIA 02<br/>Esquizofrenia contra Yoselin Rosales (id=2174648) y niñas Cloe (16) y Alana (5)</strong></td>
      <td>• El <strong>13-10-2026 (18:18:28 y 18:22:45)</strong> la funcionaria del Juzgado 7° (<code>KEJQ0</code>) ejecuta <code>EDITAR PARTES</code> y <code>EDITAR DIRECCIONES</code> inscribiendo a <strong>YOSELIN ROSALES BALCAZAR</strong> como <strong>TERCERO (id=2174648)</strong>.</td>
      <td>• 9 días después (<code>Decreto 22/10/2026 14:11:30</code>, Pág. 2) la Jueza afirma que <em>«no fueron parte del proceso»</em> pese a la confesión de la adjudicataria en <code>fs. 2190–2191</code> (<code>Cargo 18448821</code>); CERO notificación personal <em>in situ</em> desde el 05/08/2026 (plazo Art. 427.II CPC en estricto <code>0</code>); <code>fs. 3614</code> ordena notificar por <em>«rasgos fisonómicos»</em> sin DNA (<code>Cargo 4301</code>) y Sala la omite en cédulas <code>233–239</code>.</td>
    </tr>
    <tr>
      <td><strong>DIVERGENCIA 03<br/>Desprotección de Adulta Mayor Lucía Vargas (80 años · Asiento B-2 USD 50.000)</strong></td>
      <td>• Inscrita en SIREJ con <code>id=2062765</code>; sus oposiciones <code>18608522</code> (Sala 2ª, 26/11) y <code>18615289</code> / <code>02G</code> (Juzgado 7°, 27/11) figuran con <code>recepcionado: true</code> pero congeladas con <code>idactuado: -1101</code>.</td>
      <td>• Notificada clandestinamente en tablero (<code>fs. 1801–1804</code>) pese a discapacidad certificada (Arts. 67–71 CPE); decretos de 25/09 y 22/10/2026 fingen ejecutoria de sus USD 50.000 contradiciendo la confesión expresa de no-resolución de fondo del <code>Auto</code> de 24/06/2026 (20:16:51, Pág. 3/3) y violando el Art. 427.III–IV CPC.</td>
    </tr>
    <tr>
      <td><strong>DIVERGENCIA 04<br/>Ex-apoderados del Banco con Poder revocado mantenidos activos</strong></td>
      <td>• Mantiene como <code>DTE. REPRESENTANTE</code> a <code>Ricardo Rivero Vaca</code> (<code>id=1630940</code>) y <code>Devadip Tito Avendaño Arciénega</code> (<code>id=1630941</code>) y vuelca en el acto a <code>ACTUADOS</code> su escrito <code>18610753</code> (26/11).</td>
      <td>• El <strong>Certificado Específico SEPREC N° 1199780/2026 (QR: 9W29XVMAN6, 50 págs.)</strong> prueba en <strong>Pág. 40</strong> la <strong>REVOCATORIA EXPRESA del Poder N° 365/2020 inscrita el 20/05/2025</strong> (E.P. 334/2025), cláusula conjunta <code>«Y»</code> (Págs. 23 y 36) y <strong>722 días sin matrícula vigente</strong> en Libro 21 (Pág. 49).</td>
    </tr>
    <tr>
      <td><strong>DIVERGENCIA 05<br/>Agujero Negro de 13 días (11/11 al 24/11/2026) y 6 Cargos suprimidos</strong></td>
      <td>• Entre <code>11-11-2026 15:13:38</code> y <code>24-11-2026 08:59:51</code> la tabla oficial de <code>ACTUADOS</code> registra <strong>CERO (0) memoriales y CERO (0) providencias</strong>.</td>
      <td>• Se suprimieron física e informáticamente los <strong>6 Cargos con sello de código de barras SIREJ</strong> ingresados por Plataforma: <code>18533324</code> (10/11), <code>18547083</code> (13/11, Complementación suspensiva Art. 226.IV CPC), <code>18557391</code> (16/11), <code>18557439</code> (16/11, 100% recaudos), <code>18563137</code> (17/11) y <code>18563152</code> (17/11).</td>
    </tr>
    <tr>
      <td><strong>DIVERGENCIA 06<br/>Secuestro de 10 envíos SIREJ-WEB (idactuado: -1101) + Cargo 18615912</strong></td>
      <td>• Los <strong>10 envíos electrónicos</strong> de RPA <code>5571820JCSG</code> (<code>18608457, 18608463, 18608472, 18608522, 18615281</code> en Sala 2ª; y <code>18615286, 18615289, 18615298, 18618093, 18618094</code> en J7°) tienen <code>recepcionado: true</code> pero <code>idactuado: -1101</code> (0% en <code>ACTUADOS</code>).</td>
      <td>• El <strong>Cargo físico 18615912</strong> (<code>27/11 14:48:21</code>, <code>AVSL0 F:1 D:11</code> en Sala 2ª con firmas autógrafas) tampoco ingresó a SIREJ; mientras que el memorial <code>18610753</code> del Banco (26/11 16:10:54) pasó directo a sorteo (<code>08:58:41</code>), despacho en 25s (<code>08:59:06</code>) y decreto (<code>12:48:02</code>).</td>
    </tr>
    <tr>
      <td><strong>DIVERGENCIA 07<br/>Memoriales de la defensa en 0 Bytes en SIREJ</strong></td>
      <td>• Los memoriales externos de la defensa <code>17980724</code> (02/07/2026) y <code>18383591</code> (05/10/2026) descargan vacíos en <strong>0 Bytes</strong>.</td>
      <td>• El 100% de los memoriales de Banco Ganadero S.A. y de la adjudicataria están digitalizados íntegros y legibles, impidiendo la compulsa equilibrada en Alzada.</td>
    </tr>
    <tr>
      <td><strong>DIVERGENCIA 08<br/>Posfechamiento de 4 días del Auto Simple 1126/26 y hora en blanco</strong></td>
      <td>• En <code>seguimiento</code> (<code>idseg=18522743</code>) la Jueza <code>NBBM1</code> creó y cerró el Auto el <strong>viernes 06-11-2026 a hrs. 16:28:18</strong>; devolución a Secretaría recién el <code>10-11-2026 17:48:48</code>.</td>
      <td>• En el texto y en <code>fs. 3608–3611</code> aparece <strong>posfechado 4 días hacia el futuro como «10 de noviembre de 2026»</strong>, y el sello físico de devolución en <code>fs. 3611</code> tiene la <strong>HORA EN BLANCO</strong>.</td>
    </tr>
    <tr>
      <td><strong>DIVERGENCIA 09<br/>Posfechamiento y hora falsa 18:30 en Decreto clandestino fs. 3614</strong></td>
      <td>• En <code>seguimiento</code> (<code>idseg=18530288</code>) la Jueza <code>NBBM1</code> creó el decreto el <strong>lunes 09-11-2026 a hrs. 18:31:00</strong>; el 10/11/2026 NO se creó ninguna resolución en SIREJ.</td>
      <td>• En papel (<code>fs. 3614</code>) fue posfechado al <code>10/11/2026</code>, con Libro de Tomas de Razón en raya (<code>—</code>) sin firma de auxiliar y sello manuscrito con <strong>hora falsa «18:30» del 10/11/2026</strong> (41 min después de la única devolución en SIREJ a las <code>17:48:48</code>).</td>
    </tr>
    <tr>
      <td><strong>DIVERGENCIA 10<br/>Retención >144h en >1.500 hojas sueltas y nota apócrifa fs. 1432</strong></td>
      <td>• No existe ningún informe ni constancia secretarial registrada en SIREJ el <code>18/11/2026</code>.</td>
      <td>• Retención ilegal hasta el 24/11 en <code>>1.500</code> hojas sueltas fotografiadas el 18/11, recorte de <code>fs. 1–2</code> e inserción extra-SIREJ de nota unilateral en <code>fs. 1432</code> (<code>18/11 17:31</code>) desconociendo la suspensión del Art. 226.IV CPC (<code>Cargo 18547083</code> de 13/11).</td>
    </tr>
    <tr>
      <td><strong>DIVERGENCIA 11<br/>Radicatoria 25/11 y Decreto 27/11 en Sala sin NUREJ y con Auto ajeno 1133/2026</strong></td>
      <td>• PDFs oficiales <code>idseg=18601922</code> y <code>18614988</code> (<code>CEHB0</code>); salto de cédula <code>10147359-236</code> en Casillero y 10 filas fantasma <code>WEBSI</code> (<code>idnotificacion: -999</code>) el 26/11.</td>
      <td>• Ambos decretos tienen <strong>JUZGADO: [en blanco]</strong> y <strong>NUREJ: [en blanco]</strong>; y la Radicatoria de 25/11 invoca por plantilla ajena un inexistente <em>«Auto N° 1133/2026, de 03 de noviembre, de fs. 50 vta del testimonio»</em> y <em>«apelación de fs. 52-53 vta»</em>.</td>
    </tr>
    <tr>
      <td><strong>DIVERGENCIA 12<br/>Notificaciones en Secretaría durante prisión en San Roque + VIS 10025 y CIC ASFI</strong></td>
      <td>• <code>AUTO</code> de 24/02/2026, <code>DECRETO</code> nocturno de 25/02/2026 (22:09:12) y cédulas en Secretaría <code>10147359-53, 54 y 55</code> de 02/03/2026.</td>
      <td>• El coejecutado estaba privado de libertad en el penal de San Roque (12/02 al 05/03/2026, anulado por <strong>AV Firme N° 131/2026</strong>) sin notificación personal (Art. 84 CPC); subasta nula sobre Vivienda de Interés Social (<strong>Operación VIS N° 10025 al 4,00%</strong>, Art. 82.II Ley 393) y saldo en <strong>CIC ASFI N° 1476065720</strong> inalterado en <code>Bs. 450.223,53</code> al 30/09/2026 tras adjudicación de <code>Bs. 994.028,31</code>.</td>
    </tr>
  </tbody>
</table>
"""

TABLA_17_CARGOS_HTML = """
<table class="forense">
  <thead>
    <tr>
      <th style="width:6%;">#</th>
      <th style="width:17%;">Cargo / Boleta SIREJ</th>
      <th style="width:16%;">Fecha y Hora</th>
      <th style="width:17%;">Estrado Destino</th>
      <th style="width:28%;">Sujeto e Instituto Procesal Interpuesto</th>
      <th style="width:16%;">Anomalía en SIREJ</th>
    </tr>
  </thead>
  <tbody>
    <tr><td>1</td><td><strong>18533324</strong> (Físico)</td><td>10/11/2026 11:43:11</td><td>Juzgado 7° Civil</td><td>Incidente Impersonería + SEPREC 50 págs. (QR: <code>9W29XVMAN6</code>)</td><td>Omitido en ACTUADOS y Testimonio</td></tr>
    <tr><td>2</td><td><strong>18547083</strong> (Físico)</td><td>13/11/2026 (en 48h)</td><td>Juzgado 7° Civil</td><td>Explicación y Complementación (Art. 226.III–IV CPC) + anticipo recaudos</td><td>Omitido para fingir caducidad</td></tr>
    <tr><td>3</td><td><strong>18557391</strong> (Físico)</td><td>16/11/2026 10:50:46</td><td>Juzgado 7° Civil</td><td>Reposición Atemporal + Nulidad contra <code>fs. 3614</code> + 17 anexos</td><td>Omitido en ACTUADOS (F:8 D:17)</td></tr>
    <tr><td>4</td><td><strong>18557439</strong> (Físico)</td><td>16/11/2026 10:55:20</td><td>Juzgado 7° Civil</td><td>Reposición c/ Apelación <code>Auto 1126/26</code> + 100% recaudos + 56 anexos</td><td>Omitido en ACTUADOS y Testimonio</td></tr>
    <tr><td>5</td><td><strong>18563137</strong> (Físico)</td><td>17/11/2026 10:04:40</td><td>Juzgado 7° Civil</td><td>Solicitud Conciliación Intraprocesal Virtual (Arts. 234.V y 235.III CPC)</td><td>Omitido en ACTUADOS (F:4 D:0)</td></tr>
    <tr><td>6</td><td><strong>18563152</strong> (Físico)</td><td>17/11/2026 10:05:58</td><td>Juzgado 7° Civil</td><td>Incidente Vías de Hecho y bloqueo de recaudos/apoderados QR</td><td>Omitido 24h antes de nota fs.1432</td></tr>
    <tr><td>7</td><td><strong>18608457</strong> (02A Web)</td><td>26/11/2026 12:39:31</td><td>Sala Civil 2ª</td><td>Queja Art. 281.II CPC + Tomo I Dossier Espejo (SEPREC 50h + CIC, 102p)</td><td>Retenido <code>idactuado: -1101</code></td></tr>
    <tr><td>8</td><td><strong>18608463</strong> (02B Web)</td><td>26/11/2026 12:40:39</td><td>Sala Civil 2ª</td><td>Tomo II Dossier Espejo (Poder 365/2020 + 6 Cargos + DNA 4301, 58p)</td><td>Retenido <code>idactuado: -1101</code></td></tr>
    <tr><td>9</td><td><strong>18608472</strong> (02C Web)</td><td>26/11/2026 12:41:47</td><td>Sala Civil 2ª</td><td>Tomo III Dossier Espejo (Pericia Dataflex + Confesión + AV 324/579, 56p)</td><td>Retenido <code>idactuado: -1101</code></td></tr>
    <tr><td>10</td><td><strong>18608522</strong> (02D Web)</td><td>26/11/2026 12:47:18</td><td>Sala Civil 2ª</td><td>Apersonamiento y Oposición <strong>Sra. Lucía Vargas</strong> (80 años, B-2, 27p)</td><td>Retenido <code>idactuado: -1101</code></td></tr>
    <tr><td>11</td><td><strong>18615281</strong> (02E Web)</td><td>27/11/2026 13:35:33</td><td>Sala Civil 2ª</td><td>Apersonamiento y Oposición <strong>Yoselin Rosales</strong> y niñas Cloe/Alana (47p)</td><td>Retenido <code>idactuado: -1101</code></td></tr>
    <tr><td>12</td><td><strong>18615286</strong> (02F Web)</td><td>27/11/2026 13:35:55</td><td>Juzgado 7° Civil</td><td>Espejo Radicatoria Sala 2ª + SEPREC <code>9W29XVMAN6</code> + VIS 10025 (92p)</td><td>Retenido <code>idactuado: -1101</code></td></tr>
    <tr><td>13</td><td><strong>18615289</strong> (02G Web)</td><td>27/11/2026 13:36:56</td><td>Juzgado 7° Civil</td><td>Oposición Adulta Mayor <strong>Sra. Lucía Vargas</strong> Art. 427.III–IV (16p)</td><td>Retenido <code>idactuado: -1101</code></td></tr>
    <tr><td>14</td><td><strong>18615298</strong> (02H Web)</td><td>27/11/2026 13:37:59</td><td>Juzgado 7° Civil</td><td>Oposición Materna <strong>Yoselin Rosales</strong> + DNA 4301 vs. fs. 3614 (44p)</td><td>Retenido <code>idactuado: -1101</code></td></tr>
    <tr><td>15</td><td><strong>18615912</strong> (Físico)</td><td>27/11/2026 14:48:21</td><td>Sala Civil 2ª</td><td>Ratificación autógrafa en ventanilla (<code>AVSL0 F:1 D:11</code>, 3 firmas)</td><td>Inexistente en ACTUADOS/Casillero</td></tr>
    <tr><td>16</td><td><strong>18618093</strong> (Web)</td><td>29/11/2026 09:43:51</td><td>Juzgado 7° Civil</td><td>Incidente de Nulidad Insubsanable por Impersonería SEPREC (27p)</td><td>Retenido <code>idactuado: -1101</code></td></tr>
    <tr><td>17</td><td><strong>18618094</strong> (Web)</td><td>29/11/2026 09:45:06</td><td>Juzgado 7° Civil</td><td>Certificado Específico SEPREC N° <code>1199780/2026</code> (50p, QR <code>9W29XVMAN6</code>)</td><td>Retenido <code>idactuado: -1101</code></td></tr>
  </tbody>
</table>
"""


def build_firmas_html(sigs_b64: dict[str, str], fecha_txt: str = "Sucre, 01 de diciembre de 2026.") -> str:
    return f"""
    <div class="firmas-block">
      <p style="text-align:center; font-weight:bold; margin:8pt 0 2pt 0;">Será Estricta Justicia. &nbsp;&nbsp; {fecha_txt}</p>
      <div class="firmas-row3">
        <div class="f-cell">
          <div class="f-img-wrap"><img src="{sigs_b64['tapia']}" alt="Firma Dr. Tapia" /></div>
          <div class="f-line">
            <div class="f-name">DR. IGNACIO P. TAPIA VARGAS</div>
            <div class="f-role">C.I. N° 1115682 CH. · Coejecutado por sí<br/>y Coadyuvante Tutelar (Art. 46 CPC)</div>
          </div>
        </div>
        <div class="f-cell">
          <div class="f-img-wrap"><img src="{sigs_b64['lucia']}" alt="Firma Sra. Lucía Vargas" /></div>
          <div class="f-line">
            <div class="f-name">SRA. LUCÍA VARGAS SANDOVAL</div>
            <div class="f-role">Adulta Mayor (80 años · Discapacidad)<br/>Tercera Preferente Asiento B-2 ($us. 50.000)</div>
          </div>
        </div>
        <div class="f-cell">
          <div class="f-img-wrap"><img src="{sigs_b64['yoselin']}" alt="Firma Yoselin Rosales" /></div>
          <div class="f-line">
            <div class="f-name">YOSELIN ROSALES BALCÁZAR</div>
            <div class="f-role">C.I. N° 6329000 SC. · Tercera SIREJ (id=2174648)<br/>Madre Tutelar de Cloe (16) y Alana (5)</div>
          </div>
        </div>
      </div>
      <div class="firmas-row2">
        <div class="f-cell">
          <div class="f-img-wrap"><img src="{sigs_b64['marvin']}" alt="Firma Lic. Marvin Medrano" /></div>
          <div class="f-line">
            <div class="f-name">LIC. MARVIN G. MEDRANO CHAMOSO</div>
            <div class="f-role">C.I. N° 12740296 · Tercero SIREJ (id=2135709)<br/>Apoderado con QR F37moRvsfJC2 / GX5X12Y891</div>
          </div>
        </div>
        <div class="f-cell">
          <div class="f-img-wrap"><img src="{sigs_b64['abogado']}" alt="Firma Dr. Julio César Saavedra" /></div>
          <div class="f-line">
            <div class="f-name">DR. JULIO CÉSAR SAAVEDRA G.</div>
            <div class="f-role">ABOGADO PATROCINANTE<br/>Matrícula RPA N° 5571820JCSG · ICACH 4582</div>
          </div>
        </div>
      </div>
    </div>
    """


def make_plate_pair_html(hdr: str, b64_1: str, cap1: str, b64_2: str, cap2: str) -> str:
    return f"""
    <table class="plate-pair">
      <tr><th colspan="2">{hdr}</th></tr>
      <tr>
        <td><img src="{b64_1}" alt="Prueba 1" /></td>
        <td><img src="{b64_2}" alt="Prueba 2" /></td>
      </tr>
      <tr>
        <td class="cap">{cap1}</td>
        <td class="cap">{cap2}</td>
      </tr>
    </table>
    """


def build_memorial_juzgado7_html(qr_b64: str, sigs_b64: dict[str, str], plates_b64: dict[str, str]) -> str:
    css = CSS_FORENSE_A4.replace(
        "__CINTILLA__",
        "NUREJ: 10147359 (EXP. 90/2023 · IDEXPEDIENTE 357571) | INCIDENTE NULIDAD CUADERNO PARALELO — JUZGADO 7° CIVIL",
    )
    p_pair1 = make_plate_pair_html(
        "LÁMINA FORENSE I — SUJETOS INSCRITOS EN «SIREJ» VS. SECUESTRO DE 10 ENVÍOS EN «DOCUMENTOS EXTERNOS» (IDACTUADO: -1101)",
        plates_b64["PRUEBA_G01"],
        "PRUEBA G-01: Lista Partes oficial viva en SIREJ (idexpediente=357571) donde constan inscritos MARVIN MEDRANO (TERCERO), YOSELIN ROSALES (TERCERO) y LUCÍA VARGAS.",
        plates_b64["PRUEBA_G09"],
        "PRUEBA G-09: Pestaña DOCUMENTOS EXTERNOS al 29/11/2026 probando los 10 envíos recepcionados (18608457 a 18618094) retenidos fuera de ACTUADOS (idactuado: -1101).",
    )
    p_pair2 = make_plate_pair_html(
        "LÁMINA FORENSE II — POSFECHAMIENTO INFORMÁTICO DE RESOLUCIONES Y SELLOS ADULTERADOS EN FOJAS 3611 Y 3614",
        plates_b64["PRUEBA_G11"],
        "PRUEBA G-11: Auto Simple N° 1126/26 creado el viernes 06/11/2026 16:28:18 en SIREJ pero posfechado al 10/11/2026, con sello de devolución en Fs. 3611 con HORA EN BLANCO.",
        plates_b64["PRUEBA_G12"],
        "PRUEBA G-12: Decreto de Fs. 3614 («rasgos fisonómicos») creado el lunes 09/11/2026 18:31:00 posfechado al 10/11, Toma de Razón en raya («—») y hora falsa «18:30».",
    )
    firmas = build_firmas_html(sigs_b64)
    return f"""<!DOCTYPE html>
<html lang="es">
<head><meta charset="UTF-8" /><title>INCIDENTE_NULIDAD_JUZGADO_7_CIVIL_10147359</title><style>{css}</style></head>
<body>
<div class="nurej-box">
  <div class="nurej-main">NUREJ: 10147359 — EXPEDIENTE N° 90/2023 (IDEXPEDIENTE SIREJ: 357571)</div>
  <div class="nurej-sub">En Alzada ante Sala Civil, Comercial y Social 2ª (Reg. Prevención fs. 3346–3352) · Incidente Autónomo de Nulidad Absoluta por Cuaderno Paralelo, Ocultamiento de 17 Recursos e Invisibilización de Sujetos Procesales</div>
</div>

<div class="destinatario">SEÑORA JUEZA PÚBLICO CIVIL Y COMERCIAL N° 7 DE LA CAPITAL — SUCRE.—</div>

<div class="qr-banner">
  <div class="qr-cell-img">
    <img src="{qr_b64}" style="width:21mm; height:21mm; border:0.6pt solid #000; background:#fff; padding:1pt;" alt="QR SEPREC" />
  </div>
  <div class="qr-cell-txt">
    <strong>VERIFICACIÓN CRIPTOGRÁFICA EN 3 SEGUNDOS (ART. 78.I LEY N° 164, LEY N° 1080 Y ARTS. 144.II Y 148.III LEY N° 439):</strong>
    El Código QR adjunto remite a la validación estatal directa del <strong>Certificado Específico SEPREC N° 1199780/2026 (Código QR: <code>9W29XVMAN6</code>, 50 páginas)</strong> que certifica en su Pág. 40 la <strong>Revocatoria Expresa del Poder N° 365/2020 inscrita el 20/05/2025</strong> y en su Pág. 49 los <strong>722 días sin actualización de Matrícula 1028421024</strong>, conjuntamente con los códigos <code>GX5X12Y891</code> (SEPREC) y <code>F37moRvsfJC2</code> (DIRNOPLU/SINPLU) y los 20 respaldos con huella <code>SHA-256</code> del servidor <code>ojsirejch.oj.gob.bo:8012</code>.
  </div>
</div>

<div class="suma-box"><span class="suma-title">SUMA SIMÉTRICA:</span>
<strong>1)</strong> PROMUEVE INCIDENTE AUTÓNOMO DE NULIDAD ABSOLUTA INSUBSANABLE DE ORDEN PÚBLICO POR VICIOS SOBREVINIENTES Y EXISTENCIA PROBADA DE «CUADERNO PROCESAL PARALELO» (ARTS. 5, 105.II, 106.I, 107.III <em>A CONTRARIO SENSU</em>, 109.I Y 338–344 LEY N° 439; ART. 17.I LEY N° 025; SCP 0450/2012), DEMOSTRADO MEDIANTE DOCE (12) DIVERGENCIAS OBJETIVAS ENTRE EL SERVIDOR OFICIAL «SIREJ» (<code>IDEXPEDIENTE=357571</code>) Y EL CUADERNO FÍSICO;
<strong>2)</strong> DENUNCIA EL OCULTAMIENTO SISTEMÁTICO DE DIECISIETE (17) RECURSOS, INCIDENTES Y MEMORIALES INTERPUESTOS (6 CARGOS FÍSICOS POST-FS. 3611 BORRADOS EN EL «AGUJERO NEGRO» DEL 11/11 AL 24/11/2026, 10 ENVÍOS «SIREJ-WEB» SECUESTRADOS CON <code>IDACTUADO: -1101</code>, CARGO FÍSICO <code>18615912</code> Y ARCHIVOS EN <code>0 BYTES</code>), EXIGIENDO SU INCORPORACIÓN INMEDIATA A «ACTUADOS», COSTURA Y FOLIACIÓN;
<strong>3)</strong> IMPUGNA LA EXCLUSIÓN, INVISIBILIZACIÓN Y PERSECUCIÓN CONTRADICTORIA DE LOS SUJETOS DADOS DE ALTA EN EL PROPIO «SIREJ»: LIC. MARVIN GILMAR MEDRANO CHAMOSO (<code>ID=2135709</code>), YOSELIN ROSALES BALCÁZAR (<code>ID=2174648</code>) JUNTO A LAS NIÑAS CLOE (16) Y ALANA (5) —CON PLAZO EN ESTRICTO CERO «0» POR AUSENCIA DE NOTIFICACIÓN PERSONAL <em>IN SITU</em> (ART. 427.II CPC) Y NULIDAD RADICAL DEL DECRETO POSFECHADO DE FS. 3614 («RASGOS FISONÓMICOS»)— Y ADULTA MAYOR DE 80 AÑOS SRA. LUCÍA VARGAS SANDOVAL (<code>ID=2062765</code>, ASIENTO B-2 USD 50.000,00, ART. 427.III–IV CPC);
<strong>4)</strong> INVOCA LA NULIDAD POR IMPERSONERÍA SOBREVENIDA DEL PODER N° 365/2020 REVOCADO EL 20/05/2025 (SEPREC QR: <code>9W29XVMAN6</code>), NOTIFICACIONES FICTICIAS DURANTE RECLUSIÓN EN SAN ROQUE (AV FIRME N° 131/2026), VIVIENDA DE INTERÉS SOCIAL INEMBARGABLE (OPERACIÓN VIS N° 10025 AL 4,00%, ART. 82.II LEY 393) Y SALDO INALTERADO EN CIC ASFI N° 1476065720 (PREJUDICIALIDAD ART. 400.II CPC, CUD <code>101102012600430</code>);
<strong>5)</strong> SOLICITA CERTIFICACIÓN LITERAL DEL LIBRO DE TOMAS DE RAZÓN (FS. 3608–3614), ELEVACIÓN COMPLEMENTARIA ÍNTEGRA A SALA CIVIL 2ª Y OFICIO A JEFATURA INFORMÁTICA DEL TDJ;
<strong>6)</strong> EXIGE AUTO INTERLOCUTORIO MOTIVADO Y NUMERADO (ARTS. 210–211 CPC), INTERPONE EN SUBSIDIO REPOSICIÓN ATEMPORAL CON APELACIÓN ALTERNATIVA (ARTS. 227, 253.II, 254 Y 260.II CPC) Y MEDIDA DE ABSTENCIÓN DE DESAPODERAMIENTO Y PAGO DE FONDOS.— OTROSÍES CON DOSSIER DE 20 PRUEBAS SHA-256.</div>

<p><strong>1. DR. IGNACIO PASTOR TAPIA VARGAS</strong> (<strong>C.I. N° 1115682 CH.</strong>, Médico Cirujano, con domicilio real familiar en Condominio Bancario, Lote A-4, Casa N° 103, Zona Bajo Tucsupaya de Sucre), actuando por derecho propio como coejecutado y en asistencia familiar tutelar (Art. 46 CPC; Arts. 67–71 CPE; Leyes N° 369 y N° 223) de mi señora madre; <strong>2. SRA. LUCÍA VARGAS SANDOVAL</strong> (adulta mayor de <strong>80 años de edad</strong> con discapacidad y postración médicamente certificada, inscrita en SIREJ con <code>id=2062765</code> y <strong>Tercera Acreedora Hipotecaria de Grado Preferente inscrita en el Asiento B-2 por USD 50.000,00 sobre la Matrícula N° 1.01.1.99.0023182</strong>, Art. 427.III–IV CPC); <strong>3. YOSELIN ROSALES BALCÁZAR</strong> (<strong>C.I. N° 6329000 SC.</strong>, inscrita oficialmente por este propio Juzgado como <strong>TERCERO en SIREJ bajo <code>id=2174648</code></strong> desde el 13/10/2026, poseedora real continua desde el 05/08/2026 y madre en ejercicio de autoridad materna de las niñas menores <strong>CLOE ARANDIA ROSALES [16 años, C.I. 15735117]</strong> y <strong>ALANA GIL ROSALES [5 años, C.I. 16509140]</strong>, Art. 60 CPE, Arts. 12, 124 y 188 Ley N° 548 y Cargo Oficial DNA Sucre N° 4301); y <strong>4. LIC. MARVIN GILMAR MEDRANO CHAMOSO</strong> (<strong>C.I. N° 12740296</strong>, inscrito oficialmente como <strong>TERCERO en SIREJ bajo <code>id=2135709</code></strong> y Apoderado Legal con mandato verificable por QR <code>F37moRvsfJC2</code> y <code>GX5X12Y891</code>); todos asistidos por el abogado patrocinante <strong>DR. JULIO CÉSAR SAAVEDRA GONZALES (Matrícula RPA N° 5571820JCSG)</strong>, dentro del proceso <strong>NUREJ 10147359 (Exp. N° 90/2023)</strong>, ante Su Autoridad con todo respeto exponemos, probamos y pedimos:</p>

<div class="titulo-sec">I. PRUEBA INFORMÁTICA Y DOCUMENTAL DEL «CUADERNO PROCESAL PARALELO»: LAS DOCE (12) DIVERGENCIAS OBJETIVAS ENTRE «SIREJ» (IDEXPEDIENTE 357571) Y EL CUADERNO FÍSICO</div>
<p>Conforme a los Artículos 5, 105 Parágrafo II, 106 Parágrafo I, 107 Parágrafo III <em>a contrario sensu</em> y 109 Parágrafo I de la Ley N° 439, Artículo 17 Parágrafo I de la Ley N° 025 y la doctrina vinculante de las <strong>SC 0731/2010-R</strong> y <strong>SCP 0450/2012</strong> (inexistencia de preclusión frente a vicios sobrevinientes y cosa juzgada aparente lesiva a derechos fundamentales), la auditoría practicada sobre el servidor oficial <code>ojsirejch.oj.gob.bo:8012</code> (<code>idexpediente=357571</code>: 434 filas de seguimiento, 418 de casillero y 10 PDFs internos) en cotejo directo con el cuaderno físico acredita <strong>doce (12) divergencias materiales</strong> que demuestran la tramitación de un <strong>CUADERNO PROCESAL PARALELO</strong>:</p>
{TABLA_12_DIVERGENCIAS_HTML}
{p_pair1}

<div class="titulo-sec">II. OCULTAMIENTO SISTEMÁTICO DE DIECISIETE (17) RECURSOS, INCIDENTES Y MEMORIALES INTERPUESTOS Y PRIMACÍA LEGAL DEL REGISTRO «SIREJ»</div>
<p>En el Distrito Judicial de Chuquisaca no existe norma alguna que autorice silenciar memoriales recibidos con sello oficial o vía plataforma electrónica (Artículos 94.I, 95, 120 y 187 nums. 2, 14 y 16 de la Ley N° 025; Artículo 100 de la Ley N° 439; Artículo 78.I de la Ley N° 164; Artículos 4, 7, 8.II y 9 de la Ley N° 1080; y <strong>SCP 0318/2019-S2, SCP 0657/2019-S2 y SCP 0114/2025-S2</strong>). Sin embargo, el cotejo informático demuestra que <strong>diecisiete (17) escritos e impugnaciones</strong> permanecen ocultados fuera del hilo de <code>ACTUADOS</code>, mientras los escritos suscritos por ex-apoderados sin mandato del Banco se tramitan de inmediato:</p>
{TABLA_17_CARGOS_HTML}

<div class="titulo-sec">III. EXCLUSIÓN E INVISIBILIZACIÓN CONTRADICTORIA DE ACTORES Y TERCEROS INSCRITOS EN EL PROPIO SISTEMA «SIREJ» (MARVIN MEDRANO, YOSELIN ROSALES Y NIÑAS, Y ADULTA MAYOR SRA. LUCÍA VARGAS)</div>
<p><strong>3.1. Lic. Marvin Gilmar Medrano Chamoso (<code>id=2135709</code> en SIREJ):</strong> Resulta jurídicamente inadmisible que mientras el propio servidor del Juzgado lo mantiene registrado como <code>TERCERO</code>, en el papel se altere su nombre a <em>«Marvin Climar»</em> (<code>Auto 24/06/2026 19:46:56</code>) desconociendo documentos públicos con validación QR inmediata (Art. 78.I Ley N° 164 y Art. 148.III CPC), se le impida físicamente en barandilla revisar las hojas sueltas y cubrir recaudos (<code>Cargo 18563152</code>) y se lo excluya de todas las cédulas de notificación.</p>
<p><strong>3.2. Sra. Yoselin Rosales Balcázar (<code>id=2174648</code> en SIREJ) y menores Cloe (16 años) y Alana (5 años):</strong> Habiendo el propio Juzgado 7° inscrito su alta como <code>TERCERO</code> el <strong>13/10/2026 (18:18:28, <code>KEJQ0</code>)</strong> y mediando confesión judicial espontánea de la adjudicataria en <code>fs. 2190–2191</code> (<code>Cargo 18448821</code>), adolece de nulidad absoluta tanto el decreto de <code>22/10/2026</code> que niega su condición de parte como el decreto posfechado de <strong><code>fs. 3614</code></strong> (creado el lunes <code>09/11/2026 18:31:00</code> sin registro en Toma de Razón y con hora falsa <code>18:30</code> del 10/11) que pretende notificar por <em>«descripción de rasgos fisonómicos»</em> a niñas plenamente identificadas que residen continuamente allí desde el <strong>05 de agosto de 2026</strong> con <strong>CERO notificación personal o <em>in situ</em> (plazo del Art. 427.II CPC en estricto cero «0»)</strong> y bajo tutela activa de la <strong>DNA Sucre (Cargo N° 4301, Art. 60 CPE y Art. 188 Ley N° 548)</strong> y de la <strong>Defensoría del Pueblo (Caso <code>DP/SSP/19406/2026</code>)</strong>.</p>
<p><strong>3.3. Adulta Mayor de 80 años con discapacidad Sra. Lucía Vargas Sandoval (<code>id=2062765</code> · Asiento B-2 por USD 50.000,00):</strong> Reconocido su gravamen hipotecario preferente del Asiento B-2 en <code>fs. 3610 vlta.</code> del propio <code>Auto Simple N° 1126/26</code> y habiendo confesado este Juzgado en el <code>Auto</code> de <code>24/06/2026 (20:16:51, Pág. 3/3)</code> que <strong>jamás emitió pronunciamiento de fondo sobre <code>fs. 1034–1043</code></strong>, rige de pleno derecho la <strong>prohibición taxativa del Artículo 427 Parágrafos III y IV del CPC</strong> que veda librar mandamiento de desapoderamiento o entregar dineros del remate al ejecutante antes de resolver y pagar preferentemente su acreencia de USD 50.000,00 (<code>Cargo 18615289 / 02G</code>).</p>
{p_pair2}

<div class="titulo-sec">IV. NULIDAD RADICAL POR IMPERSONERÍA SOBREVENIDA DEL PODER REVOCADO N° 365/2020 (QR SEPREC: 9W29XVMAN6), RECLUSIÓN EN SAN ROQUE (AV 131/2026), VIVIENDA DE INTERÉS SOCIAL (VIS 10025) Y CIC ASFI</div>
<p>Todo lo obrado con posterioridad al <strong>20 de mayo de 2025</strong> —incluidos la subasta de <code>13/04/2026</code>, la liquidación de <code>fs. 1807</code> y los memoriales <code>18560141</code> y <code>18610753</code>— es nulo de pleno derecho (Art. 44.I num. 1 CPC y Art. 827 num. 1 CC) porque el propio Banco Ganadero S.A. inscribió el <strong>20/05/2025</strong> la <strong>Escritura Pública N° 334/2025 revocando expresamente el Poder N° 365/2020</strong> (Cert. SEPREC N° <code>1199780/2026</code>, Pág. 40/50, <code>QR: 9W29XVMAN6</code>), sumándose la caducidad de 42 días de su matrícula al dictarse la Sentencia Inicial N° 121/2023 (<code>fs. 48–50</code>) y 722 días sin renovación en el Libro 21 (Pág. 49/50), las notificaciones ficticias en Secretaría (<code>cédulas 53–55</code> de <code>02/03/2026</code>) practicadas mientras el coejecutado estaba detenido en el penal de San Roque (detención anulada por <strong>Auto de Vista Firme N° 131/2026</strong>), la inembargabilidad de orden público de la vivienda familiar financiada bajo régimen de <strong>Vivienda de Interés Social (Operación N° 10025 al 4,00%, Reporte Core 8441, Art. 2.II Ley N° 1670 y Art. 82.II Ley N° 393, avalúo firme USD 320.332,44)</strong> y la falsedad contable revelada por el <strong>Reporte Histórico CIC ASFI N° 1476065720</strong> (saldo reportado al 30/09/2026 de <code>Bs. 450.223,53</code> inalterado tras adjudicación de <code>Bs. 994.028,31</code>, investigada en <strong>CUD <code>101102012600430</code></strong>, Art. 400.II CPC).</p>

<div class="titulo-sec">V. DILIGENCIAS INMEDIATAS DE COMPROBACIÓN EN SECRETARÍA Y JEFATURA INFORMÁTICA</div>
<p>Al amparo de los Artículos 24 y 180.I de la CPE, Artículo 94.I de la Ley N° 025 y las <strong>SCP 0018/2018-S4 y SCP 0300/2020-S4</strong>, solicitamos: <strong>(a)</strong> Certificación Literal del Libro de Tomas de Razón sobre el <code>Auto Simple N° 1126/26</code> (creado el 06/11/2026 16:28:18 y fechado 10/11 con hora de devolución en blanco en <code>fs. 3611</code>) y sobre el decreto de <code>fs. 3614</code> (creado el 09/11/2026 18:31:00 con Toma de Razón en raya y hora manuscrita <code>18:30</code>); <strong>(b)</strong> Elevación complementaria en el día a la Sala Civil Segunda de los 6 Cargos físicos post-<code>fs. 3611</code> (<code>18533324</code> a <code>18563152</code>) y los 5 envíos <code>SIREJ-WEB</code> de primera instancia (<code>18615286</code> a <code>18618094</code>); y <strong>(c)</strong> Oficio a Jefatura Informática del TDJ de Chuquisaca para auditar la retención <code>idactuado: -1101</code> y los archivos en <code>0 Bytes</code> (<code>17980724</code> y <code>18383591</code>).</p>

<div class="titulo-sec">VI. PETITORIO SIMÉTRICO, EXIGENCIA DE AUTO INTERLOCUTORIO MOTIVADO Y CANDADO RECURSIVO</div>
<p>Por todo lo expuesto y probado, en estricta correspondencia con los seis numerales de la Suma, impetramos a Su Autoridad dictar <strong>Auto Interlocutorio expreso, motivado y numerado en el Libro de Tomas de Razón (Arts. 210 y 211 CPC)</strong> disponiendo:</p>
<ol>
  <li><strong>DECLARAR PROBADO EL INCIDENTE AUTÓNOMO DE NULIDAD DE ORDEN PÚBLICO POR EXISTENCIA DE «CUADERNO PROCESAL PARALELO»</strong> (Arts. 105.II, 106.I y 107.III CPC; Art. 17.I Ley N° 025), anulando el decreto posfechado de <code>fs. 3614</code>, la nota unilateral extra-SIREJ de <code>fs. 1432</code> del testimonio y todas las actuaciones labradas al margen del registro oficial del sistema SIREJ.</li>
  <li><strong>ORDENAR POR SECRETARÍA EN EL DÍA</strong> el volcado a la pestaña <code>ACTUADOS</code>, impresión, costura y foliación correlativa de los <strong>diecisiete (17) recursos, incidentes y memoriales ocultados</strong> (Cargos <code>18533324</code> a <code>18563152</code> y envíos <code>SIREJ-WEB</code> con <code>idactuado: -1101</code>), emitiendo pronunciamiento motivado sobre cada uno, en especial sobre el Recurso de Explicación y Complementación <code>Cargo 18547083</code> de 13/11/2026 (Art. 226.III–IV CPC).</li>
  <li><strong>RESTITUIR EL PLENO EJERCICIO DE DEFENSA Y NOTIFICACIÓN</strong> de los sujetos registrados en SIREJ <strong>Lic. Marvin Gilmar Medrano Chamoso (<code>id=2135709</code>)</strong>, <strong>Sra. Yoselin Rosales Balcázar (<code>id=2174648</code>) y sus hijas menores Cloe y Alana</strong> (declarando su plazo del Art. 427.II CPC en estricto cero «0» con intervención obligatoria de la DNA Sucre, Cargo 4301) y <strong>adulta mayor de 80 años Sra. Lucía Vargas Sandoval (<code>id=2062765</code>, Asiento B-2 USD 50.000,00)</strong>.</li>
  <li><strong>DECLARAR LA NULIDAD ABSOLUTA DE OBRADOS POR IMPERSONERÍA SOBREVENIDA DEL PODER REVOCADO N° 365/2020 (20/05/2025, SEPREC QR: <code>9W29XVMAN6</code>)</strong>, excluyendo de inmediato a los ex-apoderados Ricardo Rivero Vaca y Devadip Tito Avendaño Arciénega, y por nulidad de notificaciones durante la reclusión en San Roque (AV Firme N° 131/2026) e inembargabilidad de Vivienda de Interés Social (Operación VIS N° 10025).</li>
  <li><strong>DISPONER LA CERTIFICACIÓN DEL LIBRO DE TOMAS DE RAZÓN</strong>, la remisión complementaria íntegra sin mutilación a la Sala Civil Segunda y el oficio técnico a Jefatura Informática del TDJ de Chuquisaca.</li>
  <li><strong>MANTENER LA PROHIBICIÓN LEGAL ABSOLUTA DE LIBRAR MANDAMIENTO DE DESAPODERAMIENTO Y DE ENTREGAR O DESEMBOLSAR FONDOS DEL REMATE</strong> (Art. 427 Parágrafos II, III y IV CPC). <em>En estricto subsidio eventual</em>, para el negado supuesto de rechazo o providencia evasiva, dejamos interpuesto <strong>RECURSO DE REPOSICIÓN ATEMPORAL BAJO ALTERNATIVA EXPRESA DE APELACIÓN EN EFECTO DEVOLUTIVO INMEDIATO (Arts. 227, 253.II, 254, 260.II y 322 CPC)</strong>.</li>
</ol>

<p><strong>OTROSÍ PRIMERO (DOSSIER DE 20 PRUEBAS CRIPTO-FORENSES SHA-256 Y CÓDIGOS QR).-</strong> Acompañamos e invocamos con plena fe probatoria estatal (Art. 78.I Ley N° 164 y Art. 148.III CPC) el Dossier Forense de 20 Láminas Probatorias (<code>PRUEBA G-01</code> a <code>PRUEBA G-15</code>) detalladas en el catálogo oficial <code>SHA-256</code>.</p>
<p><strong>OTROSÍ SEGUNDO (COMUNICACIÓN RECÍPROCA E INSTITUCIONAL).-</strong> Por transparencia procesal se cursa ejemplar espejo del presente incidente a la <strong>Sala Civil, Comercial y Social Segunda (Reg. Sala fs. 3346–3352)</strong>, <strong>DNA Sucre (Cargo 4301)</strong>, <strong>Defensoría del Pueblo (Caso <code>DP/SSP/19406/2026</code>)</strong>, <strong>Unidad Municipal del Adulto Mayor</strong> y <strong>Juzgados Disciplinarios (<code>NUREJ 10214583</code> y <code>10215137</code>)</strong>.</p>
<p><strong>OTROSÍ TERCERO (DOMICILIO PROCESAL Y TELEMÁTICO OBLIGATORIO).-</strong> Ratificamos domicilio físico en Av. Colón N° 526 y domicilio telemático obligatorio en Casillero SIREJ <strong>RPA N° 5571820JCSG</strong>, <strong>WhatsApp +591 69674560 y +591 76123237</strong>, y <strong>Ciudadanía Digital C.I. N° 1115682</strong> (Arts. 82 y 83 CPC; Ley N° 1080).</p>

{firmas}
</body>
</html>"""


def build_memorial_sala2_html(qr_b64: str, sigs_b64: dict[str, str], plates_b64: dict[str, str]) -> str:
    css = CSS_FORENSE_A4.replace(
        "__CINTILLA__",
        "NUREJ: 10147359 · REG. PREVENCIÓN SALA CIVIL 2ª FS. 3346–3352 | INCIDENTE NULIDAD Y SANEAMIENTO DE OFICIO",
    )
    p_pair1 = make_plate_pair_html(
        "LÁMINA FORENSE ALZADA I — RADICATORIA DE 25/11 CON AUTO AJENO «1133/2026» SIN NUREJ VS. CARGO FÍSICO 18615912 EN SALA 2ª",
        plates_b64["PRUEBA_G14A"],
        "PRUEBA G-14A: Radicatoria de 25/11/2026 (11:21:29) sin JUZGADO ni NUREJ que cita por plantilla un inexistente «Auto N° 1133/2026 de 03/11 fs. 50 vta.».",
        plates_b64["PRUEBA_G10"],
        "PRUEBA G-10: Cargo físico N° 18615912 recibido en Secretaría de Sala Civil 2ª (27/11/2026 14:48:21, AVSL0 F:1 D:11) con 3 firmas autógrafas, ausente en SIREJ.",
    )
    p_pair2 = make_plate_pair_html(
        "LÁMINA FORENSE ALZADA II — REVOCATORIA EXPRESA DEL PODER N° 365/2020 (SEPREC PÁG. 40) VS. OBSTRUCCIÓN DENUNCIADA EL 17/11",
        plates_b64["PRUEBA_G06A"],
        "PRUEBA G-06A: Certificado Específico SEPREC N° 1199780/2026 (QR: 9W29XVMAN6, Pág. 40/50) probando que el Poder 365/2020 fue REVOCADO el 20/05/2025.",
        plates_b64["PRUEBA_G08B"],
        "PRUEBA G-08B: Cargo SIREJ N° 18563152 (17/11/2026 10:05:58) denunciando bloqueo de recaudos en barandilla 24h ANTES de la nota unilateral de fs. 1432.",
    )
    firmas = build_firmas_html(sigs_b64)
    return f"""<!DOCTYPE html>
<html lang="es">
<head><meta charset="UTF-8" /><title>INCIDENTE_NULIDAD_SALA_CIVIL_SEGUNDA_10147359</title><style>{css}</style></head>
<body>
<div class="nurej-box">
  <div class="nurej-main">NUREJ: 10147359 · REGISTRO DE PREVENCIÓN SALA CIVIL SEGUNDA: FS. 3346–3352</div>
  <div class="nurej-sub">Vocal Relatora Sorteada: Dra. Sandra Medrano Bautista (Vocal 1) · Expediente Origen N° 90/2023 (Juzgado 7° Civil · idexpediente=357571) · Autos de Vista Previos N° 324/2026 y N° 579/2026</div>
</div>

<div class="destinatario">SEÑOR PRESIDENTE Y SEÑORES VOCALES DE LA SALA CIVIL, COMERCIAL Y SOCIAL SEGUNDA DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA.—</div>

<div class="qr-banner">
  <div class="qr-cell-img">
    <img src="{qr_b64}" style="width:21mm; height:21mm; border:0.6pt solid #000; background:#fff; padding:1pt;" alt="QR SEPREC" />
  </div>
  <div class="qr-cell-txt">
    <strong>VERIFICACIÓN ÓPTICA EN 3 SEGUNDOS ANTE EL TRIBUNAL DE ALZADA (ART. 78.I LEY N° 164 Y ART. 148.III CPC):</strong>
    El Código QR permite a la Vocal Relatora verificar en línea el <strong>Certificado Específico SEPREC N° 1199780/2026 (Código QR: <code>9W29XVMAN6</code>, 50 páginas)</strong>: <strong>Pág. 40/50</strong> certifica la <strong>Revocatoria Expresa del Poder N° 365/2020 inscrita el 20/05/2025</strong> (inhabilitando de raíz a quienes piden caducidad en el memorial <code>18610753</code>) y <strong>Pág. 49/50</strong> acredita los <strong>722 días sin actualización comercial en Libro 21</strong>.
  </div>
</div>

<div class="suma-box"><span class="suma-title">SUMA SIMÉTRICA EN SEGUNDA INSTANCIA:</span>
<strong>1)</strong> PROMUEVE EN ALZADA INCIDENTE DE NULIDAD DE OBRADOS Y SOLICITA SANEAMIENTO PROCESAL DE OFICIO (ART. 17.I LEY N° 025; ARTS. 105.II, 106.I Y 107.III LEY N° 439; SCP 0450/2012) POR EXISTENCIA PROBADA DE «CUADERNO PROCESAL PARALELO» EN DOCE (12) DIVERGENCIAS OBJETIVAS ENTRE «SIREJ» (<code>IDEXPEDIENTE=357571</code>) Y EL TESTIMONIO MUTILADO;
<strong>2)</strong> EXIGE PASE INMEDIATO A DESPACHO DE LA VOCAL RELATORA DE LOS CINCO (5) ENVÍOS «SIREJ-WEB» RECEPCIONADOS EN ESTA PROPIA SALA (<code>18608457, 18608463, 18608472, 18608522 Y 18615281</code> RETENIDOS CON <code>IDACTUADO: -1101</code>) MÁS EL CARGO FÍSICO <code>18615912</code> DE 27/11/2026, CONMINATORIA EN EL DÍA AL JUZGADO 7° CIVIL (ARTS. 263.I Y 281.II CPC) POR LOS 11 ESCRITOS MUTILADOS RESTANTES Y SANEAMIENTO DE LA RADICATORIA DE 25/11/2026 (QUE CITA POR PLANTILLA UN INEXISTENTE «AUTO N° 1133/2026 DE 03/11 FS. 50 VTA.» SIN JUZGADO NI NUREJ) Y DE LAS CÉDULAS <code>233–239</code>;
<strong>3)</strong> CONTESTA Y DEMUELE EN CUATRO (4) BLINDAJES JURÍDICOS LA PRETENDIDA «CADUCIDAD DEL ART. 259.2 CPC» SOLICITADA EN EL MEMORIAL <code>18610753</code> (SUSPENSIÓN LEGAL AUTOMÁTICA POR EXPLICACIÓN Y COMPLEMENTACIÓN CARGO <code>18547083</code> DE 13/11/2026 BAJO EL ART. 226.IV CPC, PAGO 100% Y OBSTRUCCIÓN DENUNCIADA EN CARGOS <code>18557439 Y 18563152</code>, FALTA ABSOLUTA DE PERSONERÍA POR REVOCATORIA DEL PODER N° 365/2020 E IMPRORROGABILIDAD DE LA NULIDAD DE OFICIO);
<strong>4)</strong> PIDE TUTELA CONSTITUCIONAL REFORZADA DE LOS SUJETOS REGISTRADOS EN «SIREJ» Y EXCLUIDOS DE LAS CÉDULAS DE SALA: YOSELIN ROSALES BALCÁZAR (<code>ID=2174648</code>) Y NIÑAS CLOE (16) Y ALANA (5) (ART. 427.II CPC EN CERO «0» Y DNA CARGO 4301), ADULTA MAYOR DE 80 AÑOS SRA. LUCÍA VARGAS SANDOVAL (<code>ID=2062765</code>, ASIENTO B-2 USD 50.000,00, ART. 427.III–IV CPC) Y LIC. MARVIN MEDRANO (<code>ID=2135709</code>);
<strong>5)</strong> SOLICITA NULIDAD DE OBRADOS HASTA LA SENTENCIA INICIAL N° 121/2023 (FS. 48–50) O EN SUBSIDIO DESDE EL 20/05/2025 POR REVOCATORIA EXPRESA DE MANDATO, RECLUSIÓN EN SAN ROQUE (AV FIRME N° 131/2026), VIVIENDA DE INTERÉS SOCIAL INEMBARGABLE (VIS N° 10025 AL 4,00%) Y OFICIO CONMINATORIO AL SEPREC;
<strong>6)</strong> IMPETRA MEDIDA CAUTELAR DE ABSTENCIÓN DE DESAPODERAMIENTO Y BLOQUEO DE FONDOS EN ALZADA (ART. 427.II–IV CPC).— OTROSÍES CON DOSSIER DE 20 PRUEBAS SHA-256.</div>

<p><strong>1. DR. IGNACIO PASTOR TAPIA VARGAS</strong> (<strong>C.I. N° 1115682 CH.</strong>), actuando por derecho propio como coejecutado apelante y en asistencia familiar tutelar (Art. 46 CPC; Arts. 67–71 CPE; Leyes N° 369 y N° 223) de mi señora madre; <strong>2. SRA. LUCÍA VARGAS SANDOVAL</strong> (adulta mayor de <strong>80 años de edad</strong> con discapacidad certificada, inscrita en SIREJ con <code>id=2062765</code> y <strong>Tercera Acreedora Hipotecaria Preferente inscrita en el Asiento B-2 por USD 50.000,00 sobre la Matrícula N° 1.01.1.99.0023182</strong>, Art. 427.III–IV CPC); <strong>3. YOSELIN ROSALES BALCÁZAR</strong> (<strong>C.I. N° 6329000 SC.</strong>, inscrita en SIREJ como <strong>TERCERO bajo <code>id=2174648</code></strong> desde el 13/10/2026, poseedora continua desde el 05/08/2026 y madre tutelar de las menores <strong>CLOE ARANDIA ROSALES [16 años]</strong> y <strong>ALANA GIL ROSALES [5 años]</strong>, Art. 60 CPE, Art. 188 Ley N° 548 y Cargo DNA N° 4301); y <strong>4. LIC. MARVIN GILMAR MEDRANO CHAMOSO</strong> (<strong>C.I. N° 12740296</strong>, inscrito en SIREJ como <strong>TERCERO bajo <code>id=2135709</code></strong> y Apoderado con QR <code>F37moRvsfJC2 / GX5X12Y891</code>); patrocinados por el <strong>DR. JULIO CÉSAR SAAVEDRA GONZALES (RPA N° 5571820JCSG)</strong>, dentro de la alzada radicada bajo <strong>NUREJ 10147359 (Reg. Prevención Sala fs. 3346–3352)</strong>, ante Vuestras Probidades con el mayor respeto institucional exponemos, probamos y pedimos:</p>

<div class="titulo-sec">I. CONTROL JURISDICCIONAL DE OFICIO (ART. 17.I LEY N° 025 Y ART. 106.I CPC): LAS DOCE (12) DIVERGENCIAS PROBATORIAS DEL «CUADERNO PROCESAL PARALELO»</div>
<p>Antes de que la señora Vocal Relatora Dra. Sandra Medrano Bautista emita la resolución anunciada en el decreto de <code>27 de noviembre de 2026</code>, ponemos bajo fiscalización directa del Tribunal de Alzada (Art. 17.I Ley N° 025, Arts. 105.II y 106.I CPC y <strong>SCP 0450/2012</strong>) las <strong>doce (12) divergencias objetivas</strong> verificadas entre el servidor oficial <code>ojsirejch.oj.gob.bo:8012</code> (<code>idexpediente=357571</code>) y el testimonio mutilado elevado el 24/11/2026:</p>
{TABLA_12_DIVERGENCIAS_HTML}

<div class="titulo-sec">II. SECUESTRO EN SECRETARÍA DE SALA DE CINCO (5) ENVÍOS «SIREJ-WEB» (IDACTUADO: -1101) Y DEL CARGO FÍSICO 18615912, MUTILACIÓN DE 11 ESCRITOS EN ORIGEN Y PLANTILLA AJENA EN LA RADICATORIA («AUTO N° 1133/2026»)</div>
<p><strong>2.1. Ocultamiento informático previo al sorteo y al decreto de 27/11/2026:</strong> Como consta en la base de datos de esta propia Sala (<code>idunidad=18168009</code>), el <strong>26/11/2026 entre hrs. 12:39:31 y 12:47:18</strong> quedaron oficialmente <code>recepcionado: true</code> nuestros cuatro envíos <strong><code>18608457, 18608463, 18608472 y 18608522</code></strong> (Queja Art. 281.II CPC, tres Tomos del Dossier Espejo y Oposición de la Adulta Mayor Sra. Lucía Vargas), sumándose el <strong>27/11/2026 a hrs. 13:35:33</strong> el envío <strong><code>18615281</code></strong> (Apersonamiento de Yoselin Rosales y sus dos hijas menores) y a hrs. <strong>14:48:21</strong> el <strong>Cargo físico de ventanilla N° <code>18615912</code> (<code>AVSL0 F:1 D:11</code>)</strong> con nuestras firmas autógrafas. Pese a haber ingresado <strong>más de tres horas y media ANTES</strong> que el escrito del Banco (<code>18610753</code> de 26/11 16:10:54), Secretaría mantuvo nuestros 5 envíos retenidos en <code>DOCUMENTOS EXTERNOS</code> con <code>idactuado: -1101</code> y pasó a despacho únicamente el memorial contrario, vulnerando la igualdad de las partes (Art. 119.I CPE; <strong>SCP 0318/2019-S2 y SCP 0114/2025-S2</strong>).</p>
<p><strong>2.2. Error sustancial de plantilla en la Radicatoria de 25/11/2026 y exclusión de terceros en cédulas:</strong> El decreto de Radicatoria de <code>25-11-2026 11:21:29</code> (<code>idseg=18601922</code>) y el decreto de <code>27-11-2026 12:48:02</code> (<code>idseg=18614988</code>) fueron emitidos con <strong><code>JUZGADO: [en blanco]</code> y <code>NUREJ: [en blanco]</code></strong>, y la Radicatoria dispone textualmente radicar un recurso de apelación <em>«de fs. 52-53 vta... contra el Auto N° 1133/2026, de 03 de noviembre, de fs. 50 vta del testimonio»</em>, datos ajenos a la presente causa donde se apela el <strong>Auto Simple N° 1126/26 fechado 10/11/2026 (<code>fs. 3608–3611</code>)</strong> en un testimonio de más de 1.432 fojas; además, en las cédulas <code>10147359-233 a 239</code> (con salto de la cédula <code>236</code>) se omitió notificar a los terceros registrados en SIREJ <strong>Marvin Medrano</strong> y <strong>Yoselin Rosales</strong>, vicios que deben ser saneados de inmediato antes de emitir Auto de Vista (Art. 226.I y Art. 106.I CPC).</p>
{TABLA_17_CARGOS_HTML}
{p_pair1}

<div class="titulo-sec">III. DEMOLICIÓN INTEGRAL EN CUATRO (4) BLINDAJES DE LA PRETENDIDA «CADUCIDAD DEL ART. 259.2 CPC» INVOCADA EN EL MEMORIAL 18610753</div>
<p>Los señores Vocales advertirán de inmediato que la solicitud de caducidad formulada en el memorial <code>18610753</code> sobre la base de la nota unilateral puesta en <code>fs. 1432</code> del testimonio carece de todo asidero legal y fáctico por cuatro razones perentorias:</p>
<ol>
  <li><strong>Primer Blindaje — Suspensión Legal Automática del Plazo por el Recurso de Explicación, Complementación y Enmienda de 13/11/2026 (Art. 226 Parágrafo IV CPC):</strong> Notificado el Auto de concesión el miércoles 11/11/2026, dentro de término hábil el <strong>viernes 13 de noviembre de 2026 ingresó bajo <code>Cargo SIREJ N° 18547083</code></strong> nuestro Recurso de Explicación, Complementación y Enmienda (Art. 226.III CPC) observando el recorte de fojas y anticipando recaudos. Por mandato expreso del <strong>Artículo 226 Parágrafo IV de la Ley N° 439</strong>, dicha solicitud <strong>suspendió de pleno derecho el curso de todos los plazos procesales</strong>, los cuales jamás pudieron vencer el viernes 13/11 por cuanto la Jueza 7ª Civil ocultó dicho cargo y hasta hoy omitió resolverlo.</li>
  <li><strong>Segundo Blindaje — Provisión Total de Recaudos (16/11) y Denuncia Preconstituida de Obstrucción Material en Barandilla (17/11) Previa a la Nota Apócrifa de Fs. 1432 (18/11):</strong> El lunes <code>16/11/2026 (Cargo 18557439)</code> se consolidó el 100% de recaudos y el martes <code>17/11/2026 a hrs. 10:05:58 (Cargo 18563152)</code> —<strong>veinticuatro horas ANTES de la nota de <code>fs. 1432</code> de 18/11 17:31</strong>— denunciamos formalmente que Secretaría retenía el expediente en más de 1.500 hojas sueltas negándose a liquidar y recibir recaudos a apoderados con QR. Conforme al principio general <em>nemo auditur propriam turpitudinem allegans</em> y a la garantía de doble instancia (Art. 180.II CPE), la obstrucción material del propio juzgado jamás genera caducidad contra el recurrente, menos mediante una nota inexistente en el servidor SIREJ.</li>
  <li><strong>Tercer Blindaje — Falta Absoluta de Personería y Legitimación de los Firmantes del Memorial 18610753 (Poder N° 365/2020 Expresamente Revocado el 20/05/2025):</strong> El escrito <code>18610753</code> está suscrito por <code>Ricardo Rivero Vaca</code> y <code>Devadip Tito Avendaño Arciénega</code> invocando representación de Banco Ganadero S.A.; empero, la <strong>Página 40 de 50 del Certificado Específico SEPREC N° 1199780/2026 (<code>QR: 9W29XVMAN6</code>)</strong> acredita con fe pública registral que su <strong>Poder Especial N° 365/2020 fue EXPRESAMENTE REVOCADO mediante Escritura Pública N° 334/2025 inscrita el 20 de mayo de 2025</strong> (Libros 13, Regs. 382837–382838), sin que jamás hubiesen apersonado en este proceso los poderes posteriores <code>1135/2024</code> ni <code>29/2026</code> (Arts. 42.I y 44.I.1 CPC; Art. 827 num. 1 CC). Quien carece de mandato vigente no puede pedir caducidad ni acto procesal válido alguno.</li>
  <li><strong>Cuarto Blindaje — Deber Irrenunciable de Saneamiento de Oficio del Tribunal de Alzada (Art. 17.I Ley N° 025 y Art. 106.I CPC):</strong> Aun al margen de cualquier cómputo formal, la nulidad por falta de capacidad comercial, extinción de mandato, posfechamiento de resoluciones e indefensión de niñas menores y de una adulta mayor de 80 años es de <strong>orden público e revisión obligatoria de oficio</strong> por el Tribunal Superior.</li>
</ol>
{p_pair2}

<div class="titulo-sec">IV. TUTELA REFORZADA EN ALZADA DE LAS NIÑAS CLOE (16) Y ALANA (5), YOSELIN ROSALES (ART. 427.II CPC) Y ADULTA MAYOR SRA. LUCÍA VARGAS SANDOVAL (ASIENTO B-2 USD 50.000 · ART. 427.III–IV CPC)</div>
<p>Reiteramos ante la Sala que <strong>Yoselin Rosales Balcázar (<code>id=2174648</code> en SIREJ)</strong> habita pacíficamente el inmueble junto a sus hijas menores <strong>Cloe y Alana</strong> desde el <strong>05 de agosto de 2026</strong> sin haber recibido <strong>jamás notificación personal o por cédula <em>in situ</em> (Art. 427.II CPC, plazo en cero «0»)</strong>, contando con tutela abierta de la <strong>DNA Sucre (Cargo N° 4301, Art. 60 CPE y Art. 188 Ley 548)</strong> y de la <strong>Defensoría del Pueblo (<code>DP/SSP/19406/2026</code>)</strong>. Igualmente, respecto a la adulta mayor de 80 años con discapacidad <strong>Sra. Lucía Vargas Sandoval (<code>id=2062765</code>)</strong>, el propio <code>Auto</code> de <code>24/06/2026 (20:16:51, Pág. 3/3)</code> confesó que jamás resolvió el fondo de su tercería hipotecaria preferente del <strong>Asiento B-2 por USD 50.000,00</strong> (reconocida a <code>fs. 3610 vlta.</code>), por lo que el <strong>Artículo 427 Parágrafos III y IV del CPC</strong> prohíbe imperativamente cualquier desapoderamiento o entrega de fondos al Banco.</p>

<div class="titulo-sec">V. NULIDAD HASTA LA SENTENCIA INICIAL N° 121/2023 (O DESDE EL 20/05/2025), RECLUSIÓN EN SAN ROQUE (AV 131/2026), VIVIENDA DE INTERÉS SOCIAL (VIS 10025), CIC ASFI Y OFICIO AL SEPREC</div>
<p>Corresponde que esta Sala disponga el saneamiento radical: <strong>(a)</strong> hasta la <strong>Sentencia Inicial N° 121/2023 de 20/07/2023 (<code>fs. 48–50</code>)</strong> por haberse promovido la ejecución con la Matrícula SEPREC <code>1028421024</code> vencida el 31/05/2023 (42 días de inhabilitación comercial, Arts. 25.1, 28 y 31 C.Com. y <strong>722 días sin renovación en Libro 21</strong>, Pág. 49 del Cert. QR <code>9W29XVMAN6</code>, solicitando en caso de duda <strong>Oficio Conminatorio directo de esta Sala a Dirección Nacional del SEPREC</strong> para que certifique la primacía de los asientos registrales de Págs. 40 y 49 sobre cualquier nota administrativa simple); o <strong>(b)</strong> cuando menos desde el <strong>20 de mayo de 2025</strong> dejando sin valor legal la subasta de <code>13/04/2026</code> y actuaciones ulteriores tramitadas con el revocado <code>Poder N° 365/2020</code>, con notificaciones en Secretaría durante la reclusión en el penal de San Roque (<code>12/02</code> al <code>05/03/2026</code>, anulada por <strong>AV Firme N° 131/2026</strong>), sobre un inmueble inembargable de <strong>Vivienda de Interés Social (Operación VIS N° 10025 al 4,00%, Art. 2.II Ley N° 1670 y Art. 82.II Ley N° 393, avalúo firme USD 320.332,44)</strong> cuyo saldo en el <strong>Reporte Histórico CIC ASFI N° 1476065720</strong> al 30/09/2026 sigue reportado intacto en <code>Bs. 450.223,53</code> pese a la adjudicación de <code>Bs. 994.028,31</code> (investigado en <strong>CUD <code>101102012600430</code></strong>).</p>

<div class="titulo-sec">VI. PETITORIO SIMÉTRICO ANTE LA SALA CIVIL, COMERCIAL Y SOCIAL SEGUNDA</div>
<p>Por tanto, en estricta simetría con los seis puntos de la Suma, pedimos respetuosamente a Vuestras Probidades:</p>
<ol>
  <li><strong>ADMITIR Y DECLARAR PROBADO EN SEGUNDA INSTANCIA EL INCIDENTE DE NULIDAD Y SANEAMIENTO PROCESAL DE OFICIO</strong> (Art. 17.I Ley N° 025; Arts. 105.II y 106.I CPC) ante las doce (12) divergencias probadas del «Cuaderno Procesal Paralelo».</li>
  <li><strong>ORDENAR POR SECRETARÍA DE SALA ANTES DE EMITIR RESOLUCIÓN DE FONDO:</strong> (a) la inmediata incorporación a <code>ACTUADOS</code> y entrega a la Vocal Relatora de los <strong>cinco (5) envíos electrónicos <code>SIREJ-WEB</code> (<code>18608457, 18608463, 18608472, 18608522 y 18615281</code>)</strong> y del <strong>Cargo físico <code>18615912</code></strong>; (b) la <strong>enmienda de oficio (Art. 226.I CPC)</strong> de la Radicatoria de 25/11/2026 y Decreto de 27/11/2026 consignando el Juzgado, el <code>NUREJ 10147359</code> y el <code>Auto Simple N° 1126/26</code> real con notificación legal a todos los sujetos inscritos en SIREJ incluidos <strong>Marvin Medrano</strong> y <strong>Yoselin Rosales</strong>; y (c) <strong>conminar en el día al Juzgado 7° Civil (Arts. 263.I y 281.II CPC)</strong> a elevar sin mutilación los 11 cargos y memoriales retenidos.</li>
  <li><strong>RECHAZAR <em>IN LIMINE</em> POR IMPROCEDENTE Y POR FALTA DE PERSONERÍA LA SOLICITUD DE CADUCIDAD DEL MEMORIAL <code>18610753</code></strong>, reconociendo la suspensión legal operada el 13/11/2026 por el <code>Cargo SIREJ N° 18547083</code> (Art. 226.IV CPC) y la extinción del mandato N° 365/2020 desde el 20/05/2025.</li>
  <li><strong>OTORGAR TUTELA CONSTITUCIONAL PREFERENTE</strong> a las menores <strong>Cloe (16) y Alana (5)</strong> y su madre <strong>Yoselin Rosales Balcázar</strong> (declarando nulo el decreto de <code>fs. 3614</code> y en cero «0» el plazo del Art. 427.II CPC), a la adulta mayor de 80 años <strong>Sra. Lucía Vargas Sandoval</strong> (Asiento B-2 USD 50.000,00, Art. 427.III–IV CPC) y al tercero registrado <strong>Lic. Marvin Medrano</strong>.</li>
  <li><strong>EMITIR AUTO DE VISTA ANULATORIO DE SANEAMIENTO</strong> anulando obrados hasta la Sentencia Inicial N° 121/2023 (<code>fs. 48–50</code>) por incapacidad comercial registral de origen o, subsidiariamente, desde el <strong>20 de mayo de 2025</strong> dejando sin efecto la subasta nula de 13/04/2026 por revocatoria expresa del Poder N° 365/2020 (<code>QR: 9W29XVMAN6</code>), notificaciones durante reclusión en San Roque (AV 131/2026) e inembargabilidad VIS N° 10025, librando en su caso Oficio Conminatorio a Dirección Nacional del SEPREC.</li>
  <li><strong>DISPONER PRECAUTORIAMENTE LA PROHIBICIÓN ABSOLUTA DE INNOVAR, DESAPODERAR O DESEMBOLSAR FONDOS DEL REMATE</strong> mientras se sustancian la presente alzada y las oposiciones de terceros preferentes (Art. 427.II–IV CPC).</li>
</ol>

<p><strong>OTROSÍ PRIMERO (PRUEBA DOCUMENTAL CON CÓDIGO QR Y DOSSIER DE 20 LÁMINAS SHA-256).-</strong> Adjuntamos el Dossier Forense de 20 Pruebas verificadas por <code>SHA-256</code> y validación QR en 3 segundos (Art. 78.I Ley N° 164 y Art. 148.III CPC), ratificando íntegramente los Tomos I, II y III (<code>18608457, 18608463 y 18608472</code>) y apersonamientos <code>18608522 y 18615281</code>.</p>
<p><strong>OTROSÍ SEGUNDO (COMUNICACIÓN CON COPIA ESPEJO).-</strong> Se cursa ejemplar espejo al Juzgado 7° Público Civil y Comercial, DNA Sucre (Cargo 4301), Defensoría del Pueblo (<code>DP/SSP/19406/2026</code>), Unidad del Adulto Mayor y Magistratura (<code>NUREJ 10214583 / 10215137</code>).</p>
<p><strong>OTROSÍ TERCERO (DOMICILIO PROCESAL Y TELEMÁTICO).-</strong> Señalamos Av. Colón N° 526 y domicilio telemático obligatorio en Casillero SIREJ <strong>RPA N° 5571820JCSG</strong>, <strong>WhatsApp +591 69674560 y +591 76123237</strong>, y <strong>Ciudadanía Digital C.I. N° 1115682</strong>.</p>

{firmas}
</body>
</html>"""


def build_dossier_html(pruebas_slice: list[dict], tomo_label: str, qr_b64: str) -> str:
    css = CSS_FORENSE_A4.replace(
        "__CINTILLA__",
        f"NUREJ: 10147359 · DOSSIER FORENSE DE PRUEBAS SHA-256 ({tomo_label}) — JUZGADO 7° CIVIL Y SALA CIVIL 2ª",
    )
    cards_html = []
    for p in pruebas_iter(pruebas_slice):
        b64_g = b64_img(Path(p["lamina_gris_a4"]), "image/jpeg")
        cards_html.append(f"""
        <div style="border:1pt solid #000; margin:0 0 11pt 0; page-break-inside:avoid; background:#fff;">
          <div style="background:#e4e4e4; border-bottom:0.8pt solid #000; padding:4.5pt 7pt; font-size:9.8pt; font-weight:bold;">
            [{p['orden']:02d}/20] {p['codigo']} — {p['titulo']}
          </div>
          <div style="padding:4pt 7pt; font-size:8.6pt; background:#f7f7f7; border-bottom:0.5pt solid #666; font-family:'Courier New', monospace; word-break:break-all;">
            SHA-256: {p['sha256']} | Pág. renderizada: {p['pagina_renderizada']} | Bytes origen: {p['bytes_original']:,}
          </div>
          <div style="text-align:center; padding:6pt; background:#ffffff;">
            <img src="{b64_g}" style="max-width:142mm; max-height:152mm; width:auto; height:auto; border:0.5pt solid #444;" alt="{p['codigo']}" />
          </div>
          <div style="padding:5pt 8pt; font-size:9.6pt; border-top:0.5pt solid #666; background:#f9f9f9; text-align:justify;">
            <strong>Hecho Probado y Pertinencia Forense:</strong> {p['pertinencia']}
          </div>
        </div>
        """)
    return f"""<!DOCTYPE html>
<html lang="es">
<head><meta charset="UTF-8" /><title>DOSSIER_PRUEBAS_10147359_{tomo_label}</title><style>{css}</style></head>
<body>
<div class="nurej-box">
  <div class="nurej-main">DOSSIER CRIPTO-FORENSE DE PRUEBAS REALES SHA-256 — {tomo_label}</div>
  <div class="nurej-sub">NUREJ: 10147359 (Exp. N° 90/2023 · idexpediente=357571) · Juzgado 7° Público Civil y Comercial y Sala Civil, Comercial y Social Segunda (Reg. fs. 3346–3352)</div>
</div>
<div class="qr-banner">
  <div class="qr-cell-img"><img src="{qr_b64}" style="width:19mm; height:19mm; border:0.6pt solid #000; padding:1pt;" alt="QR" /></div>
  <div class="qr-cell-txt">
    <strong>CADENA DE CUSTODIA INFORMÁTICA Y REGISTRAL (ART. 78.I LEY N° 164 Y ART. 148.III LEY N° 439):</strong>
    Cada lámina facsimilar reproduce fielmente en escala de grises de alto contraste los archivos originales extraídos en modo solo lectura del servidor <code>ojsirejch.oj.gob.bo:8012</code>, Certificados Estatales SEPREC (<code>QR: 9W29XVMAN6</code>), Cargos SIREJ con código de barras y fotografías forenses de Secretaría, sellados con suma de verificación <code>SHA-256</code>.
  </div>
</div>
{''.join(cards_html)}
</body>
</html>"""


def pruebas_iter(lst: list[dict]) -> list[dict]:
    return lst


def build_docx_memorial(
    out_docx: Path,
    destinatario: str,
    cintilla: str,
    suma_items: list[str],
    secciones: list[tuple[str, list[str]]],
    petitorio_items: list[str],
    sigs_paths: dict[str, Path],
    divergencias_rows: list[tuple[str, str, str]],
    cargos_rows: list[tuple[str, str, str, str, str]],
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
        r_h = hdr.add_run(cintilla)
        r_h.font.name = "Times New Roman"
        r_h.font.size = DocxPt(8.8)

    style_n = doc.styles["Normal"]
    style_n.font.name = "Times New Roman"
    style_n.font.size = DocxPt(12.0)

    p_top = doc.add_paragraph()
    p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rn = p_top.add_run("NUREJ: 10147359 — EXPEDIENTE N° 90/2023 (IDEXPEDIENTE SIREJ: 357571 · REG. SALA FS. 3346–3352)")
    rn.bold = True
    rn.font.size = DocxPt(13.0)

    p_dest = doc.add_paragraph()
    rd = p_dest.add_run(destinatario)
    rd.bold = True
    rd.font.size = DocxPt(12.5)

    p_suma = doc.add_paragraph()
    p_suma.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    rs0 = p_suma.add_run("SUMA SIMÉTRICA: ")
    rs0.bold = True
    for idx, it in enumerate(suma_items, 1):
        rb = p_suma.add_run(f"{idx}) ")
        rb.bold = True
        p_suma.add_run(it + (" " if idx < len(suma_items) else ""))

    p_comp = doc.add_paragraph()
    p_comp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_comp.add_run(
        "1. DR. IGNACIO PASTOR TAPIA VARGAS (C.I. N° 1115682 CH.), por sí y en asistencia familiar tutelar (Art. 46 CPC; Arts. 67–71 CPE) de mi señora madre; "
        "2. SRA. LUCÍA VARGAS SANDOVAL (adulta mayor de 80 años con discapacidad certificada, id=2062765 en SIREJ y Tercera Acreedora Hipotecaria Preferente Asiento B-2 por USD 50.000,00 sobre Matrícula 1.01.1.99.0023182, Art. 427.III–IV CPC); "
        "3. YOSELIN ROSALES BALCÁZAR (C.I. N° 6329000 SC., Tercera inscrita en SIREJ bajo id=2174648 desde el 13/10/2026 y madre tutelar de las niñas CLOE ARANDIA ROSALES [16 años] y ALANA GIL ROSALES [5 años], Ley N° 548 y Cargo DNA 4301); y "
        "4. LIC. MARVIN GILMAR MEDRANO CHAMOSO (C.I. N° 12740296, Tercero inscrito en SIREJ bajo id=2135709 y Apoderado con QR F37moRvsfJC2 / GX5X12Y891); "
        "bajo el patrocinio del DR. JULIO CÉSAR SAAVEDRA GONZALES (RPA N° 5571820JCSG), ante Vuestras Autoridades con respeto exponemos, probamos y pedimos:"
    )

    for idx_s, (tit, paras) in enumerate(secciones, 1):
        ph = doc.add_paragraph()
        rh = ph.add_run(tit)
        rh.bold = True
        rh.font.size = DocxPt(12.2)
        for pr in paras:
            pp = doc.add_paragraph(pr)
            pp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        if idx_s == 1:
            t1 = doc.add_table(rows=1, cols=3)
            t1.alignment = WD_TABLE_ALIGNMENT.CENTER
            t1.style = "Table Grid"
            hdr_c = t1.rows[0].cells
            hdr_c[0].text = "Divergencia"
            hdr_c[1].text = "Dato Oficial en SIREJ (idexpediente=357571)"
            hdr_c[2].text = "Realidad en Cuaderno Físico / Testimonio"
            for d_cod, d_sir, d_fis in divergencias_rows:
                row_c = t1.add_row().cells
                row_c[0].text = d_cod
                row_c[1].text = d_sir
                row_c[2].text = d_fis
                for c in row_c:
                    for p in c.paragraphs:
                        for r in p.runs:
                            r.font.size = DocxPt(9.2)
        elif idx_s == 2:
            t2 = doc.add_table(rows=1, cols=5)
            t2.alignment = WD_TABLE_ALIGNMENT.CENTER
            t2.style = "Table Grid"
            hc = t2.rows[0].cells
            for j, htxt in enumerate(["Cargo", "Fecha/Hora", "Destino", "Contenido Procesal", "Estado SIREJ"]):
                hc[j].text = htxt
            for r5 in cargos_rows:
                rc = t2.add_row().cells
                for j, val in enumerate(r5):
                    rc[j].text = val
                    for p in rc[j].paragraphs:
                        for r in p.runs:
                            r.font.size = DocxPt(9.0)

    p_pet_h = doc.add_paragraph()
    rph = p_pet_h.add_run("VI. PETITORIO SIMÉTRICO.-")
    rph.bold = True
    for idx_p, pit in enumerate(petitorio_items, 1):
        pp = doc.add_paragraph()
        pp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        rp0 = pp.add_run(f"{idx_p}.- ")
        rp0.bold = True
        pp.add_run(pit)

    p_ot = doc.add_paragraph()
    p_ot.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_ot.add_run(
        "OTROSÍES.- 1° Se adjunta Dossier Cripto-Forense de 20 Pruebas SHA-256 y Certificados QR verificables en 3 segundos (Art. 78.I Ley 164 y Art. 148.III CPC: SEPREC QR 9W29XVMAN6, GX5X12Y891 y SINPLU F37moRvsfJC2). "
        "2° Se cursa copia espejo recíproca a Sala Civil 2ª / Juzgado 7° Civil, DNA Sucre (Cargo 4301), Defensoría del Pueblo (DP/SSP/19406/2026), Adulto Mayor y Magistratura (NUREJ 10214583 / 10215137). "
        "3° Domicilio procesal en Av. Colón N° 526 y telemático en Casillero SIREJ RPA N° 5571820JCSG, WhatsApp +591 69674560 / +591 76123237 y Ciudadanía Digital C.I. 1115682. Será Estricta Justicia. Sucre, 01 de diciembre de 2026."
    )

    t_sig = doc.add_table(rows=2, cols=3)
    t_sig.alignment = WD_TABLE_ALIGNMENT.CENTER
    entries_r1 = [
        ("tapia", "DR. IGNACIO P. TAPIA VARGAS\nC.I. 1115682 CH. · Por sí y Art. 46 CPC"),
        ("lucia", "SRA. LUCÍA VARGAS SANDOVAL\nAdulta Mayor 80 años · Asiento B-2 ($us. 50.000)"),
        ("yoselin", "YOSELIN ROSALES BALCÁZAR\nC.I. 6329000 SC. · Madre Tutelar (Cloe y Alana)"),
    ]
    for col_i, (sk, lbl) in enumerate(entries_r1):
        cell = t_sig.rows[0].cells[col_i]
        p_im = cell.paragraphs[0]
        p_im.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_im.add_run().add_picture(str(sigs_paths[sk]), width=DocxCm(3.6))
        p_lb = cell.add_paragraph(lbl)
        p_lb.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for r in p_lb.runs:
            r.font.size = DocxPt(8.5)
            r.bold = True

    entries_r2 = [
        (0, "marvin", "LIC. MARVIN G. MEDRANO CHAMOSO\nC.I. 12740296 · Tercero SIREJ (id=2135709)"),
        (2, "abogado", "DR. JULIO CÉSAR SAAVEDRA G.\nABOGADO PATROCINANTE · RPA 5571820JCSG"),
    ]
    for col_i, sk, lbl in entries_r2:
        cell = t_sig.rows[1].cells[col_i]
        p_im = cell.paragraphs[0]
        p_im.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_im.add_run().add_picture(str(sigs_paths[sk]), width=DocxCm(3.8))
        p_lb = cell.add_paragraph(lbl)
        p_lb.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for r in p_lb.runs:
            r.font.size = DocxPt(8.5)
            r.bold = True

    doc.save(str(out_docx))
    return out_docx


def main() -> None:
    cat = json.loads((VAULT / "catalogo_20_pruebas_sha256_10147359.json").read_text(encoding="utf-8"))
    pruebas = cat["pruebas"]

    # 1. Limpieza por componentes conexos de las 5 firmas (cero motas)
    raw_sigs = {
        "tapia": BASE / "00_ANEXOS_QR/firmas_escaneadas/clean_tapia_firma_huella.png",
        "lucia": BASE / "00_ANEXOS_QR/firmas_escaneadas/clean_lucia_vargas_firma.png",
        "yoselin": BASE / "00_ANEXOS_QR/firmas_escaneadas/clean_yoselin_rosales_firma.png",
        "marvin": BASE / "00_FIRMAS_GRAFICAS/firma_marvin_limpia.png",
        "abogado": BASE / "02_FIRMADOS_LISTOS/MEMORIALES_I_Y_II_28_NOV_2026/_tmp_sigs/sig_abog_crisp.png",
    }
    sigs_paths = {}
    sigs_b64 = {}
    for k, sp in raw_sigs.items():
        dst = SIGS_DIR / f"sig_{k}_spotless.png"
        clean_signature_cc(sp, dst, min_cc_pixels=(135 if k in ["marvin", "lucia"] else 45))
        sigs_paths[k] = dst
        sigs_b64[k] = b64_img(dst, "image/png")

    # 2. QR oficial de verificación SEPREC 9W29XVMAN6 + Metadatos NUREJ 10147359
    qr_path = VAULT / "qr_verificacion_seprec_9W29XVMAN6_10147359.png"
    make_qr_png(
        "SEPREC CERT.1199780/2026 QR:9W29XVMAN6 | PODER 365/2020 REVOCADO 20/05/2025 P.40 | 722 DIAS SIN MATRICULA P.49 | NUREJ 10147359 IDEXP:357571",
        qr_path,
    )
    qr_b64 = b64_img(qr_path, "image/png")

    plates_b64 = {p["codigo"]: b64_img(Path(p["lamina_gris_a4"]), "image/jpeg") for p in pruebas}

    # 3. Generar HTMLs y PDFs A4 de ambos Incidentes (Juzgado 7° Civil y Sala Civil Segunda)
    html_j7 = HTML_DIR / "incidente_nulidad_juzgado7_10147359.html"
    html_s2 = HTML_DIR / "incidente_nulidad_sala_civil2_10147359.html"
    html_j7.write_text(build_memorial_juzgado7_html(qr_b64, sigs_b64, plates_b64), encoding="utf-8")
    html_s2.write_text(build_memorial_sala2_html(qr_b64, sigs_b64, plates_b64), encoding="utf-8")

    pdf_j7_sirej = OUT_SIREJ / "01_JUZGADO_7_CIVIL__NUREJ_10147359__BANCO_GANADERO_INCIDENTE_NULIDAD_CUADERNO_PARALELO_OCULTAMIENTO_17_RECURSOS_Y_ACTORES_FIRMADO_QR_A4.pdf"
    pdf_s2_sirej = OUT_SIREJ / "01_SALA_CIVIL_2DA__NUREJ_10147359__BANCO_GANADERO_INCIDENTE_ESPEJO_NULIDAD_CUADERNO_PARALELO_Y_SANEAMIENTO_ALZADA_FIRMADO_QR_A4.pdf"

    info_j7 = chrome_html_to_pdf(html_j7, pdf_j7_sirej)
    info_s2 = chrome_html_to_pdf(html_s2, pdf_s2_sirej)

    # Copiar a Carpeta Roja con nombre claro del destinatario en mayúsculas
    roja_j7 = RED_DIR / "ENVIAR_AL_JUZGADO_7_CIVIL_SUCRE__NUREJ_10147359__BANCO_GANADERO_INCIDENTE_NULIDAD_CUADERNO_PARALELO_OCULTAMIENTO_17_RECURSOS_Y_ACTORES_MARVIN_YOSELIN_LUCIA_FIRMADO_QR_01DIC2026_A4.pdf"
    roja_s2 = RED_DIR / "ENVIAR_A_LA_SALA_CIVIL_SEGUNDA_SUCRE__NUREJ_10147359__BANCO_GANADERO_INCIDENTE_ESPEJO_NULIDAD_CUADERNO_PARALELO_OCULTAMIENTO_17_RECURSOS_Y_ACTORES_MARVIN_YOSELIN_LUCIA_FIRMADO_QR_01DIC2026_A4.pdf"
    shutil.copy2(pdf_j7_sirej, roja_j7)
    shutil.copy2(pdf_s2_sirej, roja_s2)

    # 4. Generar Dossier de 20 Pruebas SHA-256 (Unificado para Carpeta Roja + 2 Tomos <2 MB para SIREJ-WEB)
    html_dos_all = HTML_DIR / "dossier_20_pruebas_unificado_10147359.html"
    html_dos_t1 = HTML_DIR / "dossier_20_pruebas_tomo1_10147359.html"
    html_dos_t2 = HTML_DIR / "dossier_20_pruebas_tomo2_10147359.html"

    html_dos_all.write_text(build_dossier_html(pruebas, "EDICIÓN ÍNTEGRA UNIFICADA — 20 PRUEBAS", qr_b64), encoding="utf-8")
    html_dos_t1.write_text(build_dossier_html(pruebas[:10], "TOMO I DE II — PRUEBAS 01 A 10", qr_b64), encoding="utf-8")
    html_dos_t2.write_text(build_dossier_html(pruebas[10:], "TOMO II DE II — PRUEBAS 11 A 20", qr_b64), encoding="utf-8")

    pdf_dos_roja = RED_DIR / "ENVIAR_AL_JUZGADO_7_CIVIL_Y_SALA_CIVIL_2DA_SUCRE__NUREJ_10147359__BANCO_GANADERO_DOSSIER_FORENSE_20_PRUEBAS_SIREJ_VS_CUADERNO_PARALELO_01DIC2026_A4.pdf"
    pdf_t1 = OUT_SIREJ / "02_NUREJ_10147359__DOSSIER_20_PRUEBAS_SHA256_TOMO_I_DE_II_SUJETOS_SEPREC_QR_Y_AGUJERO_NEGRO_A4.pdf"
    pdf_t2 = OUT_SIREJ / "03_NUREJ_10147359__DOSSIER_20_PRUEBAS_SHA256_TOMO_II_DE_II_CARGOS_POSFECHADOS_Y_ALZADA_A4.pdf"

    info_dos_all = chrome_html_to_pdf(html_dos_all, pdf_dos_roja)
    shutil.copy2(pdf_dos_roja, VAULT / pdf_dos_roja.name)
    info_t1 = chrome_html_to_pdf(html_dos_t1, pdf_t1)
    info_t2 = chrome_html_to_pdf(html_dos_t2, pdf_t2)

    # 5. Generar versiones editables Word (.docx)
    div_rows = [
        ("DIV-01 Marvin Medrano", "TERCERO inscrito en Lista Partes (id=2135709)", "Adultera a 'Marvin Climar' (Auto 24/06 19:46), rechaza fs. 796-797, bloquea barandilla y 0 cédulas"),
        ("DIV-02 Yoselin y niñas Cloe/Alana", "TERCERO inscrita el 13/10/2026 18:18 por KEJQ0 (id=2174648)", "Decreto 22/10 niega parte; 0 notif. Art. 427.II desde 05/08; fs. 3614 ordena 'rasgos fisonómicos' sin DNA"),
        ("DIV-03 Adulta Mayor Lucía Vargas", "Inscrita id=2062765; cargos 18608522 y 18615289 en idactuado:-1101", "Tablero fs. 1801-1804 + finge ejecutoria USD 50.000 contra confesión propia de Auto 24/06 20:16 p.3"),
        ("DIV-04 Ex-apoderados Banco", "Rivero y Avendaño activos; 18610753 pasa directo a ACTUADOS", "Poder 365/2020 REVOCADO el 20/05/2025 (SEPREC Pág. 40 QR 9W29XVMAN6) + 722 días sin matrícula (Pág. 49)"),
        ("DIV-05 Agujero Negro 13 días", "0 memoriales ni providencias entre 11/11 y 24/11/2026", "Suprime los 6 Cargos con código de barras (18533324, 18547083, 18557391, 18557439, 18563137 y 18563152)"),
        ("DIV-06 Secuestro SIREJ-WEB", "10 envíos recepcionado:true bloqueados con idactuado: -1101", "Cargo físico 18615912 (27/11 14:48) ausente en SIREJ vs. pase exprés en 25s del escrito del Banco 18610753"),
        ("DIV-07 Archivos en 0 Bytes", "Memoriales defensa 17980724 y 18383591 en 0 Bytes", "100% de memoriales del Banco legibles e íntegros"),
        ("DIV-08 Auto 1126/26 posfechado", "Creado viernes 06/11/2026 16:28:18 (idseg=18522743)", "Posfechado a '10 de noviembre de 2026' (fs. 3608-3611) con sello de devolución con HORA EN BLANCO"),
        ("DIV-09 Decreto fs. 3614 posfechado", "Creado lunes 09/11/2026 18:31:00 (idseg=18530288)", "Fechado 10/11, Toma de Razón en raya ('—') sin auxiliar y hora manuscrita falsa '18:30' (devolución 17:48:48)"),
        ("DIV-10 Hojas sueltas y nota fs.1432", "0 informes ni notas en SIREJ el 18/11/2026", ">1.500 hojas sueltas retenidas >144h + nota apócrifa fs. 1432 ignorando suspensión Art. 226.IV (Cargo 18547083)"),
        ("DIV-11 Radicatoria con Auto ajeno", "PDFs idseg=18601922/18614988 + salto cédula 236 + 10 WEBSI -999", "JUZGADO y NUREJ en blanco + cita inexistente 'Auto N° 1133/2026 de 03/11 fs. 50 vta.' y 'apelación fs. 52-53v'"),
        ("DIV-12 Prisión San Roque + VIS", "Cédulas en Secretaría 53-55 el 02/03/2026", "Recluido en San Roque (12/02-05/03, AV 131/2026) + VIS 10025 inembargable (4%) + CIC ASFI Bs. 450.223,53 intacto"),
    ]
    c_rows = [
        ("18533324", "10/11/2026 11:43", "Juzgado 7° Civil", "Incidente Impersonería + SEPREC 50h QR 9W29XVMAN6", "Omitido ACTUADOS"),
        ("18547083", "13/11/2026 (48h)", "Juzgado 7° Civil", "Explicación y Complementación Art. 226.IV CPC + recaudos", "Omitido ACTUADOS"),
        ("18557391", "16/11/2026 10:50", "Juzgado 7° Civil", "Reposición Atemporal + Nulidad fs. 3614 + 17 anexos", "Omitido ACTUADOS"),
        ("18557439", "16/11/2026 10:55", "Juzgado 7° Civil", "Reposición c/ Apelación Auto 1126/26 + 100% recaudos", "Omitido ACTUADOS"),
        ("18563137", "17/11/2026 10:04", "Juzgado 7° Civil", "Conciliación Intraprocesal Virtual Arts. 234.V/235.III", "Omitido ACTUADOS"),
        ("18563152", "17/11/2026 10:05", "Juzgado 7° Civil", "Incidente Vías de Hecho y bloqueo recaudos/QR", "Omitido ACTUADOS"),
        ("18608457..522", "26/11/2026 12:39-47", "Sala Civil 2ª", "Queja + Tomos I-III Espejo + Oposición Lucía Vargas", "idactuado: -1101"),
        ("18615281", "27/11/2026 13:35", "Sala Civil 2ª", "Apersonamiento Yoselin Rosales y niñas Cloe/Alana", "idactuado: -1101"),
        ("18615286..298", "27/11/2026 13:35-37", "Juzgado 7° Civil", "Espejo Radicatoria + Lucía Vargas (02G) + Yoselin (02H)", "idactuado: -1101"),
        ("18615912", "27/11/2026 14:48", "Sala Civil 2ª", "Ratificación física autógrafa (AVSL0 F:1 D:11)", "No cargado a SIREJ"),
        ("18618093..094", "29/11/2026 09:43-45", "Juzgado 7° Civil", "Incidente Nulidad Impersonería + SEPREC 50 págs.", "idactuado: -1101"),
    ]

    docx_j7 = build_docx_memorial(
        DOCX_DIR / "01_INCIDENTE_NULIDAD_CUADERNO_PARALELO_JUZGADO_7_CIVIL_NUREJ_10147359.docx",
        "SEÑORA JUEZA PÚBLICO CIVIL Y COMERCIAL N° 7 DE LA CAPITAL — SUCRE.—",
        "NUREJ: 10147359 (EXP. 90/2023) | INCIDENTE NULIDAD CUADERNO PARALELO — JUZGADO 7° CIVIL",
        [
            "PROMUEVE INCIDENTE AUTÓNOMO DE NULIDAD ABSOLUTA POR EXISTENCIA PROBADA DE CUADERNO PROCESAL PARALELO EN 12 DIVERGENCIAS OBJETIVAS;",
            "DENUNCIA OCULTAMIENTO DE 17 RECURSOS Y MEMORIALES INTERPUESTOS;",
            "IMPUGNA EXCLUSIÓN DE MARVIN MEDRANO (ID=2135709), YOSELIN ROSALES (ID=2174648) Y NIÑAS CLOE/ALANA (ART. 427.II CPC EN CERO) Y ADULTA MAYOR SRA. LUCÍA VARGAS (80 AÑOS, ASIENTO B-2 USD 50.000);",
            "INVOCA NULIDAD POR REVOCATORIA DEL PODER 365/2020 (20/05/2025, QR 9W29XVMAN6), PRISIÓN EN SAN ROQUE (AV 131/2026) Y VIVIENDA VIS 10025;",
            "SOLICITA CERTIFICACIÓN DE TOMA DE RAZÓN, ELEVACIÓN ÍNTEGRA A SALA 2ª Y OFICIO INFORMÁTICO;",
            "EXIGE AUTO INTERLOCUTORIO MOTIVADO Y FORMULA EN SUBSIDIO REPOSICIÓN CON APELACIÓN Y PROHIBICIÓN DE DESAPODERAMIENTO/PAGO.",
        ],
        [
            ("I. LAS DOCE (12) DIVERGENCIAS OBJETIVAS ENTRE SIREJ (IDEXPEDIENTE=357571) Y EL CUADERNO FÍSICO", [
                "La auditoría del servidor ojsirejch.oj.gob.bo:8012 frente al cuaderno físico demuestra doce divergencias insubsanables (Arts. 105.II, 106.I y 107.III CPC; Art. 17.I Ley 025; SCP 0450/2012):"
            ]),
            ("II. OCULTAMIENTO DE DIECISIETE (17) RECURSOS, INCIDENTES Y MEMORIALES INTERPUESTOS", [
                "Constan silenciados fuera de ACTUADOS seis cargos físicos (18533324 a 18563152), diez envíos SIREJ-WEB retenidos con idactuado: -1101 (18608457 a 18618094) y el cargo físico 18615912, además de memoriales en 0 Bytes (SCP 0318/2019-S2 y 0114/2025-S2):"
            ]),
            ("III. EXCLUSIÓN CONTRADICTORIA DE MARVIN MEDRANO, YOSELIN ROSALES (NIÑAS CLOE Y ALANA) Y SRA. LUCÍA VARGAS", [
                "Pese a figurar inscritos en Lista Partes de SIREJ (ids 2135709, 2174648 y 2062765), en papel se desconoce a Marvin Medrano y a Yoselin Rosales (sin notificación personal Art. 427.II CPC desde el 05/08/2026 y perseguida por rasgos fisonómicos en fs. 3614 sin DNA Cargo 4301) y se vulnera el Asiento B-2 de USD 50.000 de la adulta mayor Sra. Lucía Vargas (Art. 427.III–IV CPC)."
            ]),
            ("IV. NULIDAD POR REVOCATORIA DEL PODER 365/2020 (20/05/2025), PRISIÓN EN SAN ROQUE (AV 131/2026), VIS 10025 Y CIC ASFI", [
                "El Certificado Específico SEPREC N° 1199780/2026 (QR: 9W29XVMAN6) certifica en Pág. 40 la revocatoria expresa del Poder N° 365/2020 inscrita el 20/05/2025 y en Pág. 49 los 722 días sin matrícula vigente, sumándose las notificaciones en Secretaría durante la detención en San Roque (AV 131/2026) y la inembargabilidad de la Operación VIS N° 10025 al 4,00%."
            ]),
            ("V. DILIGENCIAS DE COMPROBACIÓN EN TOMA DE RAZÓN Y JEFATURA INFORMÁTICA", [
                "Exigimos certificación literal del Libro de Tomas de Razón sobre el Auto 1126/26 (06/11 vs 10/11, hora en blanco) y decreto fs. 3614 (09/11 vs 10/11 hrs. 18:30), elevación íntegra a Sala Civil 2ª y oficio a Jefatura Informática del TDJ."
            ]),
        ],
        [
            "Declarar PROBADO el Incidente de Nulidad por Cuaderno Procesal Paralelo anulando el decreto posfechado de fs. 3614 y la nota extra-SIREJ de fs. 1432.",
            "Ordenar el volcado inmediato a ACTUADOS, costura, foliación y resolución de los 17 recursos y memoriales ocultados (incluido Cargo 18547083 Art. 226.IV CPC).",
            "Restituir la intervención y notificación legal de Marvin Medrano, Yoselin Rosales (plazo Art. 427.II CPC en cero '0' con DNA 4301) y Sra. Lucía Vargas (Asiento B-2).",
            "Declarar la nulidad de obrados por revocatoria expresa del Poder N° 365/2020 desde el 20/05/2025, notificaciones durante reclusión en San Roque e inembargabilidad VIS 10025.",
            "Expedir certificación del Libro de Tomas de Razón, elevar complemento íntegro a Sala Civil 2ª y oficiar a Jefatura Informática.",
            "Mantener la prohibición de desapoderamiento y de pago de fondos (Art. 427.II–IV CPC), teniendo en subsidio interpuesta Reposición Atemporal con Apelación Alternativa.",
        ],
        sigs_paths,
        div_rows,
        c_rows,
    )

    docx_s2 = build_docx_memorial(
        DOCX_DIR / "02_INCIDENTE_ESPEJO_NULIDAD_Y_SANEAMIENTO_SALA_CIVIL_SEGUNDA_NUREJ_10147359.docx",
        "SEÑOR PRESIDENTE Y SEÑORES VOCALES DE LA SALA CIVIL, COMERCIAL Y SOCIAL SEGUNDA DEL TDJ DE CHUQUISACA.—",
        "NUREJ: 10147359 · REG. SALA CIVIL 2ª FS. 3346–3352 | INCIDENTE NULIDAD Y SANEAMIENTO DE OFICIO",
        [
            "PROMUEVE EN ALZADA INCIDENTE DE NULIDAD Y SOLICITA SANEAMIENTO DE OFICIO (ART. 17.I LEY 025 Y ART. 106.I CPC) POR CUADERNO PROCESAL PARALELO EN 12 DIVERGENCIAS;",
            "EXIGE PASE A LA VOCAL RELATORA DE LOS 5 ENVÍOS SIREJ-WEB RETENIDOS EN SALA (IDACTUADO: -1101) + CARGO FÍSICO 18615912, CONMINATORIA ART. 281.II CPC AL JUZGADO 7° Y ENMIENDA DE LA RADICATORIA DE 25/11 (QUE CITA AUTO INEXISTENTE 1133/2026 SIN NUREJ);",
            "DEMUELE EN 4 BLINDAJES LA CADUCIDAD DEL MEMORIAL 18610753 (SUSPENSIÓN ART. 226.IV CPC CARGO 18547083 DE 13/11, OBSTRUCCIÓN CARGO 18563152 Y PODER 365/2020 REVOCADO EL 20/05/2025);",
            "PIDE TUTELA REFORZADA DE YOSELIN ROSALES Y NIÑAS CLOE/ALANA (ART. 427.II CPC), ADULTA MAYOR SRA. LUCÍA VARGAS (80 AÑOS, ASIENTO B-2 USD 50.000) Y MARVIN MEDRANO;",
            "SOLICITA AUTO DE VISTA ANULATORIO HASTA SENTENCIA INICIAL 121/2023 O DESDE EL 20/05/2025 Y OFICIO AL SEPREC;",
            "IMPETRA PROHIBICIÓN DE INNOVAR, DESAPODERAR O DESEMBOLSAR FONDOS EN ALZADA (ART. 427.II–IV CPC).",
        ],
        [
            ("I. CONTROL DE OFICIO EN ALZADA (ART. 17.I LEY 025): LAS DOCE (12) DIVERGENCIAS DEL CUADERNO PARALELO", [
                "Antes de emitir la resolución anunciada el 27/11/2026, sometemos a control de oficio (Art. 17.I Ley 025 y Art. 106.I CPC) las doce divergencias probadas entre el servidor SIREJ (idexpediente=357571) y el testimonio mutilado:"
            ]),
            ("II. SECUESTRO DE 5 ENVÍOS SIREJ-WEB EN SALA (IDACTUADO: -1101) + CARGO 18615912 Y PLANTILLA AJENA EN RADICATORIA (AUTO 1133/2026)", [
                "Pese a que nuestros envíos 18608457, 18608463, 18608472 y 18608522 ingresaron el 26/11 (12:39-12:47) —3,5 horas antes que el memorial 18610753 del Banco—, más 18615281 y Cargo físico 18615912 del 27/11, siguen retenidos fuera de ACTUADOS; asimismo la Radicatoria de 25/11 carece de JUZGADO y NUREJ e invoca un inexistente 'Auto N° 1133/2026 de 03/11 fs. 50 vta.' excluyendo en cédulas 233-239 a Marvin Medrano y Yoselin Rosales:"
            ]),
            ("III. DEMOLICIÓN EN CUATRO BLINDAJES DE LA PRETENDIDA CADUCIDAD DEL ART. 259.2 CPC (MEMORIAL 18610753)", [
                "(1) El Cargo 18547083 de viernes 13/11/2026 (Explicación y Complementación) suspendió legalmente todos los plazos conforme al Art. 226.IV CPC y anticipó recaudos; (2) El 16/11 (Cargo 18557439) se cubrió el 100% y el 17/11 (Cargo 18563152) se denunció bloqueo en barandilla 24h antes de la nota extra-SIREJ de fs. 1432; (3) Rivero Vaca y Avendaño carecen de mandato por revocatoria expresa del Poder 365/2020 el 20/05/2025 (SEPREC Pág. 40 QR 9W29XVMAN6); (4) La nulidad de orden público opera de oficio (Art. 17.I Ley 025)."
            ]),
            ("IV. TUTELA DE LAS NIÑAS CLOE Y ALANA, YOSELIN ROSALES (ART. 427.II CPC) Y ADULTA MAYOR SRA. LUCÍA VARGAS (ASIENTO B-2)", [
                "Rige plazo cero '0' para Yoselin Rosales y sus hijas (residentes desde 05/08/2026 con tutela DNA 4301) y prohibición absoluta de desapoderamiento y pago de fondos sin cancelar antes los USD 50.000 del Asiento B-2 de la adulta mayor de 80 años Sra. Lucía Vargas (Art. 427.III–IV CPC)."
            ]),
            ("V. NULIDAD HASTA SENTENCIA INICIAL 121/2023 O DESDE EL 20/05/2025, PRISIÓN EN SAN ROQUE, VIS 10025 Y OFICIO AL SEPREC", [
                "Corresponde anular hasta la Sentencia Inicial N° 121/2023 (matrícula vencida 42 días y 722 días sin renovación en Libro 21) o desde el 20/05/2025 dejando nula la subasta de 13/04/2026 por mandato revocado, notificaciones en Secretaría durante prisión en San Roque (AV 131/2026), Vivienda de Interés Social VIS 10025 (4%) y saldo CIC ASFI 1476065720 intacto en Bs. 450.223,53."
            ]),
        ],
        [
            "Admitir y declarar probado en segunda instancia el Incidente de Nulidad y Saneamiento de Oficio (Art. 17.I Ley 025 y Art. 106.I CPC).",
            "Ordenar antes de resolver el pase a despacho de los 5 envíos SIREJ-WEB (18608457 a 18615281) y Cargo 18615912, enmendar la Radicatoria de 25/11 y Decreto de 27/11 con notificación a Marvin Medrano y Yoselin Rosales, y conminar al Juzgado 7° (Art. 281.II CPC) a elevar los 11 cargos mutilados.",
            "Rechazar in limine la caducidad pedida en el memorial 18610753 por suspensión legal del Art. 226.IV CPC (Cargo 18547083) y extinción del Poder 365/2020.",
            "Otorgar tutela preferente a las menores Cloe y Alana con su madre Yoselin Rosales (Art. 427.II CPC), Sra. Lucía Vargas Sandoval (80 años, Asiento B-2) y Lic. Marvin Medrano.",
            "Emitir Auto de Vista anulatorio hasta la Sentencia Inicial N° 121/2023 o desde el 20/05/2025 dejando sin efecto el remate nulo de 13/04/2026, librando en su caso Oficio Conminatorio al SEPREC.",
            "Mantener prohibición absoluta de desapoderamiento y bloqueo de fondos en alzada (Art. 427.II–IV CPC).",
        ],
        sigs_paths,
        div_rows,
        c_rows,
    )

    # 6. Guardar copias correctamente rotuladas de los 5 comprobantes de 10147359 mal rotulados en Carpeta Roja
    for bad_name, good_name in [
        ("ENVIAR_AL_JUZGADO_4_TRABAJO__NUREJ_10110331__COMPROBANTE_SIREJ_18618093_A4.pdf", "COMPROBANTE_CORREGIDO_JUZGADO_7_CIVIL__NUREJ_10147359__TICKET_SIREJ_18618093_29NOV2026_A4.pdf"),
        ("ENVIAR_AL_JUZGADO_4_TRABAJO__NUREJ_10110331__COMPROBANTE_SIREJ_18618094_A4.pdf", "COMPROBANTE_CORREGIDO_JUZGADO_7_CIVIL__NUREJ_10147359__TICKET_SIREJ_18618094_29NOV2026_A4.pdf"),
        ("ENVIAR_AL_JUZGADO_4_TRABAJO__NUREJ_10110331__COMPROBANTE_SIREJ_18615286_A4.pdf", "EJEMPLAR_CORREGIDO_JUZGADO_7_CIVIL__NUREJ_10147359__MEMORIAL_02F_SIREJ_18615286_27NOV2026_A4.pdf"),
        ("ENVIAR_AL_JUZGADO_4_TRABAJO__NUREJ_10110331__COMPROBANTE_SIREJ_18615289_A4.pdf", "EJEMPLAR_CORREGIDO_JUZGADO_7_CIVIL__NUREJ_10147359__MEMORIAL_02G_LUCIA_VARGAS_SIREJ_18615289_27NOV2026_A4.pdf"),
        ("ENVIAR_AL_JUZGADO_4_TRABAJO__NUREJ_10110331__COMPROBANTE_SIREJ_18615298_A4.pdf", "EJEMPLAR_CORREGIDO_JUZGADO_7_CIVIL__NUREJ_10147359__MEMORIAL_02H_YOSELIN_SIREJ_18615298_27NOV2026_A4.pdf"),
    ]:
        src_bad = RED_DIR / bad_name
        if src_bad.exists():
            shutil.copy2(src_bad, COMP_CORR / good_name)

    manifiesto_out = {
        "nurej": "10147359",
        "fecha_compilacion": "2026-12-01",
        "cero_envios_automaticos": True,
        "juzgado_7_civil_18266007": {
            "incidente_firmado_a4": info_j7,
            "copia_carpeta_roja": str(roja_j7),
            "word_editable": str(docx_j7),
        },
        "sala_civil_segunda_18168009": {
            "incidente_espejo_firmado_a4": info_s2,
            "copia_carpeta_roja": str(roja_s2),
            "word_editable": str(docx_s2),
        },
        "dossier_20_pruebas_sha256": {
            "unificado_carpeta_roja": info_dos_all,
            "tomo_1_sirej_web": info_t1,
            "tomo_2_sirej_web": info_t2,
        },
    }
    man_path = OUT_SIREJ / "manifiesto_firmados_ganadero_10147359.json"
    man_path.write_text(json.dumps(manifiesto_out, indent=2, ensure_ascii=False), encoding="utf-8")
    (VAULT / "manifiesto_firmados_ganadero_10147359.json").write_text(json.dumps(manifiesto_out, indent=2, ensure_ascii=False), encoding="utf-8")
    print(json.dumps(manifiesto_out, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
