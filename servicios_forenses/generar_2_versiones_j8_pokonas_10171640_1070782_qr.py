#!/usr/bin/env python3
"""
Generador Oficial de las 2 Versiones Gemelas/Espejo para Juzgado 8° Civil de Sucre (Casa Pokonas):
  - VERSIÓN 1: NUREJ 10171640 (Franklin Pascual Rojas Castellón † y Otra c/ Ignacio Pastor Tapia Vargas)
  - VERSIÓN 2: NUREJ 1070782 (Juan Félix Conde Angulo † c/ Walter Julio Pacheco Zárate y Otra)
Incluye:
  * Firmas nítidas spotless (Dr. Ignacio Pastor Tapia Vargas + Dr. Julio César Saavedra Gonzales RPA 5571820JCSG)
  * Micrositios móviles QR en vivo: https://apple-technology.com/10171640.html y https://apple-technology.com/1070782.html
  * Audios AVA oficiales integrados + Pruebas PDF con SHA-256 + Láminas de evidencia en escala de grises
  * PDF A4 Firmado (< 2 MB para SIREJ-WEB), PDF A4 Firma Autógrafa (Carpeta Roja) y DOCX editables
"""
from __future__ import annotations

import base64
import hashlib
import html
import io
import json
import os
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
RED_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
OUT_ENVIO = BASE / "02_FIRMADOS_LISTOS" / "ENVIO_POKONAS_J8_10171640_Y_1070782_02DIC2026"
OUT_POKONAS = BASE / "10_FRANKLIN_ROJAS_POKONAS" / "02_SALIDAS_OFICIO_Y_DOCX"
SIG_DIR = BASE / "16_DOSSIER_NULIDAD_CUADERNO_PARALELO_SARAH_LOAYZA_10169733_01DIC2026" / "04_FIRMAS_NITIDAS_SOCIETARIAS"
AUDIOS_SRC = BASE / "reportes_auditoria" / "AUDIOS_AVA_POR_NUREJ"
SIREJ_10171640 = Path("/Users/kuchimac/Desktop/Sirej Descargas/10171640")
ANEXO_CIVIL_QR = BASE / "12_PROYECTO_MEMORIAL_UNIFICADO_PRIMACIA_SIREJ_PEDRO_Y_SARAH" / "04_PRUEBAS_VINCULADAS_A_CODIGO_QR_VERIFICABLES_3_SEG" / "QR_OFICIAL__anexo_civil_qr.pdf"
CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"

for d in (OUT_ENVIO, OUT_POKONAS, RED_DIR, AT_DIR / "assets" / "audios", AT_DIR / "assets" / "docs_pokonas"):
    d.mkdir(parents=True, exist_ok=True)

URL_10171640 = "https://apple-technology.com/10171640.html"
URL_1070782 = "https://apple-technology.com/1070782.html"
URL_FOLIO = "https://apple-technology.com/?folio=AT-MX-SOP-2026-1126"
URL_HUB = "https://apple-technology.com/doble-cuaderno.html"
URL_SINPLU = "https://sinplu.dirnoplu.gob.bo/"
URL_SEPREC = "https://tramites.seprec.gob.bo/"
URL_SIREJ = "https://sirej.organojudicial.gob.bo/"

def sha256_file(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()

def img_uri(p: Path, mime: str = "image/png") -> str:
    return f"data:{mime};base64," + base64.b64encode(p.read_bytes()).decode("ascii")

def qr_uri(url: str, box_size: int = 4) -> str:
    qr = qrcode.QRCode(version=None, error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=box_size, border=2)
    qr.add_data(url)
    qr.make(fit=True)
    buf = io.BytesIO()
    qr.make_image(fill_color="black", back_color="white").convert("RGB").save(buf, format="PNG")
    return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode("ascii")

def save_qr_png(url: str, path: Path) -> Path:
    qr = qrcode.QRCode(version=None, error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=7, border=2)
    qr.add_data(url)
    qr.make(fit=True)
    qr.make_image(fill_color="black", back_color="white").convert("RGB").save(path, format="PNG")
    return path

def pdf_page_to_gray_jpeg_uri(pdf_path: Path, page_num: int, dpi: int = 120, quality: int = 62, max_w: int = 1100) -> str:
    with tempfile.TemporaryDirectory() as td:
        pref = Path(td) / "pg"
        subprocess.run(
            ["pdftoppm", "-png", "-r", str(dpi), "-f", str(page_num), "-l", str(page_num), str(pdf_path), str(pref)],
            check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL
        )
        pngs = sorted(Path(td).glob("pg-*.png"))
        im = Image.open(pngs[0]).convert("L")
        if im.width > max_w:
            ratio = max_w / float(im.width)
            im = im.resize((max_w, int(im.height * ratio)), Image.Resampling.LANCZOS)
        buf = io.BytesIO()
        im.save(buf, format="JPEG", quality=quality, optimize=True)
        return "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode("ascii")

# 1. Cargar firmas nítidas spotless
SIG_TAPIA_P = SIG_DIR / "sig_tapia_spotless.png"
SIG_ABOG_P = SIG_DIR / "sig_abogado_spotless.png"
SIG_TAPIA = img_uri(SIG_TAPIA_P)
SIG_ABOG = img_uri(SIG_ABOG_P)

# 2. Copiar audios AVA oficiales y pruebas PDF a apple-technology.com/assets/
AUDIO_10171640 = "audio_10171640_rojas_pokonas.mp3"
AUDIO_1070782 = "audio_1070782_conde_pokonas.mp3"
for src_n, dst_n in [
    ("39_NUREJ_10171640_Rojas_Pokonas_J8.mp3", AUDIO_10171640),
    ("23_NUREJ_1070782_Conde_Pokonas_J8.mp3", AUDIO_1070782),
]:
    sp = AUDIOS_SRC / src_n
    if sp.exists():
        shutil.copy2(sp.resolve(), AT_DIR / "assets" / "audios" / dst_n)
        print(f"  ✓ Audio copiado: {dst_n}")

P_DECRETO_CRUZADO = SIREJ_10171640 / "01_20261126_160815_ACTUADO_18610729_DECRETO_-.pdf"
P_AUTO_1086 = SIREJ_10171640 / "03_20261116_120341_ACTUADO_18558155_AUTO_-.pdf"
P_CREDENCIAL_QR = ANEXO_CIVIL_QR

DOCS_WEB = {
    "decreto_cruzado_18610729.pdf": P_DECRETO_CRUZADO,
    "auto_interlocutorio_1086_fs771_772.pdf": P_AUTO_1086,
    "credencial_rpa_y_certificados_qr.pdf": P_CREDENCIAL_QR,
}
SHA_DOCS = {}
for web_name, src_p in DOCS_WEB.items():
    dst_p = AT_DIR / "assets" / "docs_pokonas" / web_name
    shutil.copy2(src_p.resolve(), dst_p)
    SHA_DOCS[web_name] = sha256_file(dst_p)
    print(f"  ✓ Prueba web copiada: {web_name} ({SHA_DOCS[web_name][:16]}...)")

# 3. Renderizar láminas visuales nítidas en escala de grises (livianas para mantener PDF < 2 MB)
LAMINA_DEC_CRUZADO = pdf_page_to_gray_jpeg_uri(P_DECRETO_CRUZADO, 1, dpi=115, quality=58, max_w=950)
LAMINA_AUTO_1086_P1 = pdf_page_to_gray_jpeg_uri(P_AUTO_1086, 1, dpi=115, quality=58, max_w=950)
LAMINA_AUTO_1086_P2 = pdf_page_to_gray_jpeg_uri(P_AUTO_1086, 2, dpi=115, quality=58, max_w=950)
LAMINA_RPA_P1 = pdf_page_to_gray_jpeg_uri(P_CREDENCIAL_QR, 1, dpi=110, quality=58, max_w=900)

CUADRO_COMPARATIVO_HTML = """
<table>
  <thead>
    <tr>
      <th style="width:22%;">Eje Técnico Civil</th>
      <th style="width:39%;">Criterio aplicado en NUREJ 1070782<br/>(Caso Conde · Misma Casa Pokonas)</th>
      <th style="width:39%;">Criterio opuesto en NUREJ 10171640<br/>(Caso Franklin Rojas · Misma Casa Pokonas)</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <td><strong>Inmueble y Propietario</strong></td>
      <td>Vivienda N° 14 Tipo B, Urbanización Pokonas, <strong>Matrícula DD.RR. N° 1.01.1.99.0003004</strong>. Titular: <strong>Dr. Ignacio Pastor Tapia Vargas</strong> (Adjudicatario A-5 y dueño 100% A-10).</td>
      <td><strong>EXACTAMENTE EL MISMO INMUEBLE</strong> (<strong>Matrícula DD.RR. N° 1.01.1.99.0003004</strong>) y <strong>EXACTAMENTE EL MISMO PROPIETARIO</strong> (Dr. Ignacio Pastor Tapia Vargas). Solo difiere el NUREJ.</td>
    </tr>
    <tr>
      <td><strong>Régimen <em>Pro-Indiviso</em> del Asiento A-5 (1/3)</strong></td>
      <td>El <strong>AI N° 1069/2026 (fs. 669–670)</strong> certifica que A-5 es solo <strong>1/3 pro-indiviso</strong> y niega el desalojo/entrega declarando que los otros 2/3 no se consolidan allí.</td>
      <td>Para embargar (<strong>Asiento B-25</strong>) y ejecutar el Testimonio N° 894/2023 (que solo invocó A-5), <strong>se desconoce el pro-indiviso</strong>, se afecta el <strong>100% ($us. 405.000)</strong> y se silencia la <em>plus petitio</em>.</td>
    </tr>
    <tr>
      <td><strong>Parte Fallecida, Traslado y Oficios SEGIP / SERECÍ</strong></td>
      <td>En proceso <strong>concluido</strong> (AI 1086 Cons. 3 y AI 1089 Cons. 4) y sin certificado de defunción, se corre traslado a ejecutante fallecido y se ordenan oficios al <strong>SEGIP y SERECÍ</strong> (fs. 656 vta.) frente al dueño adjudicatario.</td>
      <td>En proceso <strong>activo</strong> y con <strong>Certificado de Defunción oficial a fs. 139</strong>, se omiten los oficios al <strong>SERECÍ/SEGIP</strong> y el Auto de Sucesión Procesal de orden público (<strong>Art. 31 CPC</strong>).</td>
    </tr>
  </tbody>
</table>
"""

# 4. Definir las DOS VERSIONES COMPLETAS (10171640 y 1070782)
PRUEBAS_10171640 = [
    ("P-01", "Decreto SIREJ Cruzado ID Seg. 18610729 (26/11/2026 16:08:15)", "Sistema SIREJ oficial del NUREJ 10171640 (usuario PGF01)", "Demuestra que al cargar el decreto del 10171640 en SIREJ el propio Juzgado subió el texto de 24/11/2026 del NUREJ 1070782, probando objetivamente la vinculación material del mismo bien.", f"SHA-256 {SHA_DOCS['decreto_cruzado_18610729.pdf'][:14]}… · Lámina 1"),
    ("P-02", "Decreto Físico de 26/11/2026 (fs. 780 vta.) y Memorial de fs. 775–780", "Cargo SIREJ N° 18597343 (24/11/2026) y Cumplimiento 27/11/2026", "Acredita la aclaración previa cumplida categóricamente, la oposición de las matrices SINPLU y la reiteración formal del Incidente de Plus Petitio sin respuesta.", "Cuaderno físico 4° Cuerpo + SIREJ"),
    ("P-03", "Auto Interlocutorio N° 1086 de 13/11/2026 (fs. 771–772 · ID 18558155)", "Juzgado 8° Civil — Dr. Freddy Panozo Galarza", "Acredita en su Cons. 1 (dos veces) que este proceso ejecuta «medidas precautorias dispuestas contra bienes del deudor» (habilitando reducción por exceso/plus petitio) y en Cons. 3 que 1070782 es «proceso concluido».", f"SHA-256 {SHA_DOCS['auto_interlocutorio_1086_fs771_772.pdf'][:14]}… · Lámina 2"),
    ("P-04", "Auto Interlocutorio N° 1069/2026 de 26/10/2026 (fs. 669–670 del NUREJ 1070782)", "Prueba Documental Pública Trasladada (Art. 150 CPC · Art. 1289 CC)", "Certifica con fe pública judicial que el Asiento A-5 (Testimonio Judicial N° 182/2023) solo comprendía 1/3 (33,33%) en lo pro-indiviso y que los otros 2/3 no guardan relación con dicho asiento.", "Fe pública del mismo Despacho"),
    ("P-05", "Escritura Pública N° 227/2023 (Asiento A-6) y Poder N° 372/2023", "Matrices Notariales Estatales SINPLU / DIRNOPLU (Art. 78.I Ley 164)", "Acreditan la adquisición libre y alodial del segundo tercio (33,33%) el 14/04/2023 (inscrito 03/05/2023), jamás invocado ni gravado en la Cláusula Quinta del Testimonio N° 894/2023.", "QR SINPLU: myEPDJN6hsWs / FyPew9ZoY5H5"),
    ("P-06", "Escritura Pública N° 762/2023 de 08/05/2023 (Asiento A-7, 11/05/2023)", "Folio Real Matrícula DD.RR. N° 1.01.1.99.0003004", "Demuestra que el 05/05/2023 (fecha del Testimonio N° 894/2023) el tercer tercio pertenecía a tercera copropietaria ajena (prohibición absoluta Art. 1372.I CC).", "Asiento A-7 y A-10 DD.RR."),
    ("P-07", "Certificado Oficial de Defunción de Franklin Pascual Rojas Castellón (†)", "Cursante a fojas 139 del NUREJ 10171640 (fallecido 29–30/10/2025)", "Hace imperativa y de orden público (Arts. 5 y 31 CPC) la suspensión transitoria, oficios al SERECÍ/SEGIP e integración de todos los herederos forzosos antes de rematar.", "Fs. 139 NUREJ 10171640 + fs. 401 J13°"),
    ("P-08", "Decreto de 04/11/2026 (fs. 656 vta.) e Informe de Oficialía (fs. 656) en 1070782", "Prueba Documental Trasladada (Art. 150 CPC)", "Prueba la asimetría procesal (Art. 119.I CPE): se exige SERECÍ/SEGIP en proceso concluido sin certificado de defunción, pero se omite en este proceso activo con defunción a fs. 139.", "Fs. 656–656 vta. NUREJ 1070782"),
    ("P-09", "Auto de Vista S.C.C. II N° 611/2026 (26/10/2026, págs. 4 y 10) y AV SCCI 487/2026", "Salas Civiles 1ª y 2ª del TDJ de Chuquisaca", "Consagran la vía penal habilitada contra «CREDIOFF F & M» y los efectos suspensivos coactivos previstos en el Art. 400.II CPC.", "Salas Civiles TDJ Chuquisaca"),
    ("P-10", "Credencial RPA N° 5571820JCSG, Certificados SEPREC QR y Micrositio Apple Tech", "Verificables en 3 seg. (Art. 78.I Ley 164 · Apple Technology)", "Respaldan patrocinio habilitado, auxilio pericial (CASARED S.R.L., ELEUSIS, PANACEA, CENTENIAL) y custodia cripto-forense permanente con audio AVA y línea de tiempo SIREJ.", f"SHA-256 {SHA_DOCS['credencial_rpa_y_certificados_qr.pdf'][:14]}… · Lámina 3"),
]

PRUEBAS_1070782 = [
    ("P-01", "Folio Real Matrícula DD.RR. N° 1.01.1.99.0003004 (Asientos A-5, A-6, A-7 y A-10)", "Derechos Reales de Chuquisaca", "Acredita la calidad incuestionable de adjudicatario judicial (Asiento A-5, Testimonio Judicial N° 182/2023) y propietario registral consolidado del 100% alodial (Asiento A-10).", "Asientos A-5 a A-10 DD.RR."),
    ("P-02", "Auto Interlocutorio N° 1069/2026 de 26/10/2026 (fs. 669–670) y Reposición fs. 647–653", "Juzgado 8° Civil — NUREJ 1070782", "Demuestra que el Juzgado denegó el desapoderamiento invocando el 1/3 pro-indiviso y mantiene pendiente sin resolver el Recurso de Reposición con Apelación Alternativa de fs. 647–653.", "Reconocido «en trámite» en AI 1089 Cons. 6"),
    ("P-03", "Informe de Oficialía (03/11/2026, fs. 656) y Decreto de 04/11/2026 (fs. 656 vta.)", "Juzgado 8° Civil — NUREJ 1070782", "Acredita que en un proceso declarado «concluido» se corre traslado a un ejecutante fallecido y se dilata la resolución con oficios al SEGIP y SERECÍ frente al propietario adjudicatario.", "Fs. 656 y 656 vta. NUREJ 1070782"),
    ("P-04", "Auto Interlocutorio N° 1086 (13/11/2026, Cons. 3) y AI N° 1089 (16/11/2026, Cons. 4 y 6)", "Prueba Pública Propia y Trasladada (Art. 150 CPC)", "El propio Despacho declara textualmente que 1070782 es «proceso concluido» donde «no existe sucesión procesal», tornando jurídicamente contradictorio exigir SEGIP/SERECÍ aquí.", f"SHA-256 {SHA_DOCS['auto_interlocutorio_1086_fs771_772.pdf'][:14]}… · Lámina 2"),
    ("P-05", "Decreto SIREJ Cruzado ID Seg. 18610729 (26/11/2026 16:08:15 en 10171640)", "Servidor Oficial SIREJ Chuquisaca (Solo Lectura)", "Demuestra que el decreto de 24/11/2026 de este NUREJ 1070782 fue subido por el propio Juzgado dentro del NUREJ 10171640, confirmando la identidad material del inmueble entre ambos expedientes.", f"SHA-256 {SHA_DOCS['decreto_cruzado_18610729.pdf'][:14]}… · Lámina 1"),
    ("P-06", "Asiento B-25 y Testimonio N° 894/2023 (NUREJ 10171640 — Prueba Trasladada)", "Art. 150 CPC · Misma Matrícula 1.01.1.99.0003004", "Evidencia la doble vara sobre la misma propiedad: pro-indiviso aquí para negar el desalojo al propietario, pero 100% embargable y rematable en 10171640 con plus petitio sin resolver.", "Cuadro comparativo + AI 1069 vs. B-25"),
    ("P-07", "Al Otrosí 1 del Auto Interlocutorio N° 1089/2026 (16/11/2026, LTR fs. 709)", "Orden judicial expresa de franqueo de fotocopias legalizadas", "Ordena «Al otrosí 1, como se pide por Secretaría», habilitando la entrega inmediata de las copias legalizadas del AI N° 1069/2026 y actuados de fs. 647–656 vta.", "LTR fs. 707–709 NUREJ 1070782"),
    ("P-08", "Credencial RPA N° 5571820JCSG, SINPLU A-6 y Micrositio Apple Tech QR 1070782", "Verificables en 3 seg. (Art. 78.I Ley 164 · Apple Technology)", "Respaldan patrocinio habilitado, escrituras alodiales (SINPLU myEPDJN6hsWs / FyPew9ZoY5H5) y acceso móvil QR con audio AVA y 432 actuados SIREJ auditados.", f"SHA-256 {SHA_DOCS['credencial_rpa_y_certificados_qr.pdf'][:14]}… · Lámina 3"),
]

VERSIONS = [
    {
        "nurej": "10171640",
        "slug": "ENVIAR_AL_JUZGADO_8_CIVIL_SUCRE__NUREJ_10171640__RESPUESTA_TECNICA_PRO_INDIVISO_PLUS_PETITIO_MORA_SUCESION_Y_PRUEBAS_APPLE_QR_02_DIC_2026",
        "cintilla": "JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 8 DE SUCRE · NUREJ ÚNICO DE CAUSA: 10171640 (CASA POKONAS · APPLE TECH QR)",
        "box_top": "NUREJ ÚNICO Y EXCLUSIVO DE ESTA CAUSA: 10171640 (4° CUERPO — CASA POKONAS · MATRÍCULA 1.01.1.99.0003004)",
        "dest": "SEÑOR JUEZ DEL JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL (SUCRE – CHUQUISACA).—",
        "ficha": (
            "<p><strong>EXPEDIENTE ÚNICO:</strong> NUREJ <strong>10171640</strong> (4° Cuerpo — Monitorio Coactivo Civil · idexpediente SIREJ 394943).</p>"
            "<p><strong>PARTE COACTIVANTE:</strong> Franklin Pascual Rojas Castellón († fallecido 29–30/10/2025, Certificado Oficial de Defunción a <strong>fs. 139</strong>) y Miriam Holga Cabrera Verduguez Vda. de Rojas (C.I. 1060339 CH., NIT 703457033).</p>"
            "<p><strong>COACTIVADO COMPARECIENTE:</strong> Dr. Ignacio Pastor Tapia Vargas (C.I. 1115682 CH.), propietario registral consolidado del 100% alodial (Asiento A-10), Vivienda N° 14 Tipo B, Calle Teresa Vda. de Kolle N° 162, Pokonas, <strong>Matrícula DD.RR. N° 1.01.1.99.0003004</strong>.</p>"
            "<p><strong>PORTAL CRIPTO-FORENSE QR EN VIVO:</strong> <code>https://apple-technology.com/10171640.html</code> (Consultora Externa Tecnológica Apple Technology · Folio <code>AT-MX-SOP-2026-1126</code>).</p>"
        ),
        "suma": (
            "<strong>SUMA TÉCNICA SIMÉTRICA NUMERADA (ART. 69 CPC):</strong><br/>"
            "<strong>1.</strong> RESPONDE CON ABSOLUTO RESPETO Y PRECISIÓN TÉCNICO-CIVIL AL PROVEÍDO DE 26/11/2026 (FS. 780 VTA.) Y DEJA CONSTANCIA DEL ERROR DE CARGA SIREJ (ID SEG. 18610729), ACLARANDO LA DISTINCIÓN ELEMENTAL ENTRE NÚMERO DE EXPEDIENTE (NUREJ) E IDENTIDAD MATERIAL-REGISTRAL DEL MISMO BIEN INMUEBLE (MATRÍCULA 1.01.1.99.0003004) Y DEL MISMO PROPIETARIO (ART. 150 CPC);<br/>"
            "<strong>2.</strong> REITERA EL INCIDENTE PENDIENTE DE <em>PLUS PETITIO</em> (EXCESO DE EMBARGO Y ESPECIALIDAD HIPOTECARIA) Y EXIGE AUTO INTERLOCUTORIO MOTIVADO POR RETARDACIÓN Y MORA EN LA RESOLUCIÓN (ARTS. 24, 115.II Y 178.I CPE; ARTS. 210–213 CPC; ARTS. 1363.I, 1369, 1372.I Y 1374 CC);<br/>"
            "<strong>3.</strong> EXPONE CON RIGOR CIVILISTA LA CONTRADICCIÓN DEL RÉGIMEN <em>PRO-INDIVISO</em>: INDIVISO PARA NEGAR EL DESALOJO AL DUEÑO (AI N° 1069/2026, FS. 669–670), PERO DESCONOCIDO PARA EMBARGAR Y REMATAR EL 100% CON <em>PLUS PETITIO</em> (ASIENTO B-25);<br/>"
            "<strong>4.</strong> FUNDAMENTA LA ASIMETRÍA Y EXCESO SOBRE TRASLADO A PARTE FALLECIDA Y DILIGENCIAS SEGIP/SERECÍ: IMPROCEDENTES EN EL PROCESO CONCLUIDO CONDE (1070782), PERO DE ORDEN PÚBLICO INEXCUSABLE AQUÍ EN 10171640 ACTIVO CON DEFUNCIÓN A FS. 139 (ART. 31 CPC; ART. 295 CC; ART. 119.I CPE);<br/>"
            "<strong>5.</strong> SOLICITA MEDIDA DE NO INNOVAR / <em>STATU QUO</em> SOBRE LOS 2/3 ALODIALES, RECTIFICACIÓN SIREJ ID 18610729, ACOMPAÑA PRUEBAS DOCUMENTALES CON CÓDIGOS QR APPLE TECHNOLOGY VERIFICABLES EN 3 SEGUNDOS Y FORMULA RESERVA DE REPOSICIÓN CON APELACIÓN EN EFECTO DEVOLUTIVO (ARTS. 253, 254, 260.II Y 322 CPC).— <strong>OTROSÍES 1° AL 4°.</strong>"
        ),
        "exordio": (
            "<p><strong>DR. IGNACIO PASTOR TAPIA VARGAS</strong>, mayor de edad, hábil por derecho, con <strong>C.I. N° 1115682 CH.</strong>, Médico Cirujano Plástico (Mat. Prof. N° T-677), con domicilio procesal en <strong>Calle Colón N° 526, Planta Baja, Oficina N° 1</strong> de esta ciudad de Sucre, actuando por derecho propio como ejecutado dentro del <strong>ÚNICO PROCESO SIGNADO CON EL NUREJ 10171640 (4° Cuerpo)</strong>, con el soporte técnico-pericial de <strong>APPLE TECHNOLOGY</strong> (<code>https://apple-technology.com</code> · Folio <code>AT-MX-SOP-2026-1126</code>), <strong>CASARED S.R.L.</strong> (QR <code>RGYC7EFWG7</code>), <strong>EL CENTENIAL S.R.L.</strong> (QR <code>KTAA2YCNIA</code>) y las Asociaciones Accidentales <strong>«ELEUSIS ÍCONO»</strong> (QR <code>901A4BUK1U</code>) y <strong>«PANACEA ÍCONO»</strong> (QR <code>7UX1K2IF0A</code>), patrocinado por el <strong>DR. JULIO CÉSAR SAAVEDRA GONZALES</strong> (<strong>RPA N° 5571820JCSG</strong> — HABILITADO · ICACH N° 4582), ante Su Autoridad con el más alto respeto debido a Vuestra investidura jurisdiccional expongo, aclaro, reitero y pido:</p>"
        ),
        "sections": [
            (
                "I. RESPUESTA RESPETUOSA Y PRECISIÓN TÉCNICO-CIVIL: DISTINCIÓN ENTRE NUREJ E IDENTIDAD DE PROPIEDAD Y PROPIETARIO (ART. 150 CPC; ARTS. 1538 Y 1540 CC; ART. 180.I CPE)",
                "<p><strong>1. Plena claridad sobre el NUREJ exclusivo de esta causa:</strong> En respuesta al proveído de <strong>26 de noviembre de 2026 (fs. 780 vta., notificado el 27/11/2026)</strong> y en complementación de nuestro cumplimiento de 27/11/2026, ratificamos con absoluta lealtad procesal (<strong>Art. 62 CPC</strong>) que <strong>todas las peticiones de este escrito corresponden única y exclusivamente a este proceso NUREJ 10171640</strong>. Esta parte jamás confunde carátulas ni pretende una acumulación improcedente de causas.</p>"
                "<p><strong>2. Lo que en Derecho Civil y Registral no reviste oscuridad alguna:</strong> Con la mayor cortesía forense, sometemos a la ilustrada consideración de Su Autoridad una distinción técnica elemental: <strong>el número de NUREJ es únicamente un código administrativo de expediente</strong>, por lo cual existen dos números distintos ante Su propia Judicatura (<code>NUREJ 10171640</code> y <code>NUREJ 1070782</code>); empero, <strong>ambos procesos recaen sobre EXACTAMENTE LA MISMA CASA (Vivienda N° 14 Tipo B, Urbanización Pokonas, Matrícula DD.RR. N° 1.01.1.99.0003004) y sobre EL MISMO PROPIETARIO REGISTRAL (Dr. Ignacio Pastor Tapia Vargas)</strong>. Invocar aquí resoluciones dictadas por Su propia Autoridad en el <code>NUREJ 1070782</code> (como el <strong>AI N° 1069/2026 de fs. 669–670</strong> o el <strong>Decreto de 04/11/2026 de fs. 656 vta.</strong>) constituye ejercicio legítimo de la <strong>Prueba Documental Pública Trasladada (Arts. 148.I.2 y 150 CPC; Art. 1289 CC)</strong>.</p>"
                "<p><strong>3. Error objetivo de carga en el propio sistema SIREJ del Despacho (ID Seg. 18610729 — Lámina 1):</strong> Como prueba irrefutable de que el vínculo material entre ambos expedientes existe en la realidad del propio Despacho, acreditamos con la <strong>Lámina 1</strong> que en el registro oficial SIREJ de este <strong>NUREJ 10171640</strong> (<code>DECRETO ID 18610729</code>, subido el <code>26/11/2026 a hrs. 16:08:15</code> por <code>PGF01</code>), obra cargado el texto del decreto de <strong>24 de noviembre de 2026</strong> del <code>NUREJ 1070782</code> (<em>«el presente proceso tiene número de NUREJ 1070782»</em>), a diferencia del decreto físico de fs. 780 vta. Solicitamos respetuosamente que Secretaría rectifique ese archivo en SIREJ (<strong>Art. 94.I Ley N° 025</strong>).</p>"
            ),
            (
                "II. REITERACIÓN DEL INCIDENTE PENDIENTE DE PLUS PETITIO Y RECLAMO POR RETARDACIÓN EN LA RESOLUCIÓN (ARTS. 24, 115.II Y 178.I CPE; ARTS. 210–213, 311, 314 Y 326 CPC; ARTS. 1363.I, 1369, 1372.I Y 1374 CC)",
                "<p><strong>1. Mora injustificada y exigencia de Auto Interlocutorio motivado:</strong> Reitero formalmente el <strong>Incidente / Recurso pendiente de <em>Plus Petitio</em> (Exceso de Embargo y Violación del Principio de Especialidad Hipotecaria)</strong>, certificado <em>«en trámite»</em> por Secretaría (fs. 1–406 / fs. 768) e instado reiteradamente el 06/11/2026 (fs. 766–770 vta., Cargo 18522702), 19/11/2026, 24/11/2026 (fs. 775–780, Cargo 18597343) y 27/11/2026, <strong>que continúa sin resolución de fondo hasta el 02 de diciembre de 2026</strong>. Conforme a los <strong>Artículos 115.II y 178.I de la CPE</strong> y <strong>Artículos 1 nums. 2 y 8, 210, 211, 212 y 213.II.3 del CPC</strong>, exigimos pronunciamiento expreso mediante <strong>Auto Interlocutorio motivado registrado en el Libro de Tomas de Razón</strong>, cesando la retardación procesal.</p>"
                "<p><strong>2. Doble ilegalidad acreditada de la <em>Plus Petitio</em> (Hipoteca y Medida Precautoria):</strong> (a) Como <strong>hipoteca (Arts. 1363.I, 1369, 1372.I y 1374 CC)</strong>, el <strong>Testimonio N° 894/2023 (05/05/2023)</strong> solo invocó en su Cláusula Quinta el <strong>Asiento A-5 (1/3 = 33,33% pro-indiviso)</strong>, omitiendo el segundo tercio (<strong>Asiento A-6</strong>, EP N° 227/2023, SINPLU <code>myEPDJN6hsWs</code>, Poder N° 372/2023 SINPLU <code>FyPew9ZoY5H5</code>, libre y alodial) y siendo el tercer tercio (<strong>Asiento A-7</strong>, EP N° 762/2023 de 08/05/2023 inscrita el 11/05/2023) <strong>bien ajeno el 05/05/2023</strong> (perteneciente a Celfa Asunta de las Nieves Jordán Zárate). (b) Como <strong>medida precautoria / embargo (Arts. 311, 314, 326 y 411 CPC)</strong> —calificación expresa de Su Autoridad en el <strong>Considerando 1 del AI N° 1086, fs. 771 (Lámina 2)</strong>—, embargar el <strong>100% valuado en $us. 405.000,00</strong> (13,5 veces el capital inicial de $us. 30.000,00 con pagos parciales acreditados) configura un exceso manifiesto cuando <strong>1/3 ($us. 135.000,00)</strong> cubre <strong>4,5 veces</strong> el capital reclamado.</p>"
            ),
            (
                "III. CONTRADICCIÓN JURÍDICA DEL RÉGIMEN PRO-INDIVISO: INDIVISO PARA NEGAR EL DESALOJO, PERO NO INDIVISO PARA REMATAR CON PLUS PETITIO (ARTS. 105, 158, 161, 167 Y 1374 CC; ART. 119.I CPE; SCP 0495/2020-S4)",
                "<p>Bajo el principio lógico de no contradicción y la doctrina constitucional de coherencia jurisdiccional (<strong>SCP 0495/2020-S4; Art. 119.I CPE</strong>), no es jurídicamente sostenible que sobre la <strong>misma Matrícula DD.RR. N° 1.01.1.99.0003004</strong> coexistan dos realidades opuestas: en el <strong>NUREJ 1070782 (AI N° 1069/2026, fs. 669–670)</strong> Su Autoridad certificó que el <strong>Asiento A-5</strong> comprende únicamente <em>«una tercera parte (1/3 — 33,33%) en lo PRO-INDIVISO, por ende no susceptible de desapoderamiento»</em> y que los otros 2/3 <em>«no tienen relación alguna»</em>; pero en este <strong>NUREJ 10171640</strong> ese mismo <strong>Asiento A-5</strong> pierde su carácter pro-indiviso para fundar el embargo y pretendido remate del <strong>100% (Asiento B-25)</strong> sin resolver la <em>plus petitio</em>. Si el Asiento A-5 es 1/3 pro-indiviso para negar el desalojo al propietario, en estricta coherencia civil <strong>el embargo B-25 debe reducirse al 1/3 y liberarse de inmediato los 2/3 alodiales (Asientos A-6 y A-7)</strong>.</p>"
            ),
            (
                "IV. ASIMETRÍA Y EXCESO SOBRE TRASLADO A PARTE FALLECIDA Y DILIGENCIAS SEGIP/SERECÍ: IMPROCEDENTES EN CONDE (1070782 CONCLUIDO), PERO OBLIGATORIAS DE ORDEN PÚBLICO AQUÍ EN ROJAS (10171640 ACTIVO · FS. 139)",
                "<p>Mientras en el <strong>NUREJ 1070782</strong> —declarado <em>«proceso concluido»</em> sin sucesión procesal por el propio Despacho (<strong>AI N° 1086 Cons. 3, Lámina 2</strong>; AI N° 1089 Cons. 4)— se corre traslado a un ejecutante fallecido (Informe de Oficialía fs. 656) y se paraliza el trámite pidiendo informes al <strong>SEGIP y SERECÍ (fs. 656 vta.)</strong> pese a ser el suscrito el adjudicatario y dueño del 100%, <strong>aquí en el NUREJ 10171640 (proceso coactivo ACTIVO donde SÍ obra a fojas 139 el Certificado Oficial de Defunción de Franklin Pascual Rojas Castellón †)</strong> se omiten los oficios obligatorios al <strong>SERECÍ y SEGIP</strong> y el Auto de Sucesión Procesal exigido con carácter de orden público por los <strong>Artículos 5 y 31 Parágrafos I.1, II, III y V del CPC</strong> (existiendo además múltiples coherederos acreditados en el Juzgado 13° Civil, NUREJ 10171639, fs. 401), viciando la ejecución con nulidad absoluta y exponiendo al deudor a un pago inválido (<strong>Art. 295 CC</strong>).</p>"
                + CUADRO_COMPARATIVO_HTML
                + "<p><strong>Síntesis técnico-civil:</strong> Misma casa, misma Matrícula DD.RR. N° <code>1.01.1.99.0003004</code>, mismo propietario y mismo Juez; únicamente es distinto el número de NUREJ. Pedir coherencia en el régimen del bien y cumplimiento uniforme del Artículo 31 del CPC responde al mandato constitucional de igualdad procesal y tutela judicial efectiva (<strong>Arts. 115.II y 119.I CPE</strong>).</p>"
            ),
            (
                "V. PETITORIO CONCRETO, SIMÉTRICO Y CANDADO RECURSIVO",
                "<p><strong>POR TANTO:</strong> Al amparo de los <strong>Arts. 24, 56, 115.II, 119.I, 178.I y 180.I–II CPE</strong>; <strong>Arts. 105, 158, 161, 167, 295, 1289, 1363.I, 1369, 1372.I, 1374, 1538 y 1540 CC</strong>; y <strong>Arts. 1 nums. 2 y 8, 5, 31, 62, 148, 150, 210–213, 253, 254, 260.II, 310, 311, 322, 326 y 400.II CPC</strong>, solicito respetuosamente:</p>"
                "<p><strong>PRIMERO.—</strong> Tener por respondido y aclarado el proveído de fs. 780 vta. (26/11/2026), ratificando que todas las peticiones corresponden exclusivamente al <strong>NUREJ 10171640</strong>, invocándose las piezas del NUREJ 1070782 como <strong>Prueba Documental Pública Trasladada (Art. 150 CPC)</strong> por identidad de inmueble (Matrícula <code>1.01.1.99.0003004</code>) y propietario.</p>"
                "<p><strong>SEGUNDO.—</strong> Por <strong>retardación procesal</strong>, dictar en el día <strong>AUTO INTERLOCUTORIO EXPRESO, MOTIVADO Y REGISTRADO EN LIBRO DE TOMAS DE RAZÓN</strong> resolviendo el <strong>Incidente pendiente de <em>Plus Petitio</em></strong>, reduciendo el embargo del <strong>Asiento B-25</strong> estrictamente al <strong>1/3 (Asiento A-5)</strong> y ordenando la liberación inmediata de los <strong>2/3 alodiales (Asientos A-6 y A-7)</strong>.</p>"
                "<p><strong>TERCERO.—</strong> Armonizar el criterio jurisdiccional del estado <em>pro-indiviso</em> del Asiento A-5 (AI N° 1069/2026) por principio lógico de no contradicción e igualdad procesal (<strong>Art. 119.I CPE; SCP 0495/2020-S4</strong>).</p>"
                "<p><strong>CUARTO.—</strong> En cumplimiento de orden público del <strong>Art. 31 CPC (fs. 139)</strong>, disponer la suspensión transitoria y librar <strong>Oficios al SERECÍ y SEGIP</strong> para integrar válidamente mediante Auto de Sucesión Procesal a todos los herederos forzosos del co-ejecutante fallecido antes de cualquier remate.</p>"
                "<p><strong>QUINTO.—</strong> Disponer <strong>medida precautoria de no innovar / <em>statu quo</em></strong> sobre los 2/3 alodiales, rectificar el actuado SIREJ <strong>ID Seg. 18610729</strong>, tener por incorporadas las 10 pruebas explicadas y el portal QR <code>https://apple-technology.com/10171640.html</code>, y dejar reservada en eventualidad <strong>Reposición bajo Alternativa de Apelación en Efecto Devolutivo (Arts. 253, 254, 260.II y 322 CPC)</strong> y prejudicialidad penal (<strong>Art. 400.II CPC</strong>).</p>"
            ),
        ],
        "qrs": [
            ("Portal QR Pokonas 10171640", URL_10171640),
            ("Espejo QR Conde 1070782", URL_1070782),
            ("SINPLU A-6 (myEPDJN6hsWs)", URL_SINPLU),
            ("Consultora Apple Technology", URL_FOLIO),
        ],
        "pruebas": PRUEBAS_10171640,
        "portal_url": URL_10171640,
        "otrosies": (
            "<p><strong>OTROSÍ 1° (EXENCIÓN CONSTITUCIONAL DE MULTAS — ARTS. 24, 115.II, 117.II Y 180.II CPE).—</strong> La presente aclaración técnica, la reiteración del incidente pendiente y la invocación de prueba trasladada constituyen ejercicio legítimo del derecho constitucional de petición y defensa (SC 1207/2003-R, SC 0451/2004-R, SCP 0249/2014-S2, SCP 0684/2023-S4; Arts. 8.1 y 33 Ley N° 387), exento de sanciones pecuniarias.</p>"
            "<p><strong>OTROSÍ 2° (PRUEBA DIGITAL Y CÓDIGOS QR VERIFICABLES EN 3 SEGUNDOS — ART. 78.I LEY N° 164).—</strong> Se ofrecen con plena fe pública los códigos QR del portal cripto-forense <code>https://apple-technology.com/10171640.html</code> (con audio explicativo AVA, 302 actuados SIREJ y PDFs con huella SHA-256), SINPLU <code>myEPDJN6hsWs</code> / <code>FyPew9ZoY5H5</code>, SEPREC <code>901A4BUK1U</code>, <code>7UX1K2IF0A</code>, <code>RGYC7EFWG7</code>, <code>KTAA2YCNIA</code> y RPA <code>5571820JCSG</code>.</p>"
            "<p><strong>OTROSÍ 3° (RECTIFICACIÓN SIREJ ID 18610729 — ART. 94.I LEY N° 025).—</strong> Solicito se ordene a Secretaría corregir el PDF cargado en SIREJ <code>ID Seg. 18610729</code> (26/11/2026) donde figura el decreto del NUREJ 1070782, manteniendo habilitada la matrícula <strong>RPA 5571820JCSG</strong>.</p>"
            "<p><strong>OTROSÍ 4° (DOMICILIO PROCESAL Y TELEMÁTICO).—</strong> Ratifico Calle Colón N° 526, Planta Baja, Of. 1, Sucre, y notificación telemática simultánea en <strong>WhatsApp +591 69674560 / +591 76123237</strong>, <strong>Ciudadanía Digital C.I. 1115682 CH.</strong> y <strong>Casillero SIREJ RPA 5571820JCSG</strong>.</p>"
        ),
    },
    {
        "nurej": "1070782",
        "slug": "ENVIAR_AL_JUZGADO_8_CIVIL_SUCRE__NUREJ_1070782__RESPUESTA_TECNICA_ESPEJO_IMPROCEDENCIA_TRASLADO_FALLECIDO_SEGIP_SERECI_PRO_INDIVISO_Y_PRUEBAS_APPLE_QR_02_DIC_2026",
        "cintilla": "JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 8 DE SUCRE · NUREJ ÚNICO DE CAUSA: 1070782 (CONDE / CASA POKONAS · APPLE TECH QR)",
        "box_top": "NUREJ ÚNICO Y EXCLUSIVO DE ESTA CAUSA: 1070782 (4° CUERPO — CONDE c/ PACHECO · CASA POKONAS · MATRÍCULA 1.01.1.99.0003004)",
        "dest": "SEÑOR JUEZ DEL JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL (SUCRE – CHUQUISACA).—",
        "ficha": (
            "<p><strong>EXPEDIENTE ÚNICO:</strong> NUREJ <strong>1070782</strong> (4° Cuerpo — Monitorio Ejecutivo concluido · idexpediente SIREJ 243455).</p>"
            "<p><strong>PARTES DE ORIGEN:</strong> Juan Félix Conde Angulo († fallecimiento informado por Oficialía a <strong>fs. 656</strong> el 03/11/2026) c/ Walter Julio Pacheco Zárate y Mary Deissy Orosco Venegas de Pacheco.</p>"
            "<p><strong>ADJUDICATARIO Y PROPIETARIO REGISTRAL 100% COMPARECIENTE:</strong> Dr. Ignacio Pastor Tapia Vargas (C.I. 1115682 CH.), adjudicatario judicial del <strong>Asiento A-5</strong> (Testimonio Judicial N° 182/2023) y propietario registral consolidado del <strong>100% alodial (Asiento A-10)</strong> de la Vivienda N° 14 Tipo B, Pokonas, <strong>Matrícula DD.RR. N° 1.01.1.99.0003004</strong>.</p>"
            "<p><strong>PORTAL CRIPTO-FORENSE QR EN VIVO:</strong> <code>https://apple-technology.com/1070782.html</code> (Consultora Externa Tecnológica Apple Technology · Folio <code>AT-MX-SOP-2026-1126</code>).</p>"
        ),
        "suma": (
            "<strong>SUMA TÉCNICA SIMÉTRICA NUMERADA (ART. 69 CPC):</strong><br/>"
            "<strong>1.</strong> RESPONDE CON ABSOLUTO RESPETO Y PRECISIÓN TÉCNICO-CIVIL A LOS PROVEÍDOS DE 24/11/2026 Y 27/11/2026 (NOTIFICADO EL 30/11/2026, ID SEG. 18616349), RATIFICANDO QUE TODO LO IMPETRADO CORRESPONDE EXCLUSIVAMENTE AL NUREJ 1070782 Y ACLARANDO LA DISTINCIÓN ELEMENTAL ENTRE NÚMERO DE EXPEDIENTE (NUREJ) E IDENTIDAD DEL MISMO BIEN INMUEBLE (MATRÍCULA 1.01.1.99.0003004) Y DEL MISMO PROPIETARIO (ART. 150 CPC);<br/>"
            "<strong>2.</strong> FUNDAMENTA LA IMPROCEDENCIA TÉCNICA CIVIL DE CORRER TRASLADO A UN EJECUTANTE FALLECIDO (FS. 656) Y PARALIZAR EL TRÁMITE CON OFICIOS AL SEGIP Y SERECÍ (FS. 656 VTA.) EN UN PROCESO DECLARADO «CONCLUIDO» SIN SUCESIÓN PROCESAL (AI N° 1086 CONS. 3 Y AI N° 1089 CONS. 4) FRENTE AL ADJUDICATARIO Y DUEÑO DEL 100% (ARTS. 27 Y 31 CPC);<br/>"
            "<strong>3.</strong> EXPONE CON PRUEBA TRASLADADA LA CONTRADICCIÓN DEL RÉGIMEN <em>PRO-INDIVISO</em> SOBRE LA MISMA CASA: 1/3 PRO-INDIVISO AQUÍ PARA NEGAR EL DESALOJO AL PROPIETARIO (AI N° 1069/2026, FS. 669–670), PERO 100% EMBARGABLE Y REMATABLE EN EL CONEXO NUREJ 10171640 CON <em>PLUS PETITIO</em> SIN RESOLVER (ART. 119.I CPE; SCP 0495/2020-S4);<br/>"
            "<strong>4.</strong> EXIGE RESOLUCIÓN INMEDIATA POR RETARDACIÓN DEL RECURSO DE REPOSICIÓN CON APELACIÓN ALTERNATIVA PENDIENTE DE FS. 647–653 (RECONOCIDO «EN TRÁMITE» EN AI N° 1089 CONS. 6) Y ENTREGA EN EL DÍA DE LAS FOTOCOPIAS LEGALIZADAS YA ORDENADAS EN EL AL OTROSÍ 1 DEL AI N° 1089/2026 (ARTS. 24, 115.II Y 178.I CPE; ARTS. 210–213 CPC);<br/>"
            "<strong>5.</strong> ACOMPAÑA PRUEBAS DOCUMENTALES CON CÓDIGOS QR APPLE TECHNOLOGY VERIFICABLES EN 3 SEGUNDOS Y FORMULA RESERVA DE REPOSICIÓN CON APELACIÓN EN EFECTO DEVOLUTIVO (ARTS. 253, 254, 260.II Y 263 CPC).— <strong>OTROSÍES 1° AL 3°.</strong>"
        ),
        "exordio": (
            "<p><strong>DR. IGNACIO PASTOR TAPIA VARGAS</strong>, mayor de edad, hábil por derecho, con <strong>C.I. N° 1115682 CH.</strong>, Médico Cirujano Plástico (Mat. Prof. N° T-677), con domicilio procesal en <strong>Calle Colón N° 526, Planta Baja, Oficina N° 1</strong> de esta ciudad de Sucre, compareciendo en mi calidad acreditada de <strong>Adjudicatario Judicial (Asiento A-5) y Propietario Registral Consolidado del 100% alodial (Asiento A-10)</strong> dentro del <strong>ÚNICO PROCESO SIGNADO CON EL NUREJ 1070782 (4° Cuerpo)</strong>, con el soporte cripto-forense de <strong>APPLE TECHNOLOGY</strong> (<code>https://apple-technology.com</code> · Folio <code>AT-MX-SOP-2026-1126</code>), <strong>CASARED S.R.L.</strong> (QR <code>RGYC7EFWG7</code>) y las Asociaciones Accidentales <strong>«ELEUSIS ÍCONO»</strong> (QR <code>901A4BUK1U</code>) y <strong>«PANACEA ÍCONO»</strong> (QR <code>7UX1K2IF0A</code>), patrocinado por el <strong>DR. JULIO CÉSAR SAAVEDRA GONZALES</strong> (<strong>RPA N° 5571820JCSG</strong> — HABILITADO · ICACH N° 4582), ante Su Autoridad respetuosamente expongo, aclaro y pido:</p>"
        ),
        "sections": [
            (
                "I. RESPUESTA TÉCNICA CIVIL A LOS PROVEÍDOS DE 24/11 Y 27/11/2026 (ID 18616349): NUREJ EXCLUSIVO 1070782 VS. IDENTIDAD DE LA MISMA PROPIEDAD Y PROPIETARIO (ART. 150 CPC)",
                "<p><strong>1. Cumplimiento inequívoco y respeto a la numeración del expediente:</strong> En respuesta a los decretos de fecha <strong>24 de noviembre de 2026</strong> y <strong>27 de noviembre de 2026 (ID Seg. 18616349, notificado el 30/11/2026)</strong>, dejamos categóricamente establecido que <strong>todas las solicitudes del presente escrito se interponen y deben resolverse única y exclusivamente dentro de este proceso NUREJ 1070782</strong>.</p>"
                "<p><strong>2. Distinción elemental entre NUREJ y realidad dominial del bien inmueble:</strong> Con total respeto a Su Autoridad, reiteramos que jamás existió confusión procesal de nuestra parte: <strong>el NUREJ 1070782 y el NUREJ 10171640 son dos números administrativos de causas distintas tramitadas ante Vuestra misma Judicatura, pero recaen sobre EXACTAMENTE EL MISMO BIEN INMUEBLE (Vivienda N° 14 Tipo B, Urbanización Pokonas, Matrícula DD.RR. N° 1.01.1.99.0003004) y sobre EL MISMO PROPIETARIO (Dr. Ignacio Pastor Tapia Vargas)</strong>. La referencia a actuaciones del <code>NUREJ 10171640</code> se efectúa estrictamente bajo el régimen legal de <strong>Prueba Documental Pública Trasladada (Arts. 148.I.2 y 150 CPC)</strong> —siendo prueba objetiva de esa vinculación que el propio Despacho subió el decreto de 24/11/2026 de este <code>NUREJ 1070782</code> dentro del registro SIREJ del <code>NUREJ 10171640</code> (<strong>ID Seg. 18610729, Lámina 1</strong>).</p>"
            ),
            (
                "II. IMPROCEDENCIA TÉCNICA CIVIL DE CORRER TRASLADO A UN EJECUTANTE FALLECIDO Y EXIGIR DILIGENCIAS SEGIP/SERECÍ EN PROCESO CONCLUIDO FRENTE AL PROPIETARIO ADJUDICATARIO (ARTS. 27, 31 Y 105 CPC)",
                "<p>Con el mayor respeto procesal, solicitamos a Su Autoridad sanear y dejar sin efecto la paralización derivada de haber corrido traslado de nuestro Recurso de Reposición (fs. 647–653) al ejecutante originario <strong>Juan Félix Conde Angulo (†)</strong> —cuyo deceso informó la propia Oficial de Diligencias el <strong>03/11/2026 a fs. 656</strong>— y de haber supeditado la resolución a oficios ante el <strong>SEGIP y SERECÍ (Decreto de 04/11/2026, fs. 656 vta.)</strong>, por tres razones jurídicas incontestables:</p>"
                "<p><strong>a) Propia declaración judicial de proceso concluido sin sucesión procesal:</strong> En el <strong>Considerando 3 del AI N° 1086 (Lámina 2)</strong> y en el <strong>Considerando 4 del AI N° 1089 (16/11/2026)</strong>, Su propia Autoridad declaró que este <code>NUREJ 1070782</code> es un <em>«proceso concluido»</em> en el que <em>«no existe sucesión procesal»</em>. Si no existe sucesión procesal en un proceso concluido, resulta jurídicamente contradictorio e improcedente exigir informes al <strong>SERECÍ y SEGIP</strong> para acreditar descendencia del ejecutante fallecido.</p>"
                "<p><strong>b) Ausencia de interés litigioso del ejecutante fallecido frente al propietario adjudicatario (Art. 27 CPC):</strong> Habiéndose pagado el precio del remate judicial ($us. 50.150,46), perfeccionado el <strong>Testimonio Judicial N° 182/2023 (Asiento A-5)</strong> y consolidado el suscrito la titularidad del <strong>100% alodial en el Asiento A-10</strong> de la Matrícula <code>1.01.1.99.0003004</code>, el ejecutante originario carece de todo derecho real o interés procesal subsistente sobre el inmueble. Exigir diligencias post-mortem frente al propio dueño y adjudicatario constituye una traba carente de objeto legal.</p>"
                "<p><strong>c) Dónde SÍ procede el Art. 31 CPC y los oficios al SERECÍ/SEGIP:</strong> Donde resulta imperativo de orden público exigir sucesión procesal y oficios al SERECÍ/SEGIP es en el proceso coactivo <strong>ACTIVO NUREJ 10171640</strong> (Franklin Pascual Rojas Castellón †, cuyo Certificado Oficial de Defunción cursa a <strong>fs. 139</strong>), no en este proceso concluido.</p>"
            ),
            (
                "III. ANTINOMIA DEL RÉGIMEN PRO-INDIVISO SOBRE LA MISMA CASA POKONAS (AI N° 1069/2026 VS. EMBARGO DEL 100% EN NUREJ 10171640 · ART. 119.I CPE; SCP 0495/2020-S4)",
                "<p>A efectos de preservación del derecho de igualdad procesal (<strong>Art. 119.I CPE</strong>) y control por el Superior en Grado, dejamos formalmente documentada la antinomia registral que pesa sobre la misma <strong>Matrícula DD.RR. N° 1.01.1.99.0003004</strong>: aquí Su Autoridad dictó el <strong>Auto Interlocutorio N° 1069/2026 (26/10/2026, fs. 669–670)</strong> negando el desapoderamiento al propietario por tratarse el <strong>Asiento A-5 de 1/3 pro-indiviso</strong> desligado de los otros 2/3; mientras que en el <strong>NUREJ 10171640</strong> se admite el embargo del <strong>100% (Asiento B-25)</strong> sobre la base de ese mismo Asiento A-5 y se mantiene sin resolver el Incidente de <em>Plus Petitio</em>.</p>"
                + CUADRO_COMPARATIVO_HTML
            ),
            (
                "IV. EXIGENCIA DE RESOLUCIÓN INMEDIATA POR RETARDACIÓN DEL RECURSO DE FS. 647–653 Y FRANQUEO EN EL DÍA DE FOTOCOPIAS LEGALIZADAS (AI N° 1089/2026)",
                "<p><strong>1. Resolución urgente del Recurso de fs. 647–653 (Arts. 115.II y 178.I CPE; Arts. 210–213 y 254 CPC):</strong> Habiendo reconocido Su Autoridad en el <strong>Considerando 6 del Auto Interlocutorio N° 1089/2026</strong> que nuestro <strong>Recurso de Reposición con Alternativa de Apelación de fojas 647 a 653</strong> (contra el AI N° 1069/2026) <em>«se halla en trámite»</em>, y siendo jurídicamente improcedente supeditar su resolución a un traslado imposible a una persona fallecida en proceso concluido, solicitamos dictar <strong>Auto Interlocutorio motivado</strong> resolviendo el fondo o concediendo en el acto la <strong>Apelación Alternativa en Efecto Devolutivo (Arts. 254.IV, 260.II y 263 CPC)</strong>.</p>"
                "<p><strong>2. Cumplimiento inmediato del Al Otrosí 1 del AI N° 1089/2026:</strong> Solicitamos se instruya a Secretaría entregar en el día las <strong>fotocopias legalizadas</strong> ya autorizadas expresamente (<em>«Al otrosí 1, como se pide por Secretaría»</em>) del <strong>AI N° 1069/2026 (fs. 669–670)</strong>, fs. 647–656 vta. y del propio <strong>AI N° 1089/2026</strong>, para su plena eficacia probatoria trasladada.</p>"
            ),
            (
                "V. PETITORIO CONCRETO, SIMÉTRICO Y CANDADO RECURSIVO",
                "<p><strong>POR TANTO:</strong> Al amparo de los <strong>Arts. 24, 56, 115.II, 119.I, 178.I y 180.I–II CPE</strong>; <strong>Arts. 105, 158, 1289, 1538 y 1540 CC</strong>; y <strong>Arts. 1 nums. 2 y 8, 27, 31, 62, 143, 148, 150, 210–213, 253, 254, 260.II y 263 CPC</strong>, solicito respetuosamente:</p>"
                "<p><strong>PRIMERO.—</strong> Tener por respondidos y aclarados los decretos de 24/11 y 27/11/2026 (ID 18616349), ratificando que toda petición de este memorial corresponde exclusivamente al <strong>NUREJ 1070782</strong>, citándose el NUREJ 10171640 solo como <strong>Prueba Documental Trasladada (Art. 150 CPC)</strong> por tratarse del mismo inmueble (Matrícula <code>1.01.1.99.0003004</code>) y mismo propietario.</p>"
                "<p><strong>SEGUNDO.—</strong> Por vía de saneamiento procesal (<strong>Arts. 27, 105 y 227 CPC</strong>), <strong>dejar sin efecto la exigencia de traslado al ejecutante fallecido y de diligencias ante el SEGIP y SERECÍ (fs. 656 vta.)</strong> por tratarse de un proceso concluido donde el compareciente es adjudicatario (Asiento A-5) y propietario del 100% (Asiento A-10).</p>"
                "<p><strong>TERCERO.—</strong> Tener presente la documentación de la contradicción del régimen <em>pro-indiviso</em> sobre la Matrícula <code>1.01.1.99.0003004</code> para garantía de coherencia e igualdad procesal (<strong>Art. 119.I CPE; SCP 0495/2020-S4</strong>).</p>"
                "<p><strong>CUARTO.—</strong> Atendiendo el reclamo por retardación, <strong>resolver mediante Auto Interlocutorio motivado el Recurso de Reposición con Apelación Alternativa de fs. 647–653</strong> (o conceder la alzada subsidiaria en efecto devolutivo, Art. 263 CPC) y ordenar la entrega en el día por Secretaría de las <strong>fotocopias legalizadas ya dispuestas en el Al Otrosí 1 del AI N° 1089/2026</strong>.</p>"
                "<p><strong>QUINTO.—</strong> Tener por incorporadas las 8 pruebas explicadas y el portal QR <code>https://apple-technology.com/1070782.html</code>, reservando <strong>Reposición bajo Alternativa de Apelación en Efecto Devolutivo (Arts. 253, 254 y 260.II CPC)</strong>.</p>"
            ),
        ],
        "qrs": [
            ("Portal QR Conde 1070782", URL_1070782),
            ("Espejo QR Rojas 10171640", URL_10171640),
            ("SINPLU A-6 (myEPDJN6hsWs)", URL_SINPLU),
            ("Consultora Apple Technology", URL_FOLIO),
        ],
        "pruebas": PRUEBAS_1070782,
        "portal_url": URL_1070782,
        "otrosies": (
            "<p><strong>OTROSÍ 1° (EXENCIÓN CONSTITUCIONAL DE MULTAS — ARTS. 24, 115.II, 117.II Y 180.II CPE).—</strong> La presente aclaración respetuosa, el reclamo de resolución sin dilación y el ofrecimiento de prueba trasladada constituyen ejercicio legítimo del derecho constitucional de petición y defensa (SC 1207/2003-R, SCP 0249/2014-S2, SCP 0684/2023-S4; Ley N° 387), exento de multas.</p>"
            "<p><strong>OTROSÍ 2° (PRUEBA DIGITAL Y CÓDIGOS QR APPLE TECHNOLOGY EN 3 SEGUNDOS — ART. 78.I LEY N° 164).—</strong> Se ofrecen los códigos QR del portal cripto-forense <code>https://apple-technology.com/1070782.html</code> (con audio AVA, 432 actuados SIREJ y PDFs SHA-256), SINPLU <code>myEPDJN6hsWs</code> / <code>FyPew9ZoY5H5</code>, SEPREC <code>901A4BUK1U</code>, <code>7UX1K2IF0A</code>, <code>RGYC7EFWG7</code> y RPA <code>5571820JCSG</code>.</p>"
            "<p><strong>OTROSÍ 3° (DOMICILIO PROCESAL Y TELEMÁTICO).—</strong> Ratifico Calle Colón N° 526, Planta Baja, Of. 1, Sucre, y notificación telemática simultánea en <strong>WhatsApp +591 69674560 / +591 76123237</strong>, <strong>Ciudadanía Digital C.I. 1115682 CH.</strong> y <strong>Casillero SIREJ RPA 5571820JCSG</strong>.</p>"
        ),
    },
]

def firmas_bloque(signed: bool) -> str:
    if signed:
        return f"""
        <td>
          <div style="height:60pt; display:flex; align-items:flex-end; justify-content:center;">
            <img src="{SIG_TAPIA}" style="max-height:56pt; max-width:165pt; object-fit:contain;" alt="Firma Dr. Tapia"/>
          </div>
          <div class="linea"></div>
          <strong>DR. IGNACIO PASTOR TAPIA VARGAS</strong><br/>
          C.I. N° 1115682 CH.<br/>
          Propietario Registral 100% (Asiento A-10)
        </td>
        <td>
          <div style="height:60pt; display:flex; align-items:flex-end; justify-content:center;">
            <img src="{SIG_ABOG}" style="max-height:58pt; max-width:175pt; object-fit:contain;" alt="Firma Abogado"/>
          </div>
          <div class="linea"></div>
          <strong>DR. JULIO CÉSAR SAAVEDRA GONZALES</strong><br/>
          Abogado Patrocinante — RPA N° 5571820JCSG<br/>
          ICACH N° 4582 · Consorcio ELEUSIS &amp; PANACEA
        </td>
        """
    return """
        <td>
          <div style="height:56pt;"></div>
          <div class="linea"></div>
          <strong>DR. IGNACIO PASTOR TAPIA VARGAS</strong><br/>
          C.I. N° 1115682 CH.<br/>
          Propietario Registral 100% (Asiento A-10)
        </td>
        <td>
          <div style="height:56pt;"></div>
          <div class="linea"></div>
          <strong>DR. JULIO CÉSAR SAAVEDRA GONZALES</strong><br/>
          Abogado Patrocinante — RPA N° 5571820JCSG<br/>
          ICACH N° 4582 · Consorcio ELEUSIS &amp; PANACEA
        </td>
    """

def render_memorial_html(v: dict, signed: bool) -> str:
    sec_html = "\n".join(f"<h2>{html.escape(t)}</h2>\n{b}" for t, b in v["sections"])
    qr_tds = "".join(
        f"""<td style="text-align:center; width:25%; padding:5pt;">
          <img src="{qr_uri(u, 4)}" style="width:76pt; height:76pt; border:0.6pt solid #000; padding:2pt; background:#fff;" alt="QR"/><br/>
          <strong style="font-size:8.6pt;">{html.escape(lbl)}</strong><br/>
          <span style="font-size:7.2pt; word-break:break-all;">{html.escape(u)}</span>
        </td>"""
        for lbl, u in v["qrs"]
    )
    p_rows = "".join(
        f"""<tr>
          <td style="width:8%; text-align:center;"><strong>{html.escape(c)}</strong></td>
          <td style="width:28%;"><strong>{html.escape(t)}</strong><br/><span style="font-size:8.6pt;">{html.escape(s)}</span></td>
          <td style="width:45%;">{html.escape(d)}</td>
          <td style="width:19%; font-size:8.4pt;">{html.escape(h)}</td>
        </tr>"""
        for c, t, s, d, h in v["pruebas"]
    )

    laminas_html = f"""
    <div style="page-break-before: always;"></div>
    <h2>ANEXO VISUAL DE EVIDENCIA OFICIAL (ESCALA DE GRISES · VERIFICACIÓN DIRECTA SIREJ / RPA)</h2>
    <div class="lamina-box">
      <div class="lamina-cap">LÁMINA 1 — PRUEBA OFICIAL SIREJ: ACTUADO ID SEG. 18610729 CARGADO EL 26/11/2026 (16:08:15) EN EL NUREJ 10171640 CONTENIENDO EL DECRETO DE 24/11/2026 DEL NUREJ 1070782 (SHA-256: {SHA_DOCS['decreto_cruzado_18610729.pdf'][:16]}…)</div>
      <img src="{LAMINA_DEC_CRUZADO}" class="lamina-img" style="max-height:118mm;" alt="Lamina 1"/>
    </div>
    <div class="lamina-box">
      <div class="lamina-cap">LÁMINA 2 — AUTO INTERLOCUTORIO N° 1086 (FS. 771–772 · ID SIREJ 18558155): CONS. 1 RECONOCE «MEDIDAS PRECAUTORIAS» Y CONS. 3 DECLARA «PROCESO CONCLUIDO» AL NUREJ 1070782 (SHA-256: {SHA_DOCS['auto_interlocutorio_1086_fs771_772.pdf'][:16]}…)</div>
      <table style="border:none; margin:0;">
        <tr>
          <td style="border:none; width:50%; text-align:center; padding:2pt;"><img src="{LAMINA_AUTO_1086_P1}" style="width:100%; max-height:110mm; object-fit:contain; border:0.6pt solid #333;" alt="AI 1086 P1"/></td>
          <td style="border:none; width:50%; text-align:center; padding:2pt;"><img src="{LAMINA_AUTO_1086_P2}" style="width:100%; max-height:110mm; object-fit:contain; border:0.6pt solid #333;" alt="AI 1086 P2"/></td>
        </tr>
      </table>
    </div>
    <div class="lamina-box">
      <div class="lamina-cap">LÁMINA 3 — CREDENCIAL RPA N° 5571820JCSG Y CERTIFICADOS ESTATALES QR VERIFICABLES EN 3 SEGUNDOS (ART. 78.I LEY N° 164 · SHA-256: {SHA_DOCS['credencial_rpa_y_certificados_qr.pdf'][:16]}…)</div>
      <img src="{LAMINA_RPA_P1}" class="lamina-img" style="max-height:105mm;" alt="Lamina 3"/>
    </div>
    """

    return f"""<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"/><style>
  @page {{ size: A4 portrait; margin: 46mm 28mm 28mm 28mm;
    @top-center {{ content: "{html.escape(v['cintilla'])}"; font-family: "Times New Roman", Times, serif; font-size: 8.3pt; color: #222; border-bottom: 0.6pt solid #444; padding-bottom: 2mm; margin-bottom: 3mm; width: 100%; }}
    @bottom-center {{ content: counter(page); font-family: "Times New Roman", Times, serif; font-size: 11pt; color: #000; border-top: 0.5pt solid #999; padding-top: 2mm; width: 100%; }}
  }}
  @page :first {{ margin: 50mm 28mm 28mm 28mm; @top-center {{ content: none; }} }}
  body {{ font-family: "Times New Roman", Times, serif; font-size: 12.2pt; line-height: 1.28; color: #000; text-align: justify; margin: 0; }}
  .box-top {{ border: 1.4pt solid #000; background: #ececec; padding: 5pt 8pt; text-align: center; font-weight: bold; font-size: 10.6pt; margin-bottom: 7pt; }}
  .dest {{ font-weight: bold; text-transform: uppercase; text-align: left; margin-bottom: 6pt; font-size: 11.8pt; }}
  .ficha {{ border: 0.75pt solid #333; background: #f8f8f8; padding: 5pt 8pt; margin-bottom: 7pt; font-size: 10.2pt; line-height: 1.24; }}
  .ficha p {{ margin: 2pt 0; text-align: left; }}
  .suma {{ border-left: 2.2pt solid #000; background: #f3f3f3; padding: 6pt 8pt; font-size: 10.6pt; margin-bottom: 8pt; line-height: 1.22; }}
  h2 {{ background: #e6e6e6; border-left: 3pt solid #000; padding: 4pt 7pt; font-size: 10.8pt; text-transform: uppercase; margin: 10pt 0 5pt 0; page-break-after: avoid; text-align: left; }}
  p {{ margin: 0 0 5.5pt 0; }}
  table {{ width: 100%; border-collapse: collapse; margin: 6pt 0 8pt 0; font-size: 9.6pt; }}
  th, td {{ border: 0.75pt solid #000; padding: 4pt 5pt; vertical-align: top; }}
  th {{ background: #e2e2e2; text-align: left; font-weight: bold; }}
  .qr-table {{ page-break-inside: avoid; }}
  .firmas {{ width: 100%; border-collapse: collapse; margin-top: 14pt; page-break-inside: avoid; }}
  .firmas td {{ border: none; text-align: center; vertical-align: bottom; padding: 4pt 6pt; font-size: 9.8pt; width: 50%; }}
  .linea {{ border-top: 1pt solid #000; width: 88%; margin: 2pt auto 3pt auto; }}
  .lamina-box {{ border: 0.8pt solid #222; padding: 5pt; margin-bottom: 8pt; page-break-inside: avoid; text-align: center; }}
  .lamina-cap {{ background: #e8e8e8; border-bottom: 0.6pt solid #333; padding: 3pt 5pt; margin-bottom: 5pt; font-size: 8.6pt; font-weight: bold; text-align: left; }}
  .lamina-img {{ max-width: 100%; object-fit: contain; border: 0.5pt solid #444; }}
  code {{ font-family: "Courier New", monospace; font-size: 9.6pt; }}
</style></head><body>
  <div class="box-top">{html.escape(v['box_top'])}</div>
  <div class="dest">{html.escape(v['dest'])}</div>
  <div class="ficha">{v['ficha']}</div>
  <div class="suma">{v['suma']}</div>
  {v['exordio']}
  {sec_html}
  <h2>ANEXO I — CÓDIGOS QR APPLE TECHNOLOGY &amp; REGISTROS ESTATALES (VERIFICACIÓN EN 3 SEGUNDOS)</h2>
  <table class="qr-table"><tr>{qr_tds}</tr></table>
  <h2>ANEXO II — INVENTARIO EXPLICADO DE PRUEBAS DOCUMENTALES Y REGISTROS OFICIALES</h2>
  <table><thead><tr><th>Cód.</th><th>Prueba / Documento</th><th>Qué Acredita en Derecho</th><th>Respaldo / SHA-256</th></tr></thead><tbody>{p_rows}</tbody></table>
  <h2>OTROSÍES</h2>
  {v['otrosies']}
  <p style="text-align:center; font-style:italic; margin-top:8pt;">Será estricta Justicia.</p>
  <p style="text-align:right; font-weight:bold; margin-top:2pt;">Sucre, 02 de diciembre de 2026.</p>
  <table class="firmas"><tr>{firmas_bloque(signed)}</tr></table>
  {laminas_html}
</body></html>"""

def write_docx(v: dict, out_docx: Path) -> None:
    doc = Document()
    for sec in doc.sections:
        sec.page_width = Cm(21.0); sec.page_height = Cm(29.7)
        sec.top_margin = Cm(4.8); sec.bottom_margin = Cm(2.8); sec.left_margin = Cm(2.8); sec.right_margin = Cm(2.8)
    clean = lambda s: html.unescape(re.sub(r"<[^>]+>", "", s.replace("<br/>", "\n").replace("</p><p>", "\n\n").replace("</tr>", "\n")))
    def add_p(txt, bold=False, size=12, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
        p = doc.add_paragraph(); p.alignment = align; p.paragraph_format.space_after = Pt(4)
        r = p.add_run(txt); r.font.name = "Times New Roman"; r.font.size = Pt(size); r.bold = bold; r.font.color.rgb = RGBColor(0,0,0)
    add_p(v["box_top"], True, 11, WD_ALIGN_PARAGRAPH.CENTER)
    add_p(v["dest"], True, 12, WD_ALIGN_PARAGRAPH.LEFT)
    add_p(clean(v["ficha"]), False, 10.5)
    add_p(clean(v["suma"]), True, 11)
    add_p(clean(v["exordio"]), False, 12)
    for t, body in v["sections"]:
        add_p(t, True, 12, WD_ALIGN_PARAGRAPH.LEFT)
        add_p(clean(body), False, 12)
    add_p("ANEXO I — CÓDIGOS QR APPLE TECHNOLOGY (VERIFICACIÓN EN 3 SEGUNDOS)", True, 12, WD_ALIGN_PARAGRAPH.LEFT)
    tbl_qr = doc.add_table(rows=1, cols=len(v["qrs"])); tbl_qr.style = "Table Grid"
    with tempfile.TemporaryDirectory() as td:
        for i, (lbl, u) in enumerate(v["qrs"]):
            qp = save_qr_png(u, Path(td) / f"q_{i}.png")
            c = tbl_qr.cell(0, i); p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run().add_picture(str(qp), width=Cm(3.0))
            p2 = c.add_paragraph(); p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p2.add_run(f"{lbl}\n{u}"); r.font.name = "Times New Roman"; r.font.size = Pt(8)
    add_p("ANEXO II — INVENTARIO EXPLICADO DE PRUEBAS", True, 12, WD_ALIGN_PARAGRAPH.LEFT)
    tbl = doc.add_table(rows=1 + len(v["pruebas"]), cols=4); tbl.style = "Table Grid"
    for i, h in enumerate(["Cód.", "Prueba", "Qué Acredita", "Respaldo"]): tbl.cell(0, i).text = h
    for ri, (c, t, s, d, h) in enumerate(v["pruebas"], 1):
        tbl.cell(ri, 0).text = c; tbl.cell(ri, 1).text = f"{t} ({s})"; tbl.cell(ri, 2).text = d; tbl.cell(ri, 3).text = h
    add_p("OTROSÍES", True, 12, WD_ALIGN_PARAGRAPH.LEFT)
    add_p(clean(v["otrosies"]), False, 11.5)
    add_p("Será estricta Justicia. Sucre, 02 de diciembre de 2026.", True, 12, WD_ALIGN_PARAGRAPH.CENTER)
    doc.save(str(out_docx))

# 5. Compilar las DOS VERSIONES (Firmado SIREJ-WEB + Firma Autógrafa + DOCX) y verificar calidad visual y peso < 2 MB
manifest = []
with tempfile.TemporaryDirectory() as td:
    td = Path(td)
    for v in VERSIONS:
        pdf_signed_envio = OUT_ENVIO / f"{v['slug']}_FIRMADO_SIREJ_A4.pdf"
        pdf_signed_red = RED_DIR / f"{v['slug']}_FIRMADO_SIREJ_A4.pdf"
        pdf_clean_red = RED_DIR / f"{v['slug']}_AUTOGRAFA_A4.pdf"
        pdf_web_doc = AT_DIR / "assets" / "docs_pokonas" / f"MEMORIAL_{v['nurej']}_FIRMADO_A4.pdf"
        out_docx = OUT_POKONAS / f"{v['slug']}.docx"

        for signed, dst in ((True, pdf_signed_envio), (False, pdf_clean_red)):
            hp = td / f"{v['nurej']}_{'sig' if signed else 'cln'}.html"
            hp.write_text(render_memorial_html(v, signed), encoding="utf-8")
            subprocess.run([CHROME, "--headless=new", "--disable-gpu", "--no-sandbox", "--no-pdf-header-footer", f"--print-to-pdf={dst}", f"file://{hp}"], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)

        shutil.copy2(pdf_signed_envio, pdf_signed_red)
        shutil.copy2(pdf_signed_envio, OUT_POKONAS / pdf_signed_envio.name)
        shutil.copy2(pdf_signed_envio, pdf_web_doc)
        write_docx(v, out_docx)

        # Auditoría visual: margen superior 50mm blanco puro Pág. 1 y cero páginas en blanco
        n_pages = len(PdfReader(str(pdf_signed_envio)).pages)
        size_kb = round(pdf_signed_envio.stat().st_size / 1024.0, 1)
        pref = td / f"chk_{v['nurej']}"
        subprocess.run(["pdftoppm", "-png", "-r", "90", str(pdf_signed_envio), str(pref)], check=True)
        imgs = sorted(td.glob(f"chk_{v['nurej']}-*.png"))
        im1 = np.array(Image.open(imgs[0]).convert("RGB"))
        top_lum = float(im1[:int(im1.shape[0] * (48.0 / 297.0))].mean())
        blanks = [i for i, p in enumerate(imgs, 1) if (np.array(Image.open(p).convert("RGB")).mean(axis=2) < 245).mean() < 0.002]
        assert top_lum >= 254.0 and not blanks, f"Falla visual {v['nurej']}: top_lum={top_lum}, blanks={blanks}"

        sha_sig = sha256_file(pdf_signed_envio)
        manifest.append({
            "nurej": v["nurej"],
            "pages": n_pages,
            "size_kb": size_kb,
            "under_2mb": size_kb < 2048,
            "top_lum": round(top_lum, 1),
            "sha256_firmado": sha_sig,
            "pdf_firmado_envio": str(pdf_signed_envio),
            "pdf_firmado_carpeta_roja": str(pdf_signed_red),
            "pdf_autografa_carpeta_roja": str(pdf_clean_red),
            "docx_editable": str(out_docx),
            "portal_qr_url": v["portal_url"],
        })
        print(f"  ✓ NUREJ {v['nurej']} | {n_pages} págs | {size_kb} KB (<2MB={size_kb<2048}) | top_lum={top_lum:.1f} | SHA={sha_sig[:14]}…")

# Eliminar el borrador previo sin QR ni firmas de Carpeta Roja para evitar duplicados confusos
old_draft = RED_DIR / "ENVIAR_AL_JUZGADO_8_CIVIL_SUCRE__NUREJ_10171640__RESPUESTA_TECNICA_PRO_INDIVISO_REITERACION_PLUS_PETITIO_MORA_Y_SUCESION_PROCESAL_02_DIC_2026_A4.pdf"
if old_draft.exists():
    old_draft.unlink()
    print("  ✓ Borrador previo sin QR retirado de Carpeta Roja")

# 6. Construir los DOS micrositios móviles QR en Apple Technology (10171640.html y 1070782.html)
WEB_CSS = """
:root{--bg:#070b14;--border:rgba(148,163,184,.24);--text:#f1f5f9;--muted:#94a3b8;--cyan:#38bdf8;--emerald:#34d399;--amber:#fbbf24;}
*{box-sizing:border-box}body{margin:0;font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Arial,sans-serif;background:radial-gradient(circle at top right,#102040 0%,var(--bg) 52%);color:var(--text);line-height:1.55}
a{color:var(--cyan);text-decoration:none}a:hover{text-decoration:underline}
.wrap{max-width:1120px;margin:0 auto;padding:18px 16px 56px}
.topbar{display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:10px;padding:12px 16px;border:1px solid var(--border);border-radius:14px;background:rgba(15,23,42,.92);margin-bottom:18px}
.brand{font-weight:800;font-size:1rem;color:#fff}
.badge{display:inline-block;padding:4px 10px;border-radius:999px;font-size:.78rem;font-weight:700;border:1px solid rgba(52,211,153,.45);background:rgba(16,185,129,.14);color:var(--emerald)}
.badge-cyan{border-color:rgba(56,189,248,.45);background:rgba(56,189,248,.14);color:var(--cyan)}
.badge-amber{border-color:rgba(251,191,36,.45);background:rgba(251,191,36,.14);color:var(--amber)}
.hero,.card{background:rgba(15,23,42,.92);border:1px solid var(--border);border-radius:16px;padding:18px;margin-bottom:16px}
h1{margin:8px 0 10px;font-size:clamp(1.25rem,3vw,1.85rem);color:#fff}h2{margin:0 0 10px;font-size:1.15rem;color:#fff}h3{margin:0 0 6px;font-size:1rem;color:var(--cyan)}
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
table.cmp{width:100%;border-collapse:collapse;margin-top:8px;font-size:.9rem}
table.cmp th,table.cmp td{border:1px solid var(--border);padding:8px 10px;vertical-align:top}
table.cmp th{background:rgba(56,189,248,.12);color:#fff;text-align:left}
.footer{margin-top:24px;padding-top:12px;border-top:1px solid var(--border);font-size:.8rem;color:var(--muted);text-align:center}
"""

WEB_PAGES = [
    {
        "nurej": "10171640",
        "file": "10171640.html",
        "titulo": "Casa Pokonas (NUREJ 10171640) — Respuesta Técnica Civil, Plus Petitio, Pro-Indiviso y Art. 31 CPC",
        "subtitulo": "Juzgado Público Civil y Comercial N° 8 de Sucre · Franklin Pascual Rojas Castellón (†) y Otra c/ Dr. Ignacio Pastor Tapia Vargas · Matrícula DD.RR. N° 1.01.1.99.0003004",
        "audio": AUDIO_10171640,
        "other_nurej": "1070782",
        "other_url": URL_1070782,
        "pruebas": PRUEBAS_10171640,
        "qrs": [
            ("Portal QR Pokonas 10171640", URL_10171640),
            ("Espejo QR Conde 1070782", URL_1070782),
            ("SINPLU A-6 (myEPDJN6hsWs)", URL_SINPLU),
            ("Consultora Apple Tech", URL_FOLIO),
            ("Portal Oficial SIREJ Bolivia", URL_SIREJ),
        ],
    },
    {
        "nurej": "1070782",
        "file": "1070782.html",
        "titulo": "Casa Pokonas / Conde (NUREJ 1070782) — Propietario 100%, Improcedencia Traslado Fallecido SEGIP/SERECÍ y Pro-Indiviso",
        "subtitulo": "Juzgado Público Civil y Comercial N° 8 de Sucre · Juan Félix Conde Angulo (†) c/ Walter Julio Pacheco Zárate y Otra · Adjudicatario A-5 y Propietario 100% A-10 (Matrícula 1.01.1.99.0003004)",
        "audio": AUDIO_1070782,
        "other_nurej": "10171640",
        "other_url": URL_10171640,
        "pruebas": PRUEBAS_1070782,
        "qrs": [
            ("Portal QR Conde 1070782", URL_1070782),
            ("Espejo QR Rojas 10171640", URL_10171640),
            ("SINPLU A-6 (myEPDJN6hsWs)", URL_SINPLU),
            ("Consultora Apple Tech", URL_FOLIO),
            ("Portal Oficial SIREJ Bolivia", URL_SIREJ),
        ],
    },
]

for wp in WEB_PAGES:
    qrs_html = "\n".join(
        f'<div class="qr-card"><img src="{qr_uri(u, 5)}" alt="QR"/><div style="font-weight:700;font-size:.85rem;margin-top:6px;">{html.escape(l)}</div><div style="font-size:.74rem;margin-top:4px;"><a href="{html.escape(u)}" target="_blank">Abrir ↗</a></div></div>'
        for l, u in wp["qrs"]
    )
    pruebas_html = "\n".join(
        f'<div class="proof-item"><h3>{html.escape(c)} · {html.escape(t)}</h3><div style="font-size:.83rem;color:#94a3b8;margin-bottom:4px;"><strong>Origen:</strong> {html.escape(s)} · <strong>Respaldo:</strong> {html.escape(h)}</div><p class="lead" style="margin:0;">{html.escape(d)}</p></div>'
        for c, t, s, d, h in wp["pruebas"]
    )
    page_html = f"""<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"/><meta name="viewport" content="width=device-width,initial-scale=1"/>
<meta name="robots" content="noindex,nofollow"/>
<title>NUREJ {wp['nurej']} · Casa Pokonas · Apple Technology QR</title><style>{WEB_CSS}</style></head><body><div class="wrap">
  <div class="topbar">
    <div class="brand">🍎 APPLE TECHNOLOGY · Soporte Cripto-Forense QR — NUREJ {wp['nurej']}</div>
    <div style="display:flex;gap:8px;flex-wrap:wrap;"><span class="badge">Folio AT-MX-SOP-2026-1126</span><span class="badge badge-cyan">Matrícula 1.01.1.99.0003004</span><span class="badge badge-amber">Juzgado 8° Civil Sucre</span></div>
  </div>
  <div class="hero">
    <h1>{html.escape(wp['titulo'])}</h1>
    <p class="lead">{html.escape(wp['subtitulo'])}</p>
    <div class="btn-row">
      <a class="btn btn-primary" href="assets/docs_pokonas/MEMORIAL_{wp['nurej']}_FIRMADO_A4.pdf" target="_blank">📄 Ver Memorial Firmado A4 ({wp['nurej']})</a>
      <a class="btn btn-emerald" href="{wp['other_url']}">🔁 Ir al Expediente Espejo ({wp['other_nurej']})</a>
      <a class="btn btn-glass" href="assets/docs_pokonas/decreto_cruzado_18610729.pdf" target="_blank">🔍 Decreto SIREJ Cruzado 18610729</a>
      <a class="btn btn-glass" href="assets/docs_pokonas/auto_interlocutorio_1086_fs771_772.pdf" target="_blank">⚖️ Auto Interlocutorio 1086 (fs. 771–772)</a>
      <a class="btn btn-glass" href="assets/docs_pokonas/credencial_rpa_y_certificados_qr.pdf" target="_blank">🆔 Credencial RPA &amp; QR Consorcio</a>
      <a class="btn btn-glass" href="{URL_HUB}">🏛 Hub Multi-Causa</a>
    </div>
  </div>
  <div class="audio-box">
    <strong>🔊 Audio Explicativo AVA — Síntesis Ejecutiva NUREJ {wp['nurej']} (Casa Pokonas · Juzgado 8° Civil)</strong>
    <audio controls preload="metadata" src="assets/audios/{wp['audio']}"></audio>
  </div>
  <div class="card">
    <h2>⚖️ Cuadro Comparativo de Coherencia Jurisdiccional (Misma Casa · Mismo Propietario · Distinto NUREJ)</h2>
    <table class="cmp">
      <thead><tr><th>Eje Técnico Civil</th><th>NUREJ 1070782 (Conde · Casa Pokonas)</th><th>NUREJ 10171640 (Franklin Rojas · Casa Pokonas)</th></tr></thead>
      <tbody>
        <tr><td><strong>Objeto y Titular</strong></td><td>Matrícula DD.RR. <strong>1.01.1.99.0003004</strong> · Propietario: Dr. Ignacio Pastor Tapia Vargas (Adjudicatario A-5 y dueño 100% A-10).</td><td><strong>Mismo inmueble (1.01.1.99.0003004) y mismo propietario.</strong> Solo cambia el número de NUREJ.</td></tr>
        <tr><td><strong>Régimen Pro-Indiviso</strong></td><td>AI N° 1069/2026 (fs. 669–670) declara que A-5 es solo <strong>1/3 pro-indiviso</strong> para negar el desalojo al dueño.</td><td>Asiento B-25 embarga el <strong>100% ($us. 405.000)</strong> desconociendo el pro-indiviso y manteniendo sin resolver la <em>plus petitio</em>.</td></tr>
        <tr><td><strong>Fallecido y SEGIP/SERECÍ</strong></td><td>En proceso <strong>concluido</strong> se corre traslado a ejecutante fallecido (fs. 656) y se piden oficios SEGIP/SERECÍ frente al adjudicatario dueño.</td><td>En proceso <strong>activo</strong> con <strong>Certificado de Defunción oficial a fs. 139</strong> se omiten oficios SERECÍ/SEGIP y Auto de Sucesión Procesal (Art. 31 CPC).</td></tr>
      </tbody>
    </table>
  </div>
  <div class="card">
    <h2>📂 Inventario Explicado de Pruebas Documentales y Hashes SHA-256</h2>
    {pruebas_html}
  </div>
  <div class="card">
    <h2>📱 Códigos QR de Verificación Directa en 3 Segundos (Art. 78.I Ley N° 164)</h2>
    <div class="qr-grid">{qrs_html}</div>
  </div>
  <div class="footer">Apple Technology (https://apple-technology.com) · Consultora Externa Tecnológica y Cripto-Forense · Consorcio Eleusis &amp; Panacea · Patrocinio Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG) · Actualizado {datetime.now().strftime('%d/%m/%Y %H:%M')} BOT</div>
</div></body></html>"""
    (AT_DIR / wp["file"]).write_text(page_html, encoding="utf-8")
    print(f"  ✓ Micrositio local generado: {AT_DIR / wp['file']}")

(OUT_ENVIO / "manifest_pokonas_2_versiones_02dic2026.json").write_text(json.dumps(manifest, indent=2, ensure_ascii=False), encoding="utf-8")
print("\n=== COMPILACIÓN COMPLETA DE LAS 2 VERSIONES FIRMADAS + APPLE TECH QR OK ===")
