#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
generar_y_subir_18_apersonamientos_bloqueados_a4.py
1) Genera en formato forense estricto A4 (210 x 297 mm, 5,0 cm margen superior libre en Pág. 1, 3,0 cm laterales/inferior,
   escala de grises, cuerpo 12,3 pt) los 18 Memoriales de Apersonamiento y Vinculación SIREJ React (RPA 5571820JCSG)
   con firmas autógrafas escaneadas + Anexos QR verificados (y copias limpias en Carpeta Roja) para TODAS las causas
   legítimas que no reconocen como parte a la defensa (excluyendo estrictamente NO_APERSONAR: 1010169733, 10172230 y 102200842),
   más versiones A4 firmadas en Carpeta Roja de los 3 memoriales disciplinarios sobrevinientes (10215025, 10214583 y REMISIONES_17_IV).
2) Con --subir: en UNA SOLA conexión Chrome CDP, usa el módulo ARCHIVO de SIREJ React:
   • Ejecuta primero BUSQUEDA ARCHIVO (Chuquisaca -> NUREJ -> BUSQUEDA ARCHIVO) para leer en vivo la 'Unidad Actual' real
     del servidor judicial (y dejar impreso el NUREJ + Unidad Actual en el comprobante!).
   • Selecciona exactamente esa Unidad Actual (o la unidad titular verificada si el sub-cuaderno devuelve blanco) en Paso 1 Unidad,
     sube el PDF firmado (< 3 MB), refresca y guarda el Comprobante Oficial SIREJ de 1 página A4 en escala de grises
     en 03_CARGOS_ENVIADOS, Google Drive y la Carpeta Roja del Escritorio.
"""

import argparse
import io
import json
import shutil
import sqlite3
import subprocess
import sys
import time
from pathlib import Path

import pypdfium2 as pdfium
from PIL import Image, ImageOps
from playwright.sync_api import sync_playwright
from pypdf import PdfReader, PdfWriter
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas as rl_canvas

BASE_DIR = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
sys.path.insert(0, str(BASE_DIR))

from orquestador_sirej_total import DB_PATH, cdp_pdf_oficio  # noqa: E402
from subir_7_paquetes_autorizados_sirej import (  # noqa: E402
    CARGOS_OUT,
    DRIVE_SYNC,
    ROJA_CARGOS,
    conectar_cdp_paciente,
    now_iso,
    now_slug,
    sha256_bytes,
    sha256_file,
)
from subir_sara_directo_sala_social_18168005 import (  # noqa: E402
    limpiar_capas_mui,
    seleccionar_mui_limpio,
)

CHROME_BIN = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
SIG_DIR = BASE_DIR / "00_ANEXOS_QR" / "firmas_escaneadas"
ANEXO_CIVIL_QR = BASE_DIR / "00_ANEXOS_QR" / "anexo_civil_qr.pdf"
ANEXO_LAB_QR = BASE_DIR / "00_ANEXOS_QR" / "anexo_laboral_srl_qr.pdf"

OUT_FIRMADOS = BASE_DIR / "02_FIRMADOS_LISTOS" / "LOTE_BLOQUEADOS_26_NOV_2026"
RED_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
RED_SUBDIR = RED_DIR / "03_APERSONAMIENTOS_CAUSAS_BLOQUEADAS_Y_MAGISTRATURA_A4_26_NOV_2026"
SCRATCH_HTML = Path("/tmp/agy_lote_apersonamientos_a4")

NO_APERSONAR = {"1010169733", "10172230", "102200842"}

# Las 18 causas legítimas bloqueadas sin envío hoy (ordenadas priorizando las nombradas por el Dr. Tapia + resto completo)
# Formato: (nurej, tipo, etiqueta, destinatario_memorial, unidad_fallback_id, unidad_fallback_kw)
CAUSAS_BLOQUEADAS_18 = [
    # 1. Valentina Gonzales (10191502-2, 10191502, 10191502-1) — Juzgado 7° Civil
    ("10191502-2", "CIVIL_SRL", "Valentina_Gonzales_J7",
     "SEÑORA JUEZA PÚBLICO CIVIL Y COMERCIAL N° 7 DE LA CAPITAL (SUCRE - CHUQUISACA).—",
     "", r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+7(?:\.|\b)"),
    ("10191502", "CIVIL_SRL", "Valentina_Gonzales_Base_J7",
     "SEÑORA JUEZA PÚBLICO CIVIL Y COMERCIAL N° 7 DE LA CAPITAL (SUCRE - CHUQUISACA).—",
     "", r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+7(?:\.|\b)"),
    ("10191502-1", "CIVIL_SRL", "Valentina_Gonzales_Cautelar_J7",
     "SEÑORA JUEZA PÚBLICO CIVIL Y COMERCIAL N° 7 DE LA CAPITAL (SUCRE - CHUQUISACA).—",
     "", r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+7(?:\.|\b)"),

    # 2. Franklin Rojas y Credioff (10171640, 1070782, 10199786 en J8° Civil; 10171639 en J13° Civil)
    ("10171640", "CIVIL", "Franklin_Rojas_Pokonas_J8",
     "SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL (SUCRE - CHUQUISACA).—",
     "", r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+8(?:\.|\b)"),
    ("1070782", "CIVIL", "Credioff_Conde_Pokonas_J8",
     "SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL (SUCRE - CHUQUISACA).—",
     "", r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+8(?:\.|\b)"),
    ("10199786", "CIVIL", "Franklin_Rojas3_Pokonas_J8",
     "SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL (SUCRE - CHUQUISACA).—",
     "", r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+8(?:\.|\b)"),
    ("10171639", "CIVIL", "Franklin_Rojas_Florida_J13",
     "SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 13 DE LA CAPITAL (SUCRE - CHUQUISACA).—",
     "", r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+13(?:\.|\b)"),

    # 3. Banco BISA Juzgado 11° Civil (10137921) y Banco Ganadero 2° J14° (10151264)
    ("10137921", "CIVIL", "Banco_BISA_J11",
     "SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 11 DE LA CAPITAL (SUCRE - CHUQUISACA).—",
     "", r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+11(?:\.|\b)"),
    ("10151264", "CIVIL", "Ganadero_Segundo_Tarjetas_J14",
     "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 14 DE LA CAPITAL (SUCRE - CHUQUISACA).—",
     "", r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+14(?:\.|\b)"),

    # 4. Lisandro Camacho Juzgado 14° Civil (10172582 y 10172582-1)
    ("10172582", "CIVIL", "Lisandro_Principal_J14",
     "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 14 DE LA CAPITAL (SUCRE - CHUQUISACA).—",
     "", r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+14(?:\.|\b)"),
    ("10172582-1", "CIVIL", "Lisandro_Incidente_J14",
     "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 14 DE LA CAPITAL (SUCRE - CHUQUISACA).—",
     "", r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+14(?:\.|\b)"),

    # 5. Familia Palacios Juzgado 3° de Familia (10121458)
    ("10121458", "CIVIL", "Familia_Palacios_Fam3",
     "SEÑOR(A) JUEZ PÚBLICO DE FAMILIA N° 3 DE LA CAPITAL (SUCRE - CHUQUISACA).—",
     "", r"(?:FAMILIA|FAM\.?).*?(?:3(?:\.|\b|°)|TERCER)|(?:3(?:\.|\b|°)|TERCER).*?(?:FAMILIA|FAM\.?)"),

    # 6. Laborales y Coactivo CNS (ESTRICTA SEPARACIÓN SOCIETARIA VASER LIPO CENTER S.R.L. + MARVIN MEDRANO + VELO ART. 195 C.COM.)
    ("10170320", "LABORAL_SRL", "Elizabeth_Barrios_Lab4",
     "SEÑOR(A) JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 4 DE LA CAPITAL (SUCRE - CHUQUISACA).—",
     "18010007", r"TRAB\.\s*Y\s*SEG\.\s*SOCIAL\s+4(?:\.|\b)"),
    ("10170328", "LABORAL_SRL", "Fernanda_Salazar_Lab4",
     "SEÑOR(A) JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 4 DE LA CAPITAL (SUCRE - CHUQUISACA).—",
     "18010007", r"TRAB\.\s*Y\s*SEG\.\s*SOCIAL\s+4(?:\.|\b)"),
    ("10170325", "LABORAL_SRL", "Blanca_Lab3",
     "SEÑORA JUEZA DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE - CHUQUISACA).—",
     "18010003", r"TRAB\.\s*Y\s*SEG\.\s*SOCIAL\s+3(?:\.|\b)"),
    ("10170321", "LABORAL_SRL", "Yovana_Lab3",
     "SEÑORA JUEZA DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE - CHUQUISACA).—",
     "18010003", r"TRAB\.\s*Y\s*SEG\.\s*SOCIAL\s+3(?:\.|\b)"),
    ("10156331", "LABORAL_SRL", "CNS2_Coactivo_Lab3",
     "SEÑORA JUEZA DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE - CHUQUISACA).—",
     "18010003", r"TRAB\.\s*Y\s*SEG\.\s*SOCIAL\s+3(?:\.|\b)"),
    ("10170497", "LABORAL_SRL", "Alejandra_Garcia_Lab1",
     "SEÑOR(A) JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 1 DE LA CAPITAL (SUCRE - CHUQUISACA).—",
     "18010001", r"TRAB\.\s*Y\s*SEG\.\s*SOCIAL\s+1(?:\.|\b)"),
]


def render_html_a4(html_str: str, out_pdf: Path, slug: str) -> Path:
    SCRATCH_HTML.mkdir(parents=True, exist_ok=True)
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    tmp_h = SCRATCH_HTML / f"{slug}.html"
    tmp_h.write_text(html_str, encoding="utf-8")
    prof = f"/tmp/chrome_lote_a4_{slug[:24]}"
    subprocess.run(
        [
            CHROME_BIN,
            "--headless=new",
            "--disable-gpu",
            f"--user-data-dir={prof}",
            "--no-pdf-header-footer",
            f"--print-to-pdf={out_pdf}",
            f"file://{tmp_h.resolve()}",
        ],
        check=True,
    )
    return out_pdf


def append_anexo_gris_compacto(writer: PdfWriter, anexo_pdf: Path, nurej: str):
    if not anexo_pdf.is_file():
        return
    doc = pdfium.PdfDocument(str(anexo_pdf))
    for idx in range(len(doc)):
        gray = doc[idx].render(scale=1.18).to_pil().convert("L")
        gray = ImageOps.autocontrast(gray, cutoff=0.5)
        jb = io.BytesIO()
        gray.save(jb, format="JPEG", quality=52, optimize=True)
        jb.seek(0)

        pb = io.BytesIO()
        c = rl_canvas.Canvas(pb, pagesize=A4)
        w, h = A4
        iw, ih = gray.size
        mw, mh = w - 2.6 * cm, h - 2.8 * cm
        r = min(mw / iw, mh / ih)
        dw, dh = iw * r, ih * r
        c.drawInlineImage(Image.open(jb), (w - dw) / 2.0, (h - dh) / 2.0, width=dw, height=dh)
        c.setFont("Times-Roman", 8.5)
        c.setFillColorRGB(0.2, 0.2, 0.2)
        c.drawCentredString(w / 2.0, 0.9 * cm, f"ANEXO QR VERIFICABLE EN LÍNEA (ART. 78.I LEY 164) · NUREJ {nurej} — Pág. {idx+1}")
        c.showPage()
        c.save()
        pb.seek(0)
        writer.add_page(PdfReader(pb).pages[0])
    doc.close()


def armar_html_apersonamiento(nurej: str, tipo: str, etiqueta: str, destinatario: str, firmado: bool) -> str:
    sig_m = SIG_DIR / "clean_marvin_rubrica.png"
    sig_t = SIG_DIR / "clean_tapia_firma_huella_26nov.png"
    if not sig_t.exists():
        sig_t = SIG_DIR / "clean_tapia_firma_huella.png"
    sig_a = SIG_DIR / "clean_saavedra_sello_huella_26nov.png"
    if not sig_a.exists():
        sig_a = SIG_DIR / "clean_abogado_saavedra_sello.png"

    im_m = f'<img class="sig-img" src="file://{sig_m}" />' if (firmado and sig_m.exists()) else ""
    im_t = f'<img class="sig-img" src="file://{sig_t}" />' if (firmado and sig_t.exists()) else ""
    im_a = f'<img class="sig-img" src="file://{sig_a}" />' if (firmado and sig_a.exists()) else ""

    es_srl = tipo in ("LABORAL_SRL", "CIVIL_SRL")
    if es_srl:
        suma_items = """
        <li>APERSONAMIENTO EXPRESO DEL ÚNICO REPRESENTANTE LEGAL VIGENTE DE «VASER LIPO CENTER S.R.L.» (LIC. MARVIN GILMAR MEDRANO CHAMOSO, MATRÍCULA SEPREC Y NIT N° 183728027, QR ESTATALES GX5X12Y891 Y F37moRvsfJC2) Y COMPARECENCIA ESTRICTAMENTE <em>AD CAUTELAM</em> DE IGNACIO PASTOR TAPIA VARGAS BAJO RESERVA INQUEBRANTABLE DEL VELO SOCIETARIO Y SEPARACIÓN PATRIMONIAL (ART. 195 CÓDIGO DE COMERCIO, REVOCATORIA N° 173/2022, SCP 0140/2019-S2 Y AUTO DE VISTA FIRME N° 131/2026).</li>
        <li>DENUNCIA OMISIÓN DE VINCULACIÓN INFORMÁTICA EN EL PORTAL OFICIAL <code>SIREJ REACT</code> (MENSAJE DE BLOQUEO: <em>«USTED NO ESTÁ REGISTRADO COMO PATROCINANTE/PARTE DEL EXPEDIENTE»</em>) Y EXIGE HABILITACIÓN EN EL DÍA DE LA MATRÍCULA <strong>RPA N° 5571820JCSG</strong> EN LOS MÓDULOS DE LISTA DE PARTES, ACTUADOS, DOCUMENTOS EXTERNOS Y CASILLERO, MÁS ENTREGA DE CLAVE <strong>WEB-ID</strong> (ARTS. 94.I, 95 Y 121 LEY N° 025; LEY N° 1080; ART. 78.I LEY N° 164 Y SCP 0114/2025-S2).</li>
        <li>SEÑALA DOMICILIO PROCESAL FÍSICO Y TELEMÁTICO OBLIGATORIO Y ACOMPAÑA INSTRUMENTALES PÚBLICAS CON CÓDIGO QR VERIFICABLES EN TRES SEGUNDOS.— OTROSÍES.—</li>
        """
        exordio = """
        <p><strong>1. POR LA PERSONA JURÍDICA COMERCIAL («VASER LIPO CENTER S.R.L.»): LIC. MARVIN GILMAR MEDRANO CHAMOSO</strong>, mayor de edad, hábil por derecho, con C.I. N° <strong>12740296</strong> y domicilio en Av. Japón s/n de Sucre, obrando en condición legal, registral y exclusiva de único Gerente y Representante Legal vigente de la sociedad comercial <strong>«VASER LIPO CENTER S.R.L.»</strong> (Matrícula de Comercio SEPREC y NIT N° <strong>183728027</strong>, domicilio social en Av. Colón N° 526 de Sucre), acreditada con fe pública tasada mediante <strong>Certificado Oficial SEPREC N° 1176350/2026 de 22/09/2026</strong> (Código QR: <code>GX5X12Y891</code>) y <strong>Testimonio de Poder General N° 224/2026 de 08/09/2026</strong> (Notaría N° 11, Código QR SINPLU: <code>F37moRvsfJC2</code>); y <strong>2. ESTRICTAMENTE <em>AD CAUTELAM</em> Y BAJO RESERVA EXPRESA DEL VELO SOCIETARIO (ART. 195 C.COM.): DR. IGNACIO PASTOR TAPIA VARGAS</strong>, con C.I. N° <strong>1115682 CH.</strong>, domiciliado en Condominio Bancario Casa N° 103 (Bajo Tucsupaya, Sucre), cuyo mandato anterior quedó extinguido mediante <strong>Testimonio de Revocatoria Total N° 173/2022 de 15/06/2022</strong> (DIRNOPLU N° 0273873), compareciendo <strong>única y exclusivamente bajo reserva expresa del velo societario y separación patrimonial consagrada en el Artículo 195 del Código de Comercio, la Sentencia Constitucional Plurinacional 0140/2019-S2 y la Cosa Juzgada del Auto de Vista Firme N° 131/2026 de 02 de septiembre de 2026, sin asumir jamás legitimación pasiva personal ni representación patronal</strong>; ambos bajo el patrocinio profesional del <strong>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG · ICACH N° 4582)</strong>, dentro de la causa signada con el <strong>NUREJ: __NUREJ__</strong>, ante Su Autoridad con todo respeto exponemos y pedimos:</p>
        """
        firmas_tbl = f"""
        <table class="firmas-grid">
          <tr>
            <td style="width:33%;">
              <div class="sig-space">{im_m}</div>
              <div class="sig-line"></div>
              <strong>LIC. MARVIN GILMAR MEDRANO CHAMOSO</strong><br/>
              C.I. N° 12740296 · REP. LEGAL VIGENTE<br/>
              <strong>«VASER LIPO CENTER S.R.L.»</strong><br/>
              (NIT/SEPREC 183728027 · QR: GX5X12Y891)
            </td>
            <td style="width:34%;">
              <div class="sig-space">{im_t}</div>
              <div class="sig-line"></div>
              <strong>DR. IGNACIO PASTOR TAPIA VARGAS</strong><br/>
              C.I. N° 1115682 CH. · <strong><em>AD CAUTELAM</em></strong><br/>
              (Reserva Velo Art. 195 C.Com. · Rev. 173/2022 · AV 131/2026)
            </td>
            <td style="width:33%;">
              <div class="sig-space">{im_a}</div>
              <div class="sig-line"></div>
              <strong>DR. JULIO CÉSAR SAAVEDRA GONZALES</strong><br/>
              ABOGADO PATROCINANTE<br/>
              <strong>MATRÍCULA RPA N° 5571820JCSG</strong>
            </td>
          </tr>
        </table>
        """
    else:
        suma_items = """
        <li>FORMALIZA APERSONAMIENTO EXPRESO BAJO PATROCINIO LETRADO (DR. JULIO CÉSAR SAAVEDRA GONZALES — MATRÍCULA <strong>RPA N° 5571820JCSG</strong>) CON PLENA EFICACIA JURÍDICA DIGITAL Y DOCUMENTAL (ARTS. 24, 115.I-II Y 119.II CPE; ART. 69 LEY N° 439; ART. 78.I LEY N° 164; LEY N° 1080 Y SCP 0114/2025-S2).</li>
        <li>DENUNCIA RESTRICCIÓN DE ACCESO EN EL PORTAL OFICIAL <code>SIREJ REACT</code> (ALERTA: <em>«USTED NO ESTÁ REGISTRADO COMO PATROCINANTE/PARTE DEL EXPEDIENTE»</em>) Y EXIGE CONMINATORIA EN EL DÍA A SECRETARÍA PARA VINCULAR LA MATRÍCULA <strong>RPA N° 5571820JCSG</strong> Y AL COMPARECIENTE EN LISTA DE PARTES, ACTUADOS, DOCUMENTOS EXTERNOS Y CASILLERO, MÁS ENTREGA DE CLAVE <strong>WEB-ID</strong> (ARTS. 94.I, 95 Y 121 LEY N° 025).</li>
        <li>CONSTITUYE DOMICILIO PROCESAL FÍSICO Y TELEMÁTICO OBLIGATORIO Y ADJUNTA CREDENCIALES CON VALIDACIÓN ÓPTICA QR.— OTROSÍES.—</li>
        """
        exordio = """
        <p><strong>DR. IGNACIO PASTOR TAPIA VARGAS</strong>, mayor de edad, hábil por derecho, Médico Cirujano Plástico (Mat. Prof. T-677), con Cédula de Identidad N° <strong>1115682 CH.</strong> y domicilio real en Condominio Bancario, Casa N° 103, Zona Bajo Tucsupaya de esta ciudad de Sucre, compareciendo por derecho propio y sin convalidar nulidad procesal ni vulneración previa alguna (Art. 105.II y Art. 106.I de la Ley N° 439), bajo el patrocinio profesional del abogado <strong>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG · ICACH N° 4582)</strong>, dentro del proceso signado con el <strong>NUREJ: __NUREJ__</strong>, ante Su Autoridad con el debido respeto me presento, expongo y solicito:</p>
        """
        firmas_tbl = f"""
        <table class="firmas-grid">
          <tr>
            <td style="width:50%;">
              <div class="sig-space">{im_t}</div>
              <div class="sig-line"></div>
              <strong>DR. IGNACIO PASTOR TAPIA VARGAS</strong><br/>
              C.I. N° 1115682 CH. · COMPARECIENTE
            </td>
            <td style="width:50%;">
              <div class="sig-space">{im_a}</div>
              <div class="sig-line"></div>
              <strong>DR. JULIO CÉSAR SAAVEDRA GONZALES</strong><br/>
              ABOGADO PATROCINANTE<br/>
              <strong>MATRÍCULA RPA N° 5571820JCSG — ICACH N° 4582</strong>
            </td>
          </tr>
        </table>
        """

    exordio = exordio.replace("__NUREJ__", nurej)

    return f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8" />
<style>
  @page {{
    size: 210mm 297mm;
    margin-top: 46mm;
    margin-bottom: 30mm;
    margin-left: 30mm;
    margin-right: 30mm;
    @top-center {{
      content: "APERSONAMIENTO Y HABILITACIÓN OBLIGATORIA SIREJ REACT (RPA 5571820JCSG) | NUREJ: {nurej}";
      font-family: "Times New Roman", Times, Georgia, serif;
      font-size: 8.5pt;
      font-weight: bold;
      color: #111111;
      vertical-align: bottom;
      border-bottom: 0.7pt solid #555555;
      padding-bottom: 3pt;
      margin-bottom: 4mm;
      width: 100%;
    }}
    @bottom-center {{
      content: counter(page);
      font-family: "Times New Roman", Times, Georgia, serif;
      font-size: 11.5pt;
      color: #000000;
      vertical-align: top;
      border-top: 0.6pt solid #888888;
      padding-top: 2.5mm;
      width: 100%;
    }}
  }}
  @page :first {{
    margin-top: 50mm;
    margin-bottom: 30mm;
    margin-left: 30mm;
    margin-right: 30mm;
    @top-center {{ content: none; }}
  }}
  * {{ box-sizing: border-box; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
  body {{
    margin: 0; padding: 0;
    font-family: "Times New Roman", Times, Georgia, serif;
    font-size: 12.3pt; line-height: 1.36;
    color: #000000; background: #FFFFFF; text-align: justify;
  }}
  .nurej-box {{
    border: 1.6pt solid #000000; background: #EFEFEF;
    padding: 6pt 9pt; text-align: center; margin-bottom: 8pt;
    break-inside: avoid;
  }}
  .nurej-title {{ font-size: 13pt; font-weight: bold; text-transform: uppercase; }}
  .nurej-sub {{ font-size: 9.8pt; font-weight: bold; margin-top: 2pt; }}
  .dest {{ font-size: 12.3pt; font-weight: bold; text-transform: uppercase; text-align: left; margin: 7pt 0; }}
  .suma-box {{
    border: 1.3pt solid #000000; border-left: 4.5pt solid #000000;
    background: #F3F3F3; padding: 6pt 9pt; margin: 7pt 0 9pt 0;
    font-size: 10.9pt; font-weight: bold; line-height: 1.25;
  }}
  .suma-box ol {{ margin: 4pt 0 0 18pt; padding: 0; }}
  .suma-box li {{ margin-bottom: 3pt; }}
  .chap {{
    background: #DCDCDC; border: 1pt solid #000000; border-left: 4pt solid #000000;
    padding: 4.5pt 8pt; margin: 9pt 0 5pt 0; font-size: 11.3pt; font-weight: bold;
    text-transform: uppercase; text-align: left; break-inside: avoid; break-after: avoid;
  }}
  p {{ margin: 0 0 6.5pt 0; }}
  .firmas-wrap {{ margin-top: 12pt; break-inside: avoid; }}
  .firmas-grid {{ width: 100%; border-collapse: collapse; margin-top: 4pt; }}
  .firmas-grid td {{ vertical-align: bottom; text-align: center; padding: 4pt; font-size: 9.3pt; line-height: 1.18; }}
  .sig-space {{ height: 25mm; display: flex; align-items: flex-end; justify-content: center; }}
  .sig-img {{ max-height: 24mm; max-width: 56mm; filter: grayscale(100%) contrast(125%); }}
  .sig-line {{ border-top: 0.9pt solid #000000; width: 92%; margin: 2pt auto 4pt auto; }}
</style>
</head>
<body>

<div class="nurej-box">
  <div class="nurej-title">NUREJ: {nurej}</div>
  <div class="nurej-sub">APERSONAMIENTO FORMAL Y EXIGENCIA DE VINCULACIÓN INMEDIATA EN SIREJ REACT (MATRÍCULA RPA N° 5571820JCSG · ENTREGA DE WEB-ID · ART. 94.I, 95 Y 121 LEY N° 025; ART. 78.I LEY N° 164 Y SCP 0114/2025-S2)</div>
</div>

<div class="dest">{destinatario}</div>

<div class="suma-box">
  SUMA SIMÉTRICA NUMERADA (ART. 69 DE LA LEY N° 439):
  <ol>{suma_items}</ol>
</div>

{exordio}

<div class="chap">I. APERSONAMIENTO LEGÍTIMO, ACCESO IRRESTRICTO A LA DEFENSA Y OBLIGACIÓN REGLADA DE VINCULACIÓN EN SIREJ REACT</div>

<p><strong>1.</strong> Al amparo directo de los <strong>Artículos 14 Parágrafo IV, 24, 115 Parágrafos I y II, 119 Parágrafo II y 180 Parágrafo I de la Constitución Política del Estado</strong>; <strong>Artículos 29, 69, 72.IV, 82, 83, 100 y 148 Parágrafo III de la Ley N° 439</strong>; <strong>Artículos 8 y 9 de la Ley N° 387 del Ejercicio de la Abogacía</strong>; <strong>Artículo 78 Parágrafo I de la Ley N° 164</strong>, <strong>Decreto Supremo N° 3525</strong>, <strong>Artículos 4, 7 y 8 Parágrafo II de la Ley N° 1080 de Ciudadanía Digital</strong> y la jurisprudencia vinculante de la <strong>Sentencia Constitucional Plurinacional 0114/2025-S2</strong> y <strong>SC 1845/2004-R</strong> (principio <em>pro actione</em>), formalizamos apersonamiento expreso en la presente causa signada con el <strong>NUREJ {nurej}</strong> bajo el patrocinio técnico del <strong>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG)</strong>, manteniendo asimismo el ejemplar autógrafo en tinta azul a inmediata disposición de Secretaría.</p>

<p><strong>2.</strong> Habiéndose verificado en fecha <strong>26 de noviembre de 2026</strong> en el portal oficial del Sistema Integrado de Registro Judicial (<code>https://sirej.organojudicial.gob.bo/admin</code>) que al consultar el expediente <strong>NUREJ {nurej}</strong> bajo la sesión autenticada <code>RPA N° 5571820JCSG</code> el sistema arroja la restricción: <em>«Usted no esta registrado como (Patrocinante/Parte) del expediente, consulte con secretaria de juzgado»</em> (<code>id: -999</code>), impidiendo consultar actuados, revisar el casillero digital y remitir memoriales por la pestaña ordinaria de <em>Documentos Externos</em>, corresponde que Su Autoridad instruya y conmine a Secretaría de su digno despacho a cumplir <strong>en el día</strong> con su deber funcional reglado en los <strong>Artículos 94 Parágrafo I, 95 y 121 de la Ley N° 025 del Órgano Judicial</strong>, vinculando informáticamente a la parte compareciente y a la matrícula <strong>RPA N° 5571820JCSG</strong> en todos los módulos de <code>SIREJ React</code> (<em>Lista de Partes, Actuados, Documentos Externos y Casillero</em>) y franqueando la clave <strong>Web-ID</strong> del expediente.</p>

<div class="chap">II. POR TANTO: PETITORIO SIMÉTRICO Y CONCRETO</div>

<p>En mérito a lo expuesto y normas constitucionales y legales citadas, a Su Autoridad respetuosamente <strong>PEDIMOS</strong>:</p>

<p><strong>PRIMERO (ADMISIÓN DE APERSONAMIENTO Y VALIDEZ QR).—</strong> Tener por legalmente apersonada a la parte compareciente en los estrictos términos y reservas de ley expresados en el exordio, bajo el patrocinio profesional del <strong>Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG)</strong>, reconociendo plena eficacia probatoria en línea a las instrumentales públicas con Código QR adjuntas (Art. 78.I Ley N° 164, D.S. N° 3525 y Art. 148.III CPC).</p>

<p><strong>SEGUNDO (HABILITACIÓN EN EL DÍA EN SIREJ REACT Y ENTREGA DE WEB-ID).—</strong> Ordenar por Secretaría que <strong>en el día y dentro del plazo legal de veinticuatro (24) horas</strong> (Art. 212.I CPC y Arts. 94.I, 95 y 128 Ley N° 025) se registre y vincule informáticamente en el sistema <strong>SIREJ React</strong> a la parte compareciente y al abogado patrocinante <strong>RPA N° 5571820JCSG</strong> en los módulos de <em>Lista de Partes, Actuados, Documentos Externos y Casillero Electrónico</em> respecto al <strong>NUREJ {nurej}</strong>, entregando simultáneamente el código <strong>Web-ID</strong>.</p>

<p><strong>OTROSÍ PRIMERO (DOMICILIO PROCESAL FÍSICO Y TELEMÁTICO PRINCIPAL Y OBLIGATORIO — ARTS. 72.IV, 82 Y 83 LEY N° 439).—</strong> Señalamos domicilio procesal físico en <strong>Av. Colón N° 526, Planta Baja, Oficina N° 1</strong> / Condominio Bancario Casa N° 103 (Zona Bajo Tucsupaya), Sucre; y constituimos <strong>DOMICILIO TELEMÁTICO PRINCIPAL Y OBLIGATORIO</strong> en el <strong>Casillero Digital SIREJ / Buzón Hermes RPA N° 5571820JCSG</strong>, WhatsApp <strong>+591 69674560</strong> y <strong>+591 76123237</strong>, y Ciudadanía Digital <strong>C.I. N° 1115682 CH.</strong>, solicitando que toda resolución o providencia sea notificada válidamente por dichos medios telemáticos (Art. 105.II CPC).</p>

<p><strong>OTROSÍ SEGUNDO (ACOMPAÑA DOCUMENTACIÓN CON VALIDACIÓN ÓPTICA QR).—</strong> Adjuntamos en anexo digital integrado cédula/credencial RPA N° 5571820JCSG e instrumentos públicos verificables en tres segundos mediante lectura óptica QR.</p>

<p style="text-align:right; font-weight:bold; margin-top:6pt;">Será Estricta Justicia. &nbsp;&nbsp; Sucre, 26 de noviembre de 2026.</p>

<div class="firmas-wrap">
  {firmas_tbl}
</div>

</body>
</html>
"""


def generar_todos_los_pdfs() -> list[dict]:
    OUT_FIRMADOS.mkdir(parents=True, exist_ok=True)
    RED_SUBDIR.mkdir(parents=True, exist_ok=True)
    generados = []

    for nurej, tipo, etiqueta, dest, fb_id, fb_kw in CAUSAS_BLOQUEADAS_18:
        if nurej in NO_APERSONAR:
            continue
        slug = f"{nurej}_{etiqueta}"
        html_f = armar_html_apersonamiento(nurej, tipo, etiqueta, dest, firmado=True)
        html_l = armar_html_apersonamiento(nurej, tipo, etiqueta, dest, firmado=False)

        cuerpo_f = SCRATCH_HTML / f"cuerpo_firmado_{slug}.pdf"
        cuerpo_l = RED_SUBDIR / f"LIMPIO_FIRMA_AZUL__NUREJ_{nurej}__{etiqueta}__SOLO_CUERPO_A4.pdf"
        render_html_a4(html_f, cuerpo_f, f"f_{slug}")
        render_html_a4(html_l, cuerpo_l, f"l_{slug}")

        anexo = ANEXO_LAB_QR if tipo in ("LABORAL_SRL", "CIVIL_SRL") else ANEXO_CIVIL_QR
        writer = PdfWriter()
        for pg in PdfReader(str(cuerpo_f)).pages:
            writer.add_page(pg)
        append_anexo_gris_compacto(writer, anexo, nurej)

        out_f = OUT_FIRMADOS / f"FIRMADO_APERSONAMIENTO_SIREJ__NUREJ_{nurej}__{etiqueta}_A4.pdf"
        with open(out_f, "wb") as f:
            writer.write(f)
        shutil.copy2(out_f, RED_SUBDIR / out_f.name)

        mb = out_f.stat().st_size / (1024 * 1024)
        pags = len(PdfReader(str(out_f)).pages)
        print(f"  [OK A4] {nurej:11s} | {etiqueta:30s} | {pags:2d} págs | {mb:.2f} MB", flush=True)
        generados.append({
            "nurej": nurej,
            "tipo": tipo,
            "etiqueta": etiqueta,
            "pdf_firmado": str(out_f),
            "pdf_limpio": str(cuerpo_l),
            "fallback_id": fb_id,
            "fallback_kw": fb_kw,
            "pags": pags,
            "mb": round(mb, 2),
        })

    return generados


def pdf_primera_pagina_a4_gris(pdf_bytes: bytes, dst_path: Path) -> bytes:
    doc = pdfium.PdfDocument(pdf_bytes)
    pil_img = doc[0].render(scale=2.8).to_pil().convert("L")
    pil_img = ImageOps.autocontrast(pil_img, cutoff=0.5)
    doc.close()

    buf_img = io.BytesIO()
    pil_img.save(buf_img, format="PNG")
    buf_img.seek(0)

    out_buf = io.BytesIO()
    w_a4, h_a4 = A4
    margin = 24.0
    iw, ih = pil_img.size
    ratio = min((w_a4 - 2 * margin) / iw, (h_a4 - 2 * margin) / ih)
    dw, dh = iw * ratio, ih * ratio

    c = rl_canvas.Canvas(out_buf, pagesize=A4)
    c.drawImage(ImageReader(buf_img), (w_a4 - dw) / 2.0, h_a4 - margin - dh, width=dw, height=dh)
    c.save()
    final_b = out_buf.getvalue()
    dst_path.write_bytes(final_b)
    return final_b


PROVINCIAS_CH = (
    "CAMARGO", "MONTEAGUDO", "PADILLA", "MUYUPAMPA", "VILLA VACA",
    "TARABUCO", "ZUDAÑEZ", "ZUDÁÑEZ", "SAN LUCAS", "CULPINA",
    "INCAHUASI", "VILLA SERRANO", "VILLA ABECIA", "SUCRE - ARCHIVO",
    "HUACARETA", "MACHARETI", "YAMPARAEZ", "SOPACHUY", "AZURDUY",
)


def cerrar_menu_mui_seguro(page) -> None:
    """Cierra cualquier listbox/popover abierto de Material-UI con Escape + limpieza de backdrop."""
    try:
        if page.locator("ul[role='listbox']").count() > 0:
            page.keyboard.press("Escape")
            time.sleep(0.35)
    except Exception:
        pass
    limpiar_capas_mui(page)


def asegurar_distrito_chuquisaca(page, sel_css: str) -> bool:
    """Solo abre el selector de distrito si aún no muestra 'Chuquisaca'."""
    cerrar_menu_mui_seguro(page)
    loc = page.locator(sel_css)
    if loc.count() > 0:
        actual = (loc.first.inner_text() or "").strip().upper()
        if "CHUQUISACA" in actual:
            return True
    ok, _, _, _ = seleccionar_mui_limpio(
        page,
        sel_css,
        preferred_val="ojsirejch.oj.gob.bo",
        keywords=("CHUQUISACA",),
    )
    cerrar_menu_mui_seguro(page)
    return ok


def seleccionar_unidad_archivo_exacta(
    page,
    sel_css: str,
    unidad_detectada: str,
    fb_id: str,
    fb_regex: str,
) -> tuple[bool, str, str, list]:
    """
    Abre Paso 1 Unidad y elige con precisión quirúrgica:
      1) Si BUSQUEDA ARCHIVO devolvió una Unidad Actual activa (que no sea 'ARCHIVO'), coincide primero con esa unidad exacta.
      2) Si no, busca por data-value (fb_id) o por regex de frontera exacta (fb_regex) excluyendo asientos provinciales.
    """
    import re

    cerrar_menu_mui_seguro(page)
    todos = []
    u_det = (unidad_detectada or "").strip().upper()
    usar_detectada = bool(u_det and u_det not in ("-", "NINGUNO", "SIN UNIDAD", "ARCHIVO") and "NUREJ" not in u_det)
    pat_fb = re.compile(fb_regex, re.IGNORECASE) if fb_regex else None

    for _ in range(4):
        combo = page.locator(sel_css)
        if combo.count() == 0:
            time.sleep(0.5)
            continue
        try:
            combo.first.scroll_into_view_if_needed(timeout=3000)
        except Exception:
            pass
        time.sleep(0.2)

        btn_inner = combo.locator("[role='button']")
        target = btn_inner.first if btn_inner.count() > 0 else combo.first
        target.dispatch_event("mousedown")
        time.sleep(0.75)

        items_loc = page.locator("ul[role='listbox'] li")
        if items_loc.count() == 0:
            combo.first.dispatch_event("mousedown")
            time.sleep(0.75)
            items_loc = page.locator("ul[role='listbox'] li")

        todos = page.evaluate("""() => Array.from(document.querySelectorAll("ul[role='listbox'] li")).map(li => ({
            val: li.getAttribute('data-value') || '',
            txt: (li.innerText || li.textContent || '').trim()
        }))""")

        if todos:
            # 1) Coincidencia exacta con Unidad Actual devuelta por BUSQUEDA ARCHIVO (incluye si ya subió a Sala!)
            if usar_detectada:
                for idx_li, it in enumerate(todos):
                    t_up = it["txt"].strip().upper()
                    if t_up == u_det and not any(p in t_up for p in PROVINCIAS_CH):
                        items_loc.nth(idx_li).click(force=True)
                        time.sleep(0.55)
                        return True, it["val"], it["txt"], todos

            # 2) Coincidencia por data-value exacto (cuando fb_id está verificado y no cambió a Sala)
            if fb_id:
                for idx_li, it in enumerate(todos):
                    if it["val"] == fb_id:
                        items_loc.nth(idx_li).click(force=True)
                        time.sleep(0.55)
                        return True, it["val"], it["txt"], todos

            # 3) Coincidencia por expresión regular exacta en la Capital (Sucre)
            if pat_fb:
                for idx_li, it in enumerate(todos):
                    t_up = it["txt"].strip().upper()
                    if any(p in t_up for p in PROVINCIAS_CH):
                        continue
                    if pat_fb.search(t_up):
                        items_loc.nth(idx_li).click(force=True)
                        time.sleep(0.55)
                        return True, it["val"], it["txt"], todos

        cerrar_menu_mui_seguro(page)
        time.sleep(0.4)

    cerrar_menu_mui_seguro(page)
    return False, "", "", todos


def subir_lote_en_sirej() -> int:
    CARGOS_OUT.mkdir(parents=True, exist_ok=True)
    ROJA_CARGOS.mkdir(parents=True, exist_ok=True)
    DRIVE_SYNC.mkdir(parents=True, exist_ok=True)
    RED_SUBDIR.mkdir(parents=True, exist_ok=True)

    conn = sqlite3.connect(DB_PATH)
    ya_enviados = {r[0] for r in conn.execute("SELECT nurej FROM envios_unicos").fetchall()}

    pendientes = []
    for nurej, tipo, etiqueta, _dest, fb_id, fb_kw in CAUSAS_BLOQUEADAS_18:
        clave = f"{nurej}__APERSONAMIENTO_ARCHIVO_26NOV"
        pdf_p = OUT_FIRMADOS / f"FIRMADO_APERSONAMIENTO_SIREJ__NUREJ_{nurej}__{etiqueta}_A4.pdf"
        if clave in ya_enviados:
            print(f"  [OMITIDO YA ENVIADO] {nurej} ({etiqueta})")
            continue
        if not pdf_p.is_file():
            print(f"  [FALTA PDF] {pdf_p}", file=sys.stderr)
            continue
        pendientes.append((clave, nurej, tipo, etiqueta, pdf_p, fb_id, fb_kw))

    # Añadir también los 2 Arrimes Sobrevinientes firmados de Magistratura (10215025 -> JD 2° y 10214583 -> JD 1° / Sala Disc.)
    extras_magis = [
        ("10215025__ARRIME_SOBREVINIENTE_J3_26NOV", "10215025", "DISCIPLINARIO", "Magis_TD39_Arrime_J3",
         OUT_FIRMADOS / "FIRMADO_ENVIAR_AL_JUZGADO_DISCIPLINARIO_2_CHUQUISACA__NUREJ_10215025_TD_39_2026__ARRIME_SOBREVINIENTE_ULTIMOS_ACTUADOS_JUZGADO_3_26_NOV_2026_A4.pdf",
         "18269002", r"^JUZGADO\s+DISCIPLINARIO\s+2(?:\.|\b)"),
        ("10214583__ARRIME_SOBREVINIENTE_FS179_26NOV", "10214583", "DISCIPLINARIO", "Magis_Exp45_Arrime_Fs179",
         OUT_FIRMADOS / "FIRMADO_ENVIAR_A_LA_SALA_DISCIPLINARIA_CONSEJO_DE_LA_MAGISTRATURA__NUREJ_10214583_EXP_45_2026__ARRIME_SOBREVINIENTE_DESDE_FOJA_179_26_NOV_2026_A4.pdf",
         "18269001", r"^JUZGADO\s+DISCIPLINARIO\s+1(?:\.|\b)"),
    ]
    for cl_m, nu_m, ti_m, et_m, pf_m, fbi_m, fbk_m in extras_magis:
        if cl_m not in ya_enviados and pf_m.is_file():
            pendientes.append((cl_m, nu_m, ti_m, et_m, pf_m, fbi_m, fbk_m))

    if not pendientes:
        print("Todos los 18 apersonamientos ya figuran enviados en envios_unicos.")
        conn.close()
        return 0

    resultados = []
    with sync_playwright() as pw:
        subprocess.run(["osascript", "-e", 'tell application "Google Chrome" to activate'], check=False)
        browser = conectar_cdp_paciente(pw, timeout_ms=300000)
        sirej_tabs = [
            pg for ctx in browser.contexts for pg in ctx.pages
            if "sirej.organojudicial.gob.bo/admin" in pg.url
        ]
        if not sirej_tabs:
            raise RuntimeError("Abra https://sirej.organojudicial.gob.bo/admin autenticado en Chrome.")

        page = sirej_tabs[-1]
        page.bring_to_front()
        page.mouse.move(5, 5)
        cdp = page.context.new_cdp_session(page)
        cdp.send("Page.enable")

        xhr_seen = []

        def log_xhr(resp):
            if ("wssirej" in resp.url.lower() or "oj.gob.bo" in resp.url.lower()) and resp.request.resource_type in ("xhr", "fetch"):
                try:
                    b = resp.json()
                except Exception:
                    b = "<non-json>"
                xhr_seen.append({"method": resp.request.method, "url": resp.url, "status": resp.status, "body": b})

        page.on("response", log_xhr)

        for idx_item, (clave, nurej, _tipo, etiqueta, pdf_p, fb_id, fb_kw) in enumerate(pendientes, start=1):
            print(f"\n>>> [{idx_item}/{len(pendientes)}] SUBIENDO APERSONAMIENTO NUREJ {nurej} ({etiqueta})...", flush=True)
            limpiar_capas_mui(page)

            # 1) Poner el NUREJ en la barra superior (#full-width-tab-0 -> #tfnurej) para que el encabezado muestre el NUREJ exacto
            page.locator("#full-width-tab-0").first.click(force=True)
            time.sleep(0.35)
            ctop = page.locator("#tfnurej").first
            ctop.click(force=True)
            page.keyboard.press("Meta+A")
            page.keyboard.press("Backspace")
            ctop.type(nurej, delay=45)
            page.evaluate("""(v) => {
                const el = document.getElementById('tfnurej');
                if (!el) return;
                const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value')?.set;
                const prev = el.value;
                if (setter) setter.call(el, v); else el.value = v;
                if (el._valueTracker) el._valueTracker.setValue(prev === v ? '' : prev);
                el.dispatchEvent(new Event('input', { bubbles: true }));
                el.dispatchEvent(new Event('change', { bubbles: true }));
            }""", nurej)
            time.sleep(0.3)

            # 2) Ir a ARCHIVO (#full-width-tab-4) y correr BUSQUEDA ARCHIVO con Chuquisaca + NUREJ (o NUREJ base si tiene guion y no devuelve fila)
            page.locator("#full-width-tab-4").first.click(force=True)
            time.sleep(0.9)
            cerrar_menu_mui_seguro(page)

            page.evaluate("""() => {
                const p4 = document.getElementById('full-width-tabpanel-4');
                if (!p4) return;
                Array.from(p4.querySelectorAll('.MuiSelect-root')).forEach((el, idx) => {
                    el.setAttribute('data-agy-sel', String(idx));
                });
            }""")

            asegurar_distrito_chuquisaca(page, "#full-width-tabpanel-4 [data-agy-sel='0']")
            time.sleep(0.4)

            inp_arch = page.locator("#full-width-tabpanel-4 #tfnurej")
            unidad_detectada = ""
            for nurej_query in ([nurej, nurej.split("-")[0]] if "-" in nurej else [nurej]):
                if inp_arch.count() > 0:
                    inp_arch.first.click(force=True)
                    page.keyboard.press("Meta+A")
                    page.keyboard.press("Backspace")
                    inp_arch.first.type(nurej_query, delay=40)
                    time.sleep(0.2)
                    btn_ba = page.locator("#full-width-tabpanel-4 button").filter(has_text="BUSQUEDA ARCHIVO")
                    if btn_ba.count() > 0:
                        btn_ba.first.click(force=True)
                        time.sleep(1.5)
                    cerrar_menu_mui_seguro(page)
                    unidad_detectada = page.evaluate("""() => {
                        const rows = Array.from(document.querySelectorAll('#full-width-tabpanel-4 table tr'));
                        const r = rows.find(tr => {
                            const cells = tr.querySelectorAll(':scope > td, :scope > th');
                            return cells.length === 2 && (cells[0].innerText || '').trim() === 'Unidad Actual';
                        });
                        if (!r) return '';
                        const tds = r.querySelectorAll(':scope > td, :scope > th');
                        return tds.length === 2 ? (tds[1].innerText || '').trim() : '';
                    }""")
                    if unidad_detectada:
                        if nurej_query != nurej:
                            inp_arch.first.click(force=True)
                            page.keyboard.press("Meta+A")
                            page.keyboard.press("Backspace")
                            inp_arch.first.type(nurej, delay=35)
                        break

            print(f"    • Unidad Actual detectada en BUSQUEDA ARCHIVO: '{unidad_detectada}' (regex_fb='{fb_kw}')", flush=True)

            # Re-etiquetar selects tras renderizado
            page.evaluate("""() => {
                const p4 = document.getElementById('full-width-tabpanel-4');
                if (!p4) return;
                Array.from(p4.querySelectorAll('.MuiSelect-root')).forEach((el, idx) => {
                    el.setAttribute('data-agy-sel', String(idx));
                });
            }""")

            ok_dist = asegurar_distrito_chuquisaca(page, "#full-width-tabpanel-4 [data-agy-sel='1']")
            if not ok_dist:
                raise RuntimeError(f"No se pudo seleccionar Chuquisaca en NUREJ {nurej}")
            time.sleep(0.8)

            page.evaluate("""() => {
                const p4 = document.getElementById('full-width-tabpanel-4');
                if (!p4) return;
                Array.from(p4.querySelectorAll('.MuiSelect-root')).forEach((el, idx) => {
                    el.setAttribute('data-agy-sel', String(idx));
                });
            }""")

            ok_uni, uni_val, uni_txt, uni_all = seleccionar_unidad_archivo_exacta(
                page,
                "#full-width-tabpanel-4 [data-agy-sel='2']",
                unidad_detectada=unidad_detectada,
                fb_id=fb_id,
                fb_regex=fb_kw,
            )
            print(f"    • Paso 1 Unidad elegida: ok={ok_uni} | {uni_val} -> '{uni_txt}'", flush=True)
            if not ok_uni:
                muestra = [it for it in uni_all if any(w in it["txt"].upper() for w in ("CIVIL", "FAMILIA", "TRAB", "DISC", "SALA"))][:15]
                print(f"    [AVISO] No se encontró unidad para {nurej}; muestra={muestra}", flush=True)
                continue

            fc = page.locator("#full-width-tabpanel-4 #filechooser")
            if fc.count() == 0:
                fc = page.locator("#full-width-tabpanel-4 input[type='file']")
            fc.first.set_input_files(str(pdf_p))
            time.sleep(1.2)

            limpiar_capas_mui(page)
            bt1 = page.locator("#full-width-tabpanel-4 #bt1")
            bt1.first.scroll_into_view_if_needed()
            if bt1.first.is_disabled():
                print(f"    [AVISO] #bt1 deshabilitado en {nurej}; se salta.", flush=True)
                continue

            xhr_before = len(xhr_seen)
            bt1.first.click(force=True)

            cargo_num = ""
            t0 = time.time()
            while (time.time() - t0) < 60.0:
                for x in xhr_seen[xhr_before:]:
                    if "/ac/" in x["url"] and x["method"] == "POST" and x["status"] == 200:
                        cargo_num = str(x["body"]).strip()
                if cargo_num:
                    time.sleep(2.2)
                    break
                time.sleep(0.6)

            bt2 = page.locator("#full-width-tabpanel-4 #bt2")
            if bt2.count() > 0 and not bt2.first.is_disabled():
                bt2.first.click(force=True)
                time.sleep(1.8)

            page.mouse.move(5, 5)
            time.sleep(0.3)

            ts = now_slug()
            cargo_a4 = CARGOS_OUT / f"CARGO_SIREJ_APERSONAMIENTO_{nurej}_{etiqueta}_{cargo_num or ts}_A4.pdf"
            raw_b = cdp_pdf_oficio(cdp)
            a4_b = pdf_primera_pagina_a4_gris(raw_b, cargo_a4)

            for dst in (ROJA_CARGOS, DRIVE_SYNC, RED_SUBDIR):
                dst.mkdir(parents=True, exist_ok=True)
                (dst / cargo_a4.name).write_bytes(a4_b)

            ahora = now_iso()
            conn.execute(
                "INSERT OR REPLACE INTO envios_unicos (nurej, pdf_enviado, sha256_pdf, fecha_envio, cargo_pdf, sha256_cargo) VALUES (?, ?, ?, ?, ?, ?)",
                (clave, pdf_p.name, sha256_file(pdf_p), ahora, cargo_a4.name, sha256_bytes(a4_b)),
            )
            conn.execute(
                "UPDATE procesos SET estado='APERSONADO_POR_ARCHIVO', cargo_archivo=?, ultima_revision=? WHERE nurej=?",
                (f"{cargo_a4.name} ({cargo_num})", ahora, nurej),
            )
            conn.commit()

            print(f"    ✓ SUBIDO OK: NUREJ {nurej} -> {uni_txt} ({uni_val}) | Cargo SIREJ-WEB: {cargo_num}", flush=True)
            resultados.append({
                "nurej": nurej,
                "etiqueta": etiqueta,
                "unidad_actual_busqueda": unidad_detectada,
                "unidad_destino": f"{uni_val} -> {uni_txt}",
                "cargo_sirej_web": cargo_num,
                "comprobante_a4": str(cargo_a4),
                "fecha_hora": ahora,
            })

            if idx_item < len(pendientes):
                time.sleep(2.2)

        page.remove_listener("response", log_xhr)

    conn.close()
    res_json = CARGOS_OUT / f"BITACORA_18_APERSONAMIENTOS_{now_slug()}.json"
    res_json.write_text(json.dumps(resultados, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"\n=== LOTE COMPLETADO: {len(resultados)}/{len(pendientes)} CAUSAS APERSONADAS EN SIREJ REACT ===")
    print(f"Bitácora: {res_json}")
    return 0


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--generar", action="store_true")
    ap.add_argument("--subir", action="store_true")
    args = ap.parse_args()

    if args.generar:
        generar_todos_los_pdfs()
    if args.subir:
        return subir_lote_en_sirej()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
