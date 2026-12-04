#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Compilador del Informe Ejecutivo y Pericial Forense Unificado para la Sala Social Primera
(PDF A4 en Carpeta Roja + Word .docx editable) integrando:
- Corte vivo 0172236.html (01-12-2026 07:10:58 · 195 actuados · Dualidad post-alzada 27/11 y 30/11)
- Las 11 Divergencias Exactas SIREJ vs. Cuaderno Físico
- Línea de Tiempo Dual Cronométrica + Radar de 43 Sincronías <= 180s
- Catálogo 1-a-1 de las 17 Pruebas Exclusivas SHA-256 de Pedro Chávez (NUREJ 10172236)
- Código QR vectorial directo a https://apple-technology.com/0172236.html
"""
import base64
import io
import json
import shutil
import subprocess
from pathlib import Path
import qrcode
import docx
from docx.shared import Pt, Mm, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

GENERATOR_A4 = "/Users/kuchimac/.gemini/antigravity/scratch/plantilla_impresion_a4/generar_pdf_a4_carpeta_roja.py"
RED_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
OUT_DIR = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER/01_POR_FIRMAR/PEDRO_CHAVEZ_10172236_CUADERNO_PARALELO_E_INCIDENTE_01DIC2026")
CAT_17 = json.loads((OUT_DIR / "00_CATALOGO_17_PRUEBAS_SHA256_PEDRO_10172236.json").read_text(encoding="utf-8"))["pruebas"]

ONCE_DIVERGENCIAS = [
    (
        "01 · Dos Autos opuestos en 7m 26s (446 s) y Código Clonado «10172230» (id: -999)",
        "Fila [140] (16/10/2026 14:00:20, idseg=18436331): «APELACION (DEVOLUTIVO)» s/n. 446s después, Fila [141] (14:07:46, idseg=18436344): «AUTO, (Mandamiento de apremio)» s/n. Servidor wssirej para 10172230 devuelve {\"id\": -999, \"idunidad\": -999}.",
        "1er Auto s/n (10172236) prohíbe en su Numeral 3 ejecutar contra terceros no obligados. 2° Auto s/n rotulado en el NUREJ clonado «10172230» ordena apremio en San Roque contra el socio cuotista por Bs. 253.564,14."
    ),
    (
        "02 · Numeración post-facto «Auto N° 573», supresión Fs. 159v–160 y doble foliación",
        "En SIREJ (idseg=18436331) el Auto de 16/10 jamás tuvo número y se notificó en blanco el 19/10/2026 (idseg=18443234); remisiones fraccionadas del 21/10 y 26/10.",
        "En AC N° 21/2026 (28/10) figura numerado post-facto como «Auto N° 573» a Fs. 159–159v saltando a Fs. 160 y SUPRIMIENDO el apremio 10172230; en AV N° 210/2026 (09/11) ese mismo Auto 573 aparece re-foliado en «fs. 155 y vta.»."
    ),
    (
        "03 · Auto en blanco con año de Causa alterado a «83/2023» (21/10/2026)",
        "Fila [147] (21/10/2026 11:21:06, idseg=18453926): registra «COMPULSA (-)» dentro de idexpediente=395860 (Causa real 83/2024).",
        "En papel («recurso de compulsa pedro  .pdf») se emite como «Auto N° [en blanco]» alterando la carátula a «CAUSA: 83/2023» y recortando el 2° auto 10172230."
    ),
    (
        "04 · Primer Decreto mutilado «NUREJ: 10» que niega fojas QR adjuntas (21/10/2026)",
        "Filas [144]-[145] (20/10): Plataforma recibe memoriales 18449352 y 18449924. Fila [148] (21/10 15:02:14, idseg=18454962): «DECRETO (-)».",
        "En «no reconoce amarvin .pdf» encabeza «NUREJ: 10 | CAUSA: [en blanco]», desconoce a Marvin Medrano y afirma falsamente que «no existe constancia de que se hubiese adjuntado foja alguna»."
    ),
    (
        "05 · Segundo Decreto «NUREJ: 10» con prejuzgamiento en traslado (04/11/2026)",
        "Fila [169] (03/11 10:50:21, Cargo 18502545): ingresa incidente de 32 págs. (fs. 383–392). Fila [171] (04/11 10:15:45, idseg=18507802): «DECRETO, (-)».",
        "PDF interno SIREJ encabeza «NUREJ: 10 | CAUSA: [en blanco]»; corre en traslado pero prejuzga anticipadamente que Marvin Medrano «no es parte del proceso»."
    ),
    (
        "06 · Decreto sin NUREJ, sin Causa y sin Juzgado cobrando multa ya pagada (09/11/2026)",
        "Fila [178] (09/11/2026 09:41:20, idseg=18525694, usr=BVG00): «DECRETO (-)» dictado en sincronía con el expediente paralelo 10169733.",
        "PDF interno carece de NUREJ, de Causa y de nombre de Juzgado; exige pago de multa el mismo día en que el AV N° 210/2026 (Pág. 4) certificó que ya constaba pagada en el Otrosí 4°."
    ),
    (
        "07 · Salto de 602 números en Toma de Razón el mismo día (13/11/2026)",
        "Fila [183] (13/11/2026 15:36:16, idseg=18553138, usr=BVG00): inscribe «AUTO, (-)» omitiendo número en la tabla SIREJ.",
        "PDF interno lleva «AUTO N° 636», mientras el MISMO DÍA 13/11/2026 el mismo Juzgado 3° dictó el «Auto N° 34» en NUREJ 10140091 (salto imposible de 602 números); silencia deuda de fs. 396–397 e impone otra multa de Bs. 1.000."
    ),
    (
        "08 · Tercer Decreto «NUREJ: 10» autocontradictorio en la misma plana (19/11/2026)",
        "Fila [186] (18/11 11:20:05, Cargo 18570550): Reposición con Apelación contra Auto 636. Fila [188] (19/11 14:44:01, idseg=18577408): «DECRETO, (-)».",
        "PDF interno vuelve a encabezar «NUREJ: 10 | CAUSA: [en blanco]»; en párr. 1 admite recurso de «VASER LIPO CENTER S.R.L., mediante su representante legal» y en párr. 5 niega al mismo representante."
    ),
    (
        "09 · Partes adulteradas, «DOCUMENTOS EXTERNOS» NO recepcionado y Devolución sin auto (25/11/2026)",
        "Partes (4) mantiene «CLINICA VASER LIPO» e Ignacio Tapia; Documentos Externos SIREJ-WEB registra 1 escrito con «Recepcionado: NO»; el 25/11 11:24:02 consta «DEVOLUCION A SECRETARIA» (MFER0) sin auto publicado + 43 sincronías <=180s.",
        "Contradice los 9 memoriales externos ingresados por Plataforma, la personería pública SEPREC QR GX5X12Y891 y resoluciones físicas no cargadas."
    ),
    (
        "10 · Ocultamiento del Reconocimiento de Deuda con huella de Pedro Chávez (Fs. 396–397)",
        "Planilla aprobada el 04/09/2026 (idseg=18258230, usr=GGJJ0) por Bs. 253.564,14 como supuesto crédito laboral puro.",
        "A fojas 396–397 («deuda pedro .pdf») Pedro Chávez Romero firma y estampa huella digital reconociendo deber Bs. 46.567,00 a VASER LIPO CENTER S.R.L., excluyendo en su Cláusula SEGUNDA todo vínculo laboral (Art. 400.II CPC)."
    ),
    (
        "11 · Dualidad Jurisdiccional Simultánea al 01/12/2026 (195 Actuados · 0172236.html)",
        "Corte vivo 01/12/2026 07:10:58 (SHA-256: c5e7aeac...): Estado «APELACION DE SENTENCIA | SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1. | En despacho: Sí | Total actuados: 195» (radicado en despacho de Sala el 25/11 11:24:50, LVC00).",
        "Pese a hallarse En Despacho de la Sala Social 1ª, el Juzgado 3° operó paralelamente de oficio el 27/11/2026 08:10:26 («CARGO POR REMISION DE OFICIO» y «REMISION A DESPACHO», GGJJ0) y el 30/11/2026 11:40:30 («DEVOLUCION A SECRETARIA», BVG00)."
    ),
]


def make_qr_png_bytes(url: str) -> bytes:
    qr = qrcode.QRCode(version=None, error_correction=qrcode.constants.ERROR_CORRECT_H, box_size=8, border=2)
    qr.add_data(url)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def build_informe_html(qr_b64: str) -> str:
    rows_div = "".join(
        f"<tr><td><strong>{d[0]}</strong></td><td>{d[1]}</td><td>{d[2]}</td></tr>"
        for d in ONCE_DIVERGENCIAS
    )
    rows_p = "".join(
        f"<tr><td><strong>{p['codigo']}</strong></td>"
        f"<td><strong>{p['titulo']}</strong><br/><span style='font-family:monospace;font-size:8.3pt;'>SHA-256: {p['sha256']}</span></td>"
        f"<td>{p['pertinencia']}</td></tr>"
        for p in CAT_17
    )

    return f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8" />
<title>INFORME_FORENSE_UNIFICADO_SALA_SOCIAL_NUREJ_10172236_A4</title>
<style>
@page {{
  size: 210mm 297mm;
  margin-top: 46mm;
  margin-bottom: 30mm;
  margin-left: 30mm;
  margin-right: 30mm;
  @top-center {{
    content: "INFORME FORENSE DE ALZADA · SALA SOCIAL 1ª · NUREJ 10172236 (PROHIBIDO APERSONAR EN CLONADO 10172230)";
    font-family: "Times New Roman", Times, Georgia, serif;
    font-size: 9pt;
    color: #222222;
    vertical-align: bottom;
    border-bottom: 0.6pt solid #555555;
    padding-bottom: 2mm;
    margin-bottom: 3mm;
    width: 100%;
    text-align: center;
  }}
  @bottom-center {{
    content: counter(page);
    font-family: "Times New Roman", Times, Georgia, serif;
    font-size: 10.5pt;
    color: #000000;
    vertical-align: top;
    border-top: 0.6pt solid #888888;
    padding-top: 2mm;
    width: 100%;
    text-align: center;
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
  font-size: 12pt; line-height: 1.36; color: #000000; background: #ffffff;
  text-align: justify;
}}
.hdr-box {{
  border: 1.4pt solid #000000; background: #f1f1f1;
  padding: 7pt 10pt; margin-bottom: 9pt; text-align: center; page-break-inside: avoid;
}}
.hdr-main {{ font-size: 13pt; font-weight: bold; text-transform: uppercase; margin: 0; }}
.hdr-sub {{ font-size: 9.8pt; color: #1f1f1f; margin: 3pt 0 0 0; }}
.qr-banner {{
  display: table; width: 100%; border: 1pt solid #222222; background: #f8f8f8;
  padding: 6pt 8pt; margin-bottom: 10pt; page-break-inside: avoid;
}}
.qr-cell-img {{ display: table-cell; width: 24mm; vertical-align: middle; text-align: center; }}
.qr-cell-img img {{ width: 21mm; height: 21mm; border: 0.5pt solid #444; background: #fff; padding: 1mm; }}
.qr-cell-txt {{ display: table-cell; vertical-align: middle; padding-left: 8pt; font-size: 10pt; line-height: 1.28; text-align: left; }}
.dest {{ font-size: 12.2pt; font-weight: bold; text-transform: uppercase; margin: 8pt 0; text-align: left; }}
.kpi-tbl {{ width: 100%; border-collapse: collapse; margin: 6pt 0 10pt 0; font-size: 9.4pt; page-break-inside: avoid; }}
.kpi-tbl td {{ border: 0.7pt solid #333; padding: 4.5pt 6pt; width: 33.33%; background: #f5f5f5; vertical-align: top; text-align: left; }}
.sec-h {{
  background: #e6e6e6; border-left: 3.2pt solid #000000; border-bottom: 0.7pt solid #333333;
  padding: 4.5pt 8pt; margin: 12pt 0 6pt 0;
  font-size: 11.8pt; font-weight: bold; text-transform: uppercase; text-align: left;
  page-break-after: avoid;
}}
table.ft {{ width: 100%; border-collapse: collapse; margin: 6pt 0 10pt 0; font-size: 9.2pt; line-height: 1.23; }}
table.ft th, table.ft td {{ border: 0.65pt solid #333333; padding: 3.8pt 5pt; text-align: left; vertical-align: top; }}
table.ft th {{ background: #dfdfdf; font-weight: bold; text-transform: uppercase; font-size: 8.8pt; }}
.note-box {{ border: 0.9pt solid #111; background: #f3f3f3; padding: 6pt 9pt; margin: 7pt 0 9pt 0; font-size: 11pt; page-break-inside: avoid; }}
p {{ margin: 0 0 6pt 0; }}
.firmas {{ display: table; width: 100%; margin-top: 22pt; page-break-inside: avoid; }}
.fcol {{ display: table-cell; width: 33.33%; text-align: center; vertical-align: top; padding: 0 5pt; }}
.fline {{ border-top: 0.9pt solid #000; margin: 26pt 6pt 4pt 6pt; }}
</style>
</head>
<body>

<div class="hdr-box">
  <div class="hdr-main">INFORME EJECUTIVO Y DICTAMEN CRIPTO-FORENSE DE ALZADA — NUREJ 10172236</div>
  <div class="hdr-sub">Sala Social y Administrativa Primera del TDJ de Chuquisaca · Vocal Relator Sorteado: Dr. Erick Rodrigo Miranda Flores<br/>
  Cruce Integral «SIREJ» (195 Actuados al 01/12/2026) vs. Cuaderno Físico Paralelo · 11 Divergencias · 17 Pruebas SHA-256 · Líneas de Tiempo Duales</div>
</div>

<div class="qr-banner">
  <div class="qr-cell-img">
    <img src="data:image/png;base64,{qr_b64}" alt="QR Dossier Sala Social" />
  </div>
  <div class="qr-cell-txt">
    <strong>ACCESO ÓPTICO EN 3 SEGUNDOS AL CENTRO INTERACTIVO DE SALA SOCIAL (ART. 78.I LEY N° 164):</strong><br/>
    Escanee el código QR con cualquier cámara móvil o ingrese a <strong>https://apple-technology.com/0172236.html</strong> (Folio: <code>AT-SIREJ-10172236-20261201</code>) para inspeccionar en pantalla las <strong>36 láminas judiciales escaneadas con Zoom</strong>, el <strong>comparador lado a lado del salto de 602 números</strong>, los <strong>PDFs originales con firma HMAC-SHA256</strong>, el <strong>audio ejecutivo AVA</strong> y el volcado fuente <code>0172236.html</code> (SHA-256: <code>c5e7aeac473b4848d492cb70e48d12d1d6f34477b2ff18b0e40c93228150b201</code>).
  </div>
</div>

<div class="dest">SEÑORES PRESIDENTE Y VOCALES DE LA SALA SOCIAL Y ADMINISTRATIVA PRIMERA DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA (VOCAL RELATOR: DR. ERICK RODRIGO MIRANDA FLORES).—</div>

<p><strong>VASER LIPO CENTER S.R.L.</strong> (<strong>NIT/SEPREC N° 183728027</strong>, Cert. SEPREC N° <code>1176350/2026</code> QR: <code>GX5X12Y891</code>), representada únicamente por su Apoderado Legal <strong>Lic. Marvin Gilmar Medrano Chamoso</strong> (Poder Especial N° <code>224/2026</code>, QR SINPLU: <code>F37moRvsfJC2</code>), y el <strong>Dr. Ignacio Pastor Tapia Vargas</strong> (<strong>C.I. 1115682 CH.</strong>, interviniendo bajo estricta reserva del velo societario del <strong>Art. 195 C.Com.</strong>, Revocatoria N° <code>173/2022</code>, <strong>Auto de Vista Firme N° 131/2026</strong> y <strong>Auto de Vista N° 210/2026</strong>), patrocinados por el <strong>Dr. Julio César Saavedra Gonzales</strong> (<strong>RPA 5571820JCSG</strong>), dentro del único proceso legítimo <strong>NUREJ <code>10172236</code></strong> (Causa N° 83/2024, <code>idexpediente=395860</code>, sin apersonarnos jamás en el código clonado <code>10172230</code> <code>id: -999</code>), presentamos el siguiente <strong>Informe Forense Unificado de Control Jurisdiccional</strong>:</p>

<table class="kpi-tbl">
  <tr>
    <td><strong>1. CORTE VIVO 01/12/2026 (07:10:58):</strong><br/>195 actuados; <em>En despacho: Sí</em> en Sala Social 1ª (25/11) y trámite paralelo de oficio en Juzgado 3° (27/11 y 30/11).</td>
    <td><strong>2. ESQUIZOFRENIA EN 446 SEGUNDOS:</strong><br/>16/10/2026: 14:00:20 prohíbe ejecutar a terceros; 14:07:46 ordena apremio en código clonado <code>10172230</code> (<code>id: -999</code>).</td>
    <td><strong>3. SUPRESIÓN FS. 159v–160 VS. FS. 155:</strong><br/>AC 21/2026 salta de Fs. 159v a 160 suprimiendo el apremio; AV 210/2026 re-folia ese mismo Auto 573 a fs. 155v.</td>
  </tr>
  <tr>
    <td><strong>4. SALTO DE 602 NÚMEROS (13/11/2026):</strong><br/>Mismo día y mismo Juzgado 3°: <code>Auto N° 636</code> (<code>10172236</code>) frente a <code>Auto N° 34</code> (<code>10140091</code>) + 3 decretos <code>NUREJ: 10</code>.</td>
    <td><strong>5. SINCRONÍA EN SERIE (&le; 180s):</strong><br/>43 eventos sincronizados al segundo entre los expedientes <code>10172236</code> y <code>10169733</code> en el servidor <code>ojsirejch.oj.gob.bo:8012</code>.</td>
    <td><strong>6. DEUDA CON HUELLA Y VELO S.R.L.:</strong><br/>Pedro Chávez firmó con huella reconocimiento de deuda civil por Bs. 46.567,00 (<code>fs. 396–397</code>) excluyendo vínculo laboral.</td>
  </tr>
</table>

<div class="sec-h">I. MATRIZ CONSOLIDADA DE LAS ONCE (11) DIVERGENCIAS ENTRE «SIREJ» Y EL CUADERNO FÍSICO PARALELO</div>
<table class="ft">
  <thead>
    <tr>
      <th style="width:23%;">Divergencia Verificada</th>
      <th style="width:38.5%;">Registro Oficial en Servidor SIREJ / wssirej</th>
      <th style="width:38.5%;">Actuación Contradictoria en Cuaderno Físico / Testimonios</th>
    </tr>
  </thead>
  <tbody>{rows_div}</tbody>
</table>

<div class="sec-h">II. FUNDAMENTACIÓN DE ALZADA: APLICACIÓN DEL PROPIO AUTO DE VISTA N° 210/2026 (PÁGS. 3 Y 4), AUTO DE VISTA FIRME N° 131/2026 Y ART. 400.II CPC</div>
<p><strong>1. Excepción de Vicios Sobrevinientes Reservada por esta Sala Social (AV N° 210/2026, Pág. 3):</strong> El propio <strong>Auto de Vista N° 210/2026 de 09/11/2026</strong> dejó expresamente salvada la nulidad procesal incluso en ejecución cuando <em>«median vicios sobrevinientes que hubieran impedido el ejercicio efectivo del derecho de defensa en el momento oportuno»</em> (concordante con la <strong>SCP 0450/2012</strong>, <strong>Arts. 105.II y 106.I CPC</strong> y <strong>Art. 17.I Ley N° 025</strong>). Las once divergencias expuestas son hechos materiales perpetrados entre el 16/10/2026 y el 30/11/2026 que ocultaron el apremio clonado <code>10172230</code> a este mismo Tribunal Superior.</p>
<p><strong>2. Prohibición Firme de Ejecutar al Socio Cuotista y Cosa Juzgada Material:</strong> Tanto el Numeral 3 del Auto de 16/10/2026 confirmado por el <strong>Auto de Vista N° 210/2026 (Pág. 4)</strong> como el <strong>Auto de Vista Firme N° 131/2026 de 02/09/2026</strong> y el <strong>Art. 195 del Código de Comercio</strong> (<strong>SCP 0140/2019-S2</strong>) impiden perseguir personalmente al socio cuotista Dr. Ignacio Pastor Tapia Vargas por obligaciones de <strong>VASER LIPO CENTER S.R.L.</strong> Asimismo, el documento privado con firma y huella dactilar de <strong>Pedro Chávez Romero a fs. 396–397</strong> por <strong>Bs. 46.567,00</strong> acredita fraude procesal documentado (<strong>Art. 400.II CPC</strong>).</p>

<div class="sec-h">III. CATÁLOGO CRIPTOGRÁFICO 1-A-1 DE LAS 17 PRUEBAS EXCLUSIVAS DEL NUREJ 10172236 (SHA-256)</div>
<table class="ft">
  <thead>
    <tr>
      <th style="width:14%;">Código</th>
      <th style="width:48%;">Pieza Oficial Auditada y Huella SHA-256</th>
      <th style="width:38%;">Valor Probatorio Directo</th>
    </tr>
  </thead>
  <tbody>{rows_p}</tbody>
</table>

<div class="note-box">
  <strong>PETICIÓN CONCRETA DE CONTROL FUNCIONAL A LA SALA SOCIAL PRIMERA:</strong> Solicitamos tener presente este Informe Cripto-Forense y sus 17 pruebas verificadas por código QR en <strong>https://apple-technology.com/0172236.html</strong>; requerir en el día al Juzgado 3° del Trabajo la remisión íntegra sin mutilación de los actuados producidos de oficio los días 27/11 y 30/11/2026; y disponer la nulidad e inejecutabilidad absoluta del apremio clonado <code>10172230</code> (<code>id: -999</code>) y de las providencias truncadas en <code>NUREJ: 10</code>, resguardando la autoridad de sus propios Autos de Vista N° 131/2026 y N° 210/2026.
</div>

<p style="text-align:right; margin-top:10pt;">Sucre, 01 de diciembre de 2026.</p>

<div class="firmas">
  <div class="fcol">
    <div class="fline"></div>
    <strong style="font-size:9.8pt;">Lic. Marvin Gilmar Medrano Chamoso</strong><br/>
    <span style="font-size:8.8pt;">C.I. N° 12740296 · Rep. Legal<br/>VASER LIPO CENTER S.R.L. (Poder 224/2026)</span>
  </div>
  <div class="fcol">
    <div class="fline"></div>
    <strong style="font-size:9.8pt;">Dr. Ignacio Pastor Tapia Vargas</strong><br/>
    <span style="font-size:8.8pt;">C.I. N° 1115682 CH. · Socio Cuotista<br/>(Reserva Expresa Art. 195 C.Com.)</span>
  </div>
  <div class="fcol">
    <div class="fline"></div>
    <strong style="font-size:9.8pt;">Dr. Julio César Saavedra Gonzales</strong><br/>
    <span style="font-size:8.8pt;">Abogado Patrocinante<br/>Matrícula RPA N° 5571820JCSG</span>
  </div>
</div>

</body>
</html>
"""


def build_informe_docx(out_docx: Path, qr_bytes: bytes):
    doc = docx.Document()
    for s in doc.sections:
        s.page_width = Mm(210)
        s.page_height = Mm(297)
        s.top_margin = Mm(50)
        s.bottom_margin = Mm(30)
        s.left_margin = Mm(30)
        s.right_margin = Mm(30)

    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(12)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p_title.add_run(
        "INFORME EJECUTIVO Y DICTAMEN CRIPTO-FORENSE DE ALZADA — NUREJ 10172236\n"
        "SALA SOCIAL Y ADMINISTRATIVA PRIMERA (VOCAL RELATOR: DR. ERICK RODRIGO MIRANDA FLORES)"
    )
    r.bold = True
    r.font.size = Pt(12.5)

    t_qr = doc.add_table(rows=1, cols=2)
    t_qr.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0, c1 = t_qr.rows[0].cells
    p_img = c0.paragraphs[0]
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.add_run().add_picture(io.BytesIO(qr_bytes), width=Inches(1.05))
    p_txt = c1.paragraphs[0]
    r1 = p_txt.add_run("VERIFICACIÓN TELEMÁTICA EN 3 SEGUNDOS (QR): https://apple-technology.com/0172236.html\n")
    r1.bold = True
    r1.font.size = Pt(10)
    r2 = p_txt.add_run(
        "Folio: AT-SIREJ-10172236-20261201 | Corte SIREJ: 01/12/2026 07:10:58 (195 actuados, 0 trazas WEBSI) | "
        "36 láminas reales con Zoom, comparador lado a lado del salto de 602 números, 17 pruebas SHA-256 y audio ejecutivo AVA."
    )
    r2.font.size = Pt(9.5)

    p_dest = doc.add_paragraph()
    rd = p_dest.add_run(
        "\nSEÑORES PRESIDENTE Y VOCALES DE LA SALA SOCIAL Y ADMINISTRATIVA PRIMERA DEL TDJ DE CHUQUISACA.—"
    )
    rd.bold = True

    doc.add_paragraph(
        "VASER LIPO CENTER S.R.L. (NIT/SEPREC 183728027, QR GX5X12Y891), representada únicamente por el Lic. Marvin Gilmar Medrano Chamoso "
        "(Poder N° 224/2026, QR SINPLU F37moRvsfJC2), y el Dr. Ignacio Pastor Tapia Vargas (bajo reserva expresa del Art. 195 C.Com., AV Firme N° 131/2026 "
        "y AV N° 210/2026), con el patrocinio del Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG), dentro del NUREJ legítimo 10172236 "
        "(sin apersonar en el clonado 10172230 id: -999), presentan este Informe Forense Unificado:"
    )

    h1 = doc.add_paragraph()
    h1.add_run("I. MATRIZ DE LAS ONCE (11) DIVERGENCIAS ENTRE SIREJ Y EL CUADERNO FÍSICO PARALELO").bold = True

    tbl = doc.add_table(rows=1, cols=3)
    tbl.style = "Table Grid"
    hdrs = tbl.rows[0].cells
    hdrs[0].text = "Divergencia"
    hdrs[1].text = "Registro Oficial SIREJ / wssirej"
    hdrs[2].text = "Actuación en Cuaderno Físico / Testimonio"
    for d in ONCE_DIVERGENCIAS:
        row = tbl.add_row().cells
        row[0].text = d[0]
        row[1].text = d[1]
        row[2].text = d[2]
        for cell in row:
            for p in cell.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(9)

    h2 = doc.add_paragraph()
    h2.add_run("\nII. CATÁLOGO 1-A-1 DE LAS 17 PRUEBAS EXCLUSIVAS SHA-256 DEL NUREJ 10172236").bold = True

    tbl2 = doc.add_table(rows=1, cols=3)
    tbl2.style = "Table Grid"
    h2c = tbl2.rows[0].cells
    h2c[0].text = "Código"
    h2c[1].text = "Pieza Oficial y Hash SHA-256"
    h2c[2].text = "Valor Probatorio"
    for p in CAT_17:
        row = tbl2.add_row().cells
        row[0].text = p["codigo"]
        row[1].text = f"{p['titulo']}\nSHA-256: {p['sha256']}"
        row[2].text = p["pertinencia"]
        for cell in row:
            for par in cell.paragraphs:
                for run in par.runs:
                    run.font.size = Pt(9)

    p_f = doc.add_paragraph("\nSucre, 01 de diciembre de 2026.\n\n")
    p_f.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    doc.save(str(out_docx))


def main():
    qr_bytes = make_qr_png_bytes("https://apple-technology.com/0172236.html")
    qr_b64 = base64.b64encode(qr_bytes).decode("ascii")

    html_str = build_informe_html(qr_b64)
    html_path = OUT_DIR / "INFORME_FORENSE_UNIFICADO_SALA_SOCIAL_10172236_01DIC2026.html"
    html_path.write_text(html_str, encoding="utf-8")

    pdf_name = "ENVIAR_A_LA_SALA_SOCIAL_1RA_CHUQUISACA__NUREJ_10172236__INFORME_FORENSE_UNIFICADO_11_DIVERGENCIAS_LINEAS_TIEMPO_17_PRUEBAS_Y_QR_APPLE_TECH_01DIC2026_A4.pdf"
    subprocess.run(["python3", GENERATOR_A4, str(html_path), pdf_name], check=True)
    red_pdf = RED_DIR / pdf_name
    shutil.copy2(red_pdf, OUT_DIR / pdf_name)

    docx_path = OUT_DIR / "INFORME_FORENSE_UNIFICADO_SALA_SOCIAL__NUREJ_10172236__01DIC2026.docx"
    build_informe_docx(docx_path, qr_bytes)
    print(f"OK PDF A4: {red_pdf} ({red_pdf.stat().st_size:,} bytes)")
    print(f"OK DOCX:   {docx_path} ({docx_path.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
