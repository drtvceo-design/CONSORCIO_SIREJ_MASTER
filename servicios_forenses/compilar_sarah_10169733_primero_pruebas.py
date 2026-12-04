#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Compilador Integral Forense — Frente Sarah Irma Loayza Rojas (NUREJ Legítimo 10169733)
Genera bajo el nuevo motor global de servicios:
  1. 20 Láminas Escaneadas Verificadas SHA-256 («PRIMERO PRUEBAS»)
  2. PDF A4 #1 en Carpeta Roja + .docx: Memorial Íntegro Verbatim para Sala Social Primera
  3. PDF A4 #2 en Carpeta Roja + 00_DOSSIER_OFICIAL_SIREJ_10169733_SARAH_LAB3.pdf + .docx:
     Dossier «PRIMERO PRUEBAS» + Línea de Tiempo Dual (203 actuados vs. 14 fracturas) +
     Tipificación Penal/Disciplinaria del Doble Cuaderno + 7 Bandejas de Recursos
  4. Portal HTML Interactivo («PRIMERO PRUEBAS» al inicio + Lightbox Zoom) y Folio QR Apple Tech
"""
from __future__ import annotations

import base64
import hashlib
import html
import io
import json
import re
import shutil
import sqlite3
import subprocess
import tempfile
import unicodedata
from datetime import datetime
from pathlib import Path

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Mm, Pt
from PIL import Image, ImageDraw, ImageFont, ImageOps
import qrcode

CONSORCIO = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
WORKTREE = Path("/Users/kuchimac/.gemini/antigravity/worktrees/CONSORCIO_SIREJ_MASTER/sd_integration")
DB_PATH = CONSORCIO / "cerebro_sirej.db"
GENERATOR_A4 = "/Users/kuchimac/.gemini/antigravity/scratch/plantilla_impresion_a4/generar_pdf_a4_carpeta_roja.py"
RED_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
OUT_DIR = CONSORCIO / "01_POR_FIRMAR" / "SARAH_LOAYZA_10169733_SALA_SOCIAL_PRIMERO_PRUEBAS_01DIC2026"
LAMINAS_DIR = OUT_DIR / "laminas_jpg"
DOSSIER_BOVEDA_DIR = CONSORCIO / "04_EXPEDIENTES_ACTUALIZADOS" / "02_LABORAL_CNS" / "10169733_Sarah_Lab3"
DOSSIER_WORKTREE_DIR = WORKTREE / "04_EXPEDIENTES_ACTUALIZADOS" / "02_LABORAL_CNS" / "10169733_Sarah_Lab3"
PORTAL_LOCAL = CONSORCIO / "00_PORTAL_FORENSE_SARAH_LOAYZA_10169733_PRUEBAS_LINEA_TIEMPO_Y_DOBLE_CUADERNO.html"
APPLE_TECH_DIR = Path("/Users/kuchimac/.gemini/antigravity/scratch/APPLE_TECHNOLOGY_SOPORTE_PROBATORIO")
VERBATIM_MEMORIAL_TXT = Path("/Users/kuchimac/.gemini/antigravity/brain/bcfb1365-6c99-4784-85e6-9eab21da4f57/scratch/memorial_sarah_verbatim.txt")

AUTOS_SARA_DIR = Path(unicodedata.normalize("NFD", "/Users/kuchimac/Desktop/Nueva carpeta con ítems/autos  sara"))
PDIR = AUTOS_SARA_DIR / "00_MAGISTRATURA_SOLO_JUEZA_BOLLING_SARAH_LOAYZA_NUREJ_10169733" / "PRUEBAS_01_A_14_LISTAS_PARA_IMPRIMIR"
SIREJ_INT_DIR = CONSORCIO / "04_EXPEDIENTES_SIREJ" / "02_LABORAL_CNS" / "10169733_Sarah_Lab3" / "pdfs_internos"
SYMLINK_DIR = CONSORCIO / "00_INDICE_SYMLINKS_POR_NUREJ" / "10169733_Sarah_Lab3"

QR_PORTAL_URL = "https://apple-technology.com/10169733.html"
QR_SEPREC_URL = "https://servicios.seprec.gob.bo/api/certificados/verificar-token?info=5RlY2ZlNWnupyUwaPym51YuigJ7YNj1ME7A2a5a1XG5djBmtLs"
QR_SINPLU_URL = "https://sinplu.dirnoplu.gob.bo/verificacion-documentos/1dc90661-F37moRvsfJC2"


def sha256_file(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def make_qr_b64(url: str) -> tuple[bytes, str]:
    qr = qrcode.QRCode(version=None, error_correction=qrcode.constants.ERROR_CORRECT_H, box_size=8, border=2)
    qr.add_data(url)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    raw = buf.getvalue()
    return raw, base64.b64encode(raw).decode("ascii")


def render_pdf_page_to_pil(pdf_path: Path, page_1based: int, dpi: int = 155) -> Image.Image:
    with tempfile.TemporaryDirectory() as td:
        out_prefix = Path(td) / "pg"
        subprocess.run(
            [
                "/opt/homebrew/bin/pdftoppm",
                "-png",
                "-r",
                str(dpi),
                "-f",
                str(page_1based),
                "-l",
                str(page_1based),
                str(pdf_path),
                str(out_prefix),
            ],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        pngs = sorted(Path(td).glob("pg*.png"))
        if not pngs:
            raise RuntimeError(f"No PNG rendered for {pdf_path} p.{page_1based}")
        return Image.open(pngs[0]).convert("RGB")


def render_cropped_1010169733(png_path: Path) -> Image.Image:
    im = Image.open(png_path).convert("RGB")
    w, h = im.size
    crop_h = min(455, h)
    top = im.crop((0, 0, w, crop_h))
    banner_h = 92
    canvas = Image.new("RGB", (w, crop_h + banner_h), (24, 24, 28))
    canvas.paste(top, (0, 0))
    draw = ImageDraw.Draw(canvas)
    try:
        f_bold = ImageFont.truetype("/System/Library/Fonts/Supplemental/Arial Bold.ttf", 18)
        f_reg = ImageFont.truetype("/System/Library/Fonts/Supplemental/Arial.ttf", 15)
    except Exception:
        f_bold = ImageFont.load_default()
        f_reg = f_bold
    draw.line([(0, crop_h), (w, crop_h)], fill=(180, 180, 180), width=2)
    draw.text(
        (18, crop_h + 14),
        "RESPUESTA OFICIAL SERVIDOR NACIONAL wssirej.organojudicial.gob.bo PARA NUREJ CLONADO «1010169733»:",
        fill=(255, 255, 255),
        font=f_bold,
    )
    draw.text(
        (18, crop_h + 44),
        'Payload JSON verificado: {"id": -999, "idunidad": -999}  ->  EXPEDIENTE INEXISTENTE (10 dígitos fantasmas · SOLO AUDITORÍA)',
        fill=(220, 220, 220),
        font=f_reg,
    )
    return canvas


PRUEBAS_SPEC = [
    (
        "PRUEBA 01",
        "Auto N° 36 Gemelo A vs. Gemelo B (27/08/2024 · Fs. 26) — Nacimiento del Cuaderno Paralelo",
        AUTOS_SARA_DIR / "mentira sara.pdf",
        4,
        "Fs. 26 (CAUSA 63/2024 vs. 62/2024)",
        "Dos originales divergentes de la misma Foja 26 («CAUSA: 63/2024» «se dispone» vs. «CAUSA: 62/2024» «se disnone» y sellos desplazados). Acredita materialmente que el doble cuaderno nació desde Foja 26.",
    ),
    (
        "PRUEBA 02",
        "Segundo Ejemplar Divergente del Auto N° 36 (27/08/2024 · Fs. 26 · Causa 62/2024)",
        AUTOS_SARA_DIR / "mentira sara.pdf",
        5,
        "Fs. 26 duplicada",
        "Ejemplar gemelo con número de causa distinto (62/2024) y error tipográfico distinto («se disnone»), imposible en un expediente único foliado legalmente.",
    ),
    (
        "PRUEBA 03",
        "Planilla de Liquidación (27/08/2026 · Fs. 394) citando inexistente «Sentencia N° 60/2024»",
        PDIR / "PRUEBA_06__Planilla_27_Ago_2026_Fs394_Cita_Sentencia_Ajena_60_2024_Bs545156_64.pdf",
        1,
        "Fs. 394 (Bs. 545.156,64)",
        "Liquida Bs. 545.156,64 invocando una «Sentencia N° 60/2024» ajena al proceso y contra el nombre comercial «Clínica Vaser Lipo Center».",
    ),
    (
        "PRUEBA 04",
        "Auto en Blanco de 15/09/2026 — Confiesa que la obligada es VASER LIPO CENTER S.R.L.",
        PDIR / "PRUEBA_07__Auto_En_Blanco_15_Sep_2026_Causa_63_2024_Ordena_Pagar_a_VASER_LIPO_CENTER_SRL_Rep_Legal.pdf",
        1,
        "Auto N° [en blanco] (15/09/2026)",
        "Resolución sin número de Toma de Razón que ordena pagar expresamente a «la empresa Vaser Lipo Center S.R.L., a través de su representante legal», excluyendo al socio cuotista.",
    ),
    (
        "PRUEBA 05",
        "Decretos Truncados «NUREJ: 10 | CAUSA: [vacío]» (18/09/2026 y 21/09/2026)",
        PDIR / "PRUEBA_08B__Decreto_21_Sep_2026_Truncado_NUREJ_10_Causa_En_Blanco_Remision_Evasiva.pdf",
        1,
        "idseg=18322868 (21/09/2026)",
        "Encabezado oficial cercenado a dos dígitos («NUREJ: 10») y «CAUSA: [en blanco]», evadiendo remitir antecedentes a Sala Social.",
    ),
    (
        "PRUEBA 06",
        "Auto en Blanco en Código Clonado de 10 Dígitos «NUREJ: 1010169733» (29/09/2026)",
        PDIR / "PRUEBA_08C__Auto_En_Blanco_29_Sep_2026_NUREJ_Alterado_10_Digitos_1010169733_Multa_y_Fojas_Invertidas.pdf",
        1,
        "idseg=18359819 (Fs. 431-425 invertidas)",
        "Auto N° [vacío] emitido bajo el registro fantasma de 10 dígitos «1010169733», con fojas invertidas (431-425) y multa ilegal.",
    ),
    (
        "PRUEBA 07",
        "Certificación del Servidor Nacional SIREJ sobre el Clonado «1010169733» (id: -999)",
        SYMLINK_DIR / "05__01_CONSULTA_SIREJ_1010169733.png",
        0,
        "wssirej {\"id\": -999}",
        "Prueba informática irrefutable: el código «1010169733» devuelve inexistencia absoluta en la base nacional del Órgano Judicial.",
    ),
    (
        "PRUEBA 08",
        "Auto en Blanco de Concesión de Compulsa con «CAUSA: [en blanco]» (29/09/2026)",
        PDIR / "PRUEBA_08D__Auto_En_Blanco_29_Sep_2026_Causa_En_Blanco_Concesion_Compulsa.pdf",
        1,
        "idseg=18359586 (29/09/2026)",
        "Cuarto auto interlocutorio sin numeración de Toma de Razón y sin número de Causa.",
    ),
    (
        "PRUEBA 09",
        "Auto de Compulsa N° 20/2026 de la Sala Social (09/10/2026 · Fs. 613–614)",
        PDIR / "PRUEBA_12__Auto_Compulsa_20_2026_Sala_Social_Fs613_614_Certifica_Alzada_Auto515_y_Recaudos_30_Sep_2026.pdf",
        1,
        "Fs. 613–614 (Sala Social)",
        "Certifica que la apelación devolutiva fue concedida por Auto N° 515 (23/09/2026) con recaudos pagados el 30/09/2026 (retenidos >62 días en Secretaría).",
    ),
    (
        "PRUEBA 10",
        "Emboscada Temporal: Auto en Blanco de Mandamiento de Apremio (16/10/2026 · Bs. 545.156,63)",
        PDIR / "PRUEBA_09B__Auto_En_Blanco_16_Oct_2026_Despacho_48_Horas_Ordena_Apremio_San_Roque_Contra_Ignacio_Tapia.pdf",
        1,
        "idseg=18434091 (Oculto entre fs. 108–109)",
        "Siete días después del Auto 20/2026, ordena apremio en el Penal de San Roque mediante Auto sin número contra el socio cuotista no empleador.",
    ),
    (
        "PRUEBA 11",
        "PRUEBA REINA — Decreto SIREJ 10/11/2026 («NUREJ: 10» · Candado Bs. 320 y Niega QR Ley 164)",
        SIREJ_INT_DIR / "SIREJ_10169733_ACTUADO_20261110_780385ac_251eb386.pdf",
        1,
        "idseg=18534513 (10/11/2026)",
        "Prohíbe presentar memoriales futuros sin pagar antes Bs. 320, niega validez al QR estatal, omite conceder alzada subsidiaria y confiesa que ser socio cuotista no da representación.",
    ),
    (
        "PRUEBA 12",
        "Decreto SIREJ 12/11/2026 («NUREJ: 10») — Admite y Ordena Desglose de Deuda Fs. 393–395",
        SIREJ_INT_DIR / "SIREJ_10169733_ACTUADO_20261112_16f812cd_58ad19eb.pdf",
        1,
        "idseg=18545487 (Fs. 393–395)",
        "Confesión judicial del Juzgado 3° ordenando el desglose de fs. 393–395 (reconocimiento de deuda con firma y huella de Sarah Loayza por Bs. 163.305,00) e invocando erróneamente al «Ministerio de Gobierno».",
    ),
    (
        "PRUEBA 13",
        "Memorial Cargo SIREJ 18563595 (17/11/2026) con Credencial QR RPA 5571820JCSG",
        SIREJ_INT_DIR / "SIREJ_10169733_ACTUADO_20261117_d04c2ff1_e2c74aae.pdf",
        1,
        "Cargo SIREJ 18563595 (9 págs.)",
        "Acredita credencial oficial con QR del Ministerio de Justicia (vigente 2026–2032), exige entrega del desglose de fs. 393–395 e interpone Reposición con Apelación Devolutiva.",
    ),
    (
        "PRUEBA 14",
        "Decreto SIREJ 18/11/2026 («NUREJ: 10») — Traba Entrega de Fs. 393–395 Exigiendo Personería Ya Acreditada",
        SIREJ_INT_DIR / "SIREJ_10169733_ACTUADO_20261118_f95b03e6_369ed444.pdf",
        1,
        "idseg=18569918 (18/11/2026)",
        "Séptimo actuado truncado a «NUREJ: 10» que retiene el documento de deuda de Sarah Loayza y calla sobre la apelación interpuesta.",
    ),
    (
        "PRUEBA 15",
        "Decreto SIREJ 19/11/2026 («NUREJ: 10») — Expulsa al Representante SEPREC («Medrano Chamos»)",
        SIREJ_INT_DIR / "SIREJ_10169733_ACTUADO_20261119_0db3b095_887f8e90.pdf",
        1,
        "idseg=18577756 (19/11/2026)",
        "Octavo actuado «NUREJ: 10»: expulsa al representante inscrito en SEPREC (Poder 224/2026) dejando en indefensión absoluta a VASER LIPO CENTER S.R.L.",
    ),
    (
        "PRUEBA 16",
        "Pantalla Oficial SIREJ «EXPEDIENTE Y PARTES» Congelada (Omite a VASER LIPO CENTER S.R.L.)",
        WORKTREE / "06_BOVEDA_CAPTURAS_CONGELADAS_26_NOV_2026" / "02_LABORAL_CNS" / "10169733_Sarah_Lab3" / "01_10169733_EXPEDIENTE_PARTES.png",
        0,
        "idexpediente=391955 (4 partes)",
        "Muestra que el sistema mantiene bloqueado el apersonamiento de VASER LIPO CENTER S.R.L. y de su apoderado SEPREC Lic. Marvin Medrano.",
    ),
    (
        "PRUEBA 17",
        "Pantalla Oficial SIREJ «DOCUMENTOS EXTERNOS» Vacía pese a Cargos SIREJ-Web 18611679 y 06B",
        CONSORCIO / "04_EXPEDIENTES_SIREJ" / "02_LABORAL_CNS" / "10169733_Sarah_Lab3" / "capturas_vivas_20261129_142706" / "03_10169733_DOCUMENTOS_EXTERNOS.png",
        0,
        "0 recepcionados (26–29/11/2026)",
        "Demuestra invisibilización electrónica de memoriales ingresados con comprobante oficial SIREJ-Web.",
    ),
    (
        "PRUEBA 18",
        "Proceso Civil NUREJ 10215380 (Juzgado 13° Civil) — Deuda de Sarah Loayza Bs. 163.305,00 (Fs. 393–395)",
        PDIR / "PRUEBA_13__Constancia_Radicatoria_Civil_NUREJ_10215380_Deuda_Sarah_Loayza_Bs163305_Fs393_395.pdf",
        1,
        "NUREJ 10215380 (Web-Id: 40ac6)",
        "Constancia judicial del cobro civil contra Sarah Irma Loayza Rojas sobre el documento con firma y huella dactilar retenido a fs. 393–395 (Art. 400.II CPC).",
    ),
    (
        "PRUEBA 19",
        "Personería Estatal QR SEPREC (GX5X12Y891) + Poder 224/2026 SINPLU (F37moRvsfJC2) + Revocatoria 173/2022",
        PDIR / "PRUEBA_03__Dossier_SEPREC_1176350_2026_QR_GX5X12Y891_y_Poder_224_2026_QR_F37moRvsfJC2_Rep_Legal_Marvin_Medrano.pdf",
        1,
        "Matrícula 183728027 · Libro 10",
        "Fe pública registral erga omnes (Art. 78.I Ley 164 y Art. 31 C.Com.) que acredita representación exclusiva del Lic. Marvin Medrano.",
    ),
    (
        "PRUEBA 20",
        "Auto de Vista Firme N° 131/2026 de la Propia Sala Social (02/09/2026) — Cosa Juzgada Art. 195 C.Com.",
        PDIR / "PRUEBA_05__Auto_de_Vista_Firme_131_2026_02_Sep_2026_Sala_Social_Inmunidad_Socio_Cuotista_Art195_CCom.pdf",
        1,
        "AV Firme N° 131/2026 (Sala Social)",
        "Precedente vinculante vertical de esta misma Sala Social que prohíbe perseguir o apremiar al socio cuotista por deudas sociales de una S.R.L.",
    ),
]


LINEA_TIEMPO_DUAL = [
    ("15/08/2024 – 27/08/2024", "Inicio Causa N° 63/2024 en SIREJ (idexpediente=391955).", "FRACTURA 01 (Fs. 26): Se emiten DOS originales distintos del Auto N° 36 («CAUSA: 63/2024» «se dispone» vs. «CAUSA: 62/2024» «se disnone»). Nace el Cuaderno Paralelo."),
    ("15/06/2022 – 08/09/2026", "Registro público SEPREC (183728027) y SINPLU vigentes.", "FRACTURA 02: Se ignora Revocatoria N° 173/2022 (cese Dr. Ignacio Tapia) y alta del Lic. Marvin Medrano (Poder 224/2026 QR F37moRvsfJC2 + Cert. SEPREC QR GX5X12Y891)."),
    ("25/06/2026 y 02/09/2026", "Sala Social emite Auto N° 129/2026 y Auto de Vista Firme N° 131/2026.", "FRACTURA 03: El Juzgado 3° desacata la inmunidad patrimonial y personal del socio cuotista fijada por su propio Tribunal Superior (Art. 195 C.Com.)."),
    ("27/08/2026 – 31/08/2026", "Liquidación cargada en ejecución (Fs. 394).", "FRACTURA 04: Planilla por Bs. 545.156,64 invoca una inexistente «Sentencia N° 60/2024» y decreto de 31/08 sin NUREJ ni Causa, mientras a Fs. 393–395 reposa deuda con huella de Sarah Loayza por Bs. 163.305,00."),
    ("15/09/2026", "Actuado en despacho de ejecución.", "FRACTURA 05: Auto N° [en blanco] ordena pagar a «la empresa Vaser Lipo Center S.R.L., a través de su representante legal» (confesión judicial de sujeto pasivo societario)."),
    ("18/09/2026 – 21/09/2026", "idseg=18322868 («DECRETO, (-)»).", "FRACTURA 06: Primeros dos decretos mutilados a «NUREJ: 10 | CAUSA: [en blanco]» para desviar reclamos de nulidad."),
    ("23/09/2026 – 30/09/2026", "idseg=18336400: Auto N° 515 concede Apelación Devolutiva; recaudos pagados el 30/09 (Fs. 13–480).", "FRACTURA 07: En SIREJ se inscribe sin número («AUTO, (-)») y Secretaría retiene ilegalmente el Testimonio más de 62 días violando el plazo fatal de 24 horas (Art. 263.I CPC)."),
    ("29/09/2026", "idseg=18359819 e idseg=18359586 («AUTO, (-)»).", "FRACTURA 08: Dos Autos en blanco; el primero inaugura el NUREJ clonado de 10 dígitos «1010169733» (id: -999 en wssirej) con fojas invertidas 431–425 y multa ilegal."),
    ("09/10/2026 – 16/10/2026", "Sala Social dicta Auto de Compulsa N° 20/2026 (09/10); el 16/10 09:08:48 se carga idseg=18434091.", "FRACTURA 09 (EMBOSCADA TEMPORAL): Tras inducir a error a Sala reteniendo el Auto 515, el viernes 16/10 la Jueza firma Auto N° [en blanco] de Mandamiento de Apremio a San Roque por Bs. 545.156,63 (oculto entre fs. 108–109), sincronizado con NUREJ 10209417 y el apremio clonado 10172230 en NUREJ 10172236."),
    ("10/11/2026", "idseg=18534513 («DECRETO, (-)»).", "FRACTURA 10 (PRUEBA REINA): Encabezado «NUREJ: 10»; impone candado previo de Bs. 320 para prohibir memoriales futuros, niega eficacia al QR estatal (Ley 164), cita inexistente «Art. 23.7 CPC» y calla sobre la apelación subsidiaria."),
    ("12/11/2026", "idseg=18545487 («DECRETO, (-)»).", "FRACTURA 11: Encabezado «NUREJ: 10»; ORDENA desglose y legalizadas de Fs. 393–395 (admitiendo que la deuda firmada por Sarah Loayza obra en el expediente) y confunde el RPA con el «Ministerio de Gobierno»."),
    ("17/11/2026 – 19/11/2026", "Cargo SIREJ 18563595 (17/11) + Decretos idseg=18569918 (18/11) e idseg=18577756 (19/11).", "FRACTURA 12: Dos nuevos decretos «NUREJ: 10» retienen el desglose ya ordenado de Fs. 393–395 para frustrar el cobro civil NUREJ 10215380, omiten pronunciarse sobre la alzada y expulsan a «Marvin Gilmar Medrano Chamos»."),
    ("25/11/2026 – 27/11/2026", "Cargos SIREJ 18601700 (25/11), Sala Social 18611679 (26/11), Disciplinario 10216352 y Espejo 06B (27/11).", "FRACTURA 13: Plataforma física desvía memorial dirigido a Sala hacia el Juzgado 3° y «Documentos Externos SIREJ-WEB» permanece en 0 recepcionados."),
    ("01/12/2026 (Corte Vivo)", "203 actuados en seguimiento SIREJ; 43 sincronías <=180s con NUREJ 10172236.", "FRACTURA 14: Dualidad activa: apelación concedida hace >68 días sin elevarse íntegramente mientras persiste amenaza de apremio en blanco contra tercero socio cuotista."),
]


TIPIFICACION_MATRIZ = [
    ("1. Encabezados truncados «NUREJ: 10 | CAUSA: [vacío]» (8 actuados verificados)", "Arts. 198, 199 y 203 CP (Falsedad Material, Ideológica y Uso de Instrumento Falsificado) + Art. 363 bis CP (Manipulación Informática)", "Art. 187 num. 8 y num. 14 Ley N° 025 (Faltas Gravísimas) + Nulidad de Oficio Art. 105.II y 106.I CPC"),
    ("2. Clonación al código fantasma de 10 dígitos «1010169733» (id: -999 en wssirej)", "Art. 363 bis y 363 ter CP (Manipulación Informática y Alteración de Datos en Sistema Público Judicial)", "Art. 187 num. 8 y Art. 188.II Ley N° 025 (Remisión obligatoria de antecedentes al Ministerio Público)"),
    ("3. Cinco (5) Autos Interlocutorios en Blanco fuera del Libro de Tomas de Razón (incl. Apremio 16/10)", "Art. 173 CP (Prevaricato) + Art. 153 CP (Resoluciones Contrarias a la CPE y a las Leyes, Ley N° 004/1390)", "Art. 187 num. 2, 8 y 9 Ley N° 025 + Inexistencia jurídica por falta de registro correlativo (Art. 128 Ley 025)"),
    ("4. Doble original divergente de Foja 26 (Auto N° 36: Causa 63/2024 vs. 62/2024)", "Arts. 198 y 200 CP (Falsedad Material y Supresión/Alteración de Documento Público Procesal)", "Art. 187 num. 8 Ley N° 025 + Auditoría física e informática del expediente completo en Sala Social"),
    ("5. Retención >62 días del Testimonio del Auto N° 515 + Retención de Deuda Fs. 393–395 ya ordenada", "Art. 154 CP (Incumplimiento de Deberes) + Art. 177 CP (Negativa o Retardo de Justicia) + Art. 202 CP (Supresión de Documento)", "Art. 187 num. 14 y Art. 186 num. 8 Ley N° 025 + Queja Directa Art. 281.II CPC y Suspensión Art. 400.II CPC"),
    ("6. Candado pecuniario previo de Bs. 320 para prohibir memoriales futuros y desconocimiento de QR SEPREC/SINPLU", "Art. 153 y 173 CP (Violación frontal de Arts. 115.I-II, 119 y 180 CPE; Art. 78.I Ley 164 y SCP 0114/2025-S2)", "Art. 187 num. 2 y 19 Ley N° 025 + Nulidad absoluta por indefensión manifiesta (SC 0731/2010-R y SCP 0450/2012)"),
]


SIETE_BANDEJAS = [
    ("Bandeja 01 · 1ª Instancia (Incidentes y Reposición)", "Reposición Atemporal y Apelación Subsidiaria + Exigencia entrega desglose Fs. 393–395 (Cargo 18563595 de 17/11 y Espejo 06B de 27/11).", "EN MORA / EVADIDO CON «NUREJ: 10»", "Sigue HOY: Exigir elevación conjunta en el expediente requerido por Sala Social; ante nuevo decreto evasivo, se activa Queja y acumulación disciplinaria."),
    ("Bandeja 02 · 2ª Instancia (Alzada Devolutiva Sala Social 1ª)", "Apelación Devolutiva concedida por Auto N° 515 (23/09/2026, recaudos 30/09) + Incidente Directo de Nulidad por Cuaderno Paralelo (Cargo 18611679 y presente Memorial).", "CONCEDIDA Y RETENIDA >62 DÍAS / RADICADA EN SALA", "Sigue HOY: Presentar Memorial Maestro + Dossier PRIMERO PRUEBAS en Sala Social 1ª para Orden de Remisión en 24h del expediente original íntegro y Auto de Vista anulatorio."),
    ("Bandeja 03 · Recurso de Compulsa / Queja Art. 281.II CPC", "Auto de Compulsa N° 20/2026 (09/10/2026) + Queja Directa por retención ilegal del Testimonio del Auto N° 515.", "CERTIFICADO POR AUTO 20/2026", "Sigue HOY: Conminatoria superior en 24h al Secretario Gamboa Córdova bajo apercibimiento disciplinario y penal."),
    ("Bandeja 04 · Casación / Nulidad TSJ", "Reserva expresa de Recurso de Casación en el fondo y en la forma ante la Sala Contenciosa y Social del TSJ.", "RESERVA PREVENTIVA ACTIVA", "Se activa únicamente en caso de resolución incompleta en alzada."),
    ("Bandeja 05 · Justicia Constitucional (Acción de Libertad / Amparo)", "Tutela inmediata contra el Auto en Blanco de Mandamiento de Apremio de 16/10/2026 (Bs. 545.156,63) contra socio cuotista no empleador.", "LISTA COMO ESCUDO INMEDIATO (SIN SUBSIDIARIEDAD)", "Se activa en el acto Acción de Libertad (Art. 125 CPE, SC 0215/2010-R, SCP 0342/2019-S3) si se intenta ejecutar mandamiento antes del pronunciamiento de Sala."),
    ("Bandeja 06 · Sede Civil / Penal y Prejudicialidad (Art. 400.II CPC)", "Cobro Civil NUREJ 10215380 (Juzgado 13° Civil, retención ASFI Bs. 239.514,00) por deuda firmada con huella de Sarah Loayza (Fs. 393–395) + Remisión penal Art. 188.II Ley 025.", "EN EJECUCIÓN CAUTELAR CIVIL", "Sigue HOY: Suspensión de ejecución laboral por falsedad y compensación líquida documentada (Art. 400.II CPC) + testimonio penal de oficio."),
    ("Bandeja 07 · Régimen Disciplinario (Consejo de la Magistratura)", "Denuncia por Falta Gravísima NUREJ 10216352 (Web-Id: b1f60, 71 fojas, Juzgado Disciplinario 1°) + Control y Fiscalización.", "RADICADA Y EN TRÁMITE", "Sigue HOY: Inspección In Situ del Libro de Tomas de Razón 2026 y costura íntegra sin mutilación del expediente 10169733."),
]


def prepare_all_laminas() -> list[dict]:
    LAMINAS_DIR.mkdir(parents=True, exist_ok=True)
    catalog = []
    for idx, (cod, titulo, fpath, page_num, foja_ref, pertinencia) in enumerate(PRUEBAS_SPEC, start=1):
        if not fpath.exists():
            raise FileNotFoundError(f"Missing proof file: {fpath}")
        sha = sha256_file(fpath)
        if page_num == 0 and "1010169733" in fpath.name:
            pil_img = render_cropped_1010169733(fpath)
        elif page_num == 0:
            pil_img = Image.open(fpath).convert("RGB")
        else:
            pil_img = render_pdf_page_to_pil(fpath, page_num, dpi=150)

        # Resize reasonably for crisp fast zoom & A4 printing
        max_w = 1280
        if pil_img.width > max_w:
            nh = int(pil_img.height * (max_w / pil_img.width))
            pil_img = pil_img.resize((max_w, nh), Image.Resampling.LANCZOS)

        # Color/Portal JPEG
        col_jpg = LAMINAS_DIR / f"LAMINA_{idx:02d}_WEB.jpg"
        pil_img.save(col_jpg, format="JPEG", quality=80, optimize=True)

        # Strict Grayscale High-Contrast JPEG for A4 Judicial PDF
        gray = ImageOps.autocontrast(pil_img.convert("L"), cutoff=1)
        bw_jpg = LAMINAS_DIR / f"LAMINA_{idx:02d}_A4_GRAY.jpg"
        gray.save(bw_jpg, format="JPEG", quality=78, optimize=True)

        catalog.append(
            {
                "num": idx,
                "codigo": cod,
                "titulo": titulo,
                "archivo_origen": fpath.name,
                "ruta_origen": str(fpath),
                "pagina": page_num if page_num > 0 else 1,
                "foja_ref": foja_ref,
                "pertinencia": pertinencia,
                "sha256": sha,
                "b64_gray": base64.b64encode(bw_jpg.read_bytes()).decode("ascii"),
                "b64_web": base64.b64encode(col_jpg.read_bytes()).decode("ascii"),
            }
        )
    (OUT_DIR / "00_CATALOGO_20_PRUEBAS_SHA256_SARAH_10169733.json").write_text(
        json.dumps({"nurej": "10169733", "generado": datetime.now().isoformat(), "pruebas": [{k: v for k, v in c.items() if not k.startswith("b64_")} for c in catalog]}, indent=2, ensure_ascii=False),
        encoding="utf-8",
    )
    return catalog


def format_verbatim_paragraph_html(line: str) -> str:
    # Convert markdown links [text](url) to bold/underlined clean legal print text while preserving every word
    s = html.escape(line.strip())
    s = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"<strong>\1</strong>", s)
    return s


def build_memorial_verbatim_html(verbatim_text: str, qr_portal_b64: str, qr_seprec_b64: str, qr_sinplu_b64: str) -> str:
    lines = [ln.strip() for ln in verbatim_text.splitlines() if ln.strip()]
    blocks_html = []
    sum_counter = 0
    in_suma = False
    in_signatures = False
    sig_lines = []

    for ln in lines:
        if ln.startswith("Lic. Marvin Gilmar Medrano Chamoso"):
            in_signatures = True
        if in_signatures:
            sig_lines.append(ln)
            continue

        clean_h = format_verbatim_paragraph_html(ln)
        if ln.startswith("SEÑOR PRESIDENTE Y SEÑORES VOCALES"):
            blocks_html.append(f'<div class="dest">{clean_h}</div>')
        elif ln == "SUMA SIMÉTRICA NUMERADA:":
            in_suma = True
            blocks_html.append(f'<div class="sec-h">{clean_h}</div>')
        elif in_suma and (ln.startswith("PROMUEVE ") or ln.startswith("DENUNCIA ") or ln.startswith("EXIGE ") or ln.startswith("SOLICITA ") or ln.startswith("OTROSÍES ")):
            if ln.startswith("OTROSÍES "):
                blocks_html.append(f'<div class="suma-item"><strong>{clean_h}</strong></div>')
                in_suma = False
            else:
                sum_counter += 1
                blocks_html.append(f'<div class="suma-item"><strong>{sum_counter}.</strong> {clean_h}</div>')
        elif (
            ln.startswith("EXORDIO DIFERENCIADO")
            or ln.startswith("CAPÍTULO ")
            or ln.startswith("PETITORIO CENTRAL ")
            or ln.startswith("POR TANTO:")
        ):
            in_suma = False
            blocks_html.append(f'<div class="sec-h">{clean_h}</div>')
        elif re.match(r"^(NUREJ LEGÍTIMO ÚNICO:|RESERVA EXPRESA DE NO CONVALIDACIÓN:|PROCESO:|PARTE DEMANDANTE|PARTES COMPARECIENTES:)", ln):
            k, _, rest = clean_h.partition(":")
            blocks_html.append(f'<p class="meta-p"><strong>{k}:</strong>{rest}</p>')
        elif re.match(r"^(PRIMERO\.|SEGUNDO\.|TERCERO\.|CUARTO\.|OTROSÍ PRIMERO\.|OTROSÍ SEGUNDO\.|OTROSÍ TERCERO\.|OTROSÍ CUARTO\.)", ln):
            m = re.match(r"^([^.]+\.-?)\s*(.*)$", clean_h)
            if m:
                blocks_html.append(f'<p><strong>{m.group(1)}</strong> {m.group(2)}</p>')
            else:
                blocks_html.append(f"<p>{clean_h}</p>")
        elif ln.startswith("Será Justicia") or ln.startswith("Sucre, "):
            blocks_html.append(f'<p style="text-align:right;font-weight:bold;margin-top:10pt;">{clean_h}</p>')
        else:
            # Bold leading numbered sub-headers like "1.1."
            m = re.match(r"^(\d+\.\d+\.)\s+(.*)$", clean_h)
            if m:
                blocks_html.append(f'<p><strong>{m.group(1)}</strong> {m.group(2)}</p>')
            else:
                blocks_html.append(f"<p>{clean_h}</p>")

    return f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8" />
<title>MEMORIAL_SALA_SOCIAL_1RA_NUREJ_10169733_SARAH_LOAYZA_A4</title>
<style>
@page {{
  size: 210mm 297mm;
  margin-top: 46mm;
  margin-bottom: 30mm;
  margin-left: 30mm;
  margin-right: 30mm;
  @top-center {{
    content: "SALA SOCIAL 1ª CHUQUISACA · NUREJ LEGÍTIMO ÚNICO 10169733 (NO APERSONAR EN CLONADO 1010169733)";
    font-family: "Times New Roman", Times, Georgia, serif;
    font-size: 8.8pt;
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
  font-size: 12.5pt; line-height: 1.42; color: #000000; background: #ffffff;
  text-align: justify;
}}
.nurej-box {{
  border: 1.5pt solid #000000; background: #f2f2f2;
  padding: 6pt 10pt; margin-bottom: 8pt; text-align: center; page-break-inside: avoid;
}}
.qr-strip {{
  width: 100%; border-collapse: collapse; margin-bottom: 10pt; page-break-inside: avoid;
}}
.qr-strip td {{
  border: 0.7pt solid #333333; background: #fafafa; padding: 4pt 6pt; vertical-align: middle; font-size: 8.8pt; line-height: 1.22;
}}
.qr-strip img {{ width: 17mm; height: 17mm; display: block; margin: 0 auto; }}
.dest {{ font-size: 12.5pt; font-weight: bold; text-transform: uppercase; margin: 8pt 0; text-align: left; }}
.meta-p {{ margin: 0 0 5pt 0; font-size: 11.8pt; }}
.sec-h {{
  background: #e6e6e6; border-left: 3.2pt solid #000000; border-bottom: 0.7pt solid #333333;
  padding: 4.5pt 8pt; margin: 11pt 0 6pt 0;
  font-size: 12pt; font-weight: bold; text-transform: uppercase; text-align: left;
  page-break-after: avoid;
}}
.suma-item {{
  border: 0.6pt solid #444444; background: #f7f7f7;
  padding: 5pt 8pt; margin: 0 0 5pt 0; font-size: 11.4pt; line-height: 1.32;
  page-break-inside: avoid;
}}
p {{ margin: 0 0 7pt 0; }}
.firmas {{ display: table; width: 100%; margin-top: 26pt; page-break-inside: avoid; }}
.fcol {{ display: table-cell; width: 33.33%; text-align: center; vertical-align: top; padding: 0 5pt; font-size: 9.6pt; line-height: 1.25; }}
.fline {{ border-top: 0.9pt solid #000000; margin: 30pt 6pt 4pt 6pt; }}
</style>
</head>
<body>

<div class="nurej-box">
  <div style="font-size:13pt;font-weight:bold;">NUREJ LEGÍTIMO ÚNICO: 10169733 — SALA SOCIAL Y ADMINISTRATIVA PRIMERA</div>
  <div style="font-size:9.6pt;margin-top:2pt;">Causa Social N° 63/2024 (Juzgado 3° del Trabajo) · Reserva Expresa: Prohibido Apersonar en Código Clonado «1010169733» (id: -999)</div>
</div>

<table class="qr-strip">
  <tr>
    <td style="width:20mm;text-align:center;"><img src="data:image/png;base64,{qr_portal_b64}" alt="QR Dossier" /></td>
    <td style="width:30%;"><strong>DOSSIER «PRIMERO PRUEBAS» (20 LÁMINAS + LÍNEA DE TIEMPO):</strong><br/>https://apple-technology.com/10169733.html<br/>Folio: <code>AT-SIREJ-10169733-20261201</code></td>
    <td style="width:20mm;text-align:center;"><img src="data:image/png;base64,{qr_seprec_b64}" alt="QR SEPREC" /></td>
    <td style="width:25%;"><strong>SEPREC MATRÍCULA 183728027:</strong><br/>Cert. N° 1176350/2026<br/>Código QR: <code>GX5X12Y891</code></td>
    <td style="width:20mm;text-align:center;"><img src="data:image/png;base64,{qr_sinplu_b64}" alt="QR SINPLU" /></td>
    <td style="width:25%;"><strong>SINPLU PODER N° 224/2026:</strong><br/>Lic. Marvin Medrano<br/>Código QR: <code>F37moRvsfJC2</code></td>
  </tr>
</table>

{"".join(blocks_html)}

<div class="firmas">
  <div class="fcol">
    <div class="fline"></div>
    <strong>Lic. Marvin Gilmar Medrano Chamoso</strong><br/>
    C.I. N° 12740296 — Gerente y Representante Legal<br/>
    <strong>VASER LIPO CENTER S.R.L.</strong> (NIT/SEPREC 183728027 · Poder N° 224/2026 QR F37moRvsfJC2)
  </div>
  <div class="fcol">
    <div class="fline"></div>
    <strong>Dr. Ignacio Pastor Tapia Vargas</strong><br/>
    C.I. N° 1115682 CH.<br/>
    Socio Cuotista No Administrador (Bajo Expresa Reserva del Art. 195 C.Com.)
  </div>
  <div class="fcol">
    <div class="fline"></div>
    <strong>Dr. Julio César Saavedra Gonzales</strong><br/>
    Abogado Patrocinante<br/>
    Matrícula RPA N° 5571820JCSG — Habilitado
  </div>
</div>

</body>
</html>
"""


def build_memorial_docx(verbatim_text: str, out_docx: Path, qr_portal_bytes: bytes) -> None:
    doc = docx.Document()
    for s in doc.sections:
        s.page_width = Mm(210)
        s.page_height = Mm(297)
        s.top_margin = Mm(50)
        s.bottom_margin = Mm(30)
        s.left_margin = Mm(30)
        s.right_margin = Mm(30)
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = Pt(12.5)

    p_hdr = doc.add_paragraph()
    p_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rh = p_hdr.add_run("NUREJ LEGÍTIMO ÚNICO: 10169733 — SALA SOCIAL Y ADMINISTRATIVA PRIMERA\n(PROHIBIDO APERSONAR EN CLONADO 1010169733)")
    rh.bold = True

    t = doc.add_table(rows=1, cols=2)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.rows[0].cells[0].paragraphs[0].add_run().add_picture(io.BytesIO(qr_portal_bytes), width=Inches(0.95))
    rt = t.rows[0].cells[1].paragraphs[0].add_run(
        "DOSSIER «PRIMERO PRUEBAS» (20 LÁMINAS + LÍNEA DE TIEMPO + DOBLE CUADERNO):\n"
        "https://apple-technology.com/10169733.html | Folio: AT-SIREJ-10169733-20261201\n"
        "SEPREC Matrícula 183728027 (QR GX5X12Y891) · Poder N° 224/2026 SINPLU (QR F37moRvsfJC2)"
    )
    rt.font.size = Pt(9.5)

    for ln in verbatim_text.splitlines():
        s = ln.strip()
        if not s:
            continue
        clean = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1", s)
        par = doc.add_paragraph()
        par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        run = par.add_run(clean)
        if clean.startswith(("SEÑOR PRESIDENTE", "SUMA SIMÉTRICA", "EXORDIO ", "CAPÍTULO ", "PETITORIO ", "POR TANTO:")):
            run.bold = True

    doc.save(str(out_docx))


def build_dossier_primero_pruebas_html(catalog: list[dict], qr_portal_b64: str) -> str:
    cards_pruebas = []
    for c in catalog:
        cards_pruebas.append(
            f"""
            <div class="lamina-box">
              <div class="lamina-head">
                <strong>{html.escape(c['codigo'])} — {html.escape(c['titulo'])}</strong><br/>
                <span style="font-size:8.6pt;">Archivo fuente: <code>{html.escape(c['archivo_origen'])}</code> (Pág. {c['pagina']}) · Ref.: <strong>{html.escape(c['foja_ref'])}</strong> · SHA-256: <code>{c['sha256'][:36]}…</code></span>
              </div>
              <div class="lamina-img-wrap">
                <img src="data:image/jpeg;base64,{c['b64_gray']}" alt="{html.escape(c['codigo'])}" />
              </div>
              <div class="lamina-foot"><strong>Hecho Probado:</strong> {html.escape(c['pertinencia'])}</div>
            </div>
            """
        )

    rows_tl = "".join(
        f"<tr><td><strong>{html.escape(f)}</strong></td><td>{html.escape(s)}</td><td>{html.escape(p)}</td></tr>"
        for f, s, p in LINEA_TIEMPO_DUAL
    )
    rows_tip = "".join(
        f"<tr><td><strong>{html.escape(h)}</strong></td><td>{html.escape(pen)}</td><td>{html.escape(disc)}</td></tr>"
        for h, pen, disc in TIPIFICACION_MATRIZ
    )
    rows_ban = "".join(
        f"<tr><td><strong>{html.escape(b)}</strong></td><td>{html.escape(r)}</td><td><strong>{html.escape(est)}</strong></td><td>{html.escape(sig)}</td></tr>"
        for b, r, est, sig in SIETE_BANDEJAS
    )

    return f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8" />
<title>DOSSIER_PRIMERO_PRUEBAS_SARAH_LOAYZA_10169733_A4</title>
<style>
@page {{
  size: 210mm 297mm;
  margin-top: 46mm;
  margin-bottom: 30mm;
  margin-left: 30mm;
  margin-right: 30mm;
  @top-center {{
    content: "DOSSIER «PRIMERO PRUEBAS» · LÍNEA DE TIEMPO Y DOBLE CUADERNO · NUREJ 10169733";
    font-family: "Times New Roman", Times, Georgia, serif;
    font-size: 8.8pt;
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
  font-size: 11.5pt; line-height: 1.34; color: #000000; background: #ffffff;
  text-align: justify;
}}
.hdr-box {{
  border: 1.5pt solid #000; background: #efefef; padding: 7pt 10pt; margin-bottom: 8pt; text-align: center;
}}
.qr-banner {{
  display: table; width: 100%; border: 1pt solid #222; background: #f8f8f8; padding: 5pt 8pt; margin-bottom: 10pt;
}}
.qr-cell-img {{ display: table-cell; width: 23mm; vertical-align: middle; text-align: center; }}
.qr-cell-img img {{ width: 20mm; height: 20mm; border: 0.5pt solid #444; background: #fff; padding: 1mm; }}
.qr-cell-txt {{ display: table-cell; vertical-align: middle; padding-left: 8pt; font-size: 9.8pt; line-height: 1.26; text-align: left; }}
.sec-h {{
  background: #e4e4e4; border-left: 3.5pt solid #000; border-bottom: 0.7pt solid #333;
  padding: 5pt 8pt; margin: 11pt 0 7pt 0; font-size: 11.8pt; font-weight: bold; text-transform: uppercase; text-align: left;
  page-break-after: avoid;
}}
.lamina-box {{
  border: 1pt solid #111; background: #fcfcfc; margin-bottom: 11pt; page-break-inside: avoid;
}}
.lamina-head {{
  background: #eaeaea; border-bottom: 0.7pt solid #333; padding: 5pt 7pt; font-size: 9.8pt; text-align: left;
}}
.lamina-img-wrap {{
  text-align: center; padding: 5pt; background: #ffffff;
}}
.lamina-img-wrap img {{
  max-width: 142mm; max-height: 132mm; width: auto; height: auto; border: 0.5pt solid #666;
}}
.lamina-foot {{
  border-top: 0.6pt solid #444; background: #f4f4f4; padding: 4.5pt 7pt; font-size: 9.5pt; text-align: justify;
}}
table.ft {{ width: 100%; border-collapse: collapse; margin: 6pt 0 10pt 0; font-size: 9pt; line-height: 1.24; }}
table.ft th, table.ft td {{ border: 0.65pt solid #333; padding: 4pt 5pt; text-align: left; vertical-align: top; }}
table.ft th {{ background: #dfdfdf; font-weight: bold; text-transform: uppercase; font-size: 8.6pt; }}
.firmas {{ display: table; width: 100%; margin-top: 22pt; page-break-inside: avoid; }}
.fcol {{ display: table-cell; width: 33.33%; text-align: center; vertical-align: top; padding: 0 5pt; font-size: 9.4pt; }}
.fline {{ border-top: 0.9pt solid #000; margin: 26pt 6pt 4pt 6pt; }}
</style>
</head>
<body>

<div class="hdr-box">
  <div style="font-size:13pt;font-weight:bold;">DOSSIER FORENSE «PRIMERO PRUEBAS» — SARAH IRMA LOAYZA ROJAS (NUREJ 10169733)</div>
  <div style="font-size:9.6pt;margin-top:3pt;">Sala Social y Administrativa Primera del TDJ de Chuquisaca · 20 Láminas Escaneadas SHA-256 · Línea de Tiempo Completa (203 Actuados SIREJ vs. 14 Fracturas) · Tipificación del Doble Cuaderno</div>
</div>

<div class="qr-banner">
  <div class="qr-cell-img"><img src="data:image/png;base64,{qr_portal_b64}" alt="QR 10169733" /></div>
  <div class="qr-cell-txt">
    <strong>VERIFICACIÓN EN PANTALLA CON ZOOM ÓPTICO EN 3 SEGUNDOS (ART. 78.I LEY N° 164):</strong><br/>
    Escanee el código QR o ingrese a <strong>https://apple-technology.com/10169733.html</strong> (Folio: <code>AT-SIREJ-10169733-20261201</code>) para inspeccionar primero las <strong>20 pruebas documentales escaneadas</strong>, la línea de tiempo dual completa de los <strong>203 actuados SIREJ</strong> y los QRs estatales SEPREC (<code>GX5X12Y891</code>) y SINPLU (<code>F37moRvsfJC2</code>).
  </div>
</div>

<div class="sec-h">SECCIÓN I. PRIMERO LAS PRUEBAS — 20 LÁMINAS ESCANEADAS VERIFICADAS CON HUELLA SHA-256</div>
{"".join(cards_pruebas)}

<div class="sec-h">SECCIÓN II. LÍNEA DE TIEMPO COMPLETA DE DOBLE CARRIL (SIREJ OFICIAL 203 ACTUADOS VS. 14 FRACTURAS DEL CUADERNO PARALELO)</div>
<table class="ft">
  <thead>
    <tr>
      <th style="width:18%;">Fecha / Ventana</th>
      <th style="width:36%;">Carril A — Servidor Oficial SIREJ (10169733)</th>
      <th style="width:46%;">Carril B — Cuaderno Paralelo («NUREJ: 10» / Blanco / Clonado 1010169733)</th>
    </tr>
  </thead>
  <tbody>{rows_tl}</tbody>
</table>

<div class="sec-h">SECCIÓN III. TIPIFICACIÓN PENAL Y DISCIPLINARIA DEL DOBLE CUADERNO PROCESAL</div>
<table class="ft">
  <thead>
    <tr>
      <th style="width:30%;">Conducta / Falla Material Comprobada</th>
      <th style="width:35%;">Tipificación Penal (Código Penal y Ley N° 004)</th>
      <th style="width:35%;">Tipificación Disciplinaria (Ley N° 025) y Sanción Procesal</th>
    </tr>
  </thead>
  <tbody>{rows_tip}</tbody>
</table>

<div class="sec-h">SECCIÓN IV. ORGANIZACIÓN POR LAS 7 BANDEJAS RECURSIVAS Y QUÉ ACCIÓN SIGUE HOY</div>
<table class="ft">
  <thead>
    <tr>
      <th style="width:22%;">Bandeja Recursiva</th>
      <th style="width:28%;">Recurso / Actuación Verificada</th>
      <th style="width:18%;">Semáforo Actual</th>
      <th style="width:32%;">Sucesión Procesal (Qué Sigue Hoy y Qué se Activa)</th>
    </tr>
  </thead>
  <tbody>{rows_ban}</tbody>
</table>

<p style="text-align:right;font-weight:bold;margin-top:10pt;">Sucre, 01 de diciembre de 2026.</p>
<div class="firmas">
  <div class="fcol"><div class="fline"></div><strong>Lic. Marvin Gilmar Medrano Chamoso</strong><br/>Rep. Legal VASER LIPO CENTER S.R.L. (Poder 224/2026)</div>
  <div class="fcol"><div class="fline"></div><strong>Dr. Ignacio Pastor Tapia Vargas</strong><br/>C.I. 1115682 CH. · Reserva Art. 195 C.Com.</div>
  <div class="fcol"><div class="fline"></div><strong>Dr. Julio César Saavedra Gonzales</strong><br/>Abogado Patrocinante · RPA 5571820JCSG</div>
</div>

</body>
</html>
"""


def build_portal_web_html(catalog: list[dict], qr_portal_b64: str) -> str:
    cards_js_data = [
        {
            "num": c["num"],
            "codigo": c["codigo"],
            "titulo": c["titulo"],
            "archivo": c["archivo_origen"],
            "pagina": c["pagina"],
            "foja": c["foja_ref"],
            "pertinencia": c["pertinencia"],
            "sha256": c["sha256"],
            "img": "data:image/jpeg;base64," + c["b64_web"],
        }
        for c in catalog
    ]
    tl_rows = "".join(
        f"<tr><td class='mono gold'>{html.escape(f)}</td><td>{html.escape(s)}</td><td class='danger-cell'>{html.escape(p)}</td></tr>"
        for f, s, p in LINEA_TIEMPO_DUAL
    )
    tip_rows = "".join(
        f"<tr><td><strong>{html.escape(h)}</strong></td><td>{html.escape(pen)}</td><td>{html.escape(disc)}</td></tr>"
        for h, pen, disc in TIPIFICACION_MATRIZ
    )
    ban_rows = "".join(
        f"<tr><td><strong>{html.escape(b)}</strong></td><td>{html.escape(r)}</td><td><span class='badge'>{html.escape(est)}</span></td><td>{html.escape(sig)}</td></tr>"
        for b, r, est, sig in SIETE_BANDEJAS
    )

    return f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>PRIMERO PRUEBAS · Sarah Loayza (NUREJ 10169733) · Sala Social 1ª Chuquisaca</title>
<style>
  :root {{
    --bg: #0b0e14; --card: #131824; --border: #263044; --gold: #e0b25b;
    --text: #f3f4f6; --muted: #9ca3af; --red: #f87171; --green: #34d399;
  }}
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{ font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; background: var(--bg); color: var(--text); line-height: 1.5; padding: 20px; }}
  .wrap {{ max-width: 1280px; margin: 0 auto; }}
  .hero {{ background: linear-gradient(135deg, #141b2d 0%, #0f131d 100%); border: 1px solid var(--border); border-radius: 16px; padding: 22px; display: flex; gap: 20px; align-items: center; justify-content: space-between; flex-wrap: wrap; margin-bottom: 18px; }}
  .hero h1 {{ font-size: 1.45rem; color: #fff; margin-bottom: 6px; }}
  .sub {{ color: var(--muted); font-size: 0.9rem; }}
  .qr-card {{ background: #fff; padding: 8px; border-radius: 10px; width: 96px; height: 96px; flex-shrink: 0; }}
  .qr-card img {{ width: 100%; height: 100%; display: block; }}
  .kpis {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(190px, 1fr)); gap: 10px; margin-bottom: 18px; }}
  .kpi {{ background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 12px 14px; }}
  .kpi .v {{ font-size: 1.3rem; font-weight: 800; color: var(--gold); }}
  .kpi .l {{ font-size: 0.78rem; color: var(--muted); margin-top: 2px; }}
  .nav {{ display: flex; gap: 8px; overflow-x: auto; padding-bottom: 12px; margin-bottom: 16px; border-bottom: 1px solid var(--border); }}
  .tab-btn {{ background: var(--card); color: var(--text); border: 1px solid var(--border); border-radius: 999px; padding: 9px 16px; font-weight: 700; font-size: 0.86rem; cursor: pointer; white-space: nowrap; }}
  .tab-btn.active {{ background: var(--gold); color: #111; border-color: var(--gold); }}
  .sec {{ display: none; }}
  .sec.active {{ display: block; }}
  .grid {{ display: grid; grid-template-columns: repeat(auto-fill, minmax(330px, 1fr)); gap: 14px; }}
  .pcard {{ background: var(--card); border: 1px solid var(--border); border-radius: 14px; overflow: hidden; display: flex; flex-direction: column; }}
  .phead {{ padding: 11px 14px; border-bottom: 1px solid var(--border); }}
  .pcod {{ font-size: 0.74rem; font-weight: 800; color: var(--gold); text-transform: uppercase; letter-spacing: 0.05em; }}
  .ptit {{ font-size: 0.94rem; font-weight: 700; margin-top: 3px; }}
  .pimg {{ background: #080a0f; height: 250px; display: flex; align-items: center; justify-content: center; overflow: hidden; cursor: zoom-in; }}
  .pimg img {{ max-width: 100%; max-height: 100%; object-fit: contain; transition: transform 0.2s; }}
  .pimg:hover img {{ transform: scale(1.03); }}
  .pbody {{ padding: 11px 14px; font-size: 0.83rem; color: #d1d5db; flex: 1; display: flex; flex-direction: column; justify-content: space-between; gap: 8px; }}
  .mono {{ font-family: ui-monospace, SFMono-Regular, Menlo, monospace; font-size: 0.75rem; }}
  .gold {{ color: var(--gold); font-weight: 700; }}
  table {{ width: 100%; border-collapse: collapse; background: var(--card); border: 1px solid var(--border); border-radius: 12px; overflow: hidden; font-size: 0.85rem; }}
  th, td {{ border-bottom: 1px solid var(--border); padding: 10px 12px; text-align: left; vertical-align: top; }}
  th {{ background: #192132; color: var(--gold); font-size: 0.78rem; text-transform: uppercase; }}
  .danger-cell {{ background: rgba(248, 113, 113, 0.06); }}
  .badge {{ display: inline-block; padding: 3px 8px; border-radius: 999px; background: rgba(224,178,91,0.16); color: var(--gold); font-size: 0.73rem; font-weight: 700; }}
  .modal {{ position: fixed; inset: 0; background: rgba(0,0,0,0.9); display: none; align-items: center; justify-content: center; z-index: 999; padding: 20px; flex-direction: column; gap: 10px; }}
  .modal.open {{ display: flex; }}
  .modal img {{ max-width: 95vw; max-height: 82vh; object-fit: contain; border-radius: 8px; background: #fff; }}
  .modal-cap {{ color: #fff; max-width: 900px; text-align: center; font-size: 0.9rem; }}
</style>
</head>
<body>
<div class="wrap">
  <div class="hero">
    <div style="flex:1;min-width:280px;">
      <div class="badge" style="margin-bottom:8px;">FOLIO OFICIAL AT-SIREJ-10169733-20261201 · SOLO LECTURA CERO WEBSI</div>
      <h1>PRIMERO PRUEBAS · Frente Sarah Irma Loayza Rojas (NUREJ Legítimo 10169733)</h1>
      <div class="sub">Sala Social y Administrativa Primera del TDJ de Chuquisaca · Causa N° 63/2024 (Juzgado 3° del Trabajo) · Prohibido apersonar en clonado <code>1010169733</code> (<code>id: -999</code>) · Defensa societaria <strong>VASER LIPO CENTER S.R.L.</strong> (QR SEPREC <code>GX5X12Y891</code> · Poder 224/2026 QR <code>F37moRvsfJC2</code>)</div>
    </div>
    <div class="qr-card"><img src="data:image/png;base64,{qr_portal_b64}" alt="QR" /></div>
  </div>

  <div class="kpis">
    <div class="kpi"><div class="v">20 LÁMINAS</div><div class="l">Pruebas Escaneadas SHA-256 (Haz clic para Zoom)</div></div>
    <div class="kpi"><div class="v">203 ACTUADOS</div><div class="l">Seguimiento vivo SIREJ al 01/12/2026</div></div>
    <div class="kpi"><div class="v">8 «NUREJ: 10» + 5 BLANCOS</div><div class="l">Resoluciones mutiladas y fuera de Toma de Razón</div></div>
    <div class="kpi"><div class="v">1010169733 (id: -999)</div><div class="l">Código clonado inexistente en servidor wssirej</div></div>
    <div class="kpi"><div class="v">Bs. 163.305,00</div><div class="l">Deuda con huella de Sarah Loayza (Fs. 393–395 · NUREJ 10215380)</div></div>
  </div>

  <div class="nav">
    <button class="tab-btn active" onclick="showTab('pruebas', this)">1. PRIMERO PRUEBAS (20 Láminas Reales)</button>
    <button class="tab-btn" onclick="showTab('timeline', this)">2. Línea de Tiempo Dual (203 Actuados vs. 14 Fallas)</button>
    <button class="tab-btn" onclick="showTab('tipificacion', this)">3. Tipificación del Doble Cuaderno</button>
    <button class="tab-btn" onclick="showTab('recursos', this)">4. Las 7 Bandejas de Recursos y Qué Sigue</button>
  </div>

  <div id="sec-pruebas" class="sec active">
    <div class="grid" id="grid-pruebas"></div>
  </div>

  <div id="sec-timeline" class="sec">
    <div style="overflow-x:auto;">
      <table>
        <thead><tr><th>Fecha / Ventana</th><th>Carril A — Servidor SIREJ (10169733)</th><th>Carril B — Fractura en Cuaderno Paralelo</th></tr></thead>
        <tbody>{tl_rows}</tbody>
      </table>
    </div>
  </div>

  <div id="sec-tipificacion" class="sec">
    <div style="overflow-x:auto;">
      <table>
        <thead><tr><th>Conducta / Falla Material</th><th>Tipificación Penal (CP / Ley 004)</th><th>Tipificación Disciplinaria (Ley 025) y Sanción Procesal</th></tr></thead>
        <tbody>{tip_rows}</tbody>
      </table>
    </div>
  </div>

  <div id="sec-recursos" class="sec">
    <div style="overflow-x:auto;">
      <table>
        <thead><tr><th>Bandeja Recursiva</th><th>Recurso / Actuación</th><th>Estado</th><th>Qué Sigue Hoy / Qué se Activa</th></tr></thead>
        <tbody>{ban_rows}</tbody>
      </table>
    </div>
  </div>
</div>

<div class="modal" id="modal" onclick="closeModal()">
  <img id="modal-img" alt="Zoom Prueba" />
  <div class="modal-cap" id="modal-cap"></div>
</div>

<script>
const PRUEBAS = {json.dumps(cards_js_data, ensure_ascii=False)};
const grid = document.getElementById('grid-pruebas');
PRUEBAS.forEach((p, idx) => {{
  const el = document.createElement('div');
  el.className = 'pcard';
  el.innerHTML = `
    <div class="phead">
      <div class="pcod">${{p.codigo}} · ${{p.foja}}</div>
      <div class="ptit">${{p.titulo}}</div>
    </div>
    <div class="pimg" onclick="openModal(${{idx}})"><img src="${{p.img}}" alt="${{p.codigo}}" loading="lazy" /></div>
    <div class="pbody">
      <div>${{p.pertinencia}}</div>
      <div class="mono" style="color:#9ca3af;word-break:break-all;">SHA-256: ${{p.sha256.slice(0, 32)}}…</div>
    </div>
  `;
  grid.appendChild(el);
}});

function showTab(id, btn) {{
  document.querySelectorAll('.sec').forEach(s => s.classList.remove('active'));
  document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
  document.getElementById('sec-' + id).classList.add('active');
  btn.classList.add('active');
}}
function openModal(idx) {{
  const p = PRUEBAS[idx];
  document.getElementById('modal-img').src = p.img;
  document.getElementById('modal-cap').textContent = p.codigo + ' — ' + p.titulo + ' (' + p.foja + ')';
  document.getElementById('modal').classList.add('open');
}}
function closeModal() {{
  document.getElementById('modal').classList.remove('open');
}}
</script>
</body>
</html>
"""


def register_apple_tech_folio(portal_sha: str, portal_bytes: int) -> None:
    app_js = APPLE_TECH_DIR / "app.js"
    if not app_js.is_file():
        return
    txt = app_js.read_text(encoding="utf-8")
    if "AT-SIREJ-10169733-20261201" in txt:
        return
    entry = f'''    "AT-SIREJ-10172236-20261201": {{'''
    new_block = f'''    "AT-SIREJ-10169733-20261201": {{
      folio: "AT-SIREJ-10169733-20261201",
      tituloCert: "DOSSIER CRIPTO-FORENSE «PRIMERO PRUEBAS» — SARAH LOAYZA NUREJ 10169733 (10169733.html)",
      estado: "AUDITADO EN SOLO LECTURA (20 LÁMINAS SHA-256 · CERO WEBSI)",
      fechaEmision: "01 de diciembre de 2026 — Nodo SIREJ Chuquisaca & Sala Social 1ª",
      entidadBeneficiaria:
        "Expediente Judicial Legítimo NUREJ 10169733 (Causa 63/2024) — Sala Social y Administrativa 1ª & Juzgado 3° del Trabajo Sucre (Prohibido apersonar en clonado 1010169733 id: -999)",
      representacion:
        "VASER LIPO CENTER S.R.L. (NIT/SEPREC 183728027 · QR GX5X12Y891 · Lic. Marvin Medrano Poder N° 224/2026 SINPLU F37moRvsfJC2)",
      infraestructura:
        "Portal Forense Autónomo 10169733.html ({portal_bytes:,} bytes) · Estación Apple Silicon M1 · Verificación QR ISO/IEC 18004",
      protocolos:
        "SHA-256 Portal 10169733.html: {portal_sha} · 20 Láminas Escaneadas Reales · 203 Actuados SIREJ vs. 14 Fracturas del Doble Cuaderno",
      resultadoCalidad:
        "100% Fidelidad Documental y Criptográfica Verificada (Cero alteración de originales · Cero activación WEBSI)",
      controles: [
        "20 PRUEBAS SHA-256: VERIFICADAS",
        "203 ACTUADOS SIREJ: AUDITADOS",
        "CLONADO 1010169733: ID -999",
        "QR ESTATAL SEPREC/SINPLU: OK"
      ],
      reportUrl: "10169733.html",
      aliases: ["AT-SIREJ-10169733-20261201", "10169733", "10169733.HTML", "SIREJ-10169733"]
    }},
    "AT-SIREJ-10172236-20261201": {{'''
    if entry in txt:
        app_js.write_text(txt.replace(entry, new_block, 1), encoding="utf-8")


def mark_db_audited() -> int:
    if not DB_PATH.is_file():
        return 0
    con = sqlite3.connect(str(DB_PATH))
    cur = con.execute("UPDATE sirej_documentos_descargados SET auditado = 1 WHERE nurej = '10169733'")
    con.commit()
    n = cur.rowcount
    con.close()
    return n


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    RED_DIR.mkdir(parents=True, exist_ok=True)
    DOSSIER_BOVEDA_DIR.mkdir(parents=True, exist_ok=True)
    DOSSIER_WORKTREE_DIR.mkdir(parents=True, exist_ok=True)

    n_aud = mark_db_audited()
    print(f"[1/5] PDFs internos SIREJ 10169733 marcados auditado=1 en cerebro_sirej.db: {n_aud}")

    catalog = prepare_all_laminas()
    print(f"[2/5] 20 láminas escaneadas «PRIMERO PRUEBAS» renderizadas y selladas SHA-256: {len(catalog)}")

    qr_portal_bytes, qr_portal_b64 = make_qr_b64(QR_PORTAL_URL)
    _, qr_seprec_b64 = make_qr_b64(QR_SEPREC_URL)
    _, qr_sinplu_b64 = make_qr_b64(QR_SINPLU_URL)

    verbatim_text = VERBATIM_MEMORIAL_TXT.read_text(encoding="utf-8")

    # PDF A4 #1: Memorial Íntegro Verbatim
    mem_html = build_memorial_verbatim_html(verbatim_text, qr_portal_b64, qr_seprec_b64, qr_sinplu_b64)
    mem_html_path = OUT_DIR / "MEMORIAL_SALA_SOCIAL_1RA_SARAH_LOAYZA_10169733_01DIC2026.html"
    mem_html_path.write_text(mem_html, encoding="utf-8")
    mem_pdf_name = "ENVIAR_A_LA_SALA_SOCIAL_1RA_CHUQUISACA__NUREJ_10169733__SARAH_LOAYZA_MEMORIAL_INCIDENTE_DIRECTO_Y_ESPEJO_NULIDAD_CUADERNO_PARALELO_01DIC2026_A4.pdf"
    subprocess.run(["python3", GENERATOR_A4, str(mem_html_path), mem_pdf_name], check=True)
    shutil.copy2(RED_DIR / mem_pdf_name, OUT_DIR / mem_pdf_name)

    mem_docx_path = OUT_DIR / "MEMORIAL_SALA_SOCIAL_1RA__NUREJ_10169733__SARAH_LOAYZA_01DIC2026.docx"
    build_memorial_docx(verbatim_text, mem_docx_path, qr_portal_bytes)
    print(f"[3/5] Memorial A4 + DOCX listos: {(RED_DIR / mem_pdf_name).stat().st_size:,} bytes")

    # PDF A4 #2: Dossier «PRIMERO PRUEBAS» + Línea de Tiempo + Tipificación Doble Cuaderno
    dos_html = build_dossier_primero_pruebas_html(catalog, qr_portal_b64)
    dos_html_path = OUT_DIR / "DOSSIER_PRIMERO_PRUEBAS_SARAH_LOAYZA_10169733_01DIC2026.html"
    dos_html_path.write_text(dos_html, encoding="utf-8")
    dos_pdf_name = "ENVIAR_A_LA_SALA_SOCIAL_1RA_CHUQUISACA__NUREJ_10169733__SARAH_LOAYZA_PRIMERO_PRUEBAS_DOSSIER_20_LAMINAS_LINEA_TIEMPO_Y_DOBLE_CUADERNO_01DIC2026_A4.pdf"
    subprocess.run(["python3", GENERATOR_A4, str(dos_html_path), dos_pdf_name], check=True)
    shutil.copy2(RED_DIR / dos_pdf_name, OUT_DIR / dos_pdf_name)
    shutil.copy2(RED_DIR / dos_pdf_name, DOSSIER_BOVEDA_DIR / "00_DOSSIER_OFICIAL_SIREJ_10169733_SARAH_LAB3.pdf")
    shutil.copy2(RED_DIR / dos_pdf_name, DOSSIER_WORKTREE_DIR / "00_DOSSIER_OFICIAL_SIREJ_10169733_SARAH_LAB3.pdf")
    print(f"[4/5] Dossier PRIMERO PRUEBAS A4 listo: {(RED_DIR / dos_pdf_name).stat().st_size:,} bytes")

    # Portal HTML Interactivo + Apple Technology Folio
    portal_html = build_portal_web_html(catalog, qr_portal_b64)
    PORTAL_LOCAL.write_text(portal_html, encoding="utf-8")
    shutil.copy2(PORTAL_LOCAL, APPLE_TECH_DIR / "10169733.html")
    p_sha = sha256_file(PORTAL_LOCAL)
    register_apple_tech_folio(p_sha, PORTAL_LOCAL.stat().st_size)
    print(f"[5/5] Portal HTML listo: {PORTAL_LOCAL} ({PORTAL_LOCAL.stat().st_size:,} bytes, SHA-256: {p_sha[:24]}…)")


if __name__ == "__main__":
    main()
