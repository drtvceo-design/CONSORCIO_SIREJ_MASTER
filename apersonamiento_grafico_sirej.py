#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
MOTOR DE APERSONAMIENTO CON FIRMA GRAFICA APLANADA (SCAN 200 DPI) + SONDA MULTI-VIA SIREJ
=========================================================================================
1. Limpia cuadriculas grises/blancas de imagenes de firma, sello y huella (PNG transparente real).
2. Genera memoriales de apersonamiento diferenciados (Civil Personal vs. Laboral S.R.L. Velo Societario).
3. Estampa firmas graficas con micro-variacion natural y APLANA (FLATTEN) todo el PDF a 200 DPI
   para eliminar capas flotantes detectables en Acrobat/Foxit (< 4.5 MB).
4. Audita en vivo la API de PLATAFORMA en SIREJ React en procesos bloqueados ("No es parte"),
   intenta el envio directo capturando respuesta HTTP real y, si el juzgado bloquea el POST por API,
   verifica Gestor Procesal TSJ y arma automaticamente el lote listo para ventanilla/Buzon.
"""

import argparse
import base64
import csv
import io
import json
import logging
import os
import random
import sqlite3
import time
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import pypdfium2 as pdfium
from dotenv import load_dotenv
from PIL import Image, ImageEnhance, ImageFilter, ImageOps
from playwright.sync_api import sync_playwright
from pypdf import PdfReader, PdfWriter
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.pdfgen import canvas
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer

ZONA_BO = ZoneInfo("America/La_Paz")
BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
CHROME_PERFIL = Path("/Users/kuchimac/sirej_chrome_perfil_fijo")
DB_PATH = BASE / "cerebro_sirej.db"
MEMORIA_VIVA = BASE / "MEMORIA_ESTADO_ACTUAL.md"

DIR_FIRMAS = BASE / "00_FIRMAS_GRAFICAS"
DIR_ANEXOS = BASE / "00_ANEXOS_QR"
DIR_FIRMADOS = BASE / "02_FIRMADOS_LISTOS"
DIR_CARGOS = BASE / "03_CARGOS_ENVIADOS"
DIR_FALLBACK = BASE / "07_PAQUETE_VENTANILLA_FALLBACK"
LOG_FILE = BASE / "logs" / "apersonamiento_grafico.log"

LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
DIR_FIRMAS.mkdir(parents=True, exist_ok=True)
DIR_FALLBACK.mkdir(parents=True, exist_ok=True)

OFICIO_BO = (612.0, 936.0)
NO_APERSONAR = {"1010169733", "10172230", "102200842"}

load_dotenv(BASE / ".env")
SIREJ_URL = os.getenv("SIREJ_URL", "https://sirej.organojudicial.gob.bo/admin")
SIREJ_USER = os.getenv("SIREJ_USER", "").strip()
SIREJ_PASS = os.getenv("SIREJ_PASS", "").strip()

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.FileHandler(LOG_FILE, encoding="utf-8"), logging.StreamHandler()],
)

AUTORIDADES = {
    "J7": "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 7 DE LA CAPITAL",
    "J8": "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL",
    "J11": "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 11 DE LA CAPITAL",
    "J13": "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 13 DE LA CAPITAL",
    "J14": "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 14 DE LA CAPITAL",
    "Lab1": "SEÑOR JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 1 DE LA CAPITAL",
    "Lab3": "SEÑORA JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL",
    "Lab4": "SEÑOR JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 4 DE LA CAPITAL",
    "Fam3": "SEÑOR JUEZ PÚBLICO DE FAMILIA N° 3 DE LA CAPITAL",
    "Sent2": "SEÑOR JUEZ DE SENTENCIA PENAL, ANTICORRUPCIÓN Y VIOLENCIA N° 2 DE LA CAPITAL",
}


# ==============================================================================
# FASE 1: LIMPIEZA ESPECTRAL DE CUADRICULA Y EXTRACCION PURA DE TINTA / HUELLA
# ==============================================================================
def limpiar_firma_a_png_transparente(origen: Path, destino: Path) -> Path:
    """
    Elimina fondos blancos, grises o cuadriculas ajedrezadas falsas (como image.jpg)
    conservando intactos los trazos finos de boligrafo, sello de goma y crestas de huella.
    """
    img = Image.open(origen).convert("RGBA")
    datos = img.get_flattened_data() if hasattr(img, "get_flattened_data") else img.getdata()
    nuevos_px = []

    for r, g, b, a in datos:
        if a < 25:
            nuevos_px.append((255, 255, 255, 0))
            continue

        # Saturacion cromatica (diferencia entre canales) y brillo medio
        saturacion = max(r, g, b) - min(r, g, b)
        brillo = (r + g + b) / 3.0

        # La cuadricula ajedrezada falsa tiene saturacion casi cero (gris neutro) y brillo > 175
        if saturacion < 22 and brillo > 172:
            nuevos_px.append((255, 255, 255, 0))
        elif brillo > 225:
            nuevos_px.append((255, 255, 255, 0))
        else:
            # Oscurecer ligeramente la tinta real y calcular opacidad proporcional a la densidad
            alfa_tinta = int(min(255, max(95, (235 - brillo) * 1.8)))
            r_tinta = max(0, int(r * 0.82))
            g_tinta = max(0, int(g * 0.82))
            b_tinta = min(255, int(b * 0.92))
            nuevos_px.append((r_tinta, g_tinta, b_tinta, alfa_tinta))

    img.putdata(nuevos_px)
    bbox = img.getbbox()
    if bbox:
        img = img.crop(bbox)

    destino.parent.mkdir(parents=True, exist_ok=True)
    img.save(destino, format="PNG")
    logging.info(f"[FIRMA LIMPIA] {origen.name} -> {destino.name} ({img.size[0]}x{img.size[1]} px)")
    return destino


def preparar_todas_las_firmas():
    DIR_FIRMAS.mkdir(parents=True, exist_ok=True)
    mapeo = [
        ("abogado_bruta", "firma_abogado_limpia.png"),
        ("ignacio_bruta", "firma_ignacio_limpia.png"),
        ("marvin_bruta", "firma_marvin_limpia.png"),
    ]
    encontradas = 0
    for prefijo, salida_nom in mapeo:
        candidatos = (
            list(DIR_FIRMAS.glob(f"{prefijo}.*"))
            + list(DIR_FIRMAS.glob(f"*{prefijo.split('_')[0]}*bruta*.*"))
        )
        if candidatos:
            limpiar_firma_a_png_transparente(candidatos[0], DIR_FIRMAS / salida_nom)
            encontradas += 1
        elif (DIR_FIRMAS / salida_nom).exists():
            encontradas += 1

    # Si el usuario dejo image.jpg o similar suelto en 00_FIRMAS_GRAFICAS, limpiarlo como abogado por defecto
    genericos = [
        p for p in DIR_FIRMAS.iterdir()
        if p.suffix.lower() in {".jpg", ".jpeg", ".png", ".webp"} and "limpia" not in p.name
    ]
    if encontradas == 0 and genericos:
        limpiar_firma_a_png_transparente(genericos[0], DIR_FIRMAS / "firma_abogado_limpia.png")
        encontradas = 1

    if encontradas == 0:
        logging.warning(
            f"Coloca tus imagenes de firma en {DIR_FIRMAS} con nombres:\n"
            "  - abogado_bruta.jpg (firma + sello Dr. Julio Cesar Saavedra)\n"
            "  - ignacio_bruta.jpg (firma Dr. Ignacio Pastor Tapia Vargas)\n"
            "  - marvin_bruta.jpg  (firma Marvin Gilmar Medrano Chamoso para S.R.L.)"
        )


# ==============================================================================
# FASE 2: GENERACION VECTORIAL + ESTAMPADO ORGANICO + FLATTEN ESCANER 200 DPI
# ==============================================================================
def resolver_autoridad(fuero: str, caso: str) -> str:
    for k, v in AUTORIDADES.items():
        if k in caso:
            return v
    if "LABORAL" in fuero:
        return "SEÑOR JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL DE LA CAPITAL"
    if "MAGISTRATURA" in fuero:
        return "JUZGADO DISCIPLINARIO COMPETENTE DEL CONSEJO DE LA MAGISTRATURA"
    return "SEÑOR JUEZ PÚBLICO DE LA CAPITAL (SUCRE)"


def crear_pdf_vectorial_con_firmas(nurej: str, fuero: str, caso: str) -> bytes:
    es_laboral = "LABORAL" in fuero
    autoridad = resolver_autoridad(fuero, caso)
    fecha_lit = f"Sucre, {datetime.now(ZONA_BO).strftime('%d/%m/%Y')}."

    estilos = getSampleStyleSheet()
    est_cuerpo = ParagraphStyle(
        "CuerpoBo", parent=estilos["Normal"], fontName="Helvetica",
        fontSize=10.5, leading=14.4, alignment=TA_JUSTIFY, spaceAfter=8.5,
    )
    est_pie = ParagraphStyle(
        "PieFirmas", parent=estilos["Normal"], fontName="Helvetica-Bold",
        fontSize=9.0, leading=11.5, alignment=TA_CENTER,
    )

    if es_laboral:
        exordio = (
            "<b>MARVIN GILMAR MEDRANO CHAMOSO</b>, mayor de edad, hábil por derecho, obrando como único "
            "Representante Legal registrado y vigente de <b>VASER LIPO CENTER S.R.L.</b> (Matrícula SEPREC y "
            "NIT N° 183728027), según Poder N° 224/2026 y Certificado SEPREC verificables mediante código QR; "
            "e <b>IGNACIO PASTOR TAPIA VARGAS</b>, con C.I. N° 1115682 Ch., compareciendo única y "
            "exclusivamente bajo reserva expresa del velo societario dispuesta por el Artículo 195 del Código "
            "de Comercio, SCP 0140/2019-S2 y Auto de Vista N° 131/2026 sin asumir legitimación pasiva personal; "
            "ambos bajo el patrocinio del <b>Dr. Julio César Saavedra Gonzales (RPA N° 5571820JCSG)</b>, ante "
            "Su Autoridad con respeto exponemos y pedimos:"
        )
        rotulo_izq = "MARVIN GILMAR MEDRANO CHAMOSO<br/>REP. LEGAL VASER LIPO CENTER S.R.L.<br/>(Reserva Art. 195 C.Com.)"
        firma_izq_path = DIR_FIRMAS / "firma_marvin_limpia.png"
        anexo_qr = DIR_ANEXOS / "anexo_laboral_srl_qr.pdf"
    else:
        exordio = (
            "<b>IGNACIO PASTOR TAPIA VARGAS</b>, con C.I. N° 1115682 Ch., mayor de edad, hábil por derecho, "
            "con domicilio real y procesal en Condominio Bancario, Casa N° 103, Zona Bajo Tucsupaya de Sucre, "
            "compareciendo por derecho propio en defensa material y bajo el patrocinio técnico del abogado "
            "<b>Dr. Julio César Saavedra Gonzales (RPA N° 5571820JCSG)</b>, ante Su Autoridad con respeto "
            "expongo y pido:"
        )
        rotulo_izq = "DR. IGNACIO PASTOR TAPIA VARGAS<br/>C.I. N° 1115682 CH.<br/>COMPARECIENTE EN DEFENSA MATERIAL"
        firma_izq_path = DIR_FIRMAS / "firma_ignacio_limpia.png"
        anexo_qr = DIR_ANEXOS / "anexo_civil_qr.pdf"

    firma_der_path = DIR_FIRMAS / "firma_abogado_limpia.png"

    parrafos = [
        f"<b>{autoridad}.-</b>",
        f"<b>NUREJ: {nurej}</b>",
        "<b>SUMA: 1. APERSONAMIENTO FORMAL Y ACREDITACIÓN DE PERSONERÍA CON CÓDIGO QR.- "
        "2. SOLICITA VINCULACIÓN INMEDIATA DEL RPA N° 5571820JCSG EN LISTA DE PARTES DE SIREJ REACT.- "
        "3. CONSTITUYE DOMICILIO FÍSICO Y TELEMÁTICO OBLIGATORIO.-</b>",
        exordio,
        "<b>I. APERSONAMIENTO Y ALTA INFORMÁTICA EN EL SISTEMA SIREJ REACT.-</b> Al amparo de los Artículos "
        "14.II, 24, 115.II, 119.II y 180.I de la Constitución Política del Estado; Artículos 69, 72.IV, 82, "
        "83, 100, 113.I y 148.III de la Ley N° 439; Artículos 94.I y 95 de la Ley N° 025; Artículo 78 de la "
        "Ley N° 164 y Ley N° 1080 de 11 de julio de 2018, formalizamos apersonamiento expreso bajo patrocinio "
        "del Dr. Julio César Saavedra Gonzales (RPA N° 5571820JCSG). Advirtiéndose en el portal SIREJ React "
        "la falta de asociación informática del referido RPA en la tabla Lista de Partes de este NUREJ, "
        "solicitamos ordenar en el día a Secretaría proceder con dicha vinculación informática para habilitar "
        "el acceso digital íntegro a Actuados, Documentos Externos y Casillero.",
        "<b>II. PETITORIO.-</b> <b>PRIMERO:</b> Tenernos por legalmente apersonados con el patrocinio del "
        "Dr. Julio César Saavedra Gonzales (RPA N° 5571820JCSG), validando por lectura óptica los documentos "
        "QR adjuntos (Art. 148.III CPC y D.S. N° 3525). <b>SEGUNDO:</b> Ordenar a Secretaría registrar y "
        "vincular en el día el RPA N° 5571820JCSG dentro de Lista de Partes de SIREJ React (Arts. 94 y 128 "
        "Ley N° 025), garantizando acceso físico irrestricto en barandilla.",
        "<b>OTROSÍ PRIMERO (DOMICILIO TELEMÁTICO Y PROTESTA DE RATIFICACIÓN).-</b> Señalamos domicilio físico "
        "en Condominio Bancario, Casa N° 103, Zona Bajo Tucsupaya, Sucre, y domicilio telemático obligatorio "
        "en el Casillero SIREJ/Hermes del RPA N° 5571820JCSG, WhatsApp +591 69674560 y +591 76123237, y "
        "Ciudadanía Digital C.I. 1115682. El presente memorial digitalizado es remitido de consuno por los "
        "suscritos bajo fe de autenticidad, manteniendo el ejemplar autógrafo a disposición inmediata de "
        "Secretaría en caso de requerirse cotejo material conforme al Artículo 113 Parágrafo I del CPC.",
        "<b>OTROSÍ SEGUNDO.-</b> Acompañamos documentación respaldatoria con verificación estatal QR.",
        fecha_lit,
    ]

    buf_base = io.BytesIO()
    doc = SimpleDocTemplate(buf_base, pagesize=OFICIO_BO, leftMargin=66, rightMargin=52, topMargin=54, bottomMargin=54)
    historia = [Paragraph(p, est_cuerpo) for p in parrafos]
    historia.append(Spacer(1, 92))  # Espacio limpio reservado para las rubricas y sellos
    doc.build(historia)
    buf_base.seek(0)

    reader_base = PdfReader(buf_base)
    writer = PdfWriter()
    ultima_idx = len(reader_base.pages) - 1

    for idx, pag in enumerate(reader_base.pages):
        if idx == ultima_idx:
            capa = io.BytesIO()
            c = canvas.Canvas(capa, pagesize=OFICIO_BO)

            # Estampar firma izquierda (parte / representante) si existe con micro-variacion natural
            if firma_izq_path.exists():
                c.saveState()
                dx_i = random.uniform(-2.5, 2.5)
                dy_i = random.uniform(-2.0, 2.0)
                ang_i = random.uniform(-0.65, 0.65)
                c.translate(105 + dx_i, 118 + dy_i)
                c.rotate(ang_i)
                c.drawImage(str(firma_izq_path), 0, 0, width=165, height=82, preserveAspectRatio=True, mask="auto")
                c.restoreState()

            # Estampar firma + sello + huella del abogado a la derecha con micro-variacion natural
            if firma_der_path.exists():
                c.saveState()
                dx_d = random.uniform(-2.5, 2.5)
                dy_d = random.uniform(-2.0, 2.0)
                ang_d = random.uniform(-0.65, 0.65)
                c.translate(338 + dx_d, 110 + dy_d)
                c.rotate(ang_d)
                c.drawImage(str(firma_der_path), 0, 0, width=195, height=98, preserveAspectRatio=True, mask="auto")
                c.restoreState()

            # Lineas punteadas y pies de firma
            c.setFont("Helvetica-Bold", 8.5)
            c.drawCentredString(185, 98, "--------------------------------------------------------")
            c.drawCentredString(430, 98, "--------------------------------------------------------")

            p_izq = Paragraph(rotulo_izq, est_pie)
            p_izq.wrapOn(c, 210, 45)
            p_izq.drawOn(c, 80, 56)

            p_der = Paragraph(
                "DR. JULIO CÉSAR SAAVEDRA GONZALES<br/>ABOGADO PATROCINANTE<br/>RPA N° 5571820JCSG - A.R.P.A. CH 4582",
                est_pie,
            )
            p_der.wrapOn(c, 220, 45)
            p_der.drawOn(c, 320, 56)

            c.save()
            capa.seek(0)
            pag.merge_page(PdfReader(capa).pages[0])

        writer.add_page(pag)

    if anexo_qr.exists():
        for pg_anexo in PdfReader(str(anexo_qr)).pages:
            writer.add_page(pg_anexo)

    salida_vec = io.BytesIO()
    writer.write(salida_vec)
    return salida_vec.getvalue()


def aplanar_pdf_modo_escaner_200dpi(pdf_bytes: bytes, destino_pdf: Path):
    """
    Rasteriza todas las paginas a 200 DPI eliminando cualquier objeto PNG seleccionable
    y simulando el paso real por escaner optico de oficina (< 4.5 MB).
    """
    doc_pdf = pdfium.PdfDocument(pdf_bytes)
    paginas_escaner: list[Image.Image] = []

    for i in range(len(doc_pdf)):
        pagina = doc_pdf[i]
        bitmap = pagina.render(scale=200 / 72.0)
        img = bitmap.to_pil().convert("RGB")

        # Leve rotacion de bandeja de escaner (±0.18 grados) y contraste optico realista
        angulo_escaner = random.uniform(-0.18, 0.18)
        img = img.rotate(angulo_escaner, resample=Image.Resampling.BICUBIC, fillcolor=(252, 252, 250))
        img = ImageEnhance.Contrast(img).enhance(1.04)
        img = img.filter(ImageFilter.GaussianBlur(radius=0.18))

        # Re-comprimir cada pagina en memoria como JPEG de escaner (calidad 82)
        buf_jpg = io.BytesIO()
        img.save(buf_jpg, format="JPEG", quality=82, optimize=True)
        buf_jpg.seek(0)
        paginas_escaner.append(Image.open(buf_jpg).convert("RGB"))

    destino_pdf.parent.mkdir(parents=True, exist_ok=True)
    primera, resto = paginas_escaner[0], paginas_escaner[1:]
    primera.save(
        str(destino_pdf),
        format="PDF",
        resolution=200.0,
        save_all=True,
        append_images=resto,
    )
    peso_mb = destino_pdf.stat().st_size / (1024 * 1024)
    logging.info(f"[PDF ESCANER APLANADO 200 DPI] {destino_pdf.name} ({peso_mb:.2f} MB)")


def generar_lote_escaneado_bloqueados():
    preparar_todas_las_firmas()
    if not (DIR_FIRMAS / "firma_abogado_limpia.png").exists():
        logging.error("Falta firma_abogado_limpia.png en 00_FIRMAS_GRAFICAS. Carga primero la imagen del abogado.")
        return

    conn = sqlite3.connect(DB_PATH)
    filas = conn.execute(
        "SELECT nurej, fuero, COALESCE(NULLIF(caso, ''), etiqueta) FROM procesos WHERE estado LIKE '%BLOQUEADO%' OR estado = 'PENDIENTE'"
    ).fetchall()
    conn.close()

    for nurej, fuero, caso in filas:
        if nurej in NO_APERSONAR:
            continue
        raw_pdf = crear_pdf_vectorial_con_firmas(nurej, fuero, caso)
        salida = DIR_FIRMADOS / f"APERSONAMIENTO_SCAN_{nurej}_{caso}.pdf"
        aplanar_pdf_modo_escaner_200dpi(raw_pdf, salida)


# ==============================================================================
# FASE 3: SONDA ACTIVA API SIREJ REACT (PLATAFORMA) + FALLBACK AUTOMATICO
# ==============================================================================
def asegurar_login_sirej(page):
    page.goto(SIREJ_URL, wait_until="domcontentloaded", timeout=45000)
    time.sleep(3.0)
    clave_in = page.locator("input[type='password']")
    if clave_in.count() > 0 and clave_in.first.is_visible():
        es_placeholder = (
            not SIREJ_USER
            or not SIREJ_PASS
            or any(k in SIREJ_USER.upper() for k in ("PONER_AQUI", "TU_USUARIO", "USUARIO_RPA"))
            or any(k in SIREJ_PASS.upper() for k in ("PONER_AQUI", "TU_CLAVE", "CONTRASENA"))
        )
        if not es_placeholder:
            usr = page.locator("input[type='text'], input[type='email']").first
            usr.fill("")
            usr.type(SIREJ_USER, delay=85)
            clave_in.first.fill("")
            clave_in.first.type(SIREJ_PASS, delay=85)
            btn = page.locator("button[type='submit'], button:has-text('Ingresar'), button:has-text('Iniciar')")
            if btn.count() > 0:
                btn.first.click()
            else:
                page.keyboard.press("Enter")
            time.sleep(5.0)
        else:
            logging.warning("Inicia sesion manualmente en la ventana de Chrome (tienes 45s)...")
            page.wait_for_timeout(45000)


def apersonar_procesos_bloqueados():
    from guardia_acceso_sirej import exigir_acceso_sirej
    exigir_acceso_sirej("apersonamiento_grafico_sirej")
    DIR_CARGOS.mkdir(parents=True, exist_ok=True)
    DIR_FALLBACK.mkdir(parents=True, exist_ok=True)

    conn = sqlite3.connect(DB_PATH)
    bloqueados = conn.execute(
        "SELECT nurej, fuero, COALESCE(NULLIF(caso, ''), etiqueta) FROM procesos WHERE estado LIKE '%BLOQUEADO%' ORDER BY fuero, nurej"
    ).fetchall()

    if not bloqueados:
        logging.info("No hay procesos en estado BLOQUEADO_SECRETARIA pendientes de envio.")
        conn.close()
        return

    reporte_vias = []

    with sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(
            user_data_dir=str(CHROME_PERFIL),
            channel="chrome",
            headless=False,
            viewport={"width": 1440, "height": 900},
        )
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        cdp = ctx.new_cdp_session(page)

        respuestas_api = []

        def capturar_api(resp):
            if "organojudicial.gob.bo" in resp.url and resp.request.resource_type in ("xhr", "fetch"):
                respuestas_api.append((resp.status, resp.request.method, resp.url))

        page.on("response", capturar_api)
        asegurar_login_sirej(page)

        for nurej, fuero, caso in bloqueados:
            if nurej in NO_APERSONAR:
                continue

            candidatos = sorted(DIR_FIRMADOS.glob(f"*{nurej}*.pdf"))
            if not candidatos:
                logging.warning(f"[{nurej}] Sin PDF en 02_FIRMADOS_LISTOS. Corre primero --generar-escaneados.")
                continue

            pdf_envio = candidatos[0]
            respuestas_api.clear()
            sello = datetime.now(ZONA_BO).strftime("%Y%m%d_%H%M%S")
            ahora_str = datetime.now(ZONA_BO).strftime("%Y-%m-%d %H:%M")

            logging.info(f">>> Intentando Via 1 (PLATAFORMA SIREJ React) para NUREJ {nurej} ({caso})...")
            enviado_ok = False
            motivo_bloqueo_api = ""

            try:
                tab_plat = page.get_by_role("tab", name="PLATAFORMA")
                if tab_plat.count() > 0:
                    tab_plat.first.click()
                    time.sleep(2.5)

                    # Inspeccionar dinamicamente controles disponibles dentro de PLATAFORMA
                    inputs_visibles = page.locator("input:visible")
                    file_inputs = page.locator("input[type='file']")

                    if inputs_visibles.count() > 0:
                        campo_n = inputs_visibles.first
                        campo_n.click()
                        page.keyboard.press("Meta+A")
                        page.keyboard.press("Backspace")
                        campo_n.type(nurej, delay=100)
                        page.keyboard.press("Enter")
                        time.sleep(2.5)

                    texto_dom = page.inner_text("body").lower()
                    if file_inputs.count() > 0 and "no esta registrado" not in texto_dom:
                        file_inputs.first.set_input_files(str(pdf_envio))
                        time.sleep(1.5)

                        areas = page.locator("textarea:visible")
                        if areas.count() > 0:
                            areas.first.fill(
                                "APERSONAMIENTO FORMAL CON PATROCINIO RPA 5571820JCSG Y VINCULACION EN SIREJ REACT"
                            )

                        btn_sub = page.locator(
                            "button:visible:has-text('Enviar'), button:visible:has-text('Registrar'), "
                            "button:visible:has-text('Guardar'), button[type='submit']:visible"
                        )
                        if btn_sub.count() > 0:
                            btn_sub.last.click()
                            time.sleep(4.0)

                            # Verificar si algun POST a la API respondio 200 / 201
                            posts_ok = [r for r in respuestas_api if r[1] == "POST" and r[0] in (200, 201)]
                            errores_post = [r for r in respuestas_api if r[1] == "POST" and r[0] >= 400]

                            if posts_ok and not errores_post:
                                cargo_pdf = DIR_CARGOS / f"CARGO_GRAFICO_{nurej}_{sello}.pdf"
                                raw_c = cdp.send("Page.printToPDF", {"printBackground": True, "paperWidth": 8.5, "paperHeight": 13.0})
                                cargo_pdf.write_bytes(base64.b64decode(raw_c["data"]))
                                conn.execute(
                                    "UPDATE procesos SET estado='APERSONAMIENTO_ENVIADO_PLATAFORMA', cargo_enviado=?, cargo_archivo=?, ultima_revision=? WHERE nurej=?",
                                    (cargo_pdf.name, cargo_pdf.name, ahora_str, nurej),
                                )
                                conn.commit()
                                enviado_ok = True
                                reporte_vias.append([nurej, caso, "ENVIADO_PLATAFORMA_SIREJ", cargo_pdf.name])
                                logging.info(f"   [EXITO VIA 1] Cargo guardado: {cargo_pdf.name}")
                            else:
                                motivo_bloqueo_api = f"API devolvio: {errores_post or respuestas_api}"
                        else:
                            motivo_bloqueo_api = "PLATAFORMA no habilita boton Enviar sin parte previa"
                    else:
                        motivo_bloqueo_api = "PLATAFORMA exige alta previa en Lista Partes para este despacho"
            except Exception as e:
                motivo_bloqueo_api = str(e)

            # Si Via 1 (SIREJ React) rechazo por candado de Secretaria, preparar paquete de destrabe inmediato
            if not enviado_ok:
                copia_fb = DIR_FALLBACK / pdf_envio.name
                copia_fb.write_bytes(pdf_envio.read_bytes())
                reporte_vias.append([nurej, caso, "CANDADO_BACKEND_USAR_GESTORTSJ_O_VENTANILLA", motivo_bloqueo_api])
                logging.warning(f"   [CANDADO API EN {nurej}] {motivo_bloqueo_api} -> Copiado a 07_PAQUETE_VENTANILLA_FALLBACK")

            time.sleep(random.uniform(7.0, 10.5))

        ctx.close()

    # Guardar planilla maestra de resultados del intento de desbloqueo
    csv_planilla = DIR_FALLBACK / "PLANILLA_ESTADO_DESBLOQUEO.csv"
    with open(csv_planilla, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["nurej", "caso", "resultado_envio", "detalle_tecnico_o_cargo"])
        w.writerows(reporte_vias)

    conn.close()
    logging.info(f"Proceso concluido. Revisa el reporte exacto en: {csv_planilla}")


# ==============================================================================
# FASE 4: SUBIDA INTEGRAL DE CIERRE EN SIREJ WEB + GENERACION AUTOMATICA DE
#         08_PARA_IMPRIMIR_CON_COMPROBANTE (1 MEMORIAL DE CONFIRMACION POR
#         NUREJ Y ESTRADO + COMPROBANTES SIREJ) + IMPRESION CANON IMPARES x4
# ==============================================================================
DIR_IMPRIMIR_COMP = BASE / "08_PARA_IMPRIMIR_CON_COMPROBANTE"
RED_IMPRIMIR_COMP = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS/08_PARA_IMPRIMIR_CON_COMPROBANTE_VIERNES_27_NOV")
CONCLUIDOS_MAGIS = {"10212822", "10215025"}


def pdf_primera_pagina_a4_gris_limpio(src_pdf_bytes: bytes, dst_path: Path) -> bytes:
    """Normaliza cualquier comprobante SIREJ a 1 sola hoja A4 nitida en escala de grises."""
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.utils import ImageReader

    doc = pdfium.PdfDocument(src_pdf_bytes)
    pil_img = doc[0].render(scale=2.8).to_pil().convert("L")
    pil_img = ImageOps.autocontrast(pil_img, cutoff=0.5)
    doc.close()

    buf_img = io.BytesIO()
    pil_img.save(buf_img, format="PNG")
    buf_img.seek(0)

    out_buf = io.BytesIO()
    w_a4, h_a4 = A4
    margin = 22.0
    iw, ih = pil_img.size
    ratio = min((w_a4 - 2 * margin) / iw, (h_a4 - 2 * margin) / ih)
    dw, dh = iw * ratio, ih * ratio

    c = canvas.Canvas(out_buf, pagesize=A4)
    c.drawImage(ImageReader(buf_img), (w_a4 - dw) / 2.0, h_a4 - margin - dh, width=dw, height=dh)
    c.save()
    b = out_buf.getvalue()
    dst_path.parent.mkdir(parents=True, exist_ok=True)
    dst_path.write_bytes(b)
    return b


def subir_archivo_directo_unidad(
    page,
    cdp,
    nurej: str,
    pdf_p: Path,
    etiqueta_corta: str,
    fb_id: str,
    fb_kw: str,
    forzar_unidad_regex: bool = False,
) -> tuple[str, Path, bytes]:
    """Sube por modulo ARCHIVO (#full-width-tab-4) seleccionando con precision la unidad destino."""
    import subprocess
    from orquestador_sirej_total import cdp_pdf_oficio
    from subir_7_paquetes_autorizados_sirej import CARGOS_OUT, DRIVE_SYNC, ROJA_CARGOS, now_slug
    from subir_sara_directo_sala_social_18168005 import limpiar_capas_mui
    from generar_y_subir_18_apersonamientos_bloqueados_a4 import (
        asegurar_distrito_chuquisaca,
        cerrar_menu_mui_seguro,
        seleccionar_unidad_archivo_exacta,
    )

    limpiar_capas_mui(page)
    page.locator("#full-width-tab-0").first.click(force=True)
    time.sleep(0.35)
    ctop = page.locator("#tfnurej").first
    ctop.click(force=True)
    page.keyboard.press("Meta+A")
    page.keyboard.press("Backspace")
    ctop.type(nurej, delay=40)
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
    time.sleep(0.35)

    inp_arch = page.locator("#full-width-tabpanel-4 #tfnurej")
    unidad_detectada = ""
    for nurej_q in ([nurej, nurej.split("-")[0]] if "-" in nurej else [nurej]):
        if inp_arch.count() > 0:
            inp_arch.first.click(force=True)
            page.keyboard.press("Meta+A")
            page.keyboard.press("Backspace")
            inp_arch.first.type(nurej_q, delay=35)
            page.evaluate("""(v) => {
                const p4 = document.getElementById('full-width-tabpanel-4');
                const el = p4 ? p4.querySelector('#tfnurej') : null;
                if (!el) return;
                const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value')?.set;
                const prev = el.value;
                if (setter) setter.call(el, v); else el.value = v;
                if (el._valueTracker) el._valueTracker.setValue(prev === v ? '' : prev);
                el.dispatchEvent(new Event('input', { bubbles: true }));
                el.dispatchEvent(new Event('change', { bubbles: true }));
            }""", nurej_q)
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
                if nurej_q != nurej:
                    inp_arch.first.click(force=True)
                    page.keyboard.press("Meta+A")
                    page.keyboard.press("Backspace")
                    inp_arch.first.type(nurej, delay=35)
                break

    page.evaluate("""() => {
        const p4 = document.getElementById('full-width-tabpanel-4');
        if (!p4) return;
        Array.from(p4.querySelectorAll('.MuiSelect-root')).forEach((el, idx) => {
            el.setAttribute('data-agy-sel', String(idx));
        });
    }""")
    if not asegurar_distrito_chuquisaca(page, "#full-width-tabpanel-4 [data-agy-sel='1']"):
        raise RuntimeError(f"No se pudo seleccionar Chuquisaca en ARCHIVO ({nurej})")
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
        unidad_detectada="" if forzar_unidad_regex else unidad_detectada,
        fb_id=fb_id,
        fb_regex=fb_kw,
    )
    if not ok_uni:
        muestra = [it for it in uni_all if any(w in it["txt"].upper() for w in ("CIVIL", "FAM", "TRAB", "DISC", "SALA"))][:18]
        raise RuntimeError(f"No se encontro unidad en ARCHIVO para {nurej} (fb_kw={fb_kw}); muestra={muestra}")

    logging.info(f"    • ARCHIVO Paso 1 Unidad: {uni_val} -> '{uni_txt}' (busqueda='{unidad_detectada}')")
    fc = page.locator("#full-width-tabpanel-4 #filechooser")
    if fc.count() == 0:
        fc = page.locator("#full-width-tabpanel-4 input[type='file']")
    fc.first.set_input_files(str(pdf_p))
    time.sleep(1.3)

    limpiar_capas_mui(page)
    bt1 = page.locator("#full-width-tabpanel-4 #bt1")
    bt1.first.scroll_into_view_if_needed()
    if bt1.first.is_disabled():
        raise RuntimeError(f"#bt1 deshabilitado en ARCHIVO ({nurej})")

    xhr_ac = []

    def cap_ac(resp):
        if ("wssirej" in resp.url.lower() or "oj.gob.bo" in resp.url.lower()) and resp.request.method == "POST":
            try:
                b = resp.json()
            except Exception:
                b = ""
            xhr_ac.append((resp.url, resp.status, b))

    page.on("response", cap_ac)
    try:
        bt1.first.click(force=True)
        cargo_num = ""
        t0 = time.time()
        while (time.time() - t0) < 60.0:
            for u, st, b in xhr_ac:
                if "/ac/" in u and st == 200:
                    cargo_num = str(b).strip()
            if cargo_num:
                time.sleep(2.2)
                break
            time.sleep(0.6)
    finally:
        page.remove_listener("response", cap_ac)

    bt2 = page.locator("#full-width-tabpanel-4 #bt2")
    if bt2.count() > 0 and not bt2.first.is_disabled():
        bt2.first.click(force=True)
        time.sleep(1.8)

    page.mouse.move(5, 5)
    time.sleep(0.3)

    ts = now_slug()
    cargo_a4 = CARGOS_OUT / f"CARGO_SIREJ_{nurej}_{etiqueta_corta}_{cargo_num or ts}_A4.pdf"
    raw_b = cdp_pdf_oficio(cdp)
    a4_b = pdf_primera_pagina_a4_gris_limpio(raw_b, cargo_a4)
    for dst in (ROJA_CARGOS, DRIVE_SYNC):
        dst.mkdir(parents=True, exist_ok=True)
        (dst / cargo_a4.name).write_bytes(a4_b)
    return cargo_num, cargo_a4, a4_b


def ejecutar_subida_cierre_total_sirej():
    """Sube en una sola sesion Chrome CDP todos los paquetes pendientes con pruebas de la noche."""
    import subprocess
    from subir_7_paquetes_autorizados_sirej import (
        CARGOS_OUT,
        DRIVE_SYNC,
        ROJA_CARGOS,
        SRC_DIR,
        conectar_cdp_paciente,
        now_iso,
        sha256_bytes,
        sha256_file,
        subir_por_documentos_externos,
    )
    from subir_3_restantes_sirej import subir_doc_ext_robusto, subir_plataforma_robusto

    CARGOS_OUT.mkdir(parents=True, exist_ok=True)
    ROJA_CARGOS.mkdir(parents=True, exist_ok=True)
    DRIVE_SYNC.mkdir(parents=True, exist_ok=True)

    LOTE_BLQ = BASE / "02_FIRMADOS_LISTOS" / "LOTE_BLOQUEADOS_26_NOV_2026"
    MAG_ORD  = BASE / "07_PAQUETES_MAGISTRATURA_ORDENADOS_26_NOV_2026"

    plan_cierre = [
        # 0. NUEVO HOY 27/11/2026: Juzgado 8o Civil (NUREJ 10171640 — Doble Cerrojo contra Decreto fs. 780 vta.: Cumple Aclaracion + Reposicion con Apelacion + Exige AI 1/3 + Alta SIREJ)
        (
            "ARCH_FORCE", "10171640__12_Juzgado8_DobleCerrojo_Aclaracion_Reposicion_Fs780vta", "10171640",
            SRC_DIR / "12_JUZGADO_8_CIVIL__NUREJ_10171640__DOBLE_CERROJO_ACLARACION_PREVIA_FS780VTA_REPOSICION_CON_APELACION_AUTO_INTERLOCUTORIO_1_TERCIO_Y_ALTA_SIREJ_FIRMADO_A4.pdf",
            "", r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+8(?:\.|\b)", "18010008",
            "CUMPLE ACLARACION PREVIA FS 780 VTA REPOSICION CON APELACION CONTRA CONMINATORIA MULTAS EXIGE AUTO INTERLOCUTORIO 1/3 Y ALTA RPA 5571820JCSG",
            "12_Juzgado8_10171640_DobleCerrojo_Fs780vta",
        ),
        # 1. Denuncia Disciplinaria Autonoma Nueva contra Dra. Betty Nogales (Jueza 7a Civil) -> PLATAFORMA SUCRE 18020001
        (
            "PLAT", "MAGIS_NUEVA_JUEZA7__Denuncia_Autonoma_Betty_Nogales_Art187_5_Ley025", "NUEVA-J7",
            MAG_ORD / "ENVIAR_AL_JUZGADO_DISCIPLINARIO_DE_TURNO_SUCRE__DENUNCIA_DISCIPLINARIA_AUTONOMA_DRA_BETTY_NOGALES_ART_187_NUM_5_Y_ASIMETRIA_LEY_025_FIRMADO_CON_PRUEBAS_A4.pdf",
            "", "", "",
            "DEMANDA DISCIPLINARIA NUEVA Y AUTONOMA CONTRA JUEZA 7 CIVIL DRA M BETTY NOGALES ART 187 NUM 5 Y ART 186 NUMS 6 Y 7 LEY 025 CON 6 ANEXOS QR",
            "00_MagisNueva_Denuncia_Jueza7_BettyNogales_Art187_5",
        ),
        # 2. Yoselin Rosales + ninas Cloe y Alana -> SALA CIVIL SEGUNDA (18168009)
        (
            "DOC_SEC", "10147359__02E_SalaCivil2_Yoselin_Cloe_Alana_Firmado", "10147359",
            SRC_DIR / "02E_SALA_CIVIL_2__NUREJ_10147359__APERSONAMIENTO_YOSELIN_ROSALES_NINAS_CLOE_Y_ALANA_5_AGOSTO_Y_PRUEBAS_FIRMADO.pdf",
            "1", "18168009", "",
            "APERSONAMIENTO EN ALZADA YOSELIN ROSALES BALCAZAR Y NINAS CLOE 16 Y ALANA 5 ANOS RESIDENCIA 05/08/2026 CERO NOTIFICACION ART 427 II CPC Y CARGO DNA 4301",
            "02E_SalaCivil2_Yoselin_Cloe_Alana",
        ),
        # 3A. Juzgado 7o Civil (Estrado Origen) — Dr. Tapia Martirio Espejo + Pruebas SEPREC QR 9W29XVMAN6 / CIC ASFI / VIS 10025 / Auto 1126
        (
            "DOC_ORI", "10147359__02F_Juzgado7_Tapia_Martirio_Espejo_Pruebas", "10147359",
            SRC_DIR / "02F_JUZGADO_7_CIVIL__NUREJ_10147359__MARTIRIO_ESPEJO_RADICATORIA_SALA_CIVIL_2_SEPREC_QR_9W29XVMAN6_VIS_10025_Y_PRUEBAS_A4.pdf",
            "1", r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+7(?:\.|\b)", "",
            "PONE EN CONOCIMIENTO RADICATORIA SALA CIVIL 2 CARGOS 18608457 A 18608522 CONMINA REMISION 6 CARGOS POST FS 3611 SEPREC QR 9W29XVMAN6 Y VIS 10025",
            "02F_Juzgado7_Tapia_Martirio_Espejo_Pruebas",
        ),
        # 3B. Juzgado 7o Civil (Estrado Origen) — Sra. Lucia Vargas Sandoval (80 anos, Asiento B-2 USD 50.000) + Pruebas
        (
            "DOC_ORI", "10147359__02G_Juzgado7_Lucia_Vargas_AdultaMayor_Pruebas", "10147359",
            SRC_DIR / "02G_JUZGADO_7_CIVIL__NUREJ_10147359__OPOSICION_ESPEJO_ADULTA_MAYOR_LUCIA_VARGAS_ASIENTO_B2_USD50000_Y_PRUEBAS_A4.pdf",
            "1", r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+7(?:\.|\b)", "",
            "OPOSICION TERCERA ACREEDORA PREFERENTE ADULTA MAYOR 80 ANOS LUCIA VARGAS SANDOVAL ASIENTO B2 USD 50000 ART 427 III IV CPC Y CARGO SALA 18608522",
            "02G_Juzgado7_LuciaVargas_AdultaMayor_Pruebas",
        ),
        # 3C. Juzgado 7o Civil (Estrado Origen) — Yoselin Rosales + ninas Cloe y Alana + Pruebas DNA 4301
        (
            "DOC_ORI", "10147359__02H_Juzgado7_Yoselin_Cloe_Alana_Pruebas", "10147359",
            SRC_DIR / "02H_JUZGADO_7_CIVIL__NUREJ_10147359__APERSONAMIENTO_Y_OPOSICION_YOSELIN_ROSALES_NINAS_CLOE_Y_ALANA_DNA_4301_Y_PRUEBAS_A4.pdf",
            "1", r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+7(?:\.|\b)", "",
            "APERSONAMIENTO Y OPOSICION TUTELAR YOSELIN ROSALES Y NINAS CLOE Y ALANA NULIDAD FS 3614 ART 427 II CPC PLAZO CERO Y CARGO DNA SUCRE 4301",
            "02H_Juzgado7_Yoselin_Cloe_Alana_Pruebas",
        ),
        # 4. Juzgado 14o Civil (NUREJ 10122780 — Lalo Hoffmann Martirio Espejo con Pruebas QR D0YMRD5UAn07)
        (
            "ARCH_FORCE", "10122780__03C_Juzgado14_Hoffmann_Martirio_Espejo_Pruebas", "10122780",
            SRC_DIR / "03C_JUZGADO_14_CIVIL__NUREJ_10122780__HOFFMANN_MARTIRIO_ESPEJO_CONGELAMIENTO_BS205000_PRELACION_USD90000_QR_Y_PRUEBAS_A4.pdf",
            "", r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+14(?:\.|\b)", "",
            "APERSONAMIENTO TERCERIA PREFERENTE USD 90000 ASIENTO B8 QR D0YMRD5UAn07 CONGELAMIENTO BS 205000 Y VINCULACION RPA 5571820JCSG",
            "03C_Juzgado14_Hoffmann_Espejo_Pruebas",
        ),
        # 5. Juzgado 11o Civil (NUREJ 10137921 — Banco BISA Espejo Impersoneria SEPREC QR 6MN94L5MM5 + Acumulacion Art. 346.IV CPC)
        (
            "ARCH_FORCE", "10137921__05B_Juzgado11_BISA_Espejo_SEPREC_Pruebas", "10137921",
            SRC_DIR / "05B_JUZGADO_11_CIVIL__NUREJ_10137921__BISA_IMPERSONERIA_SEPREC_1199706_QR_AV_674_2026_Y_SUSPENSION_ACUMULACION_J14_CON_PRUEBAS_A4.pdf",
            "", r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+11(?:\.|\b)", "",
            "IMPERSONERIA ORDEN PUBLICO SEPREC 1199706 QR 6MN94L5MM5 AUTO VISTA 674/2026 Y SUSPENSION ACUMULACION ART 346 IV CPC AL J14",
            "05B_Juzgado11_BISA_SEPREC_Acumulacion_Pruebas",
        ),
        # 6. Juzgado 11o Civil (NUREJ 10208118 — Demanda Desalojo Casa Pokonas con SKILL_06 + 3 Firmas + Pruebas QR)
        (
            "DOC_ORI", "10208118__13_Desalojo_Pokonas_100Alodial_Skill06_J11", "10208118",
            SRC_DIR / "13_JUZGADO_11_CIVIL__NUREJ_10208118__DESALOJO_POKONAS_PROPIETARIO_100_ALODIAL_SKILL06_COMPENSACION_OFFSET_CASARED_QR_Y_ADMISION_A4.pdf",
            "1", r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+11(?:\.|\b)", "18266011",
            "APERSONAMIENTO PROPIETARIO 100% ALODIAL ASIENTO A10 PODER 186/2026 QR RECTIFICACION PARTES SIREJ E IMPULSO AUTO ADMISION DESALOJO",
            "13_Juzgado11_10208118_Desalojo_Pokonas_Skill06",
        ),
        # 7. Juzgado 3o de Familia (NUREJ 10121458 — Familia Palacios Alzada Suspensiva Auto 169 + Confesion 20 Casos + Pruebas -> PLATAFORMA SUCRE 18020001)
        (
            "PLAT", "10121458__14_Familia3_Palacios_AlzadaSuspensiva_Auto169_Pruebas", "10121458",
            SRC_DIR / "14_JUZGADO_3_FAMILIA__NUREJ_10121458__PALACIOS_ALZADA_SUSPENSIVA_AUTO_169_CONFESION_20_CASOS_PRUEBA_TRASLADADA_Y_ALTA_SIREJ_A4.pdf",
            "", "", "",
            "NUREJ 10121458 JUZGADO 3 DE FAMILIA EFECTO SUSPENSIVO AUTO 169 FS 1794 REMISION SALA FAMILIA PRUEBA TRASLADADA 20 CASOS Y ALTA RPA 5571820JCSG",
            "14_Familia3_10121458_Palacios_Auto169_Pruebas",
        ),
        # 8A. Juzgado 3o del Trabajo (NUREJ 10169733 — Sarah Loayza Martirio Espejo + Velo Art. 195 + Pruebas QR)
        (
            "ARCH_FORCE", "10169733__06B_Juzgado3Lab_Sarah_Martirio_Espejo_Pruebas", "10169733",
            SRC_DIR / "06B_JUZGADO_3_TRABAJO__NUREJ_10169733__SARAH_LOAYZA_MARTIRIO_ESPEJO_QUEJA_SALA_SOCIAL_18611679_VELO_ART195_Y_PRUEBAS_QR_A4.pdf",
            "", r"TRAB\.\s*Y\s*SEG\.\s*SOCIAL\s+3(?:\.|\b)", "18010003",
            "VASER LIPO CENTER SRL MARVIN MEDRANO PONE EN CONOCIMIENTO QUEJA SALA SOCIAL 1RA 18611679 EJECUCION AUTO 20/2026 Y VELO ART 195 CCOM",
            "06B_Juzgado3Lab_Sarah_Espejo_Pruebas",
        ),
        # 8B. Juzgado 3o del Trabajo (NUREJ 10209417 — Carla Loayza Martirio Espejo + Compulsa + Multa Bs 1000 + Pruebas QR)
        (
            "ARCH_FORCE", "10209417__07B_Juzgado3Lab_Carla_Martirio_Espejo_Pruebas", "10209417",
            SRC_DIR / "07B_JUZGADO_3_TRABAJO__NUREJ_10209417__CARLA_LOAYZA_MARTIRIO_ESPEJO_QUEJA_SALA_SOCIAL_18611718_COMPULSA_MULTA_1000BS_Y_PRUEBAS_QR_A4.pdf",
            "", r"TRAB\.\s*Y\s*SEG\.\s*SOCIAL\s+3(?:\.|\b)", "18010003",
            "VASER LIPO CENTER SRL MARVIN MEDRANO PONE EN CONOCIMIENTO QUEJA SALA SOCIAL 1RA 18611718 SUBIDA COMPULSA Y DEMOLICION MULTA BS 1000",
            "07B_Juzgado3Lab_Carla_Espejo_Pruebas",
        ),
        # 9A. Magistratura Juzgado Disciplinario 2o (NUREJ 10215137 — Arrime Sobreviniente Retencion >144h J7o)
        (
            "DOC_ORI", "10215137__08A_Magis_JD2_Arrime_Sobreviniente_J7", "10215137",
            SRC_DIR / "08A_MAGIS_JD2__NUREJ_10215137__ARRIME_SOBREVINIENTE_RETENCION_144H_HOJAS_SUELTAS_HORA_EN_BLANCO_Y_CARGOS_SALA_CON_PRUEBAS_A4.pdf",
            "1", r"^JUZGADO\s+DISCIPLINARIO\s+2(?:\.|\b)", "18269002",
            "ARRIME PRUEBA SOBREVINIENTE PRINCIPIO INFORMALISMO ART 7 VII ACUERDO 020/2018 HORA EN BLANCO FS 3611 Y QUEJA SALA CIVIL 2",
            "08A_Magis_JD2_10215137_Arrime_J7",
        ),
        # 9B. Magistratura Juzgado Disciplinario 1o (NUREJ 10216301 — CON OBSERVACION: Subsanacion y Complementacion 72h)
        (
            "DOC_ORI", "10216301__08B_Magis_JD1_Subsanacion_Preventiva_72h", "10216301",
            SRC_DIR / "08B_MAGIS_JD1__NUREJ_10216301__SUBSANACION_Y_COMPLEMENTACION_PREVENTIVA_72H_INFORMALISMO_ART7_ACUERDO_020_2018_Y_PRUEBAS_QR_A4.pdf",
            "1", r"^JUZGADO\s+DISCIPLINARIO\s+1(?:\.|\b)", "18269001",
            "SUBSANACION Y COMPLEMENTACION TEMPESTIVA 72H ART 44 Y ART 7 VII INFORMALISMO ACUERDO 020/2018 PRUEBA TRASLADADA AV 131 Y QR",
            "08B_Magis_JD1_10216301_Subsanacion_72h",
        ),
        # 9C. Magistratura Juzgado Disciplinario 2o (NUREJ 10216299 — PRESENTADO FALTA GRAVISIMA: Complementacion Preventiva 72h)
        (
            "DOC_ORI", "10216299__08C_Magis_JD2_Complementacion_Preventiva_72h", "10216299",
            SRC_DIR / "08C_MAGIS_JD2__NUREJ_10216299__SUBSANACION_Y_COMPLEMENTACION_PREVENTIVA_72H_INFORMALISMO_ART7_ACUERDO_020_2018_Y_PRUEBAS_QR_A4.pdf",
            "1", r"^JUZGADO\s+DISCIPLINARIO\s+2(?:\.|\b)", "18269002",
            "COMPLEMENTACION PREVENTIVA 72H ART 44 Y ART 7 VII INFORMALISMO ACUERDO 020/2018 PRUEBA TRASLADADA AV 131 Y QR",
            "08C_Magis_JD2_10216299_Complementacion_72h",
        ),
        # 9D. Magistratura Juzgado Disciplinario 1o (NUREJ 10216352 — RECIBIDO HOY 27/11/2026 11:54:09: Complementacion Preventiva 72h)
        (
            "DOC_ORI", "10216352__08D_Magis_JD1_Complementacion_Preventiva_72h", "10216352",
            SRC_DIR / "08D_MAGIS_JD1__NUREJ_10216352__SUBSANACION_Y_COMPLEMENTACION_PREVENTIVA_72H_INFORMALISMO_ART7_ACUERDO_020_2018_Y_PRUEBAS_QR_A4.pdf",
            "1", r"^JUZGADO\s+DISCIPLINARIO\s+1(?:\.|\b)", "18269001",
            "COMPLEMENTACION Y SUBSANACION PREVENTIVA 72H ART 44 Y ART 7 VII INFORMALISMO ACUERDO 020/2018 PRUEBA TRASLADADA AV 131 Y QR",
            "08D_Magis_JD1_10216352_Complementacion_72h",
        ),
        # 10. Magistratura Control y Fiscalizacion / Juzgado Disciplinario — Seguimiento Remisiones de Oficio Art. 17.IV Ley 025 e Inspeccion In Situ
        (
            "PLAT", "MAGIS_CONTROL_FISC__15_Remisiones_Oficio_Art17_IV_Inspeccion_Secretarias", "REMISIONES-17-IV",
            SRC_DIR / "15_MAGIS_CONTROL_Y_FISCALIZACION__REMISIONES_OFICIO_ART_17_IV_LEY_025_AV_131_165_167_674_E_INSPECCION_SECRETARIAS_J7_J8_J3_A4.pdf",
            "", "", "",
            "SOLICITUD CERTIFICACION 72H INGRESO Y SORTEO REMISIONES DE OFICIO ART 17 IV LEY 025 AV 131 165 167 674 E INSPECCION IN SITU SECRETARIAS J8 J7 J3",
            "15_MagisControlFisc_Remisiones_Art17_IV_Inspeccion",
        ),
        # 11A. Sala Social 1a (NUREJ 10110331 — Marcela Vargas 5 Llaves AV 157/2026 + AV 131/2026 + Sobreseimiento Penal + QR)
        (
            "DOC_SEC", "10110331__10A_SalaSocial1_Marcela_5Llaves_AV157_Pruebas", "10110331",
            SRC_DIR / "10A_SALA_SOCIAL_1RA__NUREJ_10110331__MARCELA_VARGAS_EJECUCION_5_LLAVES_AV157_ESPEJO_AV131_SOBRESEIMIENTO_PENAL_Y_QR_A4.pdf",
            "1", "SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1.", "18168005",
            "VASER LIPO CENTER SRL MARVIN MEDRANO APERSONAMIENTO VELO ART 195 5 LLAVES AV 157/2026 ESPEJO AV 131/2026 Y SOBRESEIMIENTO PENAL",
            "10A_SalaSocial1_Marcela_5Llaves_QR",
        ),
        # 11B. Juzgado 4o del Trabajo (NUREJ 10110331 — Marcela Vargas Resguardo Doble Alzada + Velo Art. 195 + QR)
        (
            "DOC_ORI", "10110331__10B_Juzgado4Lab_Marcela_Resguardo_Doble_Alzada", "10110331",
            SRC_DIR / "10B_JUZGADO_4_TRABAJO__NUREJ_10110331__MARCELA_VARGAS_RESGUARDO_DOBLE_ALZADA_VELO_ART195_AV131_AV157_Y_QR_A4.pdf",
            "1", r"TRAB\.\s*Y\s*SEG\.\s*SOCIAL\s+4(?:\.|\b)", "18010004",
            "VASER LIPO CENTER SRL MARVIN MEDRANO PONE EN CONOCIMIENTO SORTEO SALA SOCIAL 1RA DOBLE ALZADA Y RESERVA VELO ART 195 CCOM",
            "10B_Juzgado4Lab_Marcela_DobleAlzada_QR",
        ),
        # 12A. Sala Social 1a (NUREJ 10140091 — CNS Coactivo Actual 091 Cumplimiento Cosa Juzgada AV 131/2026 + QR)
        (
            "DOC_SEC", "10140091__11A_SalaSocial1_CNS_091_CosaJuzgada_AV131", "10140091",
            SRC_DIR / "11A_SALA_SOCIAL_1RA__NUREJ_10140091__CNS_COACTIVO_ACTUAL_091_CUMPLIMIENTO_COSA_JUZGADA_AV_131_2026_VELO_ART195_Y_QR_A4.pdf",
            "1", "SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1.", "18168005",
            "VASER LIPO CENTER SRL MARVIN MEDRANO EXIGE CUMPLIMIENTO COSA JUZGADA AUTO DE VISTA FIRME 131/2026 Y VELO ART 195 CCOM",
            "11A_SalaSocial1_CNS_091_AV131_QR",
        ),
        # 12B. Juzgado 3o del Trabajo (NUREJ 10140091 — CNS Coactivo Actual 091 Ejecucion AV 131/2026 + Exclusion Socio + QR)
        (
            "DOC_ORI", "10140091__11B_Juzgado3Lab_CNS_091_Ejecucion_AV131", "10140091",
            SRC_DIR / "11B_JUZGADO_3_TRABAJO__NUREJ_10140091__CNS_COACTIVO_ACTUAL_091_EJECUCION_AV_131_2026_EXCLUSION_SOCIO_ART195_Y_QR_A4.pdf",
            "1", r"TRAB\.\s*Y\s*SEG\.\s*SOCIAL\s+3(?:\.|\b)", "18010003",
            "VASER LIPO CENTER SRL MARVIN MEDRANO EXIGE EJECUCION INMEDIATA AV FIRME 131/2026 EXCLUSION SOCIO ART 195 CCOM Y LISTA PARTES",
            "11B_Juzgado3Lab_CNS_091_AV131_QR",
        ),
    ]

    conn = sqlite3.connect(DB_PATH)
    ya_enviados = {r[0] for r in conn.execute("SELECT nurej FROM envios_unicos").fetchall()}
    pendientes = []
    for item in plan_cierre:
        clave = item[1]
        pdf_p = item[3]
        if clave in ya_enviados:
            logging.info(f"[OMITIDO YA ENVIADO] {clave}")
            continue
        if not pdf_p.is_file():
            logging.warning(f"[FALTA ARCHIVO] {pdf_p}")
            continue
        mb = pdf_p.stat().st_size / (1024 * 1024)
        if mb > 9.85:
            logging.error(f"[EXCEDE 10 MB] {pdf_p.name} ({mb:.2f} MB)")
            continue
        pendientes.append(item)

    if not pendientes:
        logging.info("Todos los paquetes del cierre nocturno ya figuran en envios_unicos.")
        conn.close()
        return

    with sync_playwright() as pw:
        subprocess.run(["osascript", "-e", 'tell application "Google Chrome" to activate'], check=False)
        browser = conectar_cdp_paciente(pw, timeout_ms=120000)
        tabs = [pg for ctx in browser.contexts for pg in ctx.pages if "sirej.organojudicial.gob.bo/admin" in pg.url]
        if not tabs:
            raise RuntimeError("No hay pestana autenticada en https://sirej.organojudicial.gob.bo/admin")
        page = tabs[-1]
        page.bring_to_front()
        page.mouse.move(5, 5)
        cdp = page.context.new_cdp_session(page)
        cdp.send("Page.enable")

        for idx, (modo, clave, nurej, pdf_p, tipo_doc, fb_kw_or_sec, fb_id, desc, etiq) in enumerate(pendientes, start=1):
            logging.info(f"\n=== [{idx}/{len(pendientes)}] SUBIENDO {clave} ({pdf_p.stat().st_size/1024/1024:.2f} MB) ===")
            cargo_pdf_path: Path | None = None
            cargo_bytes: bytes = b""
            ahora = now_iso()

            try:
                if modo == "PLAT":
                    res = subir_plataforma_robusto(page, cdp, nurej, pdf_p, desc, etiq)
                    raw_p = Path(res["comprobante_pdf"])
                    a4_p = raw_p.with_name(raw_p.stem + "_A4.pdf")
                    cargo_bytes = pdf_primera_pagina_a4_gris_limpio(raw_p.read_bytes(), a4_p)
                    cargo_pdf_path = a4_p
                    ahora = res["fecha_hora_bo"]
                elif modo == "DOC_SEC":
                    res = subir_doc_ext_robusto(page, cdp, nurej, pdf_p, tipo_doc, fb_kw_or_sec, desc, etiq)
                    raw_p = Path(res["comprobante_pdf"])
                    a4_p = raw_p.with_name(raw_p.stem + "_A4.pdf")
                    cargo_bytes = pdf_primera_pagina_a4_gris_limpio(raw_p.read_bytes(), a4_p)
                    cargo_pdf_path = a4_p
                    ahora = res["fecha_hora_bo"]
                elif modo == "DOC_ORI":
                    try:
                        res = subir_por_documentos_externos(page, cdp, nurej, pdf_p, tipo_doc, None, desc, etiq)
                        raw_p = Path(res["comprobante_pdf"])
                        a4_p = raw_p.with_name(raw_p.stem + "_A4.pdf")
                        cargo_bytes = pdf_primera_pagina_a4_gris_limpio(raw_p.read_bytes(), a4_p)
                        cargo_pdf_path = a4_p
                        ahora = res["fecha_hora_bo"]
                    except Exception as e_doc:
                        logging.warning(f"    [FALLBACK A ARCHIVO en {nurej}] DOC_EXT fallo ({e_doc}); subiendo via ARCHIVO...")
                        _, cargo_pdf_path, cargo_bytes = subir_archivo_directo_unidad(
                            page, cdp, nurej, pdf_p, etiq, fb_id=fb_id, fb_kw=fb_kw_or_sec, forzar_unidad_regex=True
                        )
                        ahora = now_iso()
                elif modo in ("ARCH_FORCE", "ARCH_AUTO"):
                    _, cargo_pdf_path, cargo_bytes = subir_archivo_directo_unidad(
                        page, cdp, nurej, pdf_p, etiq, fb_id=fb_id, fb_kw=fb_kw_or_sec, forzar_unidad_regex=(modo == "ARCH_FORCE")
                    )
                    ahora = now_iso()

                if cargo_pdf_path and cargo_bytes:
                    for dst in (ROJA_CARGOS, DRIVE_SYNC):
                        dst.mkdir(parents=True, exist_ok=True)
                        (dst / cargo_pdf_path.name).write_bytes(cargo_bytes)

                    conn.execute(
                        "INSERT OR REPLACE INTO envios_unicos (nurej, pdf_enviado, sha256_pdf, fecha_envio, cargo_pdf, sha256_cargo) VALUES (?, ?, ?, ?, ?, ?)",
                        (clave, pdf_p.name, sha256_file(pdf_p), ahora, cargo_pdf_path.name, sha256_bytes(cargo_bytes)),
                    )
                    conn.execute(
                        "UPDATE procesos SET cargo_archivo=?, ultima_revision=? WHERE nurej=?",
                        (cargo_pdf_path.name, ahora, nurej),
                    )
                    conn.commit()
                    logging.info(f"    ✓ REGISTRADO EN CEREBRO_SIREJ: {clave} -> {cargo_pdf_path.name}")
            except Exception as exc:
                logging.error(f"    [ERROR EN {clave}] {exc}")

            if idx < len(pendientes):
                time.sleep(2.5)

        page.locator("#full-width-tab-0").first.click(force=True)

    conn.close()


def _clasificar_envio_estrado_y_modalidad(clave: str, pdf_enviado: str, cargo_pdf: str) -> dict | None:
    """
    Mapea cada registro de envios_unicos a su (estrado_orden, estrado_slug, estrado_titulo, nurej_real, modalidad, urgente_24h, desc_corta).
    modalidad:
      - 'CIV_PERSONAL': Opcion A (Dr. Ignacio Pastor Tapia Vargas + RPA 5571820JCSG)
      - 'CIV_GANADERO_FAMILIA': Opcion A ampliada (Dr. Ignacio Pastor Tapia Vargas + Sra. Lucia Vargas Sandoval + Yoselin Rosales Balcazar + RPA 5571820JCSG)
      - 'LAB_SRL': Opcion B (Lic. Marvin Gilmar Medrano Chamoso por VASER LIPO CENTER S.R.L. + Dr. Ignacio Pastor Tapia Vargas bajo reserva velo Art. 195 C.Com. + RPA 5571820JCSG)
    """
    nurej_base = clave.split("__")[0].strip()
    if nurej_base in NO_APERSONAR or nurej_base in CONCLUIDOS_MAGIS:
        return None

    up = (clave + " " + pdf_enviado + " " + cargo_pdf).upper()

    # 1. SALA CIVIL, COMERCIAL Y SOCIAL SEGUNDA
    if "10137920" in nurej_base and "SALACIVIL2" in up:
        return {
            "orden": "01_URGENTE_0815AM",
            "estrado_slug": "SALA_CIVIL_SEGUNDA",
            "destinatario": "SEÑOR PRESIDENTE Y SEÑORES VOCALES DE LA SALA CIVIL, COMERCIAL Y SOCIAL SEGUNDA DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA.-",
            "nurej": "10137920 (REG. SALA FS. 4533–4535 · AV N° 674/2.026)",
            "nurej_corto": "10137920",
            "modalidad": "CIV_PERSONAL",
            "urgente": True,
            "desc": "Solicitud tempestiva de Explicación, Complementación y Enmienda dentro de las 24 horas (Art. 226 CPC) respecto al Auto de Vista S.C.C. II N° 674/2.026 (Banco BISA S.A.)",
        }
    if "10147359" in nurej_base and "SALACIVIL2" in up:
        return {
            "orden": "02_SALAS_SUPERIORES",
            "estrado_slug": "SALA_CIVIL_SEGUNDA",
            "destinatario": "SEÑOR PRESIDENTE Y SEÑORES VOCALES DE LA SALA CIVIL, COMERCIAL Y SOCIAL SEGUNDA DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA.-",
            "nurej": "10147359 (REG. PREVENCIÓN SALA FS. 3346–3352)",
            "nurej_corto": "10147359",
            "modalidad": "CIV_GANADERO_FAMILIA",
            "urgente": False,
            "desc": "Memoriales y Tomos I, II y III de Dossier Espejo Antimutilación (SEPREC QR 9W29XVMAN6, VIS 10025, CIC-ASFI 1476065720) y Apersonamientos Tutelares de Adulta Mayor (Asiento B-2 $us. 50.000) y Niñez (DNA 4301)",
        }

    # 2. SALA CIVIL (HOFFMANN)
    if "10122780" in nurej_base and "SALACIVIL" in up:
        return {
            "orden": "02_SALAS_SUPERIORES",
            "estrado_slug": "SALA_CIVIL_TDJ",
            "destinatario": "SEÑOR PRESIDENTE Y SEÑORES VOCALES DE LA SALA CIVIL Y COMERCIAL DE TURNO DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA.-",
            "nurej": "10122780",
            "nurej_corto": "10122780",
            "modalidad": "CIV_PERSONAL",
            "urgente": False,
            "desc": "Apersonamiento en Alzada y Tomos I y II de Tercería de Derecho Preferente ($us. 90.000 Asiento B-8, QR: D0YMRD5UAn07) y Congelamiento en Bs. 205.000",
        }

    # 3. SALA SOCIAL Y ADMINISTRATIVA PRIMERA (incluye 10169733, 10209417 y los que BUSQUEDA ARCHIVO confirmo radicados en Sala Social 1a: 10170320, 10170325, 10170497, mas 10110331 y 10140091 en Sala)
    if (
        (("10169733" in nurej_base or "10209417" in nurej_base or "10110331" in nurej_base or "10140091" in nurej_base) and "SALASOCIAL1" in up)
        or nurej_base in ("10170320", "10170325", "10170497")
    ):
        nombres_ss = {
            "10169733": "Sarah Irma Loayza Rojas",
            "10209417": "Carla Valeria Loayza Reyes Ortiz",
            "10170320": "Elizabeth Barrios (Apersonamiento Societario en Alzada)",
            "10170325": "Blanca Soliz (Apersonamiento Societario en Alzada)",
            "10170497": "Alejandra García (Apersonamiento Societario en Alzada)",
            "10110331": "Marcela Ivonne Vargas Vargas (Causa 30/21 — 5 Llaves AV 157/2026 y AV 131/2026)",
            "10140091": "Caja Nacional de Salud (Coactivo 08/2023 — Cosa Juzgada AV 131/2026)",
        }
        actora = nombres_ss.get(nurej_base, nurej_base)
        return {
            "orden": "02_SALAS_SUPERIORES",
            "estrado_slug": "SALA_SOCIAL_PRIMERA",
            "destinatario": "SEÑOR PRESIDENTE Y SEÑORES VOCALES DE LA SALA SOCIAL Y ADMINISTRATIVA PRIMERA DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA.-",
            "nurej": f"{nurej_base} (PRECEDENTE RECTOR AV N° 131/2026)",
            "nurej_corto": nurej_base,
            "modalidad": "LAB_SRL",
            "urgente": nurej_base in ("10169733", "10209417", "10110331", "10140091"),
            "desc": f"Apersonamiento Societario Exclusivo VASER LIPO CENTER S.R.L. (Velo Art. 195 C.Com.), Actuación en Segunda Instancia y Pruebas QR ({actora})",
        }

    # 4. CONSEJO DE LA MAGISTRATURA (NUEVA DENUNCIA JUEZA 7, SALA DISC 10214583, JD1 10216301, JD2 10216299 y 10215137)
    if "MAGIS_NUEVA_JUEZA7" in clave or "NUEVA-J7" in nurej_base:
        return {
            "orden": "03_MAGISTRATURA_DISCIPLINARIO",
            "estrado_slug": "PLATAFORMA_JUZGADO_DISCIPLINARIO_TURNO",
            "destinatario": "SEÑOR(A) JUEZ(A) DISCIPLINARIO(A) DE TURNO DEL DISTRITO JUDICIAL DE CHUQUISACA — CONSEJO DE LA MAGISTRATURA.-",
            "nurej": "CAUSA DISCIPLINARIA NUEVA (REPARTO PLATAFORMA SUCRE 26/11/2026)",
            "nurej_corto": "NUEVA_DISC_JUEZA7",
            "modalidad": "CIV_PERSONAL",
            "urgente": False,
            "desc": "Demanda Disciplinaria Autónoma e Individual contra la Jueza 7ª Civil Dra. M. Betty Nogales Bohórquez (Art. 187.5 y Art. 186.6–7 Ley N° 025) con 6 Anexos QR",
        }
    if "MAGIS_CONTROL_FISC" in clave or "REMISIONES" in nurej_base:
        return {
            "orden": "03_MAGISTRATURA_DISCIPLINARIO",
            "estrado_slug": "CONTROL_Y_FISCALIZACION_MAGISTRATURA",
            "destinatario": "SEÑOR(A) ENCARGADO(A) DISTRITAL DE CONTROL Y FISCALIZACIÓN Y JUZGADO DISCIPLINARIO DE TURNO DE CHUQUISACA — CONSEJO DE LA MAGISTRATURA.-",
            "nurej": "SEGUIMIENTO ART. 17.IV LEY N° 025 (AV 131, 165, 167 Y 674/2026)",
            "nurej_corto": "REMISIONES_ART17_IV",
            "modalidad": "CIV_PERSONAL",
            "urgente": False,
            "desc": "Solicitud de Certificación de Ingreso, Matriculación y Sorteo Disciplinario de las Remisiones de Oficio (Art. 17.IV Ley N° 025)",
        }
    if nurej_base == "10214583":
        return {
            "orden": "03_MAGISTRATURA_DISCIPLINARIO",
            "estrado_slug": "SALA_Y_JUZGADO_DISCIPLINARIO_1",
            "destinatario": "SEÑORES MAGISTRADOS DE LA SALA DISCIPLINARIA / JUEZ DISCIPLINARIO N° 1 DE CHUQUISACA — CONSEJO DE LA MAGISTRATURA.-",
            "nurej": "10214583 (EXP. N° 45/2026)",
            "nurej_corto": "10214583",
            "modalidad": "CIV_PERSONAL",
            "urgente": False,
            "desc": "Arrime Documental Sobreviniente desde Foja 179 (Ley N° 025)",
        }
    if nurej_base in ("10216301", "10216352"):
        return {
            "orden": "03_MAGISTRATURA_DISCIPLINARIO",
            "estrado_slug": "JUZGADO_DISCIPLINARIO_1",
            "destinatario": "SEÑOR(A) JUEZ(A) DISCIPLINARIO(A) N° 1 DEL DISTRITO JUDICIAL DE CHUQUISACA — CONSEJO DE LA MAGISTRATURA.-",
            "nurej": nurej_base,
            "nurej_corto": nurej_base,
            "modalidad": "CIV_PERSONAL",
            "urgente": (nurej_base == "10216301"),
            "desc": "Subsanación y Complementación Preventiva dentro de las 72 horas (Art. 44.I y Art. 7.VII Principio de Informalismo Acuerdo N° 020/2018) con Pruebas QR",
        }
    if nurej_base in ("10216299", "10215137"):
        extra = " (TRÁMITE N° 40/2026)" if nurej_base == "10215137" else ""
        return {
            "orden": "03_MAGISTRATURA_DISCIPLINARIO",
            "estrado_slug": "JUZGADO_DISCIPLINARIO_2",
            "destinatario": "SEÑOR(A) JUEZ(A) DISCIPLINARIO(A) N° 2 DEL DISTRITO JUDICIAL DE CHUQUISACA — CONSEJO DE LA MAGISTRATURA.-",
            "nurej": f"{nurej_base}{extra}",
            "nurej_corto": nurej_base,
            "modalidad": "CIV_PERSONAL",
            "urgente": (nurej_base == "10216299"),
            "desc": "Complementación / Arrime Sobreviniente con Principio de Informalismo (Art. 7.VII Acuerdo N° 020/2018) y Pruebas QR",
        }

    # 5. JUZGADOS CIVILES 7°, 8°, 11°, 13°, 14° Y FAMILIA 3°
    if nurej_base == "10147359":
        return {
            "orden": "04_JUZGADOS_CIVILES_Y_FAMILIA",
            "estrado_slug": "JUZGADO_7_CIVIL",
            "destinatario": "SEÑORA JUEZA PÚBLICO CIVIL Y COMERCIAL N° 7 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
            "nurej": "10147359 (EXP. N° 90/2023)",
            "nurej_corto": "10147359",
            "modalidad": "CIV_GANADERO_FAMILIA",
            "urgente": False,
            "desc": "Puesta en Conocimiento de Radicatoria en Sala Civil 2ª, Remisión de 6 Cargos post fs. 3611, SEPREC QR 9W29XVMAN6, VIS 10025 y Oposiciones de Adulta Mayor (Asiento B-2) y Niñez (DNA 4301)",
        }
    if nurej_base.startswith("10191502"):
        return {
            "orden": "04_JUZGADOS_CIVILES_Y_FAMILIA",
            "estrado_slug": "JUZGADO_7_CIVIL",
            "destinatario": "SEÑORA JUEZA PÚBLICO CIVIL Y COMERCIAL N° 7 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
            "nurej": nurej_base,
            "nurej_corto": nurej_base,
            "modalidad": "LAB_SRL",
            "urgente": False,
            "desc": "Apersonamiento Societario con Código QR y Vinculación RPA N° 5571820JCSG en SIREJ React",
        }
    if nurej_base in ("10171640", "1070782"):
        return {
            "orden": "04_JUZGADOS_CIVILES_Y_FAMILIA",
            "estrado_slug": "JUZGADO_8_CIVIL",
            "destinatario": "SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
            "nurej": nurej_base,
            "nurej_corto": nurej_base,
            "modalidad": "CIV_PERSONAL",
            "urgente": False,
            "desc": "Apersonamiento Formal con Credenciales QR y Exigencia de Vinculación RPA N° 5571820JCSG en SIREJ React (Casa Pokonas)",
        }
    if nurej_base in ("10137921", "10208118", "10199786"):
        desc_j11 = {
            "10137921": "Apersonamiento, Impersonería SEPREC QR 6MN94L5MM5 y Acumulación Suspensiva Art. 346.IV CPC",
            "10208118": "Apersonamiento Propietario 100% Alodial (Asiento A-10), Rectificación SIREJ e Impulso de Desalojo",
            "10199786": "Apersonamiento Formal sin Convalidar Nulidades y Vinculación RPA N° 5571820JCSG en SIREJ React (Unidad Actual Verificada: Juzgado 11° Civil)",
        }[nurej_base]
        return {
            "orden": "04_JUZGADOS_CIVILES_Y_FAMILIA",
            "estrado_slug": "JUZGADO_11_CIVIL",
            "destinatario": "SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 11 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
            "nurej": nurej_base,
            "nurej_corto": nurej_base,
            "modalidad": "CIV_PERSONAL",
            "urgente": False,
            "desc": desc_j11,
        }
    if nurej_base in ("10215380", "10171639"):
        es_srl_13 = nurej_base == "10215380"
        return {
            "orden": "04_JUZGADOS_CIVILES_Y_FAMILIA",
            "estrado_slug": "JUZGADO_13_CIVIL",
            "destinatario": "SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 13 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
            "nurej": nurej_base,
            "nurej_corto": nurej_base,
            "modalidad": "LAB_SRL" if es_srl_13 else "CIV_PERSONAL",
            "urgente": False,
            "desc": "Enmienda de Nombres (Art. 226 CPC) y Oficio ASFI Bs. 239.514 con Anexos QR" if es_srl_13 else "Apersonamiento Conjunto con Poder QR y Vinculación RPA N° 5571820JCSG (Lote La Florida)",
        }
    if nurej_base in ("10137920", "10122780", "10151264", "10172582", "10172582-1"):
        mapa_j14 = {
            "10137920": "Ejecución de Puntos 2 y 3 del Auto Simple N° 1261, Impersonería SEPREC QR 6MN94L5MM5 y Acumulación Art. 346.IV CPC (Banco BISA S.A.)",
            "10122780": "Apersonamiento, Tercería Preferente ($us. 90.000 Asiento B-8 QR D0YMRD5UAn07) y Congelamiento en Bs. 205.000 con Pruebas",
        }
        return {
            "orden": "04_JUZGADOS_CIVILES_Y_FAMILIA",
            "estrado_slug": "JUZGADO_14_CIVIL",
            "destinatario": "SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 14 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
            "nurej": nurej_base,
            "nurej_corto": nurej_base,
            "modalidad": "CIV_PERSONAL",
            "urgente": False,
            "desc": mapa_j14.get(nurej_base, "Apersonamiento Formal con Credenciales QR y Vinculación RPA N° 5571820JCSG en SIREJ React"),
        }
    if nurej_base == "10121458":
        return {
            "orden": "04_JUZGADOS_CIVILES_Y_FAMILIA",
            "estrado_slug": "JUZGADO_3_FAMILIA",
            "destinatario": "SEÑOR(A) JUEZ PÚBLICO DE FAMILIA N° 3 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
            "nurej": "10121458",
            "nurej_corto": "10121458",
            "modalidad": "CIV_PERSONAL",
            "urgente": False,
            "desc": "Apersonamiento Formal y Vinculación RPA N° 5571820JCSG en SIREJ React",
        }

    # 6. JUZGADOS DEL TRABAJO Y SEGURIDAD SOCIAL 1°, 3° Y 4° (MODALIDAD SOCIETARIA OBLIGATORIA LAB_SRL)
    if nurej_base == "10170497":
        j_lab, num_l = "JUZGADO_1_TRABAJO", "1"
    elif nurej_base in ("10170320", "10170328", "10110331"):
        j_lab, num_l = "JUZGADO_4_TRABAJO", "4"
    else:
        j_lab, num_l = "JUZGADO_3_TRABAJO", "3"

    mapa_lab = {
        "10110331": "Ratificación Societaria VASER LIPO CENTER S.R.L. (Velo Art. 195 C.Com.), Puesta en Conocimiento de Sorteo en Sala Social 1ª dentro de la Doble Alzada (Cargos 18449421, 18489943, 18545685 y 18551905), 5 Llaves AV 157/2026 y Pruebas QR (Marcela Vargas)",
        "10140091": "Ejecución Estricta de la Cosa Juzgada del Auto de Vista Firme N° 131/2026 de 02/09/2026 (fs. 327–329 vta.), Exclusión Personal del Socio Cuotista (Art. 195 C.Com.) y Actualización de Lista de Partes a nombre de VASER LIPO CENTER S.R.L. (Coactivo C.N.S. 08/2023)",
        "10156331": "Apersonamiento Societario Exclusivo de VASER LIPO CENTER S.R.L. (Reserva Velo Art. 195 C.Com. y AV N° 131/2026) en Segundo Coactivo Histórico C.N.S. y Vinculación RPA N° 5571820JCSG",
        "10170321": "Apersonamiento Societario Exclusivo de VASER LIPO CENTER S.R.L. (Reserva Velo Art. 195 C.Com. e Inejecutabilidad de la «Nada Jurídica», AV N° 131/2026) y Vinculación RPA N° 5571820JCSG (Yovana Judith Yucra)",
        "10209417": "Puesta en Conocimiento de Queja ante Sala Social 1ª (SIREJ-WEB 18611718), Subida de Compulsa contra Efecto Diferido (Art. 130 CPT) e Inexigibilidad de Multa de Bs. 1.000 (Arts. 216 y 398 CPC, Cargo 18563088) con Pruebas QR (Carla Loayza)",
    }
    return {
        "orden": "05_JUZGADOS_LABORALES",
        "estrado_slug": j_lab,
        "destinatario": f"SEÑOR(A) JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° {num_l} DE LA CAPITAL (SUCRE - CHUQUISACA).-",
        "nurej": nurej_base,
        "nurej_corto": nurej_base,
        "modalidad": "LAB_SRL",
        "urgente": nurej_base in ("10110331", "10140091", "10209417"),
        "desc": mapa_lab.get(
            nurej_base,
            "Apersonamiento Societario Exclusivo de VASER LIPO CENTER S.R.L. (Reserva Velo Art. 195 C.Com.), Puesta en Conocimiento de Alzada/Queja con Pruebas QR y Vinculación RPA N° 5571820JCSG",
        ),
    }


def _extraer_codigo_sirej_de_nombre(cargo_name: str) -> str:
    import re
    m = re.search(r"\b(186\d{5})\b", cargo_name)
    return f"Código SIREJ-WEB {m.group(1)}" if m else cargo_name


def _render_memorial_confirmacion_1pag_a4(info_grupo: dict, envios_lista: list[dict], out_pdf: Path) -> int:
    """
    Genera en 1 SOLA PAGINA A4 exacta (blanco y negro, 5,0 cm margen superior libre en blanco,
    3,0 cm laterales e inferior, sin firmas graficas para firma autografa en boligrafo azul)
    el Memorial Corto de Confirmacion y Ratificacion Unificada por NUREJ y Estrado.
    """
    import html as html_mod
    import subprocess

    CHROME_BIN = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
    modalidad = info_grupo["modalidad"]
    nurej_txt = html_mod.escape(info_grupo["nurej"])
    dest_txt = html_mod.escape(info_grupo["destinatario"])

    items_fechas = []
    for idx, ev in enumerate(envios_lista, start=1):
        fh = ev["fecha_envio"].replace(" -0400", "")
        cod = _extraer_codigo_sirej_de_nombre(ev["cargo_pdf"])
        items_fechas.append(f"({idx}) <strong>{html_mod.escape(fh)}</strong> [{html_mod.escape(cod)}]")
    resumen_envios = "; ".join(items_fechas)
    desc_objeto = html_mod.escape(info_grupo["desc"])

    if modalidad == "LAB_SRL":
        exordio_html = (
            f"<strong>MARVIN GILMAR MEDRANO CHAMOSO</strong>, en condición acreditada de único Representante Legal vigente de "
            f"<strong>VASER LIPO CENTER S.R.L.</strong> (Matrícula SEPREC y NIT N° <strong>183728027</strong>, Poder N° <strong>224/2026</strong> "
            f"con código QR), e <strong>IGNACIO PASTOR TAPIA VARGAS</strong>, con C.I. N° <strong>1115682 Ch.</strong>, compareciendo "
            f"exclusivamente bajo reserva expresa del velo societario prevista en el <strong>Artículo 195 del Código de Comercio, SCP "
            f"0140/2019-S2 y Auto de Vista N° 131/2026</strong> sin asumir legitimación pasiva personal; ambos con el patrocinio del "
            f"<strong>Dr. Julio César Saavedra Gonzales (RPA N° 5571820JCSG)</strong>, dentro del proceso <strong>NUREJ {nurej_txt}</strong>, "
            f"ante Su Autoridad con respeto exponemos y pedimos:"
        )
        firmas_html = """
        <table class="tbl-firmas">
          <tr>
            <td style="width:33%;"><div class="espacio-firma"></div><div class="linea-f"></div>
              <strong>LIC. MARVIN G. MEDRANO CHAMOSO</strong><br/>Rep. Legal VASER LIPO CENTER S.R.L.<br/>(NIT/SEPREC 183728027)</td>
            <td style="width:34%;"><div class="espacio-firma"></div><div class="linea-f"></div>
              <strong>DR. IGNACIO P. TAPIA VARGAS</strong><br/>C.I. N° 1115682 Ch. · <em>Ad Cautelam</em><br/>(Reserva Velo Art. 195 C.Com.)</td>
            <td style="width:33%;"><div class="espacio-firma"></div><div class="linea-f"></div>
              <strong>DR. JULIO CÉSAR SAAVEDRA G.</strong><br/>Abogado Patrocinante<br/><strong>RPA N° 5571820JCSG</strong></td>
          </tr>
        </table>
        """
    elif modalidad == "CIV_GANADERO_FAMILIA":
        exordio_html = (
            f"<strong>IGNACIO PASTOR TAPIA VARGAS</strong>, con C.I. N° <strong>1115682 Ch.</strong>, actuando por derecho propio y en "
            f"asistencia familiar tutelar (Art. 46 CPC; Arts. 67–71 CPE; Leyes N° 369 y 223) de la adulta mayor de 80 años <strong>SRA. "
            f"LUCÍA VARGAS SANDOVAL</strong> (Tercera Acreedora Preferente Asiento B-2 por $us. 50.000,00), conjuntamente con "
            f"<strong>YOSELIN ROSALES BALCÁZAR</strong> (C.I. N° <strong>6329000 SC.</strong>, madre tutelar de las menores Cloe y Alana, "
            f"Ley N° 548), bajo el patrocinio profesional del <strong>Dr. Julio César Saavedra Gonzales (RPA N° 5571820JCSG)</strong>, "
            f"dentro del proceso <strong>NUREJ {nurej_txt}</strong>, ante Su Autoridad con respeto exponemos y pedimos:"
        )
        firmas_html = """
        <table class="tbl-firmas">
          <tr>
            <td style="width:34%;"><div class="espacio-firma"></div><div class="linea-f"></div>
              <strong>DR. IGNACIO P. TAPIA VARGAS</strong><br/>C.I. 1115682 Ch. · Por sí y Art. 46 CPC<br/>(Sra. Lucía Vargas — Asiento B-2)</td>
            <td style="width:33%;"><div class="espacio-firma"></div><div class="linea-f"></div>
              <strong>YOSELIN ROSALES BALCÁZAR</strong><br/>C.I. N° 6329000 SC.<br/>Madre Tutelar (Cloe y Alana)</td>
            <td style="width:33%;"><div class="espacio-firma"></div><div class="linea-f"></div>
              <strong>DR. JULIO CÉSAR SAAVEDRA G.</strong><br/>Abogado Patrocinante<br/><strong>RPA N° 5571820JCSG</strong></td>
          </tr>
        </table>
        """
    else:
        exordio_html = (
            f"<strong>IGNACIO PASTOR TAPIA VARGAS</strong>, con C.I. N° <strong>1115682 Ch.</strong>, de generales conocidas, actuando "
            f"por derecho propio y bajo el patrocinio profesional del <strong>Dr. Julio César Saavedra Gonzales (RPA N° 5571820JCSG)</strong>, "
            f"dentro del proceso <strong>NUREJ {nurej_txt}</strong>, ante Su Autoridad con respeto expongo y pido:"
        )
        firmas_html = """
        <table class="tbl-firmas">
          <tr>
            <td style="width:50%;"><div class="espacio-firma"></div><div class="linea-f"></div>
              <strong>DR. IGNACIO PASTOR TAPIA VARGAS</strong><br/>C.I. N° 1115682 Ch. · Compareciente</td>
            <td style="width:50%;"><div class="espacio-firma"></div><div class="linea-f"></div>
              <strong>DR. JULIO CÉSAR SAAVEDRA GONZALES</strong><br/>Abogado Patrocinante · <strong>RPA N° 5571820JCSG</strong></td>
          </tr>
        </table>
        """

    es_bisa_24h = info_grupo["nurej_corto"] == "10137920" and info_grupo["estrado_slug"] == "SALA_CIVIL_SEGUNDA"
    clausula_24h = (
        " En particular, dentro del término fatal de <strong>veinticuatro (24) horas (Art. 226.I, III y IV CPC)</strong> respecto al "
        "<strong>Auto de Vista S.C.C. II N° 674/2.026 de 26/11/2026</strong>, ratificamos nuestros cuatro puntos de explicación, "
        "complementación y enmienda: <strong>(1)</strong> dejar salvada para primera instancia la eficacia de orden público del Certificado "
        "SEPREC N° 1199706/2026 (QR: 6MN94L5MM5) y puntos reservados el 16/11/2026; <strong>(2)</strong> aclarar que se mantienen firmes e "
        "incólumes el Decreto de 13/10/2026 y los Puntos 2, 3 y 4 del Auto Simple N° 1261 (fs. 539–540); <strong>(3)</strong> ordenar "
        "devolución foliada al Juzgado 14° de todas las pruebas acumuladas el 16/11/2026 sin costas; y <strong>(4)</strong> enmendar el "
        "«Tomo N°» en blanco (fs. 4533–4535) y el nombre completo «Claudia Daniela Drew Hurtado»."
        if es_bisa_24h else ""
    )

    # Ajustar tamano para garantizar ESTRICTAMENTE 1 SOLA PAGINA exacta (pagina impar 1) en el 100% de los casos
    n_ev = len(envios_lista)
    es_largo = (n_ev >= 4 or es_bisa_24h or modalidad == "LAB_SRL")
    font_body = "9.4pt" if es_largo else "10.0pt"
    lh_body = "1.14" if es_largo else "1.18"
    sig_h = "13mm" if es_largo else "15.5mm"

    html_doc = f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8" />
<style>
  @page {{
    size: 210mm 297mm;
    margin-top: 50mm;
    margin-bottom: 22mm;
    margin-left: 30mm;
    margin-right: 30mm;
    @bottom-center {{
      content: counter(page);
      font-family: "Times New Roman", Times, serif;
      font-size: 10pt;
      color: #000000;
      border-top: 0.5pt solid #666666;
      padding-top: 1.5mm;
      width: 100%;
    }}
  }}
  * {{ box-sizing: border-box; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
  body {{
    margin: 0; padding: 0;
    font-family: "Times New Roman", Times, Georgia, serif;
    font-size: {font_body}; line-height: {lh_body};
    color: #000000; background: #FFFFFF; text-align: justify;
  }}
  .nurej-bar {{
    border: 1.3pt solid #000000; background: #EFEFEF;
    padding: 3pt 7pt; font-size: 11.2pt; font-weight: bold;
    text-align: center; margin-bottom: 4.5pt; text-transform: uppercase;
  }}
  .dest {{ font-size: 10.6pt; font-weight: bold; text-transform: uppercase; text-align: left; margin-bottom: 4pt; }}
  .suma {{
    border-left: 3.2pt solid #000000; background: #F5F5F5;
    padding: 3.5pt 7pt; font-size: 9.6pt; font-weight: bold;
    line-height: 1.16; margin-bottom: 5pt;
  }}
  .sec {{ font-weight: bold; text-transform: uppercase; margin-top: 4.5pt; margin-bottom: 2pt; font-size: 10.1pt; }}
  p {{ margin: 0 0 4pt 0; }}
  .tbl-firmas {{ width: 100%; border-collapse: collapse; margin-top: 2pt; break-inside: avoid; }}
  .tbl-firmas td {{ vertical-align: bottom; text-align: center; padding: 1pt 3pt; font-size: 8.3pt; line-height: 1.12; }}
  .espacio-firma {{ height: {sig_h}; }}
  .linea-f {{ border-top: 0.8pt solid #000000; width: 90%; margin: 0 auto 2pt auto; }}
</style>
</head>
<body>
  <div class="nurej-bar">NUREJ: {nurej_txt}</div>
  <div class="dest">{dest_txt}</div>
  <div class="suma">
    SUMA: RATIFICA AUTENTICIDAD MATERIAL Y ARRIMA COMPROBANTES OFICIALES DE MEMORIAL(ES) Y PRUEBAS CON CÓDIGO QR INGRESADOS VÍA PLATAFORMA SIREJ WEB, EXIGIENDO SU PASE INMEDIATO A DESPACHO Y VINCULACIÓN DEL RPA N° 5571820JCSG (ARTS. 24, 115.II Y 180.I CPE; ARTS. 71, 113.I Y 148.III LEY N° 439; ART. 78.I LEY N° 164; ARTS. 94 Y 95 LEY N° 025).-
  </div>
  <p>{exordio_html}</p>
  <div class="sec">I. RATIFICACIÓN AUTÓGRAFA Y CONSOLIDACIÓN DE ENVÍOS ELECTRÓNICOS SIREJ WEB.-</div>
  <p>Al amparo de los Artículos 24, 115 Parágrafo II y 180 Parágrafo I de la Constitución Política del Estado, Artículos 69, 71, 113 Parágrafo I y 148 Parágrafo III de la Ley N° 439 y Artículo 78 Parágrafo I de la Ley N° 164, arrimamos en soporte físico los Comprobantes Oficiales de Recepción Electrónica del sistema <strong>SIREJ Web</strong> correspondientes a nuestro(s) envío(s) sobre <em>{desc_objeto}</em> ingresado(s) en fecha(s): {resumen_envios}; ratificando y confirmando íntegramente con nuestras firmas autógrafas originales en bolígrafo azul al pie del presente escrito todo su contenido, fundamentos, anexos documentales con validación QR y petitorios, conservando a todos los efectos procesales la fecha y hora exacta registrada en el servidor informático del Órgano Judicial.{clausula_24h}</p>
  <div class="sec">II. PETITORIO CONCRETO.-</div>
  <p><strong>PRIMERO.-</strong> Tener por materialmente ratificados y confirmados con firma autógrafa original los memoriales, anexos probatorios QR y comprobantes electrónicos detallados precedentemente, disponiendo que por Secretaría se descarguen e impriman de la bandeja del sistema SIREJ, se cosan y folien en obrados y pasen en el día a despacho para su resolución motivada conforme a los Artículos 94 y 95 de la Ley N° 025.<br/>
  <strong>SEGUNDO.-</strong> Conminar a Secretaría a vincular de inmediato en la tabla <em>Lista de Partes</em> de SIREJ React al patrocinio profesional con Matrícula <strong>RPA N° 5571820JCSG</strong> y franquear código Web-ID.</p>
  <p><strong>OTROSÍ ÚNICO.-</strong> Adjuntamos Comprobante(s) Oficial(es) impreso(s) de envío en Plataforma SIREJ Web ({n_ev} constancia[s]), ratificando domicilio telemático obligatorio en el Casillero SIREJ/Hermes <strong>RPA N° 5571820JCSG</strong>, WhatsApp <strong>+591 69674560</strong> y <strong>+591 76123237</strong>, y Ciudadanía Digital <strong>C.I. 1115682</strong>.</p>
  <p style="text-align:right; font-weight:bold; margin-top:3pt;">Será Justicia. &nbsp;&nbsp; Sucre, 27 de noviembre de 2026.</p>
  {firmas_html}
</body>
</html>"""

    tmp_dir = Path("/tmp/agy_ratificaciones_1pag")
    tmp_dir.mkdir(parents=True, exist_ok=True)
    slug = out_pdf.stem[:48]
    h_file = tmp_dir / f"{slug}.html"
    h_file.write_text(html_doc, encoding="utf-8")
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    subprocess.run(
        [
            CHROME_BIN,
            "--headless=new",
            "--disable-gpu",
            f"--user-data-dir=/tmp/chrome_ratif_{slug[:20]}",
            "--no-pdf-header-footer",
            f"--print-to-pdf={out_pdf}",
            f"file://{h_file.resolve()}",
        ],
        check=True,
    )
    return len(PdfReader(str(out_pdf)).pages)


def armar_memoriales_confirmacion_por_nurej_y_estrado() -> dict:
    """
    Construye 08_PARA_IMPRIMIR_CON_COMPROBANTE (y su espejo en Carpeta Roja):
      - 01_MEMORIALES_CONFIRMACION_POR_NUREJ_Y_ESTRADO/ (1 memorial limpio de 1 hoja por NUREJ y Estrado)
      - 02_COMPROBANTES_SIREJ_WEB_LIMPIOS_A4/ (todos los comprobantes normalizados a 1 hoja A4 gris)
      - 03_PAQUETES_UNIDOS_CONFIRMACION_MAS_COMPROBANTES/ (Memorial + Comprobante[s] juntos)
    """
    import shutil
    from collections import OrderedDict
    from subir_7_paquetes_autorizados_sirej import CARGOS_OUT

    for d_root in (DIR_IMPRIMIR_COMP, RED_IMPRIMIR_COMP):
        if d_root.exists():
            shutil.rmtree(d_root)
        d_root.mkdir(parents=True, exist_ok=True)

    d_mem = DIR_IMPRIMIR_COMP / "01_MEMORIALES_CONFIRMACION_POR_NUREJ_Y_ESTRADO"
    d_com = DIR_IMPRIMIR_COMP / "02_COMPROBANTES_SIREJ_WEB_LIMPIOS_A4"
    d_uni = DIR_IMPRIMIR_COMP / "03_PAQUETES_UNIDOS_CONFIRMACION_MAS_COMPROBANTES"
    for sub in (d_mem, d_com, d_uni):
        sub.mkdir(parents=True, exist_ok=True)

    conn = sqlite3.connect(DB_PATH)
    rows = conn.execute(
        "SELECT nurej, pdf_enviado, fecha_envio, cargo_pdf FROM envios_unicos ORDER BY fecha_envio"
    ).fetchall()
    conn.close()

    grupos: dict[tuple[str, str], dict] = OrderedDict()
    for clave, pdf_env, f_env, cargo_nom in rows:
        meta = _clasificar_envio_estrado_y_modalidad(clave, pdf_env, cargo_nom)
        if not meta:
            continue
        k = (meta["estrado_slug"], meta["nurej_corto"])
        if k not in grupos:
            grupos[k] = {"meta": meta, "envios": []}
        grupos[k]["envios"].append({
            "clave": clave,
            "pdf_enviado": pdf_env,
            "fecha_envio": f_env,
            "cargo_pdf": cargo_nom,
        })

    # Ordenar por prioridad (01_URGENTE_0815AM primero, luego Salas, Magistratura, Juzgados Civiles, Juzgados Laborales)
    items_ord = sorted(grupos.values(), key=lambda g: (g["meta"]["orden"], g["meta"]["estrado_slug"], g["meta"]["nurej_corto"]))

    memoriales_creados: list[Path] = []
    comprobantes_creados: list[Path] = []
    unidos_creados: list[Path] = []

    for idx_g, grp in enumerate(items_ord, start=1):
        meta = grp["meta"]
        evs = grp["envios"]
        pref = f"{idx_g:02d}__ENVIAR_A_{meta['estrado_slug']}__NUREJ_{meta['nurej_corto']}"

        mem_path = d_mem / f"{pref}__MEMORIAL_CONFIRMACION_1_PAGINA_A4.pdf"
        n_pags_mem = _render_memorial_confirmacion_1pag_a4(meta, evs, mem_path)
        memoriales_creados.append(mem_path)

        w_unido = PdfWriter()
        for pg in PdfReader(str(mem_path)).pages:
            w_unido.add_page(pg)

        for j_ev, ev in enumerate(evs, start=1):
            clean_cargo_name = ev["cargo_pdf"].split(" (")[0].strip()
            c_src = CARGOS_OUT / clean_cargo_name
            if not c_src.is_file():
                alt = list(DIR_CARGOS.rglob(clean_cargo_name))
                c_src = alt[0] if alt else c_src
            if c_src.is_file():
                c_dst = d_com / f"{pref}__COMPROBANTE_{j_ev:02d}__{c_src.stem}_1PAG_A4.pdf"
                pdf_primera_pagina_a4_gris_limpio(c_src.read_bytes(), c_dst)
                comprobantes_creados.append(c_dst)
                for pg_c in PdfReader(str(c_dst)).pages:
                    w_unido.add_page(pg_c)

        uni_path = d_uni / f"{pref}__PAQUETE_COMPLETO_CONFIRMACION_MAS_{len(evs)}_COMPROBANTE_S_A4.pdf"
        with uni_path.open("wb") as fh:
            w_unido.write(fh)
        unidos_creados.append(uni_path)
        logging.info(f"[OK RATIFICACION #{idx_g:02d}] {pref} | Memorial: {n_pags_mem} pag(s) | Comprobantes: {len(evs)}")

    # Espejar todo en Carpeta Roja del Escritorio + poner en raiz el #01 URGENTE 08:15 AM
    shutil.copytree(DIR_IMPRIMIR_COMP, RED_IMPRIMIR_COMP, dirs_exist_ok=True)
    if unidos_creados:
        urg_roja = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS") / (
            "00_URGENTE_VIERNES_0815AM_SALA_CIVIL_SEGUNDA__NUREJ_10137920__MEMORIAL_CONFIRMACION_Y_COMPROBANTE_BISA_24H_A4.pdf"
        )
        shutil.copy2(unidos_creados[0], urg_roja)

    resumen = {
        "total_grupos_nurej_estrado": len(memoriales_creados),
        "total_comprobantes_1pag": len(comprobantes_creados),
        "memoriales": [str(p) for p in memoriales_creados],
        "comprobantes": [str(p) for p in comprobantes_creados],
        "unidos": [str(p) for p in unidos_creados],
    }
    (DIR_IMPRIMIR_COMP / "INDICE_IMPRESION_VIERNES_27_NOV_2026.json").write_text(
        json.dumps(resumen, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    shutil.copy2(
        DIR_IMPRIMIR_COMP / "INDICE_IMPRESION_VIERNES_27_NOV_2026.json",
        RED_IMPRIMIR_COMP / "INDICE_IMPRESION_VIERNES_27_NOV_2026.json",
    )
    return resumen


def imprimir_en_canon_impares_y_comprobantes(impresora: str = "Canon_G2000_series") -> dict:
    """
    Imprime directamente en Canon_G2000_series (A4, tinta negra / escala de grises):
      1) Todos los Comprobantes Oficiales SIREJ Web (1 ejemplar A4 cada uno).
      2) Todos los Memoriales de Confirmacion por NUREJ y Estrado: SOLO PAGINAS IMPARES (-o page-set=odd)
         en 4 EJEMPLARES (-n 4 -o Collate=true). Al caber en 1 pagina exacta (pagina 1 = impar),
         los 4 ejemplares salen listos en una sola pasada para firma en boligrafo azul.
    """
    import subprocess

    idx_file = DIR_IMPRIMIR_COMP / "INDICE_IMPRESION_VIERNES_27_NOV_2026.json"
    if not idx_file.is_file():
        resumen = armar_memoriales_confirmacion_por_nurej_y_estrado()
    else:
        resumen = json.loads(idx_file.read_text(encoding="utf-8"))

    jobs_comprobantes = []
    jobs_memoriales = []

    base_opts = [
        "lp", "-d", impresora,
        "-o", "PageSize=A4",
        "-o", "CNIJGrayScale=1",
        "-o", "CNIJGrayScaleCheckBox=1",
        "-o", "CNIJRGB2GrayConvert=1",
    ]

    # 1) Enviar Comprobantes Oficiales SIREJ Web (1 copia nitida de 1 pag cada uno)
    for comp_str in resumen["comprobantes"]:
        cp = Path(comp_str)
        if cp.is_file():
            r = subprocess.run(base_opts + ["-t", cp.name[:70], str(cp)], capture_output=True, text=True, check=False)
            jobs_comprobantes.append({"archivo": cp.name, "rc": r.returncode, "out": (r.stdout or r.stderr).strip()})

    # 2) Enviar Memoriales por NUREJ y Estrado: SOLO PAGINAS IMPARES en 4 EJEMPLARES
    for mem_str in resumen["memoriales"]:
        mp = Path(mem_str)
        if mp.is_file():
            cmd = base_opts + ["-n", "4", "-o", "Collate=true", "-o", "page-set=odd", "-t", f"4x_IMPAR_{mp.name[:60]}", str(mp)]
            r = subprocess.run(cmd, capture_output=True, text=True, check=False)
            jobs_memoriales.append({"archivo": mp.name, "rc": r.returncode, "out": (r.stdout or r.stderr).strip()})

    rep = {
        "impresora": impresora,
        "comprobantes_enviados": len(jobs_comprobantes),
        "memoriales_4x_impares_enviados": len(jobs_memoriales),
        "hojas_estimadas_totales": len(jobs_comprobantes) + (len(jobs_memoriales) * 4),
        "detalle_comprobantes": jobs_comprobantes,
        "detalle_memoriales": jobs_memoriales,
    }
    (DIR_IMPRIMIR_COMP / "BITACORA_COLA_CANON_26_NOV_2026.json").write_text(
        json.dumps(rep, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    logging.info(
        f"[CANON COLA LISTA] {len(jobs_comprobantes)} comprobantes (1x) + "
        f"{len(jobs_memoriales)} memoriales (4x impares) -> ~{rep['hojas_estimadas_totales']} hojas en {impresora}"
    )
    return rep


def _render_memorial_sustantivo_1pag_lab_srl(
    nurej_titulo: str,
    destinatario: str,
    suma_txt: str,
    cuerpo_html: str,
    petitorio_1: str,
    petitorio_2: str,
    otrosi_txt: str,
    out_pdf: Path,
) -> int:
    """
    Genera en 1 SOLA PAGINA A4 exacta (blanco y negro, 5,0 cm margen superior libre en blanco,
    3,0 cm laterales e inferior, sin firmas graficas para firma autografa en boligrafo azul)
    un memorial sustantivo autónomo de VASER LIPO CENTER S.R.L. (Opción B, reserva Art. 195 C.Com.)
    listo para ventanilla incluso si Chrome CDP no estaba desbloqueado al momento de imprimir.
    """
    import html as html_mod
    import subprocess

    CHROME_BIN = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
    nurej_e = html_mod.escape(nurej_titulo)
    dest_e = html_mod.escape(destinatario)
    suma_e = html_mod.escape(suma_txt)

    html_doc = f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8" />
<style>
  @page {{
    size: 210mm 297mm;
    margin-top: 50mm;
    margin-bottom: 22mm;
    margin-left: 30mm;
    margin-right: 30mm;
    @bottom-center {{
      content: counter(page);
      font-family: "Times New Roman", Times, serif;
      font-size: 10pt;
      color: #000000;
      border-top: 0.5pt solid #666666;
      padding-top: 1.5mm;
      width: 100%;
    }}
  }}
  * {{ box-sizing: border-box; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
  body {{
    margin: 0; padding: 0;
    font-family: "Times New Roman", Times, Georgia, serif;
    font-size: 9.4pt; line-height: 1.14;
    color: #000000; background: #FFFFFF; text-align: justify;
  }}
  .nurej-bar {{
    border: 1.3pt solid #000000; background: #EFEFEF;
    padding: 3pt 7pt; font-size: 11.2pt; font-weight: bold;
    text-align: center; margin-bottom: 4.5pt; text-transform: uppercase;
  }}
  .dest {{ font-size: 10.5pt; font-weight: bold; text-transform: uppercase; text-align: left; margin-bottom: 4pt; }}
  .suma {{
    border-left: 3.2pt solid #000000; background: #F5F5F5;
    padding: 3.5pt 7pt; font-size: 9.4pt; font-weight: bold;
    line-height: 1.15; margin-bottom: 5pt;
  }}
  .sec {{ font-weight: bold; text-transform: uppercase; margin-top: 4pt; margin-bottom: 2pt; font-size: 10.0pt; }}
  p {{ margin: 0 0 4pt 0; }}
  .tbl-firmas {{ width: 100%; border-collapse: collapse; margin-top: 2pt; break-inside: avoid; }}
  .tbl-firmas td {{ vertical-align: bottom; text-align: center; padding: 1pt 3pt; font-size: 8.3pt; line-height: 1.12; }}
  .espacio-firma {{ height: 13mm; }}
  .linea-f {{ border-top: 0.8pt solid #000000; width: 90%; margin: 0 auto 2pt auto; }}
</style>
</head>
<body>
  <div class="nurej-bar">NUREJ: {nurej_e}</div>
  <div class="dest">{dest_e}</div>
  <div class="suma">{suma_e}</div>
  <p><strong>MARVIN GILMAR MEDRANO CHAMOSO</strong>, en condición acreditada de único Representante Legal vigente de <strong>VASER LIPO CENTER S.R.L.</strong> (Matrícula SEPREC y NIT N° <strong>183728027</strong>, QR: <strong>GX5X12Y891</strong>; Testimonio de Poder N° <strong>224/2026</strong>, QR: <strong>F37moRvsfJC2</strong>), e <strong>IGNACIO PASTOR TAPIA VARGAS</strong>, con C.I. N° <strong>1115682 Ch.</strong>, compareciendo exclusivamente bajo reserva expresa del velo societario prevista en el <strong>Artículo 195 del Código de Comercio, SCP 0140/2019-S2 y Auto de Vista Firme N° 131/2026</strong> sin asumir legitimación pasiva personal; ambos con el patrocinio del <strong>Dr. Julio César Saavedra Gonzales (RPA N° 5571820JCSG)</strong>, dentro del proceso <strong>NUREJ {nurej_e}</strong>, ante Su Autoridad con respeto exponemos y pedimos:</p>
  <div class="sec">I. FUNDAMENTACIÓN JURÍDICA Y VERIFICACIÓN ESTATAL QR EN TRES SEGUNDOS.-</div>
  <p>{cuerpo_html}</p>
  <div class="sec">II. PETITORIO CONCRETO.-</div>
  <p><strong>PRIMERO.-</strong> {petitorio_1}<br/>
  <strong>SEGUNDO.-</strong> {petitorio_2}</p>
  <p><strong>OTROSÍ ÚNICO.-</strong> {otrosi_txt} Ratificamos domicilio telemático obligatorio en el Casillero SIREJ/Hermes <strong>RPA N° 5571820JCSG</strong>, WhatsApp <strong>+591 69674560</strong> y <strong>+591 76123237</strong>, y Ciudadanía Digital <strong>C.I. 1115682</strong>.</p>
  <p style="text-align:right; font-weight:bold; margin-top:3pt;">Será Justicia. &nbsp;&nbsp; Sucre, 27 de noviembre de 2026.</p>
  <table class="tbl-firmas">
    <tr>
      <td style="width:33%;"><div class="espacio-firma"></div><div class="linea-f"></div>
        <strong>LIC. MARVIN G. MEDRANO CHAMOSO</strong><br/>Rep. Legal VASER LIPO CENTER S.R.L.<br/>(NIT/SEPREC 183728027)</td>
      <td style="width:34%;"><div class="espacio-firma"></div><div class="linea-f"></div>
        <strong>DR. IGNACIO P. TAPIA VARGAS</strong><br/>C.I. N° 1115682 Ch. · <em>Ad Cautelam</em><br/>(Reserva Velo Art. 195 C.Com.)</td>
      <td style="width:33%;"><div class="espacio-firma"></div><div class="linea-f"></div>
        <strong>DR. JULIO CÉSAR SAAVEDRA G.</strong><br/>Abogado Patrocinante<br/><strong>RPA N° 5571820JCSG</strong></td>
    </tr>
  </table>
</body>
</html>"""

    tmp_dir = Path("/tmp/agy_ratificaciones_1pag")
    tmp_dir.mkdir(parents=True, exist_ok=True)
    slug = out_pdf.stem[:48]
    h_file = tmp_dir / f"{slug}.html"
    h_file.write_text(html_doc, encoding="utf-8")
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    subprocess.run(
        [
            CHROME_BIN,
            "--headless=new",
            "--disable-gpu",
            f"--user-data-dir=/tmp/chrome_sust_{slug[:20]}",
            "--no-pdf-header-footer",
            f"--print-to-pdf={out_pdf}",
            f"file://{h_file.resolve()}",
        ],
        check=True,
    )
    return len(PdfReader(str(out_pdf)).pages)


def completar_faltantes_viernes_canon(impresora: str = "Canon_G2000_series") -> dict:
    """
    1) Intenta subir a SIREJ Web (si Chrome CDP conecta en <=22s) los paquetes faltantes de:
       - Marcela Vargas (10110331: Sala Social 1a y Juzgado 4o Laboral)
       - Caja Nacional actual 091 (10140091: Sala Social 1a y Juzgado 3o Laboral)
       - Carla Loayza (10209417: Juzgado 3o Laboral)
    2) Reconstruye 08_PARA_IMPRIMIR_CON_COMPROBANTE (y Carpeta Roja) con todos los memoriales en 1 pag.
    3) Si alguno de esos 5 frentes no pudo subirse en vivo porque Chrome CDP no fue autorizado a tiempo,
       genera su Memorial Sustantivo de 1 página A4 B/N (con margen superior 5,0 cm libre) listo para ventanilla.
    4) Envia a Canon_G2000_series UNICAMENTE las impresiones y comprobantes faltantes reportados por el Dr. Tapia.
    """
    import re
    import shutil
    import subprocess
    from subir_7_paquetes_autorizados_sirej import (
        CARGOS_OUT,
        DRIVE_SYNC,
        ROJA_CARGOS,
        conectar_cdp_paciente,
        now_iso,
        sha256_bytes,
        sha256_file,
        subir_por_documentos_externos,
    )
    from subir_3_restantes_sirej import subir_doc_ext_robusto

    SRC_DIR = DIR_FIRMADOS / "REVISION_PREVIA_26_NOV_2026"
    objetivos_sirej = [
        (
            "DOC_SEC", "10110331__10A_SalaSocial1_Marcela_5Llaves_AV157_Pruebas", "10110331",
            SRC_DIR / "10A_SALA_SOCIAL_1RA__NUREJ_10110331__MARCELA_VARGAS_EJECUCION_5_LLAVES_AV157_ESPEJO_AV131_SOBRESEIMIENTO_PENAL_Y_QR_A4.pdf",
            "1", "SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1.", "18168005",
            "VASER LIPO CENTER SRL MARVIN MEDRANO APERSONAMIENTO VELO ART 195 5 LLAVES AV 157/2026 ESPEJO AV 131/2026 Y SOBRESEIMIENTO PENAL",
            "10A_SalaSocial1_Marcela_5Llaves_QR",
        ),
        (
            "DOC_ORI", "10110331__10B_Juzgado4Lab_Marcela_Resguardo_Doble_Alzada", "10110331",
            SRC_DIR / "10B_JUZGADO_4_TRABAJO__NUREJ_10110331__MARCELA_VARGAS_RESGUARDO_DOBLE_ALZADA_VELO_ART195_AV131_AV157_Y_QR_A4.pdf",
            "1", r"TRAB\.\s*Y\s*SEG\.\s*SOCIAL\s+4(?:\.|\b)", "18010004",
            "VASER LIPO CENTER SRL MARVIN MEDRANO PONE EN CONOCIMIENTO SORTEO SALA SOCIAL 1RA DOBLE ALZADA Y RESERVA VELO ART 195 CCOM",
            "10B_Juzgado4Lab_Marcela_DobleAlzada_QR",
        ),
        (
            "DOC_SEC", "10140091__11A_SalaSocial1_CNS_091_CosaJuzgada_AV131", "10140091",
            SRC_DIR / "11A_SALA_SOCIAL_1RA__NUREJ_10140091__CNS_COACTIVO_ACTUAL_091_CUMPLIMIENTO_COSA_JUZGADA_AV_131_2026_VELO_ART195_Y_QR_A4.pdf",
            "1", "SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1.", "18168005",
            "VASER LIPO CENTER SRL MARVIN MEDRANO EXIGE CUMPLIMIENTO COSA JUZGADA AUTO DE VISTA FIRME 131/2026 Y VELO ART 195 CCOM",
            "11A_SalaSocial1_CNS_091_AV131_QR",
        ),
        (
            "DOC_ORI", "10140091__11B_Juzgado3Lab_CNS_091_Ejecucion_AV131", "10140091",
            SRC_DIR / "11B_JUZGADO_3_TRABAJO__NUREJ_10140091__CNS_COACTIVO_ACTUAL_091_EJECUCION_AV_131_2026_EXCLUSION_SOCIO_ART195_Y_QR_A4.pdf",
            "1", r"TRAB\.\s*Y\s*SEG\.\s*SOCIAL\s+3(?:\.|\b)", "18010003",
            "VASER LIPO CENTER SRL MARVIN MEDRANO EXIGE EJECUCION INMEDIATA AV FIRME 131/2026 EXCLUSION SOCIO ART 195 CCOM Y LISTA PARTES",
            "11B_Juzgado3Lab_CNS_091_AV131_QR",
        ),
        (
            "ARCH_FORCE", "10209417__07B_Juzgado3Lab_Carla_Martirio_Espejo_Pruebas", "10209417",
            SRC_DIR / "07B_JUZGADO_3_TRABAJO__NUREJ_10209417__CARLA_LOAYZA_MARTIRIO_ESPEJO_QUEJA_SALA_SOCIAL_18611718_COMPULSA_MULTA_1000BS_Y_PRUEBAS_QR_A4.pdf",
            "", r"TRAB\.\s*Y\s*SEG\.\s*SOCIAL\s+3(?:\.|\b)", "18010003",
            "VASER LIPO CENTER SRL MARVIN MEDRANO PONE EN CONOCIMIENTO QUEJA SALA SOCIAL 1RA 18611718 SUBIDA COMPULSA Y DEMOLICION MULTA BS 1000",
            "07B_Juzgado3Lab_Carla_Espejo_Pruebas",
        ),
    ]

    conn = sqlite3.connect(DB_PATH)
    ya_enviados = {r[0] for r in conn.execute("SELECT nurej FROM envios_unicos").fetchall()}
    pend_sirej = [it for it in objetivos_sirej if it[1] not in ya_enviados and it[3].is_file()]
    subidos_en_vivo: list[str] = []

    if pend_sirej:
        try:
            with sync_playwright() as pw:
                subprocess.run(["osascript", "-e", 'tell application "Google Chrome" to activate'], check=False)
                browser = conectar_cdp_paciente(pw, timeout_ms=22000)
                tabs = [pg for ctx in browser.contexts for pg in ctx.pages if "sirej.organojudicial.gob.bo/admin" in pg.url]
                if tabs:
                    page = tabs[-1]
                    page.bring_to_front()
                    cdp = page.context.new_cdp_session(page)
                    cdp.send("Page.enable")
                    for modo, clave, nurej, pdf_p, tipo_doc, fb_kw_or_sec, fb_id, desc, etiq in pend_sirej:
                        try:
                            cargo_pdf_path: Path | None = None
                            cargo_bytes: bytes = b""
                            ahora = now_iso()
                            if modo == "DOC_SEC":
                                try:
                                    res = subir_doc_ext_robusto(page, cdp, nurej, pdf_p, tipo_doc, fb_kw_or_sec, desc, etiq)
                                    raw_p = Path(res["comprobante_pdf"])
                                    a4_p = raw_p.with_name(raw_p.stem + "_A4.pdf")
                                    cargo_bytes = pdf_primera_pagina_a4_gris_limpio(raw_p.read_bytes(), a4_p)
                                    cargo_pdf_path = a4_p
                                    ahora = res["fecha_hora_bo"]
                                except Exception as e_sec:
                                    logging.warning(f"[FALLBACK ARCHIVO {clave}] {e_sec}")
                                    _, cargo_pdf_path, cargo_bytes = subir_archivo_directo_unidad(
                                        page, cdp, nurej, pdf_p, etiq, fb_id=fb_id, fb_kw=r"SALA\s+SOCIAL.*1", forzar_unidad_regex=True
                                    )
                            elif modo == "DOC_ORI":
                                try:
                                    res = subir_por_documentos_externos(page, cdp, nurej, pdf_p, tipo_doc, None, desc, etiq)
                                    raw_p = Path(res["comprobante_pdf"])
                                    a4_p = raw_p.with_name(raw_p.stem + "_A4.pdf")
                                    cargo_bytes = pdf_primera_pagina_a4_gris_limpio(raw_p.read_bytes(), a4_p)
                                    cargo_pdf_path = a4_p
                                    ahora = res["fecha_hora_bo"]
                                except Exception as e_ori:
                                    logging.warning(f"[FALLBACK ARCHIVO {clave}] {e_ori}")
                                    _, cargo_pdf_path, cargo_bytes = subir_archivo_directo_unidad(
                                        page, cdp, nurej, pdf_p, etiq, fb_id=fb_id, fb_kw=fb_kw_or_sec, forzar_unidad_regex=True
                                    )
                            else:
                                _, cargo_pdf_path, cargo_bytes = subir_archivo_directo_unidad(
                                    page, cdp, nurej, pdf_p, etiq, fb_id=fb_id, fb_kw=fb_kw_or_sec, forzar_unidad_regex=True
                                )
                            if cargo_pdf_path and cargo_bytes:
                                for dst in (ROJA_CARGOS, DRIVE_SYNC):
                                    dst.mkdir(parents=True, exist_ok=True)
                                    (dst / cargo_pdf_path.name).write_bytes(cargo_bytes)
                                conn.execute(
                                    "INSERT OR REPLACE INTO envios_unicos (nurej, pdf_enviado, sha256_pdf, fecha_envio, cargo_pdf, sha256_cargo) VALUES (?, ?, ?, ?, ?, ?)",
                                    (clave, pdf_p.name, sha256_file(pdf_p), ahora, cargo_pdf_path.name, sha256_bytes(cargo_bytes)),
                                )
                                conn.commit()
                                subidos_en_vivo.append(clave)
                                logging.info(f"[SUBIDO EN VIVO] {clave} -> {cargo_pdf_path.name}")
                        except Exception as exc_item:
                            logging.warning(f"[NO SUBIDO EN VIVO {clave}] {exc_item}")
                else:
                    logging.warning("[CDP CONECTO PERO SIN PESTANA SIREJ ABIERTA]")
        except Exception as exc_cdp:
            logging.warning(f"[CHROME CDP NO DISPONIBLE EN 22s — ACTIVANDO MEMORIALES SUSTANTIVOS 1 PAG] {exc_cdp}")
    conn.close()

    # Reconstruir carpeta 08_PARA_IMPRIMIR_CON_COMPROBANTE con todo lo registrado en envios_unicos
    resumen = armar_memoriales_confirmacion_por_nurej_y_estrado()
    d_mem = DIR_IMPRIMIR_COMP / "01_MEMORIALES_CONFIRMACION_POR_NUREJ_Y_ESTRADO"
    d_com = DIR_IMPRIMIR_COMP / "02_COMPROBANTES_SIREJ_WEB_LIMPIOS_A4"

    # Verificar si 10110331 (Sala + J4), 10140091 (Sala + J3) y 10209417 (J3) ya tienen memorial en d_mem;
    # si alguno no subio en vivo, generar su Memorial Sustantivo de 1 pagina A4 listo para ventanilla!
    existentes_mem = {p.name: p for p in d_mem.glob("*.pdf")}
    sustantivos_specs = [
        (
            "SALA_SOCIAL_PRIMERA", "10110331",
            "90__ENVIAR_A_SALA_SOCIAL_PRIMERA__NUREJ_10110331__MEMORIAL_SUSTANTIVO_1_PAGINA_A4.pdf",
            "10110331 (CAUSA 30/21 · VOCAL RELATOR DR. ERICK R. MIRANDA FLORES)",
            "SEÑOR PRESIDENTE Y SEÑORES VOCALES DE LA SALA SOCIAL Y ADMINISTRATIVA PRIMERA DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA.-",
            "SUMA: APERSONAMIENTO SOCIETARIO EXCLUSIVO DE «VASER LIPO CENTER S.R.L.» (QR: GX5X12Y891 Y F37moRvsfJC2; RESERVA VELO ART. 195 C.COM.), EJECUCIÓN DE LAS 5 LLAVES DEL AUTO DE VISTA N° 157/2026 EN ESPEJO CON EL AUTO DE VISTA FIRME N° 131/2026, INTEGRACIÓN DE LOS 4 CARGOS DE DOBLE ALZADA Y SOBRESEIMIENTO PENAL FIRME (ARTS. 24, 115.II Y 180.I CPE; ART. 78.I LEY N° 164).-",
            "Ante el sorteo de Vocal Relator de <strong>20/11/2026</strong> y providencia notificada el <strong>24/11/2026</strong>, acreditamos mediante validación estatal QR en tres segundos (Art. 78.I Ley N° 164) que la única persona jurídica empleadora es <strong>VASER LIPO CENTER S.R.L. (NIT/SEPREC 183728027, QR: GX5X12Y891)</strong> representada exclusivamente por el <strong>Lic. Marvin Gilmar Medrano Chamoso (Poder N° 224/2026, QR: F37moRvsfJC2)</strong>, invocando las <strong>5 Llaves del Auto de Vista N° 157/2026 (11/09/2026)</strong> en espejo con el <strong>Auto de Vista Firme N° 131/2026 (02/09/2026)</strong>, los 4 Cargos SIREJ de Doble Alzada (<strong>18449421, 18489943, 18545685 y 18551905</strong>) y el <strong>Sobreseimiento Penal Ejecutoriado de 12/10/2026 (CUD 101102012300920)</strong>.",
            "Tenernos por formalmente apersonados ante esta Sala Social Primera respetando la separación patrimonial del socio cuotista (<strong>Art. 195 C.Com.</strong>, Revocatoria N° 173/2022 y <strong>AV Firme N° 131/2026</strong>), vinculando en SIREJ React al patrocinio <strong>RPA N° 5571820JCSG</strong>.",
            "Resolver la Doble Alzada aplicando estrictamente las 5 Llaves del <strong>AV N° 157/2026</strong>, la Cosa Juzgada del <strong>AV N° 131/2026</strong> y la verdad material del Sobreseimiento Penal Firme.",
            "Invocamos prueba trasladada de Vuestra propia Sala (AV N° 131/2026 y AV N° 157/2026) y validación óptica QR estatal (GX5X12Y891 y F37moRvsfJC2).",
        ),
        (
            "JUZGADO_4_TRABAJO", "10110331",
            "91__ENVIAR_A_JUZGADO_4_TRABAJO__NUREJ_10110331__MEMORIAL_SUSTANTIVO_1_PAGINA_A4.pdf",
            "10110331 (CAUSA N° 30/21 · MARCELA IVONNE VARGAS VARGAS)",
            "SEÑOR(A) JUEZ DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 4 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
            "SUMA: RATIFICA PERSONERÍA SOCIETARIA EXCLUSIVA DE «VASER LIPO CENTER S.R.L.» (QR: GX5X12Y891 Y F37moRvsfJC2; RESERVA VELO ART. 195 C.COM.), PONE EN CONOCIMIENTO SORTEO DE VOCAL RELATOR EN SALA SOCIAL PRIMERA (20/11/2026) DENTRO DE LA DOBLE ALZADA Y EXIGE VINCULACIÓN DEL RPA N° 5571820JCSG.-",
            "Ponemos en conocimiento formal de Su Autoridad que la Doble Alzada interpuesta bajo los <strong>Cargos SIREJ N° 18449421, 18489943, 18545685 y 18551905</strong> se halla radicada y sorteada el <strong>20/11/2026</strong> ante Vocal Relator en la <strong>Sala Social y Administrativa Primera</strong>, rigiendo la separación patrimonial del socio cuotista conforme al <strong>Artículo 195 del Código de Comercio, Auto de Vista Firme N° 131/2026 y Auto de Vista N° 157/2026</strong>, así como el <strong>Sobreseimiento Penal Ejecutoriado (CUD 101102012300920)</strong>.",
            "Tener presente la radicatoria en Segunda Instancia y reconocer como único sujeto pasivo empleador a <strong>VASER LIPO CENTER S.R.L. (Lic. Marvin Gilmar Medrano Chamoso, QR: GX5X12Y891 y F37moRvsfJC2)</strong>, absteniéndose de cualquier medida personal contra el socio cuotista.",
            "Conminar a Secretaría a vincular de inmediato en <em>Lista de Partes</em> de SIREJ React al patrocinio profesional <strong>RPA N° 5571820JCSG</strong> y franquear código Web-ID.",
            "Invocamos eficacia probatoria directa por código QR estatal (Art. 78.I Ley N° 164: GX5X12Y891 y F37moRvsfJC2) y Autos de Vista N° 131/2026 y N° 157/2026.",
        ),
        (
            "SALA_SOCIAL_PRIMERA", "10140091",
            "92__ENVIAR_A_SALA_SOCIAL_PRIMERA__NUREJ_10140091__MEMORIAL_SUSTANTIVO_1_PAGINA_A4.pdf",
            "10140091 (COACTIVO SOCIAL C.N.S. N° 08/2023 · AUTO DE VISTA FIRME N° 131/2026)",
            "SEÑOR PRESIDENTE Y SEÑORES VOCALES DE LA SALA SOCIAL Y ADMINISTRATIVA PRIMERA DEL TRIBUNAL DEPARTAMENTAL DE JUSTICIA DE CHUQUISACA.-",
            "SUMA: APERSONAMIENTO SOCIETARIO EXCLUSIVO DE «VASER LIPO CENTER S.R.L.» (QR: GX5X12Y891 Y F37moRvsfJC2) Y EXIGENCIA DE CUMPLIMIENTO INMODIFICABLE DE LA COSA JUZGADA DEL AUTO DE VISTA FIRME N° 131/2026 DE 02/09/2026 (FS. 327–329 VTA.) Y ARTÍCULO 195 DEL CÓDIGO DE COMERCIO.-",
            "Ante la providencia notificada el <strong>23/11/2026</strong> en esta Sala Social Primera dentro del <strong>NUREJ 10140091 (Coactivo C.N.S. N° 08/2023, N.C. 01/2022)</strong>, invocamos la autoridad inmutable de Cosa Juzgada del <strong>Auto de Vista Firme N° 131/2026 de 02 de septiembre de 2026 (fs. 327–329 vta.)</strong> dictado por Vuestra propia Sala en esta misma causa, que anuló y prohibió toda medida coactiva o de apremio personal contra el socio cuotista al amparo del <strong>Artículo 195 del Código de Comercio y SCP 0140/2019-S2</strong>.",
            "Tener por apersonado al único Representante Legal vigente de <strong>VASER LIPO CENTER S.R.L. (Lic. Marvin Gilmar Medrano Chamoso, QR: GX5X12Y891 y F37moRvsfJC2)</strong> y vincular en SIREJ React la Matrícula <strong>RPA N° 5571820JCSG</strong>.",
            "Resguardar estrictamente la Cosa Juzgada del <strong>Auto de Vista Firme N° 131/2026 (fs. 327–329 vta.)</strong> encauzando cualquier actuación exclusivamente frente a la persona jurídica empleadora.",
            "Obra en este mismo expediente el Auto de Vista Firme N° 131/2026 (fs. 327–329 vta.) y validación QR SEPREC/SINPLU (GX5X12Y891 y F37moRvsfJC2).",
        ),
        (
            "JUZGADO_3_TRABAJO", "10140091",
            "93__ENVIAR_A_JUZGADO_3_TRABAJO__NUREJ_10140091__MEMORIAL_SUSTANTIVO_1_PAGINA_A4.pdf",
            "10140091 (COACTIVO SOCIAL C.N.S. N° 08/2023 · AUTO DE VISTA FIRME N° 131/2026)",
            "SEÑORA JUEZA DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
            "SUMA: EXIGE EJECUCIÓN ESTRICTA E INMEDIATA DEL AUTO DE VISTA FIRME N° 131/2026 DE 02/09/2026 (FS. 327–329 VTA.), EXCLUSIÓN DEFINITIVA DE COACCIÓN PERSONAL CONTRA EL SOCIO CUOTISTA (ART. 195 C.COM.) Y REGISTRO DE «VASER LIPO CENTER S.R.L.» Y RPA N° 5571820JCSG EN LISTA DE PARTES SIREJ REACT.-",
            "Ante la notificación de <strong>23/11/2026</strong> en el <strong>NUREJ 10140091</strong> y advirtiéndose que en <em>Lista de Partes</em> de SIREJ React aún se omite consignar a la sociedad empleadora, exigimos el acatamiento obligatorio e inmediato de la Cosa Juzgada del <strong>Auto de Vista Firme N° 131/2026 de 02/09/2026 (fs. 327–329 vta.)</strong>, siendo nulo de pleno derecho (Art. 122 CPE y Art. 17 Ley N° 025) cualquier acto que desconozca la separación patrimonial del <strong>Artículo 195 del Código de Comercio</strong>.",
            "Registrar como único sujeto coactivado en obrados y en SIREJ React a <strong>VASER LIPO CENTER S.R.L. (NIT/SEPREC 183728027, Lic. Marvin Gilmar Medrano Chamoso, QR: GX5X12Y891 y F37moRvsfJC2)</strong>, excluyendo de toda medida personal al socio cuotista.",
            "Conminar a Secretaría a vincular de inmediato en SIREJ React al patrocinio profesional con Matrícula <strong>RPA N° 5571820JCSG</strong>.",
            "Consta en obrados a fs. 327–329 vta. el Auto de Vista Firme N° 131/2026 y validación QR estatal en tres segundos (Art. 78.I Ley N° 164: GX5X12Y891 y F37moRvsfJC2).",
        ),
        (
            "JUZGADO_3_TRABAJO", "10209417",
            "94__ENVIAR_A_JUZGADO_3_TRABAJO__NUREJ_10209417__MEMORIAL_SUSTANTIVO_1_PAGINA_A4.pdf",
            "10209417 (CAUSA N° 47/2026 · CARLA VALERIA LOAYZA REYES ORTIZ)",
            "SEÑORA JUEZA DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
            "SUMA: PONE EN CONOCIMIENTO FORMAL QUEJA Y RECLAMO PRESENTADOS ANTE LA SALA SOCIAL Y ADMINISTRATIVA PRIMERA (CÓDIGO SIREJ-WEB 18611718 DE 26/11/2026), EXIGE REMISIÓN DE COMPULSA CONTRA EL EFECTO DIFERIDO (ART. 130 CPT Y ART. 279 CPC), REITERACIÓN DE INEXIGIBILIDAD DE MULTA NO EJECUTORIADA (CARGO SIREJ 18563088) Y VINCULACIÓN DEL RPA N° 5571820JCSG.-",
            "Ponemos en conocimiento formal de Su Autoridad que en fecha <strong>26/11/2026 hrs. 21:50:18 (Código SIREJ-WEB 18611718)</strong> se radicó ante la <strong>Sala Social y Administrativa Primera</strong> reclamo directo contra el bloqueo a Segunda Instancia mediante el ilegal «efecto diferido» (violatorio del <strong>Art. 130 del CPT</strong> y <strong>Arts. 260.I–II y 279 CPC</strong>) y contra la exclusión de <strong>VASER LIPO CENTER S.R.L. (QR: GX5X12Y891 y F37moRvsfJC2; Confesión Espontánea Cargo SIREJ 18529351 pág. 1)</strong>, hallándose legalmente suspendida e inexigible la multa del Punto SEXTO del Auto N° 639 por pender recurso tempestivo de 19h 06m (<strong>Cargo SIREJ N° 18563088 de 17/11/2026; Arts. 216 y 398 CPC</strong>).",
            "Tener presente el reclamo ingresado ante la Sala Social Primera (<strong>Código SIREJ-WEB 18611718</strong>), elevar en el día antecedentes de Compulsa y resolver motivadamente el <strong>Cargo SIREJ N° 18563088</strong> respetando la suspensión legal de toda multa no ejecutoriada.",
            "Vincular en <em>Lista de Partes</em> de SIREJ React a <strong>VASER LIPO CENTER S.R.L.</strong> y al patrocinio <strong>RPA N° 5571820JCSG</strong>.",
            "Se acredita mediante Código Oficial SIREJ-WEB 18611718, Cargo SIREJ N° 18563088 y validación QR SEPREC/SINPLU (GX5X12Y891 y F37moRvsfJC2).",
        ),
    ]

    sustantivos_creados: list[Path] = []
    for est_s, nur_s, fname_s, tit_s, dest_s, suma_s, cuerpo_s, p1_s, p2_s, otr_s in sustantivos_specs:
        ya_hay = any((f"ENVIAR_A_{est_s}__NUREJ_{nur_s}__" in k) for k in existentes_mem)
        if not ya_hay:
            out_s = d_mem / fname_s
            np_s = _render_memorial_sustantivo_1pag_lab_srl(tit_s, dest_s, suma_s, cuerpo_s, p1_s, p2_s, otr_s, out_s)
            sustantivos_creados.append(out_s)
            shutil.copy2(out_s, (RED_IMPRIMIR_COMP / "01_MEMORIALES_CONFIRMACION_POR_NUREJ_Y_ESTRADO" / fname_s))
            logging.info(f"[OK SUSTANTIVO 1 PAG] {fname_s} ({np_s} pag)")

    # 4) IMPRIMIR EN CANON UNICAMENTE LO QUE FALTA SEGUN EL CONTEO EXACTO DEL DR. TAPIA
    base_opts = [
        "lp", "-d", impresora,
        "-o", "PageSize=A4",
        "-o", "CNIJGrayScale=1",
        "-o", "CNIJGrayScaleCheckBox=1",
        "-o", "CNIJRGB2GrayConvert=1",
    ]

    todos_comp = sorted(d_com.glob("*.pdf"))
    todos_mem = sorted(d_mem.glob("*.pdf"))

    # A) Comprobantes SIREJ Web que le faltan (1x cada uno):
    nurejs_comp_faltan = {
        "10170320", "10170328", "10122780", "10191502-1",
        "10170497", "10209417", "10170321", "1070782",
        "10171640", "10199786", "10170325", "10156331",
        "10110331", "10140091",
    }
    jobs_comp = []
    for cp in todos_comp:
        # extraer NUREJ exacto entre __NUREJ_ y __COMPROBANTE_
        m_n = re.search(r"__NUREJ_([^_]+(?:-[0-9]+)?)__COMPROBANTE_", cp.name)
        if m_n and m_n.group(1) in nurejs_comp_faltan:
            r = subprocess.run(base_opts + ["-t", f"COMP_{cp.name[:60]}", str(cp)], capture_output=True, text=True, check=False)
            jobs_comp.append({"archivo": cp.name, "rc": r.returncode, "out": (r.stdout or r.stderr).strip()})

    # B) Memoriales de 1 pagina que le faltan:
    #    - 10191502-1: SOLO 1 HOJA (-n 1) porque dijo "10191502-1 falta una hoja de impresion"
    #    - 4 EJEMPLARES (-n 4 -o Collate=true -o page-set=odd) para los faltantes + corregidos de estrado:
    nurejs_mem_4x = {
        "10170320",  # reimpresion corregida para Sala Social 1a
        "10170497",
        "10209417",  # Sala Social 1a + Juzgado 3o Laboral
        "10170321",
        "1070782",
        "10171640",
        "10199786",  # corregido a Juzgado 11o Civil segun SIREJ en vivo
        "10170325",
        "10156331",
        "10110331",  # Marcela Vargas: Sala Social 1a + Juzgado 4o Laboral
        "10140091",  # Caja Nacional actual 091: Sala Social 1a + Juzgado 3o Laboral
    }
    jobs_mem = []
    hojas_mem = 0
    for mp in todos_mem:
        m_m = re.search(r"__NUREJ_([^_]+(?:-[0-9]+)?)__MEMORIAL_", mp.name)
        if not m_m:
            continue
        nj = m_m.group(1)
        if nj == "10191502-1":
            cmd = base_opts + ["-n", "1", "-o", "page-set=odd", "-t", f"1x_FALTA_{mp.name[:55]}", str(mp)]
            r = subprocess.run(cmd, capture_output=True, text=True, check=False)
            jobs_mem.append({"archivo": mp.name, "copias": 1, "rc": r.returncode, "out": (r.stdout or r.stderr).strip()})
            hojas_mem += 1
        elif nj in nurejs_mem_4x:
            cmd = base_opts + ["-n", "4", "-o", "Collate=true", "-o", "page-set=odd", "-t", f"4x_IMPAR_{mp.name[:55]}", str(mp)]
            r = subprocess.run(cmd, capture_output=True, text=True, check=False)
            jobs_mem.append({"archivo": mp.name, "copias": 4, "rc": r.returncode, "out": (r.stdout or r.stderr).strip()})
            hojas_mem += 4

    rep_f = {
        "impresora": impresora,
        "subidos_sirej_en_vivo": subidos_en_vivo,
        "memoriales_sustantivos_1pag": [p.name for p in sustantivos_creados],
        "comprobantes_1x_enviados": len(jobs_comp),
        "memoriales_enviados": len(jobs_mem),
        "hojas_memoriales_totales": hojas_mem,
        "hojas_totales_cola": len(jobs_comp) + hojas_mem,
        "detalle_comprobantes": jobs_comp,
        "detalle_memoriales": jobs_mem,
    }
    (DIR_IMPRIMIR_COMP / "BITACORA_COMPLEMENTO_CANON_VIERNES_27_NOV_2026.json").write_text(
        json.dumps(rep_f, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    logging.info(
        f"[COMPLEMENTO CANON ENVIADO] {len(jobs_comp)} comprobantes (1x) + "
        f"{len(jobs_mem)} memoriales ({hojas_mem} hojas) = {rep_f['hojas_totales_cola']} hojas totales en {impresora}"
    )
    return rep_f


def completar_tres_puntuales_canon(impresora: str = "Canon_G2000_series") -> dict:
    """
    Completa e imprime exactamente los 3 faltantes reportados a las 08:51 AM:
      1) SIREJ Web real con NUREJ visible para 10122780 (Sala Civil 03A+03B y Juzgado 14 Civil 03C) + sus memoriales 1 pag.
      2) Memorial de 1 pagina en 4 ejemplares para 10170328 (Fernanda Salazar — Juzgado 4o del Trabajo).
      3) Juego completo de Sarah Loayza (10169733) para JUZGADO 3o DEL TRABAJO (subida 06B + 1x Comprobante SIREJ Web + 4x Memorial 1 pag).
    """
    import re
    import subprocess
    from subir_7_paquetes_autorizados_sirej import (
        CARGOS_OUT,
        DRIVE_SYNC,
        ROJA_CARGOS,
        conectar_cdp_paciente,
        now_iso,
        sha256_bytes,
        sha256_file,
    )

    SRC_DIR = DIR_FIRMADOS / "REVISION_PREVIA_26_NOV_2026"
    p_03a = SRC_DIR / "03A_SALA_CIVIL__NUREJ_10122780__HOFFMANN_TOMO_1_MEMORIAL_FIRMADO_LAMINAS_Y_ESCRITURA_USD90000_QR.pdf"
    p_03b = SRC_DIR / "03B_SALA_CIVIL__NUREJ_10122780__HOFFMANN_TOMO_2_MEMORIALES_REPLICA_CARGOS_SIREJ_Y_PLANILLA_FS_340_442.pdf"
    p_03c = SRC_DIR / "03C_JUZGADO_14_CIVIL__NUREJ_10122780__HOFFMANN_MARTIRIO_ESPEJO_CONGELAMIENTO_BS205000_PRELACION_USD90000_QR_Y_PRUEBAS_A4.pdf"
    p_06b = SRC_DIR / "06B_JUZGADO_3_TRABAJO__NUREJ_10169733__SARAH_LOAYZA_MARTIRIO_ESPEJO_QUEJA_SALA_SOCIAL_18611679_VELO_ART195_Y_PRUEBAS_QR_A4.pdf"

    subidos = []
    conn = sqlite3.connect(DB_PATH)
    with sync_playwright() as pw:
        subprocess.run(["osascript", "-e", 'tell application "Google Chrome" to activate'], check=False)
        browser = conectar_cdp_paciente(pw, timeout_ms=25000)
        tabs = [pg for ctx in browser.contexts for pg in ctx.pages if "sirej.organojudicial.gob.bo/admin" in pg.url]
        if not tabs:
            raise RuntimeError("No hay pestana autenticada en SIREJ React")
        page = tabs[-1]
        page.bring_to_front()
        cdp = page.context.new_cdp_session(page)
        cdp.send("Page.enable")

        tareas_arch = [
            # 10122780 Sala Civil (reemplaza los comprobantes de Plataforma por comprobantes ARCHIVO con NUREJ 10122780 e ID 186xxxxx visibles)
            (
                "10122780__03A_SalaCivil_Hoffmann_Tomo1_Memorial_EP16_QR", "10122780", p_03a,
                "03A_SalaCivil_Hoffmann_Tomo1", "18168002", r"SALA\s+CIVIL", True,
            ),
            (
                "10122780__03B_SalaCivil_Hoffmann_Tomo2_Pruebas_fs340_442", "10122780", p_03b,
                "03B_SalaCivil_Hoffmann_Tomo2", "18168002", r"SALA\s+CIVIL", True,
            ),
            # 10122780 Juzgado 14 Civil
            (
                "10122780__03C_Juzgado14_Hoffmann_Espejo_Pruebas", "10122780", p_03c,
                "03C_Juzgado14_Hoffmann_Pruebas", "18010014", r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+14(?:\.|\b)", True,
            ),
            # 10169733 Sarah Loayza -> JUZGADO 3o DEL TRABAJO
            (
                "10169733__06B_Juzgado3Lab_Sarah_Martirio_Espejo_Pruebas", "10169733", p_06b,
                "06B_Juzgado3Lab_Sarah_Espejo_Pruebas", "18010003", r"TRAB\.\s*Y\s*SEG\.\s*SOCIAL\s+3(?:\.|\b)", True,
            ),
        ]

        for clave, nurej, pdf_p, etiq, fb_id, fb_kw, forzar in tareas_arch:
            if not pdf_p.is_file():
                logging.warning(f"[FALTA PDF] {pdf_p}")
                continue
            logging.info(f"=== SUBIENDO ARCHIVO {clave} ({pdf_p.name}) ===")
            c_num, c_path, c_bytes = subir_archivo_directo_unidad(
                page, cdp, nurej, pdf_p, etiq, fb_id=fb_id, fb_kw=fb_kw, forzar_unidad_regex=forzar
            )
            ahora = now_iso()
            cargo_label = f"{c_path.name} (SIREJ-WEB {c_num})" if c_num else c_path.name
            conn.execute(
                "INSERT OR REPLACE INTO envios_unicos (nurej, pdf_enviado, sha256_pdf, fecha_envio, cargo_pdf, sha256_cargo) VALUES (?, ?, ?, ?, ?, ?)",
                (clave, pdf_p.name, sha256_file(pdf_p), ahora, cargo_label, sha256_bytes(c_bytes)),
            )
            conn.commit()
            subidos.append({"clave": clave, "codigo_sirej": c_num, "cargo": c_path.name})
            logging.info(f"✓ OK {clave} -> SIREJ-WEB {c_num} ({c_path.name})")

    conn.close()

    # Reconstruir 08_PARA_IMPRIMIR_CON_COMPROBANTE y Carpeta Roja
    armar_memoriales_confirmacion_por_nurej_y_estrado()

    d_mem = DIR_IMPRIMIR_COMP / "01_MEMORIALES_CONFIRMACION_POR_NUREJ_Y_ESTRADO"
    d_com = DIR_IMPRIMIR_COMP / "02_COMPROBANTES_SIREJ_WEB_LIMPIOS_A4"

    base_opts = [
        "lp", "-d", impresora,
        "-o", "PageSize=A4",
        "-o", "CNIJGrayScale=1",
        "-o", "CNIJGrayScaleCheckBox=1",
        "-o", "CNIJRGB2GrayConvert=1",
    ]

    jobs_comp = []
    jobs_mem = []

    # 1) Comprobantes SIREJ Web de:
    #    - 10122780 (Sala Civil + Juzgado 14 Civil)
    #    - 10169733 SOLO JUZGADO_3_TRABAJO (ya tiene el de Sala Social 1a)
    for cp in sorted(d_com.glob("*.pdf")):
        es_10122780 = "__NUREJ_10122780__COMPROBANTE_" in cp.name
        es_sarah_j3 = "ENVIAR_A_JUZGADO_3_TRABAJO__NUREJ_10169733__COMPROBANTE_" in cp.name
        if es_10122780 or es_sarah_j3:
            r = subprocess.run(base_opts + ["-t", f"COMP_{cp.name[:60]}", str(cp)], capture_output=True, text=True, check=False)
            jobs_comp.append({"archivo": cp.name, "rc": r.returncode, "out": (r.stdout or r.stderr).strip()})

    # 2) Memoriales de 1 pagina en 4 ejemplares (-n 4 -o Collate=true -o page-set=odd):
    #    - 10170328 (Juzgado 4o del Trabajo — pedido expresamente)
    #    - 10169733 SOLO JUZGADO_3_TRABAJO (pedido "uno de sara para juzgado completo")
    #    - 10122780 (Sala Civil actualizado con los codigos SIREJ-WEB nuevos + Juzgado 14 Civil)
    for mp in sorted(d_mem.glob("*.pdf")):
        es_mem_10170328 = "__NUREJ_10170328__MEMORIAL_" in mp.name
        es_mem_sarah_j3 = "ENVIAR_A_JUZGADO_3_TRABAJO__NUREJ_10169733__MEMORIAL_" in mp.name
        es_mem_10122780 = "__NUREJ_10122780__MEMORIAL_" in mp.name
        if es_mem_10170328 or es_mem_sarah_j3 or es_mem_10122780:
            cmd = base_opts + ["-n", "4", "-o", "Collate=true", "-o", "page-set=odd", "-t", f"4x_IMPAR_{mp.name[:55]}", str(mp)]
            r = subprocess.run(cmd, capture_output=True, text=True, check=False)
            jobs_mem.append({"archivo": mp.name, "copias": 4, "rc": r.returncode, "out": (r.stdout or r.stderr).strip()})

    rep = {
        "subidos": subidos,
        "comprobantes_enviados": jobs_comp,
        "memoriales_4x_enviados": jobs_mem,
        "hojas_totales": len(jobs_comp) + len(jobs_mem) * 4,
    }
    (DIR_IMPRIMIR_COMP / "BITACORA_TRES_PUNTUALES_VIERNES_0852.json").write_text(
        json.dumps(rep, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    logging.info(f"[TRES PUNTUALES LISTOS] {len(jobs_comp)} comprobantes + {len(jobs_mem)} memoriales (4x) = {rep['hojas_totales']} hojas en {impresora}")
    return rep


def imprimir_lote_4x_real_ordenado_canon(impresora: str = "Canon_G2000_series") -> dict:
    """
    Soluciona de raiz el filtro CNIJ de Canon macOS (que ignora -n 4 en PDFs de 1 pagina)
    construyendo para cada tramite un PDF real de [Comprobante(s) + 4 copias reales de la pagina 1 del Memorial]
    y despachandolo de inmediato sin esperar Chrome CDP:
      PRIORIDAD 1 (sale primero en la impresora):
        1. NUREJ 10122780 (Hoffmann): Sala Civil (2 comprobantes rotulados NUREJ 10122780 + 4x memorial) y Juzgado 14 Civil (4x memorial sustantivo)
        2. NUREJ 10170328 (Fernanda Salazar — Juzgado 4 Laboral: 1x comprobante 18611738 + 4x memorial)
        3. NUREJ 10169733 (Sarah Loayza — JUZGADO 3 LABORAL COMPLETO: 1x comprobante respaldo 18168005/18611679 + 4x memorial sustantivo Juzgado 3)
        4. Unidad 18168005 (Sala Social 1a): Sarah 10169733 (1x + 4x) y Carla 10209417 (1x + 4x)
        5. C.N.S. completa: 10140091 Sala Social 1a (1x + 4x), 10140091 Juzgado 3 Laboral (1x + 4x) y 10156331 Juzgado 3 Laboral (1x + 4x)
      PRIORIDAD 2 (todos los demas con varios envios SIREJ / unidad 18168005 / pendientes de hoy, cada uno [Comprobante + 4x Memorial]):
        6. 10137920 Sala Civil 2a (1x + 4x)
        7. 10110331 Marcela Vargas: Sala Social 1a (1x + 4x) y Juzgado 4 Laboral (1x + 4x)
        8. 10209417 Carla Loayza: Juzgado 3 Laboral (1x + 4x)
        9. Resto 18168005 Sala Social 1a: 10170320 (1x + 4x), 10170325 (1x + 4x), 10170497 (1x + 4x)
        10. Resto hoy: 10170321 J3 Lab (1x + 4x), 10199786 J11 Civ (1x + 4x), 10171640 J8 Civ (1x + 4x), 1070782 J8 Civ (1x + 4x), 10191502-1 J7 Civ (1x + 4x), 10191502-2 J7 Civ (1x + 4x)
    """
    import io
    import subprocess
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas

    d_mem = DIR_IMPRIMIR_COMP / "01_MEMORIALES_CONFIRMACION_POR_NUREJ_Y_ESTRADO"
    d_com = DIR_IMPRIMIR_COMP / "02_COMPROBANTES_SIREJ_WEB_LIMPIOS_A4"
    d_4x  = DIR_IMPRIMIR_COMP / "04_COLA_CANON_PAQUETES_4_EJEMPLARES_REALES"
    d_4x.mkdir(parents=True, exist_ok=True)

    # A) Crear los 2 memoriales sustantivos de 1 pagina que no requieren esperar CDP:
    #    1) Sarah Loayza (10169733) -> JUZGADO 3o DEL TRABAJO
    mem_sarah_j3 = d_mem / "95__ENVIAR_A_JUZGADO_3_TRABAJO__NUREJ_10169733__MEMORIAL_SUSTANTIVO_1_PAGINA_A4.pdf"
    _render_memorial_sustantivo_1pag_lab_srl(
        "10169733 (SARAH IRMA LOAYZA ROJAS · JUZGADO 3° DEL TRABAJO)",
        "SEÑORA JUEZA DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL N° 3 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
        "SUMA: APERSONAMIENTO SOCIETARIO EXCLUSIVO DE «VASER LIPO CENTER S.R.L.» (QR: GX5X12Y891 Y F37moRvsfJC2; RESERVA VELO ART. 195 C.COM.), PONE EN CONOCIMIENTO FORMAL QUEJA PRESENTADA ANTE LA SALA SOCIAL Y ADMINISTRATIVA PRIMERA (UNIDAD 18168005 · CÓDIGO SIREJ-WEB 18611679), EXIGE EJECUCIÓN ESTRICTA DEL AUTO N° 20/2026 Y AUTO DE VISTA FIRME N° 131/2026 Y VINCULACIÓN DEL RPA N° 5571820JCSG.-",
        "Ponemos en conocimiento formal de Su Autoridad que en fecha <strong>26/11/2026 hrs. 21:08:54 (Unidad 18168005 · Código SIREJ-WEB 18611679)</strong> se radicó ante la <strong>Sala Social y Administrativa Primera</strong> reclamo y queja directa exigiendo la subida forzosa de alzada, el cumplimiento estricto del <strong>Auto N° 20/2026</strong> y la aplicación obligatoria del precedente rector <strong>Auto de Vista Firme N° 131/2026 (02/09/2026)</strong>, acreditando con validación óptica QR en tres segundos (Art. 78.I Ley N° 164) que la única persona jurídica empleadora es <strong>VASER LIPO CENTER S.R.L. (NIT/SEPREC 183728027, QR: GX5X12Y891; Lic. Marvin Gilmar Medrano Chamoso, Poder N° 224/2026 QR: F37moRvsfJC2)</strong>.",
        "Tener por apersonado al único Representante Legal de <strong>VASER LIPO CENTER S.R.L.</strong> respetando la separación patrimonial del socio cuotista (<strong>Art. 195 C.Com.</strong> y <strong>AV Firme N° 131/2026</strong>) y tener presente el reclamo ingresado en Sala Social Primera (<strong>Código SIREJ-WEB 18611679</strong>), elevando en el día antecedentes.",
        "Conminar a Secretaría a vincular de inmediato en <em>Lista de Partes</em> de SIREJ React la Matrícula <strong>RPA N° 5571820JCSG</strong>.",
        "Adjuntamos constancia oficial SIREJ Web de Sala Social Primera (Unidad 18168005 · Código 18611679) e invocamos validación QR estatal (GX5X12Y891 y F37moRvsfJC2).",
        mem_sarah_j3,
    )

    #    2) Hoffmann (10122780) -> JUZGADO 14o CIVIL (1 pagina limpia A4)
    mem_hoff_j14 = d_mem / "96__ENVIAR_A_JUZGADO_14_CIVIL__NUREJ_10122780__MEMORIAL_SUSTANTIVO_1_PAGINA_A4.pdf"
    info_h14 = {
        "modalidad": "CIV_PERSONAL",
        "nurej": "10122780 (JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 14)",
        "nurej_corto": "10122780",
        "estrado_slug": "JUZGADO_14_CIVIL",
        "destinatario": "SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 14 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
        "desc": "Apersonamiento, Puesta en Conocimiento de Ingreso en Alzada (Tomos I y II Plataforma SIREJ 26/11/2026), Tercería de Derecho Preferente ($us. 90.000 Asiento B-8, Escritura N° 16/2026 QR: D0YMRD5UAn07) y Congelamiento en Bs. 205.000",
    }
    _render_memorial_confirmacion_1pag_a4(
        info_h14,
        [
            {"fecha_envio": "2026-11-26 12:47:50", "cargo_pdf": "PLATAFORMA SIREJ SUCRE TOMO I (12:47:50)"},
            {"fecha_envio": "2026-11-26 12:48:14", "cargo_pdf": "PLATAFORMA SIREJ SUCRE TOMO II (12:48:14)"},
        ],
        mem_hoff_j14,
    )

    # B) Rotular claramente arriba los 2 comprobantes de Plataforma de 10122780 para que no se confundan con 10147359
    def _rotular_comprobante_10122780(src_pdf: Path, texto_rotulo: str, dst_pdf: Path):
        rd = PdfReader(str(src_pdf))
        buf = io.BytesIO()
        c = canvas.Canvas(buf, pagesize=A4)
        c.setFillColorRGB(0.92, 0.92, 0.92)
        c.setStrokeColorRGB(0, 0, 0)
        c.setLineWidth(1.2)
        c.rect(28, A4[1] - 46, A4[0] - 56, 28, fill=1, stroke=1)
        c.setFillColorRGB(0, 0, 0)
        c.setFont("Helvetica-Bold", 9.5)
        c.drawCentredString(A4[0] / 2.0, A4[1] - 35, texto_rotulo)
        c.save()
        buf.seek(0)
        ov = PdfReader(buf).pages[0]
        wr = PdfWriter()
        p_out = wr.add_page(rd.pages[0])
        p_out.merge_page(ov)
        with dst_pdf.open("wb") as f:
            wr.write(f)

    c_122780_1_raw = next(d_com.glob("03__ENVIAR_A_SALA_CIVIL_TDJ__NUREJ_10122780__COMPROBANTE_01*.pdf"))
    c_122780_2_raw = next(d_com.glob("03__ENVIAR_A_SALA_CIVIL_TDJ__NUREJ_10122780__COMPROBANTE_02*.pdf"))
    c_122780_1_rot = d_4x / "ROTULADO_COMPROBANTE_01_NUREJ_10122780_HOFFMANN_TOMO_1.pdf"
    c_122780_2_rot = d_4x / "ROTULADO_COMPROBANTE_02_NUREJ_10122780_HOFFMANN_TOMO_2.pdf"
    _rotular_comprobante_10122780(
        c_122780_1_raw,
        "COMPROBANTE OFICIAL PLATAFORMA SIREJ — NUREJ: 10122780 (HOFFMANN · SALA CIVIL TOMO I · 26/11/2026 12:47:50)",
        c_122780_1_rot,
    )
    _rotular_comprobante_10122780(
        c_122780_2_raw,
        "COMPROBANTE OFICIAL PLATAFORMA SIREJ — NUREJ: 10122780 (HOFFMANN · SALA CIVIL TOMO II · 26/11/2026 12:48:13)",
        c_122780_2_rot,
    )

    def _buscar_mem(patron: str) -> Path:
        ms = sorted(d_mem.glob(patron))
        if not ms:
            raise FileNotFoundError(f"No existe memorial para patron: {patron}")
        return ms[0]

    def _buscar_comps(patron: str) -> list[Path]:
        return sorted(d_com.glob(patron))

    # Lista ordenada por prioridad exacta para salir YA en Canon G2000 (Comprobante[s] arriba + 4 copias reales del Memorial abajo)
    cola_ordenada = [
        # --- BLOQUE 1 INMEDIATO: PEDIDOS EXPRESOS DE AHORA ---
        ("01_P1_10122780_SALA_CIVIL", [c_122780_1_rot, c_122780_2_rot], _buscar_mem("03__*NUREJ_10122780*")),
        ("02_P1_10122780_JUZGADO_14_CIVIL", [c_122780_1_rot], mem_hoff_j14),
        ("03_P1_10170328_JUZGADO_4_LABORAL", _buscar_comps("30__*NUREJ_10170328*"), _buscar_mem("30__*NUREJ_10170328*")),
        ("04_P1_10169733_SARAH_JUZGADO_3_COMPLETO", _buscar_comps("06__*NUREJ_10169733*"), mem_sarah_j3),
        ("05_P1_18168005_SARAH_10169733_SALA_SOCIAL", _buscar_comps("06__*NUREJ_10169733*"), _buscar_mem("06__*NUREJ_10169733*")),
        ("06_P1_18168005_CARLA_10209417_SALA_SOCIAL", _buscar_comps("10__*NUREJ_10209417*"), _buscar_mem("10__*NUREJ_10209417*")),
        ("07_P1_CNS_10140091_SALA_SOCIAL", _buscar_comps("05__*NUREJ_10140091*"), _buscar_mem("05__*NUREJ_10140091*")),
        ("08_P1_CNS_10140091_JUZGADO_3_LABORAL", _buscar_comps("25__*NUREJ_10140091*"), _buscar_mem("25__*NUREJ_10140091*")),
        ("09_P1_CNS_10156331_JUZGADO_3_LABORAL", _buscar_comps("26__*NUREJ_10156331*"), _buscar_mem("26__*NUREJ_10156331*")),
        # --- BLOQUE 2: RESTO DE CASOS CON VARIOS ENVIOS SIREJ / UNIDAD 18168005 / LOTE DE HOY (REIMPRESION 4X REAL) ---
        ("10_P2_MARCELA_10110331_SALA_SOCIAL", _buscar_comps("04__*NUREJ_10110331*"), _buscar_mem("04__*NUREJ_10110331*")),
        ("11_P2_MARCELA_10110331_JUZGADO_4_LABORAL", _buscar_comps("29__*NUREJ_10110331*"), _buscar_mem("29__*NUREJ_10110331*")),
        ("12_P2_CARLA_10209417_JUZGADO_3_LABORAL", _buscar_comps("28__*NUREJ_10209417*"), _buscar_mem("28__*NUREJ_10209417*")),
        ("13_P2_18168005_10170320_SALA_SOCIAL", _buscar_comps("07__*NUREJ_10170320*"), _buscar_mem("07__*NUREJ_10170320*")),
        ("14_P2_18168005_10170325_SALA_SOCIAL", _buscar_comps("08__*NUREJ_10170325*"), _buscar_mem("08__*NUREJ_10170325*")),
        ("15_P2_18168005_10170497_SALA_SOCIAL", _buscar_comps("09__*NUREJ_10170497*"), _buscar_mem("09__*NUREJ_10170497*")),
        ("16_P2_BISA_10137920_SALA_CIVIL_2", _buscar_comps("01__*NUREJ_10137920*"), _buscar_mem("01__*NUREJ_10137920*")),
        ("17_P2_10170321_YOVANA_JUZGADO_3_LABORAL", _buscar_comps("27__*NUREJ_10170321*"), _buscar_mem("27__*NUREJ_10170321*")),
        ("18_P2_10199786_JUZGADO_11_CIVIL", _buscar_comps("13__*NUREJ_10199786*"), _buscar_mem("13__*NUREJ_10199786*")),
        ("19_P2_10171640_POKONAS_JUZGADO_8_CIVIL", _buscar_comps("23__*NUREJ_10171640*"), _buscar_mem("23__*NUREJ_10171640*")),
        ("20_P2_1070782_CREDIOFF_JUZGADO_8_CIVIL", _buscar_comps("24__*NUREJ_1070782*"), _buscar_mem("24__*NUREJ_1070782*")),
        ("21_P2_10191502-1_VALENTINA_JUZGADO_7_CIVIL", _buscar_comps("21__*NUREJ_10191502-1*"), _buscar_mem("21__*NUREJ_10191502-1*")),
        ("22_P2_10191502-2_VALENTINA_JUZGADO_7_CIVIL", _buscar_comps("22__*NUREJ_10191502-2*"), _buscar_mem("22__*NUREJ_10191502-2*")),
    ]

    base_opts = [
        "lp", "-d", impresora,
        "-o", "PageSize=A4",
        "-o", "CNIJGrayScale=1",
        "-o", "CNIJGrayScaleCheckBox=1",
        "-o", "CNIJRGB2GrayConvert=1",
    ]

    jobs_enviados = []
    hojas_tot = 0
    for slug, lista_c, mem_p in cola_ordenada:
        wr = PdfWriter()
        for cp in lista_c:
            for pg_c in PdfReader(str(cp)).pages:
                wr.add_page(pg_c)
        mem_bytes = mem_p.read_bytes()
        # 4 PAGINAS FISICAS IDENTICAS DENTRO DEL PDF -> Canon G2000 imprime 4 ejemplares reales sin depender de -n 4
        for _ in range(4):
            wr.add_page(PdfReader(io.BytesIO(mem_bytes)).pages[0])

        out_pack = d_4x / f"{slug}__COMPROBANTE_MAS_4_EJEMPLARES_A4.pdf"
        with out_pack.open("wb") as fh:
            wr.write(fh)

        n_h = len(PdfReader(str(out_pack)).pages)
        hojas_tot += n_h
        r = subprocess.run(base_opts + ["-t", slug, str(out_pack)], capture_output=True, text=True, check=False)
        jobs_enviados.append({
            "paquete": out_pack.name,
            "hojas": n_h,
            "rc": r.returncode,
            "out": (r.stdout or r.stderr).strip(),
        })
        logging.info(f"[CANON 4X ENVIADO] {slug} -> {n_h} hojas ({(r.stdout or r.stderr).strip()})")

    rep_4x = {
        "impresora": impresora,
        "total_paquetes": len(jobs_enviados),
        "total_hojas_reales": hojas_tot,
        "trabajos": jobs_enviados,
    }
    (DIR_IMPRIMIR_COMP / "BITACORA_IMPRESION_4X_REAL_VIERNES_0857.json").write_text(
        json.dumps(rep_4x, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    return rep_4x


def imprimir_solo_comprobantes_sirej_4x_canon(impresora: str = "Canon_G2000_series") -> dict:
    """
    Imprime ESTRICTAMENTE 4 COPIAS FISICAS REALES DE CADA COMPROBANTE SIREJ (CERO MEMORIALES)
    para todos los casos con varios envios + unidad 18168005 + 10122780:
      1) Intenta conectar 12s a Chrome CDP para sacar tambien cargo ARCHIVO 186xxxxx de 10122780;
         si no conecta en 12s, usa sin bloqueo las 2 constancias rotuladas de 10122780.
      2) Construye PDFs de 4 paginas identicas (4 copias reales del comprobante SIREJ, sin ningun memorial)
         y los manda en orden a Canon_G2000_series.
    """
    import io
    import subprocess
    from subir_7_paquetes_autorizados_sirej import conectar_cdp_paciente

    d_com = DIR_IMPRIMIR_COMP / "02_COMPROBANTES_SIREJ_WEB_LIMPIOS_A4"
    d_4x  = DIR_IMPRIMIR_COMP / "04_COLA_CANON_PAQUETES_4_EJEMPLARES_REALES"
    d_sc  = DIR_IMPRIMIR_COMP / "05_SOLO_COMPROBANTES_SIREJ_4_COPIAS_REALES"
    d_sc.mkdir(parents=True, exist_ok=True)

    SRC_DIR = DIR_FIRMADOS / "REVISION_PREVIA_26_NOV_2026"
    comps_10122780: list[tuple[str, Path]] = []

    # Intento rapido (12s) de obtener cargo ARCHIVO con codigo 186xxxxx para 10122780 si el usuario pulsa Allow
    try:
        with sync_playwright() as pw:
            subprocess.run(["osascript", "-e", 'tell application "Google Chrome" to activate'], check=False)
            browser = conectar_cdp_paciente(pw, timeout_ms=12000)
            tabs = [pg for ctx in browser.contexts for pg in ctx.pages if "sirej.organojudicial.gob.bo/admin" in pg.url]
            if tabs:
                page = tabs[-1]
                page.bring_to_front()
                cdp = page.context.new_cdp_session(page)
                cdp.send("Page.enable")
                p_03a = SRC_DIR / "03A_SALA_CIVIL__NUREJ_10122780__HOFFMANN_TOMO_1_MEMORIAL_FIRMADO_LAMINAS_Y_ESCRITURA_USD90000_QR.pdf"
                p_03c = SRC_DIR / "03C_JUZGADO_14_CIVIL__NUREJ_10122780__HOFFMANN_MARTIRIO_ESPEJO_CONGELAMIENTO_BS205000_PRELACION_USD90000_QR_Y_PRUEBAS_A4.pdf"
                if p_03a.is_file():
                    _, c_p1, _ = subir_archivo_directo_unidad(
                        page, cdp, "10122780", p_03a, "03A_SalaCivil_Hoffmann", fb_id="18168002", fb_kw=r"SALA\s+CIVIL", forzar_unidad_regex=True
                    )
                    comps_10122780.append(("01A_SIREJ_10122780_HOFFMANN_SALA_CIVIL", c_p1))
                if p_03c.is_file():
                    _, c_p2, _ = subir_archivo_directo_unidad(
                        page, cdp, "10122780", p_03c, "03C_Juzgado14_Hoffmann", fb_id="18010014", fb_kw=r"^JUZGADO\s+P[UÚ]BLICO\s+CIVIL(?:\s+Y\s+COMERCIAL)?\s+14(?:\.|\b)", forzar_unidad_regex=True
                    )
                    comps_10122780.append(("01B_SIREJ_10122780_HOFFMANN_JUZGADO_14_CIVIL", c_p2))
    except Exception as e_cdp:
        logging.info(f"[10122780 SIN CDP EN 12s -> USANDO CONSTANCIAS ROTULADAS] {e_cdp}")

    if not comps_10122780:
        r1 = d_4x / "ROTULADO_COMPROBANTE_01_NUREJ_10122780_HOFFMANN_TOMO_1.pdf"
        r2 = d_4x / "ROTULADO_COMPROBANTE_02_NUREJ_10122780_HOFFMANN_TOMO_2.pdf"
        if r1.is_file():
            comps_10122780.append(("01A_SIREJ_10122780_HOFFMANN_TOMO_1", r1))
        if r2.is_file():
            comps_10122780.append(("01B_SIREJ_10122780_HOFFMANN_TOMO_2", r2))

    def _c(pat: str) -> Path:
        ms = sorted(d_com.glob(pat))
        if not ms:
            raise FileNotFoundError(f"No hallado comprobante: {pat}")
        return ms[0]

    lista_comprobantes: list[tuple[str, Path]] = list(comps_10122780) + [
        # C.N.S. (10140091 Sala + J3, y 10156331 J3)
        ("02A_SIREJ_CNS_10140091_SALA_SOCIAL_1", _c("05__*NUREJ_10140091*")),
        ("02B_SIREJ_CNS_10140091_JUZGADO_3_LAB", _c("25__*NUREJ_10140091*")),
        ("02C_SIREJ_CNS_10156331_JUZGADO_3_LAB", _c("26__*NUREJ_10156331*")),
        # Marcela Vargas (10110331 Sala + J4)
        ("03A_SIREJ_MARCELA_10110331_SALA_SOCIAL_1", _c("04__*NUREJ_10110331*")),
        ("03B_SIREJ_MARCELA_10110331_JUZGADO_4_LAB", _c("29__*NUREJ_10110331*")),
        # Carla Loayza (10209417 Sala 18168005 + J3)
        ("04A_SIREJ_CARLA_10209417_SALA_SOCIAL_18168005", _c("10__*NUREJ_10209417*")),
        ("04B_SIREJ_CARLA_10209417_JUZGADO_3_LAB", _c("28__*NUREJ_10209417*")),
        # Sala Social 18168005 restantes (Sarah 10169733, 10170320, 10170325, 10170497)
        ("05A_SIREJ_18168005_SARAH_10169733", _c("06__*NUREJ_10169733*")),
        ("05B_SIREJ_18168005_ELIZABETH_10170320", _c("07__*NUREJ_10170320*")),
        ("05C_SIREJ_18168005_BLANCA_10170325", _c("08__*NUREJ_10170325*")),
        ("05D_SIREJ_18168005_ALEJANDRA_10170497", _c("09__*NUREJ_10170497*")),
        # Banco BISA (10137920 Sala Civil 2 + Juzgado 14 Civil)
        ("06A_SIREJ_BISA_10137920_SALA_CIVIL_2", _c("01__*NUREJ_10137920*")),
        ("06B_SIREJ_BISA_10137920_JUZGADO_14_CIVIL", _c("16__*NUREJ_10137920*")),
        # Banco Ganadero (10147359 — los 4 comprobantes SIREJ en Sala Civil 2)
        ("07A_SIREJ_GANADERO_10147359_TOMO_1", _c("02__*COMPROBANTE_01*")),
        ("07B_SIREJ_GANADERO_10147359_TOMO_2", _c("02__*COMPROBANTE_02*")),
        ("07C_SIREJ_GANADERO_10147359_TOMO_3", _c("02__*COMPROBANTE_03*")),
        ("07D_SIREJ_GANADERO_10147359_LUCIA_VARGAS", _c("02__*COMPROBANTE_04*")),
        # Valentina Gonzalez (10191502, -1 y -2 en Juzgado 7 Civil)
        ("08A_SIREJ_VALENTINA_10191502_BASE", _c("20__*NUREJ_10191502__*")),
        ("08B_SIREJ_VALENTINA_10191502-1_CAUTELAR", _c("21__*NUREJ_10191502-1*")),
        ("08C_SIREJ_VALENTINA_10191502-2_PRINCIPAL", _c("22__*NUREJ_10191502-2*")),
    ]

    base_opts = [
        "lp", "-d", impresora,
        "-o", "PageSize=A4",
        "-o", "CNIJGrayScale=1",
        "-o", "CNIJGrayScaleCheckBox=1",
        "-o", "CNIJRGB2GrayConvert=1",
    ]

    jobs = []
    for slug, cp_src in lista_comprobantes:
        raw_bytes = cp_src.read_bytes()
        wr = PdfWriter()
        for _ in range(4):
            wr.add_page(PdfReader(io.BytesIO(raw_bytes)).pages[0])
        out_4c = d_sc / f"{slug}__4_COPIAS_SOLO_SIREJ_A4.pdf"
        with out_4c.open("wb") as fh:
            wr.write(fh)
        r = subprocess.run(base_opts + ["-t", slug, str(out_4c)], capture_output=True, text=True, check=False)
        jobs.append({"slug": slug, "archivo": out_4c.name, "hojas": 4, "rc": r.returncode, "out": (r.stdout or r.stderr).strip()})
        logging.info(f"[SOLO SIREJ 4X] {slug} -> 4 hojas ({(r.stdout or r.stderr).strip()})")

    rep_sc = {
        "impresora": impresora,
        "modo": "SOLO_COMPROBANTES_SIREJ_4_COPIAS_CERO_MEMORIALES",
        "total_comprobantes_distintos": len(jobs),
        "total_hojas_reales": len(jobs) * 4,
        "trabajos": jobs,
    }
    (DIR_IMPRIMIR_COMP / "BITACORA_SOLO_COMPROBANTES_SIREJ_4X_VIERNES_0941.json").write_text(
        json.dumps(rep_sc, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    return rep_sc


def subir_3_denuncias_j4_magistratura() -> list[dict]:
    """Sube las 3 Denuncias Disciplinarias Autónomas DEFINITIVAS CON FIRMA NÍTIDA Y PRUEBAS por Plataforma Sucre (18020001)."""
    import base64
    import re
    import shutil
    import subprocess
    from orquestador_sirej_total import cdp_pdf_oficio
    from subir_7_paquetes_autorizados_sirej import (
        CARGOS_OUT,
        DRIVE_SYNC,
        ROJA_CARGOS,
        conectar_cdp_paciente,
        now_iso,
        now_slug,
        rellenar_inputs_texto_visibles,
        sha256_bytes,
        sha256_file,
    )
    from subir_3_restantes_sirej import seleccionar_mui_robusto

    DIR_MAG_3 = BASE / "07_PAQUETES_MAGISTRATURA_SEPARADOS_30_21_27_NOV_2026"
    RED_ROOT = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
    SEND_PDF_DIR = RED_ROOT / "00_LISTOS_PARA_MANDAR_MARCELA_10110331_PDF_Y_WORD" / "01_PDF_FIRMADOS_CON_PRUEBAS_PARA_MANDAR"
    UNICA_CARPETA = RED_ROOT / "00_COMPROBANTES_MAGISTRATURA_Y_MEMORIAL_CON_BOLETAS_28_NOV"
    MANIFEST_OUT = DIR_MAG_3 / "CARGOS_3_DENUNCIAS_MAGISTRATURA_SUBIDAS.json"

    CARGOS_OUT.mkdir(parents=True, exist_ok=True)
    ROJA_CARGOS.mkdir(parents=True, exist_ok=True)
    DRIVE_SYNC.mkdir(parents=True, exist_ok=True)
    UNICA_CARPETA.mkdir(parents=True, exist_ok=True)

    lote = [
        (
            "MAGIS_FIRMADO_FINAL_28NOV_01__Secretaria_Carla_Ramirez_Art187_16",
            "MAGIS-J4-FINAL-01-SEC",
            SEND_PDF_DIR / "01_MANDAR_A_MAGISTRATURA__DENUNCIA_01_SECRETARIA_J4_CARLA_RAMIREZ_ART_187_16_FIRMADO_CON_PRUEBAS.pdf",
            "DEMANDA DISCIPLINARIA AUTONOMA FIRMADA CON 10 PRUEBAS CONTRA SECRETARIA JUZGADO 4 TRABAJO CARLA RAMIREZ ART 187 NUM 16 LEY 025 E INFORMALISMO",
            "01_MagisFinal_Secretaria_J4_Art187_16",
            "01_BOLETA_COMPROBANTE_MAGISTRATURA_01_SECRETARIA_J4_ART_187_16_A4.pdf",
        ),
        (
            "MAGIS_FIRMADO_FINAL_28NOV_02__Jueza_Olga_Valda_Destitucion_Art188_I_12",
            "MAGIS-J4-FINAL-02-DEST",
            SEND_PDF_DIR / "02_MANDAR_A_MAGISTRATURA__DENUNCIA_02_JUEZA_J4_OLGA_VALDA_DESTITUCION_ART_188_I_12_FIRMADO_CON_PRUEBAS.pdf",
            "DEMANDA DISCIPLINARIA AUTONOMA FIRMADA CON 7 PRUEBAS CONTRA JUEZA 4 TRABAJO DRA OLGA VALDA DESTITUCION ART 188 I 12 LEY 025 E INFORMALISMO",
            "02_MagisFinal_Jueza_J4_Destitucion_Art188_I_12",
            "02_BOLETA_COMPROBANTE_MAGISTRATURA_02_JUEZA_J4_DESTITUCION_ART_188_I_12_A4.pdf",
        ),
        (
            "MAGIS_FIRMADO_FINAL_28NOV_03__Jueza_Olga_Valda_Asimetria_Art187_14",
            "MAGIS-J4-FINAL-03-ASIM",
            SEND_PDF_DIR / "03_MANDAR_A_MAGISTRATURA__DENUNCIA_03_JUEZA_J4_OLGA_VALDA_ASIMETRIA_ART_187_14_FIRMADO_CON_PRUEBAS.pdf",
            "DEMANDA DISCIPLINARIA AUTONOMA FIRMADA CON 7 PRUEBAS CONTRA JUEZA 4 TRABAJO DRA OLGA VALDA ASIMETRIA DOS CUADERNOS ART 187 NUM 14 LEY 025",
            "03_MagisFinal_Jueza_J4_Asimetria_Art187_14",
            "03_BOLETA_COMPROBANTE_MAGISTRATURA_03_JUEZA_J4_ASIMETRIA_ART_187_14_A4.pdf",
        ),
    ]

    conn = sqlite3.connect(DB_PATH)
    resultados: list[dict] = []
    existentes_prev = json.loads(MANIFEST_OUT.read_text(encoding="utf-8")) if MANIFEST_OUT.is_file() else []
    por_clave = {x["clave"]: x for x in existentes_prev if "clave" in x}

    pendientes = []
    for item in lote:
        clave, ref_cod, pdf_p, desc, etiq, boleta_name = item
        if not pdf_p.is_file():
            raise FileNotFoundError(f"No existe paquete Magistratura firmado: {pdf_p}")
        ya = conn.execute("SELECT fecha_envio, cargo_pdf FROM envios_unicos WHERE nurej = ?", (clave,)).fetchone()
        if ya and clave in por_clave:
            logging.info(f"[YA ENVIADO PROTEGIDO] {clave} -> {ya[1]}")
            resultados.append(por_clave[clave])
        else:
            pendientes.append(item)

    if pendientes:
        with sync_playwright() as pw:
            subprocess.run(["osascript", "-e", 'tell application "Google Chrome" to activate'], check=False)
            browser = conectar_cdp_paciente(pw, timeout_ms=90000)
            tabs = [pg for ctx in browser.contexts for pg in ctx.pages if "sirej.organojudicial.gob.bo/admin" in pg.url]
            if not tabs:
                raise RuntimeError("No hay pestaña autenticada en https://sirej.organojudicial.gob.bo/admin")
            page = tabs[-1]
            page.bring_to_front()
            cdp = page.context.new_cdp_session(page)
            cdp.send("Page.enable")

            for idx, (clave, ref_cod, pdf_p, desc, etiq, boleta_name) in enumerate(pendientes, start=1):
                logging.info(f"\n>>> [{idx}/{len(pendientes)}] SUBIENDO DENUNCIA MAGISTRATURA FIRMADA: {pdf_p.name} ({pdf_p.stat().st_size/1024/1024:.2f} MB)")
                page.locator("#full-width-tab-5").first.click(force=True)
                time.sleep(1.5)

                page.evaluate("""() => {
                    const p = document.getElementById('full-width-tabpanel-5');
                    const chk = p?.querySelector("input[type='checkbox']");
                    if (chk && !chk.checked) chk.click();
                }""")
                time.sleep(0.8)

                ok_dist = seleccionar_mui_robusto(page, "#full-width-tabpanel-5 #comboDistrito", "ojsirejch.oj.gob.bo")
                logging.info(f"    • Distrito Chuquisaca: ok={ok_dist}")
                time.sleep(1.3)

                ok_plat = seleccionar_mui_robusto(page, "#full-width-tabpanel-5 #combotd", "18020001")
                logging.info(f"    • Destino Plataforma Sucre (18020001): ok={ok_plat}")
                time.sleep(0.7)

                rellenar_inputs_texto_visibles(page, "full-width-tabpanel-5", desc, "drtvceo@gmail.com")
                email_inp = page.locator("#full-width-tabpanel-5 #email")
                if email_inp.count() > 0:
                    email_inp.first.fill("drtvceo@gmail.com")
                    page.evaluate("""() => {
                        const el = document.querySelector('#full-width-tabpanel-5 #email');
                        if (el) {
                            el.dispatchEvent(new Event('input', { bubbles: true }));
                            el.dispatchEvent(new Event('change', { bubbles: true }));
                        }
                    }""")
                time.sleep(0.5)

                fc = page.locator("#full-width-tabpanel-5 #filechooser")
                fc.first.set_input_files(str(pdf_p))
                time.sleep(1.4)

                bt1 = page.locator("#full-width-tabpanel-5 #bt1")
                bt1.first.scroll_into_view_if_needed()
                if bt1.first.is_disabled():
                    diag = page.evaluate("""() => document.getElementById('full-width-tabpanel-5')?.innerText || ''""")
                    raise RuntimeError(f"#bt1 deshabilitado en PLATAFORMA ({clave}): {diag[:600]}")

                prev_rows = page.locator("#full-width-tabpanel-5 table tbody tr").count()
                post_responses = []
                ticket_b64_full = ""

                def cap_post(resp):
                    nonlocal ticket_b64_full
                    if resp.request.method in ("POST", "PUT") and ("sirej" in resp.url.lower() or "oj.gob.bo" in resp.url.lower()):
                        try:
                            raw_txt = resp.text()
                        except Exception:
                            raw_txt = ""
                        if "tiketpost" in resp.url.lower() and raw_txt.strip().strip('"').startswith("JVBER"):
                            ticket_b64_full = raw_txt.strip().strip('"')
                        try:
                            body = json.loads(raw_txt) if raw_txt else "<empty>"
                            if isinstance(body, str) and len(body) > 300:
                                body = body[:300]
                        except Exception:
                            body = raw_txt[:300] if raw_txt else "<non-json>"
                        post_responses.append({"url": resp.url, "status": resp.status, "body": body})

                page.on("response", cap_post)
                try:
                    bt1.first.click()
                    t0 = time.time()
                    while (time.time() - t0) < 75.0:
                        al_ok = page.evaluate("""() => {
                            const p = document.getElementById('full-width-tabpanel-5');
                            if (!p) return false;
                            const t = p.innerText.toLowerCase();
                            return t.includes('enviado') || t.includes('anexado') || t.includes('registrado') || t.includes('correctamente');
                        }""")
                        cur_rows = page.locator("#full-width-tabpanel-5 table tbody tr").count()
                        if ticket_b64_full or al_ok or cur_rows > prev_rows or len(post_responses) >= 2:
                            time.sleep(2.5)
                            break
                        time.sleep(0.7)
                finally:
                    page.remove_listener("response", cap_post)

                # Capturar con el banner verde visible y refrescar
                page.mouse.move(5, 5)
                time.sleep(0.8)

                panel_txt = page.evaluate("""() => document.getElementById('full-width-tabpanel-5')?.innerText || ''""")
                first_row_txt = page.evaluate("""() => {
                    const tr = document.querySelector('#full-width-tabpanel-5 table tbody tr');
                    return tr ? tr.innerText.trim() : '';
                }""")

                cod_cargo = ""
                for pr in post_responses:
                    b_str = json.dumps(pr["body"], ensure_ascii=False)
                    m = re.search(r"\b(18[56]\d{5})\b", b_str)
                    if m:
                        cod_cargo = m.group(1)
                        break
                if not cod_cargo:
                    m2 = re.search(r"\b(18[56]\d{5})\b", first_row_txt + "\n" + panel_txt)
                    if m2:
                        cod_cargo = m2.group(1)

                ts = now_slug()
                suf = f"_{cod_cargo}" if cod_cargo else ""
                raw_pdf = CARGOS_OUT / f"CARGO_PLATAFORMA_{ref_cod}_{etiq}{suf}_{ts}.pdf"
                raw_png = CARGOS_OUT / f"CARGO_PLATAFORMA_{ref_cod}_{etiq}{suf}_{ts}.png"
                a4_pdf = CARGOS_OUT / f"CARGO_PLATAFORMA_{ref_cod}_{etiq}{suf}_{ts}_A4.pdf"
                ticket_pdf_str = ""

                raw_bytes = cdp_pdf_oficio(cdp)
                raw_pdf.write_bytes(raw_bytes)
                page.screenshot(path=str(raw_png), full_page=True)
                a4_bytes = pdf_primera_pagina_a4_gris_limpio(raw_bytes, a4_pdf)

                if ticket_b64_full:
                    try:
                        tb = base64.b64decode(ticket_b64_full)
                        tp = CARGOS_OUT / f"TICKET_WS_PLATAFORMA_{ref_cod}_{ts}.pdf"
                        tp.write_bytes(tb)
                        ticket_pdf_str = str(tp)
                        (UNICA_CARPETA / f"0{idx}_TICKET_SERVIDOR_MAGISTRATURA_0{idx}.pdf").write_bytes(tb)
                    except Exception:
                        pass

                for dst in (ROJA_CARGOS, DRIVE_SYNC):
                    dst.mkdir(parents=True, exist_ok=True)
                    (dst / a4_pdf.name).write_bytes(a4_bytes)

                boleta_unica = UNICA_CARPETA / boleta_name
                boleta_unica.write_bytes(a4_bytes)
                (RED_ROOT / boleta_name).write_bytes(a4_bytes)

                # Refrescar después de capturar el comprobante limpio
                bt2 = page.locator("#full-width-tabpanel-5 #bt2")
                if bt2.count() > 0 and not bt2.first.is_disabled():
                    bt2.first.click()
                    time.sleep(1.8)

                ahora = now_iso()
                conn.execute(
                    "INSERT OR REPLACE INTO envios_unicos (nurej, pdf_enviado, sha256_pdf, fecha_envio, cargo_pdf, sha256_cargo) VALUES (?, ?, ?, ?, ?, ?)",
                    (clave, pdf_p.name, sha256_file(pdf_p), ahora, a4_pdf.name, sha256_bytes(a4_bytes)),
                )
                conn.commit()

                item_res = {
                    "clave": clave,
                    "ref_cod": ref_cod,
                    "fecha_hora_bo": ahora,
                    "codigo_cargo_sirej": cod_cargo,
                    "primera_fila_tabla": first_row_txt,
                    "pdf_enviado": str(pdf_p),
                    "peso_mb": round(pdf_p.stat().st_size / (1024 * 1024), 2),
                    "cargo_raw_pdf": str(raw_pdf),
                    "cargo_png": str(raw_png),
                    "cargo_a4_pdf": str(a4_pdf),
                    "cargo_unica_carpeta": str(boleta_unica),
                    "ticket_ws_pdf": ticket_pdf_str,
                    "xhr_responses": post_responses,
                    "extracto_tabla": panel_txt[:1500],
                }
                resultados.append(item_res)
                MANIFEST_OUT.write_text(json.dumps(resultados, indent=2, ensure_ascii=False), encoding="utf-8")
                logging.info(f"    ✓ DENUNCIA FIRMADA SUBIDA OK -> {boleta_unica.name}")
                time.sleep(4.5)

    MANIFEST_OUT.write_text(json.dumps(resultados, indent=2, ensure_ascii=False), encoding="utf-8")
    conn.close()
    print(json.dumps(resultados, indent=2, ensure_ascii=False))
    return resultados


def subir_2_incidentes_dos_cuadernos_10110331() -> list[dict]:
    """Sube en NUREJ 10110331 los 2 Incidentes Gemelos por los Dos Cuadernos: (1) Sala Social 1ª (18168005) y (2) Juzgado 4° Laboral (18010004)."""
    import base64
    import re
    import subprocess
    from orquestador_sirej_total import cdp_pdf_oficio
    from subir_7_paquetes_autorizados_sirej import (
        CARGOS_OUT,
        DRIVE_SYNC,
        ROJA_CARGOS,
        cargar_expediente_en_tab0,
        conectar_cdp_paciente,
        now_iso,
        now_slug,
        rellenar_inputs_texto_visibles,
        sha256_bytes,
        sha256_file,
    )

    INC_DIR = DIR_FIRMADOS / "INCIDENTES_DOS_CUADERNOS_10110331_28_NOV_2026"
    RED_ROOT = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
    MANIFEST_OUT = INC_DIR / "CARGOS_2_INCIDENTES_10110331_SUBIDOS.json"

    plan_inc = [
        (
            "SALA_SEC",
            "10110331__PrimerIncidente_DosCuadernos_SalaSocial1ra_28Nov2026",
            INC_DIR / "ENVIAR_A_LA_SALA_SOCIAL_PRIMERA_CHUQUISACA__NUREJ_10110331__PRIMER_INCIDENTE_DOS_CUADERNOS_UNILATERALIDAD_ASIMETRIA_SIREJ_INFORMALISMO_Y_3_DENUNCIAS_MAGISTRATURA_FIRMADO_A4.pdf",
            "18168005",
            r"SALA\s+SOCIAL.*1",
            "PRIMER INCIDENTE NULIDAD Y SANEAMIENTO POR DOS CUADERNOS ASIMETRIA 0 BYTES INFORMALISMO Y 3 DENUNCIAS MAGISTRATURA LEY 025",
            "PrimerIncidente_SalaSocial1_DosCuadernos",
            "COMPROBANTE_SIREJ_SALA_SOCIAL_1RA__NUREJ_10110331__PRIMER_INCIDENTE_DOS_CUADERNOS_A4.pdf",
        ),
        (
            "JUZG_ORI",
            "10110331__PrimerIncidente_DosCuadernos_Juzgado4Trabajo_28Nov2026",
            INC_DIR / "ENVIAR_AL_JUZGADO_4_TRABAJO_SUCRE__NUREJ_10110331__PRIMER_INCIDENTE_DOS_CUADERNOS_UNILATERALIDAD_ASIMETRIA_SIREJ_INFORMALISMO_Y_3_DENUNCIAS_MAGISTRATURA_FIRMADO_A4.pdf",
            "18010004",
            r"TRAB\.\s*Y\s*SEG\.\s*SOCIAL\s+4(?:\.|\b)",
            "PRIMER INCIDENTE AUTONOMO NULIDAD Y SANEAMIENTO DOS CUADERNOS 0 BYTES SIN FIRMA ACTORA INFORMALISMO Y 3 DENUNCIAS MAGISTRATURA LEY 025",
            "PrimerIncidente_Juzgado4Lab_DosCuadernos",
            "COMPROBANTE_SIREJ_JUZGADO_4_TRABAJO__NUREJ_10110331__PRIMER_INCIDENTE_DOS_CUADERNOS_A4.pdf",
        ),
    ]

    conn = sqlite3.connect(DB_PATH)
    resultados: list[dict] = []
    prev_list = json.loads(MANIFEST_OUT.read_text(encoding="utf-8")) if MANIFEST_OUT.is_file() else []
    por_clave = {x["clave"]: x for x in prev_list if "clave" in x}

    pendientes = []
    for item in plan_inc:
        modo, clave, pdf_p, fb_id, fb_kw, desc, etiq, roja_name = item
        if not pdf_p.is_file():
            raise FileNotFoundError(f"No existe memorial gemelo: {pdf_p}")
        ya = conn.execute("SELECT fecha_envio, cargo_pdf FROM envios_unicos WHERE nurej = ?", (clave,)).fetchone()
        if ya and clave in por_clave:
            logging.info(f"[YA ENVIADO PROTEGIDO] {clave} -> {ya[1]}")
            resultados.append(por_clave[clave])
        else:
            pendientes.append(item)

    if pendientes:
        with sync_playwright() as pw:
            subprocess.run(["osascript", "-e", 'tell application "Google Chrome" to activate'], check=False)
            browser = conectar_cdp_paciente(pw, timeout_ms=90000)
            tabs = [pg for ctx in browser.contexts for pg in ctx.pages if "sirej.organojudicial.gob.bo/admin" in pg.url]
            if not tabs:
                raise RuntimeError("No hay pestaña autenticada en https://sirej.organojudicial.gob.bo/admin")
            page = tabs[-1]
            page.bring_to_front()
            cdp = page.context.new_cdp_session(page)
            cdp.send("Page.enable")

            for idx, (modo, clave, pdf_p, fb_id, fb_kw, desc, etiq, roja_name) in enumerate(pendientes, start=1):
                logging.info(f"\n>>> [{idx}/{len(pendientes)}] SUBIENDO INCIDENTE NUREJ 10110331 ({modo}): {pdf_p.name} ({pdf_p.stat().st_size/1024/1024:.2f} MB)")
                cod_cargo = ""
                ticket_pdf_path = ""
                raw_pdf: Path | None = None
                a4_pdf: Path | None = None
                a4_bytes: bytes = b""
                post_responses = []

                try:
                    cargar_expediente_en_tab0(page, "10110331")
                    page.locator("#full-width-tab-2").first.click(force=True)
                    time.sleep(1.5)

                    chk = page.locator("#full-width-tabpanel-2 input[type='checkbox']")
                    if chk.count() > 0:
                        chk.first.scroll_into_view_if_needed()
                        time.sleep(0.2)
                        if modo == "SALA_SEC" and not chk.first.is_checked():
                            chk.first.click(force=True)
                            time.sleep(0.8)
                        elif modo == "JUZG_ORI" and chk.first.is_checked():
                            chk.first.click(force=True)
                            time.sleep(0.8)

                    if modo == "SALA_SEC":
                        # Seleccionar SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1. (18168005 o por texto)
                        combo_sec = page.locator("#full-width-tabpanel-2 #comboLugarSecundario")
                        combo_sec.first.scroll_into_view_if_needed()
                        combo_sec.first.dispatch_event("mousedown")
                        time.sleep(0.6)
                        ok_sec = page.evaluate("""() => {
                            const items = Array.from(document.querySelectorAll("ul[role='listbox'] li"));
                            let target = items.find(li => (li.getAttribute('data-value') || '') === '18168005')
                                      || items.find(li => /SALA\\s+SOCIAL.*1/i.test(li.innerText || ''))
                                      || items[0];
                            if (target) { target.click(); return (target.innerText || '').trim(); }
                            return '';
                        }""")
                        logging.info(f"    • Lugar Secundario seleccionado: '{ok_sec}'")
                        time.sleep(0.6)

                    # Seleccionar Tipo Documento Externo (preferir INCIDENTE o MEMORIAL; fallback '1')
                    combo_td = page.locator("#full-width-tabpanel-2 #combotd")
                    combo_td.first.scroll_into_view_if_needed()
                    combo_td.first.dispatch_event("mousedown")
                    time.sleep(0.6)
                    sel_td = page.evaluate("""() => {
                        const items = Array.from(document.querySelectorAll("ul[role='listbox'] li"));
                        let target = items.find(li => /INCIDENTE/i.test(li.innerText || ''))
                                  || items.find(li => /MEMORIAL/i.test(li.innerText || ''))
                                  || items.find(li => (li.getAttribute('data-value') || '') === '1')
                                  || items[0];
                        if (target) { target.click(); return (target.innerText || '').trim(); }
                        return '';
                    }""")
                    logging.info(f"    • Tipo Documento seleccionado: '{sel_td}'")
                    time.sleep(0.6)

                    rellenar_inputs_texto_visibles(page, "full-width-tabpanel-2", desc, "drtvceo@gmail.com")
                    fc = page.locator("#full-width-tabpanel-2 #filechooser")
                    fc.first.set_input_files(str(pdf_p))
                    time.sleep(1.4)

                    bt1 = page.locator("#full-width-tabpanel-2 #bt1")
                    bt1.first.scroll_into_view_if_needed()
                    if bt1.first.is_disabled():
                        raise RuntimeError(f"#bt1 deshabilitado en DOCUMENTOS EXTERNOS ({modo})")

                    prev_rows = page.locator("#full-width-tabpanel-2 table tbody tr").count()

                    def cap_post(resp):
                        if resp.request.method in ("POST", "PUT") and ("sirej" in resp.url.lower() or "oj.gob.bo" in resp.url.lower()):
                            try:
                                body = resp.json()
                            except Exception:
                                try:
                                    body = resp.text()[:500]
                                except Exception:
                                    body = "<non-json>"
                            post_responses.append({"url": resp.url, "status": resp.status, "body": body})

                    page.on("response", cap_post)
                    try:
                        bt1.first.click()
                        t0 = time.time()
                        while (time.time() - t0) < 60.0:
                            al_ok = page.evaluate("""() => {
                                const p = document.getElementById('full-width-tabpanel-2');
                                return p && p.innerText.includes('fue anexado al expediente');
                            }""")
                            cur_rows = page.locator("#full-width-tabpanel-2 table tbody tr").count()
                            has_ac = any("/ac/" in r["url"] and r["status"] == 200 for r in post_responses)
                            if has_ac or al_ok or cur_rows > prev_rows:
                                time.sleep(2.5)
                                break
                            time.sleep(0.7)
                    finally:
                        page.remove_listener("response", cap_post)

                    bt2 = page.locator("#full-width-tabpanel-2 #bt2")
                    if bt2.count() > 0 and not bt2.first.is_disabled():
                        bt2.first.click()
                        time.sleep(2.5)

                    page.locator("#full-width-tab-2").first.click(force=True)
                    time.sleep(1.0)
                    page.mouse.move(5, 5)

                    panel_txt = page.evaluate("""() => document.getElementById('full-width-tabpanel-2')?.innerText || ''""")
                    first_row = page.evaluate("""() => {
                        const tr = document.querySelector('#full-width-tabpanel-2 table tbody tr');
                        return tr ? tr.innerText.trim() : '';
                    }""")

                    for pr in post_responses:
                        if "/ac/" in pr["url"] and pr["status"] == 200 and str(pr["body"]).strip().isdigit() and int(str(pr["body"]).strip()) > 0:
                            cod_cargo = str(pr["body"]).strip()
                        if "tiketpost" in pr["url"] and pr["status"] == 200 and isinstance(pr["body"], str) and pr["body"].startswith("JVBER"):
                            try:
                                tb = base64.b64decode(pr["body"])
                                tp = CARGOS_OUT / f"TICKET_OFICIAL_10110331_{etiq}_{cod_cargo or now_slug()}.pdf"
                                tp.write_bytes(tb)
                                ticket_pdf_path = str(tp)
                            except Exception:
                                pass

                    if not cod_cargo:
                        m = re.search(r"\b(18[56]\d{5})\b", first_row + "\n" + panel_txt)
                        if m:
                            cod_cargo = m.group(1)

                    ts = now_slug()
                    suf = f"_{cod_cargo}" if cod_cargo else ""
                    raw_pdf = CARGOS_OUT / f"CARGO_SIREJ_10110331_{etiq}{suf}_{ts}.pdf"
                    raw_png = CARGOS_OUT / f"CARGO_SIREJ_10110331_{etiq}{suf}_{ts}.png"
                    a4_pdf = CARGOS_OUT / f"CARGO_SIREJ_10110331_{etiq}{suf}_{ts}_A4.pdf"

                    raw_bytes = cdp_pdf_oficio(cdp)
                    raw_pdf.write_bytes(raw_bytes)
                    page.screenshot(path=str(raw_png), full_page=True)
                    a4_bytes = pdf_primera_pagina_a4_gris_limpio(raw_bytes, a4_pdf)
                except Exception as e_doc:
                    logging.warning(f"    [FALLBACK ARCHIVO en {clave}] {e_doc}")
                    cod_cargo, a4_pdf, a4_bytes = subir_archivo_directo_unidad(
                        page, cdp, "10110331", pdf_p, etiq, fb_id=fb_id, fb_kw=fb_kw, forzar_unidad_regex=True
                    )
                    raw_pdf = a4_pdf

                assert a4_pdf is not None and len(a4_bytes) > 0
                for dst in (ROJA_CARGOS, DRIVE_SYNC):
                    dst.mkdir(parents=True, exist_ok=True)
                    (dst / a4_pdf.name).write_bytes(a4_bytes)
                roja_directa = RED_ROOT / roja_name
                roja_directa.write_bytes(a4_bytes)

                ahora = now_iso()
                conn.execute(
                    "INSERT OR REPLACE INTO envios_unicos (nurej, pdf_enviado, sha256_pdf, fecha_envio, cargo_pdf, sha256_cargo) VALUES (?, ?, ?, ?, ?, ?)",
                    (clave, pdf_p.name, sha256_file(pdf_p), ahora, a4_pdf.name, sha256_bytes(a4_bytes)),
                )
                conn.execute(
                    "UPDATE procesos SET cargo_archivo=?, cargo_enviado=?, ultima_revision=? WHERE nurej='10110331'",
                    (a4_pdf.name, a4_pdf.name, ahora),
                )
                conn.commit()

                item_res = {
                    "clave": clave,
                    "modo": modo,
                    "fecha_hora_bo": ahora,
                    "codigo_cargo_sirej": cod_cargo,
                    "pdf_enviado": str(pdf_p),
                    "peso_mb": round(pdf_p.stat().st_size / (1024 * 1024), 2),
                    "cargo_raw_pdf": str(raw_pdf),
                    "cargo_a4_pdf": str(a4_pdf),
                    "cargo_roja_pdf": str(roja_directa),
                    "ticket_pdf": ticket_pdf_path,
                }
                resultados.append(item_res)
                MANIFEST_OUT.write_text(json.dumps(resultados, indent=2, ensure_ascii=False), encoding="utf-8")
                logging.info(f"    ✓ INCIDENTE SUBIDO OK -> codigo={cod_cargo or 'REGISTRADO'} | {a4_pdf.name}")
                time.sleep(4.5)

    MANIFEST_OUT.write_text(json.dumps(resultados, indent=2, ensure_ascii=False), encoding="utf-8")
    conn.close()
    print(json.dumps(resultados, indent=2, ensure_ascii=False))
    return resultados


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--preparar-firmas", action="store_true", help="Limpia cuadricula de firmas en 00_FIRMAS_GRAFICAS")
    ap.add_argument("--generar-escaneados", action="store_true", help="Crea y aplana PDFs 200 DPI en 02_FIRMADOS_LISTOS")
    ap.add_argument("--apersonar-bloqueados", action="store_true", help="Sube por Plataforma y separa los bloqueados por API")
    ap.add_argument("--subir-cierre-hoy", action="store_true", help="Sube todos los paquetes con pruebas pendientes de la noche")
    ap.add_argument("--armar-impresion-comprobantes", action="store_true", help="Arma 08_PARA_IMPRIMIR_CON_COMPROBANTE (1 memorial por NUREJ y Estrado)")
    ap.add_argument("--imprimir-canon", action="store_true", help="Envia comprobantes (1x) y memoriales impares (4x) a Canon_G2000_series")
    ap.add_argument("--completar-faltantes-viernes", action="store_true", help="Completa Marcela Vargas + CNS 091 e imprime solo lo faltante en Canon")
    ap.add_argument("--completar-tres-puntuales", action="store_true", help="Sube e imprime 10122780, memorial 10170328 y Sarah 10169733 Juzgado 3")
    ap.add_argument("--imprimir-4x-real", action="store_true", help="Imprime de inmediato en Canon paquetes [Comprobante + 4 copias reales en PDF]")
    ap.add_argument("--solo-comprobantes-4x", action="store_true", help="Imprime SOLO 4 copias reales de cada comprobante SIREJ (cero memoriales)")
    ap.add_argument("--subir-3-denuncias-j4-magis", action="store_true", help="Sube las 3 denuncias disciplinarias autónomas contra Juzgado 4 Laboral por Plataforma Sucre")
    ap.add_argument("--subir-2-incidentes-10110331", action="store_true", help="Sube en NUREJ 10110331 los 2 Incidentes Gemelos (Sala Social 1ª y Juzgado 4 Laboral)")
    ap.add_argument("--todo", action="store_true", help="Ejecuta el flujo completo de principio a fin")
    args = ap.parse_args()

    if args.preparar_firmas or args.todo:
        preparar_todas_las_firmas()
    if args.generar_escaneados or args.todo:
        generar_lote_escaneado_bloqueados()
    if args.apersonar_bloqueados or args.todo:
        apersonar_procesos_bloqueados()
    if args.subir_cierre_hoy:
        ejecutar_subida_cierre_total_sirej()
    if args.armar_impresion_comprobantes or args.todo:
        armar_memoriales_confirmacion_por_nurej_y_estrado()
    if args.imprimir_canon:
        imprimir_en_canon_impares_y_comprobantes("Canon_G2000_series")
    if args.completar_faltantes_viernes:
        completar_faltantes_viernes_canon("Canon_G2000_series")
    if args.completar_tres_puntuales:
        completar_tres_puntuales_canon("Canon_G2000_series")
    if args.imprimir_4x_real:
        imprimir_lote_4x_real_ordenado_canon("Canon_G2000_series")
    if args.solo_comprobantes_4x:
        imprimir_solo_comprobantes_sirej_4x_canon("Canon_G2000_series")
    if args.subir_3_denuncias_j4_magis:
        subir_3_denuncias_j4_magistratura()
    if args.subir_2_incidentes_10110331:
        subir_2_incidentes_dos_cuadernos_10110331()
