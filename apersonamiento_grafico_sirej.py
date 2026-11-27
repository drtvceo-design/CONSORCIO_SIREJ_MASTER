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


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--preparar-firmas", action="store_true", help="Limpia cuadricula de firmas en 00_FIRMAS_GRAFICAS")
    ap.add_argument("--generar-escaneados", action="store_true", help="Crea y aplana PDFs 200 DPI en 02_FIRMADOS_LISTOS")
    ap.add_argument("--apersonar-bloqueados", action="store_true", help="Sube por Plataforma y separa los bloqueados por API")
    ap.add_argument("--todo", action="store_true", help="Ejecuta el flujo completo de principio a fin")
    args = ap.parse_args()

    if args.preparar_firmas or args.todo:
        preparar_todas_las_firmas()
    if args.generar_escaneados or args.todo:
        generar_lote_escaneado_bloqueados()
    if args.apersonar_bloqueados or args.todo:
        apersonar_procesos_bloqueados()
