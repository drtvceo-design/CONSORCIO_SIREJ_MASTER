#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
MOTOR EXCLUSIVO CONSEJO DE LA MAGISTRATURA (LEY 025 + ACUERDO 020/2018 + CARPETA ROJA A4)
=========================================================================================
- Mantiene en tabla SQLite `magistratura_expedientes` UNICAMENTE los 4 frentes disciplinarios
  activos contra la Jueza 3° del Trabajo (CNS, CARLA, PEDRO y SARAH).
- Audita cualquier borrador bloqueando terminos penales, petitorios civiles y numerales
  declarados inconstitucionales por el TCP (SCP 0060/2015, 0024/2019, 1840/2013, 0083/2017).
- Genera memoriales limpios (Cero Cite) en:
  1) PDF Hoja Oficio Boliviano en `01_POR_FIRMAR/` y `09_MAGISTRATURA_SALIDAS_025/`;
  2) DOCX editable Hoja Oficio en `09_MAGISTRATURA_SALIDAS_025/`;
  3) Espejo automatico en Google Drive (`Colab Notebooks/00_SALIDAS_MAGISTRATURA_025`);
  4) PDF Forense A4 B/N (5,0 cm margen superior libre en Pag. 1; 4,6 cm en Pags. 2+; 3,0 cm
     laterales e inferior con numeracion centrada; cuerpo 12,5 pt) en la Carpeta Roja del
     Escritorio (`/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS`).
"""

import argparse
import re
import shutil
import sqlite3
import sys
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (
    BaseDocTemplate,
    Frame,
    HRFlowable,
    KeepTogether,
    PageTemplate,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
)

ZONA_BO = ZoneInfo("America/La_Paz")
BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
DB_PATH = BASE / "cerebro_sirej.db"
DIR_POR_FIRMAR = BASE / "01_POR_FIRMAR"
DIR_SALIDAS_025 = BASE / "09_MAGISTRATURA_SALIDAS_025"
DIR_CARPETA_ROJA = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
OFICIO_BO = (612.0, 936.0)

# Reglas duras del Validador Forense Disciplinario
PALABRAS_PENALES_PROHIBIDAS = [
    r"\bprevaricato\b",
    r"\bfalsedad\s+ideol[oó]gica\b",
    r"\bfalsedad\s+material\b",
    r"\bmanipulaci[oó]n\s+inform[aá]tica\b",
    r"\bconsorcio\s+de\s+jueces\b",
    r"\bestafa\b",
    r"\bextorsi[oó]n\b",
    r"\bsecuestro\b",
    r"\btortura\b",
    r"\bc[oó]digo\s+penal\b",
]

PETITORIOS_CIVILES_PROHIBIDOS = [
    r"anular\s+obrados",
    r"prohibici[oó]n\s+de\s+innovar",
    r"art(?:[ií]culo|\.)?\s*336\b",
    r"art(?:[ií]culo|\.)?\s*400\b",
    r"revocar\s+el\s+auto",
]

NUMERALES_INCONSTITUCIONALES_O_ERRONEOS = {
    r"186[^\n]{0,30}num(?:eral|\.)?\s*8\b": "BLOQUEO TCP: Art. 186 num. 8 es INCONSTITUCIONAL (SCP 0060/2015). Usar Art. 186 nums. 6 y 7.",
    r"187[^\n]{0,30}num(?:eral|\.)?\s*3\b": "BLOQUEO TCP: Art. 187 num. 3 es INCONSTITUCIONAL (SCP 0024/2019). Usar Art. 187 num. 2 (no procesar subalternos).",
    r"188[^\n]{0,35}num(?:eral|\.)?\s*4\b": "BLOQUEO TCP: Art. 188.I num. 4 es INCONSTITUCIONAL (SCP 0083/2017).",
    r"188[^\n]{0,35}num(?:eral|\.)?\s*16\b": "BLOQUEO LEGAL: Art. 188.I num. 16 NO EXISTE en la Ley N° 025 (solo tiene del 1 al 15).",
    r"188[^\n]{0,35}num(?:eral|\.)?\s*9\b": "ALERTA TIPICIDAD: Art. 188.I num. 9 es revelacion de reserva; para competencia suspendida/perdida usar Art. 188.I num. 12.",
}

# SOLO LOS 4 FRENTES ACTIVOS (Ingresados el 25/11/2026 en cumplimiento del Auto de 13/11/2026: 1 NUREJ = 1 Demanda Autonoma)
EXPEDIENTES_025_ACTIVOS = [
    (
        "CNS_10140091",
        "Demanda Autonoma 01 (Ingreso 25/11/2026 · NUREJ Disc. 10216299 / 10216301 o par correlativo)",
        "QR-CNS-10140091",
        "Juzgado / Tribunal Disciplinario de Chuquisaca del Consejo de la Magistratura",
        "UNIPERSONAL_SOLO_JUEZA",
        "Dra. Grenny Bolling Viruez (Jueza Titular del Juzgado de Partido 3° del Trabajo y Seguridad Social de Sucre)",
        "Art. 188 Paragrafo I numeral 12 y Art. 188 Paragrafo I numeral 10 (con prevision de oficio de los nums. 7 y 14) de la Ley N° 025",
        "Expediente unico auditado NUREJ 10140091 (Causa Coactiva Social N° 08/2023 — Caja Nacional de Salud, N.C. 01/2022)",
        "CASO_01_CNS_NUREJ_10140091",
    ),
    (
        "CARLA_10209417",
        "Demanda Autonoma 02 (Ingreso 25/11/2026 · NUREJ Disc. 10216299 / 10216301 o par correlativo)",
        "QR-CARLA-10209417",
        "Juzgado / Tribunal Disciplinario de Chuquisaca del Consejo de la Magistratura",
        "UNIPERSONAL_SOLO_JUEZA",
        "Dra. Grenny Bolling Viruez (Jueza Titular del Juzgado de Partido 3° del Trabajo y Seguridad Social de Sucre)",
        "Art. 188 Paragrafo I numeral 12; Art. 187 numerales 9, 7, 5, 14 y 2; y Art. 186 numerales 6 y 7 de la Ley N° 025",
        "Expediente unico auditado NUREJ 10209417 (Causa Social N° 47/2026 — Carla Valeria Loayza Reyes Ortiz)",
        "CASO_02_CARLA_LOAYZA_NUREJ_10209417",
    ),
    (
        "PEDRO_10172236",
        "Demanda Autonoma 03 (Ingreso 25/11/2026 · NUREJ Disc. 10216299 / 10216301 o par correlativo)",
        "QR-PEDRO-10172236",
        "Juzgado / Tribunal Disciplinario de Chuquisaca del Consejo de la Magistratura",
        "UNIPERSONAL_SOLO_JUEZA",
        "Dra. Grenny Bolling Viruez (Jueza Titular del Juzgado de Partido 3° del Trabajo y Seguridad Social de Sucre)",
        "Art. 188 Paragrafo I numeral 12; Art. 187 numerales 14, 5, 9 y 2; y Art. 186 numerales 6 y 7 de la Ley N° 025",
        "Expediente unico auditado NUREJ 10172236 / registro inexistente 10172230 (Causa Social N° 83/2024 — Pedro Luis Chavez Romero)",
        "CASO_03_PEDRO_CHAVEZ_NUREJ_10172236",
    ),
    (
        "SARAH_10169733",
        "Demanda Autonoma 04 (Ingreso 25/11/2026 · NUREJ Disc. 10216299 / 10216301 o par correlativo)",
        "QR-SARAH-10169733",
        "Juzgado / Tribunal Disciplinario de Chuquisaca del Consejo de la Magistratura",
        "UNIPERSONAL_SOLO_JUEZA",
        "Dra. Grenny Bolling Viruez (Jueza Titular del Juzgado de Partido 3° del Trabajo y Seguridad Social de Sucre)",
        "Art. 188 Paragrafo I numeral 12; Art. 187 numerales 14, 9, 5 y 2; y Art. 186 numerales 6 y 7 de la Ley N° 025",
        "Expediente unico auditado NUREJ 10169733 / registro inexistente 1010169733 (Causa Social N° 63/2024 — Sarah Irma Loayza Rojas)",
        "CASO_04_SARAH_LOAYZA_NUREJ_10169733",
    ),
]


def init_tabla_magistratura() -> sqlite3.Connection:
    DIR_POR_FIRMAR.mkdir(parents=True, exist_ok=True)
    DIR_SALIDAS_025.mkdir(parents=True, exist_ok=True)
    DIR_CARPETA_ROJA.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute("""
        CREATE TABLE IF NOT EXISTS magistratura_expedientes (
            nurej TEXT PRIMARY KEY,
            codigo_interno TEXT,
            web_id TEXT,
            autoridad_disciplinaria TEXT,
            modalidad TEXT,
            denunciados TEXT,
            articulos_validados TEXT,
            objeto_acotado TEXT,
            etiqueta_roja TEXT DEFAULT '',
            ultimo_memorial TEXT DEFAULT '',
            actualizado_en TEXT DEFAULT ''
        )
    """)
    cols = {r[1] for r in conn.execute("PRAGMA table_info(magistratura_expedientes)").fetchall()}
    if "etiqueta_roja" not in cols:
        conn.execute("ALTER TABLE magistratura_expedientes ADD COLUMN etiqueta_roja TEXT DEFAULT ''")

    # Purgar registros concluidos antiguos para mantener estrictamente los 4 frentes activos
    claves_activas = tuple(f[0] for f in EXPEDIENTES_025_ACTIVOS)
    placeholders = ",".join("?" for _ in claves_activas)
    conn.execute(f"DELETE FROM magistratura_expedientes WHERE nurej NOT IN ({placeholders})", claves_activas)

    for fila in EXPEDIENTES_025_ACTIVOS:
        conn.execute("""
            INSERT INTO magistratura_expedientes
            (nurej, codigo_interno, web_id, autoridad_disciplinaria, modalidad, denunciados, articulos_validados, objeto_acotado, etiqueta_roja)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(nurej) DO UPDATE SET
                codigo_interno=excluded.codigo_interno,
                web_id=excluded.web_id,
                autoridad_disciplinaria=excluded.autoridad_disciplinaria,
                modalidad=excluded.modalidad,
                denunciados=excluded.denunciados,
                articulos_validados=excluded.articulos_validados,
                objeto_acotado=excluded.objeto_acotado,
                etiqueta_roja=excluded.etiqueta_roja
        """, fila)
    conn.commit()
    return conn


def auditar_pureza_disciplinaria(texto: str) -> tuple[str, list[str]]:
    """Elimina cualquier cite residual y detecta violaciones de pureza disciplinaria Ley 025."""
    limpio = re.sub(r"\[" + r"cite:[^\]]*\]", "", texto, flags=re.IGNORECASE)
    limpio = re.sub(r"\[" + r"source:[^\]]*\]", "", limpio, flags=re.IGNORECASE)
    limpio = re.sub(r"[ \t]+([,.;:])", r"\1", limpio)

    errores: list[str] = []
    for pat in PALABRAS_PENALES_PROHIBIDAS:
        m = re.search(pat, limpio, flags=re.IGNORECASE)
        if m:
            errores.append(f"CONTAMINACION PENAL DETECTADA ('{m.group(0)}'): Reemplazar por incumplimiento de deber reglado (Art. 184.III Ley 025).")

    for pat in PETITORIOS_CIVILES_PROHIBIDOS:
        m = re.search(pat, limpio, flags=re.IGNORECASE)
        if m:
            errores.append(f"CONTAMINACION JURISDICCIONAL ('{m.group(0)}'): Prohibido por Art. 178.I CPE y Art. 107.1 Acuerdo 020/2018; usar Art. 197 Ley 025.")

    for pat, msg in NUMERALES_INCONSTITUCIONALES_O_ERRONEOS.items():
        if re.search(pat, limpio, flags=re.IGNORECASE):
            errores.append(msg)

    for ob in ("69674560", "Colón", "020/2018", "025"):
        if ob.lower() not in limpio.lower() and ob.replace("ó", "o").lower() not in limpio.lower():
            errores.append(f"FALTA REQUISITO FORMAL ACUERDO 020/2018: No figura '{ob}' (riesgo de notificacion en Tablero).")

    return limpio, errores


def detectar_carpeta_colab_drive() -> Path | None:
    cs = Path.home() / "Library" / "CloudStorage"
    if cs.exists():
        for d in sorted(cs.iterdir()):
            if d.is_dir() and "GoogleDrive" in d.name:
                for u in ("Mi unidad", "My Drive"):
                    base_colab = d / u / "Colab Notebooks"
                    if base_colab.exists():
                        dest = base_colab / "00_SALIDAS_MAGISTRATURA_025"
                        dest.mkdir(parents=True, exist_ok=True)
                        return dest
    return None


def plantilla_complementacion_blindada(row: dict, cuerpo_especifico: str, con_rpa: bool = True) -> str:
    meses = {
        1: "enero", 2: "febrero", 3: "marzo", 4: "abril", 5: "mayo", 6: "junio",
        7: "julio", 8: "agosto", 9: "septiembre", 10: "octubre", 11: "noviembre", 12: "diciembre"
    }
    dt = datetime.now(ZONA_BO)
    fecha_lit = f"Sucre, {dt.day:02d} de {meses[dt.month]} de {dt.year}."
    bloque_patrocinio = (
        ", contando para efectos de vinculación informática en el sistema SIREJ React con el patrocinio del abogado "
        "Dr. Julio César Saavedra Gonzales (Matrícula RPA N° 5571820JCSG)"
        if con_rpa else ""
    )
    pie_rpa = (
        "\n\nDR. JULIO CÉSAR SAAVEDRA GONZALES\nABOGADO PATROCINANTE — MATRÍCULA RPA N° 5571820JCSG"
        if con_rpa else ""
    )

    encabezado = (
        "SEÑOR(A) JUEZ(A) Y MIEMBROS DEL JUZGADO / TRIBUNAL DISCIPLINARIO DEL DISTRITO JUDICIAL DE CHUQUISACA "
        "(CONSEJO DE LA MAGISTRATURA — SUCRE).-"
    )
    referencia = (
        f"REFERENCIA: COMPLEMENTACIÓN PREVENTIVA, PRECISIÓN TAXATIVA UNO-A-UNO Y SUBSANACIÓN TEMPESTIVA DE LA "
        f"DENUNCIA DISCIPLINARIA AUTÓNOMA INGRESADA EL 25/11/2026 ({row['objeto_acotado']}) | "
        f"NUREJ DISCIPLINARIO SIREJ (10216299 / 10216301 O CORRELATIVO DE REPARTO): [________________]"
    )
    suma = (
        "SUMA: 1. AL AMPARO DEL PRINCIPIO DE INFORMALISMO (ART. 7.VII ACUERDO N° 020/2018 Y ART. 4 INC. L LEY N° 2341), "
        "VERDAD MATERIAL (ART. 180.I CPE) Y ACCESO EFECTIVO PRO ACTIONE (ART. 115.I CPE), PRESENTA COMPLEMENTACIÓN "
        "ESPONTÁNEA PREVENTIVA Y SUBSANACIÓN AUTÓNOMA TEMPESTIVA EN TRES DÍAS (ART. 44.I ACUERDO N° 020/2018), "
        "RATIFICANDO LEGITIMACIÓN POR SÍ SOLO CON DOMICILIO REAL COMPLETO E INDIVIDUALIZACIÓN EXCLUSIVA INTUITU PERSONAE.- "
        "2. PRECISA LA MATRIZ DE LOS 7 ELEMENTOS (ART. 7.VIII Y ART. 44.I NUMS. 1 AL 5 ACUERDO N° 020/2018) CON "
        "CORRESPONDENCIA ESTRICTA UNO-A-UNO (UN HECHO = UN ÚNICO NUMERAL VIGENTE DE LA LEY N° 025) Y DELIMITA EL "
        "CAUCE COMPETENCIAL O DESGLOSE DE OFICIO SIN INADMISIÓN (ART. 189 NUMS. 1 Y 2 LEY N° 025).- "
        "3. ARRIMA DOSSIER PROBATORIO ESPECÍFICO CON CÓDIGOS CRIPTOGRÁFICOS QR VERIFICABLES EN TRES SEGUNDOS "
        "(ART. 78.I LEY N° 164), PRUEBA DOCUMENTAL PÚBLICA TRASLADADA (ARTS. 195.II Y 196.II LEY N° 025) Y PRUEBA "
        "INFORMÁTICA SOBREVINIENTE CONGELADA EL 26/11/2026 BAJO JURAMENTO DE RECIENTE OBTENCIÓN (ARTS. 50 Y 75 "
        "ACUERDO N° 020/2018).- "
        "4. SOLICITA MEDIDA PRECAUTORIA DISCIPLINARIA DE INVENTARIO E INSPECCIÓN DE LIBROS Y REGISTROS (ART. 197 "
        "LEY N° 025), VINCULACIÓN INMEDIATA EN CASILLERO SIREJ REACT Y NOTIFICACIÓN TELEMÁTICA OBLIGATORIA.-"
    )

    cuerpo = f"""{encabezado}
{referencia}
{suma}

IGNACIO PASTOR TAPIA VARGAS, mayor de edad, hábil por derecho, Médico Cirujano con Cédula de Identidad N° 1115682 CH., con Domicilio Real en Condominio Bancario, Lote A-4, Casa N° 103, Zona Bajo Tucsupaya de esta ciudad de Sucre, compareciendo por mí solo y por derecho propio conforme al Artículo 195 Parágrafo I de la Ley N° 025 del Órgano Judicial y al Artículo 43 del Reglamento de Procesos Disciplinarios para la Jurisdicción Ordinaria y Agroambiental aprobado por Acuerdo N° 020/2018 (en ejercicio de la salvaguarda expresa dispuesta mediante Auto de 13 de noviembre de 2026 del Juzgado Disciplinario N° 2 de Chuquisaca y con el respaldo registral estatal con Código QR de la sociedad comercial «VASER LIPO CENTER S.R.L.», NIT y Matrícula SEPREC N° 183728027){bloque_patrocinio}, con Domicilio Procesal Físico en Calle Colón N° 526, Planta Baja, Oficina N° 1 (Zona Central, Sucre) y Domicilio Procesal Telemático Principal y Obligatorio en el WhatsApp +591 69674560, Ciudadanía Digital C.I. N° 1115682 CH. y correo electrónico drtapiavargas@gmail.com; dentro de la Denuncia Disciplinaria Autónoma presentada en Plataforma Sucre el 25 de noviembre de 2026 contra {row['denunciados']} (con domicilio laboral conocido en el Juzgado de Partido Tercero del Trabajo y Seguridad Social del Tribunal Departamental de Justicia de Chuquisaca, Sucre), ante Su Autoridad con el debido respeto expongo y solicito:

I. VALIDEZ PLENA DEL PRINCIPIO DE INFORMALISMO, VERDAD MATERIAL Y RESPETO ESTRICTO A LA JURISDICCIÓN ORDINARIA (ARTS. 115.I, 178.I Y 180.I CPE; ART. 184.III LEY N° 025; ARTS. 7.VII, 44.I Y 107.1 ACUERDO N° 020/2018).-
1. Operatividad vinculante del Principio de Informalismo a favor del ciudadano denunciante: El Artículo 7 Parágrafo VII del Acuerdo N° 020/2018 positiviza de manera expresa el Principio de Informalismo en el procedimiento disciplinario judicial (concordante con el Artículo 4 inciso l de la Ley N° 2341 de Procedimiento Administrativo y los Artículos 115 Parágrafo I y 180 Parágrafo I de la Constitución Política del Estado). En virtud de dicho principio rector y toda vez que el Artículo 195 Parágrafo I de la Ley N° 025 habilita al ciudadano afectado a denunciar «por sí solo», cualquier precisión formal, aclaración de cauce competencial o acompañamiento físico/digital de anexos probatorios efectuado espontáneamente antes de la admisión o dentro del término preliminar de tres (3) días hábiles del Artículo 44 Parágrafo I del Acuerdo N° 020/2018 resulta plenamente válido, oportuno y eficaz, quedando proscrito todo rigorismo ritualista orientado a tener por no presentada la acción disciplinaria.
2. Armonización exacta entre Informalismo Procesal, Homogeneidad Competencial (Art. 189 nums. 1 y 2 Ley N° 025) y Taxatividad Sancionadora (Art. 7.VIII Acuerdo N° 020/2018): A fin de despejar de antemano cualquier observación formal sobre competencia funcional o subsunción múltiple, dejo establecido de modo inequívoco que: (a) la denuncia se circunscribe a un único expediente jurisdiccional ({row['objeto_acotado']}) y de manera estrictamente personalísima (intuitu personae) contra la Jueza Dra. Grenny Bolling Viruez, sin incluir a ningún servidor subalterno; (b) cada hecho autónomo individualizado se subsume en un (1) único numeral vigente de la Ley N° 025 ({row['articulos_validados']}), sin superponer numerales entre sí; y (c) en caso de que la Autoridad Disciplinaria considere que la Falta Gravísima de competencia del Tribunal Disciplinario (Artículo 189 numeral 2 y Artículo 199 de la Ley N° 025) y las Faltas Graves y Leves de competencia unipersonal del Juez Disciplinario (Artículo 189 numeral 1 y Artículos 196 al 198 de la Ley N° 025) deben sustanciarse en cuerdas procedimentales separadas, formalizo expresamente petición y autorización para que por Secretaría se practique de oficio dicho desglose interno con el ejemplar adjunto, dando curso inmediato a ambas vías sin desestimación alguna.
3. Salvaguarda absoluta de la Independencia Jurisdiccional (SCP 1840/2013 y SCP 0475/2025-S4): Ratifico que en esta sede disciplinaria jamás se solicita modificar, dejar sin efecto ni revisar determinaciones jurisdiccionales sustantivas (las cuales se sustancian por cuerda separada ante la Sala Social y Administrativa de Chuquisaca conforme al Artículo 184 Parágrafo III de la Ley N° 025), limitándose el presente proceso a verificar hechos objetivos, materiales y reglados comprobables ocular e informáticamente.

{cuerpo_especifico}

V. PETITORIO DISCIPLINARIO PURO, PREVENTIVO Y SUBSANATORIO.-
Por lo expuesto, al amparo de los Artículos 24, 115 Parágrafo I, 178 Parágrafo I y 180 Parágrafo I de la Constitución Política del Estado; Artículos 8, 184 Parágrafos I y III, 186, 187, 188, 189 numerales 1 y 2, 195, 196, 197, 199 y 208 de la Ley N° 025; Artículo 78 Parágrafo I de la Ley N° 164; y Artículos 7 Parágrafos VII y VIII, 43, 44 Parágrafo I numerales 1 al 5, 47, 50 y 75 del Acuerdo N° 020/2018, solicito respetuosamente a Su Autoridad:
PRIMERO (ADMISIÓN SIN OBSERVACIONES Y APERTURA DE SUMARIO).- En observancia del Principio de Informalismo y Verdad Material, TENER POR COMPLEMENTADA Y SUBSANADA TEMPESTIVAMENTE en todos sus requisitos formales y de taxatividad uno-a-uno la Denuncia Disciplinaria Autónoma de 25 de noviembre de 2026 seguida contra {row['denunciados']} respecto a {row['objeto_acotado']}, disponiendo en el plazo legal de cuarenta y ocho (48) horas el AUTO DE ADMISIÓN E INICIO DE PROCESO DISCIPLINARIO por los numerales vigentes individualizados ({row['articulos_validados']}), conformando Tribunal Disciplinario para el cargo del Artículo 188 Parágrafo I y tramitando o desglosando de oficio por Secretaría en vía sumaria unipersonal los cargos restantes conforme al Artículo 189 numerales 1 y 2 de la Ley N° 025.
SEGUNDO (ARRIME DE DOSSIER QR, PRUEBA TRASLADADA Y PRUEBA SOBREVINIENTE DEL 26/11/2026).- Tener por físicamente arrimado el Dossier Probatorio Específico con validación óptica QR en tres segundos (Artículo 78 Parágrafo I de la Ley N° 164), la Prueba Documental Pública Trasladada y, bajo juramento de reciente obtención (Artículos 50 y 75 del Acuerdo N° 020/2018), las certificaciones y capturas informáticas congeladas del 26 de noviembre de 2026.
TERCERO (MEDIDA PRECAUTORIA DISCIPLINARIA Y RECOLECCIÓN DIRECTA — ARTS. 196.II Y 197 LEY N° 025).- Disponer mediante inspección directa e inventario precautorio (Artículos 196 Parágrafo II y 197 Parágrafo I de la Ley N° 025) la verificación en la Secretaría del Juzgado de Partido Tercero del Trabajo y Seguridad Social de Sucre y en la Jefatura Departamental de Sistemas Informáticos del TDJ de Chuquisaca del Libro de Tomas de Razón, Libro Diario, cuaderno físico y bitácoras SIREJ de la gestión 2026, así como requerir informe sobre el registro de las comunicaciones de oficio del Artículo 17 Parágrafo IV de la Ley N° 025; sin perjuicio de evaluar en su oportunidad la medida del Artículo 197 Parágrafo II y el efecto ulterior de oficio previsto en los Artículos 188 Parágrafo II y 205 Parágrafo IV de la Ley N° 025.
CUARTO (VINCULACIÓN EN SIREJ REACT Y BLOQUEO DE TABLERO).- Ordenar por Secretaría la inmediata vinculación informática del presente NUREJ disciplinario al casillero electrónico de la Matrícula RPA N° 5571820JCSG y del compareciente en SIREJ React, practicando toda comunicación en el domicilio telemático habilitado.

OTROSÍ PRIMERO (EJEMPLAR ADICIONAL Y DOSSIER FÍSICO CON LECTURA ÓPTICA QR).- Adjunto ejemplar del Dossier Probatorio Específico con Códigos QR estatales e índice de repositorios públicos originales (Artículo 44 Parágrafo I numeral 5 del Acuerdo N° 020/2018), más copia para eventual desglose interno de Secretaría.
OTROSÍ SEGUNDO (DOMICILIOS REAL, PROCESAL FÍSICO Y TELEMÁTICO OBLIGATORIO — ART. 44.I NUM. 1 Y PÁRRAFO 3 ACUERDO N° 020/2018).- Ratifico Domicilio Real en Condominio Bancario, Lote A-4, Casa N° 103, Zona Bajo Tucsupaya (Sucre); Domicilio Procesal Físico en Calle Colón N° 526, Planta Baja, Oficina N° 1, Zona Central (Sucre); y Domicilio Procesal Telemático Principal y Obligatorio en el WhatsApp +591 69674560, Ciudadanía Digital C.I. N° 1115682 CH., correo drtapiavargas@gmail.com y buzón electrónico RPA N° 5571820JCSG (Ley N° 164 Art. 78 y Ley N° 1080).

Será estricta Justicia.
{fecha_lit}

DR. IGNACIO PASTOR TAPIA VARGAS
C.I. N° 1115682 CH. — DENUNCIANTE POR SÍ SOLO Y DERECHO PROPIO{pie_rpa}
"""
    return cuerpo


def exportar_a4_carpeta_roja(limpio: str, ruta_roja_pdf: Path, cintilla_nurej: str):
    """Compila el PDF Forense A4 B/N (5,0 cm margen sup. Pag. 1; 4,6 cm Pags. 2+; 3,0 cm laterales/inf.; 12,5 pt)."""
    w_a4, h_a4 = A4
    st_box = ParagraphStyle(
        "BoxNurej", fontName="Helvetica-Bold", fontSize=11.0, leading=14.0,
        alignment=TA_CENTER, backColor=colors.HexColor("#EFEFEF"),
        borderColor=colors.black, borderWidth=0.7, borderPadding=5, spaceAfter=10,
    )
    st_h = ParagraphStyle(
        "HeadGris", fontName="Helvetica-Bold", fontSize=12.2, leading=15.5,
        alignment=TA_LEFT, backColor=colors.HexColor("#F2F2F2"),
        borderPadding=4, spaceBefore=8, spaceAfter=6,
    )
    st_b = ParagraphStyle(
        "BodyA4", fontName="Times-Roman", fontSize=12.5, leading=16.5,
        alignment=TA_JUSTIFY, spaceAfter=7,
    )
    st_b_bold = ParagraphStyle(
        "BodyA4Bold", parent=st_b, fontName="Times-Bold",
    )
    st_sig = ParagraphStyle(
        "SigA4", fontName="Times-Bold", fontSize=11.5, leading=14.5,
        alignment=TA_CENTER, spaceBefore=14, spaceAfter=4,
    )

    def on_page_a4(c, doc):
        c.saveState()
        c.setStrokeColor(colors.black)
        c.setFillColor(colors.black)
        if doc.page > 1:
            # ~3,7 cm de blanco puro arriba antes de la cintilla alineada abajo sobre la linea de 4,6 cm
            y_line = h_a4 - 4.4 * cm
            c.setFont("Helvetica-Bold", 8.8)
            c.drawString(3.0 * cm, y_line + 3, cintilla_nurej[:95])
            c.setLineWidth(0.5)
            c.line(3.0 * cm, y_line, w_a4 - 3.0 * cm, y_line)
        # Pie de pagina con numero simple centrado
        c.setLineWidth(0.4)
        c.line(3.0 * cm, 2.3 * cm, w_a4 - 3.0 * cm, 2.3 * cm)
        c.setFont("Times-Roman", 10.5)
        c.drawCentredString(w_a4 / 2.0, 1.75 * cm, str(doc.page))
        c.restoreState()

    doc_a4 = BaseDocTemplate(str(ruta_roja_pdf), pagesize=A4, title=cintilla_nurej)
    f1 = Frame(3.0 * cm, 3.0 * cm, w_a4 - 6.0 * cm, h_a4 - 5.0 * cm - 3.0 * cm, id="F1", leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
    f2 = Frame(3.0 * cm, 3.0 * cm, w_a4 - 6.0 * cm, h_a4 - 4.6 * cm - 3.0 * cm, id="F2", leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
    doc_a4.addPageTemplates([
        PageTemplate(id="P1", frames=[f1], onPage=on_page_a4, autoNextPageTemplate="P2"),
        PageTemplate(id="P2", frames=[f2], onPage=on_page_a4),
    ])

    story = [Paragraph(cintilla_nurej, st_box)]
    lineas = limpio.splitlines()
    for linea in lineas:
        t = linea.strip()
        if not t:
            continue
        esc = t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        if t.startswith(("I.", "II.", "III.", "IV.", "V.")):
            story.append(KeepTogether([Paragraph(esc, st_h)]))
        elif t.startswith(("SEÑOR", "REFERENCIA:", "SUMA:")):
            story.append(Paragraph(esc, st_b_bold))
        elif t.startswith(("DR. IGNACIO", "C.I. N° 1115682", "DR. JULIO", "ABOGADO PATROCINANTE")):
            story.append(Paragraph(esc, st_sig))
        elif t.startswith(("PRIMERO", "SEGUNDO", "TERCERO", "CUARTO", "OTROSÍ", "• Hecho", "Hecho ", "1.", "2.", "3.", "A)", "B)", "C)")):
            partes = esc.split(".-", 1) if ".-" in esc[:95] else (esc.split(":", 1) if ":" in esc[:95] else [esc])
            if len(partes) == 2:
                sep = ".-" if ".-" in esc[:95] else ":"
                story.append(Paragraph(f"<b>{partes[0]}{sep}</b>{partes[1]}", st_b))
            else:
                story.append(Paragraph(f"<b>{esc}</b>", st_b))
        else:
            story.append(Paragraph(esc, st_b))

    doc_a4.build(story)


def exportar_pdf_y_docx(texto: str, prefijo_archivo: str, etiqueta_roja: str = "") -> tuple[Path, Path, Path]:
    limpio, errores = auditar_pureza_disciplinaria(texto)
    if errores:
        print("\n[BLOQUEO PREVENTIVO DEL AUDITOR DE MAGISTRATURA 025]:")
        for err in errores:
            print(f"  [!] {err}")
        raise SystemExit("Corrige las alertas anteriores antes de exportar para evitar Auto de Observacion.")

    sello = datetime.now(ZONA_BO).strftime("%Y%m%d_%H%M")
    nombre_pdf = f"{prefijo_archivo}_{sello}.pdf"
    nombre_docx = f"{prefijo_archivo}_{sello}.docx"

    ruta_pdf_cola = DIR_POR_FIRMAR / nombre_pdf
    ruta_pdf_025 = DIR_SALIDAS_025 / nombre_pdf
    ruta_docx_025 = DIR_SALIDAS_025 / nombre_docx

    # 1. Generar DOCX Hoja Oficio Bolivia (21.59 x 33.02 cm) identico a Colab 025
    doc_w = Document()
    for s in doc_w.sections:
        s.page_width = Cm(21.59)
        s.page_height = Cm(33.02)
        s.top_margin = Cm(2.5)
        s.bottom_margin = Cm(1.5)
        s.left_margin = Cm(2.5)
        s.right_margin = Cm(1.5)
    est_n = doc_w.styles["Normal"]
    est_n.font.name = "Times New Roman"
    est_n.font.size = Pt(11.5)

    for linea in limpio.splitlines():
        t = linea.strip()
        if not t:
            continue
        p = doc_w.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.line_spacing = 1.15
        r = p.add_run(t)
        if t.startswith(("SEÑOR", "REFERENCIA:", "SUMA:", "I.", "II.", "III.", "IV.", "V.", "PRIMERO", "SEGUNDO", "TERCERO", "CUARTO", "OTROSÍ", "DR.")):
            r.bold = True
    doc_w.save(str(ruta_docx_025))

    # 2. Generar PDF Hoja Oficio directo para la cola 01_POR_FIRMAR de SIREJ
    estilos = getSampleStyleSheet()
    est_p = ParagraphStyle(
        "Magis025", parent=estilos["Normal"], fontName="Times-Roman",
        fontSize=11, leading=14.5, alignment=TA_JUSTIFY, spaceAfter=7,
    )
    pdf_doc = SimpleDocTemplate(
        str(ruta_pdf_cola), pagesize=OFICIO_BO, leftMargin=70, rightMargin=45, topMargin=65, bottomMargin=50
    )
    story = []
    for linea in limpio.splitlines():
        t = linea.strip()
        if not t:
            story.append(Spacer(1, 5))
            continue
        esc = t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        if t.startswith(("SEÑOR", "REFERENCIA:", "SUMA:", "I.", "II.", "III.", "IV.", "V.", "PRIMERO", "SEGUNDO", "TERCERO", "CUARTO", "OTROSÍ", "DR.")):
            story.append(Paragraph(f"<b>{esc}</b>", est_p))
        else:
            story.append(Paragraph(esc, est_p))
    pdf_doc.build(story)
    shutil.copy2(ruta_pdf_cola, ruta_pdf_025)

    # 3. Generar PDF Forense A4 B/N en Carpeta Roja del Escritorio
    sufijo_roja = etiqueta_roja or prefijo_archivo
    nombre_roja = f"ENVIAR_AL_CONSEJO_DE_LA_MAGISTRATURA_CHUQUISACA__COMPLEMENTACION_Y_SUBSANACION_BLINDADA_QR_INFORMALISMO_{sufijo_roja}_A4.pdf"
    ruta_roja = DIR_CARPETA_ROJA / nombre_roja
    cintilla = f"CONSEJO DE LA MAGISTRATURA CHUQUISACA | COMPLEMENTACIÓN BLINDADA LEY N° 025 — {sufijo_roja.replace('_', ' ')}"
    exportar_a4_carpeta_roja(limpio, ruta_roja, cintilla)

    # 4. Sincronizar espejo automatico con carpeta Colab 025 en Google Drive si esta montada
    drive_025 = detectar_carpeta_colab_drive()
    if drive_025:
        shutil.copy2(ruta_docx_025, drive_025 / nombre_docx)
        shutil.copy2(ruta_pdf_025, drive_025 / nombre_pdf)
        shutil.copy2(ruta_roja, drive_025 / nombre_roja)
        print(f"[SINCRONIZADO CON GOOGLE DRIVE COLAB 025]: {drive_025}")

    print("[AUDITORIA 025 APROBADA - CERO CONTAMINACION PENAL/CIVIL/TCP]")
    print(f" -> PDF Hoja Oficio en cola SIREJ: {ruta_pdf_cola}")
    print(f" -> DOCX editable Hoja Oficio:     {ruta_docx_025}")
    print(f" -> PDF A4 B/N en Carpeta Roja:    {ruta_roja}")
    return ruta_pdf_cola, ruta_docx_025, ruta_roja


def main():
    ap = argparse.ArgumentParser(description="Agente Exclusivo Consejo de la Magistratura (Ley 025 — 4 Frentes Activos)")
    ap.add_argument("--estado", action="store_true", help="Muestra unicamente los 4 frentes disciplinarios activos")
    ap.add_argument("--auditar-archivo", type=str, help="Audita un archivo .txt o .md contra errores de Ley 025")
    ap.add_argument("--generar", type=str, help="Clave del frente activo: CNS_10140091, CARLA_10209417, PEDRO_10172236 o SARAH_10169733")
    ap.add_argument("--hechos", type=str, default="", help="Texto o ruta .txt con el desarrollo especifico del frente")
    ap.add_argument("--sin-rpa", action="store_true", help="Firma solo Ignacio Tapia ('por si solo') sin pie de abogado")
    args = ap.parse_args()

    conn = init_tabla_magistratura()
    conn.row_factory = sqlite3.Row

    if args.estado:
        filas = conn.execute("SELECT nurej, codigo_interno, modalidad, denunciados, ultimo_memorial FROM magistratura_expedientes").fetchall()
        print("\n" + "=" * 118)
        print("CONSEJO DE LA MAGISTRATURA CHUQUISACA — UNICOS 4 FRENTES DISCIPLINARIOS ACTIVOS (LEY N° 025 Y ACUERDO N° 020/2018)")
        print("=" * 118)
        for r in filas:
            print(f"[{r['nurej']}] {r['codigo_interno']} | {r['modalidad']} -> {r['denunciados']} | Ultimo: {r['ultimo_memorial'] or '-'}")
        print("=" * 118 + "\n")

    if args.auditar_archivo:
        contenido = Path(args.auditar_archivo).read_text(encoding="utf-8")
        _, errs = auditar_pureza_disciplinaria(contenido)
        if errs:
            print("ALERTAS DETECTADAS:")
            for e in errs:
                print(" -", e)
            sys.exit(1)
        print("OK: Texto 100% puro para Consejo de la Magistratura.")

    if args.generar:
        row = conn.execute("SELECT * FROM magistratura_expedientes WHERE nurej=?", (args.generar,)).fetchone()
        if not row:
            raise SystemExit(f"Frente {args.generar} no registrado en los 4 activos de magistratura_expedientes.")
        texto_h = args.hechos
        if texto_h and Path(texto_h).exists():
            texto_h = Path(texto_h).read_text(encoding="utf-8")
        if not texto_h:
            raise SystemExit("Debe proporcionar --hechos con el archivo .txt de la Matriz de 7 Elementos y Pruebas QR.")
        borrador = plantilla_complementacion_blindada(dict(row), texto_h, con_rpa=not args.sin_rpa)
        pdf_out, _, _ = exportar_pdf_y_docx(borrador, f"MAGISTRATURA_025_COMPLEMENTACION_{args.generar}", row["etiqueta_roja"])
        conn.execute(
            "UPDATE magistratura_expedientes SET ultimo_memorial=?, actualizado_en=? WHERE nurej=?",
            (pdf_out.name, datetime.now(ZONA_BO).strftime("%Y-%m-%d %H:%M"), args.generar),
        )
        conn.commit()

    conn.close()


if __name__ == "__main__":
    main()
