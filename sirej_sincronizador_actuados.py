#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
sirej_sincronizador_actuados.py — Módulo Integrado de Interceptación XHR,
Captura Integral (JSON + PDF + PNG), Descarga de PDFs Internos ('Opciones' /
pdfwordpost) con Sello SHA-256 SIN Marca WEBSI, Cruce Forense Boletas vs
ACTUADOS Reales y Unificación en Bandeja de Pre-Despacho (Cero Envíos).

Se invoca desde gestor_sirej.py (--auditar-actuados ...) o CLI directa.

Reglas inquebrantables de seguridad:
  1. PROHIBIDO tocar full-width-tab-4, full-width-tab-5, full-width-tab-6,
     #bt1 o enviar cualquier escrito.
  2. Respeta BLOQUEO_NUREJ_FIJO.json: mantiene intacta la pestaña abierta de
     10110331 usando una única pestaña secundaria aislada (--pestana-nueva)
     que se cierra obligatoriamente en finally.
  3. ESCUDO ANTI-MARCA WEBSI (doble capa: DOM + route.abort):
     Salvo bandera expresa --incluir-cedulas-websi, NUNCA pulsa 'Opciones'
     sobre 'NOTIFICACION A PARTES' ni en pestaña CASILLERO, y aborta en red
     cualquier solicitud a 'notificacionpost'.
  4. Filtro de Secreto Profesional (PALABRAS_PROPIAS) y exclusión de
     apersonamiento en NO_APERSONAR (1010169733, 10172230, 102200842).
  5. Cero sobrescritura: dedup SHA-256, escritura atómica (tmp + os.replace)
     con backup .bak y lock de archivo en matriz_maestra_procesos.json.
"""

from __future__ import annotations

import argparse
import base64
import csv
import fcntl
import hashlib
import json
import os
import random
import re
import shutil
import sqlite3
import time
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from zoneinfo import ZoneInfo

ZONA_BO = ZoneInfo("America/La_Paz")
BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
DB_PATH = BASE / "cerebro_sirej.db"
BLOQUEO_PATH = BASE / "BLOQUEO_NUREJ_FIJO.json"
DIR_ENTRADA = BASE / "documentos_entrada"
DIR_ANEXOS_QR = BASE / "00_ANEXOS_QR"
DIR_POR_FIRMAR = BASE / "01_POR_FIRMAR"
DIR_CARGOS_ENV = BASE / "03_CARGOS_ENVIADOS"
DIR_EXP_SIREJ = BASE / "04_EXPEDIENTES_SIREJ"
DIR_ACTUALIZADOS = BASE / "04_EXPEDIENTES_ACTUALIZADOS"
DIR_SEMAFORO = DIR_ACTUALIZADOS / "00_SEMAFORO_AUDITORIA"
CUSTODIA_CSV = DIR_SEMAFORO / "CADENA_CUSTODIA_SHA256.csv"
BOVEDA_AUDITORIA = BASE / "BOVEDA_AUDITORIA_SIREJ"
DIR_BOLETAS_SCAN = BOVEDA_AUDITORIA / "BOLETAS_SCAN_POR_NUREJ"
MATRIZ_JSON = BOVEDA_AUDITORIA / "matriz_maestra_procesos.json"
MATRIZ_LOCK = BOVEDA_AUDITORIA / ".matriz.lock"
SIREJ_ADMIN_URL = "https://sirej.organojudicial.gob.bo/admin"

TAB_IDS_LECTURA = (
    "full-width-tab-0",  # EXPEDIENTE
    "full-width-tab-1",  # ACTUADOS (seguimiento)
    "full-width-tab-2",  # DOCUMENTOS EXTERNOS (actuadosexternos)
    "full-width-tab-3",  # CASILLERO / PIZARRA (seguimientonotificacion)
)
TAB_IDS_PROHIBIDAS = ("full-width-tab-4", "full-width-tab-5", "full-width-tab-6")

NO_APERSONAR = {"1010169733", "10172230", "102200842"}
PALABRAS_PROPIAS = (
    "TAPIA", "VASER", "MEDRANO", "CASA RED", "CASARED", "CENTENIAL",
    "ELEUSIS", "PANACEA", "BONGO", "BOMGO", "SALAR", "VARGAS SANDOVAL",
    "HOFFMANN", "DREW", "ROSALES", "CAJA NACIONAL DE SALUD", "LOAYZA",
    "VARGAS VARGAS", "CHAVEZ", "YUCRA", "SALAZAR", "BARRIOS", "NUNEZ",
    "NUÑEZ", "SOLIZ", "GARCIA", "ROJAS", "CONDE", "PACHECO", "CAMACHO",
    "PANIAGUA", "GONZALES", "GONZALEZ", "SANTIESTEVEZ", "SANTIESTEBAN",
    "BOLLING", "NOGALES", "GANADERO", "BISA", "PALACIOS",
)

# Lista blanca/negra estricta al desplegar el botón "Opciones" en filas SIREJ
OPCIONES_PERMITIDAS = (
    "ver", "descargar", "pdf", "documento", "boleta", "cargo",
    "comprobante", "visualizar", "imprimir", "archivo", "adjunto",
    "auto", "decreto", "resolucion", "resolución", "actuado", "informe",
)
OPCIONES_PROHIBIDAS = (
    "eliminar", "borrar", "anular", "enviar", "presentar", "subir",
    "editar", "modificar", "firmar", "reemplazar", "quitar", "rechazar",
    "cancelar", "cerrar sesión", "salir", "notificaci", "cédula", "cedula", "websi",
)

# Filas bloqueadas por escudo anti-marca WEBSI (notificacionpost)
FILAS_BLOQUEADAS_WEBSI = (
    "NOTIFICACION A PARTES",
    "NOTIFICACIÓN A PARTES",
    "NOTIFICACION ELECTRONICA",
    "NOTIFICACIÓN ELECTRÓNICA",
    "CEDULA",
    "CÉDULA",
    "WEBSI",
    "NOTIFICACIONPORCEDULA",
)

# Tipos de actuados elegibles para descarga interna pdfwordpost (solo resoluciones/autos/decretos/informes)
TIPOS_ACTUADO_DESCARGABLES = (
    "DECRETO", "AUTO", "RESOLUCION", "RESOLUCIÓN", "SENTENCIA", "INFORME",
    "PROVIDENCIA", "OFICIO", "EXHORTO", "VISTA", "ACTA", "PLANILLA",
    "LIQUIDACION", "CONMINATORIA", "MANDAMIENTO", "OBSERVACION", "OBSERVACIÓN",
    "ADMISION", "ADMISIÓN", "COMPULSA", "APELACION", "APELACIÓN",
)

PALABRAS_PROVEIDO_REAL = (
    "DECRETO", "AUTO", "PROVIDENCIA", "RESOLUCION", "RESOLUCIÓN",
    "SENTENCIA", "OFICIO", "INFORME", "EXHORTO", "VISTA", "CONCEDE",
    "DISPONE", "ORDENA", "RESUELVE", "ENMIENDA", "COMPLEMENTA",
    "NOTIFICACION", "NOTIFICACIÓN", "REMISION SALAS", "REMISIÓN SALAS",
)
PALABRAS_SOLO_DESPACHO = (
    "PASE A DESPACHO", "REMISION A DESPACHO", "REMISIÓN A DESPACHO",
    "DEVOLUCION A SECRETARIA", "DEVOLUCIÓN A SECRETARÍA",
    "RECEPCION DE MEMORIAL", "RECEPCIÓN DE MEMORIAL", "RECEP.DOC",
)
PALABRAS_EVASIVAS = (
    "estese", "s/n", "en blanco", "previamente", "tengase", "téngase",
    "sin numero", "sin número", "acuda a", "estése",
)
PALABRAS_ALERTA_ROJA = (
    "APREMIO", "MANDAMIENTO", "RETENCION", "RETENCIÓN", "ASFI",
    "EMBARGO", "MULTA", "DESESTIMA", "RECHAZA", "EJECUTORIA",
    "CONMINATORIA", "SECUESTRO", "ANOTACION PREVENTIVA", "SUBASTA", "REMATE",
)

try:
    from auditor_sirej_plazos_boletas import CalendarioJudicialBolivia
except Exception:
    FERIADOS_BO_FALLBACK = {
        "2026-01-01", "2026-01-22", "2026-02-16", "2026-02-17",
        "2026-04-03", "2026-05-01", "2026-05-25", "2026-06-04",
        "2026-06-21", "2026-08-06", "2026-11-02", "2026-12-25",
    }

    class CalendarioJudicialBolivia:  # type: ignore[no-redef]
        @staticmethod
        def es_dia_habil(fecha: date) -> bool:
            return fecha.weekday() < 5 and fecha.strftime("%Y-%m-%d") not in FERIADOS_BO_FALLBACK

        @classmethod
        def dias_habiles_transcurridos(cls, inicio: date, fin: date) -> int:
            from datetime import timedelta
            if fin <= inicio:
                return 0
            actual = inicio
            total = 0
            while actual < fin:
                actual += timedelta(days=1)
                if cls.es_dia_habil(actual):
                    total += 1
            return total


# ==============================================================================
# 1. UTILIDADES DE TIEMPO, HASH, CANDADO Y NORMALIZACION SIREJ
# ==============================================================================
def ahora_bo() -> datetime:
    return datetime.now(ZONA_BO)


def ahora_bo_iso() -> str:
    return ahora_bo().strftime("%Y-%m-%d %H:%M:%S %z")


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def leer_bloqueo_nurej_fijo(bloqueo_path: Path = BLOQUEO_PATH) -> Dict[str, Any]:
    if not bloqueo_path.is_file():
        return {"activo": False, "nurej_fijo": ""}
    try:
        datos = json.loads(bloqueo_path.read_text(encoding="utf-8"))
        if isinstance(datos, dict):
            return datos
    except Exception:
        pass
    return {"activo": False, "nurej_fijo": ""}


def parsear_fecha_sirej(valor: Any) -> Optional[datetime]:
    if valor is None or valor == "":
        return None
    if isinstance(valor, (int, float)):
        ts = float(valor)
        if ts > 1e12:
            ts /= 1000.0
        try:
            return datetime.fromtimestamp(ts, tz=ZONA_BO)
        except Exception:
            return None
    s = str(valor).strip()
    if not s:
        return None
    s_clean = re.sub(r"\.\d+", "", s).replace("T", " ").replace("Z", "").strip()
    s_clean = re.sub(r"\s*[+-]\d{2}:?\d{2}$", "", s_clean).strip()
    for fmt in (
        "%d-%m-%Y %H:%M:%S", "%d/%m/%Y %H:%M:%S", "%Y-%m-%d %H:%M:%S",
        "%d-%m-%Y %H:%M", "%d/%m/%Y %H:%M", "%Y-%m-%d %H:%M",
        "%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d",
    ):
        try:
            return datetime.strptime(s_clean, fmt).replace(tzinfo=ZONA_BO)
        except ValueError:
            continue
    return None


def formatear_fecha_iso(dt: Optional[datetime], fallback: str = "") -> str:
    return fallback if dt is None else dt.strftime("%Y-%m-%d %H:%M:%S")


def normalizar_bool_recepcionado(item: Dict[str, Any]) -> Tuple[Optional[bool], str]:
    for clave in ("recepcionado", "esRecepcionado", "recepcion", "estaRecepcionado"):
        if clave in item and item[clave] is not None:
            v = item[clave]
            if isinstance(v, bool):
                return v, f"xhr:{clave}"
            if isinstance(v, (int, float)):
                return bool(v), f"xhr:{clave}"
            vs = str(v).strip().lower()
            if vs in ("true", "1", "si", "sí", "s", "recepcionado", "recibido", "aceptado"):
                return True, f"xhr:{clave}"
            if vs in ("false", "0", "no", "n", "pendiente", "sin recepcionar", "no recepcionado"):
                return False, f"xhr:{clave}"

    estado_txt = str(item.get("estado") or item.get("estadoDocumento") or "").strip().lower()
    if estado_txt:
        if any(k in estado_txt for k in ("recepcion", "recibid", "aceptad", "ingresad")):
            if "no " not in estado_txt and "sin " not in estado_txt:
                return True, "xhr:estado"
        if any(k in estado_txt for k in ("pendiente", "no recep", "sin recep", "observad", "rechazad")):
            return False, "xhr:estado"

    act_txt = str(item.get("actuado") or item.get("descripcion") or "").upper()
    if "RECEP.DOC.SIREJ-WEB" in act_txt or "RECEPCIONADO" in act_txt:
        return True, "texto:RECEP.DOC"
    return None, "no_consta"


def extraer_cargo_sirej(item: Dict[str, Any]) -> str:
    for clave in (
        "idseguimiento", "idseguimientoexpediente",
        "nroCargo", "nrocargo", "cargo", "codigoSeguimiento", "codigoseguimiento",
        "nroSeguimiento", "nroseguimiento", "numero", "nro", "codigo",
        "idActuadoExterno", "idactuadoexterno", "id",
    ):
        val = item.get(clave)
        if val is not None and str(val).strip():
            s = str(val).strip()
            if re.fullmatch(r"\d{6,12}", s):
                return s

    blob = " ".join(
        str(item.get(k, ""))
        for k in ("actuado", "descripcion", "glosa", "observacion", "referencia", "nombreArchivo", "archivo")
    )
    m_web = re.search(r"Sirej-Web[A-Za-z0-9]+[-_](\d{6,12})", blob, flags=re.IGNORECASE)
    if m_web:
        return m_web.group(1)
    m_num = re.search(r"\b(1[6-9]\d{6})\b", blob)
    if m_num:
        return m_num.group(1)
    for clave in ("id", "idActuadoExterno", "idactuadoexterno", "idDocumento", "iddocumento"):
        val = item.get(clave)
        if val is not None and str(val).strip():
            return str(val).strip()
    return ""


def generar_actuado_uid(nurej: str, fuente: str, item: Dict[str, Any]) -> str:
    id_real = (
        str(item.get("idseguimientoexpediente") or "")
        or str(item.get("idseguimiento") or "")
        or str(item.get("idnotificacion") if item.get("idnotificacion") not in (None, "", -999, "-999") else "")
        or str(item.get("id") or "")
        or str(item.get("idActuado") or "")
        or str(item.get("idSeguimiento") or "")
        or str(item.get("idActuadoExterno") or "")
        or str(item.get("nronotificacion") or "")
        or extraer_cargo_sirej(item)
    )
    fecha = str(item.get("fecha") or item.get("fechaRegistro") or item.get("fechaEnvio") or item.get("f") or "")
    actuado = str(item.get("actuado") or item.get("descripcion") or item.get("a") or "")
    unidad = str(item.get("unidad") or item.get("u") or "")
    llave = f"{nurej}|{fuente}|{id_real}|{fecha}|{actuado}|{unidad}"
    return hashlib.sha256(llave.encode("utf-8")).hexdigest()[:16]


def es_fila_bloqueada_websi(texto: str) -> bool:
    u = (texto or "").upper()
    return any(k in u for k in FILAS_BLOQUEADAS_WEBSI)


def es_actuado_descargable_pdfword(texto: str, fuente: str) -> bool:
    u = (texto or "").upper()
    if es_fila_bloqueada_websi(u):
        return False
    if fuente == "actuadosexternos":
        return True
    return any(k in u for k in TIPOS_ACTUADO_DESCARGABLES)


def detectar_firma_pdf_estricto(data: bytes) -> bool:
    """Valida cabecera real %PDF- (rechaza HTML, JSON de error o archivos vacíos)."""
    return bool(data and len(data) >= 16 and data[:5] == b"%PDF-")


def extraer_pdf_de_json_base64(payload: Any) -> Optional[bytes]:
    if isinstance(payload, str):
        s = payload.strip()
        if "base64," in s[:80]:
            s = s.split("base64,", 1)[1].strip()
        if len(s) > 100 and s.startswith("JVBERi0"):
            try:
                raw = base64.b64decode(s, validate=False)
                if detectar_firma_pdf_estricto(raw):
                    return raw
            except Exception:
                return None
    elif isinstance(payload, dict):
        for v in payload.values():
            res = extraer_pdf_de_json_base64(v)
            if res:
                return res
    elif isinstance(payload, list):
        for it in payload:
            res = extraer_pdf_de_json_base64(it)
            if res:
                return res
    return None


# ==============================================================================
# 2. BASE DE DATOS SQLITE (TABLAS NO DESTRUCTIVAS EN cerebro_sirej.db)
# ==============================================================================
def asegurar_tablas_sincronizacion(conn: sqlite3.Connection) -> None:
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute("""
        CREATE TABLE IF NOT EXISTS sirej_actuados (
            actuado_uid TEXT PRIMARY KEY,
            nurej TEXT NOT NULL,
            fuente TEXT NOT NULL,
            fecha_raw TEXT DEFAULT '',
            fecha_iso TEXT DEFAULT '',
            actuado TEXT DEFAULT '',
            unidad TEXT DEFAULT '',
            codigousuario TEXT DEFAULT '',
            nronotificacion TEXT DEFAULT '',
            recepcionado INTEGER,
            cargo_externo TEXT DEFAULT '',
            tiene_documento INTEGER DEFAULT 0,
            payload_json TEXT DEFAULT '',
            primera_captura TEXT NOT NULL,
            ultima_vista TEXT NOT NULL
        )
    """)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS sirej_documentos_descargados (
            actuado_uid TEXT PRIMARY KEY,
            nurej TEXT NOT NULL,
            fuente TEXT NOT NULL,
            nombre_archivo TEXT NOT NULL,
            ruta_entrada TEXT NOT NULL,
            ruta_boveda TEXT DEFAULT '',
            sha256 TEXT NOT NULL,
            bytes INTEGER NOT NULL,
            origen_captura TEXT DEFAULT '',
            fecha_descarga TEXT NOT NULL,
            auditado INTEGER DEFAULT 0
        )
    """)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS sirej_cruces_boletas (
            cruce_id TEXT PRIMARY KEY,
            nurej TEXT NOT NULL,
            actuado_uid_externo TEXT DEFAULT '',
            cargo_externo TEXT DEFAULT '',
            descripcion_externa TEXT DEFAULT '',
            fecha_envio TEXT DEFAULT '',
            recepcionado INTEGER DEFAULT 0,
            fecha_recepcion TEXT DEFAULT '',
            actuado_uid_match TEXT DEFAULT '',
            fecha_actuado_match TEXT DEFAULT '',
            glosa_actuado_match TEXT DEFAULT '',
            unidad_actuado_match TEXT DEFAULT '',
            tipo_match TEXT DEFAULT '',
            dias_habiles_transcurridos INTEGER DEFAULT 0,
            dictamen_cruce TEXT NOT NULL,
            alerta_juridica TEXT DEFAULT '',
            fecha_cruce TEXT NOT NULL
        )
    """)
    conn.execute("CREATE INDEX IF NOT EXISTS idx_sact_nurej_fuente ON sirej_actuados(nurej, fuente);")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_sdoc_nurej_sha ON sirej_documentos_descargados(nurej, sha256);")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_scru_nurej ON sirej_cruces_boletas(nurej);")
    conn.commit()


def ya_descargado_en_db(conn: sqlite3.Connection, actuado_uid: str, sha256_cand: str = "") -> Optional[Dict[str, Any]]:
    row = conn.execute(
        "SELECT actuado_uid, nombre_archivo, ruta_entrada, sha256, bytes FROM sirej_documentos_descargados WHERE actuado_uid = ?",
        (actuado_uid,),
    ).fetchone()
    if row and Path(row[2]).is_file() and sha256_bytes(Path(row[2]).read_bytes()) == row[3]:
        return {
            "actuado_uid": row[0], "nombre_archivo": row[1],
            "ruta_entrada": row[2], "sha256": row[3], "bytes": row[4],
        }
    if sha256_cand:
        row2 = conn.execute(
            "SELECT actuado_uid, nombre_archivo, ruta_entrada, sha256, bytes FROM sirej_documentos_descargados WHERE sha256 = ? LIMIT 1",
            (sha256_cand,),
        ).fetchone()
        if row2 and Path(row2[2]).is_file():
            return {
                "actuado_uid": row2[0], "nombre_archivo": row2[1],
                "ruta_entrada": row2[2], "sha256": row2[3], "bytes": row2[4],
            }
    return None


def registrar_cadena_custodia_csv(
    nurej: str, tipo_evidencia: str, ruta: Path, tamano_bytes: int, sha256: str,
    custodia_csv: Path = CUSTODIA_CSV,
) -> None:
    custodia_csv.parent.mkdir(parents=True, exist_ok=True)
    nuevo = not custodia_csv.is_file() or custodia_csv.stat().st_size == 0
    with custodia_csv.open("a", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(
            fh,
            fieldnames=["fecha_hora_bolivia", "nurej", "tipo_evidencia", "bytes", "sha256", "ruta_archivo"],
        )
        if nuevo:
            w.writeheader()
        w.writerow({
            "fecha_hora_bolivia": ahora_bo_iso(),
            "nurej": nurej,
            "tipo_evidencia": tipo_evidencia,
            "bytes": tamano_bytes,
            "sha256": sha256,
            "ruta_archivo": str(ruta),
        })


# ==============================================================================
# 3. MOTOR DE CRUCE FORENSE 2-PASADAS (recepcionado:true vs seguimiento)
# ==============================================================================
def normalizar_item_seguimiento(nurej: str, raw: Dict[str, Any]) -> Dict[str, Any]:
    fecha_raw = str(raw.get("fecha") or raw.get("fechaRegistro") or raw.get("f") or "").strip()
    dt = parsear_fecha_sirej(fecha_raw)
    actuado = str(raw.get("actuado") or raw.get("descripcion") or raw.get("a") or "").strip()
    unidad = str(raw.get("unidad") or raw.get("u") or "").strip()
    usuario = str(raw.get("codigousuario") or raw.get("usuario") or raw.get("usr") or "").strip()
    return {
        "actuado_uid": generar_actuado_uid(nurej, "seguimiento", raw),
        "fuente": "seguimiento",
        "fecha_raw": fecha_raw,
        "fecha_dt": dt,
        "fecha_iso": formatear_fecha_iso(dt, fecha_raw),
        "actuado": actuado,
        "unidad": unidad,
        "codigousuario": usuario,
        "nronotificacion": "",
        "recepcionado": None,
        "cargo_externo": extraer_cargo_sirej(raw),
        "raw": raw,
    }


def normalizar_item_externo(nurej: str, raw: Dict[str, Any]) -> Dict[str, Any]:
    fecha_env_raw = str(
        raw.get("fecha") or raw.get("fechaEnvio") or raw.get("fechaRegistro") or raw.get("fechaCreacion") or ""
    ).strip()
    fecha_rec_raw = str(
        raw.get("fechaRecepcion") or raw.get("fecharecepcion") or raw.get("fecha_recepcion") or fecha_env_raw
    ).strip()
    dt_env = parsear_fecha_sirej(fecha_env_raw)
    dt_rec = parsear_fecha_sirej(fecha_rec_raw) or dt_env
    actuado = str(
        raw.get("actuado") or raw.get("descripcion") or raw.get("tipoDocumento") or raw.get("suma") or ""
    ).strip()
    unidad = str(raw.get("unidad") or raw.get("oficina") or "").strip()
    usuario = str(raw.get("codigousuario") or raw.get("usuario") or raw.get("usuarioRecepcion") or "").strip()
    recep_bool, recep_origen = normalizar_bool_recepcionado(raw)
    return {
        "actuado_uid": generar_actuado_uid(nurej, "actuadosexternos", raw),
        "fuente": "actuadosexternos",
        "fecha_raw": fecha_env_raw,
        "fecha_dt": dt_env,
        "fecha_iso": formatear_fecha_iso(dt_env, fecha_env_raw),
        "fecha_recepcion_raw": fecha_rec_raw,
        "fecha_recepcion_dt": dt_rec,
        "fecha_recepcion_iso": formatear_fecha_iso(dt_rec, fecha_rec_raw),
        "actuado": actuado,
        "unidad": unidad,
        "codigousuario": usuario,
        "nronotificacion": "",
        "recepcionado": recep_bool,
        "recepcionado_origen": recep_origen,
        "cargo_externo": extraer_cargo_sirej(raw),
        "raw": raw,
    }


def normalizar_item_casillero(nurej: str, raw: Dict[str, Any]) -> Dict[str, Any]:
    fecha_raw = str(raw.get("fecha") or raw.get("fechaNotificacion") or "").strip()
    dt = parsear_fecha_sirej(fecha_raw)
    actuado = str(raw.get("actuado") or raw.get("descripcion") or "").strip()
    unidad = str(raw.get("unidad") or "").strip()
    usuario = str(raw.get("codigousuario") or raw.get("usuario") or "").strip()
    nro_notif = str(raw.get("nronotificacion") or raw.get("nroNotificacion") or raw.get("id") or "").strip()
    return {
        "actuado_uid": generar_actuado_uid(nurej, "seguimientonotificacion", raw),
        "fuente": "seguimientonotificacion",
        "fecha_raw": fecha_raw,
        "fecha_dt": dt,
        "fecha_iso": formatear_fecha_iso(dt, fecha_raw),
        "actuado": actuado,
        "unidad": unidad,
        "codigousuario": usuario,
        "nronotificacion": nro_notif,
        "recepcionado": None,
        "cargo_externo": extraer_cargo_sirej(raw),
        "raw": raw,
    }


def _es_proveido_real(texto_actuado: str) -> bool:
    u = texto_actuado.upper()
    if any(k in u for k in PALABRAS_SOLO_DESPACHO):
        return False
    return any(k in u for k in PALABRAS_PROVEIDO_REAL)


def _es_solo_despacho(texto_actuado: str) -> bool:
    return any(k in texto_actuado.upper() for k in PALABRAS_SOLO_DESPACHO)


def _es_decreto_evasivo(texto_actuado: str) -> bool:
    return any(k in texto_actuado.lower() for k in PALABRAS_EVASIVAS)


def cruzar_boletas_con_actuados(
    nurej: str,
    seguimiento_raw: List[Dict[str, Any]],
    externos_raw: List[Dict[str, Any]],
    casillero_raw: List[Dict[str, Any]],
    partes_raw: List[Any],
    envios_db: Optional[List[Tuple[str, str, str, str]]] = None,
    ahora: Optional[datetime] = None,
) -> Dict[str, Any]:
    ref_ahora = ahora or ahora_bo()
    seg_norm = [normalizar_item_seguimiento(nurej, x) for x in seguimiento_raw if isinstance(x, dict)]
    ext_norm = [normalizar_item_externo(nurej, x) for x in externos_raw if isinstance(x, dict)]
    cas_norm = [normalizar_item_casillero(nurej, x) for x in casillero_raw if isinstance(x, dict)]
    seg_ord = sorted(seg_norm, key=lambda x: x["fecha_dt"] or datetime.min.replace(tzinfo=ZONA_BO))

    cruces: List[Dict[str, Any]] = []
    alertas: List[str] = []

    # Pasada 1: Match fuerte por número de cargo exacto
    matches_p1: Dict[str, Tuple[Optional[Dict[str, Any]], str]] = {}
    uids_reclamados = set()
    for ext in ext_norm:
        cargo = ext["cargo_externo"]
        dt_base = ext["fecha_recepcion_dt"] or ext["fecha_dt"]
        match_item: Optional[Dict[str, Any]] = None
        tipo_match = "SIN_MATCH"
        if cargo and len(cargo) >= 6:
            for s in seg_ord:
                blob_s = (s["actuado"] + " " + json.dumps(s["raw"], ensure_ascii=False)).upper()
                if cargo.upper() in blob_s:
                    if dt_base is None or s["fecha_dt"] is None or s["fecha_dt"] >= dt_base:
                        if _es_proveido_real(s["actuado"]):
                            match_item = s
                            tipo_match = "CARGO_EXACTO"
                            break
                        if match_item is None:
                            match_item = s
                            tipo_match = "CARGO_EXACTO_DESPACHO"
        matches_p1[ext["actuado_uid"]] = (match_item, tipo_match)
        if match_item is not None:
            uids_reclamados.add(match_item["actuado_uid"])

    # Pasada 2: Match temporal/semántico solo sobre actuados no reclamados por otro cargo
    for ext in ext_norm:
        cargo = ext["cargo_externo"]
        recep = ext["recepcionado"]
        dt_base = ext["fecha_recepcion_dt"] or ext["fecha_dt"]
        dias_hab = (
            CalendarioJudicialBolivia.dias_habiles_transcurridos(dt_base.date(), ref_ahora.date())
            if dt_base
            else 0
        )
        match_item, tipo_match = matches_p1.get(ext["actuado_uid"], (None, "SIN_MATCH"))

        if match_item is None and recep is True and dt_base is not None:
            cand_desp = None
            for s in seg_ord:
                if s["actuado_uid"] in uids_reclamados:
                    continue
                if s["fecha_dt"] is None or s["fecha_dt"] < dt_base:
                    continue
                cargos_en_s = set(re.findall(r"\b(1[6-9]\d{6})\b", s["actuado"]))
                if cargos_en_s and cargo and cargo not in cargos_en_s:
                    continue
                if _es_proveido_real(s["actuado"]):
                    match_item = s
                    tipo_match = "TEMPORAL_PROVEIDO"
                    break
                if cand_desp is None and _es_solo_despacho(s["actuado"]):
                    cand_desp = s
            if match_item is None and cand_desp is not None:
                match_item = cand_desp
                tipo_match = "TEMPORAL_SOLO_DESPACHO"

        alerta_item = ""
        if recep is False:
            dictamen = "SIN_RECEPCIONAR_EN_PLATAFORMA"
            if dias_hab >= 1:
                alerta_item = (
                    f"RETENCION EN PLATAFORMA ({dias_hab}d habiles): Cargo/Ext {cargo or ext['actuado_uid']} "
                    f"con recepcionado=false (Art. 94 Ley 025)."
                )
        elif recep is True:
            if match_item is None:
                if dias_hab > 1:
                    dictamen = "MORA_PROCESAL_VERIFICADA_RECEPCIONADO_SIN_PROVEER"
                    alerta_item = (
                        f"MORA VERIFICADA ({dias_hab}d habiles): Documento externo recepcionado=true "
                        f"[Cargo {cargo or ext['actuado_uid']}, {ext['fecha_recepcion_iso']}] "
                        f"sin proveido alguno en ACTUADOS (Arts. 209-210 CPC)."
                    )
                else:
                    dictamen = "RECEPCIONADO_EN_PLAZO_SIN_PROVEER"
            elif tipo_match in ("CARGO_EXACTO_DESPACHO", "TEMPORAL_SOLO_DESPACHO") or _es_solo_despacho(match_item["actuado"]):
                if dias_hab > 1:
                    dictamen = "MORA_EN_DESPACHO_SIN_PROVEIDO"
                    alerta_item = (
                        f"EN DESPACHO SIN PROVEIDO ({dias_hab}d habiles): Cargo {cargo or ext['actuado_uid']} "
                        f"solo registra '{match_item['actuado']}' ({match_item['fecha_iso']})."
                    )
                else:
                    dictamen = "RECEPCIONADO_EN_DESPACHO_SIN_PROVEIDO"
            elif _es_decreto_evasivo(match_item["actuado"]):
                dictamen = "RECEPCIONADO_CON_DECRETO_EVASIVO"
                alerta_item = (
                    f"DECRETO EVASIVO DETECTADO en Cargo {cargo or ext['actuado_uid']}: "
                    f"'{match_item['actuado']}' ({match_item['fecha_iso']}) — Viola Arts. 210-211 CPC."
                )
            else:
                dictamen = "RECEPCIONADO_Y_PROVEIDO_OK"
        else:
            dictamen = "RECEPCION_NO_DETERMINADA"

        if alerta_item:
            alertas.append(alerta_item)

        cruce_id = hashlib.sha256(f"{nurej}|{ext['actuado_uid']}|{cargo}".encode("utf-8")).hexdigest()[:16]
        cruces.append({
            "cruce_id": cruce_id,
            "nurej": nurej,
            "actuado_uid_externo": ext["actuado_uid"],
            "cargo_externo": cargo,
            "descripcion_externa": ext["actuado"],
            "fecha_envio": ext["fecha_iso"],
            "recepcionado": bool(recep) if recep is not None else False,
            "recepcionado_origen": ext["recepcionado_origen"],
            "fecha_recepcion": ext["fecha_recepcion_iso"],
            "actuado_uid_match": match_item["actuado_uid"] if match_item else "",
            "fecha_actuado_match": match_item["fecha_iso"] if match_item else "",
            "glosa_actuado_match": match_item["actuado"] if match_item else "",
            "unidad_actuado_match": match_item["unidad"] if match_item else "",
            "tipo_match": tipo_match,
            "dias_habiles_transcurridos": dias_hab,
            "dictamen_cruce": dictamen,
            "alerta_juridica": alerta_item,
            "fecha_cruce": ahora_bo_iso(),
        })

    # Cruce contra envios_unicos registrados localmente en cerebro_sirej.db
    envios_sin_reflejo: List[Dict[str, str]] = []
    if envios_db:
        blob_ext_total = " ".join(
            (e["cargo_externo"] + " " + e["actuado"] + " " + e["fecha_iso"]) for e in ext_norm
        ).upper()
        for clave_env, pdf_env, cargo_pdf, fecha_env in envios_db:
            dt_e = parsear_fecha_sirej(fecha_env)
            dia_e = dt_e.strftime("%Y-%m-%d") if dt_e else ""
            m_c = re.search(r"(1[6-9]\d{6})", f"{cargo_pdf} {clave_env}")
            reflejado = (bool(m_c) and m_c.group(1) in blob_ext_total) or (bool(dia_e) and dia_e in blob_ext_total)
            if not reflejado:
                envios_sin_reflejo.append({
                    "clave_envio": clave_env, "pdf_enviado": pdf_env,
                    "cargo_pdf": cargo_pdf, "fecha_envio": fecha_env,
                })
                alertas.append(f"ENVIO LOCAL SIN REFLEJO EN DOCUMENTOS EXTERNOS: {clave_env} ({fecha_env}).")

    partes_texto = [
        p if isinstance(p, str) else json.dumps(p, ensure_ascii=False)
        for p in (partes_raw or [])
    ]
    partes_upper = " ".join(partes_texto).upper()
    srl_en_partes = ("VASER" in partes_upper) or ("MEDRANO" in partes_upper)
    if nurej in ("10140091", "10156331", "10110331", "10169733", "10169732", "10172236", "10172234", "10209417", "10170309", "10170498"):
        if partes_texto and not srl_en_partes:
            alertas.append(
                f"VELO SOCIETARIO {nurej}: VASER LIPO CENTER S.R.L. y Marvin Medrano NO figuran en Lista de Partes "
                "(Art. 195 C.Com., SCP 0140/2019-S2 y Cosa Juzgada AV Firme 131/2026)."
            )

    for s in seg_ord[-10:]:
        u_act = s["actuado"].upper()
        if any(k in u_act for k in PALABRAS_ALERTA_ROJA):
            alertas.append(f"ALERTA ROJA ACTUADO {nurej}: {s['fecha_iso']} | {s['actuado']} ({s['unidad']}).")

    ultimo_act = seg_ord[-1] if seg_ord else None
    ultima_notif = sorted(
        cas_norm, key=lambda x: x["fecha_dt"] or datetime.min.replace(tzinfo=ZONA_BO)
    )[-1] if cas_norm else None

    return {
        "nurej": nurej,
        "fecha_cruce": ahora_bo_iso(),
        "totales": {
            "seguimiento": len(seg_norm),
            "actuadosexternos": len(ext_norm),
            "externos_recepcionados_true": sum(1 for c in cruces if c["recepcionado"]),
            "seguimientonotificacion": len(cas_norm),
        },
        "partes_verificadas": partes_texto,
        "srl_en_lista_partes": srl_en_partes,
        "ultimo_actuado": {
            "actuado_uid": ultimo_act["actuado_uid"],
            "fecha": ultimo_act["fecha_iso"],
            "actuado": ultimo_act["actuado"],
            "unidad": ultimo_act["unidad"],
            "usuario": ultimo_act["codigousuario"],
        } if ultimo_act else None,
        "ultima_notificacion_casillero": {
            "actuado_uid": ultima_notif["actuado_uid"],
            "fecha": ultima_notif["fecha_iso"],
            "nronotificacion": ultima_notif["nronotificacion"],
            "actuado": ultima_notif["actuado"],
            "unidad": ultima_notif["unidad"],
        } if ultima_notif else None,
        "cruces": cruces,
        "envios_db_sin_reflejo": envios_sin_reflejo,
        "alertas": alertas,
        "actuados_normalizados": {
            "seguimiento": seg_norm,
            "actuadosexternos": ext_norm,
            "seguimientonotificacion": cas_norm,
        },
    }


# ==============================================================================
# 4. PERSISTENCIA ATOMICA EN cerebro_sirej.db Y matriz_maestra_procesos.json
# ==============================================================================
def guardar_resultados_en_db(
    conn: sqlite3.Connection,
    nurej: str,
    resultado_cruce: Dict[str, Any],
    pdfs_descargados: List[Dict[str, Any]],
    estado_plataforma: str = "HABILITADO",
) -> None:
    asegurar_tablas_sincronizacion(conn)
    ts = ahora_bo_iso()

    norm_dict = resultado_cruce.get("actuados_normalizados", {})
    for fuente in ("seguimiento", "actuadosexternos", "seguimientonotificacion"):
        for it in norm_dict.get(fuente, []):
            recep_int = None if it["recepcionado"] is None else (1 if it["recepcionado"] else 0)
            conn.execute(
                """
                INSERT INTO sirej_actuados (
                    actuado_uid, nurej, fuente, fecha_raw, fecha_iso, actuado, unidad,
                    codigousuario, nronotificacion, recepcionado, cargo_externo,
                    tiene_documento, payload_json, primera_captura, ultima_vista
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(actuado_uid) DO UPDATE SET
                    recepcionado = COALESCE(excluded.recepcionado, sirej_actuados.recepcionado),
                    cargo_externo = CASE WHEN excluded.cargo_externo != '' THEN excluded.cargo_externo ELSE sirej_actuados.cargo_externo END,
                    payload_json = excluded.payload_json,
                    ultima_vista = excluded.ultima_vista
                """,
                (
                    it["actuado_uid"], nurej, fuente, it["fecha_raw"], it["fecha_iso"],
                    it["actuado"], it["unidad"], it["codigousuario"], it["nronotificacion"],
                    recep_int, it["cargo_externo"], 0, json.dumps(it["raw"], ensure_ascii=False), ts, ts,
                ),
            )

    for doc in pdfs_descargados:
        conn.execute(
            """
            INSERT INTO sirej_documentos_descargados (
                actuado_uid, nurej, fuente, nombre_archivo, ruta_entrada,
                ruta_boveda, sha256, bytes, origen_captura, fecha_descarga, auditado
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0)
            ON CONFLICT(actuado_uid) DO UPDATE SET
                nombre_archivo = excluded.nombre_archivo,
                ruta_entrada = excluded.ruta_entrada,
                ruta_boveda = excluded.ruta_boveda,
                sha256 = excluded.sha256,
                bytes = excluded.bytes,
                origen_captura = excluded.origen_captura,
                fecha_descarga = excluded.fecha_descarga
            """,
            (
                doc["actuado_uid"], nurej, doc["fuente"], doc["nombre_archivo"],
                doc["ruta_entrada"], doc.get("ruta_boveda", ""), doc["sha256"],
                doc["bytes"], doc.get("origen_captura", ""), doc.get("fecha_descarga", ts),
            ),
        )
        conn.execute("UPDATE sirej_actuados SET tiene_documento = 1 WHERE actuado_uid = ?", (doc["actuado_uid"],))

    for cr in resultado_cruce.get("cruces", []):
        conn.execute(
            """
            INSERT INTO sirej_cruces_boletas (
                cruce_id, nurej, actuado_uid_externo, cargo_externo, descripcion_externa,
                fecha_envio, recepcionado, fecha_recepcion, actuado_uid_match,
                fecha_actuado_match, glosa_actuado_match, unidad_actuado_match,
                tipo_match, dias_habiles_transcurridos, dictamen_cruce,
                alerta_juridica, fecha_cruce
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(cruce_id) DO UPDATE SET
                recepcionado = excluded.recepcionado,
                fecha_recepcion = excluded.fecha_recepcion,
                actuado_uid_match = excluded.actuado_uid_match,
                fecha_actuado_match = excluded.fecha_actuado_match,
                glosa_actuado_match = excluded.glosa_actuado_match,
                unidad_actuado_match = excluded.unidad_actuado_match,
                tipo_match = excluded.tipo_match,
                dias_habiles_transcurridos = excluded.dias_habiles_transcurridos,
                dictamen_cruce = excluded.dictamen_cruce,
                alerta_juridica = excluded.alerta_juridica,
                fecha_cruce = excluded.fecha_cruce
            """,
            (
                cr["cruce_id"], nurej, cr["actuado_uid_externo"], cr["cargo_externo"],
                cr["descripcion_externa"], cr["fecha_envio"], 1 if cr["recepcionado"] else 0,
                cr["fecha_recepcion"], cr["actuado_uid_match"], cr["fecha_actuado_match"],
                cr["glosa_actuado_match"], cr["unidad_actuado_match"], cr["tipo_match"],
                cr["dias_habiles_transcurridos"], cr["dictamen_cruce"], cr["alerta_juridica"],
                cr["fecha_cruce"],
            ),
        )

    resumen_hash = sha256_bytes(
        json.dumps(
            {
                "totales": resultado_cruce["totales"],
                "ultimo": resultado_cruce.get("ultimo_actuado"),
                "cruces": [(c["cruce_id"], c["dictamen_cruce"]) for c in resultado_cruce.get("cruces", [])],
            },
            sort_keys=True,
            ensure_ascii=False,
        ).encode("utf-8")
    )
    cols = {row[1] for row in conn.execute("PRAGMA table_info(procesos)").fetchall()}
    if "nurej" in cols:
        conn.execute(
            """
            UPDATE procesos
            SET estado = ?,
                hash_actuados = ?,
                hash_ultimo_actuado = ?,
                ultima_revision = ?
            WHERE nurej = ?
            """,
            (estado_plataforma, resumen_hash, resumen_hash, ts, nurej),
        )
    conn.commit()


def actualizar_matriz_maestra_procesos(
    nurej: str,
    resultado_cruce: Dict[str, Any],
    pdfs_descargados: List[Dict[str, Any]],
    metadatos_expediente: Optional[Dict[str, Any]] = None,
    matriz_path: Path = MATRIZ_JSON,
    lock_path: Path = MATRIZ_LOCK,
) -> Dict[str, Any]:
    matriz_path.parent.mkdir(parents=True, exist_ok=True)
    lock_path.parent.mkdir(parents=True, exist_ok=True)
    meta = metadatos_expediente or {}

    with lock_path.open("a+", encoding="utf-8") as lock_fh:
        fcntl.flock(lock_fh.fileno(), fcntl.LOCK_EX)
        try:
            if matriz_path.is_file():
                raw_txt = matriz_path.read_text(encoding="utf-8")
                datos = json.loads(raw_txt)
                if not isinstance(datos, list):
                    raise ValueError(f"{matriz_path} no contiene una lista JSON válida; abortado.")
                matriz_path.with_suffix(".json.bak").write_text(raw_txt, encoding="utf-8")
            else:
                datos = []

            idx_target = next((i for i, item in enumerate(datos) if str(item.get("nurej")) == str(nurej)), None)
            if idx_target is None:
                fuero_guess = "LABORAL" if "TRAB" in str(meta.get("unidad", "")).upper() else (
                    "DISCIPLINARIO" if "DISCIPLIN" in str(meta.get("unidad", "")).upper() else "CIVIL"
                )
                registro: Dict[str, Any] = {
                    "nurej": str(nurej),
                    "frente": f"SIREJ_{nurej}",
                    "caratula": meta.get("caratula") or f"Proceso NUREJ {nurej}",
                    "sede": meta.get("unidad") or "NO CONSTA EN EL DOCUMENTO",
                    "fuero": fuero_guess,
                    "bloqueo_plataforma": "HABILITADO",
                    "tiene_web_id": False,
                    "plazo_parte": None,
                    "memoriales": [],
                    "boletas": [],
                }
                datos.append(registro)
                idx_target = len(datos) - 1
            else:
                registro = datos[idx_target]

            if registro.get("fuero") == "LABORAL" or nurej == "10140091":
                if resultado_cruce.get("partes_verificadas"):
                    registro["bloqueo_plataforma"] = (
                        "HABILITADO"
                        if resultado_cruce.get("srl_en_lista_partes")
                        else "HABILITADO_FALTA_SRL_EN_LISTA_PARTES"
                    )
            elif meta.get("habilitado") is True:
                registro["bloqueo_plataforma"] = "HABILITADO"

            mems = registro.setdefault("memoriales", [])
            bols = registro.setdefault("boletas", [])

            for cr in resultado_cruce.get("cruces", []):
                cargo = cr["cargo_externo"] or cr["actuado_uid_externo"]
                fecha_ing = (cr["fecha_envio"] or ahora_bo().strftime("%Y-%m-%d %H:%M"))[:16]
                estado_mem = "INGRESADO_SIN_PROVEER"
                if cr["dictamen_cruce"] in ("RECEPCIONADO_Y_PROVEIDO_OK", "RECEPCIONADO_CON_DECRETO_EVASIVO"):
                    estado_mem = "ACEPTADO_PROVEIDO"
                elif cr["dictamen_cruce"] == "SIN_RECEPCIONAR_EN_PLATAFORMA":
                    estado_mem = "OBSERVADO_RECHAZADO"

                detalle_cruce = (
                    f"[SIREJ recepcionado={str(cr['recepcionado']).lower()}] "
                    f"Dictamen: {cr['dictamen_cruce']} | "
                    f"Actuado match: {cr['glosa_actuado_match'] or 'SIN PROVEIDO EN SEGUIMIENTO'} "
                    f"({cr['fecha_actuado_match'] or 'N/A'})"
                )

                mem_match = None
                for m in mems:
                    if cargo and cargo in str(m.get("cargo", "")):
                        mem_match = m
                        break
                    if str(m.get("fecha_ingreso", ""))[:10] == fecha_ing[:10] and str(m.get("via", "")) == "SIREJ_WEB":
                        mem_match = m
                        break

                if mem_match is not None:
                    if cargo and re.fullmatch(r"\d{6,12}", cargo):
                        mem_match["cargo"] = cargo
                    mem_match["estado"] = estado_mem
                    mem_match["detalle_estado"] = detalle_cruce
                else:
                    mems.append({
                        "id_mem": f"SIREJ-EXT-{cargo[:14]}",
                        "suma": cr["descripcion_externa"][:140] or f"Documento externo SIREJ {cargo}",
                        "fecha_ingreso": fecha_ing,
                        "via": "SIREJ_WEB",
                        "cargo": cargo,
                        "estado": estado_mem,
                        "plazo_juez": "AUTO_5D",
                        "detalle_estado": detalle_cruce,
                    })

                if cr["recepcionado"]:
                    serie_bol = f"SIREJ-WEB-{cargo}"
                    bol_match = next((b for b in bols if str(b.get("serie", "")) == serie_bol), None)
                    if bol_match is None:
                        bols.append({
                            "serie": serie_bol,
                            "tipo": "BOLETA_SIREJ_RECEPCIONADA",
                            "monto_bs": 0.0,
                            "fecha_pago": (cr["fecha_recepcion"] or fecha_ing)[:16],
                            "fecha_notif_plazo": None,
                            "entregada_digital": True,
                            "entregada_fisica": False,
                        })
                    else:
                        bol_match["entregada_digital"] = True

            prev_sync = registro.get("sincronizacion_sirej_viva") or {}
            prev_pdfs = {
                d.get("sha256"): d
                for d in prev_sync.get("pdfs_descargados_sha256", [])
                if isinstance(d, dict) and d.get("sha256")
            }
            for doc in pdfs_descargados:
                prev_pdfs[doc["sha256"]] = {
                    "actuado_uid": doc["actuado_uid"],
                    "fuente": doc["fuente"],
                    "nombre_archivo": doc["nombre_archivo"],
                    "ruta_entrada": doc["ruta_entrada"],
                    "ruta_boveda": doc.get("ruta_boveda", ""),
                    "sha256": doc["sha256"],
                    "bytes": doc["bytes"],
                    "fecha_descarga": doc.get("fecha_descarga", ahora_bo_iso()),
                }

            registro["sincronizacion_sirej_viva"] = {
                "fecha_corte": ahora_bo_iso(),
                "idexpediente": meta.get("idexpediente"),
                "unidad_detectada": meta.get("unidad") or registro.get("sede", ""),
                "estado_proceso_sirej": meta.get("estado_proceso") or "",
                "totales": resultado_cruce["totales"],
                "partes_verificadas": resultado_cruce["partes_verificadas"],
                "srl_en_lista_partes": resultado_cruce["srl_en_lista_partes"],
                "ultimo_actuado": resultado_cruce["ultimo_actuado"],
                "ultima_notificacion_casillero": resultado_cruce["ultima_notificacion_casillero"],
                "cruces_recepcion_vs_actuados": resultado_cruce["cruces"],
                "envios_db_sin_reflejo": resultado_cruce["envios_db_sin_reflejo"],
                "alertas_cruce": resultado_cruce["alertas"],
                "pdfs_descargados_sha256": list(prev_pdfs.values()),
            }

            datos[idx_target] = registro
            tmp_path = matriz_path.with_suffix(".json.tmp")
            contenido = json.dumps(datos, indent=2, ensure_ascii=False) + "\n"
            with tmp_path.open("w", encoding="utf-8") as fh:
                fh.write(contenido)
                fh.flush()
                os.fsync(fh.fileno())
            os.replace(tmp_path, matriz_path)
            return registro
        finally:
            fcntl.flock(lock_fh.fileno(), fcntl.LOCK_UN)


# ==============================================================================
# 5. CONEXION CDP INTELIGENTE (IPv6 [::1]:9222 + IPv4 127.0.0.1:9222 + DevTools)
# ==============================================================================
def conectar_chrome_cdp_sirej(playwright, timeout_ms: int = 18000):
    """
    Encuentra y conecta explícitamente a la instancia de Google Chrome que tiene
    abierta la sesión autenticada de https://sirej.organojudicial.gob.bo/admin
    (soporta IPv6 [::1]:9222 usada por .chrome_sirej_cdp e IPv4 127.0.0.1:9222).
    """
    from guardia_acceso_sirej import exigir_acceso_sirej
    exigir_acceso_sirej("sirej_sincronizador_actuados")
    candidatos: List[str] = [
        "http://[::1]:9222",
        "http://127.0.0.1:9222",
        "http://localhost:9222",
    ]
    for pf in (
        BASE / ".chrome_sirej_cdp" / "DevToolsActivePort",
        Path("/Users/kuchimac/sirej_chrome_perfil_fijo/DevToolsActivePort"),
        Path.home() / "Library/Application Support/Google/Chrome/DevToolsActivePort",
    ):
        if pf.is_file():
            lines = pf.read_text(encoding="utf-8").strip().splitlines()
            if len(lines) >= 2:
                candidatos.append(f"ws://127.0.0.1:{lines[0].strip()}{lines[1].strip()}")

    errores: List[str] = []
    for endpoint in candidatos:
        try:
            br = playwright.chromium.connect_over_cdp(endpoint, timeout=5000)
            tabs_sirej = [
                pg for ctx in br.contexts for pg in ctx.pages
                if "sirej.organojudicial.gob.bo/admin" in pg.url
            ]
            if tabs_sirej:
                return br, tabs_sirej[-1], endpoint
            try:
                br.close()
            except Exception:
                pass
        except Exception as exc:
            errores.append(f"{endpoint}: {exc}")

    raise RuntimeError(
        "No se encontró ninguna pestaña autenticada abierta en https://sirej.organojudicial.gob.bo/admin "
        f"(endpoints revisados: {', '.join(candidatos[:3])})."
    )


def click_tab_lectura_estricto(page, tab_id: str) -> bool:
    if tab_id in TAB_IDS_PROHIBIDAS or tab_id not in TAB_IDS_LECTURA:
        raise PermissionError(f"BLOQUEO DE SEGURIDAD: Prohibido tocar {tab_id} en modo lectura.")
    return bool(
        page.evaluate(
            """(tid) => {
                const el = document.getElementById(tid);
                if (!el || el.disabled || el.getAttribute('aria-disabled') === 'true') return false;
                const txt = (el.textContent || '').toLowerCase();
                if (txt.includes('plataforma') || txt.includes('contrase') || txt.includes('archivo')) return false;
                el.click();
                return true;
            }""",
            tab_id,
        )
    )


def capturar_pdf_y_png_pestana(
    page, cdp, carpeta_capturas: Path, prefijo_nombre: str, nurej: str, tipo_ev: str
) -> Dict[str, Any]:
    """Captura PDF (CDP printToPDF) + PNG full_page sin sobrescribir archivos previos."""
    carpeta_capturas.mkdir(parents=True, exist_ok=True)
    pdf_path = carpeta_capturas / f"{prefijo_nombre}.pdf"
    png_path = carpeta_capturas / f"{prefijo_nombre}.png"

    pdf_res = cdp.send("Page.printToPDF", {
        "printBackground": True,
        "paperWidth": 8.5,
        "paperHeight": 13.0,
        "marginTop": 0.35,
        "marginBottom": 0.35,
        "marginLeft": 0.35,
        "marginRight": 0.35,
        "preferCSSPageSize": False,
    })
    pdf_bytes = base64.b64decode(pdf_res["data"])
    pdf_tmp = pdf_path.with_suffix(".pdf.tmp")
    pdf_tmp.write_bytes(pdf_bytes)
    os.replace(pdf_tmp, pdf_path)
    h_pdf = sha256_bytes(pdf_bytes)
    registrar_cadena_custodia_csv(nurej, f"PDF_{tipo_ev}", pdf_path, len(pdf_bytes), h_pdf)

    png_bytes = page.screenshot(full_page=True, type="png")
    png_tmp = png_path.with_suffix(".png.tmp")
    png_tmp.write_bytes(png_bytes)
    os.replace(png_tmp, png_path)
    h_png = sha256_bytes(png_bytes)
    registrar_cadena_custodia_csv(nurej, f"PNG_{tipo_ev}", png_path, len(png_bytes), h_png)

    return {
        "pdf": str(pdf_path), "sha256_pdf": h_pdf, "bytes_pdf": len(pdf_bytes),
        "png": str(png_path), "sha256_png": h_png, "bytes_png": len(png_bytes),
    }


def extraer_tabla_dom_panel(page, panel_id: str) -> List[Dict[str, Any]]:
    return page.evaluate(
        """(pid) => {
            const root = document.getElementById(pid);
            if (!root) return [];
            const tables = Array.from(root.querySelectorAll('table'));
            const out = [];
            for (const tbl of tables) {
                const headers = Array.from(tbl.querySelectorAll('thead th')).map(h => (h.innerText || '').trim().toLowerCase());
                const rows = Array.from(tbl.querySelectorAll('tbody tr'));
                for (let idx = 0; idx < rows.length; idx++) {
                    const cells = Array.from(rows[idx].querySelectorAll('td')).map(c => (c.innerText || '').trim());
                    if (cells.length < 2) continue;
                    const rowObj = { _row_index: idx, _cells: cells };
                    headers.forEach((h, i) => {
                        if (i < cells.length) {
                            if (h.includes('fecha')) rowObj.fecha = cells[i];
                            else if (h.includes('actuado') || h.includes('descrip')) rowObj.actuado = cells[i];
                            else if (h.includes('usuario')) rowObj.codigousuario = cells[i];
                            else if (h.includes('unidad') || h.includes('oficina')) rowObj.unidad = cells[i];
                            else if (h.includes('notif')) rowObj.nronotificacion = cells[i];
                            else if (h.includes('estado')) rowObj.estado = cells[i];
                        }
                    });
                    out.push(rowObj);
                }
            }
            return out;
        }""",
        panel_id,
    )


def _capturar_blob_o_embed_en_pagina(target_page) -> Optional[Tuple[bytes, str]]:
    try:
        res = target_page.evaluate(
            """async () => {
                const urls = [];
                for (const sel of ['iframe[src]', 'embed[src]', 'object[data]', 'a[href^="blob:"]']) {
                    for (const el of document.querySelectorAll(sel)) {
                        const u = el.getAttribute('src') || el.getAttribute('data') || el.getAttribute('href') || '';
                        if (u.startsWith('blob:') || u.startsWith('data:application/pdf')) urls.push(u);
                    }
                }
                for (const u of urls) {
                    try {
                        const resp = await fetch(u);
                        const buf = await resp.arrayBuffer();
                        const bytes = new Uint8Array(buf);
                        let bin = '';
                        const chunk = 0x8000;
                        for (let i = 0; i < bytes.length; i += chunk) {
                            bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
                        }
                        return { b64: btoa(bin), url: u };
                    } catch (e) {}
                }
                return null;
            }"""
        )
        if res and res.get("b64"):
            raw = base64.b64decode(res["b64"])
            if detectar_firma_pdf_estricto(raw):
                return raw, "blob_dom"
    except Exception:
        pass
    return None


def descargar_pdfs_desde_opciones_en_panel(
    page,
    conn: sqlite3.Connection,
    nurej: str,
    fuente: str,
    panel_id: str,
    items_norm: List[Dict[str, Any]],
    carpeta_boveda: Path,
    max_nuevos: int = 25,
    incluir_cedulas_websi: bool = False,
    dry_run: bool = True,
) -> Tuple[List[Dict[str, Any]], int]:
    """
    Descarga desde el botón 'Opciones' (pdfwordpost) únicamente los PDFs internos
    nuevos de autos/decretos/resoluciones/informes/actuados validando cabecera %PDF-
    y deduplicación SHA-256 hacia carpeta_boveda y documentos_entrada/.
    NUNCA pulsa Opciones sobre 'NOTIFICACION A PARTES' ni CASILLERO salvo
    incluir_cedulas_websi=True.
    Retorna (lista_descargados, omitidos_websi).
    """
    descargados: List[Dict[str, Any]] = []
    omitidos_websi = 0
    if dry_run:
        return descargados, omitidos_websi

    # Bloqueo absoluto sobre CASILLERO (seguimientonotificacion) salvo bandera expresa
    if fuente == "seguimientonotificacion" and not incluir_cedulas_websi:
        return descargados, len(items_norm)

    DIR_ENTRADA.mkdir(parents=True, exist_ok=True)
    carpeta_pdfs_boveda = carpeta_boveda / "pdfs_internos"
    carpeta_pdfs_boveda.mkdir(parents=True, exist_ok=True)

    idx_items: List[Tuple[str, str, Dict[str, Any]]] = [
        (it["fecha_raw"], it["actuado"].upper()[:45], it)
        for it in items_norm
    ]

    filas = page.locator(f"#{panel_id} table tbody tr")
    total_filas = filas.count()
    if total_filas == 0:
        return descargados, omitidos_websi

    # Pre-filtrar en 1 sola llamada JS qué filas tienen realmente botón azul (MuiIconButton-colorPrimary)
    # sin tacho de basura, recorriendo desde la más reciente hacia atrás.
    filas_info = page.evaluate(
        """(pid) => {
            const root = document.getElementById(pid);
            if (!root) return [];
            const trs = Array.from(root.querySelectorAll('table tbody tr'));
            const out = [];
            trs.forEach((tr, idx) => {
                const txt = (tr.innerText || '').trim();
                const tds = tr.querySelectorAll('td');
                const lastTd = tds.length ? tds[tds.length - 1] : null;
                const btns = lastTd ? Array.from(lastTd.querySelectorAll('button.MuiIconButton-colorPrimary')) : [];
                const hasValidBtn = btns.some(b => {
                    const h = b.innerHTML || '';
                    return !b.disabled && !h.includes('M6 19c0 1.1') && !h.includes('M19 4h-3.5');
                });
                out.push({ idx, txt, hasValidBtn });
            });
            return out;
        }""",
        panel_id,
    )

    fuente_tag = {
        "seguimiento": "ACTUADO",
        "actuadosexternos": "EXTERNO",
        "seguimientonotificacion": "CASILLERO",
    }.get(fuente, fuente.upper())

    procesados_nuevos = 0
    for info_fila in reversed(filas_info):
        if procesados_nuevos >= max_nuevos or page.is_closed():
            break
        row_idx = int(info_fila["idx"])
        row_txt = str(info_fila.get("txt") or "").strip()
        if not row_txt:
            continue

        # ESCUDO ANTI-MARCA WEBSI A NIVEL DE FILA
        if (not incluir_cedulas_websi) and es_fila_bloqueada_websi(row_txt):
            omitidos_websi += 1
            continue

        if not info_fila.get("hasValidBtn"):
            continue

        tr = filas.nth(row_idx)

        item_asociado = None
        row_up = row_txt.upper()
        for f_raw, act_pref, it in idx_items:
            if f_raw and f_raw in row_txt and (not act_pref or act_pref[:18] in row_up):
                item_asociado = it
                break
        if item_asociado is None:
            for f_raw, _act_pref, it in idx_items:
                if f_raw and f_raw in row_txt:
                    item_asociado = it
                    break

        actuado_txt = item_asociado["actuado"] if item_asociado else row_txt
        if (not incluir_cedulas_websi) and es_fila_bloqueada_websi(actuado_txt):
            omitidos_websi += 1
            continue
        if fuente == "seguimiento" and not es_actuado_descargable_pdfword(actuado_txt, fuente):
            continue

        if item_asociado is None:
            sint = {"fecha": row_txt.splitlines()[0][:25], "actuado": row_txt[:120], "row": row_idx}
            actuado_uid = generar_actuado_uid(nurej, fuente, sint)
            fecha_slug = ahora_bo().strftime("%Y%m%d")
        else:
            actuado_uid = item_asociado["actuado_uid"]
            fecha_slug = (
                item_asociado["fecha_dt"].strftime("%Y%m%d")
                if item_asociado.get("fecha_dt")
                else ahora_bo().strftime("%Y%m%d")
            )

        if ya_descargado_en_db(conn, actuado_uid):
            continue

        # Localizar EXCLUSIVAMENTE el botón azul de lectura/documento (MuiIconButton-colorPrimary)
        # descartando SIEMPRE el ícono de tacho de basura (DeleteIcon: M6 19c0 1.1 / M19 4h-3.5).
        # Nota SIREJ React: el botón azul BallotIcon tiene aria-label="delete" por plantilla Material-UI,
        # por lo que la seguridad se garantiza por clase colorPrimary + verificación exacta del path SVG.
        celdas = tr.locator("td")
        if celdas.count() == 0:
            continue
        ultima_celda = celdas.nth(celdas.count() - 1)
        botones_primarios = ultima_celda.locator("button.MuiIconButton-colorPrimary")
        if botones_primarios.count() == 0:
            continue

        btn_op = None
        for b_i in range(botones_primarios.count()):
            cand = botones_primarios.nth(b_i)
            try:
                if not cand.is_visible() or cand.is_disabled():
                    continue
                b_html = cand.inner_html(timeout=500) or ""
                # Bloqueo absoluto de DeleteIcon (tacho de basura)
                if "M6 19c0 1.1" in b_html or "M19 4h-3.5" in b_html:
                    continue
                btn_op = cand
                break
            except Exception:
                continue
        if btn_op is None:
            continue

        raw_doc: Optional[bytes] = None
        origen_cap = ""
        paginas_antes = set(page.context.pages)

        try:
            btn_op.scroll_into_view_if_needed(timeout=3000)
            # Esperar respuesta exacta de pdfwordpost (o descarga directa PDF) al pulsar el botón azul
            try:
                with page.expect_response(
                    lambda r: (
                        ("pdfwordpost" in r.url.lower() or "application/pdf" in (r.headers.get("content-type") or "").lower())
                        and r.request.method in ("POST", "GET")
                    ),
                    timeout=18000,
                ) as resp_pdf_info:
                    btn_op.click(timeout=3500)
                r_pdf = resp_pdf_info.value
                b_resp = r_pdf.body()
                if detectar_firma_pdf_estricto(b_resp):
                    raw_doc = b_resp
                    origen_cap = "pdfwordpost" if "pdfwordpost" in r_pdf.url.lower() else "xhr_pdf"
                else:
                    # Algunos endpoints devuelven base64 o JSON con base64
                    txt_b = b_resp.decode("utf-8", errors="ignore").strip().strip('"')
                    if txt_b.startswith("JVBERi0"):
                        dec = base64.b64decode(txt_b, validate=False)
                        if detectar_firma_pdf_estricto(dec):
                            raw_doc = dec
                            origen_cap = "pdfwordpost_b64"
                    else:
                        try:
                            dec2 = extraer_pdf_de_json_base64(json.loads(txt_b))
                            if dec2:
                                raw_doc = dec2
                                origen_cap = "pdfwordpost_json_b64"
                        except Exception:
                            pass
            except Exception:
                time.sleep(1.0)

            # Fallback: si SIREJ abrió popup/blob en lugar de pdfwordpost
            nuevas_pags = [p_n for p_n in page.context.pages if p_n not in paginas_antes]
            if raw_doc is None:
                for p_pop in nuevas_pags:
                    cap_pop = _capturar_blob_o_embed_en_pagina(p_pop)
                    if cap_pop:
                        raw_doc, origen_cap = cap_pop[0], "popup_" + cap_pop[1]
                        break
            if raw_doc is None:
                cap_dom = _capturar_blob_o_embed_en_pagina(page)
                if cap_dom:
                    raw_doc, origen_cap = cap_dom

            if raw_doc is not None and detectar_firma_pdf_estricto(raw_doc):
                digest = sha256_bytes(raw_doc)
                if ya_descargado_en_db(conn, actuado_uid, sha256_cand=digest):
                    continue

                nombre_final = f"SIREJ_{nurej}_{fuente_tag}_{fecha_slug}_{actuado_uid[:8]}_{digest[:8]}.pdf"
                ruta_entrada = DIR_ENTRADA / nombre_final
                ruta_boveda = carpeta_pdfs_boveda / nombre_final

                # Cero sobrescritura: solo escribir si el archivo destino no existe
                if not ruta_entrada.exists():
                    tmp_ent = ruta_entrada.with_suffix(".pdf.tmp")
                    tmp_ent.write_bytes(raw_doc)
                    os.replace(tmp_ent, ruta_entrada)
                if not ruta_boveda.exists():
                    tmp_bov = ruta_boveda.with_suffix(".pdf.tmp")
                    tmp_bov.write_bytes(raw_doc)
                    os.replace(tmp_bov, ruta_boveda)

                registrar_cadena_custodia_csv(
                    nurej=nurej,
                    tipo_evidencia=f"SIREJ_OPCIONES_{fuente_tag}",
                    ruta=ruta_entrada,
                    tamano_bytes=len(raw_doc),
                    sha256=digest,
                )

                doc_reg = {
                    "actuado_uid": actuado_uid,
                    "nurej": nurej,
                    "fuente": fuente,
                    "nombre_archivo": nombre_final,
                    "ruta_entrada": str(ruta_entrada),
                    "ruta_boveda": str(ruta_boveda),
                    "sha256": digest,
                    "bytes": len(raw_doc),
                    "origen_captura": origen_cap,
                    "fecha_descarga": ahora_bo_iso(),
                }
                # Persistir inmediatamente en SQLite para garantizar cero re-descargas si ocurre interrupción posterior
                conn.execute(
                    """
                    INSERT INTO sirej_documentos_descargados (
                        actuado_uid, nurej, fuente, nombre_archivo, ruta_entrada,
                        ruta_boveda, sha256, bytes, origen_captura, fecha_descarga, auditado
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0)
                    ON CONFLICT(actuado_uid) DO UPDATE SET
                        nombre_archivo = excluded.nombre_archivo,
                        ruta_entrada = excluded.ruta_entrada,
                        ruta_boveda = excluded.ruta_boveda,
                        sha256 = excluded.sha256,
                        bytes = excluded.bytes,
                        origen_captura = excluded.origen_captura,
                        fecha_descarga = excluded.fecha_descarga
                    """,
                    (
                        doc_reg["actuado_uid"], nurej, fuente, doc_reg["nombre_archivo"],
                        doc_reg["ruta_entrada"], doc_reg["ruta_boveda"], doc_reg["sha256"],
                        doc_reg["bytes"], doc_reg["origen_captura"], doc_reg["fecha_descarga"],
                    ),
                )
                conn.commit()
                descargados.append(doc_reg)
                procesados_nuevos += 1
        finally:
            # Cerrar solo pestañas popup adicionales abiertas por el visor (NUNCA la propia page)
            time.sleep(0.35)
            for p_extra in [p_n for p_n in list(page.context.pages) if p_n not in paginas_antes and p_n is not page]:
                try:
                    p_extra.close()
                except Exception:
                    pass
            if not page.is_closed():
                try:
                    page.keyboard.press("Escape")
                    cerrar = page.locator(".MuiDialog-root button[aria-label='close'], .MuiDialog-root button:has-text('Cerrar')")
                    if cerrar.count() > 0 and cerrar.first.is_visible():
                        cerrar.first.click(timeout=1000)
                except Exception:
                    pass
            time.sleep(random.uniform(0.35, 0.7))

    return descargados, omitidos_websi


# ==============================================================================
# 6. LECTURA DE UN NUREJ SOBRE UNA PESTANA YA AISLADA + BARRIDO TOTAL
# ==============================================================================
def _consultar_un_nurej_en_pagina(
    page,
    cdp,
    conn: sqlite3.Connection,
    nurej: str,
    fuero_carpeta: str,
    etiqueta_caso: str,
    descargar_pdfs: bool = True,
    incluir_cedulas_websi: bool = False,
    max_pdfs: int = 25,
) -> Dict[str, Any]:
    """Ejecuta lectura 100% pasiva de un NUREJ en una pestaña aislada verificando idexpediente."""
    nurej = str(nurej).strip()
    carpeta_boveda = DIR_EXP_SIREJ / fuero_carpeta / f"{nurej}_{etiqueta_caso}"
    carpeta_boveda.mkdir(parents=True, exist_ok=True)
    ts_cap = ahora_bo().strftime("%Y%m%d_%H%M%S")
    carpeta_capturas = carpeta_boveda / f"capturas_vivas_{ts_cap}"

    xhr_cache: Dict[str, Any] = {}
    pdfs_descargados: List[Dict[str, Any]] = []
    capturas_visuales: Dict[str, Any] = {}
    omitidos_websi_total = 0

    envios_db = conn.execute(
        "SELECT nurej, pdf_enviado, cargo_pdf, fecha_envio FROM envios_unicos WHERE nurej = ? OR nurej LIKE (? || '__%')",
        (nurej, nurej),
    ).fetchall()

    def on_resp(resp):
        u = resp.url
        if "wsSirejWebNacional/webresources/" in u and resp.request.method in ("POST", "GET"):
            clave = u.rstrip("/").split("/")[-1].split("?")[0]
            if (not incluir_cedulas_websi) and "notificacionpost" in clave.lower():
                return
            try:
                xhr_cache[clave] = resp.json()
            except Exception:
                pass

    page.on("response", on_resp)
    try:
        # 1) EXPEDIENTE (#full-width-tab-0)
        click_tab_lectura_estricto(page, "full-width-tab-0")
        time.sleep(0.3)
        page.evaluate("""() => {
            const c = document.querySelector("button[aria-label='close'], .MuiAlert-action button");
            if (c) c.click();
        }""")
        campo = page.locator("#tfnurej")
        campo.click()
        page.keyboard.press("Meta+A")
        page.keyboard.press("Backspace")
        time.sleep(0.15)
        campo.type(nurej, delay=85)
        page.evaluate(
            """(v) => {
                const el = document.getElementById('tfnurej');
                if (!el) return;
                const last = el.value;
                el.value = v;
                const tr = el._valueTracker;
                if (tr) tr.setValue(last === v ? '' : last);
                el.dispatchEvent(new Event('input', { bubbles: true }));
                el.dispatchEvent(new Event('change', { bubbles: true }));
            }""",
            nurej,
        )
        time.sleep(0.25)

        try:
            with page.expect_response(
                lambda r: "expedientematricula" in r.url and r.request.method == "POST",
                timeout=15000,
            ) as resp_mat:
                page.evaluate("""() => {
                    const btn = Array.from(document.querySelectorAll('button[type="button"]'))
                        .find(b => !b.id && b.getAttribute('role') !== 'tab' && b.textContent.trim().toLowerCase() === 'expediente');
                    if (btn) btn.click();
                }""")
            try:
                xhr_cache["expedientematricula"] = resp_mat.value.json()
            except Exception:
                pass
        except Exception:
            pass

        tw = time.time()
        while ("partes" not in xhr_cache or "expedientehilo" not in xhr_cache) and (time.time() - tw) < 8.5:
            time.sleep(0.3)
        time.sleep(0.8)

        dom0 = page.evaluate("""() => {
            const al = document.querySelector('.MuiAlert-message');
            const alertMsg = al ? al.textContent.trim() : '';
            const p0 = document.getElementById('full-width-tabpanel-0');
            const rows = p0 ? Array.from(p0.querySelectorAll('table tr')).map(r =>
                Array.from(r.querySelectorAll('th,td')).map(c => c.textContent.trim())
            ) : [];
            let loadedExp = '', unidad = '', estado = '', proceso = '';
            for (const r of rows) {
                if (r.length >= 2) {
                    const k = r[0].toLowerCase();
                    if (k === 'expediente') loadedExp = r[1];
                    else if (k === 'unidad') unidad = r[1];
                    else if (k === 'estado') estado = r[1];
                    else if (k === 'proceso') proceso = r[1];
                }
            }
            return { alertMsg, loadedExp, unidad, estado, proceso, fullText: p0 ? p0.innerText : '' };
        }""")

        mat = xhr_cache.get("expedientematricula")
        idexpediente = None
        if isinstance(mat, dict):
            if isinstance(mat.get("id"), int) and mat.get("id") > 0:
                idexpediente = mat.get("id")
            elif mat.get("idexpediente"):
                idexpediente = mat.get("idexpediente")

        nurej_coincide = (not dom0.get("loadedExp")) or (nurej.split("-")[0] in dom0.get("loadedExp", ""))
        habilitado = (
            (idexpediente is not None or (isinstance(xhr_cache.get("partes"), list) and len(xhr_cache.get("partes")) > 0))
            and nurej_coincide
        )
        if not habilitado:
            return {
                "nurej": nurej,
                "estado_lectura": "BLOQUEADO_O_NO_HABILITADO",
                "idexpediente": idexpediente,
                "alerta": dom0.get("alertMsg") or "Sin acceso habilitado en SIREJ React",
            }

        partes_raw = xhr_cache.get("partes") if isinstance(xhr_cache.get("partes"), list) else []
        verif_txt = (dom0.get("fullText", "") + " " + json.dumps(partes_raw, ensure_ascii=False)).upper()
        if not any(k in verif_txt for k in PALABRAS_PROPIAS):
            return {
                "nurej": nurej,
                "estado_lectura": "OMITIDO_SECRETO_PROFESIONAL",
                "idexpediente": idexpediente,
                "alerta": "Omitido por filtro PALABRAS_PROPIAS.",
            }

        metadatos_exp = {
            "idexpediente": idexpediente,
            "unidad": dom0.get("unidad", ""),
            "estado_proceso": dom0.get("estado", ""),
            "proceso": dom0.get("proceso", ""),
            "habilitado": True,
            "solo_auditoria": nurej in NO_APERSONAR,
        }
        capturas_visuales["EXPEDIENTE"] = capturar_pdf_y_png_pestana(
            page, cdp, carpeta_capturas, f"01_{nurej}_EXPEDIENTE", nurej, "EXPEDIENTE"
        )

        # 2) ACTUADOS (seguimiento) — #full-width-tab-1
        seguimiento_raw: List[Dict[str, Any]] = []
        if click_tab_lectura_estricto(page, "full-width-tab-1"):
            tw = time.time()
            while "seguimiento" not in xhr_cache and (time.time() - tw) < 10.0:
                time.sleep(0.35)
            time.sleep(0.9)
            seguimiento_raw = (
                xhr_cache["seguimiento"]
                if isinstance(xhr_cache.get("seguimiento"), list)
                else extraer_tabla_dom_panel(page, "full-width-tabpanel-1")
            )
            capturas_visuales["ACTUADOS"] = capturar_pdf_y_png_pestana(
                page, cdp, carpeta_capturas, f"02_{nurej}_ACTUADOS", nurej, "ACTUADOS"
            )
            if descargar_pdfs:
                seg_norm_tmp = [normalizar_item_seguimiento(nurej, x) for x in seguimiento_raw if isinstance(x, dict)]
                desc_seg, om_w1 = descargar_pdfs_desde_opciones_en_panel(
                    page, conn, nurej, "seguimiento", "full-width-tabpanel-1",
                    seg_norm_tmp, carpeta_boveda, max_nuevos=max_pdfs,
                    incluir_cedulas_websi=incluir_cedulas_websi, dry_run=False,
                )
                pdfs_descargados.extend(desc_seg)
                omitidos_websi_total += om_w1

        # 3) DOCUMENTOS EXTERNOS (actuadosexternos) — #full-width-tab-2
        externos_raw: List[Dict[str, Any]] = []
        if click_tab_lectura_estricto(page, "full-width-tab-2"):
            tw = time.time()
            while "actuadosexternos" not in xhr_cache and (time.time() - tw) < 10.0:
                time.sleep(0.35)
            time.sleep(0.9)
            externos_raw = (
                xhr_cache["actuadosexternos"]
                if isinstance(xhr_cache.get("actuadosexternos"), list)
                else extraer_tabla_dom_panel(page, "full-width-tabpanel-2")
            )
            capturas_visuales["DOCUMENTOS_EXTERNOS"] = capturar_pdf_y_png_pestana(
                page, cdp, carpeta_capturas, f"03_{nurej}_DOCUMENTOS_EXTERNOS", nurej, "DOCS_EXTERNOS"
            )
            if descargar_pdfs:
                tope_ext = min(5, max(3, max_pdfs))
                ext_norm_tmp = [normalizar_item_externo(nurej, x) for x in externos_raw if isinstance(x, dict)]
                desc_ext, om_w2 = descargar_pdfs_desde_opciones_en_panel(
                    page, conn, nurej, "actuadosexternos", "full-width-tabpanel-2",
                    ext_norm_tmp, carpeta_boveda, max_nuevos=tope_ext,
                    incluir_cedulas_websi=incluir_cedulas_websi, dry_run=False,
                )
                pdfs_descargados.extend(desc_ext)
                omitidos_websi_total += om_w2

        # 4) CASILLERO / PIZARRA (seguimientonotificacion) — #full-width-tab-3 (SIN pulsar Opciones salvo flag)
        casillero_raw: List[Dict[str, Any]] = []
        tab_cas = page.locator("#full-width-tab-3")
        if tab_cas.count() > 0 and not tab_cas.is_disabled():
            if click_tab_lectura_estricto(page, "full-width-tab-3"):
                tw = time.time()
                while "seguimientonotificacion" not in xhr_cache and (time.time() - tw) < 10.0:
                    time.sleep(0.35)
                time.sleep(0.9)
                casillero_raw = (
                    xhr_cache["seguimientonotificacion"]
                    if isinstance(xhr_cache.get("seguimientonotificacion"), list)
                    else extraer_tabla_dom_panel(page, "full-width-tabpanel-3")
                )
                capturas_visuales["CASILLERO_PIZARRA"] = capturar_pdf_y_png_pestana(
                    page, cdp, carpeta_capturas, f"04_{nurej}_CASILLERO_PIZARRA", nurej, "CASILLERO"
                )
                if descargar_pdfs and incluir_cedulas_websi:
                    restante = max(0, max_pdfs - len(pdfs_descargados))
                    if restante > 0:
                        cas_norm_tmp = [normalizar_item_casillero(nurej, x) for x in casillero_raw if isinstance(x, dict)]
                        desc_cas, om_w3 = descargar_pdfs_desde_opciones_en_panel(
                            page, conn, nurej, "seguimientonotificacion", "full-width-tabpanel-3",
                            cas_norm_tmp, carpeta_boveda, max_nuevos=restante,
                            incluir_cedulas_websi=True, dry_run=False,
                        )
                        pdfs_descargados.extend(desc_cas)
                        omitidos_websi_total += om_w3
                else:
                    omitidos_websi_total += len(casillero_raw)

        # Releer partes/actuadosexternos finales de xhr_cache por si arribaron con latencia
        if isinstance(xhr_cache.get("partes"), list) and xhr_cache["partes"]:
            partes_raw = xhr_cache["partes"]
        if isinstance(xhr_cache.get("actuadosexternos"), list) and xhr_cache["actuadosexternos"]:
            externos_raw = xhr_cache["actuadosexternos"]
        if isinstance(xhr_cache.get("seguimiento"), list) and xhr_cache["seguimiento"]:
            seguimiento_raw = xhr_cache["seguimiento"]
        if isinstance(xhr_cache.get("seguimientonotificacion"), list) and xhr_cache["seguimientonotificacion"]:
            casillero_raw = xhr_cache["seguimientonotificacion"]

        # Guardar JSON verificado por idexpediente sin sobrescribir previos
        xhr_payload = {
            "nurej": nurej,
            "idexpediente": idexpediente,
            "fecha_captura_bo": ahora_bo_iso(),
            "metadatos": metadatos_exp,
            "escudo_anti_websi_activo": not incluir_cedulas_websi,
            "omitidos_websi": omitidos_websi_total,
            "xhr_raw": xhr_cache,
            "capturas_visuales": capturas_visuales,
        }
        xhr_json_path = carpeta_capturas / f"xhr_verificado_{nurej}_id_{idexpediente or 'na'}.json"
        xhr_bytes = json.dumps(xhr_payload, indent=2, ensure_ascii=False).encode("utf-8")
        tmp_x = xhr_json_path.with_suffix(".json.tmp")
        tmp_x.write_bytes(xhr_bytes)
        os.replace(tmp_x, xhr_json_path)
        registrar_cadena_custodia_csv(nurej, "JSON_XHR_VERIFICADO", xhr_json_path, len(xhr_bytes), sha256_bytes(xhr_bytes))

        # Cruce forense y actualización atómica DB + matriz maestra
        resultado_cruce = cruzar_boletas_con_actuados(
            nurej=nurej,
            seguimiento_raw=seguimiento_raw,
            externos_raw=externos_raw,
            casillero_raw=casillero_raw,
            partes_raw=partes_raw,
            envios_db=envios_db,
        )
        guardar_resultados_en_db(
            conn=conn, nurej=nurej, resultado_cruce=resultado_cruce,
            pdfs_descargados=pdfs_descargados, estado_plataforma="HABILITADO",
        )
        registro_matriz = actualizar_matriz_maestra_procesos(
            nurej=nurej, resultado_cruce=resultado_cruce,
            pdfs_descargados=pdfs_descargados, metadatos_expediente=metadatos_exp,
        )

        return {
            "nurej": nurej,
            "fuero": fuero_carpeta,
            "caso": etiqueta_caso,
            "estado_lectura": "OK_HABILITADO",
            "idexpediente": idexpediente,
            "unidad": metadatos_exp["unidad"],
            "estado_proceso": metadatos_exp["estado_proceso"],
            "carpeta_capturas": str(carpeta_capturas),
            "xhr_verificado": str(xhr_json_path),
            "totales": resultado_cruce["totales"],
            "srl_en_lista_partes": resultado_cruce["srl_en_lista_partes"],
            "partes_verificadas": resultado_cruce["partes_verificadas"],
            "ultimo_actuado": resultado_cruce["ultimo_actuado"],
            "ultima_notificacion_casillero": resultado_cruce["ultima_notificacion_casillero"],
            "cruces": resultado_cruce["cruces"],
            "envios_db_sin_reflejo": resultado_cruce["envios_db_sin_reflejo"],
            "alertas": resultado_cruce["alertas"],
            "pdfs_internos_descargados": pdfs_descargados,
            "omitidos_websi": omitidos_websi_total,
            "bloqueo_matriz": registro_matriz.get("bloqueo_plataforma"),
        }
    finally:
        try:
            page.remove_listener("response", on_resp)
        except Exception:
            pass


def cargar_snapshot_local_si_existe(nurej: str) -> Dict[str, Any]:
    snap: Dict[str, Any] = {
        "fuente_snapshot": "ninguno",
        "seguimiento": [], "actuadosexternos": [],
        "seguimientonotificacion": [], "partes": [], "metadatos": {},
    }
    for root in (DIR_EXP_SIREJ, DIR_ACTUALIZADOS):
        if not root.is_dir():
            continue
        for cand in sorted(root.rglob(f"xhr_verificado_{nurej}_id_*.json"), reverse=True):
            try:
                d = json.loads(cand.read_text(encoding="utf-8"))
                xr = d.get("xhr_raw") or {}
                snap["fuente_snapshot"] = str(cand)
                snap["seguimiento"] = xr.get("seguimiento") if isinstance(xr.get("seguimiento"), list) else []
                snap["actuadosexternos"] = xr.get("actuadosexternos") if isinstance(xr.get("actuadosexternos"), list) else []
                snap["seguimientonotificacion"] = xr.get("seguimientonotificacion") if isinstance(xr.get("seguimientonotificacion"), list) else []
                snap["partes"] = xr.get("partes") if isinstance(xr.get("partes"), list) else []
                return snap
            except Exception:
                pass
        for cand in sorted(root.rglob(f"xhr_verificado_{nurej}.json")):
            try:
                d = json.loads(cand.read_text(encoding="utf-8"))
                snap["fuente_snapshot"] = str(cand)
                snap["partes"] = d.get("partes") or []
                snap["seguimiento"] = [
                    {"fecha": u.get("f", ""), "actuado": u.get("a", ""), "unidad": u.get("u", ""), "codigousuario": u.get("usr", "")}
                    for u in (d.get("ultimos") or []) if isinstance(u, dict)
                ]
                return snap
            except Exception:
                pass
    return snap


def obtener_nurejs_habilitados_db() -> List[Tuple[str, str, str]]:
    """Lista los NUREJs propios HABILITADOS en cerebro_sirej.db priorizando 10140091 y 10110331."""
    if not DB_PATH.is_file():
        return [("10140091", "02_LABORAL_CNS", "CNS1_Lab3")]
    conn = sqlite3.connect(DB_PATH, timeout=30.0)
    try:
        rows = conn.execute(
            "SELECT nurej, fuero, COALESCE(NULLIF(caso, ''), etiqueta), estado FROM procesos"
        ).fetchall()
    finally:
        conn.close()

    habs: List[Tuple[str, str, str]] = []
    for n, f, c, est in rows:
        if "HABILITADO" in (est or "").upper() and n not in NO_APERSONAR:
            habs.append((str(n).strip(), str(f or "02_LABORAL_CNS"), str(c or f"NUREJ_{n}")))

    def _prio(item: Tuple[str, str, str]) -> Tuple[int, str, str]:
        if item[0] == "10140091":
            return (0, item[1], item[0])
        if item[0] == "10110331":
            return (1, item[1], item[0])
        return (2, item[1], item[0])

    return sorted(habs, key=_prio)


def sincronizar_nurej_actuados(
    nurej: str = "",
    todos_habilitados: bool = False,
    dry_run: bool = True,
    descargar_pdfs: bool = False,
    incluir_cedulas_websi: bool = False,
    pestana_nueva: bool = False,
    ignorar_bloqueo_fijo: bool = False,
    max_pdfs: int = 25,
    fuero_carpeta: str = "02_LABORAL_CNS",
    etiqueta_caso: str = "CNS1_Lab3",
    pausa_min_s: float = 7.0,
    pausa_max_s: float = 11.0,
) -> Dict[str, Any]:
    bloqueo = leer_bloqueo_nurej_fijo()
    bloqueo_activo = bool(bloqueo.get("activo"))
    nurej_fijo = str(bloqueo.get("nurej_fijo", "")).strip()

    if todos_habilitados:
        objetivos = obtener_nurejs_habilitados_db()
    elif "," in str(nurej):
        mapa_db = {x[0]: x for x in obtener_nurejs_habilitados_db()}
        objetivos = []
        for tok in str(nurej).split(","):
            nt = tok.strip()
            if not nt:
                continue
            objetivos.append(mapa_db.get(nt, (nt, fuero_carpeta, f"NUREJ_{nt}")))
    else:
        objetivos = [(str(nurej).strip(), fuero_carpeta, etiqueta_caso)]

    conflicto_bloqueo = bloqueo_activo and bool(nurej_fijo) and any(o[0] != nurej_fijo for o in objetivos)

    if dry_run:
        previews = []
        conn_ro = sqlite3.connect(DB_PATH, timeout=30.0) if DB_PATH.is_file() else None
        try:
            for n_obj, f_obj, c_obj in objetivos:
                snap = cargar_snapshot_local_si_existe(n_obj)
                envios_db = (
                    conn_ro.execute(
                        "SELECT nurej, pdf_enviado, cargo_pdf, fecha_envio FROM envios_unicos WHERE nurej = ? OR nurej LIKE (? || '__%')",
                        (n_obj, n_obj),
                    ).fetchall()
                    if conn_ro else []
                )
                cruce = cruzar_boletas_con_actuados(
                    n_obj, snap["seguimiento"], snap["actuadosexternos"],
                    snap["seguimientonotificacion"], snap["partes"], envios_db=envios_db,
                )
                previews.append({
                    "nurej": n_obj, "fuero": f_obj, "caso": c_obj,
                    "snapshot_local": snap["fuente_snapshot"],
                    "totales": cruce["totales"],
                    "srl_en_lista_partes": cruce["srl_en_lista_partes"],
                    "alertas": cruce["alertas"],
                })
        finally:
            if conn_ro:
                conn_ro.close()

        return {
            "modo": "DRY_RUN",
            "total_objetivos": len(objetivos),
            "objetivos": [o[0] for o in objetivos],
            "navegador_modificado": False,
            "db_actualizada": False,
            "matriz_actualizada": False,
            "escudo_anti_websi": {
                "activo": not incluir_cedulas_websi,
                "notificacionpost_bloqueado_en_red": not incluir_cedulas_websi,
                "filas_notificacion_a_partes_omitidas": not incluir_cedulas_websi,
                "max_pdfs_por_nurej": max_pdfs,
            },
            "bloqueo_nurej_fijo": {
                "activo": bloqueo_activo,
                "nurej_fijo": nurej_fijo,
                "conflicto_con_objetivo": conflicto_bloqueo,
                "estrategia_en_vivo": "Pestaña secundaria única aislada (--pestana-nueva), cerrada al finalizar",
            },
            "pestanas_solo_lectura": list(TAB_IDS_LECTURA),
            "pestanas_prohibidas": list(TAB_IDS_PROHIBIDAS),
            "pausa_entre_nurejs_seg": [pausa_min_s, pausa_max_s],
            "previews_offline": previews,
        }

    if conflicto_bloqueo and not (pestana_nueva or ignorar_bloqueo_fijo):
        raise PermissionError(
            f"BLOQUEO_NUREJ_FIJO activo en {nurej_fijo}: prohibido cambiar de NUREJ en la pestaña actual. "
            "Use --pestana-nueva para operar en pestaña secundaria aislada."
        )

    from playwright.sync_api import sync_playwright

    conn = sqlite3.connect(DB_PATH, timeout=30.0)
    asegurar_tablas_sincronizacion(conn)
    resultados_nurejs: List[Dict[str, Any]] = []
    page_efimera = None

    try:
        with sync_playwright() as pw:
            browser, tab_base, endpoint_cdp = conectar_chrome_cdp_sirej(pw)
            def _abrir_pestana_secundaria_limpia():
                sess = tab_base.evaluate(
                    """() => {
                        const out = {};
                        for (let i = 0; i < sessionStorage.length; i++) {
                            const k = sessionStorage.key(i);
                            if (k && k !== 'nurej') out[k] = sessionStorage.getItem(k);
                        }
                        return out;
                    }"""
                )
                pg_n = tab_base.context.new_page()
                pg_n.goto(SIREJ_ADMIN_URL, wait_until="domcontentloaded", timeout=35000)
                if isinstance(sess, dict) and sess:
                    pg_n.evaluate(
                        """(items) => {
                            for (const [k, v] of Object.entries(items)) {
                                sessionStorage.setItem(k, v);
                            }
                        }""",
                        sess,
                    )
                    pg_n.goto(SIREJ_ADMIN_URL, wait_until="domcontentloaded", timeout=35000)
                time.sleep(2.5)
                if not incluir_cedulas_websi:
                    pg_n.route("**/*notificacionpost*", lambda route: route.abort())
                cdp_n = pg_n.context.new_cdp_session(pg_n)
                cdp_n.send("Page.enable")
                return pg_n, cdp_n

            if pestana_nueva:
                page, cdp = _abrir_pestana_secundaria_limpia()
                page_efimera = page
            else:
                page = tab_base
                if not incluir_cedulas_websi:
                    page.route("**/*notificacionpost*", lambda route: route.abort())
                cdp = page.context.new_cdp_session(page)
                cdp.send("Page.enable")

            if page.locator("#tfnurej, #full-width-tab-0").count() == 0:
                raise RuntimeError("La pestaña secundaria no mostró sesión SIREJ activa (#tfnurej ausente).")

            for idx, (n_obj, f_obj, c_obj) in enumerate(objetivos, start=1):
                if pestana_nueva and page.is_closed():
                    print(f"   [Recuperación automática] Reabriendo pestaña aislada antes de {n_obj}...", flush=True)
                    page, cdp = _abrir_pestana_secundaria_limpia()
                    page_efimera = page
                print(f"[{idx:02d}/{len(objetivos)}] Leyendo NUREJ {n_obj} ({c_obj}) en pestaña aislada...", flush=True)
                try:
                    res_uno = _consultar_un_nurej_en_pagina(
                        page=page, cdp=cdp, conn=conn,
                        nurej=n_obj, fuero_carpeta=f_obj, etiqueta_caso=c_obj,
                        descargar_pdfs=descargar_pdfs,
                        incluir_cedulas_websi=incluir_cedulas_websi,
                        max_pdfs=max_pdfs,
                    )
                    resultados_nurejs.append(res_uno)
                    print(
                        f"   -> {res_uno.get('estado_lectura')} | idexp={res_uno.get('idexpediente')} | "
                        f"act={res_uno.get('totales', {}).get('seguimiento', 0)} | "
                        f"ext={res_uno.get('totales', {}).get('actuadosexternos', 0)} | "
                        f"cas={res_uno.get('totales', {}).get('seguimientonotificacion', 0)} | "
                        f"pdfs_nuevos={len(res_uno.get('pdfs_internos_descargados', []))} | "
                        f"omit_websi={res_uno.get('omitidos_websi', 0)}",
                        flush=True,
                    )
                except Exception as exc:
                    resultados_nurejs.append({
                        "nurej": n_obj, "fuero": f_obj, "caso": c_obj,
                        "estado_lectura": "ERROR", "error": str(exc),
                    })
                    print(f"   -> [ERROR] {n_obj}: {exc}", flush=True)

                if idx < len(objetivos):
                    pausa = random.uniform(pausa_min_s, pausa_max_s)
                    print(f"   [Pausa anti-bloqueo: {pausa:.2f} s]...", flush=True)
                    time.sleep(pausa)

            if page_efimera is not None:
                try:
                    page_efimera.close()
                    page_efimera = None
                except Exception:
                    pass

            try:
                from gestor_sirej import guardar_memoria_viva
                guardar_memoria_viva(conn)
            except Exception:
                pass

            resumen_barrido = {
                "modo": "EJECUTADO_VIVO",
                "endpoint_cdp": endpoint_cdp,
                "pestana_aislada_cerrada": True,
                "bloqueo_nurej_fijo_intacto": leer_bloqueo_nurej_fijo(),
                "escudo_anti_websi_activo": not incluir_cedulas_websi,
                "fecha_barrido": ahora_bo_iso(),
                "total_procesados": len(resultados_nurejs),
                "total_ok": sum(1 for r in resultados_nurejs if r.get("estado_lectura") == "OK_HABILITADO"),
                "total_pdfs_internos_descargados": sum(len(r.get("pdfs_internos_descargados", [])) for r in resultados_nurejs),
                "total_omitidos_websi": sum(int(r.get("omitidos_websi", 0)) for r in resultados_nurejs),
                "resultados": resultados_nurejs,
            }
            out_log = BASE / "logs" / f"barrido_sirej_aislado_{ahora_bo().strftime('%Y%m%d_%H%M%S')}.json"
            out_log.parent.mkdir(parents=True, exist_ok=True)
            out_log.write_text(json.dumps(resumen_barrido, indent=2, ensure_ascii=False), encoding="utf-8")
            resumen_barrido["log_json"] = str(out_log)
            return resumen_barrido
    finally:
        if page_efimera is not None:
            try:
                page_efimera.close()
            except Exception:
                pass
        conn.close()


# ==============================================================================
# 7. BANDEJA DE PRE-DESPACHO UNIFICADA (< 9.5 MB + MANIFIESTO SHA-256, CERO ENVIOS)
# ==============================================================================
def armar_bandeja_pre_revision_unificada(
    resultados_barrido: List[Dict[str, Any]],
    fecha_slug: str = "20261129",
    max_mb_tomo: float = 9.5,
) -> Dict[str, Any]:
    """
    Sin borrar ni sobrescribir originales, arma en
    01_POR_FIRMAR/PRE_REVISION_UNIFICADA_<fecha_slug>/<NUREJ>/ el expediente de
    pruebas unificado por cada caso con novedades, mora judicial o alertas críticas,
    controlando que cada tomo PDF pese < 9.5 MB y generando MANIFIESTO_SHA256.
    """
    from pypdf import PdfReader, PdfWriter

    raiz_bandeja = DIR_POR_FIRMAR / f"PRE_REVISION_UNIFICADA_{fecha_slug}"
    raiz_bandeja.mkdir(parents=True, exist_ok=True)
    max_bytes = int(max_mb_tomo * 1024 * 1024)
    resumen_casos: List[Dict[str, Any]] = []

    for r in resultados_barrido:
        if r.get("estado_lectura") != "OK_HABILITADO":
            continue
        nurej = str(r["nurej"])
        if nurej in NO_APERSONAR:
            continue

        cruces = r.get("cruces") or []
        alertas = r.get("alertas") or []
        pdfs_nuevos = r.get("pdfs_internos_descargados") or []
        tiene_mora_o_novedad = (
            bool(alertas)
            or bool(pdfs_nuevos)
            or any(c.get("dictamen_cruce") != "RECEPCIONADO_Y_PROVEIDO_OK" for c in cruces)
            or (not r.get("srl_en_lista_partes", True) and "LABORAL" in str(r.get("fuero", "")).upper())
        )
        if not tiene_mora_o_novedad:
            continue

        dir_nurej = raiz_bandeja / nurej
        dir_piezas = dir_nurej / "piezas_individuales"
        dir_piezas.mkdir(parents=True, exist_ok=True)

        fuentes_pdf: List[Tuple[str, Path]] = []
        # 1) Certificados QR de 00_ANEXOS_QR/
        es_lab = "LABORAL" in str(r.get("fuero", "")).upper() or nurej in ("10140091", "10110331")
        anexo_qr = DIR_ANEXOS_QR / ("anexo_laboral_srl_qr.pdf" if es_lab else "anexo_civil_qr.pdf")
        if anexo_qr.is_file():
            fuentes_pdf.append(("ANEXO_QR_BASE", anexo_qr))

        # 2) Boletas escaneadas de BOVEDA_AUDITORIA_SIREJ/BOLETAS_SCAN_POR_NUREJ/<NUREJ>/
        dir_bol = DIR_BOLETAS_SCAN / nurej
        if dir_bol.is_dir():
            for p_b in sorted(dir_bol.rglob("*.pdf")):
                fuentes_pdf.append(("BOLETA_SCAN", p_b))

        # 3) Cargos previos de 03_CARGOS_ENVIADOS/
        if DIR_CARGOS_ENV.is_dir():
            for p_c in sorted(DIR_CARGOS_ENV.rglob(f"*{nurej}*.pdf")):
                fuentes_pdf.append(("CARGO_PREVIO", p_c))

        # 4) Resoluciones / PDFs internos nuevos descargados
        for doc in pdfs_nuevos:
            p_d = Path(doc.get("ruta_boveda") or doc.get("ruta_entrada") or "")
            if p_d.is_file():
                fuentes_pdf.append(("RESOLUCION_INTERNA_SIREJ", p_d))

        # 5) Capturas verificadas de ACTUADOS y DOCUMENTOS EXTERNOS de hoy
        carp_cap = Path(r.get("carpeta_capturas") or "")
        if carp_cap.is_dir():
            for fn in (f"02_{nurej}_ACTUADOS.pdf", f"03_{nurej}_DOCUMENTOS_EXTERNOS.pdf"):
                p_cap = carp_cap / fn
                if p_cap.is_file():
                    fuentes_pdf.append(("CAPTURA_VIVA_SIREJ", p_cap))

        # Copiar piezas sin sobrescribir ni duplicar por SHA-256
        vistas_sha = set()
        piezas_manifiesto: List[Dict[str, Any]] = []
        rutas_para_fusionar: List[Tuple[str, Path]] = []

        for idx_p, (cat, src_p) in enumerate(fuentes_pdf, start=1):
            try:
                raw_b = src_p.read_bytes()
                if not detectar_firma_pdf_estricto(raw_b):
                    continue
                h = sha256_bytes(raw_b)
                if h in vistas_sha:
                    continue
                vistas_sha.add(h)
                dst_p = dir_piezas / f"{idx_p:02d}_{cat}_{src_p.name}"
                if not dst_p.exists():
                    shutil.copy2(src_p, dst_p)
                rutas_para_fusionar.append((cat, dst_p))
                piezas_manifiesto.append({
                    "orden": idx_p, "categoria": cat, "archivo": dst_p.name,
                    "origen": str(src_p), "bytes": len(raw_b),
                    "mb": round(len(raw_b) / (1024 * 1024), 3), "sha256": h,
                })
            except Exception:
                continue

        # Fusionar respetando estrictamente < 9.5 MB por tomo PDF
        tomos_generados: List[Dict[str, Any]] = []
        tomo_idx = 1
        writer = PdfWriter()
        pages_in_tomo = 0

        def _volcar_tomo(w_obj: PdfWriter, t_num: int) -> None:
            out_t = dir_nurej / f"ANEXO_PRUEBAS_UNIFICADO_{nurej}_TOMO_{t_num:02d}.pdf"
            tmp_t = out_t.with_suffix(".pdf.tmp")
            with tmp_t.open("wb") as fh:
                w_obj.write(fh)
            os.replace(tmp_t, out_t)
            b_t = out_t.read_bytes()
            tomos_generados.append({
                "tomo": t_num, "archivo": out_t.name, "ruta": str(out_t),
                "bytes": len(b_t), "mb": round(len(b_t) / (1024 * 1024), 3),
                "menor_9_5_mb": len(b_t) < max_bytes,
                "sha256": sha256_bytes(b_t),
            })

        import io
        for _cat, pdf_p in rutas_para_fusionar:
            try:
                rd = PdfReader(str(pdf_p))
                for pg in rd.pages:
                    # Probar tamaño estimado antes de exceder 9.5 MB
                    writer.add_page(pg)
                    pages_in_tomo += 1
                    buf_chk = io.BytesIO()
                    writer.write(buf_chk)
                    if buf_chk.tell() >= max_bytes and pages_in_tomo > 1:
                        # Sacar la última página, volcar tomo actual y abrir tomo siguiente
                        prev_w = PdfWriter()
                        for k in range(len(writer.pages) - 1):
                            prev_w.add_page(writer.pages[k])
                        _volcar_tomo(prev_w, tomo_idx)
                        tomo_idx += 1
                        writer = PdfWriter()
                        writer.add_page(pg)
                        pages_in_tomo = 1
            except Exception:
                continue

        if pages_in_tomo > 0:
            _volcar_tomo(writer, tomo_idx)

        manifiesto = {
            "nurej": nurej,
            "fuero": r.get("fuero"),
            "caso": r.get("caso"),
            "unidad": r.get("unidad"),
            "fecha_generacion_bo": ahora_bo_iso(),
            "solo_pre_despacho_cero_envios": True,
            "motivos_inclusion": alertas[:12],
            "piezas_individuales": piezas_manifiesto,
            "tomos_unificados": tomos_generados,
        }
        (dir_nurej / "MANIFIESTO_SHA256.json").write_text(
            json.dumps(manifiesto, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
        )
        with (dir_nurej / "MANIFIESTO_SHA256.csv").open("w", newline="", encoding="utf-8") as fh:
            w_csv = csv.writer(fh)
            w_csv.writerow(["Tipo", "Archivo", "Bytes", "MB", "SHA256"])
            for p_m in piezas_manifiesto:
                w_csv.writerow([p_m["categoria"], p_m["archivo"], p_m["bytes"], p_m["mb"], p_m["sha256"]])
            for t_m in tomos_generados:
                w_csv.writerow([f"TOMO_{t_m['tomo']:02d}", t_m["archivo"], t_m["bytes"], t_m["mb"], t_m["sha256"]])

        resumen_casos.append({
            "nurej": nurej, "carpeta": str(dir_nurej),
            "piezas": len(piezas_manifiesto), "tomos": tomos_generados,
            "alertas_count": len(alertas),
        })

    # Fusionar con INDICE_MAESTRO_PRE_DESPACHO.json previo (sin borrar casos de corridas anteriores)
    indice_path = raiz_bandeja / "INDICE_MAESTRO_PRE_DESPACHO.json"
    mapa_casos: Dict[str, Dict[str, Any]] = {}
    if indice_path.is_file():
        try:
            prev_ind = json.loads(indice_path.read_text(encoding="utf-8"))
            for c_prev in prev_ind.get("casos", []):
                if isinstance(c_prev, dict) and c_prev.get("nurej"):
                    mapa_casos[str(c_prev["nurej"])] = c_prev
        except Exception:
            pass
    # También re-descubrir cualquier subcarpeta NUREJ con MANIFIESTO_SHA256.json ya existente
    for man_p in sorted(raiz_bandeja.glob("*/MANIFIESTO_SHA256.json")):
        try:
            m = json.loads(man_p.read_text(encoding="utf-8"))
            nk = str(m.get("nurej") or man_p.parent.name)
            if nk not in mapa_casos:
                mapa_casos[nk] = {
                    "nurej": nk,
                    "carpeta": str(man_p.parent),
                    "piezas": len(m.get("piezas_individuales", [])),
                    "tomos": m.get("tomos_unificados", []),
                    "alertas_count": len(m.get("motivos_inclusion", [])),
                }
        except Exception:
            pass
    for c_new in resumen_casos:
        mapa_casos[str(c_new["nurej"])] = c_new

    casos_ordenados = sorted(mapa_casos.values(), key=lambda x: str(x.get("nurej", "")))
    indice_global = {
        "fecha_generacion_bo": ahora_bo_iso(),
        "carpeta_raiz": str(raiz_bandeja),
        "total_casos_unificados": len(casos_ordenados),
        "casos": casos_ordenados,
    }
    tmp_ind = indice_path.with_suffix(".json.tmp")
    tmp_ind.write_text(json.dumps(indice_global, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    os.replace(tmp_ind, indice_path)
    return indice_global


def main() -> int:
    ap = argparse.ArgumentParser(
        description="Interceptor SIREJ (seguimiento, actuadosexternos, casillero), descarga SHA-256 anti-WEBSI y cruce forense."
    )
    ap.add_argument("--nurej", default="", help="NUREJ objetivo (ej. 10140091)")
    ap.add_argument("--todos-habilitados", action="store_true", help="Barrido completo de todos los NUREJs propios HABILITADOS")
    ap.add_argument("--dry-run", action="store_true", help="Simulación segura sin tocar Chrome ni escribir DB/JSON")
    ap.add_argument("--ejecutar", action="store_true", help="Autoriza lectura viva en Chrome CDP (cero envíos)")
    ap.add_argument("--autorizado", action="store_true", help="Autoriza expresamente el acceso a SIREJ")
    ap.add_argument("--descargar-pdfs", action="store_true", help="Descarga PDFs internos nuevos (pdfwordpost) con SHA-256")
    ap.add_argument("--incluir-cedulas-websi", action="store_true", help="Habilita Opciones en NOTIFICACION A PARTES (desactivado por defecto para no generar marca WEBSI)")
    ap.add_argument("--pestana-nueva", action="store_true", help="Usa una pestaña secundaria aislada cerrándola al finalizar")
    ap.add_argument("--ignorar-bloqueo-fijo", action="store_true", help="Permite cambiar NUREJ en pestaña activa pese a BLOQUEO_NUREJ_FIJO.json")
    ap.add_argument("--max-pdfs", type=int, default=25, help="Tope máximo de PDFs nuevos por NUREJ (defecto 25)")
    ap.add_argument("--armar-pre-despacho", action="store_true", help="Arma bandeja 01_POR_FIRMAR/PRE_REVISION_UNIFICADA_20261129/<NUREJ>/")
    args = ap.parse_args()

    if not args.todos_habilitados and not args.nurej.strip():
        ap.error("Debe indicar --nurej <NUREJ> o --todos-habilitados")

    es_dry_run = args.dry_run or (not args.ejecutar)
    res = sincronizar_nurej_actuados(
        nurej=args.nurej.strip(),
        todos_habilitados=args.todos_habilitados,
        dry_run=es_dry_run,
        descargar_pdfs=args.descargar_pdfs,
        incluir_cedulas_websi=args.incluir_cedulas_websi,
        pestana_nueva=args.pestana_nueva,
        ignorar_bloqueo_fijo=args.ignorar_bloqueo_fijo,
        max_pdfs=args.max_pdfs,
    )
    if args.armar_pre_despacho and not es_dry_run:
        res["pre_despacho_unificado"] = armar_bandeja_pre_revision_unificada(
            res.get("resultados", []), fecha_slug=ahora_bo().strftime("%Y%m%d")
        )
    print(json.dumps(res, indent=2, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
