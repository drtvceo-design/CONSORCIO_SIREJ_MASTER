#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
AUDITOR FORENSE MAESTRO DE PROCESOS, PLAZOS, MEMORIALES, SIREJ/JL Y BOLETAS
Entorno: /Users/kuchimac/CONSORCIO_SIREJ_MASTER (.venv Python 3.12)
Conectado a cerebro_sirej.db, Reglas Globales Sucre (A4 5,0 cm margen superior Página 1 + DOCX + Firmas Gráficas),
Ley N° 439 (Arts. 90-94, 105-106, 148.III, 209-212, 259.2, 263.I, 281.II), Ley N° 025, Ley N° 164, Ley N° 1080 y Art. 195 C.Com.
"""

import argparse
import io
import json
import os
import sqlite3
from dataclasses import asdict, dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Dict, List, Optional
from xml.sax.saxutils import escape

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt
from pypdf import PdfReader, PdfWriter
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (
    BaseDocTemplate,
    Frame,
    HRFlowable,
    Image as RLImage,
    KeepTogether,
    PageTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
)

# ==============================================================================
# 1. RUTAS EXACTAS EN CONSORCIO_SIREJ_MASTER Y PARAMETROS LEGALES VERIFICADOS
# ==============================================================================
RAIZ_MASTER = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
DB_CEREBRO = RAIZ_MASTER / "cerebro_sirej.db"
BOVEDA_AUDITORIA = RAIZ_MASTER / "BOVEDA_AUDITORIA_SIREJ"
DIR_PDF_SALIDA = BOVEDA_AUDITORIA / "PDF_OFICIO_LISTOS"
DIR_PDF_A4_FIRMADOS = BOVEDA_AUDITORIA / "PDF_A4_FIRMADOS_SIREJ"
DIR_DOCX_SALIDA = BOVEDA_AUDITORIA / "DOCX_EDITABLES"
DIR_BOLETAS_SCAN = BOVEDA_AUDITORIA / "BOLETAS_SCAN_POR_NUREJ"
DIR_PERFIL_SIREJ = Path("/Users/kuchimac/sirej_chrome_perfil_fijo")
DIR_FIRMAS = RAIZ_MASTER / "00_FIRMAS_GRAFICAS"
ANEXO_CIV_QR = RAIZ_MASTER / "00_ANEXOS_QR" / "anexo_civil_qr.pdf"
ANEXO_LAB_QR = RAIZ_MASTER / "00_ANEXOS_QR" / "anexo_laboral_srl_qr.pdf"

ARCHIVO_MATRIZ_JSON = BOVEDA_AUDITORIA / "matriz_maestra_procesos.json"
ARCHIVO_REPORTE_JSON = BOVEDA_AUDITORIA / "reporte_auditoria_vigente.json"
URL_SIREJ_ADMIN = "https://sirej.organojudicial.gob.bo/admin"

NO_APERSONAR = {"1010169733", "10172230"}

DATOS_LITIGANTE = {
    "titular_civil": "DR. IGNACIO PASTOR TAPIA VARGAS",
    "ci": "1115682 CH.",
    "abogado_patrocinante": "DR. JULIO CESAR SAAVEDRA GONZALES",
    "rpa": "5571820JCSG",
    "whatsapp": "+591 69674560 y +591 76123237",
    "domicilio_fisico": "Calle Colon Nro. 526, Planta Baja, Oficina Nro. 1 / Condominio Bancario Lote A-4 Casa Nro. 103, Sucre",
    "empresa_srl": "VASER LIPO CENTER S.R.L.",
    "nit_seprec_srl": "183728027 (QR: GX5X12Y891)",
    "rep_legal_srl": "LIC. MARVIN GILMAR MEDRANO CHAMOSO",
    "poder_srl": "Testimonio de Poder Nro. 224/2026 (QR DIRNOPLU: F37moRvsfJC2)",
}

FERIADOS_BOLIVIA_SUCRE = {
    "2026-01-01", "2026-01-22", "2026-02-16", "2026-02-17",
    "2026-04-03", "2026-05-01", "2026-05-25", "2026-06-04",
    "2026-06-21", "2026-08-06", "2026-11-02", "2026-12-25",
    "2027-01-01", "2027-01-22", "2027-02-08", "2027-02-09",
    "2027-03-26", "2027-05-01", "2027-05-25", "2027-05-27",
    "2027-06-21", "2027-08-06", "2027-11-02", "2027-12-25",
}


# ==============================================================================
# 2. MOTOR DE COMPUTO DE PLAZOS PROCESALES (ARTS. 90 AL 94 LEY NRO. 439)
# ==============================================================================
class CalendarioJudicialBolivia:
    @staticmethod
    def es_dia_habil(fecha: date) -> bool:
        return fecha.weekday() < 5 and fecha.strftime("%Y-%m-%d") not in FERIADOS_BOLIVIA_SUCRE

    @classmethod
    def sumar_dias_habiles(cls, fecha_base: date, dias: int) -> date:
        actual = fecha_base
        pendientes = dias
        while pendientes > 0:
            actual += timedelta(days=1)
            if cls.es_dia_habil(actual):
                pendientes -= 1
        return actual

    @classmethod
    def dias_habiles_transcurridos(cls, inicio: date, fin: date) -> int:
        if fin <= inicio:
            return 0
        actual = inicio
        total = 0
        while actual < fin:
            actual += timedelta(days=1)
            if cls.es_dia_habil(actual):
                total += 1
        return total

    @classmethod
    def vencimiento_horas_habiles(cls, dt_notif: datetime, horas: int) -> datetime:
        """Plazos de 24h (Art. 226.III / Art. 263.I CPC) y 48h (Art. 259 num. 2 CPC)."""
        dias_eq = max(1, horas // 24)
        f_vence = cls.sumar_dias_habiles(dt_notif.date(), dias_eq)
        return datetime.combine(f_vence, dt_notif.time())


# ==============================================================================
# 3. ESTRUCTURAS DE PROCESOS, MEMORIALES Y BOLETAS
# ==============================================================================
@dataclass
class MemorialItem:
    id_mem: str
    suma: str
    fecha_ingreso: str  # YYYY-MM-DD HH:MM
    via: str            # SIREJ_WEB, FISICO_BARANDILLA, DOBLE_VIA, JUSTICIA_LIBRE
    cargo: str          # Numero cargo SIREJ o SIN_CARGO
    estado: str         # ACEPTADO_PROVEIDO, INGRESADO_SIN_PROVEER, OBSERVADO_RECHAZADO, PENDIENTE_BANDEJA
    plazo_juez: str     # DECRETO_24H o AUTO_5D
    detalle_estado: str = ""


@dataclass
class BoletaItem:
    serie: str
    tipo: str           # RECAUDOS_48H, TIMBRE_DAF, DEPOSITO_CDJ, MULTA_3D, CERTIFICADO_QR
    monto_bs: float
    fecha_pago: str     # YYYY-MM-DD HH:MM
    fecha_notif_plazo: Optional[str] = None
    entregada_digital: bool = False
    entregada_fisica: bool = False


@dataclass
class ExpedienteAuditado:
    nurej: str
    frente: str
    caratula: str
    sede: str
    fuero: str          # CIVIL, LABORAL, PENAL_JL, DISCIPLINARIO
    bloqueo_plataforma: str
    tiene_web_id: bool
    plazo_parte: Optional[Dict] = None
    memoriales: List[MemorialItem] = field(default_factory=list)
    boletas: List[BoletaItem] = field(default_factory=list)
    sincronizacion_sirej_viva: Optional[Dict] = None


# ==============================================================================
# 4. AUDITORIA INTEGRAL DE PLAZOS, INGRESO DE MEMORIALES Y VENCIMIENTO BOLETAS
# ==============================================================================
class MotorAuditorConsorcio:
    def __init__(self, ahora: Optional[datetime] = None):
        self.ahora = ahora or datetime.now()

    def auditar_expediente(self, exp: ExpedienteAuditado) -> Dict:
        alertas = []
        conminar = False
        entregar_boletas = False

        acceso_ok = (exp.bloqueo_plataforma == "HABILITADO") and exp.tiene_web_id
        if not acceso_ok:
            conminar = True
            alertas.append(f"BLOQUEO SISTEMA ({exp.bloqueo_plataforma}): Exigir alta RPA 5571820JCSG y clave Web-ID.")

        info_plazo = "SIN_PLAZO_FATAL_CORRIENDO"
        if exp.plazo_parte:
            dt_n = datetime.strptime(exp.plazo_parte["fecha_notif"], "%Y-%m-%d %H:%M")
            if exp.plazo_parte["unidad"] == "HORAS":
                dt_v = CalendarioJudicialBolivia.vencimiento_horas_habiles(dt_n, int(exp.plazo_parte["cantidad"]))
            else:
                fv = CalendarioJudicialBolivia.sumar_dias_habiles(dt_n.date(), int(exp.plazo_parte["cantidad"]))
                dt_v = datetime.combine(fv, datetime.strptime("18:30", "%H:%M").time())

            hrs = round((dt_v - self.ahora).total_seconds() / 3600, 1)
            tag = "VENCIDO" if hrs < 0 else ("URGENTE_24H" if hrs <= 24 else "EN_PLAZO")
            info_plazo = f"{exp.plazo_parte['acto']} -> Vence {dt_v.strftime('%Y-%m-%d %H:%M')} ({hrs}h) [{tag}]"
            if hrs <= 72:
                alertas.append(f"PLAZO PARTE [{tag}]: {info_plazo}")

        mems_out = []
        for m in exp.memoriales:
            dt_ing = datetime.strptime(m.fecha_ingreso, "%Y-%m-%d %H:%M")
            dias_esp = CalendarioJudicialBolivia.dias_habiles_transcurridos(dt_ing.date(), self.ahora.date())
            tope = 1 if m.plazo_juez == "DECRETO_24H" else 5

            diag = "ACEPTADO_OK"
            if m.estado == "OBSERVADO_RECHAZADO":
                diag = "RECHAZADO_DOBLE_VIA_INMEDIATA"
                conminar = True
                alertas.append(f"MEMORIAL OBSERVADO [{m.id_mem}]: {m.detalle_estado}. Subsanar / doble via hoy.")
            elif m.estado == "PENDIENTE_BANDEJA":
                diag = "LISTO_SUBIDA_SIREJ_WEB"
                conminar = True
                alertas.append(f"MEMORIAL FIRMADO LISTO PARA SUBIR [{m.id_mem}]: Generado {m.fecha_ingreso}.")
            elif m.estado == "INGRESADO_SIN_PROVEER":
                if dias_esp > tope:
                    diag = f"MORA_JUDICIAL_{dias_esp}D"
                    conminar = True
                    alertas.append(f"MORA JUDICIAL ({dias_esp}d habiles > {tope}d): Cargo {m.cargo} ({m.suma}).")
                else:
                    diag = f"EN_DESPACHO_{dias_esp}D"
            elif m.estado == "ACEPTADO_PROVEIDO":
                d_low = m.detalle_estado.lower()
                if any(x in d_low for x in ["estese", "s/n", "blanco", "tengase", "previamente"]):
                    diag = "DECRETO_EVASIVO_IMPUGNAR"
                    conminar = True
                    alertas.append(f"PROVEIDO EVASIVO EN CARGO {m.cargo}: '{m.detalle_estado}' (Viola Arts. 210-211 CPC).")

            mems_out.append({
                "id_mem": m.id_mem,
                "cargo": m.cargo,
                "suma": m.suma,
                "estado": m.estado,
                "dias_habiles": dias_esp,
                "diagnostico": diag,
            })

        bols_out = []
        for b in exp.boletas:
            dt_p = datetime.strptime(b.fecha_pago, "%Y-%m-%d %H:%M")
            dias_emision = (self.ahora.date() - dt_p.date()).days
            est_bol = "COMPLETA_DOBLE_VIA"
            vence_str = "NO_APLICA"

            if not (b.entregada_digital and b.entregada_fisica):
                entregar_boletas = True
                est_bol = "PENDIENTE_DOBLE_ENTREGA"

            if b.fecha_notif_plazo and not (b.entregada_digital and b.entregada_fisica):
                dt_nb = datetime.strptime(b.fecha_notif_plazo, "%Y-%m-%d %H:%M")
                if b.tipo == "RECAUDOS_48H":
                    dt_vb = CalendarioJudicialBolivia.vencimiento_horas_habiles(dt_nb, 48)
                else:
                    f_vb = CalendarioJudicialBolivia.sumar_dias_habiles(dt_nb.date(), 3)
                    dt_vb = datetime.combine(f_vb, datetime.strptime("18:30", "%H:%M").time())
                vence_str = dt_vb.strftime("%Y-%m-%d %H:%M")
                hb = round((dt_vb - self.ahora).total_seconds() / 3600, 1)
                est_bol = f"URGENTE_{hb}H" if hb > 0 else "PLAZO_ENTREGA_VENCIDO_ARRIMAR_YA"
                alertas.append(f"BOLETA {b.serie} ({b.tipo}): Vencimiento procesal {vence_str} ({hb}h).")

            if b.tipo == "CERTIFICADO_QR" and dias_emision >= 25 and not b.entregada_fisica:
                est_bol = f"QR_{dias_emision}D_GLOSAR_HOY"
            elif b.tipo in ("TIMBRE_DAF", "RECAUDOS_48H") and self.ahora.month in (11, 12) and not b.entregada_fisica:
                alertas.append(f"BOLETA DAF {b.serie}: Entregar original fisico antes del cierre anual DAF.")

            bols_out.append({
                "serie": b.serie,
                "tipo": b.tipo,
                "monto_bs": b.monto_bs,
                "digital": b.entregada_digital,
                "fisica": b.entregada_fisica,
                "vence_procesal": vence_str,
                "estado_boleta": est_bol,
            })

        return {
            "nurej": exp.nurej,
            "frente": exp.frente,
            "caratula": exp.caratula,
            "sede": exp.sede,
            "bloqueo_plataforma": exp.bloqueo_plataforma,
            "plazo_parte_resumen": info_plazo,
            "memoriales": mems_out,
            "boletas": bols_out,
            "alertas": alertas,
            "conminar": conminar,
            "entregar_total_boletas": entregar_boletas or len(exp.boletas) > 0 or len(exp.memoriales) > 0,
        }


# ==============================================================================
# 5. REDACTOR FORENSE A4 ESCALA DE GRISES + FIRMAS GRAFICAS + DOCX EDITABLE
# ==============================================================================
def _fit_sig(path_png: Path, max_w: float, max_h: float):
    if not path_png.is_file():
        return Spacer(max_w, max_h)
    from PIL import Image
    with Image.open(path_png) as im:
        w, h = im.size
    ratio = min(max_w / float(w), max_h / float(h))
    return RLImage(str(path_png), width=w * ratio, height=h * ratio)


class ExportadorForenseOficio:
    @staticmethod
    def _encabezado_y_exordio(exp: ExpedienteAuditado) -> tuple:
        d = DATOS_LITIGANTE
        if exp.fuero == "PENAL_JL":
            autoridad = f"SENOR FISCAL DE MATERIA / FISCAL DEPARTAMENTAL DE CHUQUISACA ({exp.sede.upper()}).-"
            id_causa = f"CASO / CUD: {exp.nurej}"
            exordio = (
                f"{d['titular_civil']}, mayor de edad, habil por derecho, con C.I. Nro. {d['ci']}, "
                f"en calidad de denunciante, querellante y victima constituida al amparo de los Articulos "
                f"11, 76, 79 y 290 de la Ley Nro. 1970, bajo el patrocinio profesional del {d['abogado_patrocinante']} "
                f"(Matricula RPA Nro. {d['rpa']}), dentro de la causa penal {exp.caratula}, ante Su Autoridad con respeto expongo y solicito:"
            )
        elif exp.fuero == "LABORAL":
            autoridad = f"SENOR(A) JUEZ / SALA DE {exp.sede.upper()} DE LA CAPITAL (SUCRE).-"
            id_causa = f"NUREJ: {exp.nurej}"
            exordio = (
                f"1) {d['rep_legal_srl']}, mayor de edad, habil por derecho, unico Representante Legal vigente "
                f"de la razon social empleadora {d['empresa_srl']}, con Matricula SEPREC y NIT Nro. {d['nit_seprec_srl']}, "
                f"segun {d['poder_srl']}; y 2) {d['titular_civil']}, C.I. Nro. {d['ci']}, compareciendo unica y "
                f"exclusivamente bajo reserva expresa del velo societario y separacion patrimonial del Articulo 195 "
                f"del Codigo de Comercio, SCP 0140/2019-S2 y Cosa Juzgada del Auto de Vista Firme Nro. 131/2026 sin "
                f"asumir legitimacion pasiva personal; ambos bajo el patrocinio del {d['abogado_patrocinante']} "
                f"(RPA Nro. {d['rpa']}), dentro del proceso {exp.caratula}, ante Su Autoridad exponemos y pedimos:"
            )
        elif exp.fuero == "DISCIPLINARIO":
            autoridad = f"SENOR(A) JUEZ(A) / SALA DISCIPLINARIA DEL CONSEJO DE LA MAGISTRATURA ({exp.sede.upper()}).-"
            id_causa = f"NUREJ DISCIPLINARIO: {exp.nurej}"
            exordio = (
                f"{d['titular_civil']}, con C.I. Nro. {d['ci']}, compareciendo por si solo y por derecho "
                f"propio conforme al Articulo 195 Paragrafo I de la Ley Nro. 025 y Articulo 43 del Acuerdo "
                f"Nro. 020/2018, asistido por el {d['abogado_patrocinante']} (Matricula RPA Nro. {d['rpa']}), "
                f"dentro del proceso disciplinario {exp.caratula}, ante Su Autoridad solicito:"
            )
        else:
            autoridad = f"SENOR(A) JUEZ / TRIBUNAL DE {exp.sede.upper()} DE LA CAPITAL (SUCRE).-"
            id_causa = f"NUREJ: {exp.nurej}"
            exordio = (
                f"{d['titular_civil']}, mayor de edad, habil por derecho, con C.I. Nro. {d['ci']}, "
                f"compareciendo por derecho propio e interes legitimo directo (Articulos 14 Paragrafo IV, "
                f"24, 56, 115 Paragrafos I y II y 119 Paragrafo II de la Constitucion Politica del Estado), "
                f"bajo el patrocinio profesional del {d['abogado_patrocinante']} (Matricula RPA Nro. {d['rpa']}), "
                f"dentro del proceso {exp.caratula}, ante Su Autoridad con debido respeto expongo y pido:"
            )
        return autoridad, id_causa, exordio

    @classmethod
    def redactar_memorial_unificado_auditoria(cls, exp: ExpedienteAuditado, aud: Dict) -> List[str]:
        d = DATOS_LITIGANTE
        autoridad, id_causa, exordio = cls._encabezado_y_exordio(exp)
        plataforma_nombre = "Ecosistema Justicia Libre (JL)" if exp.fuero == "PENAL_JL" else f"Sistema SIREJ React (RPA Nro. {d['rpa']} y clave Web-ID)"

        parrafos = [
            id_causa,
            autoridad,
            f"PROCESO: {exp.caratula}",
            "",
            "SUMA SIMETRICA NUMERADA:",
            "1.- CONMINA PRONUNCIAMIENTO EXPRESO MEDIANTE AUTO INTERLOCUTORIO MOTIVADO POR VENCIMIENTO DE PLAZO LEGAL (ARTICULOS 209, 210, 211 Y 212 DE LA LEY NRO. 439 Y ARTICULO 128 DE LA LEY NRO. 025).",
            f"2.- EXIGE ALTA Y HABILITACION INMEDIATA EN {plataforma_nombre.upper()} SUPERANDO EL BLOQUEO INFORMATICO ({exp.bloqueo_plataforma}).",
            "3.- RATIFICA INGRESO DE MEMORIALES Y ENTREGA FORMALMENTE EN DOBLE VIA (DIGITAL Y FISICA ORIGINAL) LA TOTALIDAD DE BOLETAS, TIMBRES, RECAUDOS (ART. 259 NUM. 2 Y ART. 263.I CPC) Y CERTIFICADOS QR (ART. 78.I LEY NRO. 164).",
            "OTROSIES.- Domicilio telematico obligatorio y constancia detallada de cargo en ventanilla.",
            "",
            exordio,
            "",
            "I. AUDITORIA OBJETIVA DE PLAZOS, MEMORIALES INGRESADOS Y ESTADO DIGITAL.-",
            f"De la verificacion material practicada el {datetime.now().strftime('%d/%m/%Y')} sobre la causa {exp.nurej}, consta en plataforma el estado '{exp.bloqueo_plataforma}'. Se reclama y ratifica en su integridad el pronunciamiento expreso sobre los siguientes escritos:",
        ]

        if exp.memoriales:
            for idx, m in enumerate(exp.memoriales, 1):
                parrafos.append(
                    f"  {idx}) Memorial: {m.suma} | Fecha: {m.fecha_ingreso} | Via: {m.via} | Cargo: {m.cargo} | Estado: {m.estado} ({m.detalle_estado or 'Pendiente de resolucion motivada'})."
                )
        else:
            parrafos.append("  1) Escrito principal de apersonamiento, habilitacion telematica y peticion de fondo presentado conjuntamente.")

        parrafos.extend([
            "",
            "II. ENTREGA Y ARRIME TOTAL EN DOBLE VIA DE BOLETAS, RECAUDOS Y DOCUMENTOS CON CODIGO QR.-",
            "Para evitar cualquier extravio de adjuntos o pretexto de falta de provision o caducidad administrativa, se deja constancia e incrustacion digital y fisica del siguiente detalle:",
        ])

        if exp.boletas:
            for idx, b in enumerate(exp.boletas, 1):
                parrafos.append(
                    f"  {idx}) Tipo: {b.tipo} | Serie/Comprobante Nro.: {b.serie} | Monto: Bs. {b.monto_bs:.2f} | Fecha: {b.fecha_pago}."
                )
        else:
            parrafos.append("  1) Instrumentales publicas estatales con verificacion optica QR en linea en tres segundos (Articulo 78.I de la Ley Nro. 164 y Articulo 148.III de la Ley Nro. 439).")

        parrafos.extend([
            "",
            "III. FUNDAMENTACION JURIDICA Y CONMINATORIA DE SANEAMIENTO TELEMATICO.-",
            "Por mandato de los Articulos 24, 115 Paragrafo II y 180 Paragrafo I de la Constitucion Politica del Estado, Articulos 42, 72 Paragrafo IV, 82 Paragrafo I, 83 Paragrafo II, 100, 105 Paragrafo II, 106 Paragrafo I, 113 Paragrafo I, 148 Paragrafo III, 209, 210, 211, 212, 259 numeral 2 y 263 Paragrafo I de la Ley Nro. 439, Articulos 17, 94, 95 y 128 de la Ley Nro. 025, Articulo 78 Paragrafo I de la Ley Nro. 164, Ley Nro. 1080 de Ciudadania Digital y las Sentencias Constitucionales Plurinacionales SC 1845/2004-R, SCP 1662/2012, SCP 0427/2013 y SCP 0114/2025-S2, toda autoridad tiene el deber inexcusable de resolver mediante resolucion fundamentada dentro de plazo legal, habilitar el acceso irrestricto al expediente electronico y tener por cumplida la entrega oportuna de recaudos, boletas y memoriales.",
            "",
            "IV. PETITORIO CONCRETO.-",
            "PRIMERO.- Disponer el pase inmediato a despacho y pronunciar resolucion expresa, motivada y congruente respecto a los memoriales detallados en el Capitulo I.",
            f"SEGUNDO.- Ordenar por Secretaria en el dia el ALTA Y HABILITACION INMEDIATA en el {plataforma_nombre} dentro de la causa {exp.nurej}.",
            "TERCERO.- Tener por formal, integra y tempestivamente entregados en doble via los timbres, boletas de recaudos y certificados con codigo QR individualizados en el Capitulo II.",
            "",
            f"OTROSI PRIMERO (DOMICILIO PROCESAL FISICO Y TELEMATICO OBLIGATORIO).- Domicilio fisico en {d['domicilio_fisico']} y domicilio telematico obligatorio en Casillero SIREJ RPA Nro. {d['rpa']}, WhatsApp {d['whatsapp']} y Ciudadania Digital C.I. {d['ci']}.",
            "",
            "OTROSI SEGUNDO (SELLO DE CARGO CON HORA EXACTA Y RECUENTO DE ORIGINALES).- Conforme a los Articulos 94 y 95 de la Ley Nro. 025, solicito consignar en la copia de recepcion FECHA, HORA Y MINUTO EXACTO (sin espacios en blanco) y cantidad de boletas y fojas recibidas.",
            "",
            f"Sucre, {datetime.now().strftime('%d de noviembre de %Y')}.",
        ]
        )
        return parrafos

    @classmethod
    def exportar_pdf_y_docx(cls, exp: ExpedienteAuditado, aud: Dict) -> tuple:
        if exp.nurej in NO_APERSONAR:
            return ("OMITIDO_SOLO_AUDITORIA", "OMITIDO", 0)

        DIR_PDF_SALIDA.mkdir(parents=True, exist_ok=True)
        DIR_PDF_A4_FIRMADOS.mkdir(parents=True, exist_ok=True)
        DIR_DOCX_SALIDA.mkdir(parents=True, exist_ok=True)
        carpeta_scan = DIR_BOLETAS_SCAN / str(exp.nurej)
        carpeta_scan.mkdir(parents=True, exist_ok=True)

        marca_tiempo = datetime.now().strftime("%Y%m%d_%H%M")
        base_nombre = f"AUDITORIA_CONMINATORIA_ENTREGA_{exp.nurej}_{marca_tiempo}"
        ruta_pdf_limpio = DIR_PDF_SALIDA / f"{base_nombre}_A4.pdf"
        ruta_pdf_firmado = DIR_PDF_A4_FIRMADOS / f"FIRMADO_{base_nombre}_A4.pdf"
        ruta_docx_final = DIR_DOCX_SALIDA / f"{base_nombre}.docx"

        parrafos = cls.redactar_memorial_unificado_auditoria(exp, aud)

        # 1. Generar DOCX editable en A4 (5,0 cm superior Página 1 / 3,0 cm simétricos)
        doc = Document()
        sec = doc.sections[0]
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.different_first_page_header_footer = True
        sec.top_margin = Cm(5.0)
        sec.bottom_margin = Cm(3.0)
        sec.left_margin = Cm(3.0)
        sec.right_margin = Cm(3.0)

        for linea in parrafos:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            es_tit = linea.startswith(("SENOR", "NUREJ", "CASO", "PROCESO:", "SUMA", "1.-", "2.-", "3.-", "OTROSI", "I.", "II.", "III.", "IV."))
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if es_tit else WD_ALIGN_PARAGRAPH.JUSTIFY
            run = p.add_run(linea)
            run.bold = es_tit
            run.font.name = "Times New Roman"
            run.font.size = Pt(12)
        doc.save(str(ruta_docx_final))

        # 2. Generar PDF A4 Escala de Grises (5,0 cm margen superior Página 1 y 4,6 cm Páginas 2+)
        W, H = A4
        estilos = getSampleStyleSheet()
        est_normal = ParagraphStyle("FN", parent=estilos["Normal"], fontName="Times-Roman", fontSize=12.0, leading=15.6, alignment=TA_JUSTIFY, spaceAfter=5)
        est_negrita = ParagraphStyle("FB", parent=estilos["Normal"], fontName="Times-Bold", fontSize=12.0, leading=15.6, alignment=TA_LEFT, spaceAfter=5)
        est_sig = ParagraphStyle("FS", parent=estilos["Normal"], fontName="Times-Bold", fontSize=9.4, leading=11.8, alignment=TA_CENTER)

        def _on_page(c, d_doc):
            c.saveState()
            c.setLineWidth(0.5)
            c.line(3.0 * cm, 2.3 * cm, W - 3.0 * cm, 2.3 * cm)
            c.setFont("Times-Roman", 10.5)
            c.drawCentredString(W / 2.0, 1.7 * cm, str(d_doc.page))
            if d_doc.page > 1:
                c.setFont("Times-Bold", 8.5)
                c.drawCentredString(W / 2.0, H - 4.15 * cm, f"NUREJ / CAUSA: {exp.nurej}  |  PATROCINIO RPA N° 5571820JCSG")
                c.line(3.0 * cm, H - 4.35 * cm, W - 3.0 * cm, H - 4.35 * cm)
            c.restoreState()

        def _compilar_pdf_bytes(con_firmas: bool) -> bytes:
            buf = io.BytesIO()
            bdoc = BaseDocTemplate(buf, pagesize=A4, title=base_nombre)
            f1 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 8.0 * cm, id="f1", leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
            f2 = Frame(3.0 * cm, 3.0 * cm, W - 6.0 * cm, H - 7.6 * cm, id="f2", leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
            bdoc.addPageTemplates([
                PageTemplate(id="P1", frames=[f1], onPage=_on_page, autoNextPageTemplate="P2"),
                PageTemplate(id="P2", frames=[f2], onPage=_on_page),
            ])
            story = [HRFlowable(width="100%", thickness=0.9, color=colors.black, spaceAfter=5)]
            for linea in parrafos:
                if not linea.strip():
                    story.append(Spacer(1, 0.16 * cm))
                    continue
                seg = escape(linea)
                es_t = linea.startswith(("SENOR", "NUREJ", "CASO", "PROCESO:", "SUMA", "1.-", "2.-", "3.-", "OTROSI", "I.", "II.", "III.", "IV."))
                story.append(Paragraph(seg, est_negrita if es_t else est_normal))

            story.append(Spacer(1, 0.35 * cm))
            s_t = DIR_FIRMAS / "firma_ignacio_limpia.png"
            s_m = DIR_FIRMAS / "firma_marvin_limpia.png"
            s_a = DIR_FIRMAS / "firma_abogado_limpia.png"
            if exp.fuero == "LABORAL":
                top = [_fit_sig(s_m, 4.4 * cm, 2.1 * cm), _fit_sig(s_t, 4.4 * cm, 2.1 * cm), _fit_sig(s_a, 4.8 * cm, 2.2 * cm)] if con_firmas else [Spacer(4.4 * cm, 2.0 * cm)] * 3
                t_sig = Table([
                    top,
                    [
                        Paragraph("LIC. MARVIN G. MEDRANO CHAMOSO<br/>Rep. Legal VASER LIPO CENTER S.R.L.<br/>NIT/SEPREC 183728027", est_sig),
                        Paragraph("DR. IGNACIO P. TAPIA VARGAS<br/>C.I. 1115682 CH. · AD CAUTELAM<br/>(Reserva Velo Art. 195 C.Com.)", est_sig),
                        Paragraph("DR. JULIO CESAR SAAVEDRA G.<br/>ABOGADO PATROCINANTE<br/>RPA N° 5571820JCSG", est_sig),
                    ],
                ], colWidths=[4.9 * cm, 4.9 * cm, 5.2 * cm])
            else:
                top = [_fit_sig(s_t, 5.0 * cm, 2.2 * cm), _fit_sig(s_a, 5.2 * cm, 2.2 * cm)] if con_firmas else [Spacer(5.0 * cm, 2.0 * cm)] * 2
                t_sig = Table([
                    top,
                    [
                        Paragraph("DR. IGNACIO PASTOR TAPIA VARGAS<br/>C.I. N° 1115682 CH. — Compareciente", est_sig),
                        Paragraph("DR. JULIO CESAR SAAVEDRA GONZALES<br/>ABOGADO PATROCINANTE · RPA N° 5571820JCSG", est_sig),
                    ],
                ], colWidths=[7.5 * cm, 7.5 * cm])
            t_sig.setStyle(TableStyle([
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, 0), "BOTTOM"),
                ("LINEABOVE", (0, 1), (-1, 1), 0.6, colors.black),
                ("TOPPADDING", (0, 1), (-1, 1), 4),
            ]))
            story.append(KeepTogether([t_sig]))
            bdoc.build(story)
            return buf.getvalue()

        ruta_pdf_limpio.write_bytes(_compilar_pdf_bytes(con_firmas=False))

        # 3. Ejemplar firmado + fusión de boletas/QR escaneadas
        w_firm = PdfWriter()
        for pg in PdfReader(io.BytesIO(_compilar_pdf_bytes(con_firmas=True))).pages:
            w_firm.add_page(pg)
        anexos_pdf = sorted(carpeta_scan.glob("*.pdf"))
        anexo_qr_std = ANEXO_LAB_QR if exp.fuero == "LABORAL" else ANEXO_CIV_QR
        fuentes_extra = anexos_pdf if anexos_pdf else ([anexo_qr_std] if anexo_qr_std.is_file() else [])
        for arch_ex in fuentes_extra:
            for pg in PdfReader(str(arch_ex)).pages:
                w_firm.add_page(pg)
        with open(ruta_pdf_firmado, "wb") as fh:
            w_firm.write(fh)

        return ruta_pdf_limpio.name, ruta_docx_final.name, len(anexos_pdf)


# ==============================================================================
# 6. BOVEDA SEMILLA UNIFICADA Y SINCRONIZADA CON CEREBRO_SIREJ.DB (27/11/2026)
# ==============================================================================
def cargar_o_crear_boveda() -> List[ExpedienteAuditado]:
    BOVEDA_AUDITORIA.mkdir(parents=True, exist_ok=True)

    semilla = [
        ExpedienteAuditado(
            nurej="10171640",
            frente="POKONAS_CIVIL_COACTIVO_J8",
            caratula="Franklin Rojas (+) y Miriam Cabrera c/ Ignacio Tapia Vargas (Casa Pokonas)",
            sede="Juzgado Publico Civil y Comercial 8vo",
            fuero="CIVIL",
            bloqueo_plataforma="BLOQUEADO_NO_REGISTRADO_PARTE_ID_MENOS_999",
            tiene_web_id=False,
            plazo_parte={"acto": "Doble Cerrojo contra Decreto fs. 780 vta. notificado hoy 27/11/2026 (Aclaracion NUREJ unico + Reposicion con Apelacion)", "fecha_notif": "2026-11-27 09:40", "unidad": "DIAS", "cantidad": 3},
            memoriales=[
                MemorialItem("POK-10171640-FS775", "Incidente Reduccion Embargo a 1/3 (AI 1069/2026) y Alta SIREJ", "2026-11-24 16:00", "FISICO_BARANDILLA", "18597343", "ACEPTADO_PROVEIDO", "AUTO_5D", "Decreto evasivo 26/11/2026 fs. 780 vta.: Previamente aclare NUREJ bajo conminatoria de multas"),
                MemorialItem("POK-10171640-DOBLE", "Cumple Aclaracion Previa + Reposicion con Apelacion + Exige AI 1/3 y Alta SIREJ", "2026-11-27 13:20", "DOBLE_VIA", "LISTO_ENVIO_HOY", "PENDIENTE_BANDEJA", "AUTO_5D", "Paquete firmado 01 con pruebas de bloqueo 27/11/2026"),
            ],
            boletas=[
                BoletaItem("QR-CONSORCIO-901A4BUK1U", "CERTIFICADO_QR", 130.0, "2026-11-06 10:00", None, True, True)
            ],
        ),
        ExpedienteAuditado(
            nurej="10171639",
            frente="LA_FLORIDA_CIVIL_COACTIVO_J13",
            caratula="Franklin Rojas (+) y Miriam Cabrera c/ Ignacio Tapia Vargas (Lote La Florida)",
            sede="Juzgado Publico Civil y Comercial 13vo",
            fuero="CIVIL",
            bloqueo_plataforma="BLOQUEADO_NO_REGISTRADO_PARTE_ID_MENOS_999",
            tiene_web_id=False,
            memoriales=[
                MemorialItem("POK-10171639-APER", "Apersonamiento Conjunto Poder 186/2026 QR y Resguardo CDJ Bs. 90.454", "2026-11-26 23:01", "SIREJ_WEB", "18611732", "INGRESADO_SIN_PROVEER", "DECRETO_24H", "Enviado por modulo Archivo SIREJ")
            ],
            boletas=[
                BoletaItem("CDJ-0113670-0113669", "DEPOSITO_CDJ", 90454.0, "2026-10-29 11:00", None, True, True)
            ],
        ),
        ExpedienteAuditado(
            nurej="1070782",
            frente="POKONAS_ADJUDICACION_1_3_J8",
            caratula="Juan Felix Conde Angulo (+) c/ Walter Pacheco Zarate (AI 1069/2026 fs. 669-670)",
            sede="Juzgado Publico Civil y Comercial 8vo",
            fuero="CIVIL",
            bloqueo_plataforma="BLOQUEADO_TERCERO_ADJUDICATARIO",
            tiene_web_id=False,
            memoriales=[
                MemorialItem("POK-1070782-APER", "Apersonamiento Adjudicatario Asiento A-5 y Entrega Fotocopias AI 1069/2026", "2026-11-26 22:58", "SIREJ_WEB", "18611730", "INGRESADO_SIN_PROVEER", "DECRETO_24H", "Enviado por modulo Archivo SIREJ")
            ],
        ),
        ExpedienteAuditado(
            nurej="10208118",
            frente="POKONAS_ORDINARIO_DESALOJO_J11",
            caratula="Ignacio Tapia Vargas c/ Jaime Eduardo Santiestevez Padilla (Reivindicacion 100% y Desalojo)",
            sede="Juzgado Publico Civil y Comercial 11vo",
            fuero="CIVIL",
            bloqueo_plataforma="HABILITADO_ROTULO_ERRONEO_DENUNCIANTE",
            tiene_web_id=False,
            memoriales=[
                MemorialItem("POK-10208118-SKILL06", "Apersonamiento 100% Alodial Asiento A-10 + SKILL_06 + Impulso Auto Admision", "2026-11-27 13:20", "DOBLE_VIA", "LISTO_ENVIO_HOY", "PENDIENTE_BANDEJA", "AUTO_5D", "Notificado SIREJ-Web 26/11/2026 07:30:18 Seg. 18605645")
            ],
        ),
        ExpedienteAuditado(
            nurej="PENAL_JL",
            frente="CREDIOFF_PENAL_FISCALIA_JL",
            caratula="Querella Penal Orden Publico c/ CREDIOFF F & M (Art. 363 quater, 337, 346 bis, 199 y 203 CP)",
            sede="Fiscalia Departamental de Chuquisaca - Justicia Libre",
            fuero="PENAL_JL",
            bloqueo_plataforma="SISTEMA_JUSTICIA_LIBRE_CUD",
            tiene_web_id=False,
            memoriales=[
                MemorialItem("POK-PENAL-JL", "Querella Definitiva Banca Clandestina, Estelionato Agravado y Certificacion Art. 400.II CPC", "2026-11-26 22:35", "JUSTICIA_LIBRE", "PORTAFOLIO_JL", "INGRESADO_SIN_PROVEER", "DECRETO_24H", "Exigir requerimiento y certificacion Art. 400.II CPC")
            ],
        ),
        ExpedienteAuditado(
            nurej="10147359",
            frente="BANCO_GANADERO_J7_Y_SALA2",
            caratula="Banco Ganadero S.A. c/ Ignacio Tapia Vargas (Sorteado hoy 08:58 Vocal 1 Sala Civil 2da)",
            sede="Juzgado Publico Civil 7mo y Sala Civil Segunda",
            fuero="CIVIL",
            bloqueo_plataforma="HABILITADO_SIN_WEB_ID_COMPLETO",
            tiene_web_id=False,
            plazo_parte={"acto": "Seguimiento Vocal Relatora Dra. Sandra Medrano (sorteada 27/11 08:58) y subida 6 Cargos post fs. 3611", "fecha_notif": "2026-11-27 08:58", "unidad": "DIAS", "cantidad": 3},
            memoriales=[
                MemorialItem("GAN-SALA2-TOMOS", "Dossier Espejo Tomos I-III y Adulto Mayor Asiento B-2 en Sala Civil 2da", "2026-11-26 12:35", "SIREJ_WEB", "18608457-18608522", "INGRESADO_SIN_PROVEER", "AUTO_5D", "Hoy 27/11 08:58:41 sorteada Dra. Sandra Medrano Bautista"),
                MemorialItem("GAN-J7-ESPEJOS", "Memoriales Espejo Dr. Tapia, Sra. Lucia Vargas (80a) y Yoselin Rosales (DNA 4301)", "2026-11-27 13:20", "SIREJ_WEB", "LISTO_ENVIO_HOY", "PENDIENTE_BANDEJA", "AUTO_5D", "SEPREC QR 9W29XVMAN6 + VIS 10025 + Art. 427.II-IV CPC"),
            ],
            boletas=[
                BoletaItem("REC-GAN-18557439", "RECAUDOS_48H", 50.0, "2026-11-16 10:55", "2026-11-14 16:00", True, True),
                BoletaItem("QR-9W29XVMAN6", "CERTIFICADO_QR", 130.0, "2026-11-06 10:00", None, True, True),
            ],
        ),
        ExpedienteAuditado(
            nurej="10137920",
            frente="BANCO_BISA_J14_Y_SALA2",
            caratula="Banco BISA S.A. c/ Ignacio Tapia Vargas (AV 674/2.026 y Auto Simple 1261)",
            sede="Juzgado Publico Civil 14vo y Sala Civil Segunda",
            fuero="CIVIL",
            bloqueo_plataforma="HABILITADO",
            tiene_web_id=True,
            memoriales=[
                MemorialItem("BISA-24H-AV674", "Explicacion, Complementacion y Enmienda 24h AV 674/2.026 y Ejecucion Auto 1261", "2026-11-26 18:11", "SIREJ_WEB", "18611384", "INGRESADO_SIN_PROVEER", "AUTO_5D", "Radicado tempestivamente en Sala Civil 2da y J14")
            ],
            boletas=[
                BoletaItem("QR-6MN94L5MM5", "CERTIFICADO_QR", 130.0, "2026-11-06 09:30", None, True, True)
            ],
        ),
        ExpedienteAuditado(
            nurej="10137921",
            frente="BANCO_BISA_J11_ACUMULACION",
            caratula="Banco BISA S.A. c/ Ignacio Tapia Vargas (Suspension por Acumulacion Art. 346.IV CPC al J14)",
            sede="Juzgado Publico Civil y Comercial 11vo",
            fuero="CIVIL",
            bloqueo_plataforma="BLOQUEADO_NO_REGISTRADO_PARTE_ID_MENOS_999",
            tiene_web_id=False,
            memoriales=[
                MemorialItem("BISA11-05B", "Impersoneria SEPREC 1199706 QR 6MN94L5MM5, AV 674/2.026 y Suspension Acumulacion J14", "2026-11-27 13:20", "SIREJ_WEB", "LISTO_ENVIO_HOY", "PENDIENTE_BANDEJA", "AUTO_5D", "Previo apersonamiento Archivo 18611733")
            ],
            boletas=[
                BoletaItem("QR-6MN94L5MM5", "CERTIFICADO_QR", 130.0, "2026-11-06 09:30", None, True, False)
            ],
        ),
        ExpedienteAuditado(
            nurej="10122780",
            frente="HOFFMANN_TERCERIA_USD90000_J14",
            caratula="Proceso Hoffmann — Terceria Derecho Preferente Asiento B-8 USD 90.000 (QR D0YMRD5UAn07)",
            sede="Juzgado Publico Civil 14vo y Sala Civil",
            fuero="CIVIL",
            bloqueo_plataforma="BLOQUEADO_NO_REGISTRADO_PARTE_ID_MENOS_999",
            tiene_web_id=False,
            memoriales=[
                MemorialItem("HOFF-SALA-TOMOS", "Tomos I y II Dossier Espejo en Sala Civil + Espejo 03C en Juzgado 14", "2026-11-26 12:47", "SIREJ_WEB", "CARGO_PLATAFORMA", "INGRESADO_SIN_PROVEER", "AUTO_5D", "Congelamiento Bs. 205.000 y rechazo planilla Bs. 392.088")
            ],
        ),
        ExpedienteAuditado(
            nurej="10121458",
            frente="FAMILIA_PALACIOS_SUSPENSIVO_FAM3",
            caratula="Incidente Honorarios Orlando Palacios Terrazas (Alzada Suspensiva Auto 169 fs. 1794)",
            sede="Juzgado Publico de Familia 3ro y Sala de Familia",
            fuero="CIVIL",
            bloqueo_plataforma="BLOQUEADO_NO_REGISTRADO_PARTE_ID_MENOS_999",
            tiene_web_id=False,
            memoriales=[
                MemorialItem("PAL-FAM3-14", "Efecto Suspensivo Auto 169, Confesiones fs. 1752 y 1793 (20 Casos) y Alta SIREJ", "2026-11-27 13:20", "DOBLE_VIA", "LISTO_ENVIO_HOY", "PENDIENTE_BANDEJA", "DECRETO_24H", "Recaudos entregados el 23/11/2026")
            ],
            boletas=[
                BoletaItem("REC-FAM3-23NOV", "RECAUDOS_48H", 50.0, "2026-11-23 11:00", None, True, True)
            ],
        ),
        ExpedienteAuditado(
            nurej="10110331",
            frente="MARCELA_VARGAS_LABORAL_J4_SALA1",
            caratula="Marcela Ivonne Vargas Vargas c/ Vaser Lipo Center S.R.L. (Causa 30/21)",
            sede="Juzgado 4to del Trabajo y Sala Social 1ra",
            fuero="LABORAL",
            bloqueo_plataforma="HABILITADO",
            tiene_web_id=True,
            memoriales=[
                MemorialItem("MARC-10A-10B", "Ejecucion 5 Llaves AV 157/2026 en Espejo con AV 131/2026 y Sobreseimiento Penal", "2026-11-27 06:47", "SIREJ_WEB", "CARGO_20261127_0647", "INGRESADO_SIN_PROVEER", "AUTO_5D", "Radicado hoy en Sala Social 1ra y Juzgado 4to Laboral")
            ],
            boletas=[
                BoletaItem("TIMBRE-17740213", "TIMBRE_DAF", 25.0, "2026-11-12 09:40", "2026-11-11 16:00", True, True),
                BoletaItem("TIMBRE-17935763", "RECAUDOS_48H", 50.0, "2026-11-12 09:42", "2026-11-11 16:00", True, True),
            ],
        ),
        ExpedienteAuditado(
            nurej="10140091",
            frente="CNS_COACTIVO_091_J3_SALA1",
            caratula="Caja Nacional de Salud c/ Vaser Lipo Center S.R.L. (Cosa Juzgada AV Firme 131/2026)",
            sede="Juzgado 3ro del Trabajo y Sala Social 1ra",
            fuero="LABORAL",
            bloqueo_plataforma="HABILITADO_FALTA_SRL_EN_LISTA_PARTES",
            tiene_web_id=False,
            memoriales=[
                MemorialItem("CNS-11A-11B", "Cumplimiento Inmodificable Cosa Juzgada AV 131/2026 y Velo Art. 195 C.Com.", "2026-11-27 06:49", "SIREJ_WEB", "CARGO_20261127_0649", "INGRESADO_SIN_PROVEER", "AUTO_5D", "Radicado hoy en Sala Social 1ra y Juzgado 3ro Laboral")
            ],
        ),
        ExpedienteAuditado(
            nurej="10209417",
            frente="CARLA_LOAYZA_LABORAL_J3_SALA1",
            caratula="Carla Valeria Loayza Reyes Ortiz c/ Vaser Lipo Center S.R.L. (Causa 47/2026)",
            sede="Juzgado 3ro del Trabajo y Sala Social 1ra",
            fuero="LABORAL",
            bloqueo_plataforma="BLOQUEADO_NO_REGISTRADO_PARTE_ID_MENOS_999",
            tiene_web_id=False,
            memoriales=[
                MemorialItem("CARLA-QUEJA-07B", "Queja Sala Social 1ra (18611718) + Espejo J3 Compulsa y Demolicion Multa Bs. 1.000", "2026-11-27 06:51", "SIREJ_WEB", "18611718", "INGRESADO_SIN_PROVEER", "AUTO_5D", "Multa suspendida por falta de ejecutoria Arts. 216 y 398 CPC")
            ],
        ),
        ExpedienteAuditado(
            nurej="10169733",
            frente="SARAH_LOAYZA_LABORAL_J3_SALA1",
            caratula="Sarah Irma Loayza Rojas c/ Vaser Lipo Center S.R.L. (Causa 63/2024)",
            sede="Juzgado 3ro del Trabajo y Sala Social 1ra",
            fuero="LABORAL",
            bloqueo_plataforma="HABILITADO_FALTA_SRL_EN_LISTA_PARTES",
            tiene_web_id=False,
            memoriales=[
                MemorialItem("SARAH-QUEJA-06B", "Queja Sala Social 1ra (18611679) + Espejo J3 Ejecucion Auto 20/2026 y Velo Art. 195", "2026-11-27 13:20", "SIREJ_WEB", "18611679", "PENDIENTE_BANDEJA", "AUTO_5D", "Queja ya en Sala Social 1ra; subiendo espejo 06B a J3")
            ],
        ),
        ExpedienteAuditado(
            nurej="10216301",
            frente="MAGISTRATURA_JD1_OBSERVADO_HOY",
            caratula="Denuncia Disciplinaria Ley 025 c/ Dra. Grenny Bolling (Notificado hoy 27/11 11:09:30)",
            sede="Juzgado Disciplinario 1ro de Chuquisaca",
            fuero="DISCIPLINARIO",
            bloqueo_plataforma="HABILITADO",
            tiene_web_id=True,
            plazo_parte={"acto": "Subsanacion 72h AUTO (observacion) notificado hoy 27/11/2026 11:09:30", "fecha_notif": "2026-11-27 11:09", "unidad": "DIAS", "cantidad": 3},
            memoriales=[
                MemorialItem("MAG-08B-10216301", "Subsanacion Tempestiva 72h Informalismo Art. 7.VII Acuerdo 020/2018 + 4 Ejemplares + QR", "2026-11-27 13:20", "SIREJ_WEB", "LISTO_ENVIO_HOY", "PENDIENTE_BANDEJA", "AUTO_5D", "Vence miercoles 02/12/2026; se sube hoy mismo")
            ],
        ),
        ExpedienteAuditado(
            nurej="10216299",
            frente="MAGISTRATURA_JD2_FALTA_GRAVISIMA",
            caratula="Denuncia Disciplinaria Falta Gravisima c/ Dra. Grenny Bolling (PRESENTADO)",
            sede="Juzgado Disciplinario 2do de Chuquisaca",
            fuero="DISCIPLINARIO",
            bloqueo_plataforma="HABILITADO",
            tiene_web_id=True,
            memoriales=[
                MemorialItem("MAG-08C-10216299", "Complementacion Preventiva 72h Taxatividad 1-a-1 + AV 131/2026 + QR", "2026-11-27 13:20", "SIREJ_WEB", "LISTO_ENVIO_HOY", "PENDIENTE_BANDEJA", "AUTO_5D", "Estado PRESENTADO 25/11/2026 13:10:14")
            ],
        ),
        ExpedienteAuditado(
            nurej="10216352",
            frente="MAGISTRATURA_JD1_RECIBIDO_HOY",
            caratula="Denuncia Disciplinaria Ley 025 c/ Dra. Grenny Bolling (Recibido hoy 27/11 11:54:09)",
            sede="Juzgado Disciplinario 1ro de Chuquisaca",
            fuero="DISCIPLINARIO",
            bloqueo_plataforma="HABILITADO",
            tiene_web_id=True,
            memoriales=[
                MemorialItem("MAG-08D-10216352", "Complementacion Preventiva Inmediata 72h Taxatividad 1-a-1 + AV 131/2026 + QR", "2026-11-27 13:20", "SIREJ_WEB", "LISTO_ENVIO_HOY", "PENDIENTE_BANDEJA", "AUTO_5D", "Recepcionado hoy 27/11/2026 11:54:09 en JD 1ro")
            ],
        ),
        ExpedienteAuditado(
            nurej="10215137",
            frente="MAGISTRATURA_JD2_TRAMITE_40_2026",
            caratula="Denuncia Disciplinaria Tramite 40/2026 c/ Juzgado 7mo Civil (Retencion >144h y fs. 3611)",
            sede="Juzgado Disciplinario 2do de Chuquisaca",
            fuero="DISCIPLINARIO",
            bloqueo_plataforma="HABILITADO",
            tiene_web_id=True,
            memoriales=[
                MemorialItem("MAG-08A-10215137", "Arrime Sobreviniente Retencion >144h, Hora en Blanco fs. 3611 y Sorteo Sala Civil 2da", "2026-11-27 13:20", "SIREJ_WEB", "LISTO_ENVIO_HOY", "PENDIENTE_BANDEJA", "AUTO_5D", "Medida precautoria verificacion libros Art. 197 Ley 025")
            ],
        ),
    ]

    # Load-and-merge no destructivo: preservar registros existentes en matriz_maestra_procesos.json
    # (especialmente cruces en vivo SIREJ, boletas recepcionadas y PDFs SHA-256)
    mapa_existente: Dict[str, ExpedienteAuditado] = {}
    orden_nurejs: List[str] = []
    if ARCHIVO_MATRIZ_JSON.is_file():
        try:
            raw_prev = json.loads(ARCHIVO_MATRIZ_JSON.read_text(encoding="utf-8"))
            if isinstance(raw_prev, list):
                for item in raw_prev:
                    if not isinstance(item, dict) or not item.get("nurej"):
                        continue
                    mems_prev = [
                        MemorialItem(
                            id_mem=str(m.get("id_mem", "")),
                            suma=str(m.get("suma", "")),
                            fecha_ingreso=str(m.get("fecha_ingreso", "")),
                            via=str(m.get("via", "")),
                            cargo=str(m.get("cargo", "")),
                            estado=str(m.get("estado", "")),
                            plazo_juez=str(m.get("plazo_juez", "AUTO_5D")),
                            detalle_estado=str(m.get("detalle_estado", "")),
                        )
                        for m in (item.get("memoriales") or [])
                        if isinstance(m, dict)
                    ]
                    bols_prev = [
                        BoletaItem(
                            serie=str(b.get("serie", "")),
                            tipo=str(b.get("tipo", "")),
                            monto_bs=float(b.get("monto_bs", 0.0)),
                            fecha_pago=str(b.get("fecha_pago", "")),
                            fecha_notif_plazo=b.get("fecha_notif_plazo"),
                            entregada_digital=bool(b.get("entregada_digital", False)),
                            entregada_fisica=bool(b.get("entregada_fisica", False)),
                        )
                        for b in (item.get("boletas") or [])
                        if isinstance(b, dict)
                    ]
                    exp_prev = ExpedienteAuditado(
                        nurej=str(item["nurej"]),
                        frente=str(item.get("frente", "")),
                        caratula=str(item.get("caratula", "")),
                        sede=str(item.get("sede", "")),
                        fuero=str(item.get("fuero", "CIVIL")),
                        bloqueo_plataforma=str(item.get("bloqueo_plataforma", "")),
                        tiene_web_id=bool(item.get("tiene_web_id", False)),
                        plazo_parte=item.get("plazo_parte"),
                        memoriales=mems_prev,
                        boletas=bols_prev,
                        sincronizacion_sirej_viva=item.get("sincronizacion_sirej_viva"),
                    )
                    mapa_existente[exp_prev.nurej] = exp_prev
                    orden_nurejs.append(exp_prev.nurej)
        except Exception:
            mapa_existente = {}
            orden_nurejs = []

    combinados: List[ExpedienteAuditado] = []
    vistos = set()
    for exp_sem in semilla:
        if exp_sem.nurej in mapa_existente:
            combinados.append(mapa_existente[exp_sem.nurej])
        else:
            combinados.append(exp_sem)
        vistos.add(exp_sem.nurej)
    for n_extra in orden_nurejs:
        if n_extra not in vistos:
            combinados.append(mapa_existente[n_extra])
            vistos.add(n_extra)

    # Enriquecer con cargos verificados de cerebro_sirej.db si existe (sin pisar cruces en vivo ya resueltos)
    if DB_CEREBRO.is_file():
        try:
            conn = sqlite3.connect(str(DB_CEREBRO))
            envios_db = conn.execute("SELECT nurej, cargo_pdf, fecha_envio FROM envios_unicos").fetchall()
            conn.close()
            mapa_cargos: Dict[str, List[str]] = {}
            for k, c_pdf, _ in envios_db:
                nb = k.split("__")[0]
                mapa_cargos.setdefault(nb, []).append(c_pdf)
            for exp in combinados:
                if exp.nurej in mapa_cargos and exp.memoriales:
                    ult = mapa_cargos[exp.nurej][-1]
                    for m in exp.memoriales:
                        if m.estado == "PENDIENTE_BANDEJA" or m.cargo in ("LISTO_ENVIO_HOY", "CARGO_PLATAFORMA", "CARGO_20261127_0647", "CARGO_20261127_0649"):
                            m.estado = "INGRESADO_SIN_PROVEER"
                            m.via = "SIREJ_WEB"
                            m.cargo = ult[:44]
        except Exception:
            pass

    # Escritura atómica tmp -> os.replace
    tmp_matriz = ARCHIVO_MATRIZ_JSON.with_suffix(".json.tmp")
    tmp_matriz.write_text(
        json.dumps([asdict(x) for x in combinados], indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )
    os.replace(tmp_matriz, ARCHIVO_MATRIZ_JSON)
    return combinados


# ==============================================================================
# 7. EJECUCION DE CONSOLA (--tablero / --generar / --sirej-vivo)
# ==============================================================================
def sincronizar_portal_sirej_react(expedientes: List[ExpedienteAuditado]) -> None:
    import subprocess
    print("[*] Delegando sincronizacion en vivo al motor unico gestor_sirej.py ...")
    subprocess.run(
        [str(RAIZ_MASTER / ".venv" / "bin" / "python"), str(RAIZ_MASTER / "gestor_sirej.py"), "--sincronizar"],
        check=False,
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="Auditor Maestro SIREJ, Plazos, Memoriales y Boletas")
    parser.add_argument("--tablero", action="store_true", help="Muestra el tablero completo de auditoria legal")
    parser.add_argument("--generar", type=str, default="", help="TODOS o un NUREJ especifico (ej. 10171640)")
    parser.add_argument("--sirej-vivo", action="store_true", help="Sincroniza en vivo mediante gestor_sirej.py")
    args = parser.parse_args()

    expedientes = cargar_o_crear_boveda()
    if args.sirej_vivo:
        sincronizar_portal_sirej_react(expedientes)

    motor = MotorAuditorConsorcio()
    reporte_total = [motor.auditar_expediente(e) for e in expedientes]
    ARCHIVO_REPORTE_JSON.write_text(json.dumps(reporte_total, indent=2, ensure_ascii=False), encoding="utf-8")

    if args.tablero or not args.generar:
        print("\n" + "=" * 124)
        print(f" TABLERO MAESTRO AUDITORIA CONSORCIO - PLAZOS, SIREJ, MEMORIALES Y BOLETAS ({datetime.now().strftime('%Y-%m-%d %H:%M')})")
        print("-" * 124)
        for r in reporte_total:
            m_est = r["memoriales"][0]["diagnostico"] if r["memoriales"] else "SIN_MEMORIAL"
            b_est = r["boletas"][0]["estado_boleta"] if r["boletas"] else "QR_INTEGRADO"
            print(f"[{r['nurej']:<10}] {r['frente']:<33} | Sistema: {r['bloqueo_plataforma']:<42} | Mem: {m_est:<24} | Bol: {b_est}")
            for al in r["alertas"]:
                print(f"             [ALERTA] {al}")
        print("=" * 124 + "\n")

    if args.generar:
        objetivo = args.generar.strip().upper()
        for exp, aud in zip(expedientes, reporte_total):
            if objetivo in ("TODOS", exp.nurej.upper()):
                pdf_n, docx_n, n_anexos = ExportadorForenseOficio.exportar_pdf_y_docx(exp, aud)
                extra = f" (+{n_anexos} PDFs de boletas fusionados)" if n_anexos > 0 else " (+QR integrado en ejemplar firmado)"
                print(f"[GENERADO {exp.nurej:<10}] PDF Limpio: {pdf_n} | Firmado SIREJ{extra} | DOCX: {docx_n}")
        print(f"\n[OK] PDFs A4 limpios guardados en:  {DIR_PDF_SALIDA}")
        print(f"[OK] PDFs A4 firmados guardados en: {DIR_PDF_A4_FIRMADOS}")
        print(f"[OK] Editables DOCX guardados en:   {DIR_DOCX_SALIDA}\n")


if __name__ == "__main__":
    main()
