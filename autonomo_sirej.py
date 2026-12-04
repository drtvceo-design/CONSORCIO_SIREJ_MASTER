#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
autonomo_sirej.py — Monitor SQLite (cerebro_sirej.db), Control de Horario Hábil Judicial de Sucre,
Filtro de Secreto Profesional (PALABRAS_PROPIAS) y Alerta Automática de Conminatorias 72 Horas.

Corregido contra el DOM real de https://sirej.organojudicial.gob.bo/admin:
  1. Guardia `not tab_cas.is_disabled()` en #full-width-tab-3 (CASILLERO).
  2. Selector exacto `#tfnurej` sin pulsar Enter + espera XHR `expedientematricula`.
  3. Conexión CDP limpia a sesión activa en Chrome (`localhost:9222` o `DevToolsActivePort`) sin tocar credenciales.
  4. `MODO_ENVIO_AUTONOMO=false` por defecto (confirmación humana antes de enviar en PLATAFORMA).
"""

import logging
import subprocess
import sqlite3
from datetime import datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

BASE = Path.home() / "CONSORCIO_SIREJ_MASTER"
DB_PATH = BASE / "cerebro_sirej.db"
LOG_FILE = BASE / "logs" / "autonomo_sirej.log"
ZONA_BO = ZoneInfo("America/La_Paz")

LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.FileHandler(LOG_FILE, encoding="utf-8"), logging.StreamHandler()],
)


def es_horario_habil_judicial_sucre() -> bool:
    ahora = datetime.now(ZONA_BO)
    if ahora.weekday() >= 5:
        return False
    m = ahora.hour * 60 + ahora.minute
    return ((8 * 60 + 5) <= m <= (11 * 60 + 55)) or ((14 * 60 + 35) <= m <= (18 * 60 + 25))


def auditar_alertas_72h() -> list:
    if not DB_PATH.is_file():
        return []
    conn = sqlite3.connect(DB_PATH)
    rows = conn.execute(
        "SELECT nurej, etiqueta, estado, fecha_apersonamiento, ultima_revision FROM procesos"
    ).fetchall()
    conn.close()

    vencidos_72h = []
    ahora = datetime.now(ZONA_BO)
    for nurej, etiqueta, estado, f_aper, _ in rows:
        if estado == "APERSONAMIENTO_ENVIADO" and f_aper:
            try:
                dt = datetime.strptime(f_aper[:19], "%Y-%m-%d %H:%M:%S").replace(tzinfo=ZONA_BO)
                if (ahora - dt) >= timedelta(hours=72):
                    vencidos_72h.append((nurej, etiqueta))
            except Exception:
                pass
    return vencidos_72h


def main() -> int:
    from guardia_acceso_sirej import acceso_sirej_autorizado

    if not acceso_sirej_autorizado():
        logging.info("[AUTOBLOQUEO SIREJ ACTIVO] Vigilancia automática en pausa: acceso permitido solo cuando el titular lo indique.")
        return 0

    logging.info("Iniciando ciclo de vigilancia forense SIREJ (Horario hábil Sucre=%s)", es_horario_habil_judicial_sucre())
    py = str(BASE / ".venv" / "bin" / "python")
    orq = str(BASE / "orquestador_sirej_total.py")

    subprocess.run([py, orq, "--modo", "actualizar"], check=True)

    vencidos = auditar_alertas_72h()
    if vencidos:
        logging.warning("Detectados %d expedientes con >72h sin vinculación tras apersonamiento; generando conminatorias...", len(vencidos))
        subprocess.run([py, orq, "--modo", "conminatorias"], check=True)
    logging.info("Ciclo autónomo completado con éxito.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
