#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
guardia_acceso_sirej.py — Candado Maestro de Autobloqueo y Salida de Sesiones SIREJ.

Garantiza que NINGÚN script ni LaunchAgent en segundo plano pueda abrir Google Chrome CDP
ni tomar la sesión Sirej-Web5571820JCSG salvo orden expresa del titular.

Uso rápido:
  • Activar autobloqueo y salir de toda sesión automatizada:
      python3 guardia_acceso_sirej.py --bloquear
  • Autorizar acceso cuando el titular lo indique:
      python3 guardia_acceso_sirej.py --habilitar
  • Consultar estado actual:
      python3 guardia_acceso_sirej.py --estado
"""

from __future__ import annotations

import argparse
import json
import os
import signal
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

TZ_BO = ZoneInfo("America/La_Paz")
BASE_DIR = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
ARCHIVO_CANDADO = BASE_DIR / "ACCESO_SIREJ_MANUAL.json"
ARCHIVO_BLOQUEO_NUREJ = BASE_DIR / "BLOQUEO_NUREJ_FIJO.json"
PERFILES_AUTOMATIZACION = (
    BASE_DIR / ".chrome_sirej_cdp",
    BASE_DIR / "chrome_sirej_profile",
)


def ahora_bo_iso() -> str:
    return datetime.now(TZ_BO).isoformat(timespec="seconds")


def leer_estado_candado() -> dict:
    if not ARCHIVO_CANDADO.is_file():
        return {
            "acceso_autorizado": False,
            "modo": "SOLO_CUANDO_ORDENE_EL_TITULAR",
            "orden": "AUTOBLOQUEO POR DEFECTO (ARCHIVO AUSENTE -> ACCESO DENEGADO).",
            "actualizado_en": ahora_bo_iso(),
        }
    try:
        datos = json.loads(ARCHIVO_CANDADO.read_text(encoding="utf-8"))
        if isinstance(datos, dict):
            return datos
    except Exception:
        pass
    return {"acceso_autorizado": False, "modo": "SOLO_CUANDO_ORDENE_EL_TITULAR"}


def guardar_estado_candado(autorizado: bool, motivo: str = "") -> dict:
    estado = {
        "acceso_autorizado": bool(autorizado),
        "modo": "AUTORIZADO_POR_TITULAR" if autorizado else "SOLO_CUANDO_ORDENE_EL_TITULAR",
        "orden": motivo or (
            "ACCESO HABILITADO EXPRESAMENTE POR EL DR. IGNACIO P. TAPIA VARGAS."
            if autorizado
            else "ORDEN EXPRESA DEL DR. IGNACIO P. TAPIA VARGAS: AUTOBLOQUEO ACTIVO. NINGÚN SCRIPT NI LAUNCHAGENT PUEDE ABRIR O TOMAR SESIONES DE SIREJ SALVO AUTORIZACIÓN EXPRESA."
        ),
        "actualizado_en": ahora_bo_iso(),
    }
    tmp = ARCHIVO_CANDADO.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(estado, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    os.replace(tmp, ARCHIVO_CANDADO)
    return estado


def acceso_sirej_autorizado(forzar_autorizado: bool = False) -> bool:
    """Devuelve True únicamente si el titular habilitó el candado o pasó --autorizado / SIREJ_ACCESO_AUTORIZADO=1."""
    if forzar_autorizado:
        return True
    if os.getenv("SIREJ_ACCESO_AUTORIZADO", "").strip().lower() in ("1", "true", "si", "sí", "yes"):
        return True
    if "--autorizado" in sys.argv:
        return True
    estado = leer_estado_candado()
    return bool(estado.get("acceso_autorizado", False))


def exigir_acceso_sirej(origen: str = "", forzar_autorizado: bool = False) -> None:
    """Lanza PermissionError si el autobloqueo está activo."""
    if acceso_sirej_autorizado(forzar_autorizado=forzar_autorizado):
        return
    etiqueta = f" [{origen}]" if origen else ""
    raise PermissionError(
        f"[AUTOBLOQUEO SIREJ ACTIVO]{etiqueta} Acceso automatizado a SIREJ/Chrome bloqueado por orden del titular. "
        "Solo se permite cuando usted lo autorice con: python3 guardia_acceso_sirej.py --habilitar (o pasando --autorizado)."
    )


def _pids_lsof(args_lsof: list[str]) -> set[int]:
    try:
        res = subprocess.run(
            ["lsof", "-t", *args_lsof],
            capture_output=True,
            text=True,
            check=False,
        )
        pids = set()
        for ln in (res.stdout or "").splitlines():
            ln = ln.strip()
            if ln.isdigit():
                pid = int(ln)
                if pid != os.getpid():
                    pids.add(pid)
        return pids
    except Exception:
        return set()


def cerrar_sesiones_automatizacion_sirej(desactivar_candado_nurej: bool = True) -> dict:
    """Cierra cualquier proceso Chrome CDP (:9222 o perfiles de automatización SIREJ) sin tocar el Chrome normal."""
    pids_objetivo: set[int] = set()
    pids_objetivo |= _pids_lsof(["-nP", "-iTCP:9222"])
    for perf in PERFILES_AUTOMATIZACION:
        if perf.is_dir():
            pids_objetivo |= _pids_lsof(["+D", str(perf)])

    pids_cerrados: list[int] = []
    for pid in sorted(pids_objetivo):
        try:
            os.kill(pid, signal.SIGTERM)
            pids_cerrados.append(pid)
        except ProcessLookupError:
            pass
        except Exception:
            pass

    if pids_cerrados:
        time.sleep(1.5)
        restantes = _pids_lsof(["-nP", "-iTCP:9222"])
        for perf in PERFILES_AUTOMATIZACION:
            if perf.is_dir():
                restantes |= _pids_lsof(["+D", str(perf)])
        for pid in sorted(restantes):
            try:
                os.kill(pid, signal.SIGKILL)
            except Exception:
                pass

    # Limpiar punteros DevToolsActivePort residuales de los perfiles exclusivos de automatización
    for perf in PERFILES_AUTOMATIZACION:
        dt_port = perf / "DevToolsActivePort"
        if dt_port.is_file():
            try:
                dt_port.unlink()
            except Exception:
                pass

    if desactivar_candado_nurej and ARCHIVO_BLOQUEO_NUREJ.is_file():
        try:
            d = json.loads(ARCHIVO_BLOQUEO_NUREJ.read_text(encoding="utf-8"))
            if isinstance(d, dict) and d.get("activo") is not False:
                d["activo"] = False
                ARCHIVO_BLOQUEO_NUREJ.write_text(json.dumps(d, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
        except Exception:
            pass

    puerto_9222_activo = bool(_pids_lsof(["-nP", "-iTCP:9222"]))
    return {
        "pids_automatizacion_cerrados": pids_cerrados,
        "puerto_9222_libre": not puerto_9222_activo,
    }


def main() -> int:
    ap = argparse.ArgumentParser(description="Control Maestro Manual de Sesiones de Automatización SIREJ")
    grupo = ap.add_mutually_exclusive_group(required=True)
    grupo.add_argument("--bloquear", action="store_true", help="Activa autobloqueo y cierra toda sesión automatizada SIREJ/CDP")
    grupo.add_argument("--habilitar", action="store_true", help="Autoriza el acceso automatizado a SIREJ hasta nuevo bloqueo")
    grupo.add_argument("--estado", action="store_true", help="Muestra el estado actual del candado y del puerto 9222")
    args = ap.parse_args()

    if args.bloquear:
        est = guardar_estado_candado(False)
        cierre = cerrar_sesiones_automatizacion_sirej(desactivar_candado_nurej=True)
        print(json.dumps({"candado": est, "cierre_sesiones": cierre}, indent=2, ensure_ascii=False))
        return 0

    if args.habilitar:
        est = guardar_estado_candado(True)
        print(json.dumps({"candado": est}, indent=2, ensure_ascii=False))
        return 0

    est = leer_estado_candado()
    pids_9222 = sorted(_pids_lsof(["-nP", "-iTCP:9222"]))
    print(
        json.dumps(
            {
                "candado": est,
                "puerto_9222_libre": len(pids_9222) == 0,
                "pids_en_9222": pids_9222,
            },
            indent=2,
            ensure_ascii=False,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
