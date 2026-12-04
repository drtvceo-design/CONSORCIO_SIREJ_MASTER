#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SANITIZADOR DE PRIVACIDAD PRE-COMMIT PARA APPLE-TECHNOLOGY.COM (ANTIGRAVITY + GITHUB + HOSTINGER)
=================================================================================================
Impide subir o desplegar cualquier archivo web en apple-technology.com que contenga por error
el nombre personal del titular, C.I., matrícula profesional, teléfonos personales o llaves API.

Instalación en el repositorio Git de Antigravity:
  cp sanitizador_privacidad_precommit.py .git/hooks/pre-commit && chmod +x .git/hooks/pre-commit
"""

import pathlib
import re
import sys

PATRONES_PROHIBIDOS = [
    re.compile(r"ignacio\s+pastor", re.IGNORECASE),
    re.compile(r"tapia\s+vargas", re.IGNORECASE),
    re.compile(r"\b1115682\b"),
    re.compile(r"\b69674560\b"),
    re.compile(r"\bT-677\b", re.IGNORECASE),
    re.compile(r"AIza[0-9A-Za-z\-_]{35}"),
    re.compile(r"sk-[0-9A-Za-z]{20,}"),
]

EXTENSIONES_AUDITABLES = {".html", ".htm", ".php", ".js", ".jsx", ".ts", ".tsx", ".css", ".json", ".md", ".xml"}


def auditar_directorio(raiz: pathlib.Path) -> list[str]:
    alertas: list[str] = []
    for ruta in raiz.rglob("*"):
        if ".git" in ruta.parts or "node_modules" in ruta.parts:
            continue
        if ruta.is_file() and ruta.suffix.lower() in EXTENSIONES_AUDITABLES and ruta.name != "sanitizador_privacidad_precommit.py":
            texto = ruta.read_text(encoding="utf-8", errors="ignore")
            for pat in PATRONES_PROHIBIDOS:
                if pat.search(texto):
                    alertas.append(f"[BLOQUEADO] Coincidencia sensible ({pat.pattern}) en {ruta}")
    return alertas


if __name__ == "__main__":
    hallazgos = auditar_directorio(pathlib.Path("."))
    if hallazgos:
        print("ERROR DE PRIVACIDAD: Despliegue detenido para proteger el anonimato de apple-technology.com:")
        for h in hallazgos:
            print(" ", h)
        sys.exit(1)
    print("OK: Sitio verificado 100% libre de nombres personales, CI, teléfono y llaves API.")
    sys.exit(0)
