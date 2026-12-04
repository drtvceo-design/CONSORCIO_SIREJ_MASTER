#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
UNIFICADOR Y DEDUPLICADOR FORENSE MAESTRO SHA-256 (CONSORCIO_SIREJ_MASTER)
==========================================================================
Cumple las reglas exactas del Dr. Ignacio Pastor Tapia Vargas:
1. MODO SIMULACRO (--dry-run, por defecto):
   Escanea CONSORCIO_SIREJ_MASTER (y, cuando estén conectadas, Desktop, Documents,
   Downloads y disco externo G-Force, excluyendo terminales agy, IDE ingravity,
   Macintosh HD, entornos virtuales y .git), clasifica por Fuero / Juzgado / NUREJ,
   detecta duplicados exactos 100% SHA-256, detecta versiones similares NO idénticas
   (<100% similitud) para unificarlas sin pérdida, y aísla archivos mutilados/0-bytes
   en cuarentena, generando reporte JSON + Markdown SIN BORRAR NI MOVER NADA.

2. MODO EJECUCION REAL (--ejecutar):
   - Duplicados con 100% DE SIMILITUD (mismo hash SHA-256 + mismo tamaño en bytes):
     ELIMINA las copias redundantes dejando UN UNICO ejemplar canónico (eligiendo
     la ruta más limpia/oficial).
   - Archivos repetidos/similares que NO son 100% idénticos (distinto SHA-256):
     NO los borra; los UNIFICA en la misma carpeta del caso/NUREJ con sufijo de
     versión (__v1, __v2) dentro de 00_BOVEDA_UNIFICADA_POR_FUERO_Y_NUREJ (usando
     hardlinks locales sin duplicar espacio en disco).
   - Archivos mutilados / 0 bytes / pestaña cruzada: los preserva en
     99_CUARENTENA_MUTILADOS_Y_EVIDENCIA_SIREJ como prueba forense.
"""

import argparse
import datetime
import hashlib
import json
import os
import re
from collections import defaultdict
from pathlib import Path

BASE_DIR = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
DESTINO_BOVEDA = BASE_DIR / "00_BOVEDA_UNIFICADA_POR_FUERO_Y_NUREJ"
REPORTES_DIR = BASE_DIR / "reportes_auditoria"

RUTAS_MAC_OPCIONALES = [
    Path("/Users/kuchimac/Desktop"),
    Path("/Users/kuchimac/Documents"),
    Path("/Users/kuchimac/Downloads"),
]

EXCLUSIONES_ESTRICTAS = {
    ".git",
    ".venv",
    ".venv_sirej",
    "__pycache__",
    ".chrome_sirej_cdp",
    ".vscode",
    ".agent",
    "node_modules",
    "00_BOVEDA_UNIFICADA_POR_FUERO_Y_NUREJ",
    "agy",
    "ingravity",
    "Macintosh HD",
}

REGLAS_RUTA_NUREJ = {
    "10147359": ("01_FUERO_CIVIL_Y_COMERCIAL", "Juzgado_07_Civil_y_Sala_Civil_2da", "10147359__Banco_Ganadero_Ejecutivo"),
    "10151264": ("01_FUERO_CIVIL_Y_COMERCIAL", "Juzgado_14_Civil", "10151264__Banco_Ganadero_Tarjetas_VIS"),
    "10137920": ("01_FUERO_CIVIL_Y_COMERCIAL", "Juzgado_14_Civil_y_Sala_Civil_2da", "10137920__Banco_BISA_Ejecutivo_J14"),
    "10137921": ("01_FUERO_CIVIL_Y_COMERCIAL", "Juzgado_11_Civil", "10137921__Banco_BISA_Acumulacion_a_J14"),
    "10171640": ("01_FUERO_CIVIL_Y_COMERCIAL", "Juzgado_08_Civil", "10171640__Franklin_Rojas_Casa_Pokonas"),
    "1070782": ("01_FUERO_CIVIL_Y_COMERCIAL", "Juzgado_08_Civil", "1070782__Casa_Pokonas_Auto_1069_2026"),
    "10199786": ("01_FUERO_CIVIL_Y_COMERCIAL", "Juzgado_08_Civil", "10199786__Casa_Pokonas_Conexo"),
    "10171639": ("01_FUERO_CIVIL_Y_COMERCIAL", "Juzgado_13_Civil", "10171639__Franklin_Rojas_J13"),
    "10208118": ("01_FUERO_CIVIL_Y_COMERCIAL", "Juzgado_11_Civil", "10208118__Reivindicacion_Desalojo_Pokonas"),
    "10172582": ("01_FUERO_CIVIL_Y_COMERCIAL", "Juzgado_14_Civil", "10172582__Lisandro_Camacho_Vargas"),
    "10121458": ("01_FUERO_FAMILIAR_CONEXO", "Juzgado_03_Familia", "10121458__Oposicion_Honorarios_Palacios"),
    "10110331": ("02_FUERO_LABORAL_Y_SOCIAL", "Juzgado_04_Trabajo_y_Sala_Social_1a", "10110331__Marcela_Vargas_Causa_30_21"),
    "10172236": ("02_FUERO_LABORAL_Y_SOCIAL", "Juzgado_03_Trabajo_y_Sala_Social_1a", "10172236__Pedro_Chavez_Autos_Blancos"),
    "10172230": ("02_FUERO_LABORAL_Y_SOCIAL", "Juzgado_03_Trabajo_y_Sala_Social_1a", "10172236__Pedro_Chavez_Autos_Blancos"),
    "10169733": ("02_FUERO_LABORAL_Y_SOCIAL", "Juzgado_03_Trabajo_y_Sala_Social_1a", "10169733__Sarah_Loayza_Autos_Blancos"),
    "1010169733": ("02_FUERO_LABORAL_Y_SOCIAL", "Juzgado_03_Trabajo_y_Sala_Social_1a", "10169733__Sarah_Loayza_Autos_Blancos"),
    "10209417": ("02_FUERO_LABORAL_Y_SOCIAL", "Juzgado_03_Trabajo", "10209417__Carla_Loayza_Sin_Zoom"),
    "10140091": ("02_FUERO_LABORAL_Y_SOCIAL", "Juzgado_03_Trabajo_Coactivo_CNS", "10140091_y_10156331__CNS_Vaser_SRL"),
    "10156331": ("02_FUERO_LABORAL_Y_SOCIAL", "Juzgado_03_Trabajo_Coactivo_CNS", "10140091_y_10156331__CNS_Vaser_SRL"),
    "10170321": ("02_FUERO_LABORAL_Y_SOCIAL", "Juzgado_03_Trabajo", "10170321__Yovana_Yucra"),
    "10170325": ("02_FUERO_LABORAL_Y_SOCIAL", "Juzgado_03_Trabajo", "10170325__Blanca_Soliz"),
    "10170498": ("02_FUERO_LABORAL_Y_SOCIAL", "Juzgado_Laboral", "10170498__Noelia_Sarina_Nunez"),
    "10215137": ("04_CONSEJO_MAGISTRATURA_LEY_025", "Juzgado_Disciplinario_2do", "10215137__Disciplinario_J7_Ganadero"),
    "10214583": ("04_CONSEJO_MAGISTRATURA_LEY_025", "Sala_Disciplinaria", "10214583__Apelacion_Disciplinaria_Ganadero"),
    "10215025": ("04_CONSEJO_MAGISTRATURA_LEY_025", "Juzgado_Disciplinario", "10215025__Disciplinario_Grenny_Bolling_J3"),
    "10212822": ("04_CONSEJO_MAGISTRATURA_LEY_025", "Juzgado_Disciplinario", "10212822__Disciplinario_J3_Trabajo"),
    "10216352": ("04_CONSEJO_MAGISTRATURA_LEY_025", "Juzgado_Disciplinario_1ro", "10216352__Disciplinario_Sarah_Loayza_J3"),
    "10215380": ("05_REGULATORIO_ASFI_SEPREC_SIN", "Juzgado_13_Civil_y_ASFI", "10215380__Enmienda_ASFI_239514"),
}

PATRON_NUREJ = re.compile(r"\b(1010169733|10\d{5,6})\b")
PATRON_CUD = re.compile(r"\b(10110201\d{7}|110101\d{8,9})\b")


def sha256_bytes(ruta: Path) -> tuple[str, int]:
    tam = ruta.stat().st_size
    if tam == 0:
        return "0" * 64, 0
    h = hashlib.sha256()
    with open(ruta, "rb") as f:
        for chunk in iter(lambda: f.read(131072), b""):
            h.update(chunk)
    return h.hexdigest(), tam


def clasificar_subcarpeta_documental(nombre: str) -> str:
    low = nombre.lower()
    if any(k in low for k in ("seguimiento", "actuado", "dossier", "datos_y_partes", "casillero")):
        return "01_EXPEDIENTE_SIREJ_VIVO"
    if any(k in low for k in ("auto", "decreto", "sentencia", "cedula", "vista", "compulsa")):
        return "02_AUTOS_DECRETOS_Y_CEDULAS"
    if any(k in low for k in ("qr", "seprec", "whatsapp", "wa_", ".jpg", ".jpeg", ".png", "prueba", "testimonio")):
        return "03_PRUEBAS_QR_Y_WHATSAPP"
    if low.endswith((".docx", ".doc", ".md")):
        return "04_MEMORIALES_EDITABLES"
    if any(k in low for k in ("cargo_sirej", "boleta", "recibo", "ticket", "comprobante")):
        return "05A_BOLETAS_ENVIO_SIREJ"
    if any(k in low for k in ("memorial", "incidente", "apelacion", "querella", "denuncia", "accion_libertad", "enviar_")):
        return "05B_MEMORIALES_PRESENTADOS"
    return "07_REPORTES_Y_METADATOS"


def clasificar_destino(ruta: Path) -> tuple[str, str, str, str]:
    ctx = str(ruta)
    low = ctx.lower()
    m_cud = PATRON_CUD.search(ctx)
    if m_cud:
        cud = m_cud.group(1)
        return ("03_FUERO_PENAL_Y_CONSTITUCIONAL", "Fiscalia_Chuquisaca", f"CUD_{cud}__Frente_Penal", clasificar_subcarpeta_documental(ruta.name))

    m_nurej = PATRON_NUREJ.search(ctx)
    if m_nurej and m_nurej.group(1) in REGLAS_RUTA_NUREJ:
        f, j, c = REGLAS_RUTA_NUREJ[m_nurej.group(1)]
        return (f, j, c, clasificar_subcarpeta_documental(ruta.name))

    if "marcela" in low or "30_21" in low:
        f, j, c = REGLAS_RUTA_NUREJ["10110331"]
    elif "ganadero" in low:
        f, j, c = REGLAS_RUTA_NUREJ["10147359"]
    elif "bisa" in low and "11" in low:
        f, j, c = REGLAS_RUTA_NUREJ["10137921"]
    elif "bisa" in low:
        f, j, c = REGLAS_RUTA_NUREJ["10137920"]
    elif "pokonas" in low or "franklin" in low or "credioff" in low:
        f, j, c = REGLAS_RUTA_NUREJ["10171640"]
    elif "pedro" in low:
        f, j, c = REGLAS_RUTA_NUREJ["10172236"]
    elif "sarah" in low or "sara_" in low:
        f, j, c = REGLAS_RUTA_NUREJ["10169733"]
    elif "carla" in low:
        f, j, c = REGLAS_RUTA_NUREJ["10209417"]
    elif "magistratura" in low or "025" in low:
        f, j, c = ("04_CONSEJO_MAGISTRATURA_LEY_025", "Denuncias_y_Apelaciones_025", "00_Paquetes_Transversales_Magistratura")
    else:
        f, j, c = ("08_CORPORATIVO_SISTEMA_Y_PLANTILLAS", "Consorcio_Eleusis_Vaser_SRL", "00_Recursos_Transversales_y_QR")

    return (f, j, c, clasificar_subcarpeta_documental(ruta.name))


def clave_familia_nombre(nombre: str) -> str:
    stem = Path(nombre).stem.lower()
    stem = re.sub(r"\s*\(\d+\)$", "", stem)
    stem = re.sub(r"(_copia|_copy|__firmado_virtual|_v\d+)$", "", stem)
    return f"{stem}{Path(nombre).suffix.lower()}"


def prioridad_canonica(ruta: Path) -> tuple[int, int, str]:
    s = str(ruta)
    score = 50
    if "06_BOVEDA_CAPTURAS_CONGELADAS" in s:
        score = 10
    elif "11_PAQUETE_MAESTRO_PARA_MANDAR" in s or "03_CARGOS_ENVIADOS" in s:
        score = 15
    elif "02_FIRMADOS_LISTOS" in s:
        score = 20
    elif "carpeta sin" in s.lower() or " (" in ruta.name:
        score = 90
    return (score, len(s), s)


def es_protegido_sistema(ruta: Path) -> bool:
    if ruta.parent == BASE_DIR and ruta.suffix in (".py", ".db", ".md", ".json"):
        return True
    if ruta.name.startswith("cerebro_sirej.db") or ruta.name == ".env":
        return True
    return False


def recolectar_archivos(incluir_mac: bool) -> tuple[list[Path], list[str]]:
    raices = [BASE_DIR]
    inaccesibles: list[str] = []
    if incluir_mac:
        for r in RUTAS_MAC_OPCIONALES:
            try:
                list(r.iterdir())
                raices.append(r)
            except OSError:
                inaccesibles.append(str(r))

    archivos: list[Path] = []
    for raiz in raices:
        for root, dirs, files in os.walk(raiz, followlinks=False):
            dirs[:] = [
                d
                for d in dirs
                if d not in EXCLUSIONES_ESTRICTAS
                and not d.endswith(".app")
                and "agy" not in d.lower()
                and "ingravity" not in d.lower()
            ]
            for f in files:
                if f == ".DS_Store":
                    continue
                p = Path(root) / f
                try:
                    if p.is_symlink() or not p.is_file():
                        continue
                    _ = p.stat().st_size
                    archivos.append(p)
                except OSError:
                    continue
    return archivos, inaccesibles


def ejecutar_pipeline(modo_ejecucion: bool, incluir_mac: bool) -> dict:
    REPORTES_DIR.mkdir(parents=True, exist_ok=True)
    archivos, inaccesibles = recolectar_archivos(incluir_mac)

    grupos_sha: dict[tuple[str, int], list[Path]] = defaultdict(list)
    mutilados: list[dict] = []

    for p in archivos:
        dig, tam = sha256_bytes(p)
        if tam == 0 or (p.suffix.lower() == ".pdf" and tam < 300):
            mutilados.append({"ruta": str(p), "tamano": tam, "motivo": "0 bytes o PDF truncado (<300B)"})
            continue
        grupos_sha[(dig, tam)].append(p)

    eliminables_100: list[dict] = []
    canonicos: list[tuple[Path, str, int]] = []

    for (dig, tam), lista in grupos_sha.items():
        ordenados = sorted(lista, key=prioridad_canonica)
        canonico = ordenados[0]
        canonicos.append((canonico, dig, tam))
        for dup in ordenados[1:]:
            if es_protegido_sistema(dup):
                continue
            if os.path.samefile(canonico, dup):
                continue
            eliminables_100.append(
                {
                    "duplicado_eliminar": str(dup),
                    "canonico_preservado": str(canonico),
                    "sha256": dig,
                    "bytes": tam,
                }
            )

    # Agrupar versiones NO idénticas (<100% similitud) que comparten familia de nombre dentro del mismo caso
    familias_por_caso: dict[tuple[str, str, str, str], list[tuple[Path, str, int]]] = defaultdict(list)
    for canonico, dig, tam in canonicos:
        if es_protegido_sistema(canonico):
            continue
        fuero, juzgado, caso, sub = clasificar_destino(canonico)
        fam = clave_familia_nombre(canonico.name)
        familias_por_caso[(fuero, juzgado, caso, fam)].append((canonico, dig, tam))

    unificados_no_identicos: list[dict] = []
    acciones_boveda: list[dict] = []

    for (fuero, juzgado, caso, fam), variantes in familias_por_caso.items():
        variantes_ord = sorted(variantes, key=lambda x: x[0].stat().st_mtime)
        es_multiversion = len(variantes_ord) > 1
        if es_multiversion:
            unificados_no_identicos.append(
                {
                    "caso": f"{fuero}/{juzgado}/{caso}",
                    "familia_base": fam,
                    "versiones_distintas_unificadas": [
                        {"origen": str(v[0]), "sha256_8": v[1][:8], "bytes": v[2]} for v in variantes_ord
                    ],
                }
            )
        for idx, (orig, dig, tam) in enumerate(variantes_ord, start=1):
            _, _, _, sub = clasificar_destino(orig)
            if es_multiversion:
                nombre_final = f"{orig.stem}__UNIF_v{idx}_{dig[:8]}{orig.suffix}"
            else:
                nombre_final = orig.name
            dest = DESTINO_BOVEDA / fuero / juzgado / caso / sub / nombre_final
            acciones_boveda.append({"origen": str(orig), "destino_unificado": str(dest), "sha256": dig, "bytes": tam})

    eliminados_reales = 0
    bytes_liberados = 0
    enlazados_reales = 0

    if modo_ejecucion:
        # 1. Primero enlazar todos los canónicos y variantes unificadas en 00_BOVEDA_UNIFICADA_POR_FUERO_Y_NUREJ
        for acc in acciones_boveda:
            orig_p = Path(acc["origen"])
            dest_p = Path(acc["destino_unificado"])
            dest_p.parent.mkdir(parents=True, exist_ok=True)
            if not dest_p.exists() and orig_p.exists():
                try:
                    os.link(orig_p, dest_p)
                    enlazados_reales += 1
                except OSError:
                    pass

        # 2. Enlazar mutilados en 99_CUARENTENA_MUTILADOS_Y_EVIDENCIA_SIREJ (sin borrarlos)
        cuarentena_dir = DESTINO_BOVEDA / "99_CUARENTENA_MUTILADOS_Y_EVIDENCIA_SIREJ"
        cuarentena_dir.mkdir(parents=True, exist_ok=True)
        for m in mutilados:
            mp = Path(m["ruta"])
            if mp.exists() and not es_protegido_sistema(mp):
                q_dest = cuarentena_dir / f"{mp.parent.name}__{mp.name}"
                if not q_dest.exists():
                    try:
                        os.link(mp, q_dest)
                    except OSError:
                        pass

        # 3. Eliminar únicamente los duplicados con 100% de similitud exacta (SHA-256 + bytes), dejando 1 canónico
        for item in eliminables_100:
            dup_p = Path(item["duplicado_eliminar"])
            can_p = Path(item["canonico_preservado"])
            if can_p.exists() and dup_p.exists() and not os.path.samefile(can_p, dup_p):
                sha_can, tam_can = sha256_bytes(can_p)
                sha_dup, tam_dup = sha256_bytes(dup_p)
                if sha_can == sha_dup == item["sha256"] and tam_can == tam_dup == item["bytes"]:
                    dup_p.unlink()
                    eliminados_reales += 1
                    bytes_liberados += tam_dup

    resumen = {
        "modo": "EJECUCION_REAL_100_DEDUP_Y_UNIFICACION" if modo_ejecucion else "DRY_RUN_SIMULACRO_SEGURO",
        "fecha": datetime.datetime.now().isoformat(timespec="seconds"),
        "carpetas_mac_pendientes_conectar": inaccesibles,
        "total_archivos_escaneados": len(archivos),
        "ejemplares_canonicos_unicos": len(canonicos),
        "copias_100_identicas_sha256_detectadas": len(eliminables_100),
        "copias_100_identicas_eliminadas_dejando_uno": eliminados_reales,
        "mb_liberados_exactos": round(bytes_liberados / (1024 * 1024), 2),
        "familias_no_identicas_unificadas_con_versiones": len(unificados_no_identicos),
        "archivos_enlazados_en_boveda_unificada": enlazados_reales,
        "archivos_mutilados_preservados_en_cuarentena": len(mutilados),
        "detalle_eliminaciones_100_sha256": eliminables_100,
        "detalle_unificaciones_no_identicas": unificados_no_identicos,
        "detalle_mutilados_cuarentena": mutilados,
    }

    sufijo = "EJECUTADO" if modo_ejecucion else "DRY_RUN"
    out_json = REPORTES_DIR / f"MANIFIESTO_UNIFICADOR_SHA256_{sufijo}_28_NOV_2026.json"
    out_json.write_text(json.dumps(resumen, ensure_ascii=False, indent=2), encoding="utf-8")
    return resumen


def main() -> None:
    parser = argparse.ArgumentParser(description="Unificador y Deduplicador Forense SHA-256")
    parser.add_argument("--dry-run", action="store_true", help="Modo simulacro seguro (no borra ni modifica archivos).")
    parser.add_argument("--ejecutar", action="store_true", help="Elimina duplicados 100% SHA-256 dejando 1 y unifica versiones no idénticas.")
    parser.add_argument("--incluir-mac", action="store_true", help="Incluye Desktop, Documents y Downloads si están conectados.")
    args = parser.parse_args()

    modo_ejec = bool(args.ejecutar and not args.dry_run)
    res = ejecutar_pipeline(modo_ejecucion=modo_ejec, incluir_mac=args.incluir_mac)
    print(json.dumps({k: v for k, v in res.items() if not k.startswith("detalle_")}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
