#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Ensambla automáticamente en ~/CONSORCIO_SIREJ_MASTER/00_ANEXOS_QR/:
1. anexo_civil_qr.pdf (< 2 MB): Credencial Oficial RPA 5571820JCSG con QR + C.I. 1115682 optimizado.
2. anexo_laboral_srl_qr.pdf (< 2 MB): Certificado SEPREC 1176350/2026 Rep. Legal Marvin Medrano (QR GX5X12Y891)
   + Dossier SEPREC y Poder N° 224/2026 (QR SINPLU F37moRvsfJC2) + Credencial RPA 5571820JCSG.
"""
import os
from pathlib import Path
from pypdf import PdfReader, PdfWriter

ANEXOS_DIR = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER/00_ANEXOS_QR")
ANEXOS_DIR.mkdir(parents=True, exist_ok=True)

RPA_PDF = Path("/Users/kuchimac/Desktop/casos actualizados al 20 de noviembre/GRENNY BOLLIN VIRUEZ /12_PRUEBAS_POR_PROCESO_MAGISTRATURA_PARA_IMPRIMIR_PDF_Y_WORD/01_PROCESO_01_CNS_NUREJ_10140091_CARCEL_SAN_ROQUE/PRUEBA_10__Credencial_Abogado_Patrocinante_Dr_Julio_Cesar_Saavedra_RPA_5571820JCSG_QR_A4.pdf")
SEPREC_MARVIN = Path("/Users/kuchimac/.gemini/antigravity/scratch/00_PROYECTOS_POR_NUREJ/02_CUENTA_DELATAPIAEMIR_LABORALES_Y_SOCIAL/NUREJ_10169733_Sarah_Loayza_Laboral3_Sala_Social/02_Nuevos_Memoriales_y_Escaneos/ANEXOS_EN_ORDEN_PARA_IMPRIMIR/ANEXO_01_Matricula_Comercio_SEPREC_1176350_2026_Marvin_Medrano_QR_GX5X12Y891.pdf")
DOSSIER_MARVIN_224 = Path("/Users/kuchimac/Desktop/casos actualizados al 20 de noviembre/GRENNY BOLLIN VIRUEZ /12_PRUEBAS_POR_PROCESO_MAGISTRATURA_PARA_IMPRIMIR_PDF_Y_WORD/04_PROCESO_04_SARAH_IRMA_LOAYZA_NUREJ_10169733/PRUEBA_03__Dossier_SEPREC_1176350_2026_QR_GX5X12Y891_y_Poder_224_2026_QR_F37moRvsfJC2_Rep_Legal_Marvin_Medrano.pdf")
MATRICULA_VASER = Path("/Users/kuchimac/.gemini/antigravity/scratch/00_PROYECTOS_POR_NUREJ/02_CUENTA_DELATAPIAEMIR_LABORALES_Y_SOCIAL/00_BIBLIOTECA_UNIFICADA_CODIGOS_LEYES_BOLIVIA_Y_RWA_SEPREC/04_Comercio_SEPREC_Tributario_y_RWA/14_VASER_LIPO_CENTER_SRL_Certificado_Renovacion_Matricula_SEPREC_2026_2027.pdf")

def merge_pdfs(sources, out_path: Path):
    w = PdfWriter()
    for src in sources:
        if src.is_file():
            r = PdfReader(str(src))
            for pg in r.pages:
                w.add_page(pg)
    with out_path.open("wb") as f:
        w.write(f)
    kb = out_path.stat().st_size / 1024
    print(f"ANEXO_QR_LISTO: {out_path.name} ({kb:.1f} KB)")

merge_pdfs([RPA_PDF], ANEXOS_DIR / "anexo_civil_qr.pdf")
merge_pdfs([MATRICULA_VASER, SEPREC_MARVIN, DOSSIER_MARVIN_224, RPA_PDF], ANEXOS_DIR / "anexo_laboral_srl_qr.pdf")
