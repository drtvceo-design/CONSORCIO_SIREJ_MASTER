#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
GENERADOR DE CATALOGO CRIPTOGRAFICO ANONIMO Y MAPA QR PARA APPLE-TECHNOLOGY.COM Y CONSORCIO.PANACEA-ICONO.ORG
=============================================================================================================
Genera un manifiesto JSON 100% anonimizado (solo IDs criptográficos AT-DOC / PQR, códigos QR estatales y
hashes SHA-256, CERO nombres personales ni C.I.) para alimentar el visor de Antigravity / GitHub / Hostinger.
"""

import json
from pathlib import Path

CATALOGO_QR_ANONIMO = {
    "dominio_privado_tecnico": "https://apple-technology.com",
    "dominio_institucional_consorcio": "https://consorcio.panacea-icono.org",
    "politica_privacidad": "ZERO_PII_NOINDEX_NOFOLLOW",
    "nivel_1_publico_registral_3_segundos": [
        {
            "id_boveda": "PQR-01",
            "instrumento": "Certificado de Actualización SEPREC N° 1176350/2026 (Matrícula 183728027)",
            "qr_estatal": "GX5X12Y891",
            "portal_verificacion_estatal": "https://tramites.seprec.gob.bo",
            "respaldo_drive_id": "1xoVr63naWt8ALhU3dimpWPVxsf14IOgyStwHrj-PQL4",
            "acceso": "PUBLICO_SOLO_LECTURA_QR",
        },
        {
            "id_boveda": "PQR-02",
            "instrumento": "Testimonio de Poder Especial DIRNOPLU/SINPLU N° 224/2026",
            "qr_estatal": "F37moRvsfJC2",
            "portal_verificacion_estatal": "https://sinplu.dirnoplu.gob.bo",
            "respaldo_drive_id": "1k3XL3W2QCnNfZSD3TWasoRnnrEjiA3mXEcXQ5EZFaDw",
            "acceso": "PUBLICO_SOLO_LECTURA_QR",
        },
        {
            "id_boveda": "PQR-GAN-01",
            "instrumento": "Certificado Específico SEPREC N° 1199780/2026 (50 Páginas Íntegras — Libros 13 y 21)",
            "qr_estatal": "9W29XVMAN6",
            "sha256": "d2a21e82746b6264aa2f7a17949ffa9b76e8e923b5f411dc5bee5ef2083725f5",
            "portal_verificacion_estatal": "https://tramites.seprec.gob.bo",
            "respaldo_drive_id": "1-f2juARISgrzg18pzhn1Y_AEfb73tK6l",
            "acceso": "PUBLICO_SOLO_LECTURA_QR",
        },
        {
            "id_boveda": "PQR-CONSORCIO-15",
            "instrumento": "Instrumentos Asociativos Libro 15",
            "qr_estatal": "901A4BUK1U / 7UX1K2IF0A",
            "respaldo_drive_id": "1rs39heRBfNaFpSO4w61YdL4nzLh1PvLD",
            "acceso": "PUBLICO_SOLO_LECTURA_QR",
        },
    ],
    "nivel_2_restringido_estrados_judiciales": [
        {
            "id_boveda": "PROY-SIREJ-J3-2026",
            "expedientes_nurej": ["10172236", "10169733"],
            "descripcion_anonima": "Dossier Forense Unificado Primacía Legal SIREJ, Autos en Blanco y NUREJ Clonados",
            "carpeta_drive_restringida": "https://drive.google.com/drive/folders/14Mc9egORKOxZS4-jY39fQA7yHUFcCMcW",
            "acceso": "RESTRINGIDO_PERMISOS_GOOGLE_DRIVE_Y_TOKEN_SERVIDOR",
        },
        {
            "id_boveda": "PROY-ASFI-SUP-2026",
            "expedientes_nurej": ["10147359", "10151264"],
            "descripcion_anonima": "Dossier Físico Ventanilla ASFI Chuquisaca — Supervisión Gobierno Corporativo y VIS",
            "carpeta_drive_restringida": "https://drive.google.com/drive/folders/1Nt_L0-Ymc1CovX-39yJUqaAc_-toLHqx",
            "acceso": "RESTRINGIDO_PERMISOS_GOOGLE_DRIVE_Y_TOKEN_SERVIDOR",
        },
    ],
}

if __name__ == "__main__":
    out = Path(__file__).parent / "catalogo_qr_anonimo_zero_pii.json"
    out.write_text(json.dumps(CATALOGO_QR_ANONIMO, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Manifiesto anónimo generado: {out}")
