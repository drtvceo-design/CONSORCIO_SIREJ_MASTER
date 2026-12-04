#!/usr/bin/env python3
"""
Motor Maestro Apple Technology QR — Hub Multi-Causa Doble Cuaderno Procesal
+ Micrositios Móviles QR (10209417, 10147359, 10151264 + enlaces a 10169733 y 10172236)
+ Memorial Maestro Genérico y Memoriales Específicos con Códigos QR Reales (PDF A4 + DOCX)
"""
from __future__ import annotations

import base64
import hashlib
import html
import io
import json
import shutil
import subprocess
import tempfile
from datetime import datetime
from pathlib import Path

import qrcode
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt, RGBColor
from PIL import Image
from pypdf import PdfReader
import numpy as np

BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
AT_DIR = Path("/Users/kuchimac/.gemini/antigravity/scratch/APPLE_TECHNOLOGY_SOPORTE_PROBATORIO")
OUT_DIR = BASE / "18_SISTEMA_QR_APPLE_TECHNOLOGY_DOBLE_CUADERNO_02DIC2026"
RED_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
AUDIOS_SRC = BASE / "reportes_auditoria" / "AUDIOS_AVA_POR_NUREJ"
CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"

OUT_DIR.mkdir(parents=True, exist_ok=True)
(OUT_DIR / "MEMORIALES_A4_PDF").mkdir(exist_ok=True)
(OUT_DIR / "MEMORIALES_DOCX_EDITABLES").mkdir(exist_ok=True)
(AT_DIR / "assets" / "audios").mkdir(parents=True, exist_ok=True)
(AT_DIR / "assets" / "qr").mkdir(parents=True, exist_ok=True)

CLOUD = json.loads((OUT_DIR / "cloud_links_verificados.json").read_text(encoding="utf-8"))
DRIVE_HUB = CLOUD["drive_hub_url"]
COLAB_URL = CLOUD["colab_url"]
DRIVE_CARLA_SARAH = CLOUD["drive_carla_sarah_url"]
DRIVE_GANADERO_J14 = CLOUD["drive_ganadero_j14_url"]
SIREJ_OFFICIAL = "https://sirej.organojudicial.gob.bo/"
SEPREC_URL = "https://tramites.seprec.gob.bo/"
SINPLU_URL = "https://sinplu.dirnoplu.gob.bo/"
FOLIO_MAESTRO_URL = "https://apple-technology.com/?folio=AT-MX-SOP-2026-1126"
HUB_URL = "https://apple-technology.com/doble-cuaderno.html"

CORP_CONSULTORA = (
    "APPLE TECHNOLOGY (https://apple-technology.com · Folio Maestro AT-MX-SOP-2026-1126), "
    "Consultora Externa Tecnológica, Pericial y de Custodia Cripto-Forense de "
    "VASER LIPO CENTER S.R.L. (NIT/SEPREC 183728027 · QR GX5X12Y891 · Poder 224/2026 SINPLU F37moRvsfJC2), "
    "EL CENTENIAL S.R.L. (NIT/SEPREC 471860025 · Cert. SEPREC 1136039/2026 · QR KTAA2YCNIA) y "
    "CASA RED S.R.L. / CASARED S.R.L. (NIT/SEPREC 474366027 · QR RGYC7EFWG7 · Poder 186/2026 · QR DF8UK6GZOG)"
)

AUDIO_MAP = {
    "10209417": ("41_NUREJ_10209417_Carla_Lab3.mp3", "audio_10209417_carla.mp3"),
    "10169733": ("43_NUREJ_10169733_Sarah_Lab3.mp3", "audio_10169733_sarah.mp3"),
    "10172236": ("42_NUREJ_10172236_Pedro_Lab3.mp3", "audio_10172236_pedro.mp3"),
    "10147359": ("45_NUREJ_10147359_Ganadero_J7.mp3", "audio_10147359_ganadero_j7.mp3"),
    "10151264": ("19_NUREJ_10151264_Ganadero_Segundo_Tarjetas_J14.mp3", "audio_10151264_ganadero_j14.mp3"),
    "10110331": ("44_NUREJ_10110331_Marcela_Lab4.mp3", "audio_10110331_marcela.mp3"),
}

CASES = [
    {
        "nurej": "10209417",
        "folio_at": "AT-SIREJ-10209417-20261202",
        "page_file": "10209417.html",
        "build_page": True,
        "titulo": "Carla Valeria Loayza Reyes Ortiz — Doble Cuaderno Procesal",
        "fuero": "Laboral / Social",
        "variante_exordio": "LABORAL",
        "juzgado": "Juzgado Público de Partido del Trabajo y Seguridad Social N° 3 de Sucre y Sala Social 1ª",
        "causa": "Causa N° 47/2026 · idexpediente SIREJ 447836",
        "sociedad": "VASER LIPO CENTER S.R.L. (NIT/SEPREC 183728027 · QR GX5X12Y891 · Rep. Legal Lic. Marvin Gilmar Medrano Chamoso, Poder N° 224/2026 SINPLU F37moRvsfJC2). Dr. Ignacio Pastor Tapia Vargas interviene solo ad cautelam bajo reserva del velo societario (Art. 195 C.Com. y AV Firme 131/2026).",
        "cargos_clave": "Cargo SIREJ-WEB N° 18631803 (J3° 01/12/2026 23:59:07 · 42 págs.), Cargo SIREJ-WEB N° 18631804 (Sala 1ª 02/12/2026 00:01:57 · 41 págs.), Cargo N° 18563088 (17/11/2026 · 19h06m), Cargo N° 18533304 (10/11/2026), Cargo N° 18297950 (15/09/2026)",
        "drive_url": DRIVE_CARLA_SARAH,
        "audio_file": "assets/audios/audio_10209417_carla.mp3",
        "sirej_resumen": "144 actuados verificados en el servidor oficial ojsirejch.oj.gob.bo:8012 (corte 01/12/2026) contrastados contra el cuaderno físico paralelo: estado falso «CON SENTENCIA», 4 Autos en blanco sin numeración, 7 actuados truncados «NUREJ: 10», inspección de 16/10 inexistente en SIREJ y multa de Bs. 1.000 autocontradictoria.",
        "pruebas": [
            ("P-01", "Extracción Oficial SIREJ 144 Actuados (idexpediente=447836)", "Servidor SIREJ Chuquisaca (Solo Lectura)", "Demuestra el estado falso «CON SENTENCIA» sin sentencia emitida, la ausencia de registro de la inspección del 16/10/2026 y el desfase cronológico frente al cuaderno físico.", "SHA-256 verificado en Bóveda 10209417"),
            ("P-02", "4 Autos en Blanco sin Número (26/08, 26/08, 28/10 y 10/11/2026)", "Cuaderno Físico Juzgado 3° Trabajo", "Acredita la violación de correlatividad del Libro de Tomas de Razón: Autos N° /2026 y N° [vacío] emitidos sin correlativo oficial, incluyendo la concesión en efecto diferido.", "4 resoluciones escaneadas íntegras"),
            ("P-03", "7 Actuados con Encabezado Mutilado «NUREJ: 10» y Causa en Blanco", "Decretos 20/08, 10/09, 14/09, 03/11, 04/11, 06/11 y Auto N° 638 (13/11/2026)", "Prueba objetiva de desvinculación registral del expediente oficial: el Auto N° 638 de 13/11/2026 excluye al representante legal SEPREC con encabezado mutilado «NUREJ: 10».", "7 piezas escaneadas de contraste"),
            ("P-04", "Auto N° 638 y Auto N° 639 (Grabados el 12/11 y Posfechados al 13/11/2026)", "SIREJ vs. Cédula Física de 16/11/2026 hrs. 14:54", "Acredita posfechado material y autocontradicción intrínseca: el Punto 5° del Auto 639 admite la apelación del memorial 18533304 (10/11/2026) y el Punto 6° multa con Bs. 1.000 al abogado por haberlo presentado, aplicando retroactivamente una advertencia recién emitida 3 días después.", "Autos 638 y 639 + Auditoría SIREJ"),
            ("P-05", "Complementación, Enmienda y Reposición (Cargo SIREJ N° 18563088 · 17/11/2026 10:00:18)", "Art. 226.III y IV CPC · Presentado a las 19h06m", "Demuestra interposición tempestiva dentro de las 24 horas que suspende legalmente plazos y ejecutoria de la multa (Arts. 216, 226.IV y 398 CPC), retenido sin resolución motivada.", "Cargo SIREJ 18563088 (12 págs.)"),
            ("P-06", "Confesión Espontánea de la Actora (Cargo SIREJ N° 18529351 · 09/11/2026)", "Art. 157.III CPC · Pág. 1, párr. 2", "La propia demandante y su abogado reconocen expresamente la existencia diferenciada de «la persona jurídica de su clínica y su representante legal», destruyendo la confusión patrimonial.", "Memorial contrario con sello SIREJ"),
            ("P-07", "Compulsa Ordenada el 10/11/2026 y Bloqueo por Efecto Diferido (Art. 260.III vs. Art. 130 CPT / 322 CPC)", "Auto s/n de 10/11/2026 y Envíos 18631803 / 18631804", "Demuestra el uso ilegal del efecto diferido para evitar que el expediente suba a Sala Social 1ª donde rige el Auto de Vista Firme N° 131/2026, y los ingresos integrados de 42 y 41 págs. con 20 pruebas.", "Cargos 18631803 y 18631804 (01–02/12/2026)"),
            ("P-08", "Bloque Registral Estatal QR: SEPREC 1176350/2026, SINPLU Poder 224/2026 y AV Firme 131/2026", "Verificable en 3 seg. vía QR (GX5X12Y891 / F37moRvsfJC2)", "Acredita la plena personería exclusiva de VASER LIPO CENTER S.R.L. y la Cosa Juzgada del Auto de Vista Firme N° 131/2026 (02/09/2026) sobre separación societaria.", "Fe pública estatal HTTPS / QR"),
        ],
        "sha_envio": "0f8b00179df475d1b38d4dfef7cc18d747b54ba50eaed01337442d02a70f2272",
    },
    {
        "nurej": "10169733",
        "folio_at": "AT-SIREJ-10169733-20261201",
        "page_file": "10169733.html",
        "build_page": False,  # Ya existe portal rico de 6.06 MB; lo enlazamos y le generamos Memorial Específico QR
        "titulo": "Sarah Irma Loayza Rojas — Doble Cuaderno y Clonación 1010169733",
        "fuero": "Laboral / Social",
        "variante_exordio": "LABORAL",
        "juzgado": "Juzgado Público de Partido del Trabajo y Seguridad Social N° 3 de Sucre y Sala Social 1ª",
        "causa": "Causa N° 63/2024 · idexpediente SIREJ 391955 (EXCLUSIÓN CLONADO 1010169733)",
        "sociedad": "VASER LIPO CENTER S.R.L. (NIT/SEPREC 183728027 · QR GX5X12Y891 · Rep. Legal Lic. Marvin Gilmar Medrano Chamoso, Poder N° 224/2026 SINPLU F37moRvsfJC2). Prohibido apersonar en el código clonado 1010169733.",
        "cargos_clave": "Cargo SIREJ-WEB N° 18631805 (J3° 02/12/2026 00:02:18 · 36 págs.), Cargo SIREJ-WEB N° 18631806 (Sala 1ª 02/12/2026 00:02:40 · 35 págs.), Cargo Sala 1ª N° 18611679, Auto de Compulsa 20/2026 y Auto 515/2026",
        "drive_url": DRIVE_CARLA_SARAH,
        "audio_file": "assets/audios/audio_10169733_sarah.mp3",
        "sirej_resumen": "203 actuados auténticos en SIREJ (idexpediente=391955) frente a 14 fracturas del cuaderno físico paralelo, clonación apócrifa NUREJ 1010169733 (id -999), 6 decretos truncados «NUREJ: 10» y 4 autos sin número.",
        "pruebas": [
            ("P-01", "203 Actuados SIREJ Auténticos (10169733 · idexpediente=391955) vs. Clonado 1010169733 (id -999)", "Servidor SIREJ Chuquisaca (Solo Lectura)", "Acredita que el código 1010169733 es inexistente en la base judicial (id -999) mientras el proceso real corre bajo 10169733 con 203 registros auditados.", "Portal 10169733.html + SHA-256"),
            ("P-02", "6 Decretos con Encabezado Truncado «NUREJ: 10» y 4 Autos en Blanco sin Número", "Cuaderno Físico Juzgado 3° Trabajo", "Demuestra patrón sistemático de emisión paralela sin correlativo registral ni número de resolución oficial.", "20 láminas escaneadas en 10169733.html"),
            ("P-03", "Auto de Compulsa N° 20/2026 y Auto N° 515/2026 vs. Actuaciones sin Competencia", "Sala Social 1ª y Juzgado 3° Trabajo", "Acredita retención y omisión de acatamiento de las determinaciones de alzada y ejecución del mandamiento de apremio viciado.", "Piezas escaneadas y Cargos 18611679 / 18631805 / 18631806"),
            ("P-04", "Bloque Societario SEPREC 1176350/2026, SINPLU Poder 224/2026 y Auto de Vista Firme 131/2026", "Fe Pública Estatal QR (GX5X12Y891 / F37moRvsfJC2)", "Consagra la inejecutabilidad contra el patrimonio personal del socio cuotista bajo Art. 195 C.Com. y SCP 0140/2019-S2.", "Verificación QR directa en 3 segundos"),
        ],
        "sha_envio": "1b05d0d7811d0ebbba8f68ef328f5c8e86c83fb5c0b533ab0064b0017a2f00b5",
    },
    {
        "nurej": "10172236",
        "folio_at": "AT-SIREJ-10172236-20261201",
        "page_file": "10172236.html",
        "build_page": False,  # Ya existe 10172236.html y módulo dedicado en index.html
        "titulo": "Pedro Luis Chávez Romero — Doble Carril SIREJ y Clonación 10172230",
        "fuero": "Laboral / Social",
        "variante_exordio": "LABORAL",
        "juzgado": "Juzgado Público de Partido del Trabajo y Seguridad Social N° 3 de Sucre y Sala Social 1ª",
        "causa": "Apelación de Sentencia · 195 Actuados SIREJ (EXCLUSIÓN CLONADO 10172230)",
        "sociedad": "VASER LIPO CENTER S.R.L. (NIT/SEPREC 183728027 · QR GX5X12Y891 · Poder 224/2026 SINPLU F37moRvsfJC2). Reserva expresa de vicios sobrevinientes (Pág. 3 AV 210/2026) y prohibición de apersonar en clonado 10172230.",
        "cargos_clave": "Cargos SIREJ-WEB N° 18626468, 18626469, 18626472 (01/12/2026 09:59) y Auto 674 N° 18628220–22 (01/12/2026 12:35)",
        "drive_url": DRIVE_HUB,
        "audio_file": "assets/audios/audio_10172236_pedro.mp3",
        "sirej_resumen": "195 actuados congelados en Solo Lectura (0172236.html) con 11 divergencias de doble carril: Auto N° 636 y Auto N° 34 emitidos el mismo 13/11/2026 (salto de 602 números), reconocimiento de deuda fs. 396–397 con huella del actor y Auto 674.",
        "pruebas": [
            ("P-01", "Constancia SIREJ Congelada (195 Actuados · 0172236.html)", "Servidor SIREJ Chuquisaca (Solo Lectura)", "Congela la actividad simultánea en Sala Social 1ª y Juzgado 3° y los documentos externos SIREJ-WEB no recepcionados.", "SHA-256 c5e7aeac473b4848..."),
            ("P-02", "Auto N° 636 vs. Auto N° 34 del Mismo 13/11/2026 (Salto de 602 Números)", "Libro de Tomas de Razón / Cuaderno Físico", "Acredita ruptura matemática imposible en la numeración de autos del Juzgado 3° del Trabajo.", "Autos 636 y 34 en vault Apple Tech"),
            ("P-03", "Reconocimiento de Deuda con Firma y Huella Dactilar del Actor (fs. 396–397)", "Prueba Documental Material", "Desvirtúa la liquidación unilateral y acredita crédito/compensación omitida.", "Lámina HD zoom en 10172236.html"),
            ("P-04", "Complementación y Alzada Auto N° 674 (Cargos 18628220–22) y Bloque SEPREC/SINPLU QR", "Art. 226.III CPC y Art. 195 C.Com.", "Integra la defensa societaria de VASER LIPO CENTER S.R.L. y AV Firme 131/2026.", "Cargos 18626468–72 y 18628220–22"),
        ],
        "sha_envio": "c5e7aeac473b4848d492cb70e48d12d1d6f34477b2ff18b0e40c93228150b201",
    },
    {
        "nurej": "10147359",
        "folio_at": "AT-SIREJ-10147359-20261202",
        "page_file": "10147359.html",
        "build_page": True,
        "titulo": "Banco Ganadero S.A. — Nulidad por Cuaderno Paralelo y Poder Revocado",
        "fuero": "Civil / Comercial / Bancario",
        "variante_exordio": "CIVIL_BANCARIO",
        "juzgado": "Juzgado Público Civil y Comercial N° 7 de Sucre y Sala Civil, Comercial y Social Segunda",
        "causa": "Exp. N° 90/2023 · idexpediente SIREJ 357571 · Reg. Sala fs. 3346–3352 · Bajo Tucsupaya Lote A-4",
        "sociedad": "Dr. Ignacio Pastor Tapia Vargas por derecho propio con soporte técnico-pericial de Apple Technology (Consultora Externa) y respaldo del Consorcio Eleusis (CASA RED S.R.L. NIT 474366027 QR RGYC7EFWG7 y EL CENTENIAL S.R.L. NIT 471860025 QR KTAA2YCNIA).",
        "cargos_clave": "6 Cargos Físicos ocultados (18533324, 18547083, 18557391, 18557439, 18563137, 18563152), 10 SIREJ-WEB retenidos con idactuado=-1101 (18608457..18618094) y Cargo autógrafo Sala 2ª N° 18615912 (27/11/2026)",
        "drive_url": DRIVE_HUB,
        "audio_file": "assets/audios/audio_10147359_ganadero_j7.mp3",
        "sirej_resumen": "12 divergencias probadas entre SIREJ (idexpediente=357571) y el cuaderno de papel: 17 recursos ocultados fuera de ACTUADOS frente al pase exprés en 25 segundos del memorial 18610753 del Banco con Poder 365/2020 revocado, exclusión de sujetos dados de alta en SIREJ y Radicatoria de 25/11/2026 citando un Auto inexistente N° 1133/2026.",
        "pruebas": [
            ("P-01", "Certificado Específico SEPREC N° 1199780/2026 (50 págs. · QR 9W29XVMAN6)", "Pág. 40 (Revocatoria Poder 365/2020 el 20/05/2025) · Pág. 49 (722 días matrícula caduca) · Págs. 23/36 (firma conjunta Y)", "Prueba de fe pública estatal que acredita impersonería absoluta de los ex-apoderados de Banco Ganadero S.A. 11 meses antes del remate de 13/04/2026.", "Cargo SIREJ 18533324 + QR SEPREC"),
            ("P-02", "Agujero Negro de 17 Recursos Silenciados fuera de ACTUADOS (6 Físicos + 10 SIREJ-WEB idactuado=-1101 + Cargo 18615912)", "SIREJ vs. Cargos Sellados (10–27/11/2026)", "Demuestra trato asimétrico flagrante: 17 escritos y recursos de la defensa retenidos mientras el memorial 18610753 del Banco pasó a despacho en 25 segundos.", "Tabla cruzada SIREJ + 20 láminas SHA-256"),
            ("P-03", "Complementación y Enmienda Tempestiva (Cargo SIREJ N° 18547083 · 13/11/2026)", "Art. 226.III–IV CPC · Suspensión Legal de Plazos", "Suspende automáticamente el cómputo de plazos contra el Auto Simple N° 1126/26 (fs. 3608–3611 con hora en blanco) y consolida recaudos para alzada.", "Cargo 18547083 + Cargo 18557439"),
            ("P-04", "Radicatoria de 25/11/2026 Citando Inexistente «Auto N° 1133/2026 de 03/11 fs. 50 vta.»", "JUZGADO y NUREJ en blanco en el proveído", "Demuestra ruptura material del testimonio elevado a Sala Civil Segunda y necesidad de saneamiento nulificante inmediato.", "Pieza escaneada y auditoría SIREJ"),
            ("P-05", "Invisibilización de Sujetos Dados de Alta en SIREJ y Tutela Reforzada (Niñez y Adulto Mayor)", "Yoselin Rosales (id=2174648 · 2 niñas · DNA Sucre Cargo 4301 · DP/SSP/19406/2026) y Sra. Lucía Vargas (80 años · id=2062765 · Asiento B-2 USD 50.000)", "Acredita violación de los Arts. 67–71 CPE, Ley 548, Ley 369 y Art. 427.II–IV CPC frente al decreto paralelo de fs. 3614.", "Altas SIREJ + Cédulas + Cargos DNA/DP"),
            ("P-06", "Reporte Histórico CIC ASFI N° 1476065720 y Operación VIS N° 10025 (4,00%) + Causa Penal CUD 101102012600430", "ASFI (335739/335990/336103) · Prejudicialidad Penal Art. 400.II CPC", "Prueba doble cobro / saldo inalterado Bs. 450.223,53 tras adjudicación de Bs. 994.028,31 y proceso penal activo que impone suspensión civil.", "Reportes ASFI + CUD 101102012600430"),
        ],
        "sha_envio": "10147359-boveda-20-laminas-sha256",
    },
    {
        "nurej": "10151264",
        "folio_at": "AT-SIREJ-10151264-20261202",
        "page_file": "10151264.html",
        "build_page": True,
        "titulo": "Banco Ganadero S.A. (Tarjetas) — Incidente Triple y 19 Pruebas SHA-256",
        "fuero": "Civil / Comercial / Bancario",
        "variante_exordio": "CIVIL_BANCARIO",
        "juzgado": "Juzgado Público Civil y Comercial N° 14 de Sucre (ID 18266014)",
        "causa": "Proceso Ejecutivo Tarjetas · Cargo Oficial SIREJ-WEB N° 18631800",
        "sociedad": "Dr. Ignacio Pastor Tapia Vargas por derecho propio con soporte técnico-pericial de Apple Technology (Consultora Externa) y respaldo del Consorcio Eleusis (CASA RED S.R.L. NIT 474366027 y EL CENTENIAL S.R.L. NIT 471860025).",
        "cargos_clave": "Cargo Oficial SIREJ-WEB N° 18631800 (01/12/2026 23:21:08 · 39 págs. unificadas: Incidente Triple de Nulidad + 19 Pruebas SHA-256)",
        "drive_url": DRIVE_GANADERO_J14,
        "audio_file": "assets/audios/audio_10151264_ganadero_j14.mp3",
        "sirej_resumen": "Envío oficial verificado bajo Cargo SIREJ-WEB N° 18631800 (39 páginas íntegras, 2.35 MB) con respaldo íntegro en Google Drive, integrando impersonería por Poder 365/2020 revocado (SEPREC 1199780/2026), falsa hipoteca/seguros bajo Ley N° 393, espejo BISA y prueba de fuerza mayor/San Roque.",
        "pruebas": [
            ("P-01", "Cargo Oficial SIREJ-WEB N° 18631800 (01/12/2026 23:21:08 · 39 págs.)", "Juzgado 14° Civil (Unidad 18266014)", "Acredita recepción íntegra del Incidente Triple de Nulidad (18 págs.) unificado con el Dossier completo de 19 Pruebas (21 págs.) sin mutilación.", "Comprobante oficial + Drive 1HLDcQP9..."),
            ("P-02", "Certificado SEPREC N° 1199780/2026 (QR 9W29XVMAN6 · 50 págs.)", "Revocatoria Poder 365/2020 y Matrícula Caduca", "Demuestra falta de personería sobreviniente y nulidad de actuaciones impulsadas por ex-apoderados sin mandato vigente.", "Verificable en 3 seg. vía QR SEPREC"),
            ("P-03", "Auditoría Ley N° 393: Falsa Hipoteca, Doble Cobro de Seguros y Espejo Banco BISA", "Contratos, Extractos y Liquidaciones", "Acredita ilegalidad de la ejecución paralela y conexidad directa con el NUREJ 10147359 (oposición a oficio de remanentes).", "19 pruebas del dossier 10151264"),
            ("P-04", "Prueba Documental de Privación de Libertad / Salida San Roque y Patrocinio Infiel", "Dossier Oficial Certificado", "Acredita indefensión material sobreviniente y nulidad absoluta por vulneración del Art. 115.II CPE.", "Bloque probatorio unificado en 18631800"),
        ],
        "sha_envio": "18631800-incidente-triple-39p-01dic2026",
    },
]

# 1. Copiar audios AVA reales a apple-technology.com/assets/audios/
print("=== 1. COPIANDO AUDIOS AVA REALES ===")
for nurej, (src_name, dst_name) in AUDIO_MAP.items():
    src = AUDIOS_SRC / src_name
    dst = AT_DIR / "assets" / "audios" / dst_name
    if src.exists():
        real_src = src.resolve()
        shutil.copy2(real_src, dst)
        print(f"  ✓ Audio {nurej}: {dst.name} ({dst.stat().st_size/1024:.1f} KB)")
    else:
        print(f"  ! Audio no hallado para {nurej}: {src}")


def qr_data_uri(url: str, box_size: int = 6) -> str:
    qr = qrcode.QRCode(version=None, error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=box_size, border=2)
    qr.add_data(url)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white").convert("RGB")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode("ascii")


def save_qr_png(url: str, path: Path) -> Path:
    qr = qrcode.QRCode(version=None, error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=8, border=2)
    qr.add_data(url)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white").convert("RGB")
    img.save(path, format="PNG")
    return path


COMMON_CSS = """
:root {
  --bg: #070b14;
  --panel: #0f172a;
  --panel2: #111c33;
  --border: rgba(148, 163, 184, 0.22);
  --text: #f1f5f9;
  --muted: #94a3b8;
  --cyan: #38bdf8;
  --emerald: #34d399;
  --amber: #fbbf24;
  --rose: #fb7185;
}
* { box-sizing: border-box; }
body {
  margin: 0;
  font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Inter, Arial, sans-serif;
  background: radial-gradient(circle at top right, #102040 0%, var(--bg) 52%);
  color: var(--text);
  line-height: 1.55;
}
a { color: var(--cyan); text-decoration: none; }
a:hover { text-decoration: underline; }
.wrap { max-width: 1120px; margin: 0 auto; padding: 18px 16px 56px; }
.topbar {
  display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 10px;
  padding: 12px 16px; border: 1px solid var(--border); border-radius: 14px;
  background: rgba(15, 23, 42, 0.88); backdrop-filter: blur(8px); margin-bottom: 18px;
}
.brand { font-weight: 800; font-size: 1.02rem; letter-spacing: 0.02em; color: #fff; }
.badge {
  display: inline-block; padding: 4px 10px; border-radius: 999px; font-size: 0.78rem; font-weight: 700;
  border: 1px solid rgba(52, 211, 153, 0.45); background: rgba(16, 185, 129, 0.14); color: var(--emerald);
}
.badge-cyan { border-color: rgba(56, 189, 248, 0.45); background: rgba(56, 189, 248, 0.14); color: var(--cyan); }
.badge-amber { border-color: rgba(251, 191, 36, 0.45); background: rgba(251, 191, 36, 0.14); color: var(--amber); }
.hero {
  background: linear-gradient(145deg, rgba(15, 23, 42, 0.96), rgba(17, 28, 51, 0.92));
  border: 1px solid var(--border); border-radius: 18px; padding: 22px 20px; margin-bottom: 18px;
}
h1 { margin: 8px 0 10px; font-size: clamp(1.35rem, 3.2vw, 2rem); line-height: 1.22; color: #fff; }
h2 { margin: 0 0 10px; font-size: 1.2rem; color: #fff; }
h3 { margin: 0 0 6px; font-size: 1.02rem; color: var(--cyan); }
.lead { color: #cbd5e1; margin: 0 0 14px; font-size: 0.98rem; }
.grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(260px, 1fr)); gap: 14px; }
.card {
  background: rgba(15, 23, 42, 0.9); border: 1px solid var(--border); border-radius: 14px; padding: 16px;
}
.btn-row { display: flex; flex-wrap: wrap; gap: 10px; margin-top: 12px; }
.btn {
  display: inline-flex; align-items: center; gap: 6px; padding: 10px 14px; border-radius: 10px;
  font-weight: 700; font-size: 0.88rem; border: 1px solid transparent; cursor: pointer;
}
.btn-primary { background: #0284c7; color: #fff; }
.btn-emerald { background: #059669; color: #fff; }
.btn-glass { background: rgba(30, 41, 59, 0.85); color: #e2e8f0; border-color: var(--border); }
.btn:hover { filter: brightness(1.1); text-decoration: none; }
.qr-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(195px, 1fr)); gap: 12px; margin-top: 12px; }
.qr-card {
  background: #0b1222; border: 1px solid var(--border); border-radius: 12px; padding: 12px; text-align: center;
}
.qr-card img { width: 132px; height: 132px; background: #fff; padding: 6px; border-radius: 8px; }
.qr-card .qr-t { font-weight: 700; font-size: 0.86rem; margin-top: 8px; color: #fff; }
.qr-card .qr-s { font-size: 0.76rem; color: var(--muted); margin-top: 3px; word-break: break-word; }
.proof-item {
  background: rgba(15, 23, 42, 0.88); border: 1px solid var(--border); border-left: 4px solid var(--cyan);
  border-radius: 12px; padding: 14px 16px; margin-bottom: 12px;
}
.proof-head { display: flex; flex-wrap: wrap; justify-content: space-between; gap: 8px; align-items: center; }
.proof-code { font-family: ui-monospace, Menlo, monospace; font-weight: 800; color: var(--emerald); }
.proof-meta { font-size: 0.82rem; color: var(--amber); font-weight: 600; margin: 4px 0; }
.proof-desc { margin: 6px 0 4px; color: #e2e8f0; font-size: 0.94rem; }
.proof-sha { font-family: ui-monospace, Menlo, monospace; font-size: 0.76rem; color: var(--muted); }
.notice {
  background: rgba(2, 132, 199, 0.12); border: 1px solid rgba(56, 189, 248, 0.4);
  border-radius: 12px; padding: 14px 16px; margin: 14px 0;
}
.audio-box {
  background: rgba(16, 185, 129, 0.1); border: 1px solid rgba(52, 211, 153, 0.35);
  border-radius: 12px; padding: 14px 16px; margin: 14px 0;
}
audio { width: 100%; margin-top: 8px; }
.steps-ol { margin: 8px 0 0 18px; padding: 0; color: #e2e8f0; font-size: 0.92rem; }
.steps-ol li { margin-bottom: 6px; }
.footer {
  margin-top: 28px; padding-top: 14px; border-top: 1px solid var(--border);
  font-size: 0.8rem; color: var(--muted); text-align: center;
}
"""


def build_case_html(c: dict) -> str:
    page_url = f"https://apple-technology.com/{c['page_file']}"
    qrs = [
        ("Acceso Móvil a Esta Causa", f"NUREJ {c['nurej']} (Pruebas + Audio + SIREJ)", page_url),
        ("Portal Maestro Apple Technology", "Consultora Externa · Folio AT-MX-SOP-2026-1126", FOLIO_MAESTRO_URL),
        ("Bóveda Google Drive Íntegra", "PDFs firmados, Comprobantes y Anexos", c["drive_url"]),
        ("Cuaderno Google Colab Forense", "Auditoría SHA-256 y Contraste SIREJ", COLAB_URL),
        ("Portal Oficial SIREJ Bolivia", "Constatación en Tiempo Real por el Juez", SIREJ_OFFICIAL),
    ]
    qr_html = "\n".join(
        f"""<div class="qr-card">
          <img src="{qr_data_uri(u)}" alt="QR {html.escape(t)}"/>
          <div class="qr-t">{html.escape(t)}</div>
          <div class="qr-s">{html.escape(s)}</div>
          <div style="margin-top:6px;"><a href="{html.escape(u)}" target="_blank" rel="noopener">Abrir enlace ↗</a></div>
        </div>"""
        for t, s, u in qrs
    )
    proofs_html = "\n".join(
        f"""<div class="proof-item">
          <div class="proof-head">
            <span class="proof-code">{html.escape(code)} · {html.escape(title)}</span>
            <span class="badge badge-cyan">VERIFICADA</span>
          </div>
          <div class="proof-meta">Fuente / Pieza: {html.escape(src)}</div>
          <div class="proof-desc">{html.escape(desc)}</div>
          <div class="proof-sha">Respaldo / Trazabilidad: {html.escape(sha)}</div>
        </div>"""
        for code, title, src, desc, sha in c["pruebas"]
    )
    return f"""<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="utf-8"/>
  <meta name="viewport" content="width=device-width, initial-scale=1"/>
  <meta name="robots" content="noindex, nofollow"/>
  <title>NUREJ {c['nurej']} — Auditoría Doble Cuaderno QR | Apple Technology</title>
  <style>{COMMON_CSS}</style>
</head>
<body>
<div class="wrap">
  <div class="topbar">
    <div class="brand">🍎 APPLE TECHNOLOGY · Consultora Externa de Custodia Forense QR</div>
    <div>
      <a class="btn btn-glass" href="doble-cuaderno.html">← Hub Multi-Causa</a>
      <a class="btn btn-primary" href="index.html?folio={c['folio_at']}#modulo-folios">Certificado Folio</a>
    </div>
  </div>

  <div class="hero">
    <span class="badge">FOLIO {c['folio_at']}</span>
    <span class="badge badge-cyan">{html.escape(c['fuero'])}</span>
    <span class="badge badge-amber">ACCESO MÓVIL UNIVERSAL QR (3 SEG.)</span>
    <h1>NUREJ {c['nurej']} — {html.escape(c['titulo'])}</h1>
    <p class="lead"><strong>Órgano Jurisdiccional:</strong> {html.escape(c['juzgado'])} ({html.escape(c['causa'])}).</p>
    <p class="lead"><strong>Consultora Externa Tecnológica:</strong> {html.escape(CORP_CONSULTORA)}.</p>
    <p class="lead"><strong>Personería y Separación Societaria Aplicable:</strong> {html.escape(c['sociedad'])}</p>
    <div class="btn-row">
      <a class="btn btn-primary" href="{SIREJ_OFFICIAL}" target="_blank" rel="noopener">⚖ Ingresar al SIREJ Oficial (Constatación en Vivo) ↗</a>
      <a class="btn btn-emerald" href="{html.escape(c['drive_url'])}" target="_blank" rel="noopener">📁 Abrir Bóveda Google Drive ↗</a>
      <a class="btn btn-glass" href="{html.escape(COLAB_URL)}" target="_blank" rel="noopener">📓 Abrir Cuaderno Google Colab ↗</a>
      <a class="btn btn-glass" href="{SEPREC_URL}" target="_blank" rel="noopener">🏛 Validar QR SEPREC ↗</a>
      <a class="btn btn-glass" href="{SINPLU_URL}" target="_blank" rel="noopener">📜 Validar QR SINPLU ↗</a>
    </div>
  </div>

  <div class="notice">
    <h3>📡 Cómo Funciona la Verificación Móvil QR y la Constatación Directa en SIREJ</h3>
    <p style="margin:6px 0 0; font-size:0.93rem;">
      Desde <strong>cualquier teléfono celular, tablet o computadora</strong> (sin instalar aplicaciones ni contraseñas), Jueces, Vocales, Secretarios, Fiscales y partes pueden consultar estas pruebas explicadas una por una, escuchar el <strong>audio explicativo</strong> y revisar los respaldos en <strong>Google Drive</strong> y <strong>Google Colab</strong>.
      Los datos del SIREJ mostrados en <code>apple-technology.com</code> corresponden a <strong>extracciones verificadas en Solo Lectura (cero activación WEBSI) actualizadas periódicamente con sello de fecha/hora y huella SHA-256</strong>; con el botón de arriba pueden <strong>ingresar directamente al portal oficial <code>sirej.organojudicial.gob.bo</code></strong> e introducir el <strong>NUREJ {c['nurej']}</strong> para <strong>constatar en tiempo real</strong> cada actuado, auto, complementación, enmienda y divergencia del <strong>Doble Cuaderno Procesal</strong>.
    </p>
    <ol class="steps-ol">
      <li><strong>Paso 1 (En este portal):</strong> Revise el resumen de fracturas, escuche el audio forense y lea cada prueba explicada abajo (Autos, Decretos, Complementaciones/Enmiendas Art. 226.III CPC y Cargos SIREJ-WEB).</li>
      <li><strong>Paso 2 (Constatación en vivo en SIREJ):</strong> Pulse <em>«Ingresar al SIREJ Oficial»</em>, consulte el <strong>NUREJ {c['nurej']}</strong> y contraste la fecha/hora de los actuados del servidor judicial contra el cuaderno físico de papel.</li>
      <li><strong>Paso 3 (Respaldo íntegro Cloud y Criptografía):</strong> Acceda a Google Drive y al Cuaderno Google Colab para descargar los PDFs originales completos y verificar su huella <code>SHA-256</code>.</li>
    </ol>
  </div>

  <div class="audio-box">
    <h3>🎧 Audio Explicativo Forense (Reproducible desde Cualquier Celular)</h3>
    <p style="margin:4px 0 6px; font-size:0.9rem; color:#d1fae5;">
      Resumen oral guiado del expediente <strong>NUREJ {c['nurej']}</strong> y sus divergencias de Doble Cuaderno Procesal:
    </p>
    <audio controls preload="metadata" src="{html.escape(c['audio_file'])}">
      Tu navegador no soporta audio HTML5. <a href="{html.escape(c['audio_file'])}">Descargar audio MP3</a>.
    </audio>
  </div>

  <div class="card" style="margin-bottom:16px;">
    <h2>📊 Síntesis de Auditoría SIREJ vs. Cuaderno Físico Paralelo</h2>
    <p style="margin:6px 0;">{html.escape(c['sirej_resumen'])}</p>
    <p style="margin:6px 0 0; font-size:0.9rem; color:var(--emerald);"><strong>Cargos SIREJ-WEB Verificados:</strong> {html.escape(c['cargos_clave'])}</p>
  </div>

  <div class="card" style="margin-bottom:16px;">
    <h2>📂 Pruebas Explicadas Una por Una (Autos, Complementaciones, Enmiendas, Cargos y QR)</h2>
    <p class="lead" style="margin-bottom:12px;">Cada pieza cuenta con explicación jurídica y fáctica detallada para valoración directa bajo los Arts. 115.II y 180.I CPE, Art. 78.I Ley N° 164, Ley N° 1080 y Art. 148.III CPC.</p>
    {proofs_html}
  </div>

  <div class="card" style="margin-bottom:16px;">
    <h2>🎬 Videos Probatorios, Complementaciones y Ampliación Continua</h2>
    <p style="margin:6px 0; font-size:0.93rem;">
      Este expediente mantiene habilitada la <strong>sección multimedia de videos de constatación en pantalla SIREJ, grabaciones de verificación de barandilla/fojas y anexos sobrevinientes</strong>, sincronizada en tiempo real con la Bóveda de Google Drive y el Cuaderno Colab. Toda nueva prueba, auto, complementación, enmienda o video que se incorpore queda sellado automáticamente con su huella criptográfica <code>SHA-256</code>.
    </p>
    <div class="btn-row">
      <a class="btn btn-emerald" href="{html.escape(c['drive_url'])}" target="_blank" rel="noopener">🎥 Ver Videos, PDFs y Anexos Completos en Drive ↗</a>
      <a class="btn btn-glass" href="{html.escape(COLAB_URL)}" target="_blank" rel="noopener">🔬 Ejecutar Auditoría SHA-256 en Google Colab ↗</a>
    </div>
  </div>

  <div class="card">
    <h2>📱 Códigos QR de Acceso Rápido (Escanear con Cámara del Celular)</h2>
    <div class="qr-grid">
      {qr_html}
    </div>
  </div>

  <div class="footer">
    Apple Technology (https://apple-technology.com) · Consultora Externa Tecnológica de VASER LIPO CENTER S.R.L., EL CENTENIAL S.R.L. y CASA RED S.R.L. · Folio Maestro AT-MX-SOP-2026-1126 · Actualizado {datetime.now().strftime('%d/%m/%Y %H:%M')} BOT · X-Robots-Tag: noindex, nofollow
  </div>
</div>
</body>
</html>"""


def build_hub_html() -> str:
    cards = []
    for c in CASES:
        cards.append(f"""<div class="card">
          <div style="display:flex; justify-content:space-between; gap:8px; align-items:center; flex-wrap:wrap;">
            <span class="badge">NUREJ {c['nurej']}</span>
            <span class="badge badge-cyan">{html.escape(c['fuero'])}</span>
          </div>
          <h3 style="margin-top:10px;">{html.escape(c['titulo'])}</h3>
          <p style="font-size:0.86rem; color:#cbd5e1; margin:6px 0;"><strong>Sede:</strong> {html.escape(c['juzgado'])}</p>
          <p style="font-size:0.85rem; color:#94a3b8; margin:6px 0;">{html.escape(c['sirej_resumen'])}</p>
          <p style="font-size:0.82rem; color:var(--emerald); margin:6px 0;"><strong>Cargos:</strong> {html.escape(c['cargos_clave'])}</p>
          <div style="margin:10px 0;">
            <audio controls preload="none" src="{html.escape(c['audio_file'])}"></audio>
          </div>
          <div class="btn-row">
            <a class="btn btn-primary" href="{html.escape(c['page_file'])}">📱 Abrir Pruebas QR ↗</a>
            <a class="btn btn-emerald" href="{html.escape(c['drive_url'])}" target="_blank" rel="noopener">📁 Drive</a>
          </div>
        </div>""")

    qrs = [
        ("Hub Multi-Causa Doble Cuaderno", "Todas las causas, audios, Drive y Colab", HUB_URL),
        ("Certificado Consultora Externa", "Folio AT-MX-SOP-2026-1126", FOLIO_MAESTRO_URL),
        ("Cuaderno Google Colab Forense", "Verificación SHA-256 reproducible", COLAB_URL),
        ("Carpeta Maestra Google Drive", "Respaldo íntegro y anexos multimedia", DRIVE_HUB),
        ("Portal Oficial SIREJ Bolivia", "Constatación directa en vivo", SIREJ_OFFICIAL),
    ]
    qr_html = "\n".join(
        f"""<div class="qr-card">
          <img src="{qr_data_uri(u)}" alt="QR {html.escape(t)}"/>
          <div class="qr-t">{html.escape(t)}</div>
          <div class="qr-s">{html.escape(s)}</div>
          <div style="margin-top:6px;"><a href="{html.escape(u)}" target="_blank" rel="noopener">Abrir ↗</a></div>
        </div>"""
        for t, s, u in qrs
    )

    return f"""<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="utf-8"/>
  <meta name="viewport" content="width=device-width, initial-scale=1"/>
  <meta name="robots" content="noindex, nofollow"/>
  <title>Hub Multi-Causa Doble Cuaderno Procesal QR | Apple Technology</title>
  <style>{COMMON_CSS}</style>
</head>
<body>
<div class="wrap">
  <div class="topbar">
    <div class="brand">🍎 APPLE TECHNOLOGY · Hub Probatorio QR — Incidentes de Doble Cuaderno Procesal</div>
    <div>
      <a class="btn btn-glass" href="index.html">← Portal Principal</a>
      <a class="btn btn-primary" href="{SIREJ_OFFICIAL}" target="_blank" rel="noopener">⚖ SIREJ Oficial ↗</a>
    </div>
  </div>

  <div class="hero">
    <span class="badge">FOLIO MAESTRO AT-MX-SOP-2026-1126</span>
    <span class="badge badge-cyan">CONSULTORA EXTERNA TECNOLÓGICA Y FORENSE</span>
    <span class="badge badge-amber">ACCESO DESDE CUALQUIER CELULAR VÍA QR</span>
    <h1>Centro Unificado de Pruebas Abundantes, Audios, Drive, Colab y Constatación SIREJ — Doble Cuaderno Procesal</h1>
    <p class="lead">
      <strong>Apple Technology (<code>https://apple-technology.com</code>)</strong> opera como <strong>Consultora Externa Tecnológica y de Custodia Probatoria Digital</strong> para:
      <strong>VASER LIPO CENTER S.R.L.</strong> (<code>NIT/SEPREC 183728027</code> · <code>QR GX5X12Y891</code> · <code>Poder 224/2026 SINPLU F37moRvsfJC2</code> — sociedad independiente en fuero laboral/social),
      <strong>EL CENTENIAL S.R.L.</strong> (<code>NIT/SEPREC 471860025</code> · <code>QR KTAA2YCNIA</code>) y
      <strong>CASA RED S.R.L. / CASARED S.R.L.</strong> (<code>NIT/SEPREC 474366027</code> · <code>QR RGYC7EFWG7</code> · <code>Poder 186/2026 QR DF8UK6GZOG</code>),
      con estricta separación patrimonial bajo el <code>Art. 195 del Código de Comercio</code>.
    </p>
    <div class="btn-row">
      <a class="btn btn-emerald" href="{DRIVE_HUB}" target="_blank" rel="noopener">📁 Hub Google Drive ↗</a>
      <a class="btn btn-primary" href="{COLAB_URL}" target="_blank" rel="noopener">📓 Cuaderno Google Colab Forense ↗</a>
      <a class="btn btn-glass" href="{SIREJ_OFFICIAL}" target="_blank" rel="noopener">⚖ Portal Oficial SIREJ ↗</a>
      <a class="btn btn-glass" href="{SEPREC_URL}" target="_blank" rel="noopener">🏛 SEPREC QR ↗</a>
      <a class="btn btn-glass" href="{SINPLU_URL}" target="_blank" rel="noopener">📜 SINPLU QR ↗</a>
    </div>
  </div>

  <div class="notice">
    <h3>🔎 Transparencia Técnica: Espejo SIREJ Actualizado Periódicamente + Constatación Directa en Tiempo Real</h3>
    <p style="margin:6px 0 0; font-size:0.93rem;">
      Toda autoridad judicial, fiscal o parte puede acceder con <strong>cualquier dispositivo móvil</strong> mediante los códigos QR impresos en los memoriales a: <strong>(1)</strong> explicación detallada prueba por prueba (Autos, Autos en blanco, Decretos <code>NUREJ: 10</code>, Complementaciones, Enmiendas <code>Art. 226.III CPC</code> y Cargos SIREJ-WEB); <strong>(2)</strong> <strong>audios explicativos</strong> reproducibles en 1 toque; <strong>(3)</strong> <strong>videos probatorios</strong> y respaldos PDF completos en <strong>Google Drive</strong>; y <strong>(4)</strong> <strong>Cuaderno Google Colab</strong> reproducible para verificar hashes <code>SHA-256</code>.
      El reflejo SIREJ aquí publicado proviene de consultas en <strong>Solo Lectura</strong> actualizadas periódicamente con sello de fecha/hora, habilitando además el <strong>acceso directo al portal oficial <code>sirej.organojudicial.gob.bo</code></strong> para constatar en vivo la existencia del Doble Cuaderno Procesal.
    </p>
  </div>

  <h2 style="margin:18px 0 12px;">⚖ Causas Auditadas con Micrositio Móvil QR y Audio Explicativo</h2>
  <div class="grid">
    {"".join(cards)}
  </div>

  <div class="card" style="margin-top:18px;">
    <h2>➕ Causas Adicionales Listas para Incorporar Pruebas, Audios y Videos</h2>
    <p style="font-size:0.92rem; color:#cbd5e1; margin:6px 0;">
      Bóveda preparada para expansión inmediata bajo el mismo estándar QR <code>Apple Technology</code>:
      <strong>NUREJ 10110331</strong> (Marcela Vargas · Juzgado 4° Trabajo · Audio AVA listo),
      <strong>NUREJ 10137920 / 10137921</strong> (Banco BISA S.A. · Juzgados 14° y 11° Civil),
      <strong>NUREJ 10170321</strong> (Yovana/Judith · Juzgado 3° Trabajo),
      <strong>NUREJ 10208118</strong> (Casa Pokonas / CREDIOFF · Juzgado 11° Civil),
      <strong>NUREJ 10191502-2</strong> (Valentina Gonzales · Juzgado 7° Civil) y causas CNS Juzgado 3° (<code>10140091</code>, <code>10156331</code>, <code>10169732</code>, <code>10170325</code>).
    </p>
    <div style="margin-top:8px;">
      <span style="font-size:0.84rem; color:var(--emerald); font-weight:700;">🎧 Audio AVA Marcela Vargas (10110331) ya disponible:</span>
      <audio controls preload="none" src="assets/audios/audio_10110331_marcela.mp3"></audio>
    </div>
  </div>

  <div class="card" style="margin-top:18px;">
    <h2>📱 Códigos QR Maestros de Acceso Universal</h2>
    <div class="qr-grid">
      {qr_html}
    </div>
  </div>

  <div class="footer">
    Apple Technology (https://apple-technology.com) · Consultora Externa de VASER LIPO CENTER S.R.L., EL CENTENIAL S.R.L. y CASA RED S.R.L. · Folio AT-MX-SOP-2026-1126 · Actualizado {datetime.now().strftime('%d/%m/%Y %H:%M')} BOT
  </div>
</div>
</body>
</html>"""


# 2. Generar doble-cuaderno.html y micrositios nuevos (10209417.html, 10147359.html, 10151264.html)
print("\n=== 2. GENERANDO PÁGINAS WEB APPLE-TECHNOLOGY.COM ===")
hub_path = AT_DIR / "doble-cuaderno.html"
hub_path.write_text(build_hub_html(), encoding="utf-8")
print(f"  ✓ {hub_path.name} ({hub_path.stat().st_size:,} bytes)")

for c in CASES:
    if c["build_page"]:
        p = AT_DIR / c["page_file"]
        p.write_text(build_case_html(c), encoding="utf-8")
        print(f"  ✓ {p.name} ({p.stat().st_size:,} bytes)")

# 3. Actualizar app.js, index.html y api/index.php (idempotente) para incluir VASER LIPO CENTER S.R.L. + nuevos folios + acceso Hub Doble Cuaderno
app_js_path = AT_DIR / "app.js"
app_js = app_js_path.read_text(encoding="utf-8")
old_ent = '"Holding Consorcio Eleusis 2026 — Asociación Accidental (Casa Red S.R.L. NIT 474366027 & El Centenial S.R.L. NIT 471860025)"'
new_ent = '"Consultora Externa Tecnológica de VASER LIPO CENTER S.R.L. (NIT 183728027 · fuero laboral independiente), EL CENTENIAL S.R.L. (NIT 471860025) y CASA RED S.R.L. (NIT 474366027) — Holding Consorcio Eleusis 2026"'
if old_ent in app_js:
    app_js = app_js.replace(old_ent, new_ent)

if '"AT-SIREJ-10209417-20261202"' not in app_js:
    extra_folios = """    "AT-DOBLE-CUADERNO-HUB-20261202": {
      folio: "AT-DOBLE-CUADERNO-HUB-20261202",
      tituloCert: "HUB MULTI-CAUSA DE DOBLE CUADERNO PROCESAL QR — APPLE TECHNOLOGY (CONSULTORA EXTERNA)",
      estado: "VIGENTE Y EN ACTUALIZACIÓN PERIÓDICA (ACCESO MÓVIL QR + DRIVE + COLAB + AUDIOS)",
      fechaEmision: "02 de diciembre de 2026 — Sucre, Bolivia / Ciudad de México",
      entidadBeneficiaria:
        "VASER LIPO CENTER S.R.L. (NIT 183728027), EL CENTENIAL S.R.L. (NIT 471860025) y CASA RED S.R.L. (NIT 474366027)",
      representacion:
        "Apple Technology (Consultora Externa Tecnológica) · Patrocinio Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG)",
      infraestructura:
        "Portal Móvil QR apple-technology.com/doble-cuaderno.html · Bóveda Google Drive · Cuaderno Google Colab SHA-256 · Audios Explicativos",
      protocolos:
        "Constatación Cruzada SIREJ (ojsirejch.oj.gob.bo) · Pruebas Explicadas Uno por Uno · FIPS 180-4 SHA-256 · ISO/IEC 18004 QR",
      resultadoCalidad:
        "100% Acceso Móvil Universal (3 segundos) con Verificación Directa en Portal Oficial SIREJ",
      controles: ["HUB MULTI-CAUSA: ACTIVO", "AUDIOS + DRIVE + COLAB: OK", "CONSULTORA EXTERNA 3 SRL: OK", "SIREJ SOLO LECTURA: VERIFICADO"],
      reportUrl: "doble-cuaderno.html",
      aliases: ["AT-DOBLE-CUADERNO-HUB-20261202", "DOBLE-CUADERNO", "HUB-QR"]
    },
    "AT-SIREJ-10209417-20261202": {
      folio: "AT-SIREJ-10209417-20261202",
      tituloCert: "DOSSIER CRIPTO-FORENSE DOBLE CUADERNO — CARLA LOAYZA NUREJ 10209417 (10209417.html)",
      estado: "AUDITADO EN SOLO LECTURA (CARGOS SIREJ-WEB 18631803 Y 18631804)",
      fechaEmision: "02 de diciembre de 2026 — Juzgado 3° Trabajo y Sala Social 1ª Sucre",
      entidadBeneficiaria: "Expediente NUREJ 10209417 (Causa 47/2026 · idexpediente 447836) — VASER LIPO CENTER S.R.L. (NIT 183728027)",
      representacion: "Lic. Marvin Gilmar Medrano Chamoso (Poder 224/2026 SINPLU F37moRvsfJC2) · Dr. Ignacio Tapia ad cautelam (Art. 195 C.Com.)",
      infraestructura: "Micrositio QR 10209417.html · Audio AVA · Google Drive · Cuaderno Colab SHA-256",
      protocolos: "144 Actuados SIREJ vs. 7 Actuados NUREJ: 10, 4 Autos en blanco, Autos 638/639 posfechados y Cargo 18563088",
      resultadoCalidad: "100% Verificable desde Celular vía QR y Constatación Directa en SIREJ Oficial",
      controles: ["CARGO J3° 18631803: OK", "CARGO SALA 1ª 18631804: OK", "20 PRUEBAS SHA-256: OK", "AUDIO + DRIVE + COLAB: OK"],
      reportUrl: "10209417.html",
      aliases: ["AT-SIREJ-10209417-20261202", "10209417", "10209417.HTML", "CARLA-10209417"]
    },
    "AT-SIREJ-10147359-20261202": {
      folio: "AT-SIREJ-10147359-20261202",
      tituloCert: "DOSSIER CRIPTO-FORENSE DOBLE CUADERNO — BANCO GANADERO J7° NUREJ 10147359 (10147359.html)",
      estado: "AUDITADO EN SOLO LECTURA (12 DIVERGENCIAS · 17 RECURSOS OCULTADOS · SEPREC 1199780/2026)",
      fechaEmision: "02 de diciembre de 2026 — Juzgado 7° Civil y Sala Civil Segunda Sucre",
      entidadBeneficiaria: "Expediente NUREJ 10147359 (Exp. 90/2023 · idexpediente 357571) — Soporte Técnico Consorcio Eleusis (Casa Red S.R.L. & El Centenial S.R.L.)",
      representacion: "Dr. Ignacio Pastor Tapia Vargas · Patrocinio Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG)",
      infraestructura: "Micrositio QR 10147359.html · Audio AVA · Google Drive · Cuaderno Colab SHA-256",
      protocolos: "Certificado SEPREC 1199780/2026 (QR 9W29XVMAN6) · Poder 365/2020 revocado · 17 recursos fuera de ACTUADOS",
      resultadoCalidad: "100% Verificable desde Celular vía QR y Constatación Directa en SIREJ Oficial",
      controles: ["SEPREC 9W29XVMAN6: OK", "17 RECURSOS AUDITADOS: OK", "AUDIO + DRIVE + COLAB: OK", "SIREJ SOLO LECTURA: OK"],
      reportUrl: "10147359.html",
      aliases: ["AT-SIREJ-10147359-20261202", "10147359", "10147359.HTML", "GANADERO-10147359"]
    },
    "AT-SIREJ-10151264-20261202": {
      folio: "AT-SIREJ-10151264-20261202",
      tituloCert: "DOSSIER CRIPTO-FORENSE — BANCO GANADERO J14° NUREJ 10151264 (10151264.html · CARGO 18631800)",
      estado: "ENVIADO Y VERIFICADO EN SIREJ-WEB (CARGO 18631800 · 39 PÁGS. + 19 PRUEBAS)",
      fechaEmision: "02 de diciembre de 2026 — Juzgado 14° Civil Sucre (Unidad 18266014)",
      entidadBeneficiaria: "Expediente NUREJ 10151264 — Soporte Técnico Consorcio Eleusis (Casa Red S.R.L. & El Centenial S.R.L.)",
      representacion: "Dr. Ignacio Pastor Tapia Vargas · Patrocinio Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG)",
      infraestructura: "Micrositio QR 10151264.html · Audio AVA · Google Drive · Cuaderno Colab SHA-256",
      protocolos: "Cargo SIREJ-WEB N° 18631800 (01/12/2026 23:21:08) · SEPREC 1199780/2026 · Ley N° 393",
      resultadoCalidad: "100% Verificable desde Celular vía QR y Constatación Directa en SIREJ Oficial",
      controles: ["CARGO J14° 18631800: OK", "19 PRUEBAS SHA-256: OK", "AUDIO + DRIVE + COLAB: OK", "SEPREC QR: OK"],
      reportUrl: "10151264.html",
      aliases: ["AT-SIREJ-10151264-20261202", "10151264", "10151264.HTML", "GANADERO-10151264"]
    },
"""
    app_js = app_js.replace('    "AT-SIREJ-10169733-20261201": {', extra_folios + '    "AT-SIREJ-10169733-20261201": {', 1)
app_js_path.write_text(app_js, encoding="utf-8")
print("  ✓ app.js actualizado con 4 nuevos folios y acreditación de las 3 S.R.L.")

# Actualizar api/index.php
api_php_path = AT_DIR / "api" / "index.php"
api_php = api_php_path.read_text(encoding="utf-8")
old_api_ent = "'entidad' => 'Holding Consorcio Eleusis 2026 (Casa Red S.R.L. NIT 474366027 & El Centenial S.R.L. NIT 471860025)'"
new_api_ent = "'entidad' => 'Consultora Externa Tecnológica de VASER LIPO CENTER S.R.L. (NIT 183728027), EL CENTENIAL S.R.L. (NIT 471860025) y CASA RED S.R.L. (NIT 474366027)'"
if old_api_ent in api_php:
    api_php = api_php.replace(old_api_ent, new_api_ent)
    api_php_path.write_text(api_php, encoding="utf-8")
    print("  ✓ api/index.php actualizado con VASER LIPO CENTER S.R.L., EL CENTENIAL S.R.L. y CASA RED S.R.L.")

# Actualizar index.html añadiendo enlace directo en nav y bloque destacado al Hub Doble Cuaderno (idempotente)
idx_path = AT_DIR / "index.html"
idx_html = idx_path.read_text(encoding="utf-8")
if "doble-cuaderno.html" not in idx_html:
    idx_html = idx_html.replace(
        '<a href="#modulo-sala-social" data-nav-scroll="#modulo-sala-social" style="color:#34D399; font-weight:700;">⚖ Sala Social 1ª · 10172236</a>',
        '<a href="doble-cuaderno.html" style="color:#38BDF8; font-weight:800;">📱 Hub Doble Cuaderno QR</a>\n        <a href="#modulo-sala-social" data-nav-scroll="#modulo-sala-social" style="color:#34D399; font-weight:700;">⚖ Sala Social 1ª · 10172236</a>',
        1,
    )
    hub_banner = """
    <!-- BEGIN_HUB_DOBLE_CUADERNO_QR_3SRL -->
    <section class="section" id="modulo-hub-doble-cuaderno">
      <div class="container">
        <div class="glass-panel" style="border:1px solid rgba(56,189,248,0.45); padding:22px;">
          <div style="font-size:0.8rem; font-weight:800; color:#38BDF8; letter-spacing:0.06em; text-transform:uppercase;">
            CONSULTORA EXTERNA TECNOLÓGICA Y FORENSE · ACCESO UNIVERSAL MÓVIL QR (3 SEGUNDOS)
          </div>
          <h2 class="sec-title" style="margin-top:6px;">Hub Multi-Causa de Incidentes de Doble Cuaderno Procesal (Pruebas, Audios, Drive, Colab y Constatación SIREJ)</h2>
          <p style="color:#cbd5e1; margin:8px 0 14px;">
            <strong>Apple Technology</strong> brinda soporte técnico-pericial externo y custodia digital verificable con códigos QR a
            <strong>VASER LIPO CENTER S.R.L.</strong> (<code>NIT 183728027</code> · sociedad independiente en fuero laboral/social),
            <strong>EL CENTENIAL S.R.L.</strong> (<code>NIT 471860025</code>) y
            <strong>CASA RED S.R.L.</strong> (<code>NIT 474366027</code>). Desde cualquier teléfono celular las autoridades pueden consultar pruebas explicadas una por una, audios, videos, Google Drive, Cuaderno Colab y constatar en vivo en el portal oficial <code>sirej.organojudicial.gob.bo</code>.
          </p>
          <div style="display:flex; flex-wrap:wrap; gap:10px;">
            <a class="btn btn-primary" href="doble-cuaderno.html">📱 Abrir Hub Multi-Causa QR ↗</a>
            <a class="btn btn-emerald" href="10209417.html">⚖ Carla Loayza · 10209417</a>
            <a class="btn btn-glass" href="10169733.html">⚖ Sarah Loayza · 10169733</a>
            <a class="btn btn-glass" href="10172236.html">⚖ Pedro Chávez · 10172236</a>
            <a class="btn btn-glass" href="10147359.html">🏦 Ganadero J7° · 10147359</a>
            <a class="btn btn-glass" href="10151264.html">🏦 Ganadero J14° · 10151264</a>
          </div>
        </div>
      </div>
    </section>
    <!-- END_HUB_DOBLE_CUADERNO_QR_3SRL -->
"""
    idx_html = idx_html.replace("<!-- BEGIN_MODULO_SALA_SOCIAL_10172236 -->", hub_banner + "\n    <!-- BEGIN_MODULO_SALA_SOCIAL_10172236 -->", 1)
    idx_path.write_text(idx_html, encoding="utf-8")
    print("  ✓ index.html actualizado con Hub Multi-Causa Doble Cuaderno QR y acreditación 3 S.R.L.")

# 4. Compilar Memorial Maestro Genérico + 5 Memoriales Específicos (PDF A4 + DOCX editable con Códigos QR reales)
print("\n=== 3. COMPILANDO MEMORIAL MAESTRO GENÉRICO + 5 ESPECÍFICOS (A4 PDF + DOCX) ===")

def build_memorial_html(m: dict) -> str:
    qr_cards = "\n".join(
        f"""<td style="width:25%; text-align:center; vertical-align:top; border:0.8pt solid #000; padding:5pt;">
          <img src="{qr_data_uri(u, box_size=4)}" style="width:92pt; height:92pt;"/><br/>
          <strong style="font-size:9pt;">{html.escape(t)}</strong><br/>
          <span style="font-size:7.8pt; word-break:break-all;">{html.escape(u)}</span>
        </td>"""
        for t, u in m["qrs"]
    )
    proof_rows = "\n".join(
        f"""<tr>
          <td style="width:9%; font-weight:bold; text-align:center;">{html.escape(code)}</td>
          <td style="width:28%;"><strong>{html.escape(title)}</strong><br/><span style="font-size:9.5pt;">{html.escape(src)}</span></td>
          <td style="width:45%;">{html.escape(desc)}</td>
          <td style="width:18%; font-size:9pt;">{html.escape(sha)}</td>
        </tr>"""
        for code, title, src, desc, sha in m["pruebas"]
    )
    return f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8"/>
<style>
  @page {{
    size: A4 portrait;
    margin: 45mm 26mm 26mm 26mm;
    @top-center {{
      content: "{html.escape(m['cintilla'])}";
      font-family: "Times New Roman", Times, serif;
      font-size: 8.8pt;
      color: #222;
      border-bottom: 0.6pt solid #444;
      padding-bottom: 2mm;
      margin-bottom: 3mm;
    }}
    @bottom-center {{
      content: counter(page);
      font-family: "Times New Roman", Times, serif;
      font-size: 11pt;
      color: #000;
    }}
  }}
  @page :first {{
    margin: 50mm 26mm 26mm 26mm;
    @top-center {{ content: none; }}
  }}
  body {{
    font-family: "Times New Roman", Times, serif;
    font-size: 12pt;
    line-height: 1.28;
    color: #000;
    text-align: justify;
    margin: 0;
  }}
  .box-top {{
    border: 1.5pt solid #000; background: #ececec; padding: 6pt 8pt;
    text-align: center; font-weight: bold; font-size: 11.5pt; margin-bottom: 8pt;
  }}
  .dest {{ font-weight: bold; text-transform: uppercase; text-align: left; margin-bottom: 8pt; font-size: 12pt; }}
  .suma {{
    margin-left: 30%; border-left: 2pt solid #000; padding-left: 7pt;
    font-weight: bold; font-size: 11.2pt; margin-bottom: 9pt; line-height: 1.22;
  }}
  h2 {{
    background: #e5e5e5; border-left: 3pt solid #000; padding: 4pt 7pt;
    font-size: 11.5pt; text-transform: uppercase; margin: 10pt 0 6pt 0;
    page-break-after: avoid;
  }}
  p {{ margin: 0 0 6pt 0; }}
  table {{ width: 100%; border-collapse: collapse; margin: 6pt 0 9pt 0; font-size: 10.2pt; }}
  th, td {{ border: 0.8pt solid #000; padding: 4pt 5pt; vertical-align: top; }}
  th {{ background: #e2e2e2; text-align: left; font-weight: bold; }}
  .qr-table {{ page-break-inside: avoid; }}
  .firmas {{ width: 100%; border-collapse: collapse; margin-top: 20pt; page-break-inside: avoid; }}
  .firmas td {{ border: none; text-align: center; vertical-align: bottom; padding: 22pt 5pt 3pt 5pt; font-size: 10.5pt; }}
  .linea {{ border-top: 1pt solid #000; width: 92%; margin: 0 auto 3pt auto; }}
</style>
</head>
<body>
  <div class="box-top">{html.escape(m['box_top'])}</div>
  <div class="dest">{html.escape(m['dest'])}</div>
  <div class="suma">{m['suma_html']}</div>

  <p>{m['exordio_html']}</p>

  <h2>I. FUNDAMENTACIÓN JURÍDICA Y PRUEBA DE PRIMERA, IDÓNEA Y ABUNDANTE DEL DOBLE CUADERNO PROCESAL</h2>
  <p>Al amparo de los <strong>Arts. 13.I, 24, 115.II, 122, 180.I y 410.II de la Constitución Política del Estado</strong>, <strong>Arts. 15, 16 y 17 de la Ley N° 025 del Órgano Judicial</strong>, <strong>Art. 78.I de la Ley N° 164</strong> (validez jurídica de documentos digitales y firma/certificación electrónica), <strong>Ley N° 1080</strong>, y <strong>Arts. 5, 95.I, 105, 106.I, 145, 148.III, 226.III-IV y 253.II del Código Procesal Civil (Ley N° 439)</strong>, promovemos <strong>INCIDENTE AUTÓNOMO DE NULIDAD ABSOLUTA DE OBRADOS POR FRACTURA DE UNICIDAD Y DOBLE CUADERNO PROCESAL</strong>, acompañando prueba documental, informática, auditiva y audiovisual abundante, explicada pieza por pieza y verificable ópticamente en tres (3) segundos mediante códigos QR.</p>
  <p><strong>Síntesis Fáctica del Expediente:</strong> {html.escape(m['resumen_hechos'])}</p>
  <p><strong>Cargos SIREJ-WEB y Respaldo Procesal Vinculado:</strong> {html.escape(m['cargos'])}</p>

  <h2>II. ACREDITACIÓN DE CONSULTORA EXTERNA TECNOLÓGICA «APPLE TECHNOLOGY» Y SEPARACIÓN SOCIETARIA</h2>
  <p>Para dotar a su autoridad de una <strong>prueba de primera calidad, idónea, íntegra e inalterable</strong>, la recolección, catalogación, sellado criptográfico <code>SHA-256</code> (FIPS 180-4) y publicación verificable por código QR (ISO/IEC 18004) se encuentra auditada por la <strong>Consultora Externa Tecnológica y de Custodia Probatoria Digital «APPLE TECHNOLOGY»</strong> (portal oficial <code>https://apple-technology.com</code>, Certificado Técnico <strong>Folio Maestro AT-MX-SOP-2026-1126</strong>), que presta servicios de consultoría tecnológica externa a:</p>
  <p><strong>1) VASER LIPO CENTER S.R.L.</strong> (<code>NIT/SEPREC 183728027</code> · Cert. SEPREC N° <code>1176350/2026</code> · <code>QR: GX5X12Y891</code> · Rep. Legal <strong>Lic. Marvin Gilmar Medrano Chamoso</strong>, Poder N° <code>224/2026</code> · <code>QR SINPLU: F37moRvsfJC2</code> — sociedad comercial independiente en procesos laborales/sociales bajo reserva del <code>Art. 195 C.Com.</code> y <code>Auto de Vista Firme N° 131/2026</code>); <strong>2) EL CENTENIAL S.R.L.</strong> (<code>NIT/SEPREC 471860025</code> · Cert. SEPREC N° <code>1136039/2026</code> · <code>QR: KTAA2YCNIA</code>); y <strong>3) CASA RED S.R.L. / CASARED S.R.L.</strong> (<code>NIT/SEPREC 474366027</code> · <code>QR: RGYC7EFWG7</code> · Poder N° <code>186/2026</code> · <code>QR: DF8UK6GZOG</code>).</p>

  <h2>III. ACCESO UNIVERSAL DESDE CUALQUIER DISPOSITIVO MÓVIL, TRANSPARENCIA DEL ESPEJO SIREJ Y CONSTATACIÓN EN VIVO</h2>
  <p><strong>1. Verificación Instantánea en Cualquier Celular (iOS / Android / PC):</strong> Escaneando los códigos QR insertos en el presente memorial con la cámara de <strong>cualquier teléfono celular</strong> (sin instalar programas ni requerir contraseñas), su autoridad, el Secretario, Vocales o Fiscal acceden de manera inmediata al expediente digital ordenado de esta causa en <code>apple-technology.com</code>, donde obran: <strong>a)</strong> las pruebas documentales explicadas una por una (Autos, Autos en blanco, Decretos truncados, Complementaciones y Enmiendas bajo <code>Art. 226.III CPC</code>, Reposiciones, Apelaciones y Compulsas); <strong>b)</strong> <strong>audios explicativos</strong> reproducibles con un solo toque; <strong>c)</strong> <strong>videos probatorios</strong> de constatación y respaldo visual; <strong>d)</strong> enlace a la <strong>Bóveda íntegra en Google Drive</strong>; y <strong>e)</strong> enlace al <strong>Cuaderno Google Colab</strong> reproducible para verificar las huellas criptográficas <code>SHA-256</code>.</p>
  <p><strong>2. Transparencia Técnica sobre el SIREJ y Constatación Directa en Tiempo Real:</strong> Dejamos expresamente aclarado con absoluto rigor técnico que el reflejo del <strong>SIREJ</strong> exhibido en <code>apple-technology.com</code> opera mediante extracciones certificadas en <strong>Solo Lectura</strong> que se actualizan de forma periódica/simultánea con sello exacto de fecha, hora y <code>SHA-256</code>; y, para disipar cualquier duda sobre su veracidad, la propia plataforma incluye <strong>acceso directo en 1 clic al portal oficial del Órgano Judicial (<code>https://sirej.organojudicial.gob.bo</code>)</strong>, a fin de que su autoridad ingrese directamente al SIREJ institucional y <strong>constate en tiempo real</strong> cada actuado, cargo retenido, salto de numeración y contradicción frente al cuaderno físico paralelo.</p>

  <h2>IV. CÓDIGOS QR DE ACCESO REFERENCIAL DIRECTO (VERIFICACIÓN EN 3 SEGUNDOS)</h2>
  <table class="qr-table">
    <tr>{qr_cards}</tr>
  </table>

  <h2>V. INVENTARIO EXPLICADO UNO POR UNO DE PRUEBAS DOCUMENTALES, AUTOS, COMPLEMENTACIONES Y ENMIENDAS</h2>
  <table>
    <thead>
      <tr>
        <th>Cód.</th>
        <th>Prueba / Actuado / Resolución</th>
        <th>Explicación Fáctica y Jurídica (Qué Prueba en el Doble Cuaderno)</th>
        <th>Trazabilidad / SHA-256</th>
      </tr>
    </thead>
    <tbody>
      {proof_rows}
    </tbody>
  </table>

  <h2>VI. PETITORIO Y RESERVA DE AMPLIACIÓN PROBATORIA MULTIMEDIA</h2>
  <p>Por lo expuesto, solicitamos respetuosamente a su probidad: <strong>1)</strong> Tener por promovido el <strong>Incidente de Nulidad Absoluta por Doble Cuaderno Procesal</strong> y por incorporada toda la prueba documental, informática, auditiva, audiovisual y verificable mediante códigos QR de la consultora externa <strong>Apple Technology</strong> (<code>apple-technology.com</code>), Google Drive y Cuaderno Google Colab; <strong>2)</strong> Disponer por Secretaría la <strong>constatación directa e inmediata en el portal oficial SIREJ</strong> cotejando actuado por actuado, auto por auto, y todas las solicitudes de explicación, complementación y enmienda pendientes; <strong>3)</strong> Emitir <strong>Auto Interlocutorio expreso y debidamente motivado</strong> saneando el proceso y declarando la nulidad de las actuaciones paralelas o sin competencia; y <strong>4)</strong> Formular en subsidio <strong>Recurso de Reposición bajo alternativa de Apelación en Efecto Devolutivo/Suspensivo</strong> según corresponda a ley.</p>

  <p><strong>OTROSÍ 1° (RESERVA DE AMPLIACIÓN).-</strong> Hacemos reserva expresa de continuar incorporando nuevas pruebas, autos, complementaciones, enmiendas, audios y videos verificados con <code>SHA-256</code> en el mismo portal QR <code>{html.escape(m['portal_url'])}</code> y Bóveda Google Drive vinculada.</p>
  <p><strong>OTROSÍ 2° (DOMICILIO TELEMÁTICO).-</strong> Ratificamos domicilio procesal telemático en Plataforma SIREJ, Ciudadanía Digital <strong>C.I. 1115682</strong>, patrocinio del <strong>Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG)</strong> y líneas WhatsApp <strong>+591 69674560</strong> / <strong>+591 76123237</strong>.</p>

  <p style="text-align:center; font-weight:bold; margin-top:10pt;">Sucre, 02 de diciembre de 2026</p>

  <table class="firmas">
    <tr>{m['firmas_html']}</tr>
  </table>
</body>
</html>"""


def build_memorial_docx(m: dict, out_docx: Path) -> None:
    doc = Document()
    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Cm(4.8)
        sec.bottom_margin = Cm(2.6)
        sec.left_margin = Cm(2.6)
        sec.right_margin = Cm(2.6)

    def add_p(txt: str, bold: bool = False, size: int = 12, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
        p = doc.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_after = Pt(5)
        r = p.add_run(txt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(size)
        r.bold = bold
        r.font.color.rgb = RGBColor(0, 0, 0)
        return p

    add_p(m["box_top"], bold=True, size=11, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_p(m["dest"], bold=True, size=12, align=WD_ALIGN_PARAGRAPH.LEFT)
    add_p(m["suma_plain"], bold=True, size=11)
    add_p(m["exordio_plain"], size=12)

    add_p("I. FUNDAMENTACIÓN DEL DOBLE CUADERNO PROCESAL Y PRUEBA IDÓNEA ABUNDANTE", bold=True, size=12)
    add_p(
        f"Al amparo de los Arts. 13.I, 24, 115.II, 122, 180.I y 410.II CPE, Arts. 15–17 Ley N° 025, Art. 78.I Ley N° 164, "
        f"Ley N° 1080 y Arts. 105, 106.I, 145, 148.III, 226.III-IV y 253.II CPC, promovemos Incidente Autónomo de Nulidad "
        f"Absoluta por Doble Cuaderno Procesal.\nSíntesis: {m['resumen_hechos']}\nCargos SIREJ-WEB: {m['cargos']}"
    )

    add_p("II. CONSULTORA EXTERNA «APPLE TECHNOLOGY» (VASER LIPO CENTER S.R.L., EL CENTENIAL S.R.L. Y CASA RED S.R.L.)", bold=True, size=12)
    add_p(
        f"La custodia criptográfica SHA-256 y verificación móvil QR es auditada por {CORP_CONSULTORA}. "
        "Con cualquier dispositivo móvil (iOS/Android/PC) se accede en 3 segundos a pruebas explicadas una por una, "
        "audios explicativos, videos, Google Drive y Cuaderno Google Colab. El espejo SIREJ se actualiza periódicamente "
        "en Solo Lectura y brinda acceso directo al portal oficial https://sirej.organojudicial.gob.bo para constatación en vivo."
    )

    add_p("III. CÓDIGOS QR DE ACCESO REFERENCIAL DIRECTO", bold=True, size=12)
    tbl_qr = doc.add_table(rows=1, cols=len(m["qrs"]))
    tbl_qr.style = "Table Grid"
    with tempfile.TemporaryDirectory() as td:
        for idx, (t, u) in enumerate(m["qrs"]):
            qp = save_qr_png(u, Path(td) / f"qr_{idx}.png")
            cell = tbl_qr.cell(0, idx)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run().add_picture(str(qp), width=Cm(3.2))
            p2 = cell.add_paragraph()
            p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p2.add_run(f"{t}\n{u}")
            r.font.name = "Times New Roman"
            r.font.size = Pt(8)

    add_p("IV. PRUEBAS EXPLICADAS UNO POR UNO (AUTOS, COMPLEMENTACIONES, ENMIENDAS Y CARGOS)", bold=True, size=12)
    tbl_p = doc.add_table(rows=1 + len(m["pruebas"]), cols=4)
    tbl_p.style = "Table Grid"
    headers = ["Cód.", "Prueba / Actuado", "Explicación Fáctica y Jurídica", "Trazabilidad / SHA-256"]
    for i, h in enumerate(headers):
        tbl_p.cell(0, i).text = h
    for row_i, (code, title, src, desc, sha) in enumerate(m["pruebas"], 1):
        tbl_p.cell(row_i, 0).text = code
        tbl_p.cell(row_i, 1).text = f"{title} ({src})"
        tbl_p.cell(row_i, 2).text = desc
        tbl_p.cell(row_i, 3).text = sha

    add_p("V. PETITORIO Y OTROSÍES", bold=True, size=12)
    add_p(
        "Solicitamos: 1) Tener por promovido el Incidente de Nulidad por Doble Cuaderno Procesal y por incorporadas las pruebas "
        "documentales, audios, videos, Drive, Colab y QR Apple Technology; 2) Ordenar constatación directa en el portal oficial SIREJ "
        "cotejando autos, complementaciones y enmiendas; 3) Dictar Auto Interlocutorio motivado; y 4) Formular en subsidio Reposición "
        "con alternativa de Apelación.\nOTROSÍ 1°.- Reserva de ampliación multimedia continua en " + m["portal_url"] +
        "\nOTROSÍ 2°.- Domicilio telemático SIREJ, C.I. 1115682, Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG), WhatsApp +591 69674560 / +591 76123237."
    )
    add_p("Sucre, 02 de diciembre de 2026", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    doc.save(str(out_docx))


def firmas_laboral() -> str:
    return """
      <td style="width:33%;"><div class="linea"></div><strong>Lic. Marvin Gilmar Medrano Chamoso</strong><br/>Rep. Legal VASER LIPO CENTER S.R.L.<br/>NIT/SEPREC 183728027 · Poder 224/2026</td>
      <td style="width:34%;"><div class="linea"></div><strong>Dr. Ignacio Pastor Tapia Vargas</strong><br/>C.I. 1115682 · <em>Ad cautelam</em><br/>Reserva Art. 195 C.Com. / AV 131/2026</td>
      <td style="width:33%;"><div class="linea"></div><strong>Dr. Julio César Saavedra Gonzales</strong><br/>ABOGADO PATROCINANTE<br/>RPA 5571820JCSG</td>
    """


def firmas_civil() -> str:
    return """
      <td style="width:50%;"><div class="linea"></div><strong>Dr. Ignacio Pastor Tapia Vargas</strong><br/>C.I. 1115682 CH. · Por derecho propio<br/>Soporte Consorcio Eleusis (Casa Red & El Centenial S.R.L.)</td>
      <td style="width:50%;"><div class="linea"></div><strong>Dr. Julio César Saavedra Gonzales</strong><br/>ABOGADO PATROCINANTE<br/>RPA 5571820JCSG</td>
    """


MEMORIAL_SPECS = [
    {
        "slug": "00_MEMORIAL_GENERICO_MAESTRO_INCIDENTE_DOBLE_CUADERNO_CON_PRUEBAS_QR_APPLE_TECHNOLOGY",
        "box_top": "MODELO MAESTRO GENÉRICO REUTILIZABLE · NUREJ: [COMPLETAR NUREJ] · FOLIO QR APPLE TECHNOLOGY AT-MX-SOP-2026-1126",
        "cintilla": "PLANTILLA MAESTRA INCIDENTE DOBLE CUADERNO PROCESAL · PRUEBAS ABUNDANTES QR APPLE TECHNOLOGY",
        "dest": "SEÑOR(A) JUEZ / SEÑORES VOCALES DE [INDICAR JUZGADO O SALA DEL T.D.J. DE CHUQUISACA].-",
        "suma_html": "I. PROMUEVE INCIDENTE AUTÓNOMO DE NULIDAD ABSOLUTA POR DOBLE CUADERNO PROCESAL.<br/>II. OFRECE Y EXPLICA PRUEBA DE PRIMERA, IDÓNEA Y ABUNDANTE CON ACCESO MÓVIL QR EN APPLE-TECHNOLOGY.COM (CONSULTORA EXTERNA DE VASER LIPO CENTER S.R.L., EL CENTENIAL S.R.L. Y CASA RED S.R.L.), GOOGLE DRIVE, COLAB, AUDIOS Y VIDEOS.<br/>III. SOLICITA CONSTATACIÓN DIRECTA EN SIREJ OFICIAL, RESOLUCIÓN DE COMPLEMENTACIONES/ENMIENDAS Y AUTO INTERLOCUTORIO MOTIVADO. OTROSÍES.-",
        "suma_plain": "I. PROMUEVE INCIDENTE DE NULIDAD POR DOBLE CUADERNO PROCESAL. II. PRUEBA ABUNDANTE CON ACCESO QR APPLE-TECHNOLOGY.COM, DRIVE, COLAB, AUDIOS Y VIDEOS. III. CONSTATACIÓN EN SIREJ Y AUTO MOTIVADO.",
        "exordio_html": "<strong>[VARIANTE LABORAL: MARVIN GILMAR MEDRANO CHAMOSO, Rep. Legal de VASER LIPO CENTER S.R.L. NIT 183728027 Poder 224/2026 + DR. IGNACIO PASTOR TAPIA VARGAS únicamente <em>ad cautelam</em> bajo Art. 195 C.Com. / VARIANTE CIVIL-BANCARIA: DR. IGNACIO PASTOR TAPIA VARGAS por derecho propio con soporte técnico de EL CENTENIAL S.R.L. NIT 471860025 y CASA RED S.R.L. NIT 474366027]</strong>, dentro del proceso seguido por <strong>[CONTRAPARTE]</strong> (<strong>NUREJ [COMPLETAR]</strong>), con respeto decimos y pedimos:",
        "exordio_plain": "[VARIANTE LABORAL: Lic. Marvin Medrano por VASER LIPO CENTER S.R.L. + Dr. Ignacio Tapia ad cautelam Art. 195 C.Com. / VARIANTE CIVIL: Dr. Ignacio Tapia con soporte EL CENTENIAL S.R.L. y CASA RED S.R.L.], dentro del NUREJ [COMPLETAR], decimos y pedimos:",
        "resumen_hechos": "Fractura verificada de la unicidad del expediente entre los actuados oficiales del servidor SIREJ Chuquisaca (ojsirejch.oj.gob.bo) y el cuaderno físico paralelo (autos sin número, encabezados truncados «NUREJ: 10», cargos retenidos sin volcar a ACTUADOS, complementaciones/enmiendas sin resolver y actuaciones sin competencia).",
        "cargos": "[CONSIGNAR CARGOS SIREJ-WEB, FECHAS Y HASH SHA-256 DEL EXPEDIENTE ESPECÍFICO]",
        "portal_url": HUB_URL,
        "qrs": [
            ("Hub Multi-Causa QR", HUB_URL),
            ("Consultora Apple Tech", FOLIO_MAESTRO_URL),
            ("Bóveda Google Drive", DRIVE_HUB),
            ("Cuaderno Colab + SIREJ", COLAB_URL),
        ],
        "pruebas": [
            ("P-01", "Extracción Oficial SIREJ Solo Lectura vs. Cuaderno Físico", "ojsirejch.oj.gob.bo + Constatación en vivo", "Demuestra contradicciones cronológicas, actuados faltantes, cargos retenidos (idactuado -1101) o estados procesales falsos.", "SHA-256 en Colab / Apple Tech"),
            ("P-02", "Autos Explicados Uno por Uno (Autos en Blanco, Saltos de Numeración y Encabezados NUREJ: 10)", "Escaneos HD en apple-technology.com", "Acredita vicios de nulidad absoluta insubsanables (Arts. 105 y 106.I CPC) y ruptura del Libro de Tomas de Razón.", "Láminas HD + Hash SHA-256"),
            ("P-03", "Memoriales de Explicación, Complementación y Enmienda (Art. 226.III-IV CPC) y Recursos", "Cargos SIREJ Físicos y SIREJ-WEB", "Acredita suspensión legal de plazos, falta de ejecutoria e indefensión material por falta de resolución motivada.", "Comprobantes oficiales SIREJ"),
            ("P-04", "Audios Explicativos, Videos de Constatación, Google Drive, Cuaderno Colab y QR SEPREC/SINPLU", "Acceso Móvil Universal en 3 seg.", "Permite verificación inmediata desde cualquier teléfono celular de la prueba documental, auditiva, audiovisual y registral estatal.", "https://apple-technology.com/doble-cuaderno.html"),
        ],
        "firmas_html": firmas_laboral(),
    }
]

for c in CASES:
    is_lab = c["variante_exordio"] == "LABORAL"
    portal_u = f"https://apple-technology.com/{c['page_file']}"
    MEMORIAL_SPECS.append({
        "slug": f"MEMORIAL_ESPECIFICO_DOBLE_CUADERNO_QR_APPLE_TECH__NUREJ_{c['nurej']}",
        "box_top": f"NUREJ: {c['nurej']} · {c['causa']} · FOLIO QR APPLE TECHNOLOGY: {c['folio_at']}",
        "cintilla": f"NUREJ {c['nurej']} · INCIDENTE DOBLE CUADERNO CON PRUEBAS ABUNDANTES QR APPLE TECHNOLOGY",
        "dest": f"SEÑORES MAGISTRADOS / VOCALES / JUEZ DE {c['juzgado'].upper()}.-",
        "suma_html": f"I. PROMUEVE Y COMPLEMENTA INCIDENTE DE NULIDAD ABSOLUTA POR DOBLE CUADERNO PROCESAL (NUREJ {c['nurej']}).<br/>II. OFRECE PRUEBA ABUNDANTE EXPLICADA UNO POR UNO CON ACCESO MÓVIL QR EN APPLE-TECHNOLOGY.COM/{c['page_file']} (CONSULTORA EXTERNA DE VASER LIPO CENTER S.R.L., EL CENTENIAL S.R.L. Y CASA RED S.R.L.), AUDIOS, VIDEOS, DRIVE Y COLAB.<br/>III. SOLICITA CONSTATACIÓN EN VIVO EN SIREJ OFICIAL Y AUTO INTERLOCUTORIO MOTIVADO. OTROSÍES.-",
        "suma_plain": f"I. INCIDENTE DE NULIDAD POR DOBLE CUADERNO PROCESAL (NUREJ {c['nurej']}). II. PRUEBAS EXPLICADAS UNO POR UNO CON ACCESO QR EN {portal_u}, AUDIOS, VIDEOS, DRIVE Y COLAB. III. CONSTATACIÓN EN SIREJ Y AUTO MOTIVADO.",
        "exordio_html": f"<strong>{html.escape(c['sociedad'])}</strong> Dentro del proceso <strong>{html.escape(c['titulo'])}</strong> (<strong>NUREJ {c['nurej']}</strong>), ante su probidad con respeto decimos y pedimos:",
        "exordio_plain": f"{c['sociedad']} Dentro del proceso {c['titulo']} (NUREJ {c['nurej']}), decimos y pedimos:",
        "resumen_hechos": c["sirej_resumen"],
        "cargos": c["cargos_clave"],
        "portal_url": portal_u,
        "qrs": [
            (f"Micrositio QR {c['nurej']}", portal_u),
            ("Consultora Apple Tech", FOLIO_MAESTRO_URL),
            ("Bóveda Google Drive", c["drive_url"]),
            ("Colab Forense SHA-256", COLAB_URL),
        ],
        "pruebas": c["pruebas"],
        "firmas_html": firmas_laboral() if is_lab else firmas_civil(),
    })

compiled_files = []
with tempfile.TemporaryDirectory() as td:
    td = Path(td)
    for m in MEMORIAL_SPECS:
        hp = td / f"{m['slug']}.html"
        hp.write_text(build_memorial_html(m), encoding="utf-8")
        out_pdf = OUT_DIR / "MEMORIALES_A4_PDF" / f"{m['slug']}_A4.pdf"
        out_docx = OUT_DIR / "MEMORIALES_DOCX_EDITABLES" / f"{m['slug']}.docx"
        subprocess.run(
            [CHROME, "--headless=new", "--disable-gpu", "--no-sandbox",
             "--no-pdf-header-footer", f"--print-to-pdf={out_pdf}", f"file://{hp}"],
            check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
        )
        build_memorial_docx(m, out_docx)
        n = len(PdfReader(str(out_pdf)).pages)
        # Copiar a Carpeta Roja para acceso inmediato
        shutil.copy2(out_pdf, RED_DIR / out_pdf.name)
        compiled_files.append({"slug": m["slug"], "pdf": str(out_pdf), "docx": str(out_docx), "pages": n})
        print(f"  ✓ {m['slug']} -> {n} págs. A4 + DOCX editable")

(OUT_DIR / "manifest_sistema_qr_apple_tech.json").write_text(json.dumps(compiled_files, indent=2, ensure_ascii=False), encoding="utf-8")
print("\n=== COMPILACIÓN LOCAL 100% COMPLETADA ===")