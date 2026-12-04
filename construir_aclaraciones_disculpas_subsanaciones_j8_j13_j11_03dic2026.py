#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
construir_aclaraciones_disculpas_subsanaciones_j8_j13_j11_03dic2026.py

Compila los CINCO (5) MEMORIALES A4 B/N (firmados < 2 MB para SIREJ-WEB + limpios en Carpeta Roja + DOCX + MD):
  01. JUZGADO 8° CIVIL (NUREJ 10171640 — Rojas c/ Tapia): Aclaración definitiva de NUREJ único,
      disculpas respetuosas por doble envío (ventanilla 18597343 + SIREJ-WEB 18631820/18631822),
      unificación en un solo escrito, corrección PDF erróneo ID 18610729, Plus Petitio 1/3 y sucesión fs. 139.
  02. JUZGADO 8° CIVIL (NUREJ 1070782 — Conde c/ Pacheco): Aclaración definitiva de NUREJ único,
      disculpas respetuosas por doble envío (ventanilla 18597322/18601643 + SIREJ-WEB 18631821/18631823),
      subsanación expresa al Decreto 27/11/2026 (ID 18616349) con compromiso de recojo inmediato de oficios
      SERECÍ/SEGIP de Secretaría para impulsar traslados de fs. 647-653 y fs. 680-684.
  03. JUZGADO 13° CIVIL (NUREJ 10171639 — Rojas La Florida — URGENTE DENTRO DE 24H DEL AUTO 30/11/2026
      NOTIFICADO 02/12/2026 10:19:11): Explicación, Complementación y Enmienda en 24h (Art. 226.III-IV CPC),
      subsanación Art. 69.I CPC del recurso fs. 852-854, Reposición con Alternativa de Apelación y Oposición
      Urgente de Inmovilización Cautelar contra el Auto de Restitución de Bs. 90.454,00 (CDJ 0113670 y 0113669)
      a Miriam Holga Cabrera Verduguez (sin sucesión procesal Art. 31 CPC y con traslado de apelación vigente
      en el Punto III del mismo 30/11/2026) + disculpas por doble envío y alta RPA 5571820JCSG.
  04. JUZGADO 11° CIVIL (NUREJ 10137921 — Banco BISA S.A.): Respuesta a notificación 02/12/2026 13:01:37
      (devolución 01/12/2026 11:30:33 sin PDF visible en SIREJ), subsanación de alta del casillero electrónico
      RPA 5571820JCSG, disculpas por envíos paralelos ventanilla/Módulo ARCHIVO (Cargo 18638400), ratificación
      unificada para audiencia conjunta 12/02/2027 (10:30) y suspensión por acumulación Art. 346.IV CPC al J14°.
  05. JUZGADO 11° CIVIL / CONCILIADOR 4 (NUREJ 10208118 — Desalojo Casa Pokonas c/ Santiestévez): Toma de
      razón de Decreto 27/11/2026 (ID 18615621) y remisión/programación de audiencia en Conciliador Civil N° 4
      (02/12/2026 13:25:41), ratificación de domicilio telemático para citación inmediata, subsanación de
      etiquetas DEMANDANTE/DEMANDADO en SIREJ y disculpas por doble ingreso.
"""

from __future__ import annotations

import hashlib
import io
import json
import re
import sys
from pathlib import Path

from pypdf import PdfReader
from reportlab.lib import colors
from reportlab.lib.units import cm
from reportlab.platypus import HRFlowable, Paragraph, Spacer

BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
sys.path.insert(0, str(BASE))

from construir_incidente_saneamiento_personeria_bga_bisa_03dic2026 import (  # noqa: E402
    SIG_ABOG_SRC,
    SIG_TAPIA_SRC,
    bloque_firmas_civil,
    build_pdf_bytes,
    export_docx_a4,
    prepare_png_gray_jpg,
    st_b,
    st_dest,
    st_h,
    st_meta,
    st_nurej_box,
    st_q,
    st_sub,
    st_suma,
    strip_tags,
)

ROJA_DIR = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
OUT_ROOT = BASE / "22_ACLARACIONES_DISCULPAS_Y_SUBSANACIONES_J8_J13_J11_03DIC2026"
OUT_FIRMADOS = OUT_ROOT / "01_PDF_A4_FIRMADOS_SIREJ_MENOR_2MB"
OUT_AUTOGRAFOS = OUT_ROOT / "02_PDF_A4_LIMPIOS_CARPETA_ROJA"
OUT_DOCX = OUT_ROOT / "03_WORD_DOCX_EDITABLES"
OUT_TEXTOS = OUT_ROOT / "04_TEXTOS_COMPLETOS_MD"

PIEZAS = [
    {
        "orden": 1,
        "slug": "JUZGADO_8_CIVIL_10171640_ROJAS",
        "prefijo_roja": "ENVIAR_AL_JUZGADO_8_CIVIL_SUCRE",
        "prefijo_firmado": "01_J8_10171640_ROJAS_ACLARACION_DISCULPAS_SUBSANACION",
        "nurej": "10171640",
        "idunidad": "18266008",
        "caja_nurej": (
            "NUREJ ÚNICO Y EXCLUSIVO: 10171640 &nbsp;|&nbsp; COACTIVO CIVIL (4° CUERPO) &nbsp;|&nbsp; CASA POKONAS<br/>"
            "JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL (SUCRE - CHUQUISACA)"
        ),
        "cintilla": "NUREJ: 10171640 | JUZGADO 8° CIVIL SUCRE | ACLARACIÓN DEFINITIVA, DISCULPAS POR DOBLE ENVÍO Y SUBSANACIÓN",
        "destinatario": "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
        "suma": (
            "<b>SUMA:</b> "
            "<b>1.</b> PRESENTA EXPRESAS Y RESPETUOSAS DISCULPAS PROCESALES POR EL ENVÍO DOBLE DE MEMORIALES EN VENTANILLA "
            "FÍSICA Y PLATAFORMA SIREJ-WEB (ART. 3 CPC), EXPLICANDO BUENA FE Y UNIFICANDO PETICIONES PARA EVITAR RECARGA "
            "DEL DESPACHO; "
            "<b>2.</b> ACLARA Y SUBSANA EN FORMA DEFINITIVA EL NUREJ ÚNICO (<b>10171640</b>) RESPECTO AL PROVEÍDO DE 26/11/2026 "
            "(FS. 780 VTA. / PDF ERRÓNEO ID 18610729), PRECISANDO QUE EL NUREJ 1070782 SE INVOCA SOLO COMO PRUEBA TRASLADADA "
            "(ART. 150 CPC); "
            "<b>3.</b> SOLICITA CORRECCIÓN DEL ERROR DE CARGA DEL PDF ID 18610729, RESOLUCIÓN DEL INCIDENTE DE <i>PLUS PETITIO</i> "
            "(AI N° 1069/2026 — 1/3 PRO-INDIVISO), CONTROL DE SUCESIÓN PROCESAL (FS. 139, ART. 31 CPC) Y REMISIÓN DE MULTA "
            "(AI N° 1086); "
            "<b>4.</b> RATIFICA DOMICILIO TELEMÁTICO Y EXIGE AUTO INTERLOCUTORIO MOTIVADO."
        ),
        "exordio": (
            "<b>IGNACIO PASTOR TAPIA VARGAS</b>, mayor de edad, hábil por derecho, con C.I. N° 1115682 Ch., de generales ya "
            "conocidas dentro del proceso monitorio coactivo civil seguido a instancia de <b>Franklin Pascual Rojas Castellón "
            "(†) y Miriam Holga Cabrera Verduguez</b> bajo el <b>NUREJ ÚNICO 10171640</b>, con la mayor consideración, respeto "
            "y deferencia judicial digo, presento disculpas formales, aclaro y subsano:"
        ),
        "secciones": [
            (
                "I. EXPRESAS Y RESPETUOSAS DISCULPAS PROCESALES POR EL ENVÍO DOBLE EN VENTANILLA Y EN SIREJ-WEB (ART. 3 CPC) Y UNIFICACIÓN EN UN SOLO ESCRITO",
                [
                    "Ante todo, en estricto acatamiento del deber de buena fe, lealtad procesal y respeto a la investidura judicial "
                    "previsto en el <b>Art. 3 del Código Procesal Civil (Ley N° 439)</b>, presento a su probidad y al personal de "
                    "Secretaría mis más <b>sinceras y respetuosas disculpas</b> por haberse producido un <b>envío doble de memoriales</b> "
                    "tanto por ventanilla física de Plataforma (<b>Cargo N° 18597343 de 24/11/2026</b>) como por la plataforma "
                    "electrónica <b>SIREJ-WEB</b> (<b>Cargos N° 18631820 de 02/12/2026 a hrs. 04:23:00 y N° 18631822 de 02/12/2026 a "
                    "hrs. 06:41:22</b>).",
                    "Dejo constancia con absoluta transparencia de que dicha duplicación <b>jamás obedeció a mala fe, temeridad ni "
                    "ánimo dilatorio</b>, sino exclusivamente al temor fundado de que vencieran plazos procesales perentorios ante la "
                    "falta de confirmación inmediata en la pestaña de actuados del SIREJ y a ajustes técnicos de sincronización del "
                    "casillero electrónico de mi abogado patrocinante (<b>RPA N° 5571820JCSG</b>). En prueba de lealtad y para "
                    "<b>aliviar la carga procesal del Juzgado</b>, <b>UNIFICO Y SUBSUMO</b> en el presente memorial las peticiones "
                    "formuladas en los escritos precedentes, solicitando respetuosamente que su autoridad se sirva proveerlas de "
                    "manera concentrada y dejar sin efecto cualquier apercibimiento o multa derivada de una aparente reiteración "
                    "(incluida la multa de Bs. 300.- del AI N° 1086).",
                ],
            ),
            (
                "II. ACLARACIÓN DEFINITIVA DEL NUREJ ÚNICO (10171640) Y SUBSANACIÓN RESPECTO AL PROVEÍDO DE 26/11/2026 (ID 18610729)",
                [
                    "En cumplimiento puntual de la aclaración requerida, dejo expresamente establecido y subsanado que el <b>ÚNICO "
                    "NÚMERO DE EXPEDIENTE de la presente causa es el NUREJ 10171640</b> (<i>Rojas c/ Tapia</i>), sin que exista otro "
                    "número de NUREJ principal ni confusión alguna de expedientes. Toda mención al <b>NUREJ 1070782</b> (<i>Conde c/ "
                    "Pacheco</i>, radicado también ante este mismo Juzgado 8° Civil) responde única y exclusivamente al ejercicio del "
                    "derecho de <b>prueba trasladada (Art. 150 del CPC)</b>, por cuanto ambos procesos recaen sobre el <b>mismo bien "
                    "inmueble</b> (Vivienda N° 14 Tipo B, Casa Pokonas, <b>Matrícula DD.RR. N° 1.01.1.99.0003004</b>) y sobre el "
                    "<b>mismo propietario registral consolidado (Asiento A-10)</b>.",
                    "Asimismo, con el mayor respeto pongo en su conocimiento que en el sistema SIREJ, bajo el actuado <b>DECRETO (-) "
                    "de 26/11/2026 a hrs. 16:08:15 (ID 18610729)</b> del presente NUREJ 10171640, fue cargado por error informático "
                    "el archivo PDF correspondiente al decreto de 24/11/2026 dictado dentro del NUREJ 1070782, por lo que pido "
                    "respetuosamente ordenar por Secretaría la sustitución del PDF correcto de fs. 780 vta. para preservar la pureza "
                    "del expediente digital.",
                ],
            ),
            (
                "III. RATIFICACIÓN UNIFICADA DE PUNTOS PENDIENTES DE RESOLUCIÓN (PLUS PETITIO 1/3, AI 1069/2026 Y SUCESIÓN FS. 139)",
                [
                    "Con absoluta serenidad procesal y remitiéndome íntegramente a la documental ya arrimada bajo los Cargos "
                    "18631820 y 18631822 (Folio Real DD.RR. de 14/01/2026, Pericia CASARED S.R.L. por USD 405.000,00 / Avalúo "
                    "USD 373.864,80 y Certificado Oficial de Defunción a fs. 139), ratifico en forma concentrada: "
                    "<b>(1)</b> la resolución motivada del Incidente de <b><i>Plus Petitio</i></b> y exceso de gravamen, atendiendo a "
                    "que el <b>Auto Interlocutorio N° 1069/2026 de 26/10/2026</b> (fs. 669–670 del NUREJ 1070782) ya estableció que "
                    "al constituirse la hipoteca (05/05/2023) mi titularidad en el Asiento A-5 se limitaba estrictamente a <b>1/3 "
                    "(33,33%) en pro-indiviso</b> (Arts. 1363.I, 1369, 1372.I y 1374 CC); y <b>(2)</b> el cumplimiento del control "
                    "de <b>sucesión procesal (Art. 31.I.1 CPC)</b> ante el fallecimiento acreditado del coactivante Franklin Pascual "
                    "Rojas Castellón (fs. 139).",
                ],
            ),
        ],
        "petitorio": [
            "<b>PRIMERO (ACEPTACIÓN DE DISCULPAS Y UNIFICACIÓN DE ESCRITOS):</b> Tener por presentadas mis expresas y "
            "respetuosas disculpas por el doble envío involuntario en ventanilla (Cargo 18597343) y SIREJ-WEB (Cargos "
            "18631820 y 18631822), teniéndose por <b>unificados y subsumidos</b> en este único memorial a fin de evitar carga "
            "innecesaria al despacho y dejándose sin efecto las conminatorias y multa (Bs. 300.-, AI N° 1086) en mérito a la "
            "buena fe demostrada (Art. 3 CPC).",
            "<b>SEGUNDO (ACLARACIÓN DEFINITIVA DE NUREJ ÚNICO Y CORRECCIÓN SIREJ):</b> Tener por definitiva y formalmente "
            "aclarado que todas las peticiones de esta causa corresponden exclusivamente al <b>NUREJ 10171640</b> (citándose el "
            "1070782 solo como prueba trasladada Art. 150 CPC), y ordenar por Secretaría la corrección del PDF cargado bajo "
            "<b>ID 18610729 (26/11/2026)</b>.",
            "<b>TERCERO (RESOLUCIÓN CONCENTRADA DE PLUS PETITIO Y CONTROL DE SUCESIÓN PROCESAL):</b> Dictar <b>Auto "
            "Interlocutorio motivado</b> (Arts. 210–211 CPC) sobre el Incidente de <i>Plus Petitio</i> (límite hipotecario de "
            "1/3, Asiento A-5 y AI N° 1069/2026) y el cumplimiento del Art. 31.I.1 CPC respecto al fallecimiento acreditado "
            "a fs. 139.",
            "<b>CUARTO (DOMICILIO TELEMÁTICO Y RESERVA):</b> Disponer la notificación telemática simultánea en el Casillero "
            "SIREJ <b>RPA N° 5571820JCSG</b>, Ciudadanía Digital <b>C.I. 1115682</b> y WhatsApp <b>+591 69674560</b>, con "
            "reserva recursiva de ley.",
        ],
    },
    {
        "orden": 2,
        "slug": "JUZGADO_8_CIVIL_1070782_CONDE",
        "prefijo_roja": "ENVIAR_AL_JUZGADO_8_CIVIL_SUCRE",
        "prefijo_firmado": "02_J8_1070782_CONDE_ACLARACION_DISCULPAS_SUBSANACION",
        "nurej": "1070782",
        "idunidad": "18266008",
        "caja_nurej": (
            "NUREJ ÚNICO Y EXCLUSIVO: 1070782 &nbsp;|&nbsp; PROCESO EJECUTIVO (4° CUERPO) &nbsp;|&nbsp; CONDE c/ PACHECO<br/>"
            "JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL (SUCRE - CHUQUISACA)"
        ),
        "cintilla": "NUREJ: 1070782 | JUZGADO 8° CIVIL SUCRE | ACLARACIÓN DEFINITIVA, DISCULPAS POR DOBLE ENVÍO Y SUBSANACIÓN OFICIOS",
        "destinatario": "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 8 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
        "suma": (
            "<b>SUMA:</b> "
            "<b>1.</b> PRESENTA EXPRESAS Y RESPETUOSAS DISCULPAS PROCESALES POR EL ENVÍO DOBLE DE MEMORIALES EN VENTANILLA "
            "FÍSICA Y PLATAFORMA SIREJ-WEB (ART. 3 CPC), UNIFICANDO PETICIONES PARA ALIVIAR LA CARGA DEL DESPACHO; "
            "<b>2.</b> ACLARA Y SUBSANA EN FORMA DEFINITIVA EL NUREJ ÚNICO (<b>1070782</b>) RESPECTO AL PROVEÍDO DE 24/11/2026, "
            "PRECISANDO QUE EL NUREJ 10171640 SE INVOCA ÚNICAMENTE COMO PRUEBA TRASLADADA (ART. 150 CPC); "
            "<b>3.</b> SUBSANA Y RESPONDE AL DECRETO DE 27/11/2026 (ID 18616349, NOTIFICADO 30/11/2026), ASUMIENDO EL RECOJO "
            "INMEDIATO EN SECRETARÍA DE LOS OFICIOS A <b>SERECÍ Y SEGIP</b> PARA IMPULSAR LOS TRASLADOS DE FS. 647–653 Y "
            "FS. 680–684, Y SOLICITANDO DEJAR SIN EFECTO CONMINATORIA/MULTA (AI N° 1089); "
            "<b>4.</b> RATIFICA DOMICILIO TELEMÁTICO."
        ),
        "exordio": (
            "<b>IGNACIO PASTOR TAPIA VARGAS</b>, mayor de edad, hábil por derecho, con C.I. N° 1115682 Ch., adjudicatario "
            "judicial del Asiento A-5 y propietario registral consolidado del 100% (Asiento A-10) de la Matrícula DD.RR. "
            "N° 1.01.1.99.0003004, dentro del proceso ejecutivo seguido por <b>Juan Félix Conde Angulo (†) c/ Walter Julio "
            "Pacheco Zárate y Mary Deissy Orosco Venegas</b> bajo el <b>NUREJ ÚNICO 1070782</b>, ante su probidad con el mayor "
            "respeto expongo disculpas formales, aclaro y subsano:"
        ),
        "secciones": [
            (
                "I. EXPRESAS Y RESPETUOSAS DISCULPAS PROCESALES POR EL ENVÍO DOBLE EN VENTANILLA Y EN SIREJ-WEB (ART. 3 CPC) Y UNIFICACIÓN DE ESCRITOS",
                [
                    "Con la más alta consideración hacia su autoridad y hacia el personal de Secretaría (<b>Art. 3 del Código "
                    "Procesal Civil</b>), presento mis <b>expresas y respetuosas disculpas</b> por haberse generado presentaciones "
                    "duplicadas tanto por ventanilla física (<b>Cargos N° 18597322 de 24/11/2026 y N° 18601643 de 25/11/2026</b>) "
                    "como por la plataforma virtual <b>SIREJ-WEB</b> (<b>Cargos N° 18631821 de 02/12/2026 a hrs. 04:23:04 y "
                    "N° 18631823 de 02/12/2026 a hrs. 06:41:26</b>).",
                    "Manifiesto bajo estricta buena fe que dicha duplicidad respondió únicamente al afán preventivo de no dejar "
                    "vencer términos breves mientras se verificaba la operatividad del casillero virtual <b>RPA 5571820JCSG</b>, "
                    "sin ninguna intención obstruccionista ni de recargar las tareas del Juzgado. Para facilitar la economía procesal, "
                    "<b>UNIFICO Y SUBSUMO</b> en el presente escrito todos los memoriales anteriores, solicitando tenerlos por "
                    "aclarados en este solo acto y dejar sin efecto las conminatorias y la sanción pecuniaria (Bs. 400.-, AI N° 1089).",
                ],
            ),
            (
                "II. ACLARACIÓN DEFINITIVA DEL NUREJ ÚNICO (1070782) RESPECTO AL PROVEÍDO DE 24/11/2026",
                [
                    "En puntual cumplimiento del proveído de <b>24 de noviembre de 2026</b>, aclaro y ratifico de modo definitivo "
                    "que el <b>ÚNICO NÚMERO DE EXPEDIENTE de este proceso es el NUREJ 1070782</b> (<i>Conde c/ Pacheco</i>), no "
                    "existiendo ningún otro NUREJ principal asignado a esta causa. Toda cita al <b>NUREJ 10171640</b> (<i>Rojas c/ "
                    "Tapia</i>) se efectúa exclusivamente en calidad de <b>prueba trasladada (Art. 150 CPC)</b> por tratarse del "
                    "mismo inmueble de Casa Pokonas (<b>Matrícula DD.RR. N° 1.01.1.99.0003004</b>), donde la evolución registral "
                    "del Asiento A-5 (1/3) al Asiento A-10 (100%) y el <b>Auto Interlocutorio N° 1069/2026</b> resultan hechos "
                    "objetivos de relevancia común.",
                ],
            ),
            (
                "III. RESPUESTA Y SUBSANACIÓN EXPRESA AL DECRETO DE 27/11/2026 (ID 18616349, NOTIFICADO 30/11/2026) — RECOJO INMEDIATO DE OFICIOS SERECÍ Y SEGIP",
                [
                    "Respecto al proveído de <b>27 de noviembre de 2026 (ID 18616349, notificado el 30/11/2026 a hrs. 14:00:33)</b> "
                    "que deja constancia de que: <b>(a)</b> el recurso de reposición de <b>fs. 647–653</b> y el recurso de "
                    "impugnación de <b>fs. 680–684</b> (contra la resolución de fs. 671–673) se encuentran con traslado supeditado "
                    "a la representación de fallecimiento de <b>fs. 656</b> y a las direcciones que certifiquen <b>SERECÍ y SEGIP</b>; "
                    "y <b>(b)</b> que los oficios dispuestos para dichas entidades no habían sido recogidos aún de Secretaría:",
                    "<b>SUBSANO DE INMEDIATO</b> dicha observación, asumiendo el compromiso formal de <b>apersonarme por Secretaría "
                    "del Juzgado en las próximas 24 horas hábiles (personalmente o mediante mi abogado patrocinante) para recabar "
                    "los oficios dirigidos al SERECÍ y al SEGIP</b>, diligenciarlos con carácter urgente y adjuntar las "
                    "certificaciones resultantes para viabilizar sin demora la notificación de los traslados de <b>fs. 647–653</b> "
                    "y <b>fs. 680–684</b>, solicitando su pronta refrendación y entrega.",
                ],
            ),
        ],
        "petitorio": [
            "<b>PRIMERO (DISCULPAS Y UNIFICACIÓN):</b> Aceptar mis respetuosas disculpas por el doble ingreso involuntario en "
            "ventanilla (Cargos 18597322 y 18601643) y SIREJ-WEB (Cargos 18631821 y 18631823), teniéndolos por unificados en "
            "este memorial y dejando sin efecto cualquier conminatoria de multa (incluida la del AI N° 1089) por acreditarse "
            "buena fe y lealtad procesal (Art. 3 CPC).",
            "<b>SEGUNDO (ACLARACIÓN DEFINITIVA DE NUREJ ÚNICO):</b> Tener por formal y definitivamente aclarado que el único "
            "expediente al que se dirigen estas peticiones es el <b>NUREJ 1070782</b> (siendo el NUREJ 10171640 únicamente "
            "prueba trasladada Art. 150 CPC).",
            "<b>TERCERO (SUBSANACIÓN Y ENTREGA DE OFICIOS SERECÍ/SEGIP):</b> Tener por subsanado el proveído de <b>27/11/2026 "
            "(ID 18616349)</b> y ordenar por Secretaría la inmediata refrendación y entrega de los oficios dirigidos a "
            "<b>SERECÍ y SEGIP</b> a efectos de su diligenciamiento urgente y prosecución de los traslados de <b>fs. 647–653</b> "
            "y <b>fs. 680–684</b>.",
            "<b>CUARTO (DOMICILIO TELEMÁTICO):</b> Ratificar notificaciones simultáneas en Casillero SIREJ <b>RPA "
            "5571820JCSG</b>, Ciudadanía Digital <b>C.I. 1115682</b> y WhatsApp <b>+591 69674560</b>.",
        ],
    },
    {
        "orden": 3,
        "slug": "JUZGADO_13_CIVIL_10171639_LA_FLORIDA",
        "prefijo_roja": "ENVIAR_AL_JUZGADO_13_CIVIL_SUCRE",
        "prefijo_firmado": "03_J13_10171639_ROJAS_LA_FLORIDA_RESPUESTA_24H_SUBSANACION_OPOSICION_BS90454",
        "nurej": "10171639",
        "idunidad": "18266013",
        "caja_nurej": (
            "NUREJ: 10171639 &nbsp;|&nbsp; PROCESO COACTIVO CIVIL &nbsp;|&nbsp; LOTE LA FLORIDA (URGENTE 24 HORAS)<br/>"
            "JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 13 DE LA CAPITAL (SUCRE - CHUQUISACA)"
        ),
        "cintilla": "NUREJ: 10171639 | JUZGADO 13° CIVIL SUCRE | EXPLICACIÓN 24H, SUBSANACIÓN ART. 69.I Y OPOSICIÓN ENTREGA BS. 90.454",
        "destinatario": "SEÑOR JUEZ PÚBLICO CIVIL Y COMERCIAL N° 13 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
        "suma": (
            "<b>SUMA:</b> "
            "<b>1.</b> DENTRO DE LAS 24 HORAS (NOTIFICACIÓN 02/12/2026 HRS. 10:19:11), FORMULA EXPLICACIÓN, COMPLEMENTACIÓN "
            "Y ENMIENDA CON EFECTO SUSPENSIVO (ART. 226.III–IV CPC) RESPECTO AL AUTO DE 30/11/2026 (ID 18624278, SIN NÚMERO "
            "EN TOMA DE RAZÓN) POR CONTRADICCIÓN INSALVABLE ENTRE SU PUNTO III (TRASLADO DE APELACIÓN) Y LA PÁG. 2 "
            "(RESTITUCIÓN DE BS. 90.454,00); "
            "<b>2.</b> SUBSANA EXPRESAMENTE BAJO ART. 69.I CPC EL RECURSO DE FS. 852–854 Y PIDE INTEGRACIÓN DE FOJAS "
            "RECORTADAS (FS. 451–841) AL TESTIMONIO DE ALZADA; "
            "<b>3.</b> INTERPONE RECURSO DE REPOSICIÓN BAJO ALTERNATIVA DE APELACIÓN (ARTS. 253, 254.V, 259, 260 Y 322 CPC) "
            "Y OPOSICIÓN URGENTE DE INMOVILIZACIÓN CAUTELAR DE LOS <b>CDJ N° 0113670 (BS. 77.363,20) Y N° 0113669 "
            "(BS. 13.090,80)</b> POR FALTA DE SUCESIÓN PROCESAL DE FRANKLIN ROJAS († 30/10/2025, ART. 31.I.1 CPC), FALTA "
            "DE EJECUTORIA, DOBLE FACTURACIÓN SIAT Y PREJUDICIALIDAD PENAL (ART. 400.II CPC); "
            "<b>4.</b> PRESENTA DISCULPAS POR ENVÍOS PARALELOS, PIDE ALTA EN SIREJ DE RPA 5571820JCSG Y AUTO INTERLOCUTORIO MOTIVADO."
        ),
        "exordio": (
            "<b>IGNACIO PASTOR TAPIA VARGAS</b>, mayor de edad, hábil por derecho, con C.I. N° 1115682 Ch., de generales ya "
            "conocidas dentro del proceso coactivo civil seguido originariamente por <b>Franklin Pascual Rojas Castellón (†) "
            "y Miriam Holga Cabrera Verduguez</b> bajo el <b>NUREJ 10171639</b> (Lote La Florida), ante las altas "
            "consideraciones de su probidad, encontrándome dentro del plazo fatal de veinticuatro (24) horas computado desde "
            "la notificación practicada el <b>02 de diciembre de 2026 a hrs. 10:19:11</b> con el <b>Auto de 30 de noviembre "
            "de 2026 (ID 18624278, 2 págs.)</b>, con respeto expongo, subsano, impugno y solicito:"
        ),
        "secciones": [
            (
                "I. EXPLICACIÓN, COMPLEMENTACIÓN Y ENMIENDA DENTRO DE 24 HORAS (ART. 226.III–IV CPC) POR AUTOCONTRADICCIÓN MANIFIESTA EN EL AUTO DE 30/11/2026 (ID 18624278)",
                [
                    "El archivo oficial <b>ID 18624278 de 30 de noviembre de 2026</b> (notificado ayer <b>02/12/2026 a hrs. "
                    "10:19:11</b>, 2 páginas) incurre en una <b>autocontradicción frontal e insalvable</b> y en omisiones "
                    "esenciales que activan la <b>suspensión automática de términos y ejecución del Art. 226.IV del CPC</b>: "
                    "<b>a)</b> En la <b>Página 1, Punto III</b>, su probidad dispone textualmente: <i>«III.- Traslado con el "
                    "recurso de apelación que antecede por el término de Ley»</i> —reconociendo expresamente la existencia de "
                    "un recurso de apelación abierto y pendiente de sustanciación contra la liquidación y resoluciones de "
                    "ejecución—; sin embargo, en la <b>Página 2 de la MISMA fecha 30/11/2026</b>, sin número correlativo de "
                    "Toma de Razón (Art. 94.I Ley N° 025) y citando erróneamente el Art. 427.III CPC, ordena proceder a la "
                    "<i>«restitución a la orden de: MIRIAM HOLGA CABRERA VERDUGUEZ DE ROJAS con C.I. N° 1060339 la suma de "
                    "BS.- 90.454.-»</i> mediante los <b>Certificados de Depósito Judicial N° 0113670 (Bs. 77.363,20) y "
                    "N° 0113669 (Bs. 13.090,80)</b>.",
                    "Resulta jurídicamente imposible ordenar el desembolso definitivo de <b>Bs. 90.454,00</b> el mismo día en "
                    "que se corre traslado de una apelación que impugna la validez de la liquidación y ejecución, y mientras "
                    "permanece además pendiente la alzada concedida el 19/11/2026 (fs. 860–866 vlta.). Por ello, solicito "
                    "complementar, aclarar y enmendar dicho auto consignando su número en el Libro de Tomas de Razón y "
                    "declarando que ningún depósito judicial puede endosarse ni entregarse mientras no exista ejecutoria real.",
                ],
            ),
            (
                "II. SUBSANACIÓN EXPRESA BAJO ART. 69.I CPC RESPECTO AL RECURSO DE FS. 852–854 E INTEGRACIÓN DE FOJAS RECORTADAS AL TESTIMONIO DE ALZADA",
                [
                    "En atención al <b>Punto I del Auto de 30/11/2026</b> —que señala que el recurso de <b>fs. 852–854</b> fue "
                    "observado mediante providencia de 22/10/2026 por presunto incumplimiento del <b>Art. 69.I del CPC</b>—, "
                    "con absoluto respeto y buena fe <b>SUBSANO FORMALMENTE</b> en este acto cualquier defecto formal de suma o "
                    "estructuración de dicho memorial (Art. 69.I CPC), ratificando íntegramente sus agravios de orden público "
                    "(nulidad de avalúo post-mortem y remate de 20/02/2026 ejecutado durante mis 22 días de privación de "
                    "libertad en el Penal de San Roque del 12/02/2026 al 05/03/2026, indefensión absoluta Art. 115.II CPE) y "
                    "pidiendo que sea integrado y acumulado a la alzada en curso junto con las <b>391 fojas recortadas "
                    "(fs. 451 a 841)</b> y los actuados posteriores a fs. 877, para que la Sala Civil conozca el expediente "
                    "íntegro sin mutilación.",
                ],
            ),
            (
                "III. RECURSO DE REPOSICIÓN BAJO ALTERNATIVA DE APELACIÓN (ARTS. 253, 254.V, 259, 260 Y 322 CPC) Y OPOSICIÓN URGENTE DE INMOVILIZACIÓN DE LOS CDJ N° 0113670 Y N° 0113669 (BS. 90.454,00)",
                [
                    "Sin perjuicio de la explicación en 24 horas y en cautela perentoria de mi patrimonio, interpongo <b>RECURSO "
                    "DE REPOSICIÓN BAJO ALTERNATIVA DE APELACIÓN EN EFECTO SUSPENSIVO O DEVOLUTIVO INMEDIATO</b> y <b>OPOSICIÓN "
                    "URGENTE DE INMOVILIZACIÓN CAUTELAR</b> contra el Auto de Página 2 de <b>30/11/2026</b> que dispone la "
                    "restitución de <b>Bs. 90.454,00 (CDJ N° 0113670 y N° 0113669)</b> a nombre exclusivo de <b>Miriam Holga "
                    "Cabrera Verduguez de Rojas</b>, por cuatro (4) causales de nulidad e ilegalidad manifiesta:",
                    "<b>1) Ausencia de sucesión procesal del coactivante fallecido (Art. 31.I.1 CPC):</b> El coactivante "
                    "<b>Franklin Pascual Rojas Castellón falleció el 30 de octubre de 2025</b> (Certificado Oficial de "
                    "Defunción a fs. 139 del expediente conexo J8° NUREJ 10171640). Entregar el 100% de <b>Bs. 90.454,00</b> "
                    "a una sola persona sin haberse tramitado la sucesión procesal ni acreditado declaratoria de herederos y "
                    "legitimación hereditaria de los hijos (<i>Fernando Rodrigo, Franz Orlando y Juan Pablo Rojas Cabrera</i>) "
                    "viola el <b>Art. 31.I numeral 1 del CPC</b> y genera pago indebido irreparable.",
                    "<b>2) Inaplicabilidad del Art. 427.III CPC por falta de ejecutoria:</b> Existen recursos de apelación "
                    "pendientes (concesión de 19/11/2026 y traslado abierto en el Punto III del mismo 30/11/2026), lo que "
                    "impide calificar de ejecutoriada la liquidación o distribución de fondos.",
                    "<b>3) Doble facturación cruzada SIAT y prejudicialidad penal (Art. 400.II CPC):</b> Las mismas Facturas "
                    "SIAT N° 6 y N° 7 de 01/06/2026 emitidas por la entidad no regulada <i>«CREDIOFF F & M»</i> y la misma "
                    "liquidación fueron presentadas por duplicado tanto en el Juzgado 8° Civil (19/06/2026) como en este "
                    "Juzgado 13° Civil (30/06/2026), extremo sujeto a investigación penal por intermediación financiera no "
                    "autorizada (Art. 363 quáter CP / Ley N° 393) y prejudicialidad suspensiva (Autos de Vista S.C.C. II "
                    "N° 611/2026, SCCI N° 482/2026 y N° 487/2026).",
                    "<b>4) Nulidad de actuaciones durante reclusión (12/02/2026 – 05/03/2026):</b> El remate de 20/02/2026 se "
                    "ejecutó hallándome privado de libertad en el Penal de San Roque (acreditado mediante piezas oficiales de "
                    "la Policía Boliviana y NUREJ 10170321), configurando indefensión absoluta (Art. 115.II CPE; SCP 0450/2012).",
                ],
            ),
            (
                "IV. RESPETUOSAS DISCULPAS POR ENVÍOS PARALELOS Y SUBSANACIÓN DE ALTA DEL CASILLERO SIREJ RPA 5571820JCSG",
                [
                    "Con deferencia judicial (<b>Art. 3 CPC</b>), presento respetuosas disculpas si se produjeron ingresos "
                    "paralelos en ventanilla física y SIREJ-WEB, aclarando que ello se originó en que el casillero electrónico "
                    "<b>RPA N° 5571820JCSG</b> aún no figura vinculado en el sistema SIREJ de este expediente (obligando al uso "
                    "del módulo <i>ARCHIVO</i>), por lo que solicito respetuosamente instruir por Secretaría el <b>alta "
                    "inmediata del patrocinio del Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG)</b>.",
                ],
            ),
        ],
        "petitorio": [
            "<b>PRIMERO (EXPLICACIÓN, COMPLEMENTACIÓN Y ENMIENDA EN 24H CON EFECTO SUSPENSIVO):</b> Admitir dentro de "
            "las 24 horas la presente Explicación, Complementación y Enmienda (<b>Art. 226.III–IV CPC</b>) respecto al "
            "Auto de 30/11/2026 (ID 18624278), salvando la contradicción entre su Punto III y su Página 2 y consignando "
            "número correlativo en el Libro de Tomas de Razón.",
            "<b>SEGUNDO (SUBSANACIÓN ART. 69.I CPC E INTEGRACIÓN DE ALZADA):</b> Tener por formalmente subsanado bajo "
            "el Art. 69.I CPC el recurso de <b>fs. 852–854</b> y ordenar su integración junto con las <b>391 fojas "
            "recortadas (fs. 451–841)</b> al Testimonio de Alzada ante la Sala Civil.",
            "<b>TERCERO (REVOCATORIA / INMOVILIZACIÓN CAUTELAR INMEDIATA DE BS. 90.454,00 O APELACIÓN SUBSIDIARIA):</b> "
            "Revocar por contrario imperio —o en su caso conceder <b>Apelación Alternativa en efecto suspensivo / "
            "devolutivo inmediato (Arts. 254.V, 259, 260 y 322 CPC)</b>— el Auto de Página 2 de 30/11/2026, ordenando la "
            "<b>INMOVILIZACIÓN Y CUSTODIA CAUTELAR INMEDIATA</b> de los <b>Certificados de Depósito Judicial N° 0113670 "
            "(Bs. 77.363,20) y N° 0113669 (Bs. 13.090,80)</b> con prohibición expresa de endoso o entrega a Miriam Holga "
            "Cabrera Verduguez mientras no se tramite la sucesión procesal (Art. 31.I.1 CPC) y se resuelvan en alzada "
            "todos los recursos pendientes.",
            "<b>CUARTO (DISCULPAS, ALTA SIREJ Y AUTO INTERLOCUTORIO MOTIVADO):</b> Aceptar las respetuosas disculpas por "
            "ingresos paralelos, disponer el registro inmediato en SIREJ del patrocinio <b>RPA 5571820JCSG</b> y resolver "
            "lo impetrado mediante <b>Auto Interlocutorio expreso y motivado</b> (Arts. 210–211 CPC), con notificación "
            "telemática en WhatsApp <b>+591 69674560</b> y Ciudadanía Digital <b>C.I. 1115682</b>.",
        ],
    },
    {
        "orden": 4,
        "slug": "JUZGADO_11_CIVIL_10137921_BISA",
        "prefijo_roja": "ENVIAR_AL_JUZGADO_11_CIVIL_SUCRE",
        "prefijo_firmado": "04_J11_10137921_BISA_RESPUESTA_SUBSANACION_ALTA_SIREJ_DISCULPAS",
        "nurej": "10137921",
        "idunidad": "18266011",
        "caja_nurej": (
            "NUREJ: 10137921 &nbsp;|&nbsp; PROCESO EJECUTIVO (BANCO BISA S.A.) &nbsp;|&nbsp; CONEXO A J14° (10137920)<br/>"
            "JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 11 DE LA CAPITAL (SUCRE - CHUQUISACA)"
        ),
        "cintilla": "NUREJ: 10137921 | JUZGADO 11° CIVIL SUCRE | RESPUESTA NOTIF. 02/12, ALTA SIREJ RPA 5571820JCSG Y DISCULPAS",
        "destinatario": "SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 11 DE LA CAPITAL (SUCRE - CHUQUISACA).-",
        "suma": (
            "<b>SUMA:</b> "
            "<b>1.</b> RESPONDE Y SOLICITA PUBLICACIÓN EN SIREJ Y NOTIFICACIÓN TELEMÁTICA DEL PROVEÍDO DEVUELTO A "
            "SECRETARÍA EL 01/12/2026 (NOTIFICADO EL 02/12/2026 HRS. 13:01:37 SIN ARCHIVO PDF VISIBLE); "
            "<b>2.</b> PRESENTA RESPETUOSAS DISCULPAS POR INGRESOS PARALELOS EN VENTANILLA Y MÓDULO «ARCHIVO» SIREJ-WEB "
            "(CARGO N° 18638400) Y SUBSANA SOLICITANDO ALTA INMEDIATA DEL CASILLERO ELECTRÓNICO <b>RPA 5571820JCSG</b>; "
            "<b>3.</b> UNIFICA Y RATIFICA INCIDENTES DE IMPERSONERÍA SEPREC (CERT. 1199706/2026 QR 6MN94L5MM5 — CARGO "
            "18638400) Y ACUMULACIÓN SUSPENSIVA (ART. 346.IV CPC) AL JUZGADO 14° CIVIL (10137920) PARA SU TRATAMIENTO "
            "PREVIO O EN LA AUDIENCIA DE 12/02/2027 (HRS. 10:30); "
            "<b>4.</b> RATIFICA DOMICILIO TELEMÁTICO."
        ),
        "exordio": (
            "<b>IGNACIO PASTOR TAPIA VARGAS</b>, mayor de edad, hábil por derecho, con C.I. N° 1115682 Ch., de generales ya "
            "conocidas dentro del proceso ejecutivo seguido por <b>Banco BISA S.A.</b> bajo el <b>NUREJ 10137921</b>, ante "
            "su probidad con el mayor respeto expongo, presento disculpas procesales, respondo y subsano:"
        ),
        "secciones": [
            (
                "I. SOLICITUD DE PUBLICACIÓN DIGITAL Y NOTIFICACIÓN TELEMÁTICA DEL PROVEÍDO DEVUELTO EL 01/12/2026 (NOTIFICADO EL 02/12/2026 HRS. 13:01:37)",
                [
                    "De la verificación en línea del portal oficial SIREJ sobre el <b>NUREJ 10137921</b>, consta que tras la "
                    "remisión a despacho de 23/11/2026, el expediente registra <i>DEVOLUCION A SECRETARIA</i> el <b>01/12/2026 "
                    "a hrs. 11:30:33</b> (usr=<i>QPC01</i>) y <i>NOTIFICACION A PARTES</i> el <b>02/12/2026 a hrs. 13:01:37</b> "
                    "(usr=<i>CVS00</i>); sin embargo, en la tabla de actuados <b>no aparece aún publicado ningún archivo PDF</b> "
                    "correspondiente a la resolución emitida en fecha 01/12/2026 (siendo el último PDF visible el decreto de "
                    "12/11/2026 subido el 18/11/2026 bajo ID 18573825).",
                    "A fin de no incurrir en indefensión material (<b>Art. 115.II CPE</b>) y ejercitar oportunamente los "
                    "derechos que correspondan, pido respetuosamente ordenar por Secretaría la inmediata carga digital del "
                    "proveído o auto devuelto el 01/12/2026 al sistema SIREJ y su notificación telemática simultánea en los "
                    "canales señalados en el Otrosí 1°, suspendiéndose entre tanto el cómputo de cualquier término hasta "
                    "conocerse su texto íntegro.",
                ],
            ),
            (
                "II. DISCULPAS RESPETUOSAS POR INGRESOS PARALELOS Y SUBSANACIÓN DE ALTA DEL CASILLERO ELECTRÓNICO RPA 5571820JCSG",
                [
                    "Presento a su autoridad y a Secretaría mis <b>respetuosas disculpas (Art. 3 CPC)</b> por haberse utilizado "
                    "tanto la presentación por ventanilla física como el ingreso digital vía módulo <b>ARCHIVO</b> del portal "
                    "SIREJ-WEB —incluyendo el Incidente Previo de Saneamiento Procesal y Personería SEPREC ingresado en fecha "
                    "<b>03/12/2026 a hrs. 02:49:10 bajo Cargo Oficial N° 18638400</b>—. Aclaro con lealtad que ello se debió "
                    "exclusivamente a que el sistema SIREJ bloquea la pestaña ordinaria <i>DOCUMENTOS EXTERNOS</i> arrojando el "
                    "aviso: <i>«Usted no esta registrado como (Patrocinante/Parte) del expediente, consulte con secretaria de "
                    "juzgado»</i>. Por ello, <b>SUBSANO</b> ratificando el patrocinio del <b>Dr. Julio César Saavedra Gonzales "
                    "(Matrícula RPA N° 5571820JCSG)</b> y solicitando ordenar su registro inmediato en SIREJ-React.",
                ],
            ),
            (
                "III. RATIFICACIÓN UNIFICADA DE SANEAMIENTO PREVIO (CARGO 18638400), AUDIENCIA DE 12/02/2027 Y ACUMULACIÓN SUSPENSIVA (ART. 346.IV CPC)",
                [
                    "En estricta congruencia con el decreto de <b>26/10/2026 (ID 18497327)</b> —que suspendió la audiencia del "
                    "30/10/2026 y fijó <b>audiencia conjunta para el viernes 12 de febrero de 2027 a hrs. 10:30</b> para "
                    "resolver todos los incidentes de nulidad— y con el decreto de <b>12/11/2026 (ID 18573825)</b>, unifico y "
                    "ratifico en este solo acto la totalidad de los incidentes promovidos, en particular: <b>(a)</b> el "
                    "<b>Incidente Previo de Saneamiento Procesal y Personería SEPREC (Cargo N° 18638400)</b> sustentado en el "
                    "<b>Certificado Específico SEPREC N° 1199706/2026 (QR: 6MN94L5MM5)</b> que demuestra la baja de Martha "
                    "Liliana Pradel Caballero (17/04/2026) y la inexistencia de inscripción registral del Poder N° 29/2026 "
                    "(Juan Rodrigo Bellido Conchari y María Eugenia Romay Flores); <b>(b)</b> la depuración de roles de "
                    "<i>Impuestos Nacionales</i> y <i>Ramiro Alejandro Castellón</i>; y <b>(c)</b> la suspensión por "
                    "acumulación preferente al Juzgado 14° Civil (<b>NUREJ 10137920</b>, <b>Art. 346.IV CPC</b>).",
                ],
            ),
        ],
        "petitorio": [
            "<b>PRIMERO (PUBLICACIÓN Y NOTIFICACIÓN DEL PROVEÍDO DE 01/12/2026):</b> Ordenar por Secretaría la subida "
            "inmediata al SIREJ del decreto/auto devuelto el 01/12/2026 (notificado el 02/12/2026 hrs. 13:01:37) y su "
            "notificación telemática íntegra a esta parte.",
            "<b>SEGUNDO (DISCULPAS Y ALTA INMEDIATA EN SIREJ DE RPA 5571820JCSG):</b> Aceptar las respetuosas disculpas "
            "por presentaciones paralelas en ventanilla y módulo ARCHIVO, y disponer el registro inmediato en SIREJ-React "
            "del abogado patrocinante <b>Dr. Julio César Saavedra Gonzales (RPA N° 5571820JCSG)</b>.",
            "<b>TERCERO (UNIFICACIÓN Y TRATAMIENTO PREVIO DE SANEAMIENTO CARGO 18638400):</b> Tener por unificados y "
            "ratificados los incidentes de impersonería SEPREC (<b>Cargo N° 18638400</b>) y acumulación suspensiva "
            "(<b>Art. 346.IV CPC</b>), disponiendo su resolución previa de orden público o incorporación expresa a la "
            "audiencia de <b>12/02/2027 a hrs. 10:30</b>, manteniéndose suspendida toda actuación de remate o martillera.",
            "<b>CUARTO (DOMICILIO TELEMÁTICO):</b> Ratificar notificaciones simultáneas en WhatsApp <b>+591 69674560</b>, "
            "Ciudadanía Digital <b>C.I. 1115682</b> y Casillero SIREJ <b>RPA 5571820JCSG</b>.",
        ],
    },
    {
        "orden": 5,
        "slug": "JUZGADO_11_CIVIL_CONC4_10208118_DESALOJO",
        "prefijo_roja": "ENVIAR_AL_JUZGADO_11_CIVIL_SUCRE",
        "prefijo_firmado": "05_J11_CONC4_10208118_DESALOJO_POKONAS_TOMA_RAZON_AUDIENCIA_SUBSANACION",
        "nurej": "10208118",
        "idunidad": "18266011",
        "caja_nurej": (
            "NUREJ: 10208118 &nbsp;|&nbsp; PROCESO ORDINARIO DE DESALOJO (CASA POKONAS) &nbsp;|&nbsp; CONCILIADOR N° 4<br/>"
            "JUZGADO PÚBLICO CIVIL Y COMERCIAL N° 11 DE SUCRE · CONCILIADOR CIVIL Y COMERCIAL N° 4"
        ),
        "cintilla": "NUREJ: 10208118 | JUZGADO 11° CIVIL / CONCILIADOR 4 | TOMA DE RAZÓN AUDIENCIA, SUBSANACIÓN Y DISCULPAS",
        "destinatario": "SEÑOR(A) JUEZ PÚBLICO CIVIL Y COMERCIAL N° 11 DE LA CAPITAL Y SEÑOR(A) CONCILIADOR(A) CIVIL Y COMERCIAL N° 4 (SUCRE - CHUQUISACA).-",
        "suma": (
            "<b>SUMA:</b> "
            "<b>1.</b> TOMA RAZÓN DEL PROVEÍDO DE 27/11/2026 (ID 18615621) Y DE LA REMISIÓN Y PROGRAMACIÓN DE AUDIENCIA "
            "ANTE EL CONCILIADOR CIVIL Y COMERCIAL N° 4 (02/12/2026 HRS. 13:25:41), RATIFICANDO VOLUNTAD DE COMPARECENCIA; "
            "<b>2.</b> RATIFICA DOMICILIO TELEMÁTICO PARA NOTIFICACIÓN INMEDIATA DE FECHA Y HORA DE AUDIENCIA DE "
            "CONCILIACIÓN; "
            "<b>3.</b> PRESENTA RESPETUOSAS DISCULPAS POR ENVÍOS PARALELOS VENTANILLA/SIREJ-WEB Y REITERA SUBSANACIÓN DE "
            "ETIQUETAS «DEMANDANTE / DEMANDADO» EN LA LISTA PARTES SIREJ (ART. 94.I LEY N° 025)."
        ),
        "exordio": (
            "<b>IGNACIO PASTOR TAPIA VARGAS</b>, mayor de edad, hábil por derecho, con C.I. N° 1115682 Ch., propietario "
            "registral consolidado del 100% alodial (Asiento A-10, Matrícula DD.RR. N° 1.01.1.99.0003004 — Casa Pokonas), "
            "en calidad de <b>DEMANDANTE</b> dentro del proceso ordinario seguido contra <b>Jaime Eduardo Santiestévez "
            "Padilla</b> bajo el <b>NUREJ 10208118</b>, con la mayor consideración y respeto digo:"
        ),
        "secciones": [
            (
                "I. TOMA DE RAZÓN DE LA REMISIÓN AL CONCILIADOR CIVIL N° 4 Y SOLICITUD DE NOTIFICACIÓN TELEMÁTICA DE FECHA DE AUDIENCIA",
                [
                    "Habiendo tomado conocimiento del decreto de <b>27 de noviembre de 2026 (ID 18615621, notificado el "
                    "30/11/2026)</b> y del reporte oficial SIREJ de fecha <b>02 de diciembre de 2026</b> que registra la remisión "
                    "del expediente al <b>Conciliador Civil y Comercial N° 4</b> (hrs. 08:19:21), su recepción (hrs. 10:08:51), "
                    "la <b>PROGRAMACIÓN Y SEÑALAMIENTO DE AUDIENCIA</b> (hrs. 13:25:41, usr=<i>RQA00</i>) y la remisión a "
                    "Oficialía de Diligencias (hrs. 13:25:55), manifiesto mi <b>plena disposición y buena fe procesal</b> para "
                    "concurrir puntualmente a la audiencia de conciliación previa.",
                    "Con el propósito de agilizar el trámite y asegurar la efectiva comparecencia, solicito respetuosamente que "
                    "por Secretaría / Oficialía de Diligencias se nos comunique la <b>fecha, hora y sala exacta de la audiencia "
                    "programada</b> a través de nuestros canales telemáticos permanentes: <b>WhatsApp +591 69674560</b> "
                    "(alterno +591 76123237), <b>Ciudadanía Digital C.I. N° 1115682</b> y Casillero Electrónico <b>SIREJ RPA "
                    "N° 5571820JCSG</b>.",
                ],
            ),
            (
                "II. DISCULPAS RESPETUOSAS POR ENVÍOS PARALELOS Y SUBSANACIÓN DE ROLES EN LA LISTA PARTES SIREJ (ART. 94.I LEY N° 025)",
                [
                    "En apego al deber de lealtad y respeto al despacho judicial (<b>Art. 3 CPC</b>), presento respetuosas "
                    "disculpas por la duplicación preventiva entre los escritos ingresados por ventanilla (<b>Cargo 18601615 "
                    "de 25/11/2026</b>) y por plataforma digital SIREJ-WEB, ratificando un solo cuerpo procesal y reiterando "
                    "únicamente la rectificación administrativa en la <i>Lista Partes</i> del sistema SIREJ para sustituir las "
                    "etiquetas penales impropias <i>«DENUNCIANTE / DENUNCIADO»</i> por las que corresponden a esta materia "
                    "civil ordinaria: <b>DEMANDANTE (Ignacio Pastor Tapia Vargas)</b> y <b>DEMANDADO (Jaime Eduardo "
                    "Santiestévez Padilla)</b> (<b>Art. 94.I Ley N° 025</b>).",
                ],
            ),
        ],
        "petitorio": [
            "<b>PRIMERO (TOMA DE RAZÓN Y NOTIFICACIÓN DE AUDIENCIA):</b> Tener por tomada razón del proveído de "
            "27/11/2026 y de la programación de audiencia ante el <b>Conciliador Civil y Comercial N° 4 (02/12/2026)</b>, "
            "disponiendo la comunicación telemática inmediata del día y hora señalados para nuestra puntual asistencia.",
            "<b>SEGUNDO (DISCULPAS, UNIFICACIÓN Y RECTIFICACIÓN DE ROLES SIREJ):</b> Aceptar las respetuosas disculpas "
            "por presentaciones paralelas, tener por unificados los escritos precedentes y ordenar por Secretaría la "
            "rectificación de roles en SIREJ a <b>DEMANDANTE</b> y <b>DEMANDADO</b> (Art. 94.I Ley N° 025), manteniendo "
            "habilitado el Casillero Electrónico <b>RPA 5571820JCSG</b>.",
            "<b>TERCERO (RESERVA DE COMPETENCIA Y DOMICILIO TELEMÁTICO):</b> Tener presente la competencia exclusiva del "
            "Juzgado 11° Civil sobre el desalojo y compensación de Casa Pokonas (Matrícula 1.01.1.99.0003004) y practicar "
            "toda notificación simultánea en <b>WhatsApp +591 69674560</b>, <b>Ciudadanía Digital C.I. 1115682</b> y "
            "<b>Casillero SIREJ RPA 5571820JCSG</b>.",
        ],
    },
]


def build_story(pz: dict, con_firmas: bool, sig_t: Path, sig_a: Path) -> tuple[list, str]:
    story = []
    md_blocks = []

    def add_p(html_txt: str, style=st_b, md_prefix: str = ""):
        story.append(Paragraph(html_txt, style))
        clean = strip_tags(html_txt)
        md_blocks.append(f"{md_prefix}{clean}" if md_prefix else clean)

    add_p(pz["caja_nurej"], st_nurej_box, "# ")
    add_p(pz["destinatario"], st_dest, "## ")
    add_p(
        f"<b>NUREJ:</b> {pz['nurej']} &nbsp;|&nbsp; <b>MATERIA:</b> CIVIL Y COMERCIAL &nbsp;|&nbsp; "
        "<b>FECHA:</b> Sucre, 03 de diciembre de 2026.",
        st_meta,
    )
    add_p(pz["suma"], st_suma)
    story.append(HRFlowable(width="100%", thickness=0.6, color=colors.black, spaceAfter=6))
    add_p(pz["exordio"], st_b)

    for tit, parrafos in pz["secciones"]:
        add_p(tit, st_h, "## ")
        for pr in parrafos:
            add_p(pr, st_b)

    add_p("POR TANTO, al amparo de los fundamentos expuestos y bajo estricto respeto judicial, pido a su autoridad se sirva disponer:", st_sub)
    for pt in pz["petitorio"]:
        add_p(pt, st_b)

    add_p(
        "<b>OTROSÍ 1° (DOMICILIO TELEMÁTICO Y NOTIFICACIÓN SIMULTÁNEA).-</b> Ratifico domicilio procesal y telemático en "
        "el <b>Casillero Judicial Electrónico SIREJ RPA N° 5571820JCSG</b> (Dr. Julio César Saavedra Gonzales), "
        "<b>Ciudadanía Digital C.I. N° 1115682</b> y mensajería <b>WhatsApp +591 69674560</b> (alterno <b>+591 76123237</b>).",
        st_b,
    )
    add_p(
        "<b>OTROSÍ 2° (HONORARIOS PROFESIONALES).-</b> Se estará al Arancel Mínimo vigente del Ilustre Colegio de "
        "Abogados de Chuquisaca (ICACH).",
        st_b,
    )
    add_p("<b>Será Estricta Justicia.</b><br/>Sucre, 03 de diciembre de 2026.", st_b)
    story.append(Spacer(1, 10))
    story.append(bloque_firmas_civil(con_firmas, sig_t, sig_a))
    md_blocks.append(
        "DR. IGNACIO PASTOR TAPIA VARGAS (C.I. N° 1115682 CH.)\n"
        "DR. JULIO CÉSAR SAAVEDRA GONZALES (Abogado Patrocinante — RPA N° 5571820JCSG / ICACH N° 4582)"
    )
    return story, "\n\n".join(md_blocks)


def main() -> None:
    for d in (ROJA_DIR, OUT_FIRMADOS, OUT_AUTOGRAFOS, OUT_DOCX, OUT_TEXTOS):
        d.mkdir(parents=True, exist_ok=True)
    tmp = OUT_ROOT / "_tmp_build"
    tmp.mkdir(parents=True, exist_ok=True)

    sig_t = prepare_png_gray_jpg(SIG_TAPIA_SRC, tmp / "sig_tapia.jpg", quality=78, max_px=760)
    sig_a = prepare_png_gray_jpg(SIG_ABOG_SRC, tmp / "sig_abog.jpg", quality=78, max_px=760)

    resumen = []
    all_md = []
    for pz in PIEZAS:
        fname_roja = f"{pz['prefijo_roja']}__NUREJ_{pz['nurej']}__{pz['slug']}_03DIC2026_A4.pdf"
        fname_firm = f"{pz['prefijo_firmado']}_FIRMADO_A4.pdf"

        st_clean, md_full = build_story(pz, False, sig_t, sig_a)
        b_clean = build_pdf_bytes(st_clean, pz["cintilla"], f"ACLARACION Y SUBSANACION {pz['nurej']}")
        p_roja = ROJA_DIR / fname_roja
        p_roja.write_bytes(b_clean)
        (OUT_AUTOGRAFOS / fname_roja).write_bytes(b_clean)

        st_firm, _ = build_story(pz, True, sig_t, sig_a)
        b_firm = build_pdf_bytes(st_firm, pz["cintilla"], f"ACLARACION Y SUBSANACION FIRMADO {pz['nurej']}")
        p_firm = OUT_FIRMADOS / fname_firm
        p_firm.write_bytes(b_firm)

        n_pages = len(PdfReader(io.BytesIO(b_firm)).pages)
        kb = round(p_firm.stat().st_size / 1024, 1)
        assert kb < 1950, f"{p_firm.name} excede 2 MB ({kb} KB)"

        p_md = OUT_TEXTOS / f"{pz['orden']:02d}_{pz['slug']}_COMPLETO.md"
        p_md.write_text(md_full, encoding="utf-8")
        p_docx = OUT_DOCX / f"{pz['orden']:02d}_{fname_roja.replace('.pdf', '.docx')}"
        export_docx_a4(md_full, p_docx)
        all_md.append(md_full)

        resumen.append({
            "orden": pz["orden"],
            "slug": pz["slug"],
            "nurej": pz["nurej"],
            "idunidad": pz["idunidad"],
            "paginas": n_pages,
            "kb_firmado": kb,
            "ruta_firmado": str(p_firm),
            "ruta_carpeta_roja": str(p_roja),
            "ruta_docx": str(p_docx),
            "sha256_firmado": hashlib.sha256(b_firm).hexdigest(),
        })
        print(f"[{pz['orden']}/5] NUREJ {pz['nurej']} ({pz['slug']}): {n_pages} págs | {kb} KB (< 2 MB OK)")

    (OUT_ROOT / "00_RESUMEN_5_ACLARACIONES_SUBSANACIONES_03DIC2026.json").write_text(
        json.dumps(resumen, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    (OUT_ROOT / "00_TEXTOS_5_MEMORIALES_COMPLETOS.md").write_text(
        "\n\n================================================================================\n\n".join(all_md),
        encoding="utf-8",
    )


if __name__ == "__main__":
    main()
