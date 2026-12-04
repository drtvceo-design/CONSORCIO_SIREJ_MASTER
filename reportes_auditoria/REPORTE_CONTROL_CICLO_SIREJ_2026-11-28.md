INFORME DE CONTROL DEL CICLO SIREJ REACT — CORRIDA DE VERIFICACIÓN SIN ENVÍO
ESTADO PLURINACIONAL DE BOLIVIA — DISTRITO JUDICIAL DE CHUQUISACA (SUCRE)
FECHA DE CONTROL: 28 DE NOVIEMBRE DE 2026

I. ESTADO DE CONFIGURACIÓN, SEGURIDAD Y CONECTIVIDAD

1. Modo de envío autónomo (.env): Confirmado DESACTIVADO (MODO_ENVIO_AUTONOMO=0). Ningún escrito fue remitido a SIREJ ni a Justicia Libre durante esta verificación.
2. Bloqueo de NUREJ fijo (BLOQUEO_NUREJ_FIJO.json): ACTIVO sobre el NUREJ 10110331 (Marcela Ivonne Vargas Vargas, Juzgado 4° del Trabajo, Causa 30/21). Se respetó estrictamente la prohibición de cambiar de NUREJ en SIREJ/Chrome.
3. Base de datos local (cerebro_sirej.db): Operativa con 45 expedientes registrados (19 HABILITADO, 20 BLOQUEADO_SIN_ENVIO, 2 APERSONADO_ARCHIVO, 2 FUERO_PENAL_EFORO_MP, 1 PENDIENTE y 1 SOLO_AUDITORIA_BLOQUEADO). Última sincronización verificada de SIREJ React: 28 de noviembre de 2026 a horas 08:06:57 (-0400).
4. Brechas técnicas detectadas para activar la corrida en vivo con agy-api y envío futuro:
   a) Carpeta .local fuera de Carpetas Conectadas: El entorno virtual .venv apunta a /Users/kuchimac/.local/share/uv/python y automatizar_analisis_legal.py invoca /Users/kuchimac/.local/bin/agy-api. Mientras .local no esté autorizada en Carpetas Conectadas, la sesión no puede ejecutar Playwright (.venv) ni agy-api.
   b) Nombres de variables en .env: .env define SIREJ_USER y SIREJ_PASS, mientras que agente_autonomo_sirej.py consulta SIREJ_RPA_USER, SIREJ_RPA_PASS, SIREJ_EMAIL y SIREJ_PLATAFORMA_ID. Para activar envíos automáticos cuando el usuario lo autorice, el valor debe fijarse en MODO_ENVIO_AUTONOMO=true.
   c) Resguardo de BLOQUEO_NUREJ_FIJO.json en orquestador_sirej_total.py: agente_autonomo_sirej.py sí bloquea cambios fuera del NUREJ 10110331, pero orquestador_sirej_total.py en modo actualizar recorre los 39 NUREJs sin leer dicho bloqueo.

II. NOTIFICACIONES Y ACTUACIONES RECIENTES VERIFICADAS (CORTE 28/11/2026)

1. NUREJ 10110331 (Marcela Ivonne Vargas Vargas — Juzgado 4° Trabajo / Sala Social 1ª, NUREJ fijo activo):
   - Total de actuados en SIREJ: 396.
   - Última actuación registrada: 24 de noviembre de 2026 a horas 17:20:21 (NOTIFICACION A PARTES en Secretaría Sala Social y Administrativa 1ª, Vocal Relator Dr. Erick Rodrigo Miranda Flores), derivada del Decreto (-) de 23 de noviembre de 2026 a horas 19:48:48.
   - Hallazgo documental incorporado el 28 de noviembre de 2026: Cargo SIREJ N° 18597483 (24/11/2026 16:18:18, F:4 D:97 en Sala Social 1ª) y discordancia de operador en el Cargo N° 18316833 (PFRG1 en boleta física frente a AICM0 en SIREJ Web).
2. NUREJ 10215380 (Cobro Civil Loayza — Juzgado 13° Civil):
   - Estado: Demanda observada. Notificación N° 10215380-2 practicada el 23 de noviembre de 2026 a horas 14:49:19 respecto al Auto (-) de 19 de noviembre de 2026.
3. NUREJ 10208118 (Desalojo Pokonas — Juzgado 11° Civil):
   - Notificación en Casillero SIREJ N° 10208118-7 practicada el 26 de noviembre de 2026 a horas 07:30:18.
4. NUREJ 10171640 (Rojas Pokonas — Juzgado 8° Civil):
   - Decreto de fs. 780 vta. notificado el 27 de noviembre de 2026 a horas 09:40.
5. NUREJ 10216301 (Denuncia Disciplinaria — Juzgado Disciplinario 1°):
   - Auto de observación notificado el 27 de noviembre de 2026 a horas 11:09:30.
6. NUREJ 10147359 (Banco Ganadero S.A. — Sala Civil 2ª):
   - Sorteo a Vocal Relatora Dra. Sandra Medrano Bautista registrado el 27 de noviembre de 2026 a horas 08:58:41.

III. PLAZOS FATALES EN ORDEN DE VENCIMIENTO (ARTS. 90 AL 94 LEY N° 439 Y ACUERDO N° 020/2018)

1. PRIORIDAD 1 — NUREJ 10215380 (Juzgado 13° Civil): Plazo perentorio de subsanación de demanda observada (Artículo 113 parágrafo I de la Ley N° 439) desde la notificación de 23 de noviembre de 2026. Verificar si el cargo 01_J13_Enmienda_ASFI_239514 (26/11/2026) cubre la totalidad de las observaciones del Auto de 19 de noviembre de 2026.
2. PRIORIDAD 2 — NUREJ 10171640 (Juzgado 8° Civil): Plazo de 3 días hábiles vence el miércoles 2 de diciembre de 2026 a horas 18:30 (Artículos 90 y 254 de la Ley N° 439). Consta cargo de ingreso del Doble Cerrojo de 27 de noviembre de 2026 a horas 13:34:48, pendiente de proveído motivado (Artículos 210 y 211 de la Ley N° 439).
3. PRIORIDAD 3 — NUREJ 10216301 (Juzgado Disciplinario 1°): Plazo de 72 horas hábiles vence el miércoles 2 de diciembre de 2026 a horas 18:30 (Acuerdo N° 020/2018). Consta ingreso de subsanación 08B el 27 de noviembre de 2026 a horas 13:47:46, pendiente de proveído.
4. PRIORIDAD 4 — NUREJ 10147359 (Banco Ganadero, Sala Civil 2ª): Ventana de control y seguimiento de 3 días hábiles hasta el miércoles 2 de diciembre de 2026 a horas 18:30.

IV. MEMORIALES FIRMADOS LISTOS PARA SUBIR (RESPETANDO BLOQUEO NUREJ 10110331 — SIN ENVÍO)

En 02_FIRMADOS_LISTOS/INCIDENTES_DOS_CUADERNOS_10110331_28_NOV_2026 (con firmas gráficas de 00_FIRMAS_GRAFICAS y anexos QR de 00_ANEXOS_QR, todos por debajo del límite de 10 MB de SIREJ):
1. 04_MANDAR_A_SALA_SOCIAL_PRIMERA__NUREJ_10110331__PRIMER_INCIDENTE_DOS_CUADERNOS_INFORMALISMO_FIRMADO_CON_PRUEBAS.pdf (8,10 MB)
2. 05_MANDAR_A_JUZGADO_4_TRABAJO__NUREJ_10110331__PRIMER_INCIDENTE_DOS_CUADERNOS_INFORMALISMO_FIRMADO_CON_PRUEBAS.pdf (8,10 MB)
3. 06_MANDAR_A_SALA_SOCIAL_PRIMERA__NUREJ_10110331__APERSONAMIENTO_SOLO_MARVIN_MEDRANO_VASER_SRL_FIRMADO_CON_PRUEBAS.pdf (4,75 MB)
4. 07_MANDAR_A_JUZGADO_4_TRABAJO__NUREJ_10110331__APERSONAMIENTO_SOLO_MARVIN_MEDRANO_VASER_SRL_FIRMADO_CON_PRUEBAS.pdf (4,75 MB)

En 02_FIRMADOS_LISTOS/MEMORIALES_I_Y_II_28_NOV_2026 (firmados y con 37 páginas de prueba documental adjunta):
5. 09_ENVIAR_A_LA_SALA_SOCIAL_PRIMERA_CHUQUISACA__NUREJ_10110331__MEMORIAL_I_INCIDENTE_MANIPULACION_INFORMATICA_MUTILACION_Y_SUSPENSION_FIRMADO_CON_PRUEBAS_A4.pdf (4,49 MB, 49 págs.)
6. 10_ENVIAR_AL_JUZGADO_4_TRABAJO_SUCRE__NUREJ_10110331__MEMORIAL_I_ESPEJO_INCIDENTE_MANIPULACION_INFORMATICA_MUTILACION_Y_SUSPENSION_FIRMADO_CON_PRUEBAS_A4.pdf (4,49 MB, 49 págs.)
7. 11_ENVIAR_A_LA_FISCALIA_DEPARTAMENTAL_CHUQUISACA__JUSTICIA_LIBRE__MEMORIAL_II_QUERELLA_PENAL_MANIPULACION_INFORMATICA_ART_363_BIS_PREVARICATO_FIRMADO_CON_PRUEBAS_A4.pdf (4,48 MB, 45 págs., para Fiscalía / Justicia Libre)

Borradores adicionales en 01_POR_FIRMAR: 40 apersonamientos base, MEMORIAL_10110331_Marcela_Lab4_Auto27Nov2026.pdf y 7 escritos de Magistratura.

V. CONDICIÓN DE SEGURIDAD

No se efectuó ningún envío a SIREJ React ni a Justicia Libre. La ejecución del envío queda estrictamente supeditada a la autorización expresa del titular y a la habilitación de la carpeta .local en Carpetas Conectadas.
