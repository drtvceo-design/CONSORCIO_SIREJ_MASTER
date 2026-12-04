# 07. Censo y Sincronización de Scripts
_Actualizado: 2026-12-04 04:15:39 -0400_

- **Scripts raíz:** 57 | **Compilan OK:** 57 | **Con error:** 0
- **Regla:** no crear scripts SIREJ sueltos; usar `gestor_sirej.py` y los helpers verificados.
- **Pruebas:** `.venv/bin/python -m pytest` (carpeta `tests/`).

| Script | Compila | Modificado | Función | Argumentos |
| --- | --- | --- | --- | --- |
| `actualizar_paquete_magistratura_asimetria_sirej_28_nov_2026.py` | OK | 2026-11-28 01:50 | Analiza exhaustivamente el directorio de descarga directa del usuario: |  |
| `agente_autonomo_sirej.py` | OK | 2026-11-30 17:58 | agente_autonomo_sirej.py — Agente Forense Autónomo SIREJ React (macOS M1 + SQLite + Google Drive Sync) | --init-db --prueba --ciclo --forzar --autorizado --sync-drive |
| `agente_franklin_pokonas.py` | OK | 2026-11-26 23:11 | MOTOR FORENSE VERIFICADO: CASA POKONAS, DEMANDA DE DESALOJO JUZGADO 11° (10208118), | --tablero |
| `agente_magistratura_025.py` | OK | 2026-11-26 22:37 | MOTOR EXCLUSIVO CONSEJO DE LA MAGISTRATURA (LEY 025 + ACUERDO 020/2018 + CARPETA ROJA A4) | --estado --auditar-archivo --generar --hechos --sin-rpa |
| `apersonamiento_grafico_sirej.py` | OK | 2026-11-30 17:59 | MOTOR DE APERSONAMIENTO CON FIRMA GRAFICA APLANADA (SCAN 200 DPI) + SONDA MULTI-VIA SIREJ | --preparar-firmas --generar-escaneados --apersonar-bloqueados --subir-cierre-hoy --armar-impresion-comprobantes --imprimir-canon --completar-faltantes-viernes --completar-tres-puntuales |
| `auditor_justicialibre_mp.py` | OK | 2026-11-26 10:24 | auditor_justicialibre_mp.py — Auditor en Solo Lectura de Causas Penales (CUD) en Justicia Libre MP |  |
| `auditor_sirej_plazos_boletas.py` | OK | 2026-11-29 11:24 | AUDITOR FORENSE MAESTRO DE PROCESOS, PLAZOS, MEMORIALES, SIREJ/JL Y BOLETAS | --tablero --generar --sirej-vivo |
| `automatizar_analisis_legal.py` | OK | 2026-11-29 15:10 |  | --solo-nuevos --workers --desde-fecha --limite --effort |
| `autonomo_sirej.py` | OK | 2026-11-30 17:59 | autonomo_sirej.py — Monitor SQLite (cerebro_sirej.db), Control de Horario Hábil Judicial de Sucre, |  |
| `carbon_motor_10110331.py` | OK | 2026-11-27 23:20 | MOTOR CERRADO PARA CARBON (ANTI-FUGA DE TOKENS / CERO BUCLE) | --abrir-finder |
| `colector_whatsapp_forense_sirej.py` | OK | 2026-11-28 19:13 | COLECTOR Y CLASIFICADOR FORENSE DE WHATSAPP -> SIREJ (CONSORCIO_SIREJ_MASTER) | --sincronizar-todo |
| `compilar_todos_comprobantes_sirej_02_03dic2026.py` | OK | 2026-12-03 03:04 | BARRIDO TOTAL DE TODOS LOS COMPROBANTES SIREJ-WEB (MANUALES + AUTOMATIZADOR) DE LOS DÍAS 02 Y 03 DE DICIEMBRE DE 2026: |  |
| `configurar_acceso_sirej.py` | OK | 2026-11-28 08:24 |  |  |
| `congelar_capturas_totales_sirej.py` | OK | 2026-11-26 13:16 | Congela en modo 100 % SOLO LECTURA (sin tocar enviar ni salir) TODAS las capturas de pantalla PNG (full_page), |  |
| `consolidar_6_memoriales_word_una_carpeta.py` | OK | 2026-12-02 15:06 | Reúne y genera en UNA SOLA CARPETA limpia y editable los 6 Memoriales de Saneamiento Procesal |  |
| `consolidar_censo_verificado.py` | OK | 2026-11-26 10:24 | Consolida en cerebro_sirej.db, 04_EXPEDIENTES_ACTUALIZADOS/ y en la Carpeta Roja |  |
| `construir_2_escritos_cortos_cns_10140091_01dic2026_marvin_av223.py` | OK | 2026-12-03 09:01 | Genera los DOS (2) ESCRITOS CORTOS, SOBRIOS Y ANTI-MULTA (Arial 13 pt real, 3 páginas exactas, número inferior centra... |  |
| `construir_2_incidentes_gemelos_dos_cuadernos_10110331.py` | OK | 2026-11-28 03:46 | Construye en formato DOBLE (PDF A4 escala de grises < 9.0 MB + WORD .DOCX editable), CADA UNO CON |  |
| `construir_3_denuncias_y_pruebas_magistratura_j4_trabajo.py` | OK | 2026-11-28 02:59 | Construye las 3 DENUNCIAS DISCIPLINARIAS AUTÓNOMAS Y SEPARADAS CON TODAS SUS PRUEBAS |  |
| `construir_3_incidentes_cortos_ganadero_indefension_personeria_03dic2026.py` | OK | 2026-12-03 07:17 | Genera los TRES (3) INCIDENTES CORTOS TIPO RESUMEN (Arial 13 pt real, número de página inferior centrado, A4 B/N): |  |
| `construir_3_paquetes_virtuales_firmados.py` | OK | 2026-11-26 11:45 | Construye para REVISIÓN PREVIA DEL DR. TAPIA (sin enviar aún) los 3 paquetes virtuales completos: |  |
| `construir_4_denuncias_magistratura_separadas_por_delito.py` | OK | 2026-11-27 21:04 | Genera las 4 DENUNCIAS DISCIPLINARIAS AUTÓNOMAS Y SEPARADAS (intuitu personae, |  |
| `construir_4_incidentes_cortos_no_apremio_pedro_sara_03dic2026.py` | OK | 2026-12-03 07:13 | Genera los CUATRO (4) INCIDENTES CORTOS TIPO RESUMEN (Arial 13 pt, número de página inferior centrado, A4 B/N): |  |
| `construir_6_memoriales_saneamiento_av223_laborales.py` | OK | 2026-12-02 15:08 | Genera los SEIS (6) MEMORIALES INDIVIDUALES DE SANEAMIENTO PROCESAL POR VICIOS DE ORIGEN Y OMISIONES, |  |
| `construir_aclaraciones_disculpas_subsanaciones_j8_j13_j11_03dic2026.py` | OK | 2026-12-03 02:59 | Compila los CINCO (5) MEMORIALES A4 B/N (firmados < 2 MB para SIREJ-WEB + limpios en Carpeta Roja + DOCX + MD): |  |
| `construir_denuncia_betty_auto1126.py` | OK | 2026-11-26 16:06 | Denuncia disciplinaria autónoma e individual (Ley N° 025, Art. 187 num. 5) contra la |  |
| `construir_incidente_saneamiento_personeria_bga_bisa_03dic2026.py` | OK | 2026-12-03 02:40 | Genera el paquete forense integral (3 piezas coordinadas) del: |  |
| `construir_incidentes_nulidad_cuaderno_paralelo_ganadero_10147359.py` | OK | 2026-12-01 11:32 | Genera el paquete completo de Incidentes de Nulidad por «Cuaderno Procesal Paralelo», |  |
| `construir_incidentes_nulidad_cuaderno_paralelo_sarah_10169733.py` | OK | 2026-12-01 22:44 | Genera el paquete cripto-forense DEFINITIVO (estándar 01/12/2026 espejo de Carla 10209417) |  |
| `construir_lucia_y_yoselin_sala_civil_2.py` | OK | 2026-11-27 13:31 | Construye los 2 paquetes autónomos adicionales contra la mutilación de obrados del Juzgado 7° Civil |  |
| `construir_memoriales_I_y_II_manipulacion_y_querella_28nov.py` | OK | 2026-11-28 04:45 | Genera y exporta en formato forense A4 (PDF blanco/negro/escala de grises < 9.0 MB + Word .docx editable), |  |
| `construir_paquete_magistratura_detallado_y_bisa_24h.py` | OK | 2026-11-26 23:26 | Genera: |  |
| `construir_y_enviar_6_sirej_cns_pedro_sarah_03dic2026.py` | OK | 2026-12-03 09:43 | 1. Compila los SEIS (6) escritos definitivos en Arial 13 pt (firmados con 3 firmas nítidas optimizadas + |  |
| `consultor_chuquisaca.py` | OK | 2026-12-01 19:09 | Consultor Directo de SIREJ Chuquisaca (ojsirejch.oj.gob.bo:8012). | --nurej --descargar --html |
| `enviar_4_saneamientos_personeria_bga_bisa_03dic2026.py` | OK | 2026-12-03 02:42 | Ejecuta SECUENCIALMENTE (UNO POR UNO, cero simultaneidad, cero clic en WEBSI) el envío en SIREJ React |  |
| `enviar_5_aclaraciones_y_subsanaciones_03dic2026.py` | OK | 2026-12-03 03:01 | Envía SECUENCIALMENTE por SIREJ-WEB (cero clics WEBSI) los 5 memoriales compilados hoy: |  |
| `enviar_6_saneamientos_av223_e_imprimir_recibos.py` | OK | 2026-12-02 15:07 | Ejecuta SECUENCIALMENTE (UNO POR UNO, cero simultaneidad, cero clic en WEBSI) el envío en SIREJ React |  |
| `generar_audio_ava_abogada_familia_03dic2026.py` | OK | 2026-12-03 04:20 | Generador del Informe Jurídico Integral y Audio Amplio de AVA (como abogada del Dr. Ignacio) |  |
| `generar_audio_dra_ava_saavedra_continuo_03dic2026.py` | OK | 2026-12-03 05:33 | Informe Jurídico Completo y Audio Continuo, Humano y Uniforme de la Dra. Ava Saavedra Gonzales |  |
| `generar_informe_y_audio_papas_03dic2026.py` | OK | 2026-12-03 03:26 | Genera: |  |
| `generar_y_subir_18_apersonamientos_bloqueados_a4.py` | OK | 2026-11-26 23:18 | 1) Genera en formato forense estricto A4 (210 x 297 mm, 5,0 cm margen superior libre en Pág. 1, 3,0 cm laterales/infe... | --generar --subir |
| `gestor_sirej.py` | OK | 2026-12-01 12:07 | CREATE TABLE IF NOT EXISTS procesos ( | --login --sincronizar --solo-memoria --solo-escanear --autorizado --auditar-actuados --nurej --todos-habilitados |
| `guardia_acceso_sirej.py` | OK | 2026-11-30 18:00 | guardia_acceso_sirej.py — Candado Maestro de Autobloqueo y Salida de Sesiones SIREJ. | --bloquear --habilitar --estado |
| `memoria_modelos_db.py` | OK | 2026-12-04 04:10 | Memoria Compartida Multi-Modelo y Enrutador de Cerebros Federados (SQLite). | --frente --dividir-cerebros --estado-cerebros --guardar-json --buscar --ver-id --ultimos --sincronizar-md |
| `orquestador_sirej_total.py` | OK | 2026-11-30 17:59 | orquestador_sirej_total.py — Arquitecto de Automatización Legal Forense en macOS M1 (SIREJ React) | --modo --solo-bloqueados --autorizado |
| `preparar_anexos_qr.py` | OK | 2026-11-26 09:06 | Ensambla automáticamente en ~/CONSORCIO_SIREJ_MASTER/00_ANEXOS_QR/: |  |
| `puente_vivo_sirej_admin.py` | OK | 2026-11-30 17:59 |  |  |
| `servidor_mcp_consorcio.py` | OK | 2026-11-28 07:40 | Audita un archivo PDF: total de paginas, metadatos y deteccion de paginas sin capa de texto o en blanco. |  |
| `sirej_editor_10110331.py` | OK | 2026-11-30 17:59 | AUTOMATIZADOR DEL EDITOR DE SIREJ WEB + GENERADOR OFICIO + PAQUETE WHATSAPP |  |
| `sirej_sincronizador_actuados.py` | OK | 2026-11-30 17:59 | sirej_sincronizador_actuados.py — Módulo Integrado de Interceptación XHR, | --nurej --todos-habilitados --dry-run --ejecutar --autorizado --descargar-pdfs --incluir-cedulas-websi --pestana-nueva |
| `subir_3_restantes_sirej.py` | OK | 2026-11-26 12:46 | Completa los 3 envíos restantes (5/7, 6/7 y 7/7) sin repetir los 4 ya ingresados |  |
| `subir_7_paquetes_autorizados_sirej.py` | OK | 2026-11-30 17:59 | Ejecuta la subida electrónica autorizada por el Dr. Ignacio Pastor Tapia Vargas en SIREJ React |  |
| `subir_carla_por_archivo_sala_social_18168005.py` | OK | 2026-11-26 21:47 | Ejecuta la misma jugada maestra verificada con el Dr. Ignacio Pastor Tapia Vargas para CARLA VALERIA LOAYZA REYES ORT... |  |
| `subir_sara_directo_sala_social_18168005.py` | OK | 2026-11-26 21:02 | Secuencia exacta verificada con el Dr. Ignacio Pastor Tapia Vargas: |  |
| `subir_sara_plataforma_causa_nueva_sala_social.py` | OK | 2026-11-26 20:46 | Sube por #full-width-tab-5 (PLATAFORMA -> Presentar Causa Nueva MARCADO -> Chuquisaca -> 18020001 PLATAFORMA - SUCRE) |  |
| `subir_sara_por_archivo_sala_social_18168005.py` | OK | 2026-11-26 21:14 | Ejecuta la vía directa indicada por el Dr. Ignacio Pastor Tapia Vargas ("a sala por archivo"): |  |
| `unificador_maestro_sha256.py` | OK | 2026-11-28 19:14 | UNIFICADOR Y DEDUPLICADOR FORENSE MAESTRO SHA-256 (CONSORCIO_SIREJ_MASTER) | --dry-run --ejecutar --incluir-mac |
