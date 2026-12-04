# ARQUITECTURA DE CARPETAS Y REGLAS DE CUARENTENA EN GOOGLE DRIVE
**Proyecto:** Unificación `Escritorio` + `CONSORCIO_SIREJ_MASTER` + Espejo Vivo SIREJ React
**Jurisdicción:** Sucre, Chuquisaca — Estado Plurinacional de Bolivia
**Fecha de Diseño:** 28 de noviembre de 2026

## 1. Raíz Única en Google Drive (`Mi unidad/00_CONSORCIO_BOVEDA_MAESTRA/`)

Toda la documentación dispersa en el Escritorio (`MARCELA VARGAS LABORAL Y PENAL`, `PARA IMPRIMIR LOS DOCUMENTOS`, `descargas whatsapp`, carpetas antiguas) y los activos documentales de `CONSORCIO_SIREJ_MASTER` convergen en **una sola carpeta maestra** en Google Drive con 8 bloques numerados del `00` al `99` (el código Python y `.env` jamás suben aquí; viven en Git privado + Mac local):

```text
00_CONSORCIO_BOVEDA_MAESTRA/
│
├── 00_GOBERNANZA_E_INSUMOS_COMUNES/
│   ├── 01_BOVEDA_CORPORATIVA_QR/          # SEPREC vigente, NIT, Poderes SINPLU/DIRNOPLU (224/2026, 186/2026), RPA 5571820JCSG
│   ├── 02_FIRMAS_Y_SELLOS_OFICIALES/      # Firmas limpias autorizadas y certificados públicos ADSIB/Jacobitus (NUNCA claves privadas .p12)
│   ├── 03_PLANTILLAS_Y_REGLAS_FORENSES/   # GEMINI.md, esquema_auditoria_legal.json, formatos Hoja Oficio y A4
│   ├── 04_TABLERO_Y_BASE_SINCRONIZADA/    # Espejo diario de cerebro_sirej.db, REPORTE_SEMAFORO_SIREJ.csv, CADENA_CUSTODIA_SHA256.csv
│   └── 05_PRECEDENTES_Y_JURISPRUDENCIA/   # AV 131/2026, AV 157/2026, AV 674/2026, SCP 0140/2019-S2, SCP 0114/2025-S2, leyes vigentes
│
├── 01_FUERO_CIVIL_Y_BANCARIO/
│   ├── J07_CIVIL_SUCRE/
│   │   ├── 10147359__Banco_Ganadero_Ejecutivo/
│   │   ├── 10191502__Valentina_Gonzales_Base_SRL/
│   │   ├── 10191502-1__Valentina_Gonzales_Cautelar/
│   │   └── 10191502-2__Valentina_Gonzales_SRL/
│   ├── J08_CIVIL_SUCRE/
│   │   ├── 10171640__Franklin_Rojas_Pokonas/
│   │   ├── 1070782__Conde_Pacheco_Pokonas_1_Tercio/
│   │   └── 10199786__Franklin_Rojas3_Pokonas/
│   ├── J11_CIVIL_SUCRE/
│   │   ├── 10137921__Banco_BISA_Acumulacion/
│   │   └── 10208118__Desalojo_Pokonas_Santiestevez/
│   ├── J13_CIVIL_SUCRE/
│   │   ├── 10171639__Franklin_Rojas_La_Florida/
│   │   └── 10215380__Cobro_Civil_Loayza_SRL/
│   ├── J14_CIVIL_SUCRE/
│   │   ├── 10137920__Banco_BISA_Principal_Fideicomiso/
│   │   ├── 10151264__Banco_Ganadero_Tarjetas/
│   │   ├── 10172582__Lisandro_Camacho_Principal/
│   │   ├── 10172582-1__Lisandro_Camacho_Incidente/
│   │   └── 10122780__Hoffmann_Terceria_USD90000/
│   └── SALA_CIVIL_2_TDJ/                  # Vistas e índices espejo de alzadas activas (10147359, 10137920, 10122780)
│
├── 02_FUERO_LABORAL_Y_COACTIVO_SOCIAL/
│   ├── J01_TRABAJO_SUCRE/
│   │   ├── 10170309__Daniela_Paniagua_SRL/
│   │   └── 10170497__Alejandra_Garcia_SRL/
│   ├── J03_TRABAJO_SUCRE/
│   │   ├── 10140091__CNS_Coactivo_1_AV131/
│   │   ├── 10156331__CNS_Coactivo_2/
│   │   ├── 10169732__Cecilia_Garcia_SRL/
│   │   ├── 10169733__Sarah_Loayza_SRL/
│   │   ├── 10170321__Yovana_Yucra_SRL/
│   │   ├── 10170325__Blanca_Soliz_SRL/
│   │   ├── 10170498__Nohelia_Nunez_SRL/
│   │   ├── 10172236__Pedro_Chavez_Principal_SRL/
│   │   └── 10209417__Carla_Loayza_SRL/
│   ├── J04_TRABAJO_SUCRE/
│   │   ├── 10110331__Marcela_Vargas_Causa_30_21_SRL/
│   │   ├── 10170320__Elizabeth_Barrios_SRL/
│   │   ├── 10170328__Fernanda_Salazar_SRL/
│   │   └── 10172234__Milton_Chavez_SRL/
│   └── SALA_SOCIAL_1_TDJ/
│       └── 10172230__Pedro_Chavez_Compulsa_Auditoria/   # SOLO AUDITORÍA (NO APERSONAR)
│
├── 03_FUERO_FAMILIA/
│   └── J03_FAMILIA_SUCRE/
│       └── 10121458__Incidente_Honorarios_Palacios/
│
├── 04_MAGISTRATURA_Y_DISCIPLINARIO_LEY025/
│   ├── JD01_CHUQUISACA/
│   │   ├── 10214583__Sala_Disciplinaria_Exp_45_2026/
│   │   ├── 10216301__Denuncia_J3_Laboral_Subsanacion/
│   │   └── 10216352__Denuncia_Sarah_J3_Laboral/
│   ├── JD02_CHUQUISACA/
│   │   ├── 10212822__Denuncia_J3_Laboral_Conexo/
│   │   ├── 10215025__Denuncia_J3_Laboral_TD_39_2026/
│   │   ├── 10215137__Denuncia_J7_Civil_TD_40_2026/
│   │   └── 10216299__Denuncia_J3_Laboral_Falta_Gravisima/
│   └── CONTROL_Y_FISCALIZACION_NUEVAS/    # Denuncias J4 Trabajo (28/11/2026) y remisiones Art. 17.IV Ley 025 hasta asignación de NUREJ
│
├── 05_FUERO_CONSTITUCIONAL_Y_PENAL_MP/
│   ├── SALA_CONSTITUCIONAL_CHUQUISACA/
│   │   └── 102200842__Accion_Libertad_Res_36_2026/
│   └── FISCALIA_Y_JUZGADOS_PENALES_JL/
│       ├── CUD_101102012300920__Marcela_Penal_Principal/
│       ├── CUD_101102012600364__Marcela_Penal_Prueba_Trasladada/
│       ├── CUD_101102012600430__Ganadero_Penal_Liquidacion/
│       ├── CUD_110101022600029__Marcela_Conexo_Penal/
│       ├── CUD_110101022600186__Jaylin_Nicolas_Sentencia_Penal_2/
│       ├── NUREJ_11010150187335__Penal_Conexo_Marcela_Palacios/
│       ├── NUREJ_50133091__Nayeli_Huarachi_Penal/
│       └── QUERELLA_CREDIOFF_POKONAS__Banca_Clandestina_Estelionato/
│
├── 06_BANDEJAS_OPERATIVAS_FLUJO_DIARIO/
│   ├── 01_ENTRADA_BRUTA_POR_CLASIFICAR/   # Único buzón donde caen fotos de WhatsApp, escaneos nuevos o descargas sueltas
│   ├── 02_POR_FIRMAR_REVISION_HUMANA/     # Salida limpia de borradores generados para visto bueno o Jacobitus
│   ├── 03_FIRMADOS_LISTOS_ENVIO_SIREJ/    # PDFs <= 9.8 MB listos para subir (respetando semáforo Verde/Amarillo/Rojo)
│   └── 04_LISTOS_PARA_IMPRIMIR_VENTANILLA/# Solo PDFs finales limpios con boletas/timbres (sin JSON ni PNG sueltos)
│
└── 99_CUARENTENA_Y_DEPURACION_FORENSE/
    ├── 99A_NOMBRES_IMPROPIOS_BLOQUEO_ABSOLUTO/ # Archivos con nombres informales/ofensivos (prohibido tocar plataformas judiciales)
    ├── 99B_DUPLICADOS_EXACTOS_SHA256/          # Copias repetidas (1), (2), clones de carpetas antes de purga verificada
    ├── 99C_DESCONOCIDOS_O_NUREJ_BLANCO/        # Autos/decretos truncados ("NUREJ 10", sin número o infiltrados de otro proceso)
    ├── 99D_NUREJ_CLONADOS_SOLO_EVIDENCIA/      # Ej. 1010169733 (alterado Sarah) — congelados como prueba penal/disciplinaria
    └── 99E_ENLACES_ROTOS_Y_RESIDUOS_TECNICOS/  # Symlinks huérfanos, _tmp_imgs, .DS_Store, capturas auxiliares fuera de lugar
```

---

## 2. Anatomía Interna Obligatoria de Cada Carpeta de Caso (`<NUREJ>__<Actor_Materia>`)

Todo expediente —sea civil, bancario, laboral, familiar, disciplinario o penal— tiene **exactamente las mismas 7 subcarpetas internas**. Así tanto tú como `agy-api`, NotebookLM o tus scripts encuentran cualquier pieza en menos de 3 segundos:

```text
<NUREJ_O_CUD>__<Etiqueta_Limpia>/
├── 01_EXPEDIENTE_SIREJ_VIVO/       # PDFs de carátula, partes, actuados, docs externos, casillero y JSON XHR + SHA-256
├── 02_AUTOS_DECRETOS_Y_CEDULAS/    # Resoluciones judiciales, Autos de Vista y notificaciones ordenadas cronológicamente
├── 03_PRUEBAS_BOLETAS_Y_QR/        # Certificados SEPREC/SINPLU/DDRR con QR, pericias, timbres DAF, depósitos CDJ y boletas
├── 04_MEMORIALES_EDITABLES_DOCX/   # Versiones Word (.docx) y textos limpios sin cite para edición
├── 05_PRESENTADOS_Y_CARGOS_OFICIALES/ # Ejemplar PDF exacto presentado + Boleta/Cargo SIREJ o sello físico con hora
├── 06_ALZADA_COMPULSA_Y_CONEXOS/   # Testimonios de apelación, cuadernos de Sala y cruces de prueba trasladada
└── 07_DICTAMENES_IA_Y_PLAZOS/      # Reportes JSON/MD de agy-api, cómputo de plazos (Arts. 90-94 CPC) y alertas vigentes
```

---

## 3. Estándar Único de Nombres de Archivo (Cero Espacios Sueltos y Orden Cronológico Automático)

Para que ningún archivo vuelva a perderse ni subirse por error con un nombre informal, todo documento dentro de la bóveda sigue esta plantilla:

`AAAAMMDD__NUREJ-<CODIGO>__<TIPO>__<DESCRIPCION_CORTA>__<ESTADO_O_CARGO>.<ext>`

- **Prefijo de fecha (`AAAAMMDD`):** Usa la fecha real del acto judicial o de presentación (`20261128`). Si no consta en el documento, usa `00000000`.
- **Código de causa (`NUREJ-10110331` o `CUD-101102012300920`):** Impide que un archivo se infiltre silenciosamente en otro expediente (como ocurrió en tu Drive con decretos en blanco dentro de `marcela `).
- **Tipos canónicos (`<TIPO>`):**
  - `EXP-SIREJ` (captura/descarga íntegra del sistema)
  - `AUTO` / `DECRETO` / `SENTENCIA` / `AV` (resoluciones judiciales)
  - `CEDULA` (notificación electrónica o física)
  - `PRUEBA-QR` / `BOLETA-DAF` / `CDJ` / `TESTIMONIO` (respaldo probatorio y recaudos)
  - `MEM-BORRADOR` / `MEM-FIRMADO` (escritos antes de subir)
  - `CARGO-SIREJ-<NUMERO>` / `CARGO-FISICO` (constancia inmutable de presentación)
  - `AUDITORIA-IA` (dictamen generado por `agy-api` o Gemini)
- **Ejemplos reales listos:**
  - `20261124__NUREJ-10110331__CARGO-SIREJ-18597483__Ingreso_Sala_Social_1_F4_D97__VERIFICADO.pdf`
  - `20261128__NUREJ-10110331__MEM-FIRMADO__Incidente_Manipulacion_Informatica_Sala_Social_1__A4_4.49MB.pdf`
  - `20261106__NUREJ-10147359__PRUEBA-QR__Certificado_SEPREC_1199780_QR-9W29XVMAN6__ORIGINAL.pdf`

---

## 4. Reglas Automáticas de Cuarentena y Blindaje Forense (5 Filtros Antes de Entrar a la Bóveda)

Ningún archivo proveniente del Escritorio o de descargas antiguas entra directo a las carpetas `01` a `05` sin pasar por estas 5 reglas automáticas:

1. **Filtro Léxico Forense (`-> 99A_NOMBRES_IMPROPIOS_BLOQUEO_ABSOLUTO`):**
   Cualquier archivo cuyo nombre contenga insultos, jerga coloquial, expresiones personales o rótulos informales (`"sin titulo"`, `"copia de"`, capturas crudas de celular o los 4 PDFs antiguos detectados en `escritorio antiguo`) queda retenido automáticamente en `99A` y bloqueado por código para subir a SIREJ o Justicia Libre. Si su contenido interno sirve como prueba, se extrae limpio, se verifica y se renombra bajo el estándar oficial.
2. **Filtro Criptográfico Anti-Clones (`-> 99B_DUPLICADOS_EXACTOS_SHA256`):**
   Se calcula el hash `SHA-256` de cada archivo. Si dos o más archivos son idénticos byte por byte (como las 118 descargas repetidas `(1)` a `(5)` y las dos carpetas `marcela ` clonadas en Drive), solo entra **un ejemplar canónico** a la carpeta del NUREJ; los repetidos pasan a `99B` con un registro CSV de trazabilidad antes de borrarlos definitivamente.
3. **Filtro de Pertenencia y Foliación (`-> 99C_DESCONOCIDOS_O_NUREJ_BLANCO`):**
   Si el texto o PDF tiene `NUREJ` en blanco, truncado (`NUREJ 10`), o menciona fojas/partes que contradicen la carátula de la carpeta donde estaba guardado, no contamina el expediente: pasa a `99C` para clasificar si es prueba de nulidad/manipulación informática (Juzgado 3° o 4° Laboral) o si pertenece a otra causa.
4. **Filtro de NUREJs Alterados o Prohibidos (`-> 99D_NUREJ_CLONADOS_SOLO_EVIDENCIA`):**
   Los códigos marcados en `NO_APERSONAR` (como `1010169733`) quedan aislados con candado de **solo evidencia** para denuncias en Magistratura o Fiscalía, impidiendo que cualquier script genere o suba apersonamientos allí por accidente.
5. **Filtro de Peso, Enlaces Simbólicos y Basura Técnica (`-> 99E_ENLACES_ROTOS_Y_RESIDUOS_TECNICOS`):**
   - Los `symlinks` del Escritorio (que Google Drive no sincroniza bien) se resuelven copiando el archivo real una sola vez si no existe ya por `SHA-256`, y los enlaces rotos se documentan en `99E`.
   - Carpetas temporales (`_tmp_imgs`, `_preview_inspect`, `__pycache__`, `.DS_Store`) quedan excluidas de la bóveda legal.
   - Ningún PDF entra a `06_BANDEJAS_OPERATIVAS_FLUJO_DIARIO/03_FIRMADOS_LISTOS_ENVIO_SIREJ/` si supera `9,8 MB` o carece de su registro previo de control.
