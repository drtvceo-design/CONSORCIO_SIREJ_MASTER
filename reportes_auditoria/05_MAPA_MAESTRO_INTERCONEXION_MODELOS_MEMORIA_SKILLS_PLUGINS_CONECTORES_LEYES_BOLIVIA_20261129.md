# REPORTE 05 — MAPA MAESTRO DE INTERCONEXIÓN MULTI-MODELO, MEMORIA COMPARTIDA, SKILLS, PLUGINS, CONECTORES Y BIBLIOTECA DE LEYES DE BOLIVIA
- **Fecha de consolidación:** `2026-11-29 13:09:00 -0400` | **Hub Unificado (enlaces simbólicos, cero duplicación):** `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/00_ECOSISTEMA_UNIFICADO_INTERCONEXION`
- **Totales verificados:** `30` plugins globales + `1` plugin de workspace (`53` subagentes nativos + `10` especialistas maestros + `15` workflows) | `8` skills globales + `168` skills de plugins | `6` conectores OAuth2 Google Workspace | `16` servidores MCP | **`93` textos legales en `10` ejes de Leyes y Códigos de Bolivia** | `47` nodos Google Colab / Google Docs / NotebookLM.

## 1. CAPA DE INTERCONEXIÓN COHERENTE DE MODELOS Y MEMORIA COMPARTIDA
- **Fuente Única de Verdad (SQLite):** `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/cerebro_sirej.db` (tabla `memoria_compartida_modelos` vía `memoria_modelos_db.py`)
- **Espejos Legibles Multi-Modelo:** `MEMORIA_COMPARTIDA_MODELOS.md` + `MEMORIA_ESTADO_ACTUAL.md` + `00_ECOSISTEMA_UNIFICADO_INTERCONEXION/`
- **Modelos y Entornos Conectados:** Antigravity (`53` subagentes nativos), Gemini, Claude, Google Colab (`.ipynb`), NotebookLM (`metadatos_notebooklm_orlando_palacios.json` + `00_CONECTOR_APPLE_TECHNOLOGY_DRIVE_NOTEBOOKLM_COLAB.ipynb`), Google Docs (`Plugin_Google_Docs_Despacho_Forense` + `.gdoc`) y Voz Neuronal AVA.

## 2. ENLACES SIMBÓLICOS VERIFICADOS DEL HUB (`00_ECOSISTEMA_UNIFICADO_INTERCONEXION/`)
| Nodo del Hub | Estado | Destino Real Inmutable |
| :--- | :-: | :--- |
| `01_BIBLIOTECA_LEYES_Y_CODIGOS_BOLIVIA` | OK | `/Users/kuchimac/.gemini/antigravity/scratch/00_PROYECTOS_POR_NUREJ/02_CUENTA_DELATAPIAEMIR_LABORALES_Y_SOCIAL/00_BIBLIOTECA_UNIFICADA_CODIGOS_LEYES_BOLIVIA_Y_RWA_SEPREC` |
| `02_CENTRAL_SKILLS_PLUGINS_CONECTORES` | OK | `/Users/kuchimac/.gemini/antigravity/scratch/00_CENTRAL_SKILLS_PLUGINS_Y_CONECTORES` |
| `03_GOOGLE_COLAB_CUADERNOS_UNIFICADOS` | OK | `/Users/kuchimac/.gemini/antigravity/scratch/00_CUADERNOS_UNIFICADOS_CONSORCIO` |
| `04_DESPACHO_JURIDICO_COLAB_LOCAL` | OK | `/Users/kuchimac/.gemini/antigravity/scratch/Despacho_Juridico_Colab` |
| `05_NOTEBOOKLM_ORLANDO_METADATOS` | OK | `/Users/kuchimac/.gemini/antigravity/scratch/Orlando_Palacios/04_Metadatos_y_Asociacion_NotebookLM_Drive` |
| `06_PLUGIN_GOOGLE_DOCS_FORENSE` | OK | `/Users/kuchimac/.gemini/antigravity/scratch/00_CASOS_ORGANIZADOS_POR_RECURSOS/Plugin_Google_Docs_Despacho_Forense` |
| `07_DRIVE_COLAB_NOTEBOOKS_DRTVCEO` | OK | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks` |
| `08_DRIVE_BOVEDA_MAESTRA_DRTVCEO` | OK | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/🏛️ 00_CONSORCIO_BOVEDA_MAESTRA` |
| `09_DRIVE_UNIFICADO_3_CUENTAS` | OK | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drignaciodelatv@gmail.com/Mi unidad/00_CONSORCIO_UNIFICADO_3_CUENTAS` |
| `10_DRIVE_PUENTE_GOOGLE_ONE_EMIR` | OK | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-delatapiaemir@gmail.com/Mi unidad/00_PUENTE_GOOGLE_ONE_COMPARTIDO` |
| `11_DRIVE_PUENTE_TRIPLE_CUENTA` | OK | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/00_PUENTE_TRIPLE_CUENTA_CONSORCIO` |

## 3. INVENTARIO DE PLUGINS, SKILLS Y CONECTORES ACTIVOS (SIN EXPONER SECRETOS)
- **Plugins Globales (`30`):** `boveda-saga-kuchiuya-multicuenta`, `canva`, `carla-loayza-efecto-diferido-multa-segunda-instancia-juzgado3`, `chrome-devtools-plugin`, `context7`, `data-agent-kit-plugin`, `destrabador-alzadas-dossier-a4`, `ecosistema-digital-panacea`, `figma`, `firebase`, `frente-banco-ganadero-juzgado7`, `frente-marcela-vargas-juzgado4-laboral-penal`, `gcalendar`, `gdocs`, `gdrive`, `gemini-api`, `gmail`, `google-antigravity-sdk`, `gsheets`, `gslides`, `juzgado3-supremacia-comercio-ley025-antipreclusion`, `mobbin`, `organizador-recursos-procesales`, `perfil-legal-es`, `recopilador-documental-forense`, `robotics`, `stripe`, `wordpress`, `zapier`, `zoho-crm-plugin`
- **Plugins del Workspace (`1`):** `agentes-especializados-por-nurej`
- **Skills Globales (`8`):** `automatizador-control-nurej-enviados-pendientes`, `central-correos-consorcio-gmail`, `edicion-word-pages-memoriales-a4-oficio`, `investigacion-biomedica-bioestadistica`, `magistratura-ley025-procesos-disciplinarios-jurisdiccion`, `narrativa-juridica`, `pericia-medico-legal-bolivia`, `ubicador-documentos-impresion-directa`
- **Conectores Google Workspace OAuth2 (`6`):** `gdrive`, `gdocs`, `gsheets`, `gslides`, `gmail`, `gcalendar`
- **Servidores MCP (`16`):** `context7_context7`, `courtroom5`, `data-agent-kit-plugin_dak-bigquery`, `data-agent-kit-plugin_dak-composer`, `data-agent-kit-plugin_dak-data-agent-kit`, `data-agent-kit-plugin_dak-dataflow`, `data-agent-kit-plugin_dak-dataform`, `data-agent-kit-plugin_dak-gcs`, `data-agent-kit-plugin_dak-kc`, `data-agent-kit-plugin_dak-notebook`, `gemini-api_gemini-api-docs`, `gopls-mcp-server`, `hostinger-billing`, `hostinger-dns`, `hostinger-domains`, `legalzoom`

## 4. BIBLIOTECA UNIFICADA DE LEYES Y CÓDIGOS DE BOLIVIA (`93` DOCUMENTOS EN `10` EJES)
> **Alerta Normativa Obligatoria:** Distinguir siempre **Ley N° 1670 de 31/10/1995 (BCB)** de **Ley N° 1670 de 05/11/2025 (Suspensión de Embargos/Remates VIS y Diferimiento, D.S. 5484)**.

### 00_EXTENSION_WORD_PAGES_A4_OFICIO (`1` piezas)
- `SKILL.md` (`5.2 KB` · OK)

### 01_Constitucion_y_Procesal_Constitucional (`8` piezas)
- `01_Constitucion_Politica_del_Estado_2009_Texto_A.pdf` (`385.7 KB` · OK)
- `02_Constitucion_Politica_del_Estado_2009_Texto_B.pdf` (`610.8 KB` · OK)
- `03_Ley_027_Tribunal_Constitucional_Plurinacional.pdf` (`0.0 KB` · ROTO)
- `04_Ley_254_Codigo_Procesal_Constitucional.pdf` (`0.0 KB` · ROTO)
- `05_Ley_1104_Creacion_Salas_Constitucionales_2018.pdf` (`0.0 KB` · ROTO)
- `06_Ley_929_Modificacion_Ley_025_y_Ley_027_2017.pdf` (`0.0 KB` · ROTO)
- `07_DS_5675_2026_Organizacion_del_Organo_Ejecutivo_Gaceta.pdf` (`2242.0 KB` · OK)
- `08_Pruebas_Sala_Constitucional_Proceso_Trabajo.docx` (`0.0 KB` · ROTO)

### 02_Civil_Procesal_Civil_y_Remates (`14` piezas)
- `01_DL_12760_Codigo_Civil_Boliviano_Texto_Oficial.pdf` (`710.0 KB` · OK)
- `02_Codigo_Civil_Bolivia_Compilado_Leyes_Bolivia.pdf` (`0.0 KB` · ROTO)
- `03_Codigo_Civil_Bolivia_Edicion_14284.pdf` (`47.9 KB` · OK)
- `04_Codigo_Civil_Libro_I_Personas_y_Domicilio.pdf` (`1681.2 KB` · OK)
- `05_Ley_439_Codigo_Procesal_Civil_2013_Arts_416_428_Remates.pdf` (`0.0 KB` · ROTO)
- `06_Ley_439_Codigo_Procesal_Civil_Edicion_Carpeta_Madre.pdf` (`484.6 KB` · OK)
- `07_Ley_483_Ley_del_Notariado_Plurinacional_2014_TSJ.pdf` (`267.0 KB` · OK)
- `08_Estudio_Avaluo_Judicial_y_Ejecucion_Inmobiliaria_Bolivia.pdf` (`850.9 KB` · OK)
- `09_Estudio_Impugnacion_Remate_Judicial_Precio_Vil_y_Fraude_Bancario.pdf` (`89.0 KB` · OK)
- `10_Doctrina_Remate_Precio_Vil_y_Cosa_Juzgada_Aparente.pdf` (`850.7 KB` · OK)
- `11_Auto_de_Vista_324_2026_Sala_Civil_Segunda_Chuquisaca.pdf` (`3025.8 KB` · OK)
- `12_Auto_de_Vista_579_2026_Sala_Civil_Segunda_Chuquisaca.pdf` (`0.0 KB` · ROTO)
- `13_Auto_de_Vista_SCCI_618_2026_Sala_Civil_Segunda_Chuquisaca.pdf` (`8165.3 KB` · OK)
- `14_Derecho_Comparado_Ley_30229_Remates_Judiciales_Electronicos.pdf` (`18.8 KB` · OK)

### 03_Banca_ASFI_Ley393_VIS_y_Deudas (`15` piezas)
- `01_Ley_393_Servicios_Financieros_Texto_Completo_A.pdf` (`0.0 KB` · ROTO)
- `02_Ley_393_Servicios_Financieros_Texto_Completo_B.pdf` (`636.0 KB` · OK)
- `03_DS_1842_2013_Regimen_Tasas_de_Interes_Vivienda_Interes_Social_VIS.pdf` (`122.4 KB` · OK)
- `04_Ley_1670_05_Nov_2025_Suspension_Embargos_Remates_VIS_y_Diferimiento_ASFI.pdf` (`81.6 KB` · OK)
- `05_DS_5484_05_Nov_2025_Reglamento_Ley_1670_Diferimiento_y_Alivio_VIS.pdf` (`90.0 KB` · OK)
- `06_Ley_1670_1995_Ley_del_Banco_Central_de_Bolivia_BCB.pdf` (`103.2 KB` · OK)
- `07_DS_5384_07_May_2025_Reglamento_Empresas_Tecnologia_Financiera_ETF_PSAV.pdf` (`29.0 KB` · OK)
- `08_ASFI_2025_Informe_Oficial_ETF_Sandbox_y_Activos_Tokenizados.pdf` (`735.0 KB` · OK)
- `09_BCB_RD_082_2024_Comunicado_Oficial_Habilitacion_Activos_Virtuales.pdf` (`177.7 KB` · OK)
- `10_Analisis_Juridico_Ley_393_y_Procedimiento.pdf` (`0.0 KB` · ROTO)
- `11_Ley_393_Obligatoriedad_y_Cumplimiento_Regulatorio.pdf` (`0.0 KB` · ROTO)
- `12_Jurisprudencia_Bancaria_Boliviana_Cumplimiento_Obligatorio.docx` (`0.0 KB` · ROTO)
- `13_Estudio_Ley_Diferimiento_de_Creditos_Beneficios_2026.docx` (`6083.5 KB` · OK)
- `14_Reclamo_ODECO_ASFI_Anatocismo_y_Ley_1670.pdf` (`90.9 KB` · OK)
- `15_Informe_y_Reclamos_ASFI_Prueba_Documental_Ganadero.pdf` (`74.4 KB` · OK)

### 04_Comercio_SEPREC_Tributario_y_RWA (`15` piezas)
- `01_DL_14379_Codigo_de_Comercio_Bolivia_Texto_Completo.pdf` (`0.0 KB` · ROTO)
- `02_MDPyEP_Compendio_SEPREC_Ley_1398_y_Desarrollo_Productivo.pdf` (`23528.4 KB` · OK)
- `03_Fideicomiso_Mercantil_y_Real_de_a_8_RWA_Bolivia.pdf` (`20521.8 KB` · OK)
- `04_Sinopsis_Corporativa_Real_de_a_8_Tokenizacion.pdf` (`78.7 KB` · OK)
- `05_TRD_Real_de_a_8_Tokenization_Arquitectura_RWA.docx` (`0.0 KB` · ROTO)
- `06_Carta_Activos_Criptograficos_Marco_Bolivia.pdf` (`317.0 KB` · OK)
- `07_Reporte_Internacional_RWA_Tokenization_Key_Trends_2025.pdf` (`24164.2 KB` · OK)
- `08_Modelo_Acta_Constitucion_Asociacion_Accidental_Arts_365_371_CCom.pdf` (`3.1 KB` · OK)
- `09_Defensa_Velo_Societario_Deudas_SRL_Art_195_CCom.pdf` (`0.0 KB` · ROTO)
- `10_CASARED_SRL_Certificado_Renovacion_Matricula_SEPREC_2026_2027.pdf` (`0.0 KB` · ROTO)
- `11_EL_CENTENIAL_SRL_Certificado_Renovacion_Matricula_SEPREC_2026_2027.pdf` (`0.0 KB` · ROTO)
- `12_BOMGO_CLUB_SRL_Certificado_Renovacion_Matricula_SEPREC_2026_2027.pdf` (`0.0 KB` · ROTO)
- `13_SALAR_OPULENCELIQOURS_SRL_Certificado_Renovacion_Matricula_SEPREC_2026_2027.pdf` (`0.0 KB` · ROTO)
- `14_VASER_LIPO_CENTER_SRL_Certificado_Renovacion_Matricula_SEPREC_2026_2027.pdf` (`507.1 KB` · OK)
- `15_Legajo_Prueba_Impersoneria_SEPREC_Caduco_Banco_Ganadero.pdf` (`0.0 KB` · ROTO)

### 05_Laboral_Seguridad_Social_CNS (`5` piezas)
- `01_Ley_General_del_Trabajo_08_Dic_1942.pdf` (`47.8 KB` · OK)
- `02_Reglamento_Interno_Caja_Nacional_de_Salud_CNS.pdf` (`856.4 KB` · OK)
- `03_Auto_de_Vista_139_2026_Sala_Social_y_Administrativa_Chuquisaca.pdf` (`2342.0 KB` · OK)
- `04_DS_5722_22_Sep_2026_Regimen_Pasantias_y_Practicas_Entidades_Publicas.pdf` (`882.8 KB` · OK)
- `05_Certificado_No_Adeudo_AFP_Referencia.pdf` (`4779.6 KB` · OK)

### 06_Penal_Corrupcion_Ley004_y_Magistratura_Ley025 (`10` piezas)
- `01_Codigo_Penal_Boliviano_Actualizado_2019_Ley_1768.pdf` (`9437.6 KB` · OK)
- `02_Codigo_Penal_Bolivia_Edicion_General.pdf` (`534.0 KB` · OK)
- `03_DL_10426_Codigo_Penal_Boliviano_Base_1972.pdf` (`111.1 KB` · OK)
- `04_Ley_1970_Codigo_de_Procedimiento_Penal_1999.pdf` (`623.7 KB` · OK)
- `05_Codigo_Procesal_Penal_Bolivia_Compilado.pdf` (`527.4 KB` · OK)
- `06_Compendio_Codigo_Penal_y_Procedimiento_Penal.pdf` (`1197.6 KB` · OK)
- `07_Ley_025_Ley_del_Organo_Judicial_y_Regimen_Disciplinario_TSJ.pdf` (`852.9 KB` · OK)
- `09_DS_5706_14_Sep_2026_Cero_Corrupcion_y_Seguimiento_Jueces_Art40_aa.pdf` (`1178.2 KB` · OK)
- `10_Biblioteca_CEJAMERICAS_Reforma_Procesal_Penal.pdf` (`265.6 KB` · OK)
- `11_Estudio_Delito_Apropiacion_Indebida_de_Fondos_Financieros_Art363_Quater.pdf` (`87.1 KB` · OK)

### 07_Familia_Ninez_Adulto_Mayor_Discapacidad (`3` piezas)
- `01_Ley_603_Codigo_de_las_Familias_y_del_Proceso_Familiar_2014.pdf` (`1519.3 KB` · OK)
- `02_Ley_548_Codigo_Nina_Nino_y_Adolescente_2014.pdf` (`691.5 KB` · OK)
- `03_Alegato_Terceria_Adulto_Mayor_Ley369_Lucia_Vargas_Sandoval.pdf` (`0.0 KB` · ROTO)

### 08_TIC_Firma_Digital_QR_Ley164_Ley1080 (`5` piezas)
- `01_Ley_164_General_Telecomunicaciones_TIC_y_Firma_Digital_Art78.pdf` (`165.0 KB` · OK)
- `02_Ley_1080_Ciudadania_Digital_2018.pdf` (`1099.4 KB` · OK)
- `03_Ley_483_Notariado_Plurinacional_y_SINPLU_QR.pdf` (`267.0 KB` · OK)
- `04_Ejemplo_Verificacion_QR_SINPLU_DIRNOPLU_Testimonio_168_2026.pdf` (`0.0 KB` · ROTO)
- `05_Ejemplo_Verificacion_QR_SEPREC_Poder_167_2026_Cert_1135597.pdf` (`0.0 KB` · ROTO)

### 09_Descargas_Oficiales_Actualizadas_2026 (`17` piezas)
- `ASFI_2025_Empresas_Tecnologia_Financiera_ETF_DS5384_Activos_Tokenizados.pdf` (`735.0 KB` · OK)
- `BCB_RD_082_2024_Comunicado_Oficial_Activos_Virtuales.pdf` (`177.7 KB` · OK)
- `DS_5384_2025_Empresas_Tecnologia_Financiera_ETF_ASFI.pdf` (`29.0 KB` · OK)
- `DS_5484_2025_Reglamento_Ley_1670_Diferimiento_VIS_ASFI.pdf` (`90.0 KB` · OK)
- `DS_5675_13_Ago_2026_ASFI.pdf` (`2242.0 KB` · OK)
- `DS_5688_31_Ago_2026_ASFI.pdf` (`961.6 KB` · OK)
- `DS_5706_14_Sep_2026_ASFI.pdf` (`1178.2 KB` · OK)
- `DS_5722_22_Sep_2026_ASFI.pdf` (`882.8 KB` · OK)
- `Ley_025_2010_Ley_del_Organo_Judicial_TSJ.pdf` (`852.9 KB` · OK)
- `Ley_1080_2018_Ciudadania_Digital_ASFI.pdf` (`1099.4 KB` · OK)
- `Ley_164_2011_Telecomunicaciones_TIC_y_Firma_Digital_Minedu.pdf` (`165.0 KB` · OK)
- `Ley_1670_1995_Banco_Central_de_Bolivia_BCB.pdf` (`245.5 KB` · OK)
- `Ley_1670_2025_Suspension_Embargos_VIS_y_Diferimiento_ASFI.pdf` (`81.6 KB` · OK)
- `Ley_483_2014_Ley_del_Notariado_Plurinacional_TSJ.pdf` (`267.0 KB` · OK)
- `Ley_548_2014_Codigo_Nina_Nino_y_Adolescente.pdf` (`691.5 KB` · OK)
- `Ley_603_2014_Codigo_de_las_Familias_y_Proceso_Familiar.pdf` (`1519.3 KB` · OK)
- `MDPyEP_2025_Compendio_Gestion_SEPREC_Ley1398_y_Desarrollo_Productivo.pdf` (`23528.4 KB` · OK)

## 5. PUENTE GOOGLE COLAB (`.ipynb`), GOOGLE DOCS (`.gdoc`) Y NOTEBOOKLM (`47` NODOS)
| Origen | Elemento | Tipo | Ruta |
| :--- | :--- | :--- | :--- |
| `Scratch_Despacho_Colab` | `.vscode` | `CARPETA` | `/Users/kuchimac/.gemini/antigravity/scratch/Despacho_Juridico_Colab/.vscode` |
| `Scratch_Despacho_Colab` | `00_CONTROL_AUTOMATIZADO_PROCESOS_POR_NUREJ_ENVIADOS_Y_PENDIENTES_2026.ipynb` | `.ipynb` | `/Users/kuchimac/.gemini/antigravity/scratch/Despacho_Juridico_Colab/00_CONTROL_AUTOMATIZADO_PROCESOS_POR_NUREJ_ENVIADOS_Y_PENDIENTES_2026.ipynb` |
| `Scratch_Despacho_Colab` | `CONSORCIO_MASTER.ipynb` | `.ipynb` | `/Users/kuchimac/.gemini/antigravity/scratch/Despacho_Juridico_Colab/CONSORCIO_MASTER.ipynb` |
| `Scratch_Despacho_Colab` | `CONSORCIO_MASTER_COLAB.ipynb` | `.ipynb` | `/Users/kuchimac/.gemini/antigravity/scratch/Despacho_Juridico_Colab/CONSORCIO_MASTER_COLAB.ipynb` |
| `Scratch_Despacho_Colab` | `CONSORCIO_MASTER_V2_UNIFICADO.ipynb` | `.ipynb` | `/Users/kuchimac/.gemini/antigravity/scratch/Despacho_Juridico_Colab/CONSORCIO_MASTER_V2_UNIFICADO.ipynb` |
| `Scratch_Despacho_Colab` | `Memorial_Lisandro_Camacho_NUREJ_10172582_13_Nov_2026_DEPURADO.md` | `.md` | `/Users/kuchimac/.gemini/antigravity/scratch/Despacho_Juridico_Colab/Memorial_Lisandro_Camacho_NUREJ_10172582_13_Nov_2026_DEPURADO.md` |
| `Scratch_Despacho_Colab` | `Proyecto_Memorial_Magistral_Lisandro_Camacho_NUREJ_10172582_CNS_Escape_Horario_y_TEPT.md` | `.md` | `/Users/kuchimac/.gemini/antigravity/scratch/Despacho_Juridico_Colab/Proyecto_Memorial_Magistral_Lisandro_Camacho_NUREJ_10172582_CNS_Escape_Horario_y_TEPT.md` |
| `Scratch_Cuadernos_Unificados` | `00_CONTROL_AUTOMATIZADO_PROCESOS_POR_NUREJ_2026.ipynb` | `.ipynb` | `/Users/kuchimac/.gemini/antigravity/scratch/00_CUADERNOS_UNIFICADOS_CONSORCIO/00_CONTROL_AUTOMATIZADO_PROCESOS_POR_NUREJ_2026.ipynb` |
| `Scratch_Cuadernos_Unificados` | `00_Colab_Notebooks_Drive_Nube` | `CARPETA` | `/Users/kuchimac/.gemini/antigravity/scratch/00_CUADERNOS_UNIFICADOS_CONSORCIO/00_Colab_Notebooks_Drive_Nube` |
| `Scratch_Cuadernos_Unificados` | `01_CONSORCIO_MASTER_V2_UNIFICADO.ipynb` | `.ipynb` | `/Users/kuchimac/.gemini/antigravity/scratch/00_CUADERNOS_UNIFICADOS_CONSORCIO/01_CONSORCIO_MASTER_V2_UNIFICADO.ipynb` |
| `Scratch_Cuadernos_Unificados` | `02_LABORATORIO_MEDICO_CIENTIFICO_FORENSE.ipynb` | `.ipynb` | `/Users/kuchimac/.gemini/antigravity/scratch/00_CUADERNOS_UNIFICADOS_CONSORCIO/02_LABORATORIO_MEDICO_CIENTIFICO_FORENSE.ipynb` |
| `Scratch_Cuadernos_Unificados` | `03_Cuaderno_Interactivo_Orlando_Palacios.ipynb` | `.ipynb` | `/Users/kuchimac/.gemini/antigravity/scratch/00_CUADERNOS_UNIFICADOS_CONSORCIO/03_Cuaderno_Interactivo_Orlando_Palacios.ipynb` |
| `Scratch_Cuadernos_Unificados` | `04_Cuaderno_Interactivo_Marcela_Vargas.ipynb` | `.ipynb` | `/Users/kuchimac/.gemini/antigravity/scratch/00_CUADERNOS_UNIFICADOS_CONSORCIO/04_Cuaderno_Interactivo_Marcela_Vargas.ipynb` |
| `Scratch_Marcela_Colab` | `Marcela_Vargas_Nov_Dic_2026.ipynb` | `.ipynb` | `/Users/kuchimac/.gemini/antigravity/scratch/Cuaderno_Inicio_Acciones_Penales_Marcela_Vargas/03_Cuadernos_Interactivos_Colab/Marcela_Vargas_Nov_Dic_2026.ipynb` |
| `Drive_Colab_Notebooks_drtvceo` | `00_CONECTOR_APPLE_TECHNOLOGY_DRIVE_NOTEBOOKLM_COLAB.ipynb` | `.ipynb` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/00_CONECTOR_APPLE_TECHNOLOGY_DRIVE_NOTEBOOKLM_COLAB.ipynb` |
| `Drive_Colab_Notebooks_drtvceo` | `00_CONTROL_AUTOMATIZADO_PROCESOS_POR_NUREJ_ENVIADOS_Y_PENDIENTES_2026.ipynb` | `.ipynb` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/00_CONTROL_AUTOMATIZADO_PROCESOS_POR_NUREJ_ENVIADOS_Y_PENDIENTES_2026.ipynb` |
| `Drive_Colab_Notebooks_drtvceo` | `00_ESTUDIO_GENERADOR_MULTICUENTA_SAGA_KUCHIUYA_OMNI_VIDEO.ipynb` | `.ipynb` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/00_ESTUDIO_GENERADOR_MULTICUENTA_SAGA_KUCHIUYA_OMNI_VIDEO.ipynb` |
| `Drive_Colab_Notebooks_drtvceo` | `00_INDICES_CASOS_VARIOS` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/00_INDICES_CASOS_VARIOS` |
| `Drive_Colab_Notebooks_drtvceo` | `00_INDICE_CONSOLIDADO_ENLACES_MAESTROS.gdoc` | `.gdoc` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/00_INDICE_CONSOLIDADO_ENLACES_MAESTROS.gdoc` |
| `Drive_Colab_Notebooks_drtvceo` | `00_SALIDAS_MAGISTRATURA_025` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/00_SALIDAS_MAGISTRATURA_025` |
| `Drive_Colab_Notebooks_drtvceo` | `01_ELEUSIS_ICONO_SA` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/01_ELEUSIS_ICONO_SA` |
| `Drive_Colab_Notebooks_drtvceo` | `01_ELEUSIS_ICONO_SA_13_CUADERNOS` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/01_ELEUSIS_ICONO_SA_13_CUADERNOS` |
| `Drive_Colab_Notebooks_drtvceo` | `02_LABORALES_TOTAL` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/02_LABORALES_TOTAL` |
| `Drive_Colab_Notebooks_drtvceo` | `02_LABORALES_TOTAL_10_CUADERNOS` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/02_LABORALES_TOTAL_10_CUADERNOS` |
| `Drive_Colab_Notebooks_drtvceo` | `03_BANCO_BISA_Y_EJECUTIVOS_BANCARIOS` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/03_BANCO_BISA_Y_EJECUTIVOS_BANCARIOS` |
| `Drive_Colab_Notebooks_drtvceo` | `03_KARAPANZA_IN` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/03_KARAPANZA_IN` |
| `Drive_Colab_Notebooks_drtvceo` | `03_KARAPANZA_IN_2_CUADERNOS` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/03_KARAPANZA_IN_2_CUADERNOS` |
| `Drive_Colab_Notebooks_drtvceo` | `04_BANCO_GANADERO_4_CUADERNOS` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/04_BANCO_GANADERO_4_CUADERNOS` |
| `Drive_Colab_Notebooks_drtvceo` | `04_BANCO_GANADERO_Y_CIVILES` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/04_BANCO_GANADERO_Y_CIVILES` |
| `Drive_Colab_Notebooks_drtvceo` | `04_QUERELLA_FRANKLIN_Y_CASA_POKONAS` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/04_QUERELLA_FRANKLIN_Y_CASA_POKONAS` |
| `Drive_Colab_Notebooks_drtvceo` | `05_COLAB_NOTEBOOKS_GENERAL` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/05_COLAB_NOTEBOOKS_GENERAL` |
| `Drive_Colab_Notebooks_drtvceo` | `05_PROYECTO_ALKA_VASER_BIOTECNOLOGIA` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/05_PROYECTO_ALKA_VASER_BIOTECNOLOGIA` |
| `Drive_Colab_Notebooks_drtvceo` | `06_ADMINISTRACION_PAMELA_CLINICA_Y_DRTAPIAVARGAS` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/06_ADMINISTRACION_PAMELA_CLINICA_Y_DRTAPIAVARGAS` |
| `Drive_Colab_Notebooks_drtvceo` | `06_INTERLOCUTORIOS_Y_TELEMATICA_QR` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/06_INTERLOCUTORIOS_Y_TELEMATICA_QR` |
| `Drive_Colab_Notebooks_drtvceo` | `07_ADMINISTRACION_PAMELA_CLINICA_Y_DRTAPIAVARGAS` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/07_ADMINISTRACION_PAMELA_CLINICA_Y_DRTAPIAVARGAS` |
| `Drive_Colab_Notebooks_drtvceo` | `07_ADMINISTRACION_PAMELA_CLINICA_Y_RETORNO_2027` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/07_ADMINISTRACION_PAMELA_CLINICA_Y_RETORNO_2027` |
| `Drive_Colab_Notebooks_drtvceo` | `08_CASO_ORLANDO_PALACIOS_PATROCINIO_INFIEL_Y_DANOS` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/08_CASO_ORLANDO_PALACIOS_PATROCINIO_INFIEL_Y_DANOS` |
| `Drive_Colab_Notebooks_drtvceo` | `09_ECOSISTEMA_5_WEBS_Y_ACREDITACION_LEGAL_QR` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/09_ECOSISTEMA_5_WEBS_Y_ACREDITACION_LEGAL_QR` |
| `Drive_Colab_Notebooks_drtvceo` | `99_RESPALDO_BORRADORES_0KB_Y_DUPLICADOS` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/99_RESPALDO_BORRADORES_0KB_Y_DUPLICADOS` |
| `Drive_Colab_Notebooks_drtvceo` | `CONSORCIO_MASTER_V2_UNIFICADO.ipynb` | `.ipynb` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/CONSORCIO_MASTER_V2_UNIFICADO.ipynb` |
| `Drive_Colab_Notebooks_drtvceo` | `Untitled0.ipynb` | `.ipynb` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drtvceo@gmail.com/Mi unidad/Colab Notebooks/Untitled0.ipynb` |
| `Drive_Unificado_3_Cuentas` | `00_LABORATORIO_MEDICO_CIENTIFICO_FORENSE.ipynb` | `.ipynb` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drignaciodelatv@gmail.com/Mi unidad/00_CONSORCIO_UNIFICADO_3_CUENTAS/00_LABORATORIO_MEDICO_CIENTIFICO_FORENSE.ipynb` |
| `Drive_Unificado_3_Cuentas` | `00_MIGRACION_COMPLETA_ICLOUD_A_GOOGLE_20TB` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drignaciodelatv@gmail.com/Mi unidad/00_CONSORCIO_UNIFICADO_3_CUENTAS/00_MIGRACION_COMPLETA_ICLOUD_A_GOOGLE_20TB` |
| `Drive_Unificado_3_Cuentas` | `00_PROYECTOS_POR_NUREJ_27_CASOS_Y_3_CUENTAS` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drignaciodelatv@gmail.com/Mi unidad/00_CONSORCIO_UNIFICADO_3_CUENTAS/00_PROYECTOS_POR_NUREJ_27_CASOS_Y_3_CUENTAS` |
| `Drive_Unificado_3_Cuentas` | `Colab Notebooks` | `CARPETA` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drignaciodelatv@gmail.com/Mi unidad/00_CONSORCIO_UNIFICADO_3_CUENTAS/Colab Notebooks` |
| `Drive_Unificado_3_Cuentas` | `Cuaderno_Interactivo_Acciones_Penales_Marcela_Vargas.ipynb` | `.ipynb` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drignaciodelatv@gmail.com/Mi unidad/00_CONSORCIO_UNIFICADO_3_CUENTAS/Cuaderno_Interactivo_Acciones_Penales_Marcela_Vargas.ipynb` |
| `Drive_Unificado_3_Cuentas` | `Cuaderno_Interactivo_Orlando_Palacios.ipynb` | `.ipynb` | `/Users/kuchimac/Library/CloudStorage/GoogleDrive-drignaciodelatv@gmail.com/Mi unidad/00_CONSORCIO_UNIFICADO_3_CUENTAS/Cuaderno_Interactivo_Orlando_Palacios.ipynb` |

## 6. VERIFICACIÓN TRANSPARENTE DE ACCESO PC / DESKTOP / DOCUMENTS
- **`Desktop` (`/Users/kuchimac/Desktop`):** accesible en esta sesión = `False` (`0` ítems visibles). *(Nota: Las carpetas de Desktop/Documents del Mac que requieran permiso adicional fuera del sandbox se integran desde `00_BIBLIOTECA_UNIFICADA_CODIGOS_LEYES_BOLIVIA_Y_RWA_SEPREC` y `Google Drive`, donde ya están espejadas sin duplicación).*
- **`Documents` (`/Users/kuchimac/Documents`):** accesible en esta sesión = `False` (`0` ítems visibles). *(Nota: Las carpetas de Desktop/Documents del Mac que requieran permiso adicional fuera del sandbox se integran desde `00_BIBLIOTECA_UNIFICADA_CODIGOS_LEYES_BOLIVIA_Y_RWA_SEPREC` y `Google Drive`, donde ya están espejadas sin duplicación).*
- **`Desktop/PARA IMPRIMIR LOS DOCUMENTOS` (`/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS`):** accesible en esta sesión = `False` (`0` ítems visibles). *(Nota: Las carpetas de Desktop/Documents del Mac que requieran permiso adicional fuera del sandbox se integran desde `00_BIBLIOTECA_UNIFICADA_CODIGOS_LEYES_BOLIVIA_Y_RWA_SEPREC` y `Google Drive`, donde ya están espejadas sin duplicación).*
