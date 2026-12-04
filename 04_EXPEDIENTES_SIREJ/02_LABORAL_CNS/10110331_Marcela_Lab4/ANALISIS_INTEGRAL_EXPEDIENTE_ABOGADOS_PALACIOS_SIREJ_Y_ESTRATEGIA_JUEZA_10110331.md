# ANÁLISIS FORENSE INTEGRAL DEL EXPEDIENTE MARCELA IVONNE VARGAS VARGAS (`NUREJ 10110331` Y CONEXOS), ACTUACIONES DE TODOS LOS ABOGADOS, VERIFICACIÓN SOBRE ORLANDO PALACIOS, RÉGIMEN DE MEMORIALES EN SIREJ Y ESTRATEGIA PARA PONER CONTRA LA PARED A LA JUEZA 4ª DEL TRABAJO

**Fecha de auditoría:** 27 de noviembre de 2026 (`21:25 -04:00`)  
**Expediente principal:** `NUREJ 10110331` (`Causa N° 30/21`) — Juzgado de Partido 4° del Trabajo y Seguridad Social de Sucre (`Dra. Olga Valda Guzmán`, usuario SIREJ `OVG00`) y Sala Social y Administrativa Primera (`Dra. María Isabel Ruiz Hassenteufel` / `Dr. Erick Rodrigo Miranda Flores`).  
**Fuentes auditadas:** Base SQLite `cerebro_sirej.db` (`476` filas de `ACTUADOS`, `265` filas de `CASILLERO`, `6` alzadas, `11` memoriales auditados), PDFs descargados en `AUTOS_DE_VISTA_Y_APELACIONES_20261127/` y `MAPEO_MILIMETRICO/`, histórico documental de `MARCELA VARGAS LABORAL Y PENAL/` y acervo de `Orlando_Palacios/`.  
**Estándar probatorio:** Trazabilidad estricta de archivo, foja (`fs.`) y página. Todo dato no digitalizado o no habido en repositorio se marca expresamente como `[PENDIENTE DE VERIFICACIÓN / CERTIFICACIÓN]`.

---

## I. ANÁLISIS INTEGRAL DEL EXPEDIENTE `NUREJ 10110331` Y EVOLUCIÓN DE MONTOS DESDE LA DEMANDA INICIAL

### 1. Demanda Inicial (`27/07/2021`) — ¿Por cuánto era?
- **Fecha de ingreso en SIREJ:** `27/07/2021 16:22:02` (`RECEP.DOC.EXT.(DEMANDA)-8144010`, Plataforma `JRBA1`, `fs. 3–8 vlta.`).
- **Auto de Admisión:** `Auto s/n de 03/08/2021` (`"AUTO N° /2021"`, `ACT_006`), admitiendo la demanda presentada por **Edwin Tárraga Gutiérrez y Humberto Cueto** contra `Ignacio Pastor Tapia Vargas, representante y propietario de la Clínica Vaser Lipo Center`.
- **Cuantía de la demanda inicial:** **`Bs. 270.000,00`** (monto acreditado reiteradamente en los expedientes y querellas conexas del despacho, p. ej. [01_ENVIAR_A_LA_FISCALIA_DEPARTAMENTAL_CHUQUISACA__QUERELLA_PENAL_INTEGRAL_ACUSACION_FALSA_PRIVACION_LIBERTAD_Y_ACTORIA_CIVIL_MARCELA_VARGAS_A4.md](file:///Users/kuchimac/Desktop/casos%20actualizados%20al%2020%20de%20noviembre/MARCELA%20VARGAS%20LABORAL%20Y%20PENAL/00_PARA_IMPRIMIR_LUNES_23_NOV__PDF_Y_WORD_A4_ARIAL13/03_MARKDOWN_FUENTE_LIMPIO/01_ENVIAR_A_LA_FISCALIA_DEPARTAMENTAL_CHUQUISACA__QUERELLA_PENAL_INTEGRAL_ACUSACION_FALSA_PRIVACION_LIBERTAD_Y_ACTORIA_CIVIL_MARCELA_VARGAS_A4.md), líneas 16 y 108).
- **Parámetros fácticos reclamados en la demanda (`ACT_119`, Sentencia `03/2023`, pág. 1):**
  - Supuesto periodo laboral: `14/12/2018` al `10/06/2021` (`2 años, 5 meses y 27 días`).
  - Supuesto salario promedio reclamado: **`Bs. 6.802,44`** (alegando `Bs. 3.000` como asistente de marketing desde dic/2018 y `Bs. 6.500` como "médico de piso" desde abril/2019).
  - Conceptos demandados: Desahucio, indemnización por tiempo de servicios, sueldos devengados (mayo 2021 y 10 días de junio 2021), retroactivos salariales 2019 y 2021, aguinaldos + multa (2019, 2020 y duodécimas 2021), vacaciones (`2a 5m 27d`), **17 feriados**, **horas extraordinarias**, **90 días domingos**, bono de antigüedad, primas anuales y multa del 30% (`D.S. 28699`).
  - *Salvedad documental:* El escaneo físico directo de `fs. 3–8 vlta.` no se encuentra digitalizado en el repositorio local; el desglose partida por partida de la liquidación de la demanda a `fs. 8` queda consignado como `[PENDIENTE DE VERIFICACIÓN EN FOJAS 3–8 VLTA. FÍSICAS]`.

### 2. Línea de Tiempo de Montos y Resoluciones Judiciales (`2021–2026`)
| Hito / Resolución | Fecha | Base / Factor | Monto Liquidado / Condenado | Fuente Verificada |
| :--- | :--- | :--- | :--- | :--- |
| **Demanda Inicial (`fs. 3–8 vlta.`)** | `27/07/2021` | Salario alegado `Bs. 6.802,44` (`2a 5m 27d`) | **`Bs. 270.000,00`** | `ACT_006`, `ACT_119` y Querella Integral (lín. 16, 108) |
| **Sentencia N° `03/2023`** | `03/02/2023` | Salario `Bs. 4.000,00` (`02/01/2019`–`10/06/2021`, `2a 5m 8d`); rechaza feriados, 90 domingos, horas extras e incrementos | **`Bs. 53.741,83`** (+ UFV y 30% en ejecución) | `ACT_119_03-02-2023...pdf` (págs. 16–18) |
| **Auto de Vista N° `37/2025` + `48/2025` y Auto Supremo N° `598/2025`** | `2025` (`17/03/2025` AV 48/2025) | Revoca parcialmente Sentencia `03/2023`; Sala Social (`Dra. Ruiz Hassenteufel`) y TSJ | **`Bs. 63.498,78`** (capital base) + `Bs. 2.000,00` (AS 598/2025) | Planilla `09/04/2026` (`Marcela_laborql.pdf-PDF-20260416.pdf`, págs. 3–4) |
| **Planilla Oficial Beneficios (`fs. 834/838`)** | `09/04/2026` | Capital `63.498,78` + UFV `22.213,77` (`2.36762` → `3.19589`, factor `1.34983`) = `85.712,55` + Multa 30% `25.713,76` | **`Bs. 111.426,31`** | `Marcela_laborql.pdf-PDF-20260416.pdf` (pág. 4) |
| **Planilla Honorarios y Costas (`fs. 834/838`)** | `09/04/2026` | `10%` Art. 204 CPT (`6.349,87`) + `5%` apoderado (`3.174,93`) + `AS 598/2025` (`2.000,00`) | **`Bs. 11.524,80`** | `Marcela_laborql.pdf-PDF-20260416.pdf` (pág. 3) |
| **Gran Total Ejecutado por el Juzgado 4°** | `2026` | Beneficios actualizados + Honorarios y costas | **`Bs. 122.951,11`** | Mandamiento `32/2026` y Auto `27/11/2026` ejecutan `Bs. 111.426,31` |

*(Nota aclaratoria: La cifra `Bs. 52.878,86` referida en algunos borradores previos del despacho no coincide con la planilla oficial de `09/04/2026` ejecutada por el Juzgado 4°, que asciende exactamente a `Bs. 111.426,31` por beneficios sociales y `Bs. 11.524,80` por honorarios).*

### 3. Estado Actual en Alzada (`6` subidas en SIREJ) y Emboscada del `27/11/2026`
1. **5ª Subida (`24/07/2026`):** Resuelta mediante **`Auto de Vista N° 157/2026` de `11/09/2026`** (Vocal Relatora Dra. María Isabel Ruiz Hassenteufel). Nunca fue subido a SIREJ (73 días de vacío entre `04/09` y `16/11`); recién se comunicó por WhatsApp el `20/11/2026 08:27` (`CCF_002485.pdf`). Únicamente confirmó el decreto de `01/07/2026` (`Fs. 181` del testimonio) respecto al desistimiento por recaudos de junio sobre `Fs. 973–975`, con error material `"Fs. 18"` en el Por Tanto y `Reg. a Fs.` en blanco.
2. **6ª Subida (`16/11/2026`, radicada `18/11/2026` `ACT_386`, sorteada `20/11/2026 11:55:19` al Vocal Dr. Erick Rodrigo Miranda Flores):** **SE ENCUENTRA PENDIENTE DE AUTO DE VISTA EN LA SALA SOCIAL 1ª.** Sin embargo, pese a que en el `Auto s/n de 10/11/2026` (`ACT_370`) la Jueza ordenó testimonio de `>415 fojas` (`fs. 3-18, 88-97, 265-270, 709-722, 1297-1300, 1035-1406`), Secretaría solo remitió **`Fs. 131`** (`~285 fojas` cercenadas) y excluyó totalmente el **`Cargo SIREJ 18551905` (`13/11/2026`, 56 págs., 31 anexos)** interpuesto contra el 1er apremio.
3. **Auto de Allanamiento en Blanco de `27/11/2026`:** Emitido sin número (`"Auto N°: /2026"`), **sin constar en la pestaña `ACTUADOS` de SIREJ**, ordenando nuevo Mandamiento de Apremio con habilitación de días y horas inhábiles y allanamiento en **`Calle Colón N° 2056`** (numeración falsa; el inmueble de `VASER LIPO CENTER S.R.L.` está en `Calle Colón N° 526`).

---

## II. ACTUACIONES VERIFICADAS DE TODOS LOS ABOGADOS

### 1. Abogados de la Parte Demandante (Marcela Ivonne Vargas Vargas)
- **MSc. Edwin Tárraga Gutiérrez (`MAT. 7479325 ETG-A`, `NIT 7479325017`) y Lic. Humberto Cueto (`MAT. 5651921HC-A`) — Consultora *"Tárraga & Cueto"* (`Calle Ladislao Cabrera N° 85` / `Calle Ravelo N° 233`, cel. `74403540 / 72896712`, `laboraltc@gmail.com`):**
  - `27/07/2021` (`fs. 3–8 vlta.`, admitida `03/08/2021` `ACT_006`): Presentan demanda laboral inicial; solo Tárraga figura en `Lista de Partes` SIREJ.
  - `22/02/2023` (`fs. 729–735`) y `03–06/03/2023` (`fs. 739–742`): Apelan la Sentencia N° `03/2023` y contestan la apelación de la parte demandada.
  - `Abril–Mayo 2026` (`fs. 846–847`): Observan la planilla de honorarios exigiendo sumar `Bs. 3.563` por RM `210/2025`; rechazada por `Auto de 04/05/2026` (`ACT_217`), reponen y obtienen apelación en efecto devolutivo (`Auto de 22/05/2026`, `ACT_242`).
  - `10/06/2026` (`Cargo 17864444`, `fs. 969–972`, en `Marcela screen.pdf`): Responden incidente de nulidad invocando preclusión.
  - `14/07/2026` (`Cargo 18031545`, `fs. 992–998`, en `Marcela laboral 21 de julio.pdf` págs. 4–17): Responden reposición pidiendo multa de 1 SMN y **conminan expresamente a la Jueza bajo advertencia de denunciarla ante el Consejo de la Magistratura y Control y Fiscalización** (págs. 14–16).
  - `Octubre 2026`: **Guardan silencio/rebeldía** frente al traslado de `fs. 1358–1360` sobre el incidente de nulidad de `fs. 1353–1357` (certificado por la propia Jueza en `Auto de 16/10/2026`, `ACT_356`); paralelamente solicitan mandamiento de apremio (`fs. 1380`).
  - `17/11/2026 18:24:07` (`Cargo 18567312`, recibido en Juzgado el `18/11/2026`, `MEMORIAL_18567312.pdf` págs. 3–4 y foto `03_MEMORIAL_TARRAGA_Y_CUETO_PAG2_SIN_FIRMA...jpg`): Piden orden de allanamiento y días/horas inhábiles **SIN FIRMA de Marcela Vargas**, citando un inexistente `"C.P.L."` y acompañando el Mandamiento N° `32/2026` con acta policial manuscrita del `Sof. 2do. Sergio Cuéllar Téllez` que consigna fecha falsa (*"miércoles 12 de noviembre"*, siendo que el 12/11/2026 fue **jueves**) y dirección incompleta (*"calle Colón #"*).
- **En sede penal conexa:**
  - **Julio César Caballero Saavedra** (`Calle Adolfo Costa Du Rels N° 184`, cel. `71162398`): Referido como abogado de Marcela en `CUD 101102012300920` dentro de `INICIO_QUERELLA_2_MARCELA.docx` e `Informe._marcela_jemni.pdf`.
  - **Ronald Chuquimia Raymundeau:** Registrado oficialmente como Abogado Defensor de Marcela Ivonne Vargas Vargas en la `Resolución Fiscal de Rechazo de 14/07/2026` (`CUD 101102012600364`).

### 2. Abogados de la Parte Demandada (`Clínica Vaser Lipo Center` / Dr. Tapia / `VASER LIPO CENTER S.R.L.`)
- **Abg. Reynaldo Barrón Guzmán (`WhatsApp 72892668`):**
  - Ejerció la defensa técnica anterior en primera instancia, etapa probatoria, apelación (`22/02/2023`, `fs. 723–728`) y etapa de casación (`2025`), donde se omitió oponer excepción previa de falta de legitimación pasiva/personería societaria de `VASER LIPO CENTER S.R.L.` y validar pagos parciales (conforme analiza [Análisis_de_Cálculo_Laboral_Marcela_Vargas.docx-WordDoc-20260416.docx](file:///Users/kuchimac/Desktop/casos%20actualizados%20al%2020%20de%20noviembre/MARCELA%20VARGAS%20LABORAL%20Y%20PENAL/04_HISTORICO_ARCHIVOS_MI_UNIDAD_Y_ESCRITORIO_ANTIGUO/01_Laboral_Historico/An%C3%A1lisis_de_C%C3%A1lculo_Laboral_Marcela_Vargas.docx-WordDoc-20260416.docx)).
  - **Hito oficial verificado con fecha y hora:** El **`13 de abril de 2026 a hrs. 14:48`**, la Oficial de Diligencias **María Gabriela Arenas Rojas** representó por escrito (`Marcela_laborql.pdf-PDF-20260416.pdf`, pág. 2; ingresado el `14/04/2026` como `INFORMES-17529462`) que al comunicarse por WhatsApp (`72892668`) con el **Abg. Reynaldo Barrón Guzmán** para notificar la planilla de `09/04/2026`, éste le indicó que **ya no era abogado del Dr. Tapia y que enviaría memorial** (seguido del memorial `Cargo 17536161` de `15/04/2026 10:57:49`).
- **Mención transitoria en informe de `16/04/2026` (`Análisis_de_Cálculo_Laboral_Marcela_Vargas.docx`):** Cita al abogado `Julio Caballero` en abril de 2026 sin apersonamiento formal previo a la notificación del `15/04/2026`.
- **Dr. Julio César Saavedra Gonzales (`RPA 5571820JCSG / ARPA CH 4582`) + Apoderado/Rep. Legal Lic. Marvin Gilmar Medrano Chamoso (`Poder N° 224/2026`, en sucesión de `Rolando Germán Tapia Vargas`, `Poder N° 149/2019`):**
  - Defensa técnica titular verificada con firma y sello desde **junio 2026** en todos los escritos descargados (`08/06/2026`, `23/06/2026 Cargo 17935783`, `07/07/2026 Cargo 18002866`, `23/07/2026 Cargo 18071091`, `07–08/09/2026`, `18/09/2026 Cargo 18316833`, `21/09/2026 Cargo 18324008`, `20/10/2026 Cargo 18449421`, `29/10/2026 Cargo 18489943`, `12/11/2026 Cargo 18545685`, `13/11/2026 Cargo 18551905` y envíos SIREJ-WEB `27/11/2026` `10A` / `10B`). Pese a ello, Secretaría del Juzgado 4° omite darlos de alta en `Lista de Partes` SIREJ.

---

## III. VERIFICACIÓN ESPECÍFICA SOBRE ORLANDO OMAR PALACIOS TERRAZAS (`C.I. 1119317 CH.`)

### 1. En el Proceso Laboral `NUREJ 10110331` (Juzgado 4° del Trabajo)
- **Actuaciones verificadas en los documentos auditados:** **CERO (0).**
  - No aparece en `Lista de Partes` SIREJ.
  - No figura en ninguno de los `14` Autos/Sentencias descargados (`2021–2026`).
  - No firma ninguno de los `10` PDFs de memoriales descargados (`23/06/2026` al `17/11/2026`).
  - No aparece en `Marcela screen.pdf`, `Marcela laboral 21 de julio.pdf`, `arcelss.pdf` ni en `Marcela_laborql.pdf-PDF-20260416.pdf` (donde el abogado reconocido hasta el `13/04/2026` era **Reynaldo Barrón Guzmán**).
- **Salvedad de rigor documental (`[PENDIENTE DE CERTIFICACIÓN SECRETARIAL NEGATIVA]`):**
  - Existen memoriales previos al `23/06/2026` cuyos PDFs no están descargados en la base (`fs. 88-96` de 2021, `fs. 723-728` de `22/02/2023`, casación `fs. 772-778` en `2025`, y memoriales de `06/03/2026` a `10/06/2026`). Para descartar al 100% con fe pública que haya firmado siquiera un memorial (incluida la casación de `2025`), debe solicitarse el lunes en el Juzgado 4° **Certificación Secretarial Negativa** y copias de `fs. 88-96`, `723-728` y `772-778`.

### 2. Dónde SÍ Actuó Exactamente UNA (1) Vez — Fecha, Hora y Qué Hizo
- **Expediente penal privado conexo:** **`NUREJ 11010150187335`** — Juzgado de Sentencia Penal, Anticorrupción y Contra la Violencia hacia las Mujeres N° 3 de Sucre (`GESTORA 2 - CHUQUISACA`).
- **Fecha y hora exactas:** **`11 de junio de 2025` a hrs. `10:49`** (`10:49:28` recepción / `10:49:59` impresión, responsable `EEB00`, `Web-Id: bd1c8`).
- **Qué hizo exactamente:** Presentó **una única acción penal privada** de **`29 fojas`** por **`DIFAMACIÓN Y CALUMNIA`** (`TAPIA VARGAS IGNACIO PASTOR` contra `VARGAS VARGAS MARCELA IVONE`), registrándose expresamente como abogado patrocinante **`PALACIOS TERRAZAS ORLANDO OMAR`** (`Abog. Reg: null`).
- **Archivo verificador:** [02_Caratula_SIREJ_11_Jun_2025_NUREJ_11010150187335_Patrocinio_Orlando_Omar_Palacios_Terrazas.jpeg](file:///Users/kuchimac/.gemini/antigravity/scratch/Orlando_Palacios/03_Fotografias_y_Capturas/02_Caratula_SIREJ_11_Jun_2025_NUREJ_11010150187335_Patrocinio_Orlando_Omar_Palacios_Terrazas.jpeg) y `Caso N° 20` del Memorial de Conminatoria de 72 horas (`NUREJ 10121458`).
- **Impacto estratégico:** Lo presentó **14 días antes** de renunciar unilateralmente en Familia (`25/06/2025`, `fs. 1164` del `NUREJ 10121458`), dejando la acción sin impulso ni cruce probatorio hacia el proceso laboral `10110331` (obligando a abrir en enero de 2026 una nueva querella privada `CUD/NUREJ 110101022600029` ante el Juzgado de Sentencia Penal N° 2).

---

## IV. RÉGIMEN DE MEMORIALES EN SIREJ Y AMPARO LEGAL PARA ENVÍOS FRACCIONADOS EN ALTA RESOLUCIÓN

1. **¿Existe límite numérico de memoriales que se puedan ingresar a SIREJ?**
   - **NO.** Ninguna norma del ordenamiento boliviano (`CPE`, `Ley N° 439`, `CPT`, `Ley N° 025`, `Ley N° 1080`) fija límite alguno al número de memoriales o anexos que una parte puede presentar en ejercicio de su defensa.
2. **Sustento normativo para fraccionar en varios envíos por límite técnico de tamaño (MB) de SIREJ-WEB y preservar alta resolución de las pruebas (además de la ausencia de actuados en SIREJ):**
   - `Art. 24 CPE` (petición irrestricta), `Arts. 115.II, 119.II y 180.I CPE` (debido proceso, defensa material y verdad material).
   - `Arts. 99, 100, 134, 136 y 148.III Ley N° 439` (supletoriedad `Art. 252 CPT`): integridad documental, amplitud probatoria y validez de instrumentos digitales legibles.
   - `Art. 78.I Ley N° 164` y `Arts. 4, 7, 8.II y 9 Ley N° 1080`: la restricción técnica de megabytes por carga del portal SIREJ-WEB no puede cercenar el derecho a producir prueba nítida ni forzar compresiones destructivas que vuelvan ilegibles códigos QR, firmas, sellos y fojas.
   - `SCP 0249/2014-S2` y `Arts. 4 y 8 Ley N° 387`: el ejercicio legítimo y técnicamente ordenado de la defensa en varios envíos no constituye dilación sancionable, máxime cuando las capturas `SHA-256` prueban que SIREJ-WEB omite mostrar actuados previos y mantiene vacía la pestaña `DOCUMENTOS EXTERNOS`.

### Cláusula / Otrosí Listo para Insertar en Cada Envío Fraccionado
```text
OTROSÍ ADICIONAL (FRACCIONAMIENTO TÉCNICO OBLIGATORIO POR TOPE DE PESO EN SIREJ-WEB, PRESERVACIÓN DE ALTA RESOLUCIÓN PROBATORIA Y AUSENCIA DE ACTUADOS EN PORTAL).- Al amparo de los Artículos 24, 115 parágrafo II, 119 parágrafo II y 180 parágrafo I de la CPE; Artículos 99, 100, 134, 136 y 148 parágrafo III del Código Procesal Civil (supletorio por Art. 252 CPT); Artículo 78.I de la Ley N° 164; y Artículos 4, 7, 8.II y 9 de la Ley N° 1080, dejo constancia expresa de que la presentación del presente escrito y su acervo probatorio en envíos fraccionados y numerados obedece exclusivamente al límite técnico de tamaño de archivo (MB) de la plataforma SIREJ-WEB y al deber de aportar documentos, certificados estatales con código QR y capturas forenses en alta resolución plenamente legibles —evitando cualquier objeción formal de ilegibilidad—, agravado por el hecho acreditado con huella SHA-256 de que el sistema informático del Juzgado aún no refleja ni digitaliza la totalidad de mis actuados y pruebas ingresadas. En consecuencia, solicito se tengan por presentados e integrados en unidad probatoria indivisible todos los envíos correlativos vinculados al presente memorial.
```

---

## V. CÓMO PONER CONTRA LA PARED A LA JUEZA (`DRA. OLGA VALDA GUZMÁN` — `OVG00`)

### Los 8 Candados Probatorios Irrefutables
1. **Actuación sin ejecutoria y con competencia suspendida (`Art. 188.I num. 12 Ley N° 025` — Destitución Definitiva + `Art. 197.II` suspensión provisional):** Libró el Mandamiento N° `32/2026` el `12/11/2026` (<24 horas tras la notificación de `11/11/2026`, sin esperar 3 días hábiles) y dictó el Auto de Allanamiento de `27/11/2026` **sin resolver el `Cargo 18551905` (`13/11/2026`, 56 págs., cuyo traslado venció el `24/11/2026` bajo Decreto oculto de `18/11` que no existe en `ACTUADOS`)** y con la 1ª Apelación ya radicada (`18/11`) y sorteada (`20/11`) en Sala Social 1ª (`Art. 254.III CPC`).
2. **Auto de Allanamiento de `27/11/2026` (`"Auto N°: /2026"`) sin ley habilitante (`Art. 25.I CPE`) y en dirección inexistente (`Calle Colón N° 2056`):** No cita una sola norma que autorice allanamiento por deuda laboral, confunde la clínica societaria (`Calle Colón N° 526`) con domicilio particular e inventa *"ocultamiento malicioso"* cuando las 3 actas policiales transcritas por ella misma solo dicen *"no fue habido"*.
3. **Admisión exprés de memorial sin firma de Marcela Vargas (`Cargo 18567312`, `17/11/2026`) + acta policial con fecha falsa (*"miércoles 12 de noviembre"*, siendo jueves, y `"calle Colón #"`).**
4. **Cercenamiento de `~285 fojas` en el Testimonio de Alzada (`ACT_370` ordenó `>415 fs.` y `ACT_386` recibió solo `Fs. 131`)**, bloqueando la defensa en Sala Social (`Art. 202 CP` supresión documental).
5. **Mutilación de SIREJ Web probada con 4 cortes `SHA-256` (`27/11/2026` `12:32` vs `19:11`):** Auto de `27/11` inexistente en `ACTUADOS`, Decreto de `18/11` oculto, envíos `10A`/`10B` ausentes y `Lista de Partes` truncada. Habilita exigir **Auditoría Forense de Logs (`ojsirejch.oj.gob.bo:8012`)** (`Arts. 363 bis/ter, 199 y 202 CP`).
6. **Autos sin número en blanco sistemáticos (`16/06`, `18/09`, `14/10`, `26/10`, `10/11`, `27/11`)** frente al `Auto N° 491/2026` (`20/07/2026`), carátula trocada (`"FERNANDA SALZAR SERRANO"` en `ACT_267`) y contradicción `fs. 1306 vs fs. 1036` (`Arts. 94.I y 95.I.4 Ley N° 025`).
7. **Desacato vertical al `Auto de Vista Firme N° 131/2026` (`02/09/2026`)** y a la Fe Pública `SEPREC` (`Cert. 1176350/2026 QR: GX5X12Y891`, `Poder 224/2026` Marvin Medrano, `Art. 195 C.Com.`, `Revocatoria 173/2022`).
8. **Pinza Disciplinaria Cruzada (`JD 1°` vs `JD 2°`):** Demandas autónomas *intuitu personae* separadas contra Secretaria (`RCC00`: `Art. 187.16` + `188.II`) y contra Jueza (`OVG00`: `Art. 188.I.12` Destitución + `187.14` + `187.2` + `197.II` + `188.II`). Anula la excusa de *"acuda a apelación ordinaria"* (`SCP 1840/2013`) porque el testimonio subió cercenado a `Fs. 131` y el `18551905` fue excluido.

---

## VI. PLAN OPERATIVO INMEDIATO (HOY / FIN DE SEMANA Y LUNES `30/11/2026`)

### 1. Hoy / Fin de Semana (Vía SIREJ-WEB fraccionada + Turno Constitucional)
1. **Sala Social 1ª (Vocal Relator Dr. Erick Rodrigo Miranda Flores — Testimonio `Fs. 131`):** Ingresar los memoriales fraccionados + Dossier Espejo en alta resolución exigiendo: (a) resolución/contestación de los autos impugnados, (b) orden de remisión en 24h de las `~285 fojas` cercenadas y del `Cargo 18551905`, (c) orden de no innovar / suspensión del apremio y allanamiento del `27/11/2026`, y (d) aplicación espejo del `AV 131/2026`.
2. **Juzgado 4° Trabajo:** Enviar impugnación directa contra el Auto s/n de `27/11/2026` (con `Otrosí de Fraccionamiento Técnico` y `Otrosí de Auditoría de Logs SIREJ`).
3. **Disciplinaria (`JD 1°` / `JD 2°` + Control y Fiscalización):** Presentar demandas separadas `OVG00` y `RCC00` + solicitud de **Inspección *In Situ*** en Secretaría y **Auditoría Forense de Logs SIREJ**.
4. **Sala Constitucional de Turno:** Mantener lista la **Acción de Libertad Preventiva/Restringida** por si la Policía intenta ejecutar el allanamiento en días/horas inhábiles.

### 2. Lunes `30/11/2026` (Ventanilla Física / Plataforma / Secretarías)
1. Presentar físicamente **todas las boletas/comprobantes de envío SIREJ-WEB** (acreditando ingresos frente al vacío de `DOCUMENTOS EXTERNOS`) + **Memorial Resumen Ejecutivo de Incidentes, Apelaciones Pendientes y Denuncias Disciplinarias/Penales** ante el Juzgado 4° Trabajo y la Sala Social 1ª.
2. Solicitar en Secretaría del Juzgado 4° **Certificación Secretarial Negativa** respecto a si **Orlando Omar Palacios Terrazas** actuó o no en `NUREJ 10110331`, y copias/escaneo de `fs. 3-8 vlta.`, `fs. 88-96`, `fs. 723-728` y `fs. 772-778` (casación 2025).
