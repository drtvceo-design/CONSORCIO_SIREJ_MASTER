# Auditoría Forense de Mutilación en SIREJ Web (`NUREJ 10110331`, `27/11/2026` — `12:32` vs `19:11`)

Respaldo consolidado para continuidad multi-modelo (Carbon / Gemini / Claude).  
*(Nota técnica: la inserción en `cerebro_sirej.db` quedó pendiente en este turno únicamente porque el proceso `PID 28090` mantenía bloqueada la base SQLite; ver comando de volcado al final).*

---

## 1. Cuatro Pruebas Duras de Mutilación en SIREJ Web (`27/11/2026`)

1. **Faltan tus envíos SIREJ-WEB de hoy (`06:47:17` `10A` Sala Social 1ª y `06:49:14` `10B` Juzgado 4°):**  
   - En la captura en vivo de las `19:11` (`02_dom_filas_actuados.json`, 403 filas) **no figuran** los ingresos de hoy a las `06:47`/`06:49`.  
   - Además, la pestaña `DOCUMENTOS EXTERNOS` figura vacía (`04_10110331_DOCUMENTOS_EXTERNOS.json`: `idactuado: 0`, `idexpediente: 0`, `idseguimiento: 0`, `idunidad: 0`).

2. **El `Auto s/n de 27/11/2026` (orden de allanamiento) NO existe como asiento en `ACTUADOS`:**  
   - No existe asiento de `AUTO (-)` ni de `DEVOLUCION A SECRETARIA` de `27/11/2026`.  
   - Solo figuran las filas `401` (`27-11-2026 15:44:10 NOTIFICACION A PARTES`, usuario `MGAR0`, `JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4.`, boletas `10110331-133` y `10110331-134` en `04_dom_filas_casillero.json`) y `402` (`27-11-2026 18:23:28 NOTIFICADO POR SIREJ-WEB`, usuario `WEBSI`).

3. **Alteración del historial entre las `12:32` y las `19:11` del `27/11/2026`:**  
   - En la captura de las `12:32` (`20261127_1232_10110331_ACTUADOS.txt`) **no aparecía** ningún actuado del `17/11/2026` de Plataforma.  
   - En la captura de las `19:11` (`02_dom_filas_actuados.json`, fila `385`) apareció insertado tardíamente el asiento:  
     `17-11-2026 18:24:07 · RECEP.DOC.EXT.(MEMORIAL)-OGP-TFM02-18567312 · TFM02 · PLATAFORMA - SUCRE`.

4. **`Lista de Partes` truncada (`01_partes_vivo.json`):**  
   - Solo registra 4 sujetos (`CLINICA VASER LIPO CENTER  ` id `2116352`, `IGNACIO PASTOR TAPIA VARGAS` id `1324848`, `MARCELA IVONNE VARGAS VARGAS` id `1324846` y `EDWIN TARRAGA GUTIERRES` id `1324847`).  
   - Omite a **`VASER LIPO CENTER S.R.L.`**, a su representante legal **`Marvin Gilmar Medrano Chamoso`** (`Poder 224/2026`) y al patrocinio **`Dr. Julio César Saavedra Gonzales`** (`RPA 5571820JCSG`).

---

## 2. Huellas SHA-256 de Capturas Congeladas (`27/11/2026 · 12:32`)

- `20261127_1232_10110331_ACTUADOS.pdf`:  
  `340bfa1806c3ede6b66d12119c83707b16e547d30e48dd674367b5e84e6d0838`
- `20261127_1232_10110331_DOCUMENTOS_EXTERNOS.pdf`:  
  `6d2a07aed3fc94e87730acf6dedb25a56d1f208fd24ffd187a5fc76cf456aa76`
- `20261127_1232_10110331_EXPEDIENTE.pdf`:  
  `6db770bce4d9048dbc8b3b2916f16ba6a2e1f7732d7e25bd0f547f84d66e5b41`

---

## 3. Otrosí Adicional Listo para Inyectar en Memoriales (`sirej_editor_10110331.py` y PDFs A4)

```text
OTROSÍ ADICIONAL (DENUNCIA DE MUTILACIÓN DEL REGISTRO INFORMÁTICO SIREJ WEB, CONMINATORIA DE CONTROL DISCIPLINARIO ART. 187 NUM. 2 LEY N° 025 Y SOLICITUD DE AUDITORÍA FORENSE DE LOGS).-

Al amparo de los Artículos 24, 115 parágrafo II, 119 parágrafo II y 180 parágrafo I de la Constitución Política del Estado; Artículos 72 parágrafo IV, 82, 83, 100, 105 parágrafo II, 106 parágrafo I y 148 parágrafo III del Código Procesal Civil (Ley N° 439); Artículos 17 parágrafo I, 94 parágrafo I, 95 parágrafo I numerales 1, 3, 5, 6 y 12, y 187 numeral 2 de la Ley N° 025 del Órgano Judicial; Artículo 78 de la Ley N° 164; Artículos 4, 7, 8 parágrafo II y 9 de la Ley N° 1080 de Ciudadanía Digital de 11 de julio de 2018; y la doctrina vinculante de las Sentencias Constitucionales Plurinacionales 0318/2019-S2, 0657/2019-S2 y 0114/2025-S2, denuncio formalmente y dejo constancia preconstituida —respaldada con capturas integrales certificadas con huella criptográfica SHA-256— de que el registro electrónico del presente proceso en el portal oficial SIREJ Web (pestañas Expediente, Actuados, Documentos Externos y Casillero) se encuentra INCOMPLETO Y MUTILADO, omitiendo reflejar memoriales, pagos de recaudos, anexos con código QR y actuaciones que cursan físicamente y cuentan con cargo oficial de recepción, generando grave indefensión material y asimetría informativa que impide cualquier cómputo válido de plazos o preclusión en mi contra.

En consecuencia, solicito expresamente a su autoridad disponer mediante resolución motivada:
1) Ordenar a Secretaría que en el plazo perentorio de veinticuatro (24) horas proceda al saneamiento, carga íntegra, foliación espejo y sincronización completa de la totalidad de piezas del cuaderno físico en el sistema SIREJ Web, vinculando debidamente a esta parte y a su patrocinio legal en la Lista de Partes, y ejerciendo su deber inexcusable de control disciplinario sobre el personal de apoyo judicial conforme al Artículo 187 numeral 2 de la Ley N° 025.
2) Oficiar a la Jefatura Departamental de Servicios Informáticos del Tribunal Departamental de Justicia de Chuquisaca y a la Dirección Nacional de Informática del Consejo de la Magistratura para que remitan REPORTE OFICIAL DE AUDITORÍA FORENSE Y TRAZABILIDAD DE LOGS DE BASE DE DATOS del presente NUREJ, detallando usuario funcionario, dirección IP, fecha, hora, minuto y segundo exacto de creación, carga, omisión, modificación o inserción tardía de cada actuado y resolución desde el inicio de la gestión 2026 hasta la fecha, a efectos de control jurisdiccional, disciplinario y penal (Artículos 154, 199, 202, 363 bis y 363 ter del Código Penal y Artículo 32 de la Ley N° 004).
```

---

## 4. Comando de Volcado a `cerebro_sirej.db` (cuando termine `PID 28090`)

```bash
/Users/kuchimac/CONSORCIO_SIREJ_MASTER/.venv/bin/python /Users/kuchimac/CONSORCIO_SIREJ_MASTER/memoria_modelos_db.py --guardar-json /Users/kuchimac/.gemini/antigravity/brain/e80ff153-a1f3-4fec-94f5-6e48d742c6fd/scratch/registro_mutilacion_sirej_10110331.json
```

---

## 5. Comprobación de Fechas en SIREJ: Auto de Vista del `11/09/2026` vs. Notificación WhatsApp `20/11/2026` (`Testimonio N° 44/2026`)

Verificado íntegramente en `02_dom_filas_actuados.json` (403 filas), `04_dom_filas_casillero.json`, `ACT_386` y `ACT_394`:

1. **`04/09/2026 16:51:04`** (filas `315–316`): `REPARTO VOCALES SALA SOCIAL ADMINISTRATIVA` a la Vocal **`DRA. MARIA ISABEL RUIZ HASSENTEUFEL`** (`GEST7`).
2. **`11/09/2026` (`Auto de Vista N° 157/2026`):** **NO EXISTE EN SIREJ.** Entre el `04/09/2026` y el `16/11/2026` transcurren **73 días de vacío absoluto** de la Sala Social 1ª en SIREJ: cero `AUTO DE VISTA`, cero `DEVOLUCION A SECRETARIA`, cero `NOTIFICACION A PARTES` y cero `DEVOLUCION A JUZGADO DE ORIGEN`.
3. **`21/09/2026 11:09:49`** (fila `332`): Ingresa tu memorial **`Cargo 18324008`** (`Fs. 208–219 vlta.`, recibido en Sala a hrs. `14:45`), el cual **retuvieron 63 días sin pasar a despacho**.
4. **`16/11/2026 07:59:17 / 18:28:19`** (filas `380, 382`) y **`18/11/2026 09:20:28`** (`ACT_386`): Sube y se radica en Sala Social 1ª un **NUEVO Testimonio en efecto devolutivo (`Fs. 131`)**.
5. **`20/11/2026 08:27` (WhatsApp `CCF_002485.pdf`, 4 págs., `TESTIMONIO N° 44/2026`):** Te comunican recién el Auto de Vista fechado `11/09/2026` (**70 días después**), **sin ningún registro de esa notificación en SIREJ**.
6. **`20/11/2026 11:55:19`** (filas `390–391`, 3 horas después de ese WhatsApp): Se sortea el **nuevo Testimonio (`Fs. 131`)** al Vocal Relator **`Dr. Erick Rodrigo Miranda Flores`** — **este nuevo recurso SIGUE PENDIENTE sin Auto de Vista**.
7. **`23/11/2026 19:48:48`** (`ACT_394`, `RHMI1`, notificado el `24/11/2026 17:20:21` con boletas `10110331-131` y `10110331-132`): La propia Sala **confiesa por escrito** que recibió tu memorial `18324008` el `21/09/2026 14:45` y recién lo pasó a despacho el `23/11/2026 14:30` (63 días después), declarando *"No ha lugar"* invocando un Auto de Vista del `11/09` jamás cargado en SIREJ.
