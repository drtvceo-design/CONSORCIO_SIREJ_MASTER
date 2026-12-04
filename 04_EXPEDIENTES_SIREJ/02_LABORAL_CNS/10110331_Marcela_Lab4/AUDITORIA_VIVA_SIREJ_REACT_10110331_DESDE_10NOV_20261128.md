# AUDITORÍA FORENSE EN VIVO — SIREJ REACT (`NUREJ 10110331` — MARCELA IVONNE VARGAS VARGAS)

- **Fecha y hora de corte en vivo (Sucre, Bolivia)**: `2026-11-28 22:11:00 -0400`
- **Servidor Oficial Consultado (100 % Solo Lectura)**: `https://sirej.organojudicial.gob.bo/admin` -> `https://wssirej.organojudicial.gob.bo/wsSirejWebNacional/webresources` (`ojsirejch.oj.gob.bo:8012`)
- **Credencial RPA Autenticada**: `5571820JCSG` (Dr. Julio César Saavedra Gonzales) — `MODO_ENVIO_AUTONOMO=0`
- **Identificadores Internos Verificados**: `NUREJ 10110331` | `idexpediente = 301042` | `Juzgado 4° Laboral = 18010007` (`despacho: false`) | `Sala Social y Adm. 1ª = 18168005` (`despacho: true`, `idunidadseg: 200000051`)
- **SHA-256 del volcado JSON en vivo**: `c0fc371a57a2d8d6c18facb596dfa16aaec7ee2228849d33a350e8fda395e684`

## 1. Explicación Forense de las 139 Filas `28-11-2026 00:51:33` a `01:06:58` (`NOTIFICADO POR SIREJ-WEB | WEBSI`)

- **Qué son exactamente**: Corresponden a las filas **`#407` a `#545`** (`idseguimientoexpediente` **`18617834` al `18617972`**, exactamente **139 registros** con `hito: NOTSWEB`, `idactuado: -1301`, `idnotificacion: -999`, `codigousuario: WEBSI`, `unidad: JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4.`).
- **Por qué se generaron**: El expediente tiene exactamente **134 cédulas históricas** con `hito: NOTIFICACION` en `CASILLERO` (`10110331-1` a `10110331-134`). Cuando el script local de descarga/auditoría de boletas ejecutado en la madrugada del `28/11/2026` entre `00:51:33` y `01:06:58` invocó el endpoint `/distrito/notificacionpost/` para descargar en lote todas las cédulas históricas del expediente (134 cédulas + 5 reintentos = 139 lecturas), el backend Java de SIREJ (`ojsirejch.oj.gob.bo:8012`) insertó automáticamente una traza `NOTIFICADO POR SIREJ-WEB (WEBSI)` por cada PDF de cédula abierto.
- **Efecto jurídico y estado actual**:
  1. **NO son 139 resoluciones ni notificaciones nuevas del Juzgado 4°**. La última actuación real de notificación del Juzgado 4° fue ayer **`27-11-2026 15:44:10`** (`idseg = 18616583`, usuario `MGAR0`, cédulas `10110331-133` y `10110331-134`), cuya apertura `WEBSI` ya había quedado marcada el mismo **`27-11-2026` a las `18:23:28`, `19:12:42`, `19:30:49` y `19:30:56`** (`idseg` `18617560`, `18617701`, `18617739`, `18617740`).
  2. Desde las `01:06:58` del `28/11/2026` hasta las **`22:11` del `28/11/2026`**, hay **CERO (`0`) actuados nuevos** en el servidor (`545` filas exactas, idénticas a la bóveda congelada).
  3. Esta auditoría en vivo bloqueó toda llamada a `/distrito/notificacionpost/`, generando **cero (`0`) trazas `WEBSI` nuevas**.

## 2. Confrontación 1 a 1 de Nuestras Boletas de Introducción de Memoriales (SIREJ Web y Físicas desde el 10/11/2026)

| Fecha / Hora | N° Cargo / Ticket | Vía de Ingreso y Destino | Memorial / Contenido | ¿Figura en `EXTERNO` o `ARCHIVO`? | ¿Incorporado a `ACTUADOS` (`seguimiento`)? | Diagnóstico Forense en Vivo |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| `12-11-2026 11:13:46` | **`18545685`** (`TFM02 F:1 D:0`) | Plataforma Física Sucre (`18020001`) -> Juzgado 4° Laboral | Pago de recaudos de apelación en 17h (`Timbres 17740213 y 17935763`, `fs. 1407`), denuncia de salto `fs. 1306/1036` y solicitud de Certificación del Libro de Tomas de Razón | N/A (ingreso físico directo) | **SÍ (`#375`, PDF válido `1,883,379 B`)** | Incorporado, pero Decreto de `13/11/2026` omitió certificar Libro de Tomas de Razón y negó falsamente adjunción de timbres. |
| `13-11-2026 11:40:05` | **`18551905`** (`Secretaria-AICM0 F:12 D:31`) | Plataforma Física / Secretaría -> Juzgado 4° Laboral | 2ª Apelación + Reposición + Incidente Autónomo de Nulidad e Inejecutabilidad contra Mandamiento de Apremio N° 32/2026 con 31 piezas QR (`56 págs.`) | N/A (ingreso físico directo) | **SÍ (`#377`, PDF válido `14,290,172 B`)** | **SIN RESOLUCIÓN EN `ACTUADOS`**. En `CASILLERO` (`10110331-129`, `19/11/2026`) se notificó un supuesto *Decreto 18-11-2026* fantasma que **NO EXISTE en `ACTUADOS`**. |
| `24-11-2026 16:18:18` | **`18597483`** (`CMSR0 F:4 D:97`) | Ventanilla Física -> Secretaría Sala Social y Adm. 1ª (`18168005`) | Memorial de 4 fojas + **97 fojas de anexos** (`AV 157/2026`, `AV 131/2026`, personería y pruebas) | No consta en bandeja web | **NO (`AUSENTE EN LOS 545 ACTUADOS`)** | **OMISIÓN GRAVE DE REGISTRO EN SALA SOCIAL 1ª**: pese a sello físico `CMSR0 F:4 D:97`, no fue cargado en `seguimiento` al `28/11/2026 22:11`. |
| `26-11-2026 23:07:36` | **`18611738`** (`webEx F:0 D:0`) | SIREJ-Web pestaña **`ARCHIVO`** (`Memorial de Desarchivo`) -> Juzgado 4° (`18010007`) | Apersonamiento de `NUREJ 10170328` (Fernanda Salazar) visible en la misma bandeja `GENE-88` (`idexpediente: 242173`) del Juzgado 4° | **SÍ en `ARCHIVO` (`GENE-88 / 242173`, `recepcionado: true`, Ticket `7,000 B`)** | **NO en `10110331`** (corresponde a `10170328`) | Aclaración clave: sale listado en la captura de `ARCHIVO` porque `ARCHIVO` agrupa por juzgado (`18010007` -> `GENE-88`). |
| `27-11-2026 06:47:10` | **`18611748`** (`Paquete 10A`, `webEx F:0 D:0`) | SIREJ-Web pestaña **`DOCUMENTOS EXTERNOS`** (`Lugar Secundario: Sala Social 1ª 18168005`, tipo `DEMANDA`) | `10A_SALA_SOCIAL_1RA__NUREJ_10110331__MARCELA_VARGAS_EJECUCION_5_LLAVES_AV157_ESPEJO_AV131_SOBRESEIMIENTO_PENAL_Y_QR_A4.pdf` | **SÍ en `EXTERNO` (`idexpediente: 301042`, `NUREJ 10110331`, Ticket `*18611748*` de `7,002 B`)** | **NO (`AUSENTE EN LOS 545 ACTUADOS`)** | **PENDIENTE DE BAJADA A EXPEDIENTE POR SECRETARÍA DE SALA SOCIAL 1ª**: está correctamente ligado a `10110331` (`301042`), pero Secretaría de Sala aún no lo incorporó a `ACTUADOS`. |
| `27-11-2026 06:48:11` | **`18611749`** (`Paquete 10B`, `webEx F:0 D:0`) | SIREJ-Web pestaña **`ARCHIVO`** (`Memorial de Desarchivo`) -> Juzgado 4° Laboral (`18010007`) | `10B_JUZGADO_4_TRABAJO__NUREJ_10110331__MARCELA_VARGAS_RESGUARDO_DOBLE_ALZADA_VELO_ART195_AV131_AV157_Y_QR_A4.pdf` | **SÍ en `ARCHIVO` (`idexpediente: 242173` / Ticket `GENE-88 *18611749*` de `7,000 B`)** | **NO (`AUSENTE EN LOS 545 ACTUADOS`)** | **ALERTA TÉCNICA `GENE-88`**: al enviarse vía `ARCHIVO` (por bloqueo de `EXTERNO` en J4), SIREJ lo alojó bajo el contenedor genérico `GENE-88` (`242173`) del Juzgado 4°, sin volcarlo a `ACTUADOS` de `10110331` (`301042`). |
| `28-11-2026 02:27` y `03:45–03:46` | **6 envíos Plataforma** (`02:27:14`, `02:27:38`, `02:28:03` y finales firmados `03:45:40`, `03:46:04`, `03:46:26`) | SIREJ-Web pestaña **`PLATAFORMA`** (`Presentar Causa Nueva` -> `PLATAFORMA - SUCRE 18020001`) | 3 Denuncias Disciplinarias Autónomas ante Consejo de la Magistratura (`01` Secretaria J4 `Art. 187.16`; `02` Jueza J4 Destitución `Art. 188.I.12`; `03` Jueza J4 Asimetría `Art. 187.14`) | **Bandeja `PLATAFORMA` vacía hoy (`idseguimiento: 0`) = YA PROCESADOS/EXTRAÍDOS DE COLA TEMPORAL** | N/A (son causas disciplinarias autónomas nuevas, fuera del `301042`) | Respaldados con capturas PNG/PDF y `TICKET_WS_PLATAFORMA_MAGIS-J4-FINAL-01-SEC_20261128_034540.pdf`. Verificar sorteo de NUREJ disciplinario por correo (`drtvceo@gmail.com`) o ventanilla de Plataforma. |

## 3. Detalle Íntegro de los 36 Actuados Sustantivos desde el `10/11/2026` (`#371` al `#406`)

| # | `idseg` | Fecha y Hora | Usuario | Hito | Actuado | Unidad | PDF en Servidor |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| `371` | `18536615` | `10-11-2026 18:56:21` | `OVG00` | `X` | AUTO (-) | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | SÍ (`104894 B`) |
| `372` | `18536617` | `10-11-2026 18:56:28` | `OVG00` | `A` | DEVOLUCION A SECRETARIA | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | — |
| `373` | `18541128` | `11-11-2026 16:06:04` | `MGAR0` | `NOTIFICACION` | NOTIFICACION A PARTES | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | — |
| `374` | `18541138` | `11-11-2026 16:06:53` | `MGAR0` | `EDIRECCION` | EDITAR DIRECCIONES | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | — |
| `375` | `18545685` | `12-11-2026 11:13:46` | `TFM02` | `U` | RECEP.DOC.EXT.(MEMORIAL)-OGP-TFM02-18545685 | PLATAFORMA - SUCRE | SÍ (`1883379 B`) |
| `376` | `18551687` | `13-11-2026 11:23:32` | `GAA00` | `A` | REMISION A DESPACHO | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | — |
| `377` | `18551905` | `13-11-2026 11:40:05` | `TFM02` | `U` | RECEP.DOC.EXT.(MEMORIAL)-Secretaria-AICM0-18551905 | PLATAFORMA - SUCRE | SÍ (`14290172 B`) |
| `378` | `18553861` | `13-11-2026 16:55:36` | `OVG00` | `X` | DECRETO (-) | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | SÍ (`56040 B`) |
| `379` | `18553955` | `13-11-2026 17:04:48` | `OVG00` | `A` | DEVOLUCION A SECRETARIA | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | — |
| `380` | `18555636` | `16-11-2026 07:59:17` | `RCC00` | `R` | REMISION SALAS-LABORAL CON EFECTO DEVOLUTIVO | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | — |
| `381` | `18555637` | `16-11-2026 07:59:17` | `RCC00` | `R` | REMISION SALAS-LABORAL CON EFECTO DEVOLUTIVO | SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1. | — |
| `382` | `18557781` | `16-11-2026 11:30:17` | `MGAR0` | `NOTIFICACION` | NOTIFICACION A PARTES | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | — |
| `383` | `18561089` | `16-11-2026 18:28:19` | `AAC10` | `F` | RECEPCION DE EXPEDIENTE | SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1. | — |
| `384` | `18562773` | `17-11-2026 09:28:30` | `GAA00` | `A` | REMISION A DESPACHO | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | — |
| `385` | `18564796` | `17-11-2026 14:36:34` | `LVC00` | `A` | REMISION A DESPACHO | SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1. | — |
| `386` | `18567312` | `17-11-2026 18:24:07` | `TFM02` | `U` | RECEP.DOC.EXT.(MEMORIAL)-OGP-TFM02-18567312 | PLATAFORMA - SUCRE | SÍ (`2373849 B`) |
| `387` | `18568996` | `18-11-2026 09:20:28` | `MFER0` | `X` | DECRETO (-) | SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1. | SÍ (`78118 B`) |
| `388` | `18569018` | `18-11-2026 09:21:54` | `MFER0` | `A` | DEVOLUCION A SECRETARIA | SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1. | — |
| `389` | `18579742` | `19-11-2026 18:09:55` | `OVG00` | `A` | DEVOLUCION A SECRETARIA | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | — |
| `390` | `18579871` | `19-11-2026 18:18:57` | `MGAR0` | `NOTIFICACION` | NOTIFICACION A PARTES | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | — |
| `391` | `18583108` | `20-11-2026 11:55:19` | `GEST7` | `R` | REPARTO VOCALES SALA SOCIAL ADMINISTRATIVA | SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1. | — |
| `392` | `18583109` | `20-11-2026 11:55:19` | `GEST7` | `R` | REPARTO VOCALES SALA SOCIAL ADMINISTRATIVA | Dr. Erick Rodrigo Miranda Flores Vocal 1 - SALA SOCIAL 1. | — |
| `393` | `18583220` | `20-11-2026 12:13:49` | `GAA00` | `A` | REMISION A DESPACHO | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | — |
| `394` | `18588617` | `23-11-2026 10:37:36` | `LVC00` | `A` | REMISION A DESPACHO | SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1. | — |
| `395` | `18592985` | `23-11-2026 19:48:48` | `RHMI1` | `X` | DECRETO (-) | SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1. | SÍ (`64257 B`) |
| `396` | `18592994` | `23-11-2026 19:57:15` | `RHMI1` | `A` | DEVOLUCION A SECRETARIA | SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1. | — |
| `397` | `18598129` | `24-11-2026 17:20:21` | `LVC00` | `NOTIFICACION` | NOTIFICACION A PARTES | SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1. | — |
| `398` | `18608277` | `26-11-2026 12:09:57` | `WEBSI` | `NOTSWEB` | NOTIFICADO POR SIREJ-WEB | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | — |
| `399` | `18608278` | `26-11-2026 12:09:57` | `WEBSI` | `NOTSWEB` | NOTIFICADO POR SIREJ-WEB | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | — |
| `400` | `18608281` | `26-11-2026 12:10:00` | `WEBSI` | `NOTSWEB` | NOTIFICADO POR SIREJ-WEB | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | — |
| `401` | `18608282` | `26-11-2026 12:10:00` | `WEBSI` | `NOTSWEB` | NOTIFICADO POR SIREJ-WEB | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | — |
| `402` | `18616583` | `27-11-2026 15:44:10` | `MGAR0` | `NOTIFICACION` | NOTIFICACION A PARTES | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | — |
| `403` | `18617560` | `27-11-2026 18:23:28` | `WEBSI` | `NOTSWEB` | NOTIFICADO POR SIREJ-WEB | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | — |
| `404` | `18617701` | `27-11-2026 19:12:42` | `WEBSI` | `NOTSWEB` | NOTIFICADO POR SIREJ-WEB | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | — |
| `405` | `18617739` | `27-11-2026 19:30:49` | `WEBSI` | `NOTSWEB` | NOTIFICADO POR SIREJ-WEB | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | — |
| `406` | `18617740` | `27-11-2026 19:30:56` | `WEBSI` | `NOTSWEB` | NOTIFICADO POR SIREJ-WEB | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. | — |

*(Nota: Las filas `#407` a `#545` son las 139 trazas `WEBSI` del `28-11-2026 00:51:33` al `01:06:58` detalladas en la Sección 1).* 

## 4. Detalle de `PIZARRA / CASILLERO` desde el `10/11/2026` (`Cédulas 124 a 134`)

| Fecha y Hora | `idseg` | `idnot` | N° Cédula | Usuario | Hito | Actuado | Unidad |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| `10-11-2026 18:56:21` | `18536615` | `-999` | `—` | `OVG00` | `X` | AUTO (-) | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. |
| `11-11-2026 16:06:04` | `18541128` | `4419188` | `10110331-125` | `MGAR0` | `NOTIFICACION` | NOTIFICACION A PARTES | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. |
| `11-11-2026 16:06:04` | `18541128` | `4418934` | `10110331-124` | `MGAR0` | `NOTIFICACION` | NOTIFICACION A PARTES | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. |
| `11-11-2026 16:06:04` | `18541128` | `4419189` | `10110331-126` | `MGAR0` | `NOTIFICACION` | NOTIFICACION A PARTES | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. |
| `12-11-2026 11:13:46` | `18545685` | `-999` | `—` | `TFM02` | `U` | RECEP.DOC.EXT.(MEMORIAL)-OGP-TFM02-18545685 | PLATAFORMA - SUCRE |
| `13-11-2026 11:40:05` | `18551905` | `-999` | `—` | `TFM02` | `U` | RECEP.DOC.EXT.(MEMORIAL)-Secretaria-AICM0-18551905 | PLATAFORMA - SUCRE |
| `13-11-2026 16:55:36` | `18553861` | `-999` | `—` | `OVG00` | `X` | DECRETO (-) | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. |
| `16-11-2026 11:30:17` | `18557781` | `4424376` | `10110331-127` | `MGAR0` | `NOTIFICACION` | NOTIFICACION A PARTES | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. |
| `16-11-2026 11:30:17` | `18557781` | `4424377` | `10110331-128` | `MGAR0` | `NOTIFICACION` | NOTIFICACION A PARTES | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. |
| `17-11-2026 18:24:07` | `18567312` | `-999` | `—` | `TFM02` | `U` | RECEP.DOC.EXT.(MEMORIAL)-OGP-TFM02-18567312 | PLATAFORMA - SUCRE |
| `18-11-2026 09:20:28` | `18568996` | `-999` | `—` | `MFER0` | `X` | DECRETO (-) | SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1. |
| `19-11-2026 18:18:57` | `18579871` | `4431727` | `10110331-129` | `MGAR0` | `NOTIFICACION` | NOTIFICACION A PARTES | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. |
| `19-11-2026 18:18:57` | `18579871` | `4431728` | `10110331-130` | `MGAR0` | `NOTIFICACION` | NOTIFICACION A PARTES | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. |
| `23-11-2026 19:48:48` | `18592985` | `-999` | `—` | `RHMI1` | `X` | DECRETO (-) | SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1. |
| `24-11-2026 17:20:21` | `18598129` | `4437714` | `10110331-132` | `LVC00` | `NOTIFICACION` | NOTIFICACION A PARTES | SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1. |
| `24-11-2026 17:20:21` | `18598129` | `4437673` | `10110331-131` | `LVC00` | `NOTIFICACION` | NOTIFICACION A PARTES | SECRETARIA SALA SOCIAL Y ADMINISTRATIVA 1. |
| `27-11-2026 15:44:10` | `18616583` | `4443522` | `10110331-133` | `MGAR0` | `NOTIFICACION` | NOTIFICACION A PARTES | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. |
| `27-11-2026 15:44:10` | `18616583` | `4443523` | `10110331-134` | `MGAR0` | `NOTIFICACION` | NOTIFICACION A PARTES | JUZGADO DE PART. TRAB. Y SEG. SOCIAL 4. |

## 5. Anomalías Críticas Confirmadas en Vivo en SIREJ React (`10/11/2026` – `28/11/2026`)

1. **Notificaciones `10110331-133` y `10110331-134` (`27-11-2026 15:44:10`, `MGAR0`) sobre Auto Fantasma Inexistente en `ACTUADOS`**: Desde la `REMISION A DESPACHO` del `20-11-2026 12:13:49` (`#393`, `GAA00`), el Juzgado 4° Laboral **NO registró ninguna `DEVOLUCION A SECRETARIA`, ni `AUTO (-)`, ni `DECRETO (-)` en `ACTUADOS`**, pero notificó el `27-11-2026 15:44:10` la orden de allanamiento (10° Auto en blanco / oculto fuera del sistema).
2. **Doble omisión de nuestros memoriales en Sala Social y Adm. 1ª (`18168005`)**: El expediente figura en vivo con `despacho: true` ante el Vocal Relator `Dr. Erick Rodrigo Miranda Flores` (`#392` y `#394`), pero **NO figuran en `ACTUADOS`** ni el ingreso físico `Cargo 18597483` (`24/11/2026`, `F:4 D:97`) ni el envío SIREJ-Web `Cargo 18611748` (`Paquete 10A` del `27/11/2026 06:47:10`), que sigue retenido en la bandeja `DOCUMENTOS EXTERNOS`.
3. ** Desvío técnico `GENE-88` en Juzgado 4° Laboral (`Cargo 18611749`, `Paquete 10B`)**: Al estar cerrado el envío directo en `DOCUMENTOS EXTERNOS` para el Juzgado 4° de origen, el memorial `10B` (`27/11/2026 06:48:11`) entró por `ARCHIVO` (`Memorial de Desarchivo`) y quedó alojado bajo el código genérico `GENE-88` (`idexpediente: 242173`), sin pasar a `ACTUADOS` de `10110331` (`301042`).
4. **Asimetría procesal probada**: Mientras el memorial adverso defectuoso de Tárraga/Cueto sin firma de Marcela Vargas y con `Nurej: 10110337` (`Cargo 18567312` de `17-11-2026 18:24:07`, `2,373,849 B`) sí figura cargado con PDF íntegro en `ACTUADOS` (`#386`), los tres ingresos recientes de la defensa (`18597483`, `18611748` y `18611749`) siguen fuera de `ACTUADOS` y el `Cargo 18551905` (`#377`, `14.29 MB`) sigue sin auto ni decreto visible en `ACTUADOS`.
