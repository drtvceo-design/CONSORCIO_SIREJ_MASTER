# BITÁCORA Y MEMORIA COMPARTIDA MULTICUENTA — CONSORCIO_SIREJ_MASTER

- **Documento Maestro en Google Drive (3 cuentas operativas SIREJ):**
  [BITACORA_MEMORIA_COMPARTIDA_MULTICUENTA_CONSORCIO_SIREJ](https://docs.google.com/document/d/1WObyxSy6Th5XgGiwZF5AkHCWwb6SJRyhs3fUZ3u7UDk/edit)
- **Puente Vivo y Matriz Maestra (`drtvceo@gmail.com` 30 TB):**
  - [ESTADO_VIVO.md](https://docs.google.com/document/d/1ikcbVBdXwaYI7wkshn2YrtBDuOyIN2w3wFvQxchmMPU/edit?usp=drivesdk&ouid=112295488381589842052)
  - [Matriz_Maestra_Auditoria_SIREJ_RPA_5571820JCSG_45_NUREJs](https://docs.google.com/spreadsheets/d/1YfxGNpqXtrg9Yt6fU31HpDJ-KnZxFPn97fx6LigTCFU/edit?usp=drivesdk&ouid=112295488381589842052)
- **Espejo Local en Mac:**
  `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/BITACORA_MULTICUENTA_HANDOFF.md`
- **Última Actualización:** `2026-11-30 23:25:00 -04:00` (Sucre, Bolivia)

## 1. Cuentas Operativas SIREJ y Gobernanza de Seguridad (`30/11/2026`)

| Cuenta de Google | Rol Operativo | Estado en Puente Vivo y Bitácora |
| :--- | :--- | :--- |
| `drtvceo@gmail.com` | Propietaria (30 TB), SIREJ principal, 4 puertas únicas y Matriz 45 NUREJs | Propietaria del puente vivo / Invitación Editora emitida en Bitácora |
| `delatapiaemir@gmail.com` | Respaldo laboral/CNS (`CONSTITUCION CENTENIAL`, `PODER CENTENIAL`, `242-2022`) | Editora del puente vivo / Invitación Editora emitida en Bitácora |
| `drignaciodelatv@gmail.com` | Sesión actual, propietaria de Bitácora y lanzadores Antigravity | Propietaria y Editora activa |

- **Cuentas propias adicionales del ecosistema (pendientes de definición de alcance 3 vs. 6 cuentas):** `drtapiavargas@gmail.com`, `drdelatapia@gmail.com` y `repositorios.panacea@gmail.com` (vinculadas en `sync_drive_multicuenta.sh`).
- **Exclusión estricta de terceros externos:** `ivanitzc011@gmail.com` (`Nimu.zip`) y `ramonalcaidelfb@gmail.com` (`Prompts Influencer IA.pdf`) permanecen excluidos de todo permiso o carpeta del consorcio.
- **Regla estricta de autobloqueo manual SIREJ (`ACCESO_SIREJ_MANUAL.json`):** En `/Users/kuchimac/CONSORCIO_SIREJ_MASTER`, las sesiones automatizadas de Chrome CDP (`:9222`) permanecen **bloqueadas por defecto** (`"acceso_autorizado": false` vía `guardia_acceso_sirej.py`). Prohibido abrir o reconectar sesiones automatizadas salvo instrucción expresa del usuario en la sesión activa; no modificar `cerebro_sirej.db` ni `MEMORIA_ESTADO_ACTUAL.md`.

## 2. Estado Vivo del Ecosistema al `30/11/2026` (`45 NUREJs`, `72 Envíos` y `4 Puertas Únicas`)

1. **4 Puertas Únicas en `Mi unidad` (`ESTADO_VIVO.md`):**
   - `00_BANDEJA_WHATSAPP_UNICA` (descargas automáticas WhatsApp Redmi DriveSync + MacBook).
   - `00_ESCANEOS_FOTOS_PDF_TABLET` (subida directa CamScanner / fotos de juzgados).
   - `00_POR_CLASIFICAR_CON_IGNACIO` (archivos sin NUREJ explícito, cero pérdida).
   - `00_SIREJ_EXPEDIENTES_ACTUALIZADOS_VIVO` (`cerebro_sirej.db`, `00_BANDEJA_CONSULTOR_CHUQUISACA`, `04_EXPEDIENTES_ACTUALIZADOS`, `99_CUARENTENA_DUPLICADOS_SHA256`).
2. **KPIs Verificados en `Matriz_Maestra_Auditoria_SIREJ_RPA_5571820JCSG_45_NUREJs` (`7.011` filas XHR):**
   - **45 NUREJs totales:** **19 habilitados** en `ACTUADOS` con `RPA 5571820JCSG` y **26 no habilitados/bloqueados** (`20` sin alta en Secretaría `idexpediente=-999` + `6` penales/clonados/Acción de Libertad).
   - **4.478 filas en `ACTUADOS`**, **2.488 notificaciones en `CASILLERO`** y **72 envíos judiciales registrados** (`20` en `DOCUMENTOS EXTERNOS`, `41` en `ARCHIVO / DESARCHIVO` y `11` en `PLATAFORMA / CAUSA NUEVA`).
3. **Casa Pokonas (`NUREJ 1070782`, Juzgado 8° Civil):** Decretos de `27/11/2026` a `fs. 691` y `fs. 697` listos para recojo de oficios SERECI y SEGIP (duplicado `1070782(1).pdf` en `99_CUARENTENA_DUPLICADOS_SHA256`).

## 3. Síntesis Forense Actualizada en `NUREJ 10147359` (Banco Ganadero S.A.) al `30/11/2026`

- **Estado SIREJ (`28–30/11/2026`):** `788` filas en `ACTUADOS`, `585` en `CASILLERO`, `10` cargos en `DOCUMENTOS EXTERNOS`, último evento `28/11/2026 15:24:31 NOTIFICADO SIREJ-WEB J7`.
  - **Sala Civil, Comercial y Social 2ª:** Paquetes `02A` (`18608457`), `02B` (`18608463`), `02C` (`18608472`) y `02D` (`18608522`) figuran como `Bajo_a_ACTUADOS: SI` (`Proveído Decreto 27-11 12:48, ratif. física 18615912`); **`02E` (`18615281`, `27/11 13:35:33`) sigue en `Bajo_a_ACTUADOS: NO`**.
  - **Juzgado 7° Civil:** Siguen en `Bajo_a_ACTUADOS: NO` los paquetes **`02F` (`18615286`), `02G` (`18615289`), `02H` (`18615298`)** del `27/11/2026` y **dos nuevos cargos del domingo `29/11/2026`**: **`18618093`** (`09:43:51`, `INCIDENTE: Incidente de Nulidad J7`) y **`18618094`** (`09:45:06`, `INFORMES: Arrime de Informes y Pruebas J7`).
- **Cierre íntegro del cuarteto de `24/06/2026` (`/Users/kuchimac/Desktop/analisis ganadero/`):**
  1. `Sirej-AUTO (-)24-06-2026 19_46_56.pdf` (`rechaza a marvin.ganaderopdf`): Rechaza `fs. 796–797` de Marvin Gilmar Medrano Chamoso bajo Art. 35.I CPC pese a que en `Lista Partes` SIREJ (`ESTGAN O NO ESTAN MARVIN Y YOSELIN GANADERO .pdf`) tanto Marvin Medrano como Yoselin Rosales figuran como `TERCERO` (y Lucía Vargas como `DENUNCIANTE`), mientras el juzgado admitió a Rivero y Avendaño litigando con `Poder 365/2020` revocado el `20/05/2025` (`E.P. 334/2025`, Pág. 39/50 SEPREC `1199780/2026`, QR `9W29XVMAN6`).
  2. `Sirej-AUTO (-)24-06-2026 20_16_51.pdf` (`fs. 1085v–1086`): Tiene `fs. 1034–1043` y `fs. 1068–1085` *"por no presentado"* declarando expresamente no entrar al fondo (desmintiendo el Decreto de `22/10/2026` `fs. 2190–2191`).
  3. `Sirej-AUTO (-)24-06-2026 20_37_31.pdf` (`fs. 1108–1111`): Multa con `Bs. 500` dando por cierta una renovación SEPREC `2023/2024` desmentida por el Libro 21 Pág. 49/50 de SEPREC (`0` renovaciones en `2023` y `2024`; primera renovación `22/05/2025`, Reg. `2402725` tras `722` días caduca).
  4. `Sirej-DECRETO (OBSERVADA)24-06-2026 20_37_52.pdf`: Observa `fs. 1111–1112` por 1 día.
- **Impugnación lista en Sala Civil 2ª (Vocal Relatora Dra. Sandra Medrano Bautista / Pdte. Abog. Hugo B. Córdova Egüez):** Rechazo de plano de los escritos bancarios `18560141` (`16/11`) y `18610753` (`26/11`, notificado en Cédulas `10147359-237, 238, 239`) por falta de personería (`Poder 365/2020` revocado), refutación de la supuesta caducidad de `fs. 1432` con el Cargo `18547083` de `13/11/2026` (Art. 226.V CPC) y exigencia de bajada inmediata de `02E` (`18615281`).

## 4. Registro Cronológico de Relevos

| Fecha y Hora (Sucre) | Cuenta Activa | Caso / NUREJ | Trabajo Ejecutado | Punto Exacto Pendiente |
| :--- | :--- | :--- | :--- | :--- |
| `2026-11-28 21:35 -04:00` | `drignaciodelatv@gmail.com` | `10147359` y Sala Social (`18168005` / `18168009`) | Registrado 5° skill `organizador-documentos-boveda` e incorporadas Secciones 8 y 9 en la Bitácora con dictamen SEPREC `1199780/2026`, CIC ASFI `1476065720` y memoriales `18560141` / `18610753`. | Sincronizar corte del `30/11/2026` y cerrar lectura de `rechaza a marvin.ganaderopdf`. |
| `2026-11-30 23:25 -04:00` | `drignaciodelatv@gmail.com` | Ecosistema `45 NUREJs` + `10147359` + `1070782` | Sincronizada Sección 10 en Google Doc y espejo local con `ESTADO_VIVO.md`, Matriz `45 NUREJs` (`72` envíos), cargos `18618093` y `18618094` (`29/11`), lectura íntegra de `Sirej-AUTO (-)24-06-2026 19_46_56.pdf` y permisos para las 3 cuentas SIREJ. | 1) Confirmar alcance de cuentas (`3` operativas SIREJ vs. `6` del ecosistema) y si se amplían los lanzadores en 1 clic. 2) Exigir bajada a `ACTUADOS` de `02E` en Sala 2ª y `02F–02H` + `18618093/18618094` en J7; recoger oficios en J8 (`1070782`). |
