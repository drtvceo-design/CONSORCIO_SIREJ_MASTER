# AUDITORÍA INTEGRAL DEL ECOSISTEMA CONSORCIO_SIREJ_MASTER Y ANTIGRAVITY
**Fecha y hora de corte:** 30 de noviembre de 2026 · 17:12 (-04:00)  
**Ámbito auditado:** `/Users/kuchimac/CONSORCIO_SIREJ_MASTER`, `cerebro_sirej.db`, `~/.gemini/config` (plugins, skills, rules, MCP), `.agent/` (54 agentes especializados), `~/.gemini/antigravity/scratch` (bóvedas, proyectos por NUREJ, AVA, plantilla A4, Saga Kuchiuya), Carpeta Roja de Impresión, Chrome CDP, LaunchAgents, Google Drive local y Git.  
**Modalidad:** 100% solo lectura / verificación directa en disco, SQLite y procesos activos. Cero envíos SIREJ y cero modificaciones destructivas ejecutadas.

---

## 1. Resumen Ejecutivo (Semáforo General)

| Componente | Estado | Métrica Verificada | Hallazgo Principal |
| :--- | :---: | :--- | :--- |
| **Base de Datos `cerebro_sirej.db`** | 🟢 ÍNTEGRA | `6,20 MB` · `PRAGMA integrity_check = ok` · 15 tablas | 45 NUREJs, 7.011 actuados, 57 envíos únicos, 111 PDFs en disco (0 faltantes). |
| **Plugins, Agentes y Skills** | 🟢 OPERATIVO | 30 plugins globales + 1 plugin workspace · 54 agentes NUREJ · 176 skills | 0 JSON rotos, 54/54 agentes con frontmatter válido y nombres únicos. |
| **Symlinks del Workspace SIREJ** | 🟢 100% SANOS | `1.564` enlaces simbólicos verificados | `0` enlaces rotos en índices, cargos y hub de interconexión. |
| **Scripts Python del Workspace** | 🟢 SIN ERRORES | `38` scripts `.py` en raíz | `0` errores de sintaxis (`py_compile`). |
| **Voz Neuronal AVA y Central Tokens** | 🟢 ACTIVOS | `45/45` cápsulas AVA · `guardian-dictado` (PID 1860) · `central-tokens` (`:8080`) | Operativos y sin errores actuales en `guardian_dictado.err`. |
| **Carpeta Roja de Impresión** | 🔴 **CRÍTICO** | `17` PDFs (0 auxiliares sueltos) | **5 PDFs de Banco Ganadero (`10147359`, J7° Civil) mal rotulados como `10110331` (J4° Trabajo).** |
| **Automatización SIREJ (LaunchAgents + CDP)** | 🔴 **CONFLICTO** | 2 LaunchAgents + `BLOQUEO_NUREJ_FIJO=10110331` + CDP en `[::1]:9222` | `com.consorcio.sirej.autonomo` falla (exit `1`); CDP solo escucha en IPv6 `[::1]:9222`, no en `127.0.0.1:9222`. |
| **Auditoría de Documentos y Cruces DB** | 🟡 PENDIENTE | `111/111` PDFs con `auditado=0` · `auditoria_archivos=0` | `14` boletas en `RECEPCION_NO_DETERMINADA`, `14` sin proveído (`10` en plazo + `4` en despacho). |
| **Git, Entornos y Higiene de Disco** | 🟡 MEJORABLE | `830` cambios sin commit · `5,2 GB` workspace · `83 GiB` libres | 2 venvs (`1,1 GB`), 2 perfiles Chrome (`2,2 GB`), 3 carpetas vacías, 1 symlink roto en Kuchiuya. |

---

## 2. Hallazgos Críticos que Requieren Atención Inmediata

### 🔴 Crítico 1 — 5 PDFs de Banco Ganadero (`NUREJ 10147359`) mal rotulados como Marcela Vargas (`NUREJ 10110331`) en Carpeta Roja
En `/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS`, los siguientes **5 archivos** llevan en su nombre de archivo `ENVIAR_AL_JUZGADO_4_TRABAJO__NUREJ_10110331__`, pero su contenido real verificado con extracción directa de texto pertenece íntegramente al **`NUREJ 10147359` (Banco Ganadero S.A. — Juzgado Público Civil y Comercial N° 7 de Sucre)**:

1. `ENVIAR_AL_JUZGADO_4_TRABAJO__NUREJ_10110331__COMPROBANTE_SIREJ_18615286_A4.pdf` (`92 págs.`, `6.020 KB`) → Contenido real: `NUREJ: 10147359 (EXP. N° 90/2023 · EN ALZADA SALA CIVIL 2ª REG. FS. 3346–3352) SEÑORA JUEZA PÚBLICO CIVIL Y COMERCIAL N° 7`.
2. `ENVIAR_AL_JUZGADO_4_TRABAJO__NUREJ_10110331__COMPROBANTE_SIREJ_18615289_A4.pdf` (`16 págs.`, `1.492 KB`) → Contenido real: `NUREJ: 10147359 (TERCERA ACREEDORA PREFERENTE ASIENTO B-2 · $US. 50.000,00) SEÑORA JUEZA PÚBLICO CIVIL Y COMERCIAL N° 7` (Lucía Vargas Sandoval).
3. `ENVIAR_AL_JUZGADO_4_TRABAJO__NUREJ_10110331__COMPROBANTE_SIREJ_18615298_A4.pdf` (`44 págs.`, `5.389 KB`) → Contenido real: `NUREJ: 10147359 (TUTELA SUPERIOR DE LAS NIÑAS CLOE [16] Y ALANA [5] · LEY N° 548) SEÑORA JUEZA PÚBLICO CIVIL Y COMERCIAL N° 7` (Yoselin Rosales).
4. `ENVIAR_AL_JUZGADO_4_TRABAJO__NUREJ_10110331__COMPROBANTE_SIREJ_18618093_A4.pdf` (`1 pág.`, `6 KB`) → Contenido real: Boleta SIREJ `*18618093*` del `29/11/2026 09:43:51` para **`10147359` — `JUZGADO PUBLICO CIVIL 7`**.
5. `ENVIAR_AL_JUZGADO_4_TRABAJO__NUREJ_10110331__COMPROBANTE_SIREJ_18618094_A4.pdf` (`1 pág.`, `6 KB`) → Contenido real: Boleta SIREJ `*18618094*` del `29/11/2026 09:45:06` para **`10147359` — `JUZGADO PUBLICO CIVIL 7`**.

**Acción recomendada:** Renombrar los 5 PDFs inmediatamente con el prefijo `ENVIAR_AL_JUZGADO_7_CIVIL__NUREJ_10147359__...` antes de imprimir o presentar en ventanilla, evitando riesgo de cruce procesal con el Juzgado 4° del Trabajo (`10110331`).

---

### 🔴 Crítico 2 — Doble LaunchAgent SIREJ en conflicto con `BLOQUEO_NUREJ_FIJO=10110331` y Chrome CDP solo en IPv6
1. **Candado activo desde `27/11/2026 18:49:17`:** `BLOQUEO_NUREJ_FIJO.json` mantiene bloqueada la rotación en `10110331`.
   - `com.kuchimac.sirej.autonomo` (`gestor_sirej.py --sincronizar`, 08:30 y 15:00) respeta el candado limpiamente (exit `0`), por lo que la sincronización automática de los otros 44 NUREJs está pausada desde el `27/11/2026 15:06` (solo hubo barrido manual aislado el `29/11 14:49`).
   - `com.consorcio.sirej.autonomo` (`agente_autonomo_sirej.py --ciclo`, cada 30 min) **aborta con `RuntimeError`** (`exit code 1`) al intentar cambiar a `10147359`, y adicionalmente registra advertencia `No hay pestaña autenticada en /admin y .env no contiene SIREJ_RPA_PASS` (solo sincroniza Drive en reposo).
2. **Desajuste de socket CDP (`IPv6` vs `IPv4`):**
   - Chrome está corriendo con `--user-data-dir=/Users/kuchimac/CONSORCIO_SIREJ_MASTER/.chrome_sirej_cdp --remote-debugging-port=9222` (4 pestañas de `https://sirej.organojudicial.gob.bo/admin` abiertas), pero escucha únicamente en **`TCP [::1]:9222` (IPv6)**.
   - Toda llamada a `http://127.0.0.1:9222` (IPv4) recibe `Errno 61 Connection refused`, mientras `http://[::1]:9222/json/list` responde OK.
3. **Dualidad de perfiles Chrome:**
   - La regla global apunta a `/Users/kuchimac/sirej_chrome_perfil_fijo` (`20 MB`), pero el Chrome activo con sesión SIREJ utiliza `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/.chrome_sirej_cdp` (`2,2 GB`).

**Acción recomendada:**
- Definir si se levanta o mantiene `BLOQUEO_NUREJ_FIJO.json` en `10110331`.
- Dejar un único LaunchAgent de sincronización SIREJ (o ajustar `agente_autonomo_sirej.py` para respetar el candado sin `RuntimeError`).
- Conectar los scripts CDP a `localhost:9222` / fallback `[::1]:9222`, o lanzar Chrome con `--remote-debugging-address=127.0.0.1`.

---

### 🔴 Crítico 3 — Cola de Auditoría Documental y Boletas Sin Proveído en `cerebro_sirej.db`
- **`sirej_documentos_descargados` (`111` PDFs de `18` NUREJs):** los `111/111` archivos existen físicamente en `documentos_entrada/` y bóveda, pero el **100% (`111`) tiene `auditado = 0`** y la tabla `auditoria_archivos` tiene **`0` registros**.
- **`sirej_cruces_boletas` (`45` registros):**
  - `RECEPCIONADO_Y_PROVEIDO_OK`: `17`
  - `RECEPCION_NO_DETERMINADA`: `14`
  - `RECEPCIONADO_EN_PLAZO_SIN_PROVEER`: `10`
  - `RECEPCIONADO_EN_DESPACHO_SIN_PROVEIDO`: `4`
  - Columna `alerta_juridica`: vacía en `45/45`.

---

## 3. Auditoría Detallada por Capa del Ecosistema

### 3.1 Núcleo SIREJ y Base de Datos (`cerebro_sirej.db`)
- **Ubicación:** `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/cerebro_sirej.db` (`6.201.344 bytes`, integridad `ok`).
- **Distribución de los `45` procesos por estado:**
  - `BLOQUEADO_SIN_ENVIO`: `20`
  - `HABILITADO`: `19`
  - `FUERO_PENAL_EFORO_MP`: `2` (`110101022600186`, `11010150187335`)
  - `APERSONADO_ARCHIVO (JUZGADO PUBLICO CIVIL 7)`: `1` (`10191502-1`)
  - `APERSONADO_ARCHIVO (JUZGADO PUBLICO CIVIL 14)`: `1` (`10151264`)
  - `SOLO_AUDITORIA_BLOQUEADO`: `1` (`1010169733`) — *Nota: `10172230` y `102200842` figuran como `BLOQUEADO_SIN_ENVIO`, aunque en sus agentes custodios están bloqueados solo-auditoría; conviene homogeneizar su estado a `SOLO_AUDITORIA_BLOQUEADO` en SQLite.*
  - `PENDIENTE`: `1` (`50133091` Nayeli Huarachi Penal, sin fecha de revisión).
- **Distribución por fuero:** `01_CIVIL` (2), `01_CIVIL_BANCARIO` (14), `02_LABORAL` (1), `02_LABORAL_CNS` (16), `03_FAMILIA` (1), `04_MAGISTRATURA_DISCIPLINARIO` (7), `05_CONSTITUCIONAL_PENAL` (3), `05_PENAL_CONST` (1). *(Sugerencia de normalización: unificar `05_PENAL_CONST` en `05_CONSTITUCIONAL_PENAL`).*
- **Tablas especializadas:** `marcela_10110331_actuados` (`476`), `marcela_10110331_custodia` (`19`), `marcela_10110331_memoriales_auditados` (`11`), `marcela_10110331_alzadas` (`6`), `franklin_frentes` (`6`), `magistratura_expedientes` (`4`), `whatsapp_evidencias` (`434`), `envios_unicos` (`57`).
- **Memoria compartida multi-modelo (`memoria_compartida_modelos`):** 55 registros previos a esta auditoría (IDs `1` a `60`, con salto histórico `41–45`). `MEMORIA_COMPARTIDA_MODELOS.md` estaba rezagado en ID `57` (hoy se crearon IDs `58`, `59` y `60`); al registrar este informe vía `memoria_modelos_db.py` quedará sincronizado al instante.

### 3.2 Plugins, Agentes, Skills y Servidores MCP
- **Plugins globales (`~/.gemini/config/plugins/`):** **30 plugins** (`168 skills`, `19 agents`, `14 rules`, `0` JSON inválidos).
  - *Detalle de configuración:* 21 entradas habilitadas en `config.json` (incluyendo `swarm` built-in); 10 plugins locales (`boveda-saga-kuchiuya-multicuenta`, `carla-loayza-...`, `destrabador-alzadas-dossier-a4`, `ecosistema-digital-panacea`, `frente-banco-ganadero-juzgado7`, `frente-marcela-vargas-juzgado4-laboral-penal`, `juzgado3-supremacia-...`, `organizador-recursos-procesales`, `perfil-legal-es`, `recopilador-documental-forense`) cargan directamente desde disco sin entrada explícita en `config.json`.
- **Skills globales independientes (`~/.gemini/config/skills/`):** **8 skills** activas.
- **Plugin nativo del workspace (`.agent/plugins/agentes-especializados-por-nurej/`):** versión `2026.11.29-consolidado`, **54 agentes `.md`**, 54/54 con frontmatter válido y nombres únicos; respaldados por `16` workflows en `.agent/workflows/`, `45` fichas en `.agent/especialistas/por_nurej/` y `2` reglas en `.agent/rules/`.
- **Servidores MCP (`~/.gemini/config/mcp_config.json`):** 6 configurados y habilitados (`courtroom5`, `legalzoom`, `gopls-mcp-server`, `hostinger-domains`, `hostinger-dns`, `hostinger-billing`), más MCPs de plugins (`context7`, `data-agent-kit-plugin`, `gemini-api`).
  - *Nota:* `servidor_mcp_consorcio.py` existe en la raíz de `CONSORCIO_SIREJ_MASTER`, pero no está registrado en `mcp_config.json` (si se desea exponer el SQLite/SIREJ vía MCP en otros clientes, falta registrarlo).

### 3.3 Bóvedas, Enlaces Simbólicos, Google Drive y Servicios Locales
- **Enlaces simbólicos en `CONSORCIO_SIREJ_MASTER`:** `1.564/1.564` válidos (`0` rotos):
  - `00_INDICE_SYMLINKS_POR_NUREJ`: `1.340`
  - `03_CARGOS_ENVIADOS`: `213`
  - `00_ECOSISTEMA_UNIFICADO_INTERCONEXION`: `11` (todos `[OK]`, conectando Biblioteca de Leyes Bolivia, Colab, NotebookLM, Plugin Docs y las 3 cuentas Drive).
- **Bóveda Saga Kuchiuya (`~/.gemini/antigravity/scratch/00_BOVEDA_CENTRAL_SAGA_KUCHIUYA_ARIPLANTEATER`):** `69` symlinks, **`1` roto**: `08_SAGA_PILDORITA_OSMARO_PUTADON_MILEI_CHELO/18_Kuchiuya_NFT_Javier_Milei_Mi_Vieja_Riel.png`.
- **Google Drive local (`~/Library/CloudStorage/`):** 3 cuentas montadas activas (`drtvceo@gmail.com`, `drignaciodelatv@gmail.com`, `delatapiaemir@gmail.com`). Las otras 3 cuentas del plan Kuchiuya (`drtapiavargas`, `drdelatapia`, `repositorios.panacea`) no están montadas localmente en CloudStorage.
- **Voz AVA (`~/.gemini/antigravity/scratch/voz_juridica/`):** `hablar.sh` ejecutable, `cabina_ava.html` OK, `45/45` MP3 por NUREJ en `audios/por_nurej/`, daemon `com.ava.guardian-dictado` activo (PID `1860`).
- **Central Tokens Sucre (`com.panacea.central-tokens-sucre`):** activo (PID `1867`, escuchando en `:8080`). Logs históricos del 18/11 mostraron `HTTP 402` en `drignaciodelatv@gmail.com` y `HTTP 503` en `drtvceo` / `delatapiaemir`; estable desde reinicio del 21/11.
- **SSH Hostinger:** alias `hostinger-kuchiuyas` (`82.29.191.84`) presente en `~/.ssh/config`.

### 3.4 Disco, Entornos Python y Control de Versiones (Git)
- **Espacio en disco (`/`):** `926 GiB` total, `83 GiB` disponibles (`16%` usado).
  - `/Users/kuchimac/CONSORCIO_SIREJ_MASTER`: `5,2 GB` (incluye `.chrome_sirej_cdp` `2,2 GB`, `.venv` `908 MB`, `.venv_sirej` `204 MB`).
  - `/Users/kuchimac/.gemini/antigravity/scratch`: `1,7 GB`.
  - `/Users/kuchimac/.gemini/config`: `29 MB`.
  - `/Users/kuchimac/sirej_chrome_perfil_fijo`: `20 MB`.
- **Git en `CONSORCIO_SIREJ_MASTER`:** `1.452` archivos rastreados, **`830` cambios sin commit** (`206 A`, `257 M`, `133 D`, `181 ??`, `38 AD`, etc.). `.env` correctamente ignorado (no rastreado), pero `cerebro_sirej.db` sí está rastreada en Git y `.gitignore` no excluye `.chrome_sirej_cdp/`, `.venv_sirej/`, `logs/`, ni `.DS_Store`.
- **Carpetas vacías/residuales en raíz:** `carpeta sin título`, `MARCELA VARGAS SIREJ ` (con espacio final) y `07_PAQUETE_VENTANILLA_FALLBACK` (`0` elementos cada una).

---

## 4. Plan de Remediación Priorizado (Listo para Ejecutar con Aprobación)

1. **Inmediato (Prioridad 1 — Riesgo procesal):** Renombrar los 5 PDFs de `NUREJ 10147359` mal rotulados como `10110331` en `/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS`.
2. **Operativo SIREJ (Prioridad 2):** Decidir si se levanta `BLOQUEO_NUREJ_FIJO.json`, unificar en un solo LaunchAgent SIREJ y añadir soporte IPv6 `[::1]:9222` (o lanzar Chrome en `127.0.0.1:9222`).
3. **Auditoría DB (Prioridad 3):** Ejecutar auditoría sobre los `111` PDFs con `auditado=0` y clasificar alertas jurídicas en los `28` cruces no proveídos/no determinados de `sirej_cruces_boletas`. Homogeneizar estado `SOLO_AUDITORIA_BLOQUEADO` para `10172230` y `102200842`.
4. **Higiene y Mantenimiento (Prioridad 4):** Endurecer `.gitignore`, limpiar las 3 carpetas vacías, consolidar `.venv_sirej` (recuperando `204 MB`) y reparar el symlink roto de `18_Kuchiuya_NFT_Javier_Milei_Mi_Vieja_Riel.png` en la Bóveda Kuchiuya.
