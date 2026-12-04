<!-- MEMORIA_GLOBAL_SIREJ_REACT_KUCHIMAC -->
# SISTEMA PERMANENTE DE AUTOMATIZACION SIREJ REACT Y MEMORIA MULTI-MODELO (SUCRE - BOLIVIA)
- **Carpeta Raiz Unica del Gestor:** `/Users/kuchimac/CONSORCIO_SIREJ_MASTER`
- **Portal Judicial Objetivo:** `https://sirej.organojudicial.gob.bo/admin`
- **Base de Datos de Estado y Memoria Multi-Modelo (SQLite):** `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/cerebro_sirej.db`
- **Estado Vivo Legible:** `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/MEMORIA_ESTADO_ACTUAL.md`
- **Memoria Compartida Multi-Modelo Legible:** `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/MEMORIA_COMPARTIDA_MODELOS.md`
- **CLI de Memoria Multi-Modelo:** `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/.venv/bin/python /Users/kuchimac/CONSORCIO_SIREJ_MASTER/memoria_modelos_db.py`
- **Perfil Persistente de Chrome:** `/Users/kuchimac/sirej_chrome_perfil_fijo`
- **Comando Unico de Ejecucion SIREJ:** `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/.venv/bin/python /Users/kuchimac/CONSORCIO_SIREJ_MASTER/gestor_sirej.py --sincronizar`

## Reglas Permanentes de Actuacion Autonoma (Todos los Modelos)
1. **Prohibido reinventar scripts:** Nunca crees scripts sueltos desde cero para SIREJ; ejecuta y lee siempre `gestor_sirej.py`, `MEMORIA_ESTADO_ACTUAL.md` y `MEMORIA_COMPARTIDA_MODELOS.md`.
2. **Patrocinio y Domicilio Telematico:** Dr. Julio Cesar Saavedra Gonzales (`RPA 5571820JCSG`), WhatsApp `+591 69674560` y `+591 76123237`, Ciudadania Digital `C.I. 1115682`.
3. **Separacion Societaria Obligatoria:** En procesos laborales/CNS la razon social empleadora es `VASER LIPO CENTER S.R.L.` (`NIT/SEPREC 183728027`), representada unicamente por `Marvin Gilmar Medrano Chamoso` (`Poder 224/2026`); el `Dr. Ignacio Pastor Tapia Vargas` interviene solo bajo reserva expresa del velo societario (`Art. 195 C.Com.`, `SCP 0140/2019-S2`, `Auto de Vista 131/2026`).
4. **NUREJs de Solo Auditoria (No Apersonar):** `1010169733` y `10172230` (clonados/alterados).
5. **Secreto Profesional:** Ignorar cualquier expediente del casillero ajeno a los apellidos/empresas `TAPIA`, `VASER`, `MEDRANO`, `CASA RED`, `CENTENIAL`, `ELEUSIS`, `PANACEA`, `BONGO`, `SALAR`, `VARGAS SANDOVAL` o `HOFFMANN`.
6. **Respuestas Cortas en Chat + Texto Completo en Archivos y Base de Datos Multi-Modelo:**
   - **En el chat (modo normal por defecto):** Cuando el usuario NO pida expresamente *"análisis"*, *"detallado"* o *"extenso"*, responde **corto, concreto y práctico** (directo al dato, conclusión accionable y enlaces).
   - **En documentos y memoria técnica:** Todo memorial, informe o desarrollo generado debe ser **100% completo y exhaustivo**, y **SIEMPRE** debe guardarse en `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/cerebro_sirej.db` (tabla `memoria_compartida_modelos` vía `memoria_modelos_db.py` y espejo `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/MEMORIA_COMPARTIDA_MODELOS.md`).
7. **Base de Datos Única Centralizada (`cerebro_sirej.db`):**
   - Por instrucción expresa del Dr. Ignacio Pastor Tapia Vargas, existe **un único archivo SQLite maestro** en `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/cerebro_sirej.db`. Queda prohibido crear o fragmentar copias secundarias `.db` (p. ej. `cerebros_federados/*.db`).
8. **Plataforma Única Oficial del Despacho (`SOLO AGY`):**
   - Todo el trabajo jurídico, probatorio, telemático (`SIREJ`), documental (`A4` / `DOCX`) y creativo del despacho opera **100% y exclusivamente sobre Google Antigravity (`AGY`)**: **Antigravity App / IDE** (con el panel `despacho-servicios-globales_hub` y subagentes `@agy-neon-xhigh` / `@agy-neon-high`) y **AGY CLI** (`~/.local/bin/agy`, `agyp`, `agy-xhigh`, `agy-neon`, `agy-carbon`).

## Bitácora Multiagente y Multicuenta (acceso obligatorio)
- Al iniciar, leer `00_BITACORA_MULTIAGENTE_MULTICUENTA/00_INDICE_BITACORA.md` y `04_COORDINACION.md`.
- Al terminar, registrar con `.venv/bin/python 00_BITACORA_MULTIAGENTE_MULTICUENTA/generar_bitacora.py --nota "..."` y guardar el texto íntegro en `cerebro_sirej.db` vía `memoria_modelos_db.py`.
- Nunca escribir credenciales en la bitácora (solo nombres de cuenta y estado).
