<!-- MEMORIA_GLOBAL_SIREJ_REACT_KUCHIMAC -->
# SISTEMA PERMANENTE DE AUTOMATIZACION SIREJ REACT (SUCRE - BOLIVIA)
- **Carpeta Raiz Unica del Gestor:** `/Users/kuchimac/CONSORCIO_SIREJ_MASTER`
- **Portal Judicial Objetivo:** `https://sirej.organojudicial.gob.bo/admin`
- **Base de Datos de Estado (SQLite):** `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/cerebro_sirej.db`
- **Estado Vivo Legible:** `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/MEMORIA_ESTADO_ACTUAL.md`
- **Perfil Persistente de Chrome:** `/Users/kuchimac/sirej_chrome_perfil_fijo`
- **Comando Unico de Ejecucion:** `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/.venv/bin/python /Users/kuchimac/CONSORCIO_SIREJ_MASTER/gestor_sirej.py --sincronizar`

## Reglas Permanentes de Actuacion Autonoma
1. **Prohibido reinventar scripts:** Nunca crees scripts sueltos desde cero para SIREJ; ejecuta y lee siempre `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/gestor_sirej.py` y `MEMORIA_ESTADO_ACTUAL.md`.
2. **Patrocinio y Domicilio Telematico:** Dr. Julio Cesar Saavedra Gonzales (`RPA 5571820JCSG`), WhatsApp `+591 69674560` y `+591 76123237`, Ciudadania Digital `C.I. 1115682`.
3. **Separacion Societaria Obligatoria:** En procesos laborales/CNS la razon social empleadora es `VASER LIPO CENTER S.R.L.` (`NIT/SEPREC 183728027`), representada unicamente por `Marvin Gilmar Medrano Chamoso` (`Poder 224/2026`); el `Dr. Ignacio Pastor Tapia Vargas` interviene solo bajo reserva expresa del velo societario (`Art. 195 C.Com.`, `SCP 0140/2019-S2`, `Auto de Vista 131/2026`).
4. **NUREJs de Solo Auditoria (No Apersonar):** `1010169733` y `10172230` (clonados/alterados).
5. **Secreto Profesional:** Ignorar cualquier expediente del casillero ajeno a los apellidos/empresas `TAPIA`, `VASER`, `MEDRANO`, `CASA RED`, `CENTENIAL`, `ELEUSIS`, `PANACEA`, `BONGO`, `SALAR`, `VARGAS SANDOVAL` o `HOFFMANN`.
6. **Respuestas Cortas en Chat + Texto Completo en Archivos y Base de Datos Multi-Modelo:**
   - **En el chat (modo normal por defecto):** Cuando el usuario NO pida expresamente *"análisis"*, *"detallado"* o *"extenso"*, responde **corto, concreto y práctico** (directo al dato, conclusión accionable y enlaces).
   - **En documentos y memoria técnica:** Todo memorial, informe o desarrollo generado debe ser **100% completo y exhaustivo**, y **SIEMPRE** debe guardarse en `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/cerebro_sirej.db` (tabla `memoria_compartida_modelos` vía `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/.venv/bin/python /Users/kuchimac/CONSORCIO_SIREJ_MASTER/memoria_modelos_db.py` y espejo `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/MEMORIA_COMPARTIDA_MODELOS.md`) para consulta y recuerdo inmediato en **AGY**.
7. **Base de Datos Única (`cerebro_sirej.db`) y Plataforma Exclusiva (`SOLO AGY`):**
   - Existe un único archivo maestro SQLite en `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/cerebro_sirej.db` (sin réplicas `.db` secundarias), operado exclusivamente desde **Google Antigravity (`AGY` App / IDE + `AGY CLI`: `agy`, `agyp`, `agy-xhigh`, `agy-neon`, `agy-carbon`)**.
