---
description: Activa el agente central recopilador documental SIREJ (SHA-256, cero duplicación, solo enlaces simbólicos, prohibido escanear Google Drive).
---
1. Carga `.agent/especialistas/08_AGENTE_RECOPILADOR_DOCUMENTAL.md` y el subagente `agente-recopilador-documental-sirej`.
2. Inspecciona `reportes_auditoria/INDICE_MAESTRO_RECOPILADOR_SHA256_CERO_DUPLICACION.json` y el árbol de enlaces simbólicos `00_INDICE_SYMLINKS_POR_NUREJ/<NUREJ>/`.
3. Audita huellas `SHA-256` exclusivamente sobre `01_POR_FIRMAR`, `02_FIRMADOS_LISTOS`, `03_CARGOS_ENVIADOS`, `04_EXPEDIENTES_SIREJ`, `00_BOVEDA_UNIFICADA_POR_FUERO_Y_NUREJ` y `documentos_entrada` (**0 bytes copiados**, **prohibido duplicar PDFs pesados** y **prohibido escanear Google Drive**).
4. Registra hallazgos en `cerebro_sirej.db` mediante `memoria_modelos_db.py` y prepara audio AVA en silencio (`--preparar`).
