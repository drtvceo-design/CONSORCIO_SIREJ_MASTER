# 02. Funciones del Sistema
_Actualizado: 2026-12-04 06:02:55 -0400_

## Funciones nucleares
| Función | Responsable | Herramienta / Archivo |
| --- | --- | --- |
| Sincronizar SIREJ (solo lectura, con autobloqueo) | Motor SIREJ | `gestor_sirej.py --sincronizar` |
| Memoria compartida multi-modelo | Todos los agentes | `memoria_modelos_db.py` → `cerebro_sirej.db` |
| Cerebros federados por frente (00 a 04) | Memoria | `cerebros_federados/` + `INDICE_CEREBROS_FEDERADOS.md` |
| Redacción y compilación A4/DOCX | Agentes por NUREJ | Carpeta `NN_.../` + Carpeta Roja del Escritorio |
| Envío SIREJ-WEB (solo con orden expresa) | Orquestador | `orquestador_sirej_total.py` y helpers `enviar_*` |
| Pruebas automáticas | Control de calidad | `tests/` + `pytest.ini` |
| Bitácora y censos | Coordinadora | `00_BITACORA_MULTIAGENTE_MULTICUENTA/generar_bitacora.py` |
| Control de versiones | Coordinadora | git `main` → GitHub (sin `.env`, sin perfiles Chrome) |

## Funciones por agente
Ver detalle completo en `05_CENSO_AGENTES_Y_FUNCIONES.md`.
