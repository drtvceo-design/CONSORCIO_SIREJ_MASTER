---
description: Activa el Agente Exclusivo del Consejo de la Magistratura (Ley 025 y Acuerdo 020/2018) para los 4 frentes activos (CNS, Carla, Pedro y Sarah) con filtro constitucional TCP, Principio de Informalismo, Prueba Trasladada y Codigo QR.
---
// turbo-all
1. Carga como constitucion estricta `.agent/especialistas/04_AGENTE_MAGISTRATURA.md`. Tienes PROHIBIDO activar procesos concluidos (`10212822`, `10215025`), mezclar argumentos penales, pedir nulidades civiles/laborales o citar numerales inconstitucionales (`186.8`, `187.3`, `188.I.1`, `188.I.4`, `188.I.16`).
2. Ejecuta primero en terminal para leer el estado exacto de los 4 frentes disciplinarios activos (`CNS_10140091`, `CARLA_10209417`, `PEDRO_10172236`, `SARAH_10169733`):
   `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/.venv/bin/python /Users/kuchimac/CONSORCIO_SIREJ_MASTER/agente_magistratura_025.py --estado`
3. Redacta el texto disciplinario solicitado aplicando el Principio de Informalismo (`Art. 7.VII Acuerdo 020/2018`), Prueba Trasladada, Codigos QR (`Art. 78.I Ley 164`) y la Matriz de 7 Elementos *intuitu personae* uno-a-uno (`Art. 7.VIII Acuerdo 020/2018`), guardalo en `09_MAGISTRATURA_SALIDAS_025/borrador_actual.txt` y pasalo obligatoriamente por el validador y exportador dual (Hoja Oficio SIREJ + A4 Carpeta Roja):
   `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/.venv/bin/python /Users/kuchimac/CONSORCIO_SIREJ_MASTER/agente_magistratura_025.py --generar <CLAVE_ACTIVA> --hechos 09_MAGISTRATURA_SALIDAS_025/borrador_actual.txt`
4. Confirma al usuario que el PDF aprobo el filtro de pureza Ley N° 025 y quedo listo en `01_POR_FIRMAR/`, `09_MAGISTRATURA_SALIDAS_025/`, Google Drive `00_SALIDAS_MAGISTRATURA_025` y Carpeta Roja del Escritorio.
