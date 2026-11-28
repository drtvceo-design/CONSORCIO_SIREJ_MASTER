---
description: Limpia firmas graficas, genera memoriales de apersonamiento aplanados a 200 DPI, los envia autonomamente en SIREJ React y arma la carpeta 08_PARA_IMPRIMIR_CON_COMPROBANTE lista para impresion fisica.
---
// turbo-all
1. Verifica las imagenes dentro de `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/00_FIRMAS_GRAFICAS`.
2. Ejecuta directamente en terminal sin pedir confirmacion:
   `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/.venv/bin/python /Users/kuchimac/CONSORCIO_SIREJ_MASTER/apersonamiento_grafico_sirej.py --todo --armar-impresion-comprobantes`
3. Revisa `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/08_PARA_IMPRIMIR_CON_COMPROBANTE` (y su espejo en `/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS/08_PARA_IMPRIMIR_CON_COMPROBANTE_VIERNES_27_NOV`) donde queda generado automaticamente un (1) Memorial Corto de Ratificacion/Confirmacion Unificada limpio (1 pagina A4 B/N para firma en boligrafo azul) por cada `NUREJ` y Estrado/Fuero junto con sus Comprobantes Oficiales de SIREJ Web listos para imprimir en `Canon_G2000_series` (`--imprimir-canon`) o `HP_LaserJet_Professional_P1102w_2`.
4. Lee `/Users/kuchimac/CONSORCIO_SIREJ_MASTER/07_PAQUETE_VENTANILLA_FALLBACK/PLANILLA_ESTADO_DESBLOQUEO.csv` si hubo algun expediente con candado de backend.
