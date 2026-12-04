# Hoja de Ruta del Consorcio (Multiagente y Multicuenta)

_Actualizado: 2026-12-04 04:21 -0400_

## Estado del sistema hoy

- **Áreas de trabajo:** 7 de 7 verificadas.
- **Repositorios:** 12 inventariados; `CONSORCIO_SIREJ_MASTER` y `descargas-juzgado-9` sincronizados con GitHub.
- **Censo:** 32 plugins, 200 skills, 97 agentes y workflows, 57 scripts sin errores, 7 pruebas en verde.
- **Memoria:** `cerebro_sirej.db` con 46 procesos y más de 168 registros compartidos.
- **Cuentas:** 6 cuentas Gmail; 6 plugins Google conectados con `drtvceo@gmail.com`; WordPress.com conectado (drtvceo, sin sitios); 11 sitios WordPress en Hostinger.
- **Seguridad:** credenciales solo en `.env`; perfil Chrome y candado SIREJ fuera de git.

## Fase 1. Hoy, 04/12/2026 (urgente)

1. Presentar en ventanilla del Juzgado 4° del Trabajo el memorial de `NUREJ 10216050` (10 págs. A4, tres firmas, pruebas y boletas), y pedir cargo sellado.
2. Pedir en el mismo acto el alta del Dr. Saavedra (`RPA 5571820JCSG`) en SIREJ-WEB.
3. Al recibir notificación del Auto de 26/11: Enmienda en 24 horas (Art. 226 CPC).

## Fase 2. Esta semana

1. Si rechazan excepciones o nulidad: reposición con apelación en efecto suspensivo o devolutivo; recaudos en 48 horas.
2. Queja o compulsa ante Sala Social 1ª si retienen el testimonio.
3. Nota de Marvin Medrano a la CNS: baja patronal retroactiva a marzo 2022; queja ante ASUSS.
4. Expandir el precedente del ERP (marzo 2022) a los coactivos `10140091` y `10156331`.

## Fase 3. Sistema y repositorios

1. Revisar y subir `02_CUENTA_DELATAPIAEMIR_LABORALES_Y_SOCIAL` (público) con control de credenciales.
2. Commit inicial de `03_CUENTA_DRIGNACIODELATV_...` y decidir remoto privado.
3. Commits locales de `orlando palacios` y `milton`.
4. Completar el inicio de sesión de Adspirer (pide código SMS al celular) y vincular Google Ads, Meta, GA4 y Search Console en adspirer.ai/connections.
5. Instalar extensiones recomendadas: Python, Pylance, Python Debugger y Hostinger Connector.
6. Programar la bitácora diaria automática (`/schedule`).

## Rutina diaria de agentes

1. Leer `00_INDICE_BITACORA.md` y `04_COORDINACION.md`.
2. Trabajar solo en su NUREJ o dominio; SIREJ en solo lectura.
3. Guardar textos íntegros en `cerebro_sirej.db`.
4. Ejecutar `sincronizar_areas_trabajo.py` y `generar_bitacora.py --nota "..."`.
5. Commit sin secretos; push solo en repositorios autorizados.

## Comandos

```bash
cd /Users/kuchimac/CONSORCIO_SIREJ_MASTER
.venv/bin/python 00_BITACORA_MULTIAGENTE_MULTICUENTA/sincronizar_areas_trabajo.py
.venv/bin/python 00_BITACORA_MULTIAGENTE_MULTICUENTA/generar_bitacora.py --nota "..."
.venv/bin/python -m pytest
```

## Informe de voz

- Audio técnico de AVA: `AUDIO_AVA_INFORME_TECNICO_SISTEMA_04DIC2026.m4a` (en esta carpeta y en la Carpeta Roja).
- Guion completo: `INFORME_TECNICO_AVA_04DIC2026.md`.
