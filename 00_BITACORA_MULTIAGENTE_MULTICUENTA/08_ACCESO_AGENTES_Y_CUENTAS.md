# 08. Acceso de Agentes y Cuentas (Multicuenta)
_Actualizado: 2026-12-04 04:15:39 -0400_

> [!IMPORTANT]
> Este archivo NO contiene contraseñas, tokens ni claves. Solo nombres de cuenta, estado y ubicación del mecanismo de acceso.

## Cuentas Gmail del ecosistema
| Cuenta | Rol |
| --- | --- |
| `drtvceo@gmail.com` | Cuenta principal: Escudo Bancario, Ejecutivos Civiles, Fideicomiso, plugins Google OAuth |
| `drtapiavargas@gmail.com` | Ecosistema creativo y repositorios |
| `drignaciodelatv@gmail.com` | Ecosistema creativo / redes |
| `drdelatapia@gmail.com` | Ecosistema creativo / redes |
| `repositorios.panacea@gmail.com` | Repositorios Panacea |
| `delatapiaemir@gmail.com` | Cuenta familiar / Google One |

## Plugins con OAuth conectado
| Plugin | Cuenta | CLI |
| --- | --- | --- |
| `gcalendar` | drtvceo@gmail.com | gcalendar |
| `gdocs` | drtvceo@gmail.com | gdocs |
| `gdrive` | drtvceo@gmail.com | gdrive |
| `gmail` | drtvceo@gmail.com | gmail |
| `gsheets` | drtvceo@gmail.com | gsheets |
| `gslides` | drtvceo@gmail.com | gslides |

## Plugins pendientes de inicio de sesión
- `figma`
- `stripe`
- `wordpress`
- `zoho-crm-plugin`

## Accesos técnicos
- **SIREJ:** credenciales solo en `.env` (permisos 600, excluido de git). Variables: `SIREJ_URL`, `SIREJ_USER`, `SIREJ_PASS`, `MODO_ENVIO_AUTONOMO`
- **SIREJ candado:** `ACCESO_SIREJ_MANUAL.json` (excluido de git); autobloqueo activo salvo orden del titular.
- **Perfil Chrome SIREJ:** `/Users/kuchimac/sirej_chrome_perfil_fijo` y `.chrome_sirej_cdp/` (excluidos de git).
- **SSH (alias en ~/.ssh/config):** `hostinger-kuchiuyas`
- **Hostinger:** `ssh hostinger-kuchiuyas` + `wp-cli` (nunca por navegador para porno.kuchiuyas.com).
- **Selección de cuenta en CLIs de plugins:** prefijo `AGY_ACCOUNT=<cuenta>`.

## Acceso de agentes a la bitácora
- Todo agente debe leer `00_BITACORA_MULTIAGENTE_MULTICUENTA/00_INDICE_BITACORA.md` al iniciar y registrar su trabajo con `generar_bitacora.py --nota "..."` y en `cerebro_sirej.db` vía `memoria_modelos_db.py`.
- Ruta pública en GitHub: `https://github.com/drtvceo-design/CONSORCIO_SIREJ_MASTER/tree/main/00_BITACORA_MULTIAGENTE_MULTICUENTA`.
