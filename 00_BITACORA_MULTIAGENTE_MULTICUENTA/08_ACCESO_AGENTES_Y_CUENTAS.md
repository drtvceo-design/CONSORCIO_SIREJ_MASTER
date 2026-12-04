# 08. Acceso de Agentes y Cuentas (Multicuenta)
_Actualizado: 2026-12-04 05:17:15 -0400_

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
| `wordpress` | WordPress.com: drtvceo (0 sitios con acceso de edición) | MCP wordpress_mcp |
| `stripe` | Drtapiavargas (acct_1RXQd0QsjtzCrbN9, MODO REAL / live) | MCP stripe; escrituras requieren confirmación |
| `zoho-crm-plugin` | Zoho CRM (1358 herramientas, 30 grupos) | MCP ZohoMCP |
| `figma` | drtvceo@gmail.com, equipo starter, asiento View (solo lectura de diseños) | MCP figma |
| `hostinger` | Cliente 1011697225, usuario u485132360, 32 sitios (14 WordPress, 2 otros, 14 Builder, 2 Horizons) | MCP hostinger-* |

## Plugins pendientes de inicio de sesión
- `adspirer-analytics (falta verificación por SMS al celular del titular)`

## Sitios WordPress en Hostinger (MCP hostinger-wordpress-sites)
| Sitio | ID Hostinger |
| --- | --- |
| `karapanza.in` | 31319118 |
| `coral-woodpecker-688846.hostingersite.com` | 30563140 |
| `eleusis.apple-war.com` | 25913150 |
| `civitai.kuchiuyas.com` | 25913147 |
| `casa-red.universolife.com` | 25913143 |
| `api.karapanza.in` | 25913139 |
| `shop.boliviachic.com` | 25913138 |
| `token.drtapiavargas.com` | 25913135 |
| `porno.kuchiuyas.com` | 25913133 |
| `info.universolife.com` | 25913132 |
| `index.universolife.com` | 25913131 |

> [!NOTE]
> WordPress.com (drtvceo) y Hostinger son cuentas distintas con claves distintas. No se sincronizan contraseñas: los sitios se administran por el MCP de Hostinger o por `ssh hostinger-kuchiuyas` + `wp-cli`. Para verlos también desde WordPress.com, conectar cada sitio con Jetpack desde su wp-admin.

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
