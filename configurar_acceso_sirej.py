import getpass
from pathlib import Path

env_path = Path(".env")
mapa = {}
if env_path.exists():
    for linea in env_path.read_text(encoding="utf-8").splitlines():
        if "=" in linea and not linea.lstrip().startswith("#"):
            k, v = linea.split("=", 1)
            mapa[k.strip()] = v.strip()

mapa["SIREJ_URL"] = mapa.get("SIREJ_URL") or "https://sirej.organojudicial.gob.bo/admin"
usuario = input(f"Usuario SIREJ [{mapa.get('SIREJ_USER', '')}]: ").strip()
if usuario:
    mapa["SIREJ_USER"] = usuario

clave = getpass.getpass("Contrasena SIREJ (oculta): ").strip()
if clave:
    mapa["SIREJ_PASS"] = clave

mapa["MODO_ENVIO_AUTONOMO"] = "0"
env_path.write_text("\n".join(f"{k}={v}" for k, v in mapa.items()) + "\n", encoding="utf-8")
env_path.chmod(0o600)

import gestor_sirej as gs
print("Credenciales siguen en placeholder:", gs.credenciales_son_placeholder())
