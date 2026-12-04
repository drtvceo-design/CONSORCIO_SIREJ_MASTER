import hashlib
import json
import subprocess
import time
import urllib.request
from datetime import datetime
from pathlib import Path
from playwright.sync_api import sync_playwright

URL_ADMIN = "https://sirej.organojudicial.gob.bo/admin"
URL_CDP = "http://127.0.0.1:9222"
BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")


def cdp_disponible():
    try:
        with urllib.request.urlopen(f"{URL_CDP}/json/version", timeout=1.5) as r:
            return json.loads(r.read().decode("utf-8"))
    except Exception:
        return None


from guardia_acceso_sirej import exigir_acceso_sirej
exigir_acceso_sirej("puente_vivo_sirej_admin")

if not cdp_disponible():
    print("AVISO: Tu sesion estaba en un Chrome normal sin puerto 9222.")
    print("Abriendo ventana Chrome CDP 9222 en https://sirej.organojudicial.gob.bo/admin ...")
    perfil = BASE / ".chrome_sirej_cdp"
    perfil.mkdir(parents=True, exist_ok=True)
    subprocess.Popen(
        [
            "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
            "--remote-debugging-port=9222",
            f"--user-data-dir={perfil}",
            URL_ADMIN,
        ],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        start_new_session=True,
    )
    for _ in range(15):
        time.sleep(1)
        if cdp_disponible():
            break

with sync_playwright() as p:
    browser = p.chromium.connect_over_cdp(URL_CDP)
    context = browser.contexts[0] if browser.contexts else browser.new_context()
    paginas = context.pages

    page = None
    for pg in paginas:
        if "sirej.organojudicial.gob.bo" in pg.url:
            page = pg
            break

    if page is None:
        page = paginas[0] if paginas else context.new_page()
        page.goto(URL_ADMIN, wait_until="domcontentloaded", timeout=30000)

    for intento in range(30):
        cuerpo = ""
        try:
            cuerpo = page.locator("body").inner_text(timeout=3000)
        except Exception:
            pass
        hay_password = page.locator("input[type='password']").count() > 0
        if not hay_password and len(cuerpo.strip()) > 80:
            break
        if intento == 0:
            print("Esperando inicio de sesion en la ventana Chrome 9222 (hasta 60 s)...", flush=True)
        time.sleep(2)

    time.sleep(2)
    texto_vivo = page.locator("body").inner_text()
    png_bytes = page.screenshot(full_page=True)
    sello_sha = hashlib.sha256(png_bytes).hexdigest()
    marca = datetime.now().strftime("%Y%m%d_%H%M%S")

    ruta_png = BASE / f"captura_sirej_admin_{marca}.png"
    ruta_txt = BASE / f"lectura_sirej_admin_{marca}.txt"
    ruta_png.write_bytes(png_bytes)
    ruta_txt.write_text(
        f"URL: {page.url}\nFECHA: {marca}\nSHA256_PNG: {sello_sha}\n\n{texto_vivo}\n",
        encoding="utf-8",
    )

    print("======================================================================")
    print("SESION VIVA DETECTADA EN:", page.url)
    print("CAPTURA GUARDADA        :", ruta_png.name)
    print("SHA-256                 :", sello_sha)
    print("----------------------------------------------------------------------")
    lineas = [ln.strip() for ln in texto_vivo.splitlines() if ln.strip()]
    print("\n".join(lineas[:60]))
    print("======================================================================")
