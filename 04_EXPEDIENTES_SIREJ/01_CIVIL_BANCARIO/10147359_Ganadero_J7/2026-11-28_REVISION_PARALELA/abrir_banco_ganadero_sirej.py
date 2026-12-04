#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Abre SIREJ React (https://sirej.organojudicial.gob.bo/admin) en Google Chrome via host interno
CDP (127.0.0.1:9222) y carga en modo ESTRICTAMENTE SOLO LECTURA el expediente de Banco Ganadero S.A.
(NUREJ 10147359), guardando capturas y resumen en la subcarpeta del 2026-11-28 sin modificar
cerebro_sirej.db ni MEMORIA_ESTADO_ACTUAL.md.
"""
import base64
import hashlib
import json
import os
import socket
import struct
import subprocess
import time
import urllib.parse
import urllib.request
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

TZ_BO = ZoneInfo("America/La_Paz")
BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
PERFIL_CDP = BASE / ".chrome_sirej_cdp"
URL_ADMIN = "https://sirej.organojudicial.gob.bo/admin"
HOST_CDP = "127.0.0.1"
PORT_CDP = 9222
NUREJ_OBJETIVO = "10147359"
OUT_DIR = BASE / "04_EXPEDIENTES_SIREJ" / "01_CIVIL_BANCARIO" / "10147359_Ganadero_J7" / "2026-11-28_REVISION_PARALELA"


def leer_env(ruta_env):
    datos = {}
    if ruta_env.is_file():
        for ln in ruta_env.read_text(encoding="utf-8", errors="ignore").splitlines():
            s = ln.strip()
            if s and not s.startswith("#") and "=" in s:
                k, v = s.split("=", 1)
                datos[k.strip()] = v.strip().strip('"').strip("'")
    return datos


def es_placeholder(u, p):
    if not u or not p:
        return True
    patrones = ("PONER_AQUI", "TU_USUARIO", "USUARIO_RPA", "TU_CLAVE", "CONTRASENA")
    uu, pp = u.upper(), p.upper()
    return any(k in uu for k in patrones) or any(k in pp for k in patrones)


def http_json(url, method="GET", timeout=3.0):
    req = urllib.request.Request(url, method=method)
    with urllib.request.urlopen(req, timeout=timeout) as r:
        raw = r.read().decode("utf-8", errors="replace")
        return json.loads(raw) if raw.strip() else {}


def asegurar_chrome_cdp():
    try:
        ver = http_json(f"http://{HOST_CDP}:{PORT_CDP}/json/version", timeout=2.0)
        if ver:
            return ver
    except Exception:
        pass

    PERFIL_CDP.mkdir(parents=True, exist_ok=True)
    subprocess.Popen(
        [
            "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
            f"--remote-debugging-port={PORT_CDP}",
            "--remote-allow-origins=*",
            f"--user-data-dir={PERFIL_CDP}",
            URL_ADMIN,
        ],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        start_new_session=True,
    )
    for _ in range(20):
        time.sleep(1.0)
        try:
            ver = http_json(f"http://{HOST_CDP}:{PORT_CDP}/json/version", timeout=2.0)
            if ver:
                return ver
        except Exception:
            pass
    raise RuntimeError("No se pudo conectar al host interno CDP 127.0.0.1:9222 en Google Chrome.")


class CDPClient:
    def __init__(self, ws_url):
        parsed = urllib.parse.urlparse(ws_url)
        host = parsed.hostname or HOST_CDP
        port = parsed.port or PORT_CDP
        path = parsed.path or "/"
        if parsed.query:
            path += "?" + parsed.query

        self.sock = socket.create_connection((host, port), timeout=30.0)
        key = base64.b64encode(os.urandom(16)).decode("ascii")
        req = (
            f"GET {path} HTTP/1.1\r\n"
            f"Host: {host}:{port}\r\n"
            "Upgrade: websocket\r\n"
            "Connection: Upgrade\r\n"
            f"Sec-WebSocket-Key: {key}\r\n"
            "Sec-WebSocket-Version: 13\r\n\r\n"
        )
        self.sock.sendall(req.encode("ascii"))
        self.buf = b""
        while b"\r\n\r\n" not in self.buf:
            chunk = self.sock.recv(4096)
            if not chunk:
                raise RuntimeError("Conexion WebSocket cerrada durante handshake CDP.")
            self.buf += chunk
        header_bytes, self.buf = self.buf.split(b"\r\n\r\n", 1)
        header_txt = header_bytes.decode("latin1", errors="replace")
        if "101" not in header_txt.splitlines()[0]:
            raise RuntimeError(f"Handshake CDP rechazado: {header_txt.splitlines()[0]}")
        self.msg_id = 0

    def _read_exact(self, n):
        while len(self.buf) < n:
            chunk = self.sock.recv(65536)
            if not chunk:
                raise RuntimeError("Socket CDP cerrado inesperadamente.")
            self.buf += chunk
        out, self.buf = self.buf[:n], self.buf[n:]
        return out

    def _send_frame(self, opcode, payload):
        mask = os.urandom(4)
        length = len(payload)
        if length < 126:
            hdr = struct.pack("!BB", 0x80 | opcode, 0x80 | length)
        elif length < 65536:
            hdr = struct.pack("!BBH", 0x80 | opcode, 0x80 | 126, length)
        else:
            hdr = struct.pack("!BBQ", 0x80 | opcode, 0x80 | 127, length)
        masked = bytes(b ^ mask[i & 3] for i, b in enumerate(payload))
        self.sock.sendall(hdr + mask + masked)

    def _recv_message(self):
        chunks = []
        while True:
            b0, b1 = struct.unpack("!BB", self._read_exact(2))
            fin = (b0 & 0x80) != 0
            opcode = b0 & 0x0F
            masked = (b1 & 0x80) != 0
            length = b1 & 0x7F
            if length == 126:
                length = struct.unpack("!H", self._read_exact(2))[0]
            elif length == 127:
                length = struct.unpack("!Q", self._read_exact(8))[0]
            mask = self._read_exact(4) if masked else b""
            data = self._read_exact(length)
            if masked:
                data = bytes(b ^ mask[i & 3] for i, b in enumerate(data))
            if opcode == 0x8:
                raise RuntimeError("WebSocket CDP cerrado por Chrome.")
            if opcode == 0x9:
                self._send_frame(0xA, data)
                continue
            if opcode == 0xA:
                continue
            chunks.append(data)
            if fin:
                return b"".join(chunks).decode("utf-8", errors="replace")

    def call(self, method, params=None):
        self.msg_id += 1
        cid = self.msg_id
        payload = json.dumps({"id": cid, "method": method, "params": params or {}}).encode("utf-8")
        self._send_frame(0x1, payload)
        while True:
            raw = self._recv_message()
            msg = json.loads(raw)
            if msg.get("id") == cid:
                if "error" in msg:
                    raise RuntimeError(f"Error CDP en {method}: {msg['error']}")
                return msg.get("result", {})

    def eval_js(self, expr):
        res = self.call("Runtime.evaluate", {"expression": expr, "returnByValue": True, "awaitPromise": True})
        if "exceptionDetails" in res:
            raise RuntimeError(f"Excepcion JS: {res['exceptionDetails']}")
        return res.get("result", {}).get("value")

    def close(self):
        try:
            self.sock.close()
        except Exception:
            pass


JS_STATE = """(() => {
    const bodyTxt = (document.body ? document.body.innerText : '');
    const hasPass = document.querySelectorAll("input[type='password']").length > 0;
    const hasTab0 = !!document.getElementById('full-width-tab-0') || !!document.getElementById('tfnurej');
    const curNurej = document.getElementById('tfnurej') ? document.getElementById('tfnurej').value : '';
    return {
        url: location.href,
        hasPass,
        loggedIn: hasTab0 || (bodyTxt.toUpperCase().includes('CASILLERO') && bodyTxt.toUpperCase().includes('EXPEDIENTE')),
        curNurej,
        snippet: bodyTxt.slice(0, 400)
    };
})()"""


def listar_paginas():
    items = http_json(f"http://{HOST_CDP}:{PORT_CDP}/json/list", timeout=3.0)
    return [t for t in items if t.get("type") == "page" and t.get("webSocketDebuggerUrl")]


def abrir_pestana(url):
    enc = urllib.parse.quote(url, safe=":/?&=#")
    try:
        return http_json(f"http://{HOST_CDP}:{PORT_CDP}/json/new?{enc}", method="PUT", timeout=4.0)
    except Exception:
        return http_json(f"http://{HOST_CDP}:{PORT_CDP}/json/new?{enc}", method="GET", timeout=4.0)


def activar_pestana(tab_id):
    try:
        req = urllib.request.Request(f"http://{HOST_CDP}:{PORT_CDP}/json/activate/{tab_id}")
        urllib.request.urlopen(req, timeout=2.5).read()
    except Exception:
        pass


def cerrar_pestana(tab_id):
    try:
        req = urllib.request.Request(f"http://{HOST_CDP}:{PORT_CDP}/json/close/{tab_id}")
        urllib.request.urlopen(req, timeout=2.5).read()
    except Exception:
        pass


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    ver = asegurar_chrome_cdp()
    subprocess.run(["osascript", "-e", 'tell application "Google Chrome" to activate'], check=False)

    paginas = listar_paginas()
    sirej_tabs = [p for p in paginas if "sirej.organojudicial.gob.bo" in p.get("url", "")]

    target_tab = None
    cdp = None

    if sirej_tabs:
        cand = sirej_tabs[-1]
        c_tmp = CDPClient(cand["webSocketDebuggerUrl"])
        st = c_tmp.eval_js(JS_STATE)
        if st and st.get("loggedIn") and st.get("curNurej") and st.get("curNurej") != NUREJ_OBJETIVO:
            nueva = abrir_pestana(URL_ADMIN)
            time.sleep(3.0)
            c_new = CDPClient(nueva["webSocketDebuggerUrl"])
            st_new = c_new.eval_js(JS_STATE)
            if st_new and st_new.get("loggedIn"):
                c_tmp.close()
                target_tab = nueva
                cdp = c_new
            else:
                c_new.close()
                cerrar_pestana(nueva["id"])
                target_tab = cand
                cdp = c_tmp
        else:
            target_tab = cand
            cdp = c_tmp
    else:
        target_tab = paginas[0] if paginas else abrir_pestana(URL_ADMIN)
        cdp = CDPClient(target_tab["webSocketDebuggerUrl"])
        cdp.call("Page.enable")
        cdp.call("Page.navigate", {"url": URL_ADMIN})
        time.sleep(3.5)

    activar_pestana(target_tab["id"])
    subprocess.run(["osascript", "-e", 'tell application "Google Chrome" to activate'], check=False)
    cdp.call("Page.enable")

    st = cdp.eval_js(JS_STATE) or {}
    if not st.get("loggedIn"):
        env_map = leer_env(BASE / ".env")
        u = env_map.get("SIREJ_USER", "")
        p = env_map.get("SIREJ_PASS", "")
        if not es_placeholder(u, p) and st.get("hasPass"):
            cdp.eval_js(f"""(() => {{
                const setVal = (el, val) => {{
                    const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value')?.set;
                    const last = el.value;
                    if (setter) setter.call(el, val); else el.value = val;
                    if (el._valueTracker) el._valueTracker.setValue(last === val ? '' : last);
                    el.dispatchEvent(new Event('input', {{ bubbles: true }}));
                    el.dispatchEvent(new Event('change', {{ bubbles: true }}));
                }};
                const uEl = document.querySelector("input[type='text'], input[type='email']");
                const pEl = document.querySelector("input[type='password']");
                if (uEl && pEl) {{
                    setVal(uEl, {json.dumps(u)});
                    setVal(pEl, {json.dumps(p)});
                    const btn = Array.from(document.querySelectorAll("button")).find(b =>
                        b.type === 'submit' || /ingresar|iniciar|entrar/i.test(b.textContent || '')
                    );
                    if (btn) btn.click();
                }}
            }})()""")
            time.sleep(4.5)
            st = cdp.eval_js(JS_STATE) or {}

    if not st.get("loggedIn"):
        for _ in range(10):
            time.sleep(2.0)
            st = cdp.eval_js(JS_STATE) or {}
            if st.get("loggedIn"):
                break

    if not st.get("loggedIn"):
        png_res = cdp.call("Page.captureScreenshot", {"format": "png"})
        png_bytes = base64.b64decode(png_res["data"])
        snap_login = OUT_DIR / "20261128_ESTADO_LOGIN_SIREJ.png"
        snap_login.write_bytes(png_bytes)
        cdp.close()
        print(json.dumps({
            "status": "LOGIN_REQUERIDO",
            "browser": ver.get("Browser", ""),
            "url": st.get("url", URL_ADMIN),
            "mensaje": "SIREJ React abierto en Google Chrome (127.0.0.1:9222) listo para iniciar sesion.",
            "captura": str(snap_login)
        }, ensure_ascii=False, indent=2))
        return

    cdp.eval_js("""(() => {
        const t0 = document.getElementById('full-width-tab-0');
        if (t0) t0.click();
        const closeBtn = document.querySelector("button[aria-label='close'], .MuiAlert-action button");
        if (closeBtn) closeBtn.click();
    })()""")
    time.sleep(0.5)

    cdp.eval_js(f"""(() => {{
        const el = document.getElementById('tfnurej');
        if (!el) return false;
        el.focus();
        const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value')?.set;
        const last = el.value;
        if (setter) setter.call(el, {json.dumps(NUREJ_OBJETIVO)});
        else el.value = {json.dumps(NUREJ_OBJETIVO)};
        if (el._valueTracker) el._valueTracker.setValue(last === {json.dumps(NUREJ_OBJETIVO)} ? '' : last);
        el.dispatchEvent(new Event('input', {{ bubbles: true }}));
        el.dispatchEvent(new Event('change', {{ bubbles: true }}));
        const btn = Array.from(document.querySelectorAll('button[type="button"]'))
            .find(b => !b.id && b.getAttribute('role') !== 'tab' && b.textContent.trim().toLowerCase() === 'expediente');
        if (btn) btn.click();
        return true;
    }})()""")

    for _ in range(16):
        time.sleep(0.5)
        loaded = cdp.eval_js("""(() => {
            const p0 = document.getElementById('full-width-tabpanel-0');
            return p0 ? p0.innerText : '';
        })()""") or ""
        if NUREJ_OBJETIVO in loaded:
            break
    time.sleep(1.2)

    exp_info = cdp.eval_js("""(() => {
        const al = document.querySelector('.MuiAlert-message');
        const p0 = document.getElementById('full-width-tabpanel-0');
        const rows = p0 ? Array.from(p0.querySelectorAll('table tr')).map(r =>
            Array.from(r.querySelectorAll('th,td')).map(c => c.textContent.trim())
        ) : [];
        return {
            alert: al ? al.textContent.trim() : '',
            rows,
            text: p0 ? p0.innerText : ''
        };
    })()""")

    ts = datetime.now(TZ_BO).strftime("%Y%m%d_%H%M%S")
    pdf_exp_b64 = cdp.call("Page.printToPDF", {"printBackground": True, "paperWidth": 8.27, "paperHeight": 11.69})["data"]
    pdf_exp_path = OUT_DIR / f"20261128__NUREJ-10147359__EXP-SIREJ__Datos_y_Partes_Vivo_{ts}.pdf"
    pdf_exp_path.write_bytes(base64.b64decode(pdf_exp_b64))

    cdp.eval_js("""(() => {
        const t1 = document.getElementById('full-width-tab-1');
        if (t1 && !t1.disabled) t1.click();
    })()""")
    time.sleep(2.8)

    act_txt = cdp.eval_js("""(() => {
        const p1 = document.getElementById('full-width-tabpanel-1');
        return p1 ? p1.innerText : (document.body ? document.body.innerText : '');
    })()""") or ""

    pdf_act_b64 = cdp.call("Page.printToPDF", {"printBackground": True, "paperWidth": 8.27, "paperHeight": 11.69})["data"]
    pdf_act_path = OUT_DIR / f"20261128__NUREJ-10147359__EXP-SIREJ__Actuados_Vivo_{ts}.pdf"
    pdf_act_path.write_bytes(base64.b64decode(pdf_act_b64))

    png_vivo_b64 = cdp.call("Page.captureScreenshot", {"format": "png"})["data"]
    png_vivo_path = OUT_DIR / f"20261128__NUREJ-10147359__EXP-SIREJ__Pantalla_Activa_{ts}.png"
    png_vivo_path.write_bytes(base64.b64decode(png_vivo_b64))

    ultimos_actuados = [ln.strip() for ln in act_txt.splitlines() if "-2026" in ln][-12:]

    resumen_md = OUT_DIR / f"20261128__NUREJ-10147359__AUDITORIA-IA__Corte_Vivo_SIREJ_{ts}.md"
    sha_exp = hashlib.sha256(pdf_exp_path.read_bytes()).hexdigest()
    sha_act = hashlib.sha256(pdf_act_path.read_bytes()).hexdigest()

    md_lines = [
        f"# CORTE VIVO SIREJ REACT — BANCO GANADERO S.A. (NUREJ {NUREJ_OBJETIVO})",
        f"- **Fecha y hora de verificacion (Sucre, Bolivia):** {datetime.now(TZ_BO).strftime('%Y-%m-%d %H:%M:%S %z')}",
        f"- **Portal conectado:** `{URL_ADMIN}` via host interno `http://{HOST_CDP}:{PORT_CDP}`",
        f"- **PDF Datos y Partes:** `{pdf_exp_path.name}` (`SHA-256: {sha_exp}`)",
        f"- **PDF Actuados:** `{pdf_act_path.name}` (`SHA-256: {sha_act}`)",
        "",
        "## Datos del Expediente y Lista de Partes",
        "```text",
        exp_info.get("text", "").strip(),
        "```",
        "",
        "## Ultimos Actuados Registrados en SIREJ",
        "```text",
        "\n".join(ultimos_actuados),
        "```",
    ]
    resumen_md.write_text("\n".join(md_lines) + "\n", encoding="utf-8")

    activar_pestana(target_tab["id"])
    subprocess.run(["osascript", "-e", 'tell application "Google Chrome" to activate'], check=False)
    cdp.close()

    print(json.dumps({
        "status": "EXPEDIENTE_CARGADO_OK",
        "nurej": NUREJ_OBJETIVO,
        "browser": ver.get("Browser", ""),
        "alerta": exp_info.get("alert", ""),
        "datos_expediente_extracto": exp_info.get("text", "")[:900],
        "ultimos_actuados": ultimos_actuados,
        "carpeta_salida": str(OUT_DIR),
        "archivos_generados": [pdf_exp_path.name, pdf_act_path.name, png_vivo_path.name, resumen_md.name]
    }, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
