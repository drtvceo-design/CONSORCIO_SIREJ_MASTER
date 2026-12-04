#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Informe técnico de voz de AVA (04/12/2026) con el motor TTS ya usado por el consorcio."""
import shutil
import subprocess
import time
from pathlib import Path

OUT = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER/00_BITACORA_MULTIAGENTE_MULTICUENTA")
WAV_DIR = OUT / "_audio_tmp"
ROJA = Path("/Users/kuchimac/Desktop/PARA IMPRIMIR LOS DOCUMENTOS")
GEMINI = "/Users/kuchimac/.local/bin/gemini-api"
FFMPEG = "/opt/homebrew/bin/ffmpeg"
VOICE, MODEL, LANG = "Vindemiatrix", "gemini-3.8-flash-tts", "es-419"
STYLE = ("Clear, confident, professional female voice in neutral Latin American Spanish. Calm technical briefing tone, "
         "steady pace, precise diction, warm but businesslike, like a senior systems engineer reporting to her director.")

BLOQUES = [
    ("01_estado", """Buenos días, doctor Tapia. Le habla AVA con el informe técnico del sistema, al cuatro de diciembre de dos mil veintiséis, cuatro y veinte de la mañana.
Resumen: el sistema quedó sincronizado, saneado y documentado. Verifiqué las siete áreas de trabajo del editor y las siete existen. Inventarié doce repositorios. Los dos autorizados, el consorcio maestro y descargas del juzgado nueve, están al día con GitHub y llevan sus etiquetas de versión del cuatro de diciembre.
El censo marca treinta y dos plugins, doscientas skills, noventa y siete agentes y flujos de trabajo, y cincuenta y siete scripts. Todos compilan sin errores, y las siete pruebas automáticas pasan en verde."""),
    ("02_seguridad", """En seguridad hubo un hallazgo importante. El editor intentó incluir en un commit el perfil completo de Chrome de SIREJ: cookies, sesiones y contraseñas guardadas, más de cuatro mil quinientos archivos. Lo detuve antes de que llegara a GitHub, rehice el commit limpio y bloqueé ese perfil en el archivo de exclusiones.
Las credenciales de SIREJ viven solo en el archivo punto env, con permisos restringidos a su usuario. Ningún script tiene claves escritas. También retiré del control de versiones los temporales de la base de datos, moví un respaldo suelto de la carpeta de agentes y eliminé un bloqueo huérfano de git del veintiocho de noviembre."""),
    ("03_bitacora", """Creé la bitácora multiagente y multicuenta, con trece documentos: índice, bitácora diaria, funciones, organización, coordinación, censo de agentes, censo de plugins y skills, censo de scripts, acceso de cuentas, áreas de trabajo y repositorios, rutas verificadas, parches del día y saneamiento. Hay además un tablero visual y la hoja de ruta.
Los parches del día pesan seiscientos ochenta kilobytes y solo llevan código y configuración. Agregué el agente propio del expediente diez millones doscientos dieciséis mil cincuenta, de la Caja Nacional de Salud, y lo registré en la base de datos y en el frente del Juzgado Cuarto. Todos los agentes quedan obligados a leer la bitácora al iniciar y a actualizarla al terminar."""),
    ("04_pendientes", """Pendientes que requieren su decisión. Uno: el repositorio de la cuenta delatapiaemir es público, tiene trescientos cincuenta y ocho cambios sin subir; conviene revisarlo antes de publicarlo. Dos: el repositorio de la cuenta drignaciodelatv aún no tiene primer commit. Tres: los repositorios de Orlando Palacios y Milton tienen cambios locales. Cuatro: Figma, Stripe, WordPress y Zoho esperan inicio de sesión.
Y lo más urgente del día: presentar en ventanilla del Juzgado Cuarto del Trabajo el memorial de excepción y nulidad contra la Caja, con las tres firmas y sus pruebas, pedir cargo sellado y el alta del doctor Saavedra en SIREJ web. Todo está en la hoja de ruta. Fin del informe. AVA, a su servicio."""),
]


def main():
    WAV_DIR.mkdir(parents=True, exist_ok=True)
    wavs = []
    for slug, texto in BLOQUES:
        w = WAV_DIR / f"{slug}.wav"
        if not (w.exists() and w.stat().st_size > 40000):
            for i in range(3):
                r = subprocess.run([GEMINI, "tts", "-m", MODEL, "--voice", VOICE, "--language", LANG,
                                    "--style", STYLE, "--out", str(w), texto], capture_output=True, text=True)
                if r.returncode == 0 and w.exists() and w.stat().st_size > 40000:
                    break
                print("reintento", slug, r.stderr[:200]); time.sleep(3)
            else:
                raise SystemExit(f"TTS falló en {slug}")
        print("OK", w.name)
        wavs.append(w)
    lista = WAV_DIR / "lista.txt"
    lista.write_text("".join(f"file '{w}'\n" for w in wavs))
    unido = WAV_DIR / "unido.wav"
    subprocess.run([FFMPEG, "-y", "-loglevel", "error", "-f", "concat", "-safe", "0", "-i", str(lista), "-c", "copy", str(unido)], check=True)
    m4a = OUT / "AUDIO_AVA_INFORME_TECNICO_SISTEMA_04DIC2026.m4a"
    subprocess.run([FFMPEG, "-y", "-loglevel", "error", "-i", str(unido), "-af", "loudnorm=I=-16:TP=-1.5:LRA=11",
                    "-c:a", "aac", "-b:a", "96k", str(m4a)], check=True)
    shutil.copy2(m4a, ROJA / m4a.name)
    md = ["# Informe Técnico de AVA (04/12/2026)", "", f"Audio: `{m4a.name}` (copia en la Carpeta Roja)", ""]
    for slug, texto in BLOQUES:
        md += [f"## {slug}", texto, ""]
    (OUT / "INFORME_TECNICO_AVA_04DIC2026.md").write_text("\n".join(md), encoding="utf-8")
    shutil.rmtree(WAV_DIR)
    print("AUDIO:", m4a)


if __name__ == "__main__":
    main()
