import json
import os
import subprocess
import sys
from pathlib import Path

os.environ["PATH"] = f"/opt/homebrew/bin:/opt/homebrew/sbin:{os.environ.get('PATH', '')}"

import pytesseract
from pdf2image import convert_from_path
from PIL import Image
from pypdf import PdfReader

try:
    from mcp.server.fastmcp import FastMCP
except ImportError:
    from mcp.server.mcpserver import MCPServer as FastMCP

pytesseract.pytesseract.tesseract_cmd = "/opt/homebrew/bin/tesseract"
POPPLER_PATH = "/opt/homebrew/bin"
FFMPEG_BIN = "/opt/homebrew/bin/ffmpeg"

mcp = FastMCP("consorcio-sirej-tools")


@mcp.tool()
def auditar_pdf_fojas(ruta_pdf: str) -> str:
    """Audita un archivo PDF: total de paginas, metadatos y deteccion de paginas sin capa de texto o en blanco."""
    p = Path(ruta_pdf).expanduser().resolve()
    if not p.exists():
        return json.dumps({"error": f"No existe el archivo: {p}"}, ensure_ascii=False)

    reader = PdfReader(str(p))
    paginas_sin_texto = []
    resumen_paginas = []

    for idx, page in enumerate(reader.pages, start=1):
        texto = (page.extract_text() or "").strip()
        caracteres = len(texto)
        if caracteres < 15:
            paginas_sin_texto.append(idx)
        resumen_paginas.append({"pagina": idx, "caracteres_texto": caracteres})

    meta = {str(k): str(v) for k, v in (reader.metadata or {}).items()}
    resultado = {
        "archivo": str(p),
        "total_paginas": len(reader.pages),
        "paginas_sin_capa_texto_requieren_ocr": paginas_sin_texto,
        "metadatos": meta,
        "detalle_inicial": resumen_paginas[:25],
    }
    return json.dumps(resultado, ensure_ascii=False, indent=2)


@mcp.tool()
def ocr_documento_espanol(ruta_archivo: str, pagina_inicio: int = 1, pagina_fin: int = 5) -> str:
    """Ejecuta OCR en espanol (spa) sobre imagenes (PNG/JPG/TIFF) o rangos de paginas de un PDF escaneado."""
    p = Path(ruta_archivo).expanduser().resolve()
    if not p.exists():
        return json.dumps({"error": f"No existe el archivo: {p}"}, ensure_ascii=False)

    sufijo = p.suffix.lower()
    textos = []

    if sufijo == ".pdf":
        imagenes = convert_from_path(
            str(p),
            dpi=300,
            first_page=pagina_inicio,
            last_page=pagina_fin,
            poppler_path=POPPLER_PATH,
        )
        for offset, img in enumerate(imagenes):
            num_pag = pagina_inicio + offset
            txt = pytesseract.image_to_string(img, lang="spa").strip()
            textos.append({"pagina": num_pag, "texto": txt})
    else:
        with Image.open(str(p)) as img:
            txt = pytesseract.image_to_string(img, lang="spa").strip()
            textos.append({"pagina": 1, "texto": txt})

    return json.dumps({"archivo": str(p), "resultados_ocr": textos}, ensure_ascii=False, indent=2)


@mcp.tool()
def normalizar_audio_wav(ruta_multimedia: str) -> str:
    """Extrae y normaliza el audio de un video o grabacion a WAV mono 16 kHz listo para transcripcion."""
    origen = Path(ruta_multimedia).expanduser().resolve()
    if not origen.exists():
        return json.dumps({"error": f"No existe el archivo: {origen}"}, ensure_ascii=False)

    destino = origen.with_name(f"{origen.stem}_16khz.wav")
    cmd = [
        FFMPEG_BIN,
        "-y",
        "-i",
        str(origen),
        "-vn",
        "-acodec",
        "pcm_s16le",
        "-ar",
        "16000",
        "-ac",
        "1",
        str(destino),
    ]
    proc = subprocess.run(cmd, capture_output=True, text=True)
    if proc.returncode != 0:
        return json.dumps({"error": proc.stderr[-800:]}, ensure_ascii=False)

    return json.dumps(
        {"origen": str(origen), "wav_generado": str(destino), "tamano_bytes": destino.stat().st_size},
        ensure_ascii=False,
        indent=2,
    )


if __name__ == "__main__":
    print("Iniciando servidor MCP consorcio-sirej-tools...", file=sys.stderr)
    mcp.run()
