---
description: Verifica binarios Homebrew, soporte OCR en espanol, entorno .venv y variables .env
---

1. Ejecuta ./.venv/bin/python -c "from google import genai; import mcp, pypdf, pdf2image, reportlab, docx, PIL, pytesseract, playwright; print('Modulos Python OK')" para confirmar la integridad del .venv.
2. Verifica las versiones operativas ejecutando /opt/homebrew/bin/ffmpeg -version | head -n 1 y comprueba el idioma espanol con /opt/homebrew/bin/tesseract --list-langs | grep spa.
3. Comprueba que exista el archivo .env en la raiz del proyecto mostrando unicamente los nombres de las variables configuradas sin revelar sus valores.
4. Verifica si Ollama responde localmente en http://localhost:11434/api/tags con curl -s --max-time 3 y lista los modelos disponibles si esta encendido.
5. Presenta una tabla tecnica compacta con el estado operativo de CONSORCIO_SIREJ_MASTER.
