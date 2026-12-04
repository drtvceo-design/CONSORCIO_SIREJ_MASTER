# Reglas Estrictas de Entorno Local (macOS Apple Silicon)

1. Interprete Python Obligatorio: Ejecuta todo script o modulo usando siempre ./.venv/bin/python y ./.venv/bin/pip. Nunca uses el python global del sistema.
2. SDK de Gemini Correcto: Importa from google import genai del paquete oficial google-genai cargando GEMINI_API_KEY desde .env con python-dotenv. Nunca ejecutes gemini-api en zsh.
3. Higiene de Comandos en Terminal: No incluyas comentarios intercalados ni caracteres sin escapar al enviar comandos a subshells zsh.
4. Herramientas Multimedia, PDF y OCR: Los binarios ffmpeg, pdftotext, pdftoppm y tesseract (con soporte spa) residen en /opt/homebrew/bin.
5. Seguridad de Credenciales: Nunca imprimas en consola el contenido de .env ni subas claves o entornos .venv a Git.
