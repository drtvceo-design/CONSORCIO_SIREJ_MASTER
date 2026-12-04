---
description: Audita PDFs, ejecuta OCR en espanol sobre capturas o escaneos y consolida hallazgos tecnicos
---

1. Lista los archivos PDF, imagenes (PNG, JPG, JPEG, WEBP) y audios/videos (MP4, M4A, MP3, OGG) del directorio indicado por el usuario.
2. Para cada PDF, usa la herramienta MCP auditar_pdf_fojas; en las paginas detectadas sin capa de texto o en imagenes sueltas, aplica ocr_documento_espanol.
3. Si existen grabaciones de audio o video pendientes de analisis, conviertelas con normalizar_audio_wav.
4. Genera un reporte tecnico estructurado en Markdown detallando archivo, total de paginas, saltos o paginas sin texto, fechas detectadas y extracto literal verificado.
