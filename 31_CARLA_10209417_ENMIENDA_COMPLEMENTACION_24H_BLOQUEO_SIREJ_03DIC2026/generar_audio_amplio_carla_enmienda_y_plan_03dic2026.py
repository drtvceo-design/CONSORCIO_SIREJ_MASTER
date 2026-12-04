#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
generar_audio_amplio_carla_enmienda_y_plan_03dic2026.py

Genera el Audio Amplio, Claro y Bien Explicado de la Dra. Ava Saavedra Gonzales
sobre el proceso Carla Valeria Loayza Reyes Ortiz (NUREJ 10209417 · Causa 47/2026):
  1. Confirmación del envío SIREJ-WEB de hoy (03/12/2026 12:39:08) y por qué mañana se presenta físico.
  2. Qué pedimos exactamente en el Memorial de Enmienda 24h (6 pedidos + efecto suspensivo Art. 226.IV CPC).
  3. Qué pruebas exactas subimos hoy (28 págs. firmadas + 4 QRs) y qué llevamos mañana en físico.
  4. Recopilación sistemática de TODOS los errores que atacamos (19 Anormalidades + 10 errores de la Sentencia 66/2026).
  5. Plan estratégico completo paso a paso (Hoy -> Mañana OGP -> Apelación Efecto Suspensivo + 3 Diferidas -> Escudo Sala Social 1ª).

Ingeniería vocal (idéntica al estándar continuo probado):
  - 5 bloques largos continuos, voz Vindemiatrix (gemini-3.8-flash-tts, es-419 neutro).
  - CERO atempo; normalización lineal EBU R128 en 2 pasadas (-16 LUFS); respiración natural de 0.45 s.
  - Exporta MP3 HD (192k), M4A Apple HD (160k) y M4A WhatsApp (64k) en Carpeta de trabajo, Escritorio y Carpeta Roja.
"""

from __future__ import annotations

import json
import re
import shutil
import subprocess
import time
from pathlib import Path

WORK_DIR = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER/31_CARLA_10209417_ENMIENDA_COMPLEMENTACION_24H_BLOQUEO_SIREJ_03DIC2026")
AUDIO_DIR = WORK_DIR / "AUDIO_EXPLICACION_AMPLIA_ENMIENDA_Y_PLAN_03DIC2026"
WAV_DIR = AUDIO_DIR / "bloques_wav"
DESKTOP = Path("/Users/kuchimac/Desktop")
CARPETA_ROJA = DESKTOP / "PARA IMPRIMIR LOS DOCUMENTOS"

GEMINI_BIN = "/Users/kuchimac/.local/bin/gemini-api"
FFMPEG_BIN = "/opt/homebrew/bin/ffmpeg"
FFPROBE_BIN = "/opt/homebrew/bin/ffprobe"

VOICE_NAME = "Vindemiatrix"
TTS_MODEL = "gemini-3.8-flash-tts"
TTS_LANG = "es-419"
TTS_STYLE = (
    "Natural, clear, authoritative yet warm human female voice speaking neutral Latin American Spanish "
    "with zero regional accent. Poised, articulate, well-paced, structured, and reassuring delivery, "
    "like a senior litigation strategist lawyer giving a thorough, crystal-clear verbal briefing to her "
    "principal partner. Maintain completely uniform vocal tone, natural phrasing, clear pauses between "
    "numbered sections, and zero choppy cadence."
)

BLOQUES = [
    (
        "01_Confirmacion_Envio_SIREJ_y_Tiempo_Procesal",
        "Bloque 1 — Confirmación del Envío en SIREJ-WEB de Hoy (12:39:08), Bloqueo Comprobado y Tiempo Procesal Ganado",
        """Doctor Ignacio, reciba un saludo muy cordial y firme. Le habla la doctora Ava Saavedra Gonzales, del equipo jurídico del doctor Julio César Saavedra Gonzales. He preparado este audio amplio, ordenado y completamente detallado sobre el expediente de Carla Valeria Loayza Reyes Ortiz, Nurej diez veinte noventa y cuatro diecisiete, Causa cuarenta y siete quebrado dos mil veintiséis, en el Juzgado Tercero del Trabajo de Sucre, para explicarle con absoluta claridad qué acabamos de enviar hoy en línea, qué pedimos exactamente, qué pruebas hemos adjuntado, cuáles son todos los errores de la sentencia y del juzgado que estamos atacando, y cuál es el plan completo paso a paso desde hoy hasta la revocatoria o nulidad ante la Sala Social Primera.

Comencemos por la noticia inmediata más importante. Hoy jueves tres de diciembre de dos mil veintiséis, a las once de la mañana con veinticuatro minutos y diez segundos, el Juzgado Tercero del Trabajo registró finalmente la primera notificación oficial de la Sentencia número sesenta y seis quebrado dos mil veintiséis, mediante la cédula diez veinte noventa y cuatro diecisiete guion cincuenta y dos. A partir de ese instante exacto empezó a correr el plazo fatal de veinticuatro horas previsto en el artículo doscientos veintiséis parágrafo tercero del Código Procesal Civil y el artículo doscientos cuatro del Código Procesal del Trabajo, plazo que vence mañana viernes cuatro de diciembre a las once y veinticuatro de la mañana.

Pues bien, cumpliendo su instrucción expresa, hoy mismo a las doce y cincuenta y tres de la tarde con veintinueve segundos acabamos de ingresar oficialmente por el portal Sirej Web el Memorial de Explicación, Complementación y Enmienda de veinticuatro horas con todas sus pruebas integradas, obteniendo el Cargo Oficial número dieciocho millones seiscientos cuarenta y un mil quinientos sesenta y nueve, dirigido directamente al Juzgado Tercero del Trabajo de Sucre. Permítame explicarle además algo muy revelador que ocurrió durante la carga: al consultar el expediente diez veinte noventa y cuatro diecisiete, el portal volvió a confirmar en vivo el bloqueo contra el abogado patrocinante mostrando en pantalla el aviso literal usted no está registrado como patrocinante o parte del expediente, consulte con secretaría de juzgado, con la pestaña Casillero apagada en gris. Al probar primero por Plataforma general, el sistema mostraba un aviso verde pero no generaba número de cargo ni fila visible. Por eso activamos de inmediato la ruta verificada de Operaciones en Archivo apuntando directamente a la unidad Juzgado Tercero del Trabajo, donde el servidor registró la fila oficial con fecha tres de diciembre de dos mil veintiséis a las doce y cincuenta y tres con veintinueve segundos, usuario webEx, y emitió el Cargo Oficial verificado número dieciocho millones seiscientos cuarenta y un mil quinientos sesenta y nueve junto con su ticket oficial con código de barras. Tanto la captura del bloqueo, como la tabla oficial con el cargo dieciocho millones seiscientos cuarenta y un mil quinientos sesenta y nueve, el ticket oficial y el comprobante en tamaño A cuatro ya están guardados en la Carpeta Roja, en la base de datos central y publicados en línea en nuestro portal de verificación QR.

¿Qué tiempo procesal exacto nos da esta jugada? Dos beneficios decisivos. Primero, al presentar esta enmienda dentro de las veinticuatro horas, activamos de pleno derecho el efecto suspensivo automático del artículo doscientos veintiséis parágrafo cuarto del Código Procesal Civil: el plazo de cinco días hábiles para presentar la apelación principal de la sentencia queda legalmente suspendido y recién volverá a correr desde que la jueza dicte y nos notifique válidamente el Auto Complementario motivado. Segundo, al haber disparado el respaldo electrónico hoy mismo y al presentar mañana antes de las once de la mañana el ejemplar físico con firmas autógrafas y anexos en la ventanilla de Plataforma física de Sucre, cerramos cualquier intento del juzgado de ocultar el escrito virtual, manteniendo además como candado preventivo máximo el jueves diez de diciembre para nuestra apelación principal."""
    ),
    (
        "02_Que_Pedimos_Exactamente_Seis_Pedidos_Nucleares",
        "Bloque 2 — Qué Pedimos Exactamente en el Memorial (Los Seis Pedidos Simétricos y el Recurso Insertado)",
        """Ahora expliquemos con toda precisión qué pedimos exactamente en el memorial que acabamos de enviar. El escrito está estructurado con simetría estricta en seis capítulos y seis puntos de petitorio, de modo que ningún punto quede suelto ni pueda evadirse con un decreto genérico.

Primer pedido: que se admita en término fatal de veinticuatro horas nuestra Solicitud de Explicación, Complementación y Enmienda contra la Sentencia número sesenta y seis quebrado dos mil veintiséis, dejando constancia expresa de la suspensión automática del plazo de apelación y pronunciándose de manera puntual y motivada sobre diez errores objetivos, aritméticos, de foliación y de incongruencia que detallaré en un momento.

Segundo pedido: que se tenga por probada documental y gráficamente la denegación técnica de acceso al casillero electrónico del abogado patrocinante, doctor Julio César Saavedra Gonzales, y que se ordene en el día a Secretaría su registro y habilitación plena en el sistema Sirej Web junto a la empleadora registral Vaser Lipo Center sociedad de responsabilidad limitada, representada por el licenciado Marvin Gilmar Medrano Chamoso, dejando establecido que ningún plazo perjudicial puede computarse contra nuestra defensa mientras el propio órgano judicial mantenga bloqueado el casillero.

Tercer pedido: que Secretaría emita informe circunstanciado sobre la manipulación e inserción retroactiva detectada hoy en flagrancia entre las diez y veintinueve y las once y cincuenta y dos de la mañana —lo que hemos catalogado como la Anormalidad número diecinueve—, ordenando al mismo tiempo la incorporación física y digital a obrados de nuestro memorial suspensivo Cargo dieciocho millones quinientos sesenta y tres mil ochenta y ocho del diecisiete de noviembre que hoy figura roto con error quinientos, de nuestros dos memoriales previos dañados en el sistema y de los siete escritos remitidos por Sirej Web entre el veintiséis de noviembre y el dos de diciembre que todavía aparecen invisibles.

Cuarto pedido —y aquí está el recurso procesal de fondo que insertamos dentro del mismo escrito—: articulamos formal Incidente de Nulidad Absoluta de Obrados hasta el vicio más antiguo y Reposición Atemporal en cualquier estado del proceso, fundados en la supremacía constitucional, el artículo diecisiete parágrafo primero de la Ley cero veinticinco, los artículos noventa y cinco, ciento cinco, ciento seis, doscientos veintiséis, doscientos veintisiete y doscientos cincuenta y tres de la Ley cuatro treinta y nueve, y la Sentencia Constitucional cuatrocientos cincuenta quebrado dos mil doce sobre cosa juzgada aparente. Pedimos que la jueza acate de inmediato el hecho nuevo vinculante dictado por su propio superior jerárquico hace seis días, el Auto de Vista número doscientos veintitrés quebrado dos mil veintiséis del veintisiete de noviembre, así como el Auto de Vista Firme ciento treinta y uno quebrado dos mil veintiséis, excluyendo al socio cuotista doctor Ignacio Pastor Tapia Vargas bajo el artículo ciento noventa y cinco del Código de Comercio, reconociendo al licenciado Marvin Medrano y declarando inejecutable la condena contra la nada jurídica denominada Clínica Vaser Lipo Center.

Quinto pedido: que se otorgue plena fe probatoria, bajo el artículo setenta y ocho de la Ley ciento sesenta y cuatro, a los cuatro códigos QR escaneables en tres segundos incrustados en el memorial y a la bóveda probatoria completa publicada en apple guion technology punto com barra diez veinte noventa y cuatro diecisiete punto html.

Y sexto pedido: exigimos que todo se resuelva mediante un Auto Interlocutorio expresamente motivado y numerado en el Libro de Tomas de Razón, conforme al artículo noventa y cuatro de la Ley cero veinticinco, prohibiendo decretos evasivos o truncados, conminando a Secretaría a elevar en veinticuatro horas la Compulsa retenida desde el diez de noviembre, y dejando formulada reserva expresa de interponer la Apelación en Efecto Suspensivo del artículo doscientos cinco del Código Procesal del Trabajo junto con la expresión conjunta de agravios de las tres apelaciones concedidas en efecto diferido."""
    ),
    (
        "03_Que_Pruebas_Enviamos_Hoy_y_Que_Llevamos_Manana",
        "Bloque 3 — Qué Pruebas Exactas Subimos Hoy en las 28 Páginas y Qué Presentamos Mañana en Físico en OGP",
        """Veamos ahora, página por página, exactamente qué pruebas acabamos de subir hoy en el archivo firmado de un megabyte con seiscientos veinticinco kilobytes y qué presentaremos mañana en formato físico.

El archivo que ingresó hoy a Plataforma Sucre tiene veintiocho páginas ordenadas con precisión quirúrgica y pesa menos de uno punto ochenta y cinco megabytes para garantizar recepción limpia sin rechazo del servidor.

Las páginas uno a dieciséis contienen el memorial íntegro en letra Arial trece puntos, firmado electrónicamente por el licenciado Marvin Medrano por Vaser Lipo Center sociedad de responsabilidad limitada, por usted doctor Ignacio bajo expresa reserva del velo societario, y por el doctor Julio César Saavedra Gonzales con sello y matrícula profesional. Dentro de esas dieciséis páginas van incrustadas directamente tres pruebas visuales de impacto inmediato: primero, en la página nueve, la Lámina Probatoria número uno con la captura real de pantalla de hoy tres de diciembre donde se lee con nitidez el código diez veinte noventa y cuatro diecisiete, el mensaje de bloqueo usted no está registrado como patrocinante o parte y la pestaña Casillero apagada en gris; segundo, en la página diez, la tabla forense comparativa entre el corte de las diez y veintinueve y el corte de las once y cincuenta y dos de hoy demostrando la inserción retroactiva de dos actuados con veintidós días de retraso; y tercero, en la página trece, un panel con cuatro códigos QR verificables al instante con cualquier teléfono celular, que abren directamente el portal completo con los cincuenta y cinco actuados reparados, el Auto de Vista doscientos veintitrés, el dossier del Seprec con el Poder doscientos veinticuatro y el comprobante de rechazo del dos de diciembre.

La página diecisiete del paquete enviado hoy es el Comprobante Oficial de Rechazo del Servidor Sirej Web de ayer dos de diciembre a las quince horas con nueve minutos y cuarenta y siete segundos, acreditando que al intentar subir el saneamiento del Auto de Vista doscientos veintitrés, el sistema ya arrojó la misma negativa literal.

Y las páginas dieciocho a veintiocho integran el Anexo Compilado de Fe Pública Estatal: las siete hojas completas del Auto de Vista número doscientos veintitrés quebrado dos mil veintiséis de la Sala Social Primera del veintisiete de noviembre, Tomo treinta y uno, fojas ciento treinta y tres a ciento treinta y seis; el Certificado Específico del Seprec número un millón ciento setenta y seis mil trescientos cincuenta con código QR oficial; el Poder notarial número doscientos veinticuatro quebrado dos mil veintiséis del licenciado Marvin Medrano con código QR de la Dirección del Notariado; y el Auto de Vista Firme ciento treinta y uno quebrado dos mil veintiséis del dos de septiembre.

¿Y qué presentaremos mañana viernes cuatro de diciembre en físico en la ventanilla de Plataforma de Sucre antes de las once de la mañana? Llevaremos el paquete de la Carpeta Roja con firmas autógrafas originales: el memorial impreso en A cuatro con margen superior libre de cinco centímetros para el sello y código de barras, acompañado del Comprobante Oficial Dual de hoy a las doce y treinta y nueve que lleva tanto la foto del bloqueo como la foto del mensaje verde de ingreso exitoso, más el recibo de rechazo del dos de diciembre, las copias simples con QR del Auto de Vista doscientos veintitrés, el Seprec, el Poder doscientos veinticuatro y la impresión del memorial dieciocho millones quinientos cuarenta y un mil novecientos cuarenta y tres de Carla inyectado hoy retroactivamente. Con eso, si el juzgado intenta desconocer la presentación en línea, queda atrapado por el sello físico original presentado dentro de las veinticuatro horas."""
    ),
    (
        "04_Recopilacion_Integral_de_Todos_los_Errores_que_Atacamos",
        "Bloque 4 — Recopilación Sistemática de Todos los Errores que Atacamos (19 Anormalidades y 10 Vicios Demoledores de la Sentencia)",
        """Hagamos ahora una recopilación clara y completa de todos los errores que hemos descubierto y que estamos atacando, agrupados en cinco bloques demoledores que desarman por completo la Sentencia número sesenta y seis quebrado dos mil veintiséis de doscientos setenta y nueve mil bolivianos más el treinta por ciento de multa, que elevaría la condena por encima de los trescientos sesenta y dos mil bolivianos.

Primer bloque de errores: cronología adulterada y manipulación del sistema Sirej. La sentencia figura cargada el diecisiete de noviembre a las diez y cincuenta y uno de la mañana —apenas cincuenta y un minutos después de que ingresamos nuestra enmienda suspensiva Cargo dieciocho millones quinientos sesenta y tres mil ochenta y ocho contra el Auto seiscientos treinta y nueve—, pero aparece fechada en su página dieciocho el primero de diciembre de dos mil veintiséis, catorce días después, devuelta fuera de horario a las seis y veintisiete de la tarde y sin firmas ni sellos en su archivo digital. Lo mismo hicieron con los Autos seiscientos treinta y ocho y seiscientos treinta y nueve: los grabaron de noche el doce de noviembre pasadas las seis y media de la tarde y los posfecharon al trece de noviembre. Además, la supuesta inspección ocular del dieciséis de octubre a fojas doscientos ochenta y seis y doscientos ochenta y siete registra cero eventos en el Sirej, y la Compulsa ordenada el diez de noviembre lleva más de veintitrés días retenida sin subir a la Sala Social Primera. Y hoy coronamos todo atrapando la Anormalidad número diecinueve en vivo: entre las diez y veintinueve y las once y cincuenta y dos de la mañana inyectaron veintidós días tarde dos escritos fechados once de noviembre —el dieciocho millones quinientos cuarenta y un mil cincuenta y cinco que está vacío sin PDF, y el dieciocho millones quinientos cuarenta y un mil novecientos cuarenta y tres que es la respuesta de Carla usada el doce de noviembre—, notificaron a las once y veinticuatro y cinco minutos después, a las once y veintinueve, ejecutaron Editar Direcciones sin habilitar el casillero del abogado, mientras nuestros siete memoriales virtuales siguen invisibles en cero y nuestro cargo del diecisiete de noviembre sigue roto con error quinientos.

Segundo bloque de errores: mutilación masiva y chapucería formal en veintidós actuados judiciales. De veintinueve resoluciones del juzgado, dieciséis llevan el código mutilado como Nurej diez y la causa en blanco; el decreto del catorce de septiembre que señaló la inspección tiene el juzgado y el Nurej completamente vacíos; y cinco autos carecen de número correlativo en violación del artículo noventa y cuatro de la Ley cero veinticinco. En la propia sentencia la página uno dice Expediente sesenta y dos quebrado dos mil veinticuatro —un proceso ajeno— y escribe mal la palabra coactivo; las dieciocho páginas repiten el encabezado mal escrito Clina Vaser Lipo Center omitiendo el apellido Loayza; y al pie de la página dieciocho dejaron pegados dos decretos rotos sin firma, uno diciendo literalmente que los hechos ya fueron coma ser rechaza el mismo, y el otro un escueto estese al estado del proceso. A eso se suman un decreto de septiembre que hablaba de etapa de ejecución en pleno periodo probatorio y un acta de testigos con una fecha inexistente en el calendario, martes once de noviembre de dos mil veintiséis.

Tercer bloque de errores: fractura subjetiva absoluta y desacato a la Sala Social Primera. El Auto de Admisión del veintidós de julio admitió la demanda únicamente contra la persona natural Ignacio Pastor Tapia Vargas. La propia Carla Loayza lo confesó dos veces por escrito: el nueve de noviembre y nuevamente en la página uno de su memorial del once de noviembre inyectado hoy, donde declara expresamente que su demanda fue instaurada contra Ignacio Pastor Tapia Vargas. A su vez, la jueza rechazó siete veces al representante legal de Vaser Lipo Center sociedad de responsabilidad limitada, licenciado Marvin Medrano, diciéndole expresamente el veintidós de octubre y el cuatro de noviembre en decretos mutilados Nurej diez que no es parte del proceso. Sin embargo, al sentenciar cambia arbitrariamente al demandado y condena a Clínica Vaser Lipo Center representada por Ignacio Pastor Tapia Vargas, un ente inexistente con una representación falsa desmentida por el Seprec y prohibida por el Auto de Vista doscientos veintitrés del veintisiete de noviembre y el Auto de Vista Firme ciento treinta y uno.

Cuarto bloque de errores: indefensión probatoria y testigos legalmente inhabilitadas. La propia jueza ordenó el diez de septiembre oficiar al Simes para verificar el ingreso de la actora al sector público, y dictó sentencia sin esperar jamás esa prueba. Ignoró un mes entero el pedido de enlace Zoom y la pericia informática de WhatsApp del quince de septiembre para celebrar dos audiencias relámpago de tres minutos el quince de octubre y fabricar una confesión ficta. Y basó su fallo en dos testigos expresamente inhabilitadas por el artículo ciento sesenta y nueve del Código Procesal del Trabajo por tener juicios laborales activos en el mismo juzgado tercero —Blanca Soliz y Sarah Loayza, demandada además en vía civil—, mientras que su otra testigo, Viviana Abuawad, destruyó la pretensión salarial al declarar que el pago por porcentaje duró un periodo pequeño y luego volvió a sueldo fijo, y las propias boletas y extracto de la gestora presentados por Carla a fojas noventa y ocho a ciento siete prueban que ingresó recién el diecinueve de noviembre de dos mil dieciocho con un salario de cuatro mil quinientos ochenta y dos bolivianos, no dieciocho mil.

Quinto bloque de errores: contradicciones aritméticas groseras, fojas fantasma e incongruencia interna de la sentencia. En la página uno dice que la demanda está en fojas dos a nueve, y en la página diecisiete dice fojas nueve a dieciocho. En la página seis inventa fojas fantasma inexistentes —fojas setenta y dos a setecientos setenta y fojas setecientos setenta y uno a setecientos ochenta y uno— en un cuaderno que ni siquiera llega a cuatrocientas hojas. En la página diecisiete fija la fecha final el dos de febrero de dos mil veintitrés y en la página dieciocho la cambia al veintiocho de febrero, lo que ya no da siete años y dos meses sino siete años y tres meses. En la página catorce dejó pegado un párrafo borrador que condiciona el sueldo de dieciocho mil bolivianos a que las pruebas lo acrediten como remuneración habitual y no como mera estimación, condición que jamás se cumplió porque no existe una sola prueba de los últimos tres meses. En aguinaldos, la página dieciséis declara probadas cinco gestiones y manda calcularlas con el salario histórico de cada año, pero la página dieciocho liquida setenta y dos mil bolivianos, que es exactamente cuatro por dieciocho mil: ni cinco gestiones ni salario de cada gestión. En vacaciones, la página diecisiete redacta el disparate aritmético de cuarenta días equivalentes a dos periodos anuales de cuarenta días. En hechos no probados escribe ninguno, pero enseguida declara la demanda probada en parte omitiendo resolver los dieciséis mil bolivianos de salarios devengados y la prima anual. Y para cerrar, la multa de mil bolivianos del Auto seiscientos treinta y nueve tiene doble numeral quinto, recorta palabras, aplica falsamente el artículo ciento veintiocho de la Ley cero veinticinco y se autocontradice con sus propios autos del diez y del mismo trece de noviembre."""
    ),
    (
        "05_Plan_Estrategico_Completo_Paso_a_Paso_y_Cierre",
        "Bloque 5 — Plan Estratégico Completo Paso a Paso (Hoy, Mañana, Apelación Suspensiva + 3 Diferidas y Escudo de Sala)",
        """Con todos estos errores documentados y blindados, repasemos el plan estratégico completo en cinco pasos claros para ganar este proceso de manera definitiva.

Paso uno, ya cumplido hoy tres de diciembre a las doce y cincuenta y tres de la tarde: ingresamos la Enmienda y Complementación de veinticuatro horas con el Incidente de Nulidad y la prueba del bloqueo por Sirej Web directamente al Juzgado Tercero del Trabajo, obteniendo el Cargo Oficial verificado número dieciocho millones seiscientos cuarenta y un mil quinientos sesenta y nueve con fila visible en la tabla y ticket oficial con código de barras, publicando el comprobante junto a toda la evidencia en nuestro portal de verificación QR. Con esto dejamos clavada la bandera de la suspensión automática del plazo de apelación.

Paso dos, mañana viernes cuatro de diciembre antes de las once de la mañana: ingresamos el ejemplar físico del memorial con firmas autógrafas originales en la ventanilla de Plataforma física de Sucre, adjuntando el comprobante dual del envío de hoy, el recibo de rechazo de ayer y el legajo de respaldo con el Auto de Vista doscientos veintitrés y los certificados del Seprec. En el mismo acto dejamos constancia en secretaría exigiendo que habiliten de una vez el casillero electrónico del doctor Julio César Saavedra Gonzales.

Paso tres, preparación inmediata de nuestro golpe principal: mientras el juzgado tramita y notifica el Auto Complementario que resuelve esta enmienda —ganándonos días valiosos gracias al efecto suspensivo del artículo doscientos veintiséis parágrafo cuarto—, redactaremos y dejaremos listo nuestro Recurso Principal de Apelación contra la Sentencia número sesenta y seis quebrado dos mil veintiséis en EFECTO SUSPENSIVO conforme al artículo doscientos cinco del Código Procesal del Trabajo. ¿Por qué este recurso es letal para el juzgado? Porque la apelación de sentencia en materia laboral se concede obligatoriamente en efecto suspensivo, lo que paraliza totalmente la competencia del juzgado tercero, impide cualquier ejecución o apremio, y obliga a remitir el expediente íntegro a la Sala Social y Administrativa Primera —la misma Sala que hace seis días acaba de darnos la razón categórica en el Auto de Vista número doscientos veintitrés—. Además, por mandato del artículo doscientos sesenta y cuatro parágrafo segundo del Código Procesal Civil, dentro de ese mismo recurso fundaremos obligatoriamente los agravios de las tres apelaciones que la jueza nos retuvo en efecto diferido —los autos del veintiocho de octubre, del diez de noviembre y el Auto seiscientos treinta y nueve con la multa ilegal de mil bolivianos—, logrando que la Sala revise y anule toda la cadena de atropellos en un solo fallo superior. Como regla de máxima seguridad procesal, jamás dejaremos pasar el jueves diez de diciembre como candado preventivo si el juzgado intentara dilatar o no notificar el auto de enmienda.

Paso cuatro, escudo de escalamiento automático si el juzgado intenta bloquear la alzada: si llegaran a rechazar la apelación, concederla en un efecto menor al suspensivo o retener el expediente más de veinticuatro horas después de concedida, activamos en el acto el Recurso de Compulsa y la Queja Directa ante la Sala Social Primera por los artículos doscientos setenta y nueve a doscientos ochenta y uno de la Ley cuatro treinta y nueve, junto con solicitud de Inspección In Situ ante el Consejo de la Magistratura respaldada por las diecinueve anormalidades y las capturas de hoy. Y si contra toda ley alguien intentara despachar un mandamiento de apremio contra usted como socio cuotista, activamos inmediatamente Acción de Libertad preventiva con el Auto de Vista doscientos veintitrés y el Auto de Vista Firme ciento treinta y uno en la mano.

Paso cinco, victoria ante el Tribunal Superior: al llegar a la Sala Social Primera con las diecinueve anormalidades verificables en tres segundos por código QR, las fojas fantasma, los errores matemáticos evidentes, las testigos inhabilitadas, el bloqueo del abogado y el desacato abierto al propio Auto de Vista doscientos veintitrés, la sentencia queda jurídicamente insostenible y el escenario natural es la nulidad de obrados hasta el vicio más antiguo o la revocatoria total que proteja definitivamente su patrimonio y su libertad.

Doctor Ignacio, el expediente está completamente radiografiado, el envío de hoy ya quedó asegurado dentro de plazo con comprobante oficial y la ruta para mañana y para la apelación suspensiva está trazada con total claridad. Seguimos firmes, paso a paso, listos para preparar el paquete físico de mañana y el recurso de apelación suspensiva cuando usted nos indique. Le habló la doctora Ava Saavedra Gonzales."""
    ),
]


def duracion_seg(path: Path) -> float:
    out = subprocess.check_output(
        [FFPROBE_BIN, "-v", "error", "-show_entries", "format=duration", "-of", "csv=p=0", str(path)],
        text=True,
    ).strip()
    return float(out)


def generar_wav_bloque(idx: int, slug: str, texto: str) -> Path:
    wav_path = WAV_DIR / f"{slug}.wav"
    if wav_path.exists() and wav_path.stat().st_size > 40000:
        print(f"  [CACHE] {wav_path.name} ({duracion_seg(wav_path):.1f}s)", flush=True)
        return wav_path

    cmd = [
        GEMINI_BIN, "tts",
        "-m", TTS_MODEL,
        "--voice", VOICE_NAME,
        "--language", TTS_LANG,
        "--style", TTS_STYLE,
        "--out", str(wav_path),
        texto,
    ]
    for intento in range(1, 4):
        print(f"  [TTS {idx:02d}/{len(BLOQUES)}] Generando {slug} ({len(texto.split())} palabras, intento {intento})...", flush=True)
        res = subprocess.run(cmd, capture_output=True, text=True)
        if res.returncode == 0 and wav_path.exists() and wav_path.stat().st_size > 40000:
            dur = duracion_seg(wav_path)
            print(f"    -> OK: {wav_path.name} ({dur:.1f}s, {wav_path.stat().st_size/1024:.0f} KB)", flush=True)
            return wav_path
        print(f"    -> Reintentando ({res.returncode}): {res.stderr[:280]}", flush=True)
        time.sleep(3)
    raise RuntimeError(f"No se pudo sintetizar el bloque {slug}")


def normalizar_bloque_dos_pasadas(src_wav: Path, dst_wav: Path) -> float:
    trimmed = dst_wav.with_name(f"_trim_{dst_wav.name}")
    trim_filter = (
        "highpass=f=55,"
        "silenceremove=start_periods=1:start_duration=0.04:start_threshold=-50dB,"
        "areverse,"
        "silenceremove=start_periods=1:start_duration=0.04:start_threshold=-50dB,"
        "areverse"
    )
    subprocess.run(
        [FFMPEG_BIN, "-y", "-i", str(src_wav), "-af", trim_filter, "-ar", "44100", "-ac", "1", "-c:a", "pcm_s16le", str(trimmed)],
        check=True, capture_output=True,
    )
    measure = subprocess.run(
        [FFMPEG_BIN, "-i", str(trimmed), "-af", "loudnorm=I=-16:TP=-1.5:LRA=11:print_format=json", "-f", "null", "-"],
        capture_output=True, text=True, check=True,
    )
    m = re.search(r"\{[^{}]*\"input_i\"[^{}]*\}", measure.stderr, re.DOTALL)
    dur_trim = duracion_seg(trimmed)
    fade_out_start = max(0.0, dur_trim - 0.03)
    if m:
        stats = json.loads(m.group(0))
        ln_filter = (
            f"loudnorm=I=-16:TP=-1.5:LRA=11:linear=true"
            f":measured_I={stats['input_i']}"
            f":measured_LRA={stats['input_lra']}"
            f":measured_TP={stats['input_tp']}"
            f":measured_thresh={stats['input_thresh']}"
            f":offset={stats['target_offset']},"
            f"afade=t=in:st=0:d=0.025,afade=t=out:st={fade_out_start:.3f}:d=0.025"
        )
    else:
        ln_filter = f"loudnorm=I=-16:TP=-1.5:LRA=11,afade=t=in:st=0:d=0.025,afade=t=out:st={fade_out_start:.3f}:d=0.025"

    subprocess.run(
        [FFMPEG_BIN, "-y", "-i", str(trimmed), "-af", ln_filter, "-ar", "44100", "-ac", "1", "-c:a", "pcm_s16le", str(dst_wav)],
        check=True, capture_output=True,
    )
    trimmed.unlink(missing_ok=True)
    return duracion_seg(dst_wav)


def main() -> None:
    AUDIO_DIR.mkdir(parents=True, exist_ok=True)
    WAV_DIR.mkdir(parents=True, exist_ok=True)

    print(f"=== GENERANDO AUDIO AMPLIO CARLA 10209417 ({VOICE_NAME} · {TTS_MODEL}) ===", flush=True)
    norm_wavs = []
    duraciones = []
    for idx, (slug, titulo, texto) in enumerate(BLOQUES, start=1):
        raw_wav = generar_wav_bloque(idx, slug, texto)
        norm_wav = WAV_DIR / f"_norm_{slug}.wav"
        dur_n = normalizar_bloque_dos_pasadas(raw_wav, norm_wav)
        print(f"    -> Normalizado -16 LUFS: {norm_wav.name} ({dur_n:.1f}s)", flush=True)
        norm_wavs.append(norm_wav)
        duraciones.append((slug, titulo, dur_n))

    breath_wav = WAV_DIR / "_respiracion_natural_450ms.wav"
    subprocess.run(
        [
            FFMPEG_BIN, "-y",
            "-f", "lavfi", "-i", "anoisesrc=color=pink:amplitude=0.00025:r=44100:d=0.45",
            "-af", "lowpass=f=400,afade=t=in:st=0:d=0.05,afade=t=out:st=0.40:d=0.05",
            "-ar", "44100", "-ac", "1", "-c:a", "pcm_s16le", str(breath_wav),
        ],
        check=True, capture_output=True,
    )

    concat_list = WAV_DIR / "concat_list.txt"
    entries = []
    for i, wf in enumerate(norm_wavs):
        entries.append(f"file '{wf}'")
        if i < len(norm_wavs) - 1:
            entries.append(f"file '{breath_wav}'")
    concat_list.write_text("\n".join(entries) + "\n", encoding="utf-8")

    master_wav = AUDIO_DIR / "master_carla_enmienda_y_plan.wav"
    subprocess.run(
        [FFMPEG_BIN, "-y", "-f", "concat", "-safe", "0", "-i", str(concat_list), "-c:a", "pcm_s16le", str(master_wav)],
        check=True, capture_output=True,
    )

    mp3_hd = AUDIO_DIR / "AUDIO_AMPLIO_CARLA_10209417_ENMIENDA_PRUEBAS_ERRORES_Y_PLAN_03DIC2026.mp3"
    m4a_hd = AUDIO_DIR / "AUDIO_AMPLIO_CARLA_10209417_ENMIENDA_PRUEBAS_ERRORES_Y_PLAN_03DIC2026.m4a"
    m4a_wa = AUDIO_DIR / "AUDIO_WHATSAPP_CARLA_10209417_ENMIENDA_Y_PLAN_03DIC2026.m4a"

    subprocess.run(
        [
            FFMPEG_BIN, "-y", "-i", str(master_wav),
            "-c:a", "libmp3lame", "-b:a", "192k", "-ar", "44100",
            "-metadata", "title=Explicacion Amplia Carla 10209417 - Enmienda 24h, Pruebas, Errores y Plan",
            "-metadata", "artist=Dra. Ava Saavedra Gonzales - Consorcio Legal",
            "-metadata", "date=2026-12-03",
            str(mp3_hd),
        ],
        check=True, capture_output=True,
    )
    subprocess.run(
        [
            FFMPEG_BIN, "-y", "-i", str(master_wav),
            "-c:a", "aac", "-b:a", "160k", "-ar", "44100", "-movflags", "+faststart",
            "-metadata", "title=Explicacion Amplia Carla 10209417 - Enmienda 24h y Plan",
            str(m4a_hd),
        ],
        check=True, capture_output=True,
    )
    subprocess.run(
        [
            FFMPEG_BIN, "-y", "-i", str(master_wav),
            "-c:a", "aac", "-b:a", "64k", "-ac", "1", "-ar", "32000", "-movflags", "+faststart",
            "-metadata", "title=Audio WhatsApp Carla 10209417 - Enmienda y Plan",
            str(m4a_wa),
        ],
        check=True, capture_output=True,
    )
    master_wav.unlink(missing_ok=True)

    final_dur = duracion_seg(mp3_hd)
    mins, secs = divmod(int(round(final_dur)), 60)

    # Guardar guión completo Markdown
    guion_md = AUDIO_DIR / "GUION_COMPLETO_AUDIO_AMPLIO_CARLA_10209417_03DIC2026.md"
    md_lines = [
        "# GUIÓN COMPLETO — AUDIO AMPLIO CARLA LOAYZA (`NUREJ 10209417` · ENMIENDA 24H, PRUEBAS, 19 ANORMALIDADES Y PLAN)",
        f"- **Fecha:** `03/12/2026` · **Duración total:** `{mins:02d}:{secs:02d}` · **Voz:** `{VOICE_NAME}` (`{TTS_MODEL}`)",
        "",
    ]
    for (_, titulo, texto), (_, _, d) in zip(BLOQUES, duraciones):
        bm, bs = divmod(int(round(d)), 60)
        md_lines.extend([f"## {titulo} (`{bm:02d}:{bs:02d}`)", "", texto.strip(), ""])
    guion_md.write_text("\n".join(md_lines), encoding="utf-8")

    # Copiar a Desktop y Carpeta Roja para acceso inmediato
    for dst_dir in (DESKTOP, CARPETA_ROJA):
        dst_dir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(mp3_hd, dst_dir / mp3_hd.name)
        shutil.copy2(m4a_wa, dst_dir / m4a_wa.name)

    resumen = {
        "duracion_segundos": round(final_dur, 1),
        "duracion_mmss": f"{mins:02d}:{secs:02d}",
        "voz": VOICE_NAME,
        "modelo": TTS_MODEL,
        "mp3_hd": str(mp3_hd),
        "mp3_hd_mb": round(mp3_hd.stat().st_size / (1024 * 1024), 2),
        "m4a_hd": str(m4a_hd),
        "m4a_whatsapp": str(m4a_wa),
        "m4a_whatsapp_mb": round(m4a_wa.stat().st_size / (1024 * 1024), 2),
        "desktop_mp3": str(DESKTOP / mp3_hd.name),
        "carpeta_roja_mp3": str(CARPETA_ROJA / mp3_hd.name),
        "guion_md": str(guion_md),
        "bloques": [{"slug": s, "titulo": t, "dur_seg": round(d, 1)} for s, t, d in duraciones],
    }
    (AUDIO_DIR / "METADATOS_AUDIO_CARLA_10209417_03DIC2026.json").write_text(
        json.dumps(resumen, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    print(json.dumps(resumen, ensure_ascii=False, indent=2), flush=True)


if __name__ == "__main__":
    main()
