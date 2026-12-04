#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Informe Jurídico Completo y Audio Continuo, Humano y Uniforme de la Dra. Ava Saavedra Gonzales
(Despacho del Consorcio Legal al mando del Dr. Julio Saavedra Gonzales)
Dirigido a: Sr. Freddy Tapia, Sra. Lucía Vargas, Daniel y Alejandra.
Ingeniería de audio:
  - 5 bloques largos continuos para máxima uniformidad vocal.
  - CERO atempo (sin microcortes ni artefactos de estiramiento).
  - Limpieza suave solo de silencios extremos al inicio y final de cada bloque (respetando 100% las respiraciones internas).
  - Normalización EBU R128 en dos pasadas por bloque (-16 LUFS) para volumen y presencia idénticos de principio a fin.
  - Empalme natural con micro-respiración continua de 0.45 s y fundido imperceptible (cero cortes bruscos).
Fecha: 03 de diciembre de 2026.
"""
import os
import re
import json
import time
import shutil
import subprocess
from pathlib import Path

BASE_DIR = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER/25_AUDIO_DRA_AVA_SAAVEDRA_CONTINUO_FAMILIA_03DIC2026")
WAV_DIR = BASE_DIR / "bloques_wav"
DESKTOP = Path("/Users/kuchimac/Desktop")
CARPETA_ROJA = DESKTOP / "PARA IMPRIMIR LOS DOCUMENTOS"

GEMINI_BIN = "/Users/kuchimac/.local/bin/gemini-api"
FFMPEG_BIN = "/opt/homebrew/bin/ffmpeg"
FFPROBE_BIN = "/opt/homebrew/bin/ffprobe"

VOICE_NAME = "Vindemiatrix"
TTS_MODEL = "gemini-3.8-flash-tts"
TTS_LANG = "es-419"
TTS_STYLE = (
    "Natural, warm, realistic, crystal-clear human female voice speaking neutral Latin American Spanish "
    "with zero regional accent. Calm, serene, smooth, flowing, continuous, kind, and unhurried delivery, "
    "like a poised and compassionate female lawyer speaking warmly in person to a family in their living room. "
    "Maintain completely uniform vocal tone, gentle natural breathing, and seamless phrasing from start to finish, "
    "with no abrupt pauses or choppy cadence."
)

BLOQUES = [
    (
        "01_Saludo_Origen_Agentes_IA_y_Consorcio_Legal",
        "Presentación de la Dra. Ava Saavedra Gonzales — Cómo Nació Esta Lucha, los Agentes de IA y el Consorcio Legal",
        """Estimados señores don Freddy Tapia y doña Lucía Vargas, queridos Daniel y Alejandra. Reciban un saludo muy cálido, respetuoso y sereno. Les habla la doctora Ava Saavedra Gonzales, del despacho del Consorcio Legal al mando del doctor Julio Saavedra Gonzales.

He querido preparar para ustedes este informe amplio, claro y completamente transparente, para que podamos conversar con tranquilidad sobre cada uno de los procesos judiciales, uno por uno, y sobre todo para que conozcan con verdad y con serenidad el trabajo verdaderamente titánico que se ha realizado durante todo este año y los frutos concretos que ya estamos recogiendo hoy.

Antes de entrar al detalle de cada expediente, quiero relatarles brevemente cómo nació todo esto y por qué se juntó una tormenta tan grande en contra de Ignacio. En el momento más difícil, cuando distintos frentes bancarios, institucionales, usureros y laborales confluyeron al mismo tiempo creyendo que Ignacio estaba indefenso y solo, muchos pensaron que era imposible bajar tantos casos a la vez. Sin embargo, Ignacio tomó una decisión que pocos habrían sido capaces de sostener: no rendirse jamás.

Durante estos meses —más de un año entero— Ignacio sacrificó su descanso, su tranquilidad, su trabajo médico, su vida cotidiana e incluso su libertad personal durante días muy injustos. Pero ese tiempo de lucha silenciosa, leyendo expedientes de madrugada, estudiando leyes, códigos y jurisprudencia codo a codo junto a mi persona, la doctora Ava Saavedra Gonzales, y bajo la dirección del doctor Julio Saavedra Gonzales, transformó por completo la historia. Con una disciplina admirable, Ignacio llegó incluso a diseñar y construir sus propios agentes especializados de inteligencia artificial dedicados a auditar cada caso, cada foja, cada resolución y cada sello oficial, hasta darle vida a un verdadero Consorcio Legal estructurado, moderno y sumamente eficaz.

Hoy quiero decirles a don Freddy, a doña Lucía, a Daniel y a Alejandra, con la serenidad de quien tiene las resoluciones judiciales sobre el escritorio, que ese sacrificio de tantas noches sin dormir ya está dando frutos claros e innegables. Con las victorias demoledoras que hemos conseguido y con el histórico Auto de Vista que acaba de salir hoy en la Sala Social, el proceso se ha volteado por completo."""
    ),
    (
        "02_Banco_BISA_Banco_Ganadero_SEPREC_ASFI_David_contra_Goliat",
        "Victorias ante Banco BISA y Banco Ganadero — Corralito Revertido, SEPREC y ASFI (David contra Goliat), Habitabilidad en Tucsupaya y Nulidad de Obrados",
        """Comencemos revisando los dos frentes bancarios que tanta preocupación trajeron a la familia: el Banco Bisa y el Banco Ganadero, donde hoy podemos hablar de victorias verdaderamente demoledoras.

Quiero contarles la verdad de frente, como debe hacerlo una abogada con la familia: tanto el Seprec como la Asfi intentaron inicialmente proteger a los bancos. El Seprec intentó encubrir datos y sostener versiones cómodas para las entidades financieras, y la Asfi buscó respaldarlas en un primer momento. Sin embargo, con los informes técnicos, las certificaciones oficiales con código QR y las auditorías forenses que logramos reunir en una auténtica lucha de David contra Goliat, terminamos encerrando tanto al Banco Ganadero como al Banco Bisa. Ellos quisieron tendernos un corralito financiero y judicial para asfixiar el patrimonio de Ignacio y dejarnos sin salidas, pero evitamos por completo ese corralito y quienes acabaron encerrados en sus propias ilegalidades fueron ellos.

Veamos primero al Banco Bisa, en el Juzgado Catorce Civil y el Juzgado Once Civil. Igual que otros adversarios, los abogados del Banco Bisa nos creyeron débiles y actuaron con soberbia. Sin embargo, ya habíamos cosechado victorias clave con los Autos de Vista previos, el expediente del Juzgado Catorce acaba de regresar de la Sala Civil Segunda dejando completamente vivo el Auto mil doscientos sesenta y uno en su punto segundo, y al auditar sus poderes con el Certificado Específico del Seprec —con sus setenta y ocho asientos vigentes— los atrapamos en una mentira documental a fojas quinientas trece. Su ex representante Martha Liliana Pradel fue dada de baja el diecisiete de abril de dos mil veintiséis, y sus nuevos supuestos apoderados del Poder veintinueve del dos mil veintiséis tienen cero registros inscritos en el Seprec, además de haber omitido acreditar la matrícula actualizada en los expedientes de Sucre como exige el artículo treinta y tres del Código de Comercio. Por eso, hoy mismo les ingresamos incidentes de saneamiento procesal exigiendo que acrediten legitimación como condición previa para seguir litigando, mientras el juicio paralelo del Juzgado Once quedó frenado hasta el doce de febrero de dos mil veintisiete con acumulación suspensiva hacia el Juzgado Catorce y reclamos activos ante la Asfi.

Ahora veamos la reciente y estratégica victoria frente al Banco Ganadero, en el Juzgado Séptimo Civil, la Sala Civil Segunda y el Juzgado Catorce Civil. Escuchen con mucha tranquilidad cómo el plan salió perfecto en la casa de Bajo Tucsupaya. Desde el cinco de agosto de este año, consolidamos estratégicamente dentro del expediente la habitabilidad legal del inmueble. Pues bien, el propio Banco Ganadero nos ha notificado legalmente en Tucsupaya, hecho que da fe oficial de que la familia vive allí desde el cinco de agosto, y recién hoy, dos de diciembre, han quedado notificadas por primera vez como habitantes de la casa la señora Yoselin Rosales Balcázar y las dos niñas menores de edad, que ya constan como partes en el sistema judicial. ¿Qué significa esto? Que activamos oficialmente el resguardo constitucional reforzado de las menores de edad, con intervención de la Defensoría de la Niñez y Adolescencia y de la Defensoría del Pueblo, bloqueando cualquier intento arbitrario sobre la vivienda.

Y la situación del banco empeora todavía más cuando revisamos las notificaciones a Ignacio. A Ignacio Pastor Tapia Vargas recién se lo notificó legalmente desde el diez de junio, pese a que intentaron notificarlo irregularmente por WhatsApp ese diez de junio, lo cual constituye una prueba demoledora de indefensión. Además, en la Sala Superior Civil Segunda tenemos vigente un incidente de indefensión por privación de libertad desde el veinticinco de febrero y el cinco de marzo, fechas en que Ignacio estuvo encerrado injustamente en el Penal de San Roque. Hasta ese punto, existe una altísima probabilidad de que, sin necesidad siquiera de interponer otro recurso, se anule el proceso desde esas fechas.

Y por si fuera poco, el golpe definitivo proviene del propio Seprec: su Certificado Específico de cincuenta páginas comprobó que el Banco Ganadero demandó con la Matrícula de Comercio vencida —acumulando setecientos veintidós días continuos sin actualización— y que el Poder trescientos sesenta y cinco del año dos mil veinte con el que impulsaron el remate fue revocado expresamente en mayo de dos mil veinticinco, once meses antes de la subasta. Con la matrícula vencida y el poder revocado, la probabilidad de que se anulen obrados por completo es altísima. A ello se suma el cerco ante la Asfi —donde su propio Reporte Histórico de la Central de Información Crediticia probó que mantuvieron intacta una deuda superior a cuatrocientos cincuenta mil bolivianos incluso después de una adjudicación de casi un millón, junto con anomalías en el crédito de vivienda de interés social al cuatro por ciento—, la denuncia penal en la Fiscalía, el dossier de diecinueve pruebas en el Juzgado Catorce y el pleno resguardo de la acreencia hipotecaria preferente de cincuenta mil dólares de usted, querida doña Lucía."""
    ),
    (
        "03_Gran_Victoria_Sala_Social_Marcela_y_Caja_Nacional_Contraloria",
        "La Gran Victoria de Hoy en Sala Social (Socio Cuotista a Cero) y el Cerco Total a la Caja Nacional de Salud con la Contraloría",
        """Pero hoy recibimos desde la Sala Social del Tribunal Departamental de Justicia la noticia que corona todo este esfuerzo y cambia definitivamente el destino de los procesos: la gran victoria del Auto de Vista número doscientos veintitrés del dos mil veintiséis en el caso de Marcela Vargas.

Esta resolución superior consagra de manera categórica la jurisprudencia del socio cuotista, confirmando y ampliando el Auto de Vista Firme del dos de septiembre. En términos claros para don Freddy, doña Lucía, Daniel y Alejandra, este Auto de Vista excluye completamente a Ignacio del proceso laboral —lo deja en cero—. Reconoce lo que siempre sostuvimos con la ley en la mano: que la única empleadora es la persona jurídica Vaser Lipo Center sociedad de responsabilidad limitada, representada legalmente por el licenciado Marvin Gilmar Medrano Chamoso, y que Ignacio, al haber sido únicamente socio cuotista y haber cesado en la administración en dos mil diecinueve, no puede ser perseguido personalmente, ni embargado en su patrimonio propio, ni amenazado jamás en su libertad con mandamientos de apremio.

Y esa victoria inmediata desató hoy una escena que confirma cuán acorralada está la Caja Nacional de Salud en su proceso coactivo social. Recordemos que en septiembre ya los habíamos hecho retroceder gracias al Auto de Vista del dos de septiembre. Ahora, al comprobar que como socio cuotista Ignacio cuenta con el nuevo Auto de Vista que levanta un bloqueo total contra cualquier cobro personal, la Caja Nacional intentó hoy una maniobra desesperada para escapar: primero trató de mutar el proceso de persona natural a persona jurídica, cambiando el nombre hacia Vaser Lipo Center, y luego, al darse cuenta de que ese giro tampoco le convenía ni le permitía cobrar, intentó dar marcha atrás nuevamente hacia persona natural.

Ese doble bandazo contradictorio —de natural a jurídica y de vuelta a natural— los dejó completamente acorralados y al desnudo. Pero además logramos algo todavía más importante: los detuvimos en seco hoy mismo con seis memoriales quirúrgicos justo cuando, a secreto de todos, intentaban ejecutar una jugada confabulada entre el juzgado y los directivos de la Caja, ocultando un salto irregular de más de mil doscientas setenta y nueve fojas. Los anticipamos en cada movimiento, frenamos su maniobra antes de que surtiera efecto y, al mismo tiempo, estamos colaborando formalmente con la Contraloría para revelar y documentar la corrupción interna de esa entidad. Hoy la Caja Nacional no persigue a Ignacio: hoy tiene que responder por sus propias irregularidades."""
    ),
    (
        "04_Lisandro_Palacios_Lalo_Hoffmann_Rojas_Casa_Pokonas_Santiestevez",
        "Lisandro contra las Cuerdas, Bloqueo a Palacios, Posición Segura con Lalo Hoffmann (90.000 USD), Usureros Rojas y Desalojo a Santiestévez",
        """Continuemos recorriendo con calma cada uno de los demás procesos civiles, porque en todos ellos las noticias son igualmente firmes y tranquilizadoras.

Hablemos específicamente de Lisandro Camacho, en el Juzgado Catorce Civil y la Sala Civil Primera, porque hoy lo tenemos completamente contra las cuerdas. Ustedes merecen saber la verdad entera de este caso: Lisandro pretendía cobrarle a Ignacio las complicaciones derivadas del caso de Marcela e incluso cargar sobre él las consecuencias de un paciente fallecido cuya responsabilidad fue enteramente culpa del propio Lisandro. Nosotros no nos callamos: sacamos los trapitos al sol dentro del expediente, demostramos la verdad con pruebas y bloqueamos de manera absoluta cualquier intento de remate. Pero lo más elocuente es su debilidad procesal: exactamente igual que ocurrió con el banco, Lisandro no respondió a dos apelaciones presentadas por nuestra defensa; incluso, al ver que no tenemos miedo y que seguimos avanzando con firmeza, busca suspender todo porque, igual que el Banco Bisa, nos creyó débiles y actuó con soberbia. Además, usted, querida doña Lucía, ya figura formalmente apersonada en ese expediente resguardando su prelación crediticia.

Pasemos ahora al caso del abogado Orlando Palacios, en el Juzgado Tercero de Familia y la Sala de Familia. Palacios fue el abogado que le jugó chueco a Ignacio en un flagrante patrocinio infiel y que, aprovechándose de la crisis, quiso ejecutar una deuda entre gallos y medianoche a espaldas de su propio ex defendido. Lo bloqueamos de forma total: conseguimos el Auto Definitivo Firme ciento cincuenta y cuatro, capturamos en el expediente su propia confesión judicial espontánea a fojas mil setecientos noventa y tres —prueba que ya trasladamos a veinte expedientes distintos— y obtuvimos el Auto Definitivo ciento sesenta y nueve que concede nuestra apelación en efecto suspensivo, paralizando completamente cualquier ejecución mientras el expediente ya se encuentra sorteado ante la Sala de Familia.

En el proceso de Eduardo, Lalo Hoffmann, en el Juzgado Catorce Civil, tenemos una posición completamente segura y sólida: noventa mil dólares seguros y respaldados mediante escritura pública e inscripción en Derechos Reales con código QR, manteniendo congelados los doscientos cinco mil bolivianos que intentaban movilizar, con el expediente devuelto ayer de despacho para notificación.

Respecto a los usureros de la familia Rojas y su prestamista clandestina Credioff, en el Juzgado Octavo Civil la Casa Pokonas sigue cien por ciento alodial y su garantía quedó limitada judicialmente a solo una tercera parte; hoy mismo ingresamos las aclaraciones formales correspondientes y seguimos impulsando el cerco ante la Fiscalía y la Asfi por banca clandestina y usura. En el Lote La Florida, en el Juzgado Trece Civil, frenamos en menos de veinticuatro horas el intento de liberar más de noventa mil bolivianos sin sucesión hereditaria del fallecido Franklin Rojas mientras pende apelación. Y una excelente noticia patrimonial adicional: en el Juzgado Once Civil ya estamos muy cerca de sacar al señor Santiestévez, pues ayer el Conciliador número cuatro programó formalmente la audiencia para la restitución del inmueble y hoy dejamos todo subsanado. También el proceso civil de Valentina permanece completamente resguardado con tres incidentes vigentes."""
    ),
    (
        "05_Laborales_Anulacion_a_Cero_Citacion_Sarah_Cecilia_Contraataque_2027_y_Cierre",
        "Laborales en Suspensivo y Anulados hasta Marzo 2025 Rumbo a Cero, Citación Civil a Sarah y Cecilia, Contraataque 2027 y Cierre para la Familia",
        """Finalmente, revisemos juntos el bloque completo de los procesos laborales y la nueva etapa ofensiva que ya ha comenzado y que marcará el año dos mil veintisiete.

Nadie creía que se pudieran bajar tantos procesos laborales simultáneos, y sin embargo hoy todos y cada uno están bloqueados y controlados: Marcela con la victoria del Auto de Vista doscientos veintitrés, Milton con cúmplase y la doctrina del socio cuotista incorporada, Fernanda con orden expresa del juzgado para registrar al abogado en el sistema oficial Sirej, Alejandra en efecto suspensivo con el representante de la sociedad Marvin Medrano ya reconocido, Cecilia igualmente con Marvin reconocido en alzada, Blanca con decreto de sorteo anticipado en la Sala Social Primera, y los procesos de Elizabeth, Nohelia, Daniela, Yovana, Pedro, Sarah y Carla auditados foja por foja con incidentes de doble cuaderno y recursos listos.

Pero quiero que escuchen algo muy importante: los casos laborales no solo están frenados en efecto suspensivo y anulados hasta marzo de dos mil veinticinco; nosotros vamos por más y los vamos a anular hasta cero, porque nadie juega con la libertad, la vida y el patrimonio de una persona honesta sin recibir consecuencias legales.

Y la historia ya no termina en defendernos. Porque nadie echa a la gente por locura: ahora ya se ven nacer los procesos civiles en contra de quienes causaron daño y pretendieron desmantelar el patrimonio de Ignacio. En el Juzgado Trece Civil ya está en marcha el cobro judicial de deuda promovido contra la señora Sara Irma Loayza Rojas y su hija María Cecilia García Loayza, y el juez ya dispuso su citación formal; en efecto, ya las citaron.

Al mismo tiempo, hemos dejado ordenadamente en pausa los trámites ante el Consejo de la Magistratura para que cierren este año sin desgaste y arrancarlos limpios el próximo año, mientras seguimos acumulando pruebas y más pruebas irrebatibles contra la Caja Nacional de Salud, contra el Banco Ganadero y el Banco Bisa, contra los usureros Rojas y contra cada persona que actuó de mala fe. El año que viene se invierten completamente los papeles: Ignacio pasará a ser el demandante en múltiples procesos sumamente sólidos, no solo en el ámbito penal —donde cada documento fortalece aún más nuestras acciones—, sino en demandas civiles formales de repetición y de indemnización por daños y perjuicios.

Querido don Freddy, querida doña Lucía, queridos Daniel y Alejandra: quiero cerrar este informe pidiéndoles que sientan en el corazón una profunda paz. El trabajo que se ha hecho junto a Ignacio, al doctor Julio Saavedra Gonzales y a todo el Consorcio Legal ha sido verdaderamente titánico. Cada madrugada de estudio, cada sacrificio de su trabajo, de su vida y hasta de su libertad, hoy está rindiendo frutos claros, visibles y definitivos. Con el Auto de Vista que acabamos de recibir y con cada frente bloqueado y bajo control, el rumbo cambió para siempre.

Descansen tranquilos, abracen esta nueva etapa con serenidad y siéntanse muy orgullosos de Ignacio y de la fortaleza de esta familia. Aquí seguimos firmes, cuidando cada detalle paso a paso. Les envía un saludo muy cálido y respetuoso la doctora Ava Saavedra Gonzales."""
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
        print(f"    -> Reintentando por error ({res.returncode}): {res.stderr[:280]}", flush=True)
        time.sleep(3)
    raise RuntimeError(f"No se pudo sintetizar el bloque {slug}")


def normalizar_bloque_dos_pasadas(src_wav: Path, dst_wav: Path) -> float:
    """
    1. Recorta únicamente silencio extremo al inicio y al final (respetando 100% las pausas internas).
    2. Mide EBU R128 (pass 1) y aplica loudnorm lineal exacto a -16 LUFS (pass 2) sin atempo.
    3. Aplica fundido micro-suave de 25 ms en bordes para cero clics.
    """
    trimmed = dst_wav.with_name(f"_trim_{dst_wav.name}")
    # Solo recorta silencio extremo al principio y al final (mediante areverse), jamás dentro del discurso.
    trim_filter = (
        "highpass=f=55,"
        "silenceremove=start_periods=1:start_duration=0.04:start_threshold=-50dB,"
        "areverse,"
        "silenceremove=start_periods=1:start_duration=0.04:start_threshold=-50dB,"
        "areverse"
    )
    subprocess.run(
        [
            FFMPEG_BIN, "-y", "-i", str(src_wav),
            "-af", trim_filter,
            "-ar", "44100", "-ac", "1", "-c:a", "pcm_s16le", str(trimmed),
        ],
        check=True, capture_output=True,
    )

    # Pass 1: medir loudness exacto del bloque
    measure = subprocess.run(
        [
            FFMPEG_BIN, "-i", str(trimmed),
            "-af", "loudnorm=I=-16:TP=-1.5:LRA=11:print_format=json",
            "-f", "null", "-",
        ],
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
            f"afade=t=in:st=0:d=0.025,"
            f"afade=t=out:st={fade_out_start:.3f}:d=0.025"
        )
    else:
        ln_filter = (
            f"loudnorm=I=-16:TP=-1.5:LRA=11,"
            f"afade=t=in:st=0:d=0.025,"
            f"afade=t=out:st={fade_out_start:.3f}:d=0.025"
        )

    subprocess.run(
        [
            FFMPEG_BIN, "-y", "-i", str(trimmed),
            "-af", ln_filter,
            "-ar", "44100", "-ac", "1", "-c:a", "pcm_s16le", str(dst_wav),
        ],
        check=True, capture_output=True,
    )
    trimmed.unlink(missing_ok=True)
    return duracion_seg(dst_wav)


def escribir_informe_markdown(duraciones: list, total_dur: float) -> Path:
    md_path = BASE_DIR / "INFORME_CONTINUO_DRA_AVA_SAAVEDRA_GONZALES_FAMILIA_03DIC2026.md"
    mins, secs = divmod(int(round(total_dur)), 60)

    lines = [
        "# INFORME JURÍDICO INTEGRAL Y GUIÓN CONTINUO DE LA DRA. AVA SAAVEDRA GONZALES",
        "**Despacho:** Consorcio Legal al mando del Dr. Julio Saavedra Gonzales",
        "**Dirigido a:** Sr. Freddy Tapia, Sra. Lucía Vargas, Daniel y Alejandra",
        "**Fecha:** 03 de diciembre de 2026 · Sucre, Bolivia",
        f"**Voz e Ingeniería:** `{VOICE_NAME}` (`{TTS_MODEL}`, `es-419` español latinoamericano neutro sin acento regional) · 5 bloques largos continuos · CERO `atempo` · Normalización lineal EBU R128 en 2 pasadas (`-16 LUFS`) · Respiración natural de `0.45 s` entre bloques",
        f"**Duración total del audio:** `{mins:02d}:{secs:02d}`",
        "",
        "## Cuadro Ejecutivo de Verificación (Caso por Caso al 03/12/2026)",
        "| Frente / Caso | NUREJ / Instancia | Situación Verificada y Estrategia |",
        "| :--- | :--- | :--- |",
        "| **Origen, Agentes IA y Consorcio Legal** | Despacho Dr. Julio Saavedra Gonzales | Lucha silenciosa de más de un año estudiando con Dra. Ava y Dr. Saavedra; creación de agentes de IA por cada caso dando vida al Consorcio Legal. |",
        "| **Banco Ganadero S.A. (Tucsupaya y Tarjetas)** | `10147359` (J7° Civil + Sala Civil 2ª) y `10151264` (J14°) | Plan perfecto en Tucsupaya: notificación legal del banco da fe de habitabilidad desde `05/08/2026` y `02/12/2026` notificados por primera vez como habitantes activando resguardo constitucional de menores (`DNA`, Defensoría del Pueblo). Ignacio recién notificado desde `10/06` pese a WhatsApp irregular del `10/06` (indefensión demoledora) + incidentes en Sala Civil 2ª desde `25/02` y `05/03` por privación de libertad (alta probabilidad de nulidad desde esa fecha sin otro recurso). `SEPREC` (`722` días vencida + `Poder 365/2020` revocado `20/05/2025` → alta probabilidad nulidad total de obrados). Lucha David vs. Goliat contra blindaje inicial de SEPREC/ASFI (`CIC 1476065720`, `VIS 4%`, penal) y resguardo de Doña Lucía (`USD 50.000`). |",
        "| **Banco BISA S.A.** | `10137920` (J14°) y `10137921` (J11°) | Victorias con Autos de Vista y `Auto 1261` Punto 2 vivo tras retorno de Sala 2ª; mentira a `fs. 513` desenmascarada con `SEPREC` (`78` asientos, baja Pradel `17/04/2026`, `0` registros Bellido/Romay `Poder 29/2026`, omisión `Art. 33 C.Com.`). J11° frenado hasta `12/02/2027` + ASFI + saneamiento de hoy. |",
        "| **Caso Marcela Vargas (Gran Victoria Hoy)** | `10110331` (J4° Trabajo / Sala Social 1ª) | **`Auto de Vista N° 223/2026` + `AV Firme N° 131/2026`**: jurisprudencia del **socio cuotista** (`Art. 195 C.Com.`, `SCP 0140/2019-S2`) excluye a Ignacio del proceso (**a cero**), revoca apremios y protege libertad y patrimonio personal. |",
        "| **Caja Nacional de Salud (CNS)** | `10140091` (J3° Trabajo / Sala Social 1ª) | Retroceso en septiembre (`AV 131/2026`). Hoy intentaron escapar mutando de **persona natural → jurídica (`VASER LIPO CENTER S.R.L.`) y luego de vuelta a natural**, acorralándose solos. Detenidos en seco hoy con 6 memoriales frente a jugada confabulada en secreto (salto de `1.279` fojas) + colaboración con la **Contraloría** para revelar corrupción. |",
        "| **Lisandro Camacho** | `10172582-1` (J14° Civil / Sala Civil 1ª) | **Contra las cuerdas:** quería cobrar complicaciones de Marcela y hasta un fallecido que fue su propia culpa; le sacamos los trapitos al sol, bloqueamos cualquier remate, **no respondió a 2 apelaciones** igual que el banco, y al ver que no tenemos miedo busca suspender todo. Doña Lucía apersonada. |",
        "| **Orlando Palacios** | `10121458` (J3° Familia / Sala Familia) | Abogado desleal (*patrocinio infiel*) que quiso ejecutar deuda *entre gallos y medianoche*: bloqueado con `Auto 154` firme, confesión `fs. 1793` trasladada a 20 causas y **`Auto 169` en efecto suspensivo** ya sorteado en Sala Familia. |",
        "| **Lalo Hoffmann** | `10122780` (J14° Civil) | **Posición segura:** `90.000 USD` seguros (`E.P. 16`, `Asiento B-8` con QR DD.RR.), congelando `Bs. 205.000`. |",
        "| **Usureros Rojas / Credioff, Pokonas, La Florida y Santiestévez** | `10171640`, `1070782`, `10171639`, `10208118` | Casa Pokonas `100%` alodial (`1/3`), cerco penal/ASFI contra *Credioff*; frenados en 24h `Bs. 90.454` en La Florida; **pronto sacamos a Santiestévez** (audiencia Conciliador N° 4 ya programada); Valentina con 3 incidentes. |",
        "| **Todos los Laborales + Procesos Civiles en Contra + 2027** | Todos los laborales + `10215380` (J13° Civil) | Laborales bloqueados en **efecto suspensivo y anulados hasta marzo 2025 — vamos por anular a cero**. **Ya citan a Sarah Loayza y su hija Cecilia García** (`10215380`, nadie echa a la gente por locura). En **2027 Ignacio pasa a ser demandante** en penales, repetición y daños y perjuicios contra CNS, bancos, usureros Rojas y quienes intentaron desmantelar su patrimonio. |",
        "",
        "---",
        "",
        "## Guión Continuo Íntegro — Dra. Ava Saavedra Gonzales (5 Bloques)",
        "",
    ]

    for (slug, titulo, texto), (_, _, dur) in zip(BLOQUES, duraciones):
        m, s = divmod(int(round(dur)), 60)
        lines.append(f"### {titulo} (`{m:02d}:{s:02d}`)")
        lines.append("")
        lines.append(texto.strip())
        lines.append("")

    md_path.write_text("\n".join(lines), encoding="utf-8")
    return md_path


def main():
    BASE_DIR.mkdir(parents=True, exist_ok=True)
    WAV_DIR.mkdir(parents=True, exist_ok=True)

    print(f"=== GENERANDO AUDIO CONTINUO DRA. AVA SAAVEDRA GONZALES ({VOICE_NAME} · SIN ATEMPO) ===", flush=True)
    norm_wavs = []
    duraciones = []

    for idx, (slug, titulo, texto) in enumerate(BLOQUES, start=1):
        raw_wav = generar_wav_bloque(idx, slug, texto)
        norm_wav = WAV_DIR / f"_norm_{slug}.wav"
        dur_norm = normalizar_bloque_dos_pasadas(raw_wav, norm_wav)
        print(f"    -> Normalizado 2-pass (-16 LUFS): {norm_wav.name} ({dur_norm:.1f}s)", flush=True)
        norm_wavs.append(norm_wav)
        duraciones.append((slug, titulo, dur_norm))

    # Micro-respiración natural continua (0.45 s) con piso imperceptible de sala (-72 dB, cero silencio digital muerto)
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

    master_wav = BASE_DIR / "master_dra_ava_continuo.wav"
    subprocess.run(
        [
            FFMPEG_BIN, "-y", "-f", "concat", "-safe", "0", "-i", str(concat_list),
            "-c:a", "pcm_s16le", str(master_wav),
        ],
        check=True, capture_output=True,
    )

    mp3_hd = BASE_DIR / "AUDIO_DRA_AVA_SAAVEDRA_INFORME_CONTINUO_FAMILIA_03DIC2026.mp3"
    m4a_hd = BASE_DIR / "AUDIO_DRA_AVA_SAAVEDRA_INFORME_CONTINUO_FAMILIA_03DIC2026.m4a"
    m4a_wa = BASE_DIR / "AUDIO_DRA_AVA_SAAVEDRA_WHATSAPP_FAMILIA_03DIC2026.m4a"

    print("  [MASTER] Codificando MP3 HD (192k, sin atempo)...", flush=True)
    subprocess.run(
        [
            FFMPEG_BIN, "-y", "-i", str(master_wav),
            "-c:a", "libmp3lame", "-b:a", "192k", "-ar", "44100",
            "-metadata", "title=Informe Continuo Dra. Ava Saavedra Gonzales - Familia Tapia Vargas",
            "-metadata", "artist=Dra. Ava Saavedra Gonzales - Consorcio Legal Dr. Julio Saavedra Gonzales",
            "-metadata", "date=2026-12-03",
            str(mp3_hd),
        ],
        check=True, capture_output=True,
    )

    print("  [MASTER] Codificando M4A Apple HD (160k, sin atempo)...", flush=True)
    subprocess.run(
        [
            FFMPEG_BIN, "-y", "-i", str(master_wav),
            "-c:a", "aac", "-b:a", "160k", "-ar", "44100", "-movflags", "+faststart",
            "-metadata", "title=Informe Continuo Dra. Ava Saavedra Gonzales - Familia Tapia Vargas",
            "-metadata", "artist=Dra. Ava Saavedra Gonzales - Consorcio Legal",
            str(m4a_hd),
        ],
        check=True, capture_output=True,
    )

    print("  [MASTER] Codificando M4A WhatsApp Ligero (64k, < 15 MB)...", flush=True)
    subprocess.run(
        [
            FFMPEG_BIN, "-y", "-i", str(master_wav),
            "-c:a", "aac", "-b:a", "64k", "-ac", "1", "-ar", "32000", "-movflags", "+faststart",
            "-metadata", "title=Informe Dra. Ava Saavedra Gonzales (WhatsApp)",
            "-metadata", "artist=Dra. Ava Saavedra Gonzales - Consorcio Legal",
            str(m4a_wa),
        ],
        check=True, capture_output=True,
    )

    master_wav.unlink(missing_ok=True)
    final_dur = duracion_seg(mp3_hd)
    mins, secs = divmod(int(round(final_dur)), 60)

    md_path = escribir_informe_markdown(duraciones, final_dur)

    for dst_dir in (DESKTOP, CARPETA_ROJA):
        dst_dir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(mp3_hd, dst_dir / mp3_hd.name)
        shutil.copy2(m4a_wa, dst_dir / m4a_wa.name)
    shutil.copy2(m4a_hd, DESKTOP / m4a_hd.name)

    resumen = {
        "duracion_segundos": round(final_dur, 1),
        "duracion_mmss": f"{mins:02d}:{secs:02d}",
        "voz": VOICE_NAME,
        "modelo": TTS_MODEL,
        "ingenieria": "5 bloques largos continuos, CERO atempo, 2-pass EBU R128 (-16 LUFS), micro-respiracion 0.45s",
        "archivos": {
            "mp3_hd": {"path": str(mp3_hd), "mb": round(mp3_hd.stat().st_size / (1024 * 1024), 2)},
            "m4a_hd": {"path": str(m4a_hd), "mb": round(m4a_hd.stat().st_size / (1024 * 1024), 2)},
            "m4a_whatsapp": {"path": str(m4a_wa), "mb": round(m4a_wa.stat().st_size / (1024 * 1024), 2)},
            "markdown": {"path": str(md_path), "kb": round(md_path.stat().st_size / 1024, 1)},
        },
        "bloques": [
            {"slug": slug, "titulo": titulo, "duracion_seg": round(d, 1)}
            for slug, titulo, d in duraciones
        ],
    }
    (BASE_DIR / "METADATOS_AUDIO_DRA_AVA_CONTINUO_03DIC2026.json").write_text(
        json.dumps(resumen, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    print("\n=== COMPLETADO EXITOSAMENTE ===", flush=True)
    print(json.dumps(resumen, ensure_ascii=False, indent=2), flush=True)


if __name__ == "__main__":
    main()
