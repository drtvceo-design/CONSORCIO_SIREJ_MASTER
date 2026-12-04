#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
generar_informe_y_audio_papas_03dic2026.py

Genera:
  1. Informe completo proceso por proceso + Guión narrado cálido, pausado y amable
     dirigido a los papás del Dr. Ignacio Pastor Tapia Vargas (para que estén tranquilos).
  2. Audio amplio y detallado (~10-12 minutos) sintetizado por capítulos con gemini-3.8-flash-tts
     (voz neuronal cálida, pausada y tranquilizadora en español latinoamericano) y unido con
     pausas naturales de respiración y normalización de volumen vía ffmpeg en formato MP3 y M4A.
  3. JSON listo para persistencia íntegra obligatoria en cerebro_sirej.db.
"""

from __future__ import annotations

import json
import shutil
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path

BASE = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER")
OUT_DIR = BASE / "23_INFORME_Y_AUDIO_PARA_MIS_PAPAS_03DIC2026"
DESK_DIR = Path.home() / "Desktop"
ROJA_DIR = Path.home() / "Desktop/PARA IMPRIMIR LOS DOCUMENTOS"
GEMINI_API = "/Users/kuchimac/.local/bin/gemini-api"
FFMPEG = shutil.which("ffmpeg") or "/opt/homebrew/bin/ffmpeg"

VOICE_STYLE = (
    "Warm, calm, gentle, unhurried, deeply reassuring Latin American Spanish voice. "
    "Speak slowly, clearly, kindly, and affectionately, as a loving son giving a peaceful, "
    "reassuring update to his elderly parents so they feel completely safe, proud, and calm. "
    "Use natural soft pauses after periods and commas, warm gentle cadence, never rushed, never tense."
)

CAPITULOS = [
    (
        "01_Saludo_y_Mensaje_de_Paz",
        "1. Saludo inicial y mensaje central de tranquilidad",
        """Querida mamá, querido papá. Hoy, tres de diciembre de dos mil veintiséis, quiero tomarme unos minutos con mucha calma, con cariño y sin ningún apuro, para conversar con ustedes y contarles, uno por uno y con total claridad, cómo están todos nuestros procesos judiciales.

Sobre todo, quiero comenzar por lo más importante: quiero que respiren hondo, que se sientan tranquilos y que duerman en paz. Durante muchos meses ustedes vieron el esfuerzo enorme, las presiones, los papeles y las preocupaciones. Pero hoy puedo decirles con total certeza y con pruebas oficiales en la mano que dimos vuelta por completo al tablero.

Lo que antes parecía un cerco muy difícil, hoy se ha convertido en una defensa sólida, ordenada y respaldada por resoluciones firmes de tribunales superiores y por certificaciones oficiales del propio Estado boliviano: del SEPREC y de la ASFI. Esta misma madrugada terminamos de ingresar y ordenar cuarenta y siete comprobantes judiciales que dejan cada frente protegido. Así que pónganse cómodos, escuchen con calma, que les voy a explicar paso a paso todas las buenas noticias.""",
    ),
    (
        "02_Victoria_Banco_Ganadero_Corralito_SEPREC_ASFI",
        "2. Banco Ganadero: cómo evitamos el corralito y acabaron encerrados ellos",
        """Empecemos por uno de los frentes que más nos preocupaba: el Banco Ganadero, en el Juzgado Séptimo Civil y en la Sala Civil Segunda, expediente diez millones ciento cuarenta y siete mil trescientos cincuenta y nueve, y también su proceso conexo de tarjetas en el Juzgado Catorce.

Quiero contarles claramente qué es lo que ellos intentaron hacernos. Nos tendieron un verdadero corralito procesal. Su estrategia era apurar la ejecución sobre el inmueble de Bajo Tucsupaya, valuado en más de trescientos veinte mil dólares, mientras en el juzgado quedaban sin resolverse seis memoriales nuestros y, en la Sala Civil Segunda, lograban que pasara en apenas veinticinco segundos un memorial suyo pidiendo la caducidad de nuestros recursos. Pensaban que así nos iban a encerrar sin salida.

Pero ocurrió exactamente lo contrario: evitamos el corralito y terminaron encerrados ellos mismos. ¿Cómo lo logramos? Acudiendo a la verdad oficial del Estado. Obtuvimos las certificaciones oficiales del SEPREC, el Registro de Comercio de Bolivia, incluyendo un certificado histórico de cincuenta hojas con código QR verificable al instante. Y lo que encontramos ahí fue demoledor.

Primero, cuando el Banco Ganadero nos demandó en julio de dos mil veintitrés, su Matrícula de Comercio estaba vencida hacía cuarenta y dos días, y el banco permaneció setecientos veintidós días continuos sin actualizarla. Segundo, sus apoderados actuaban firmando de manera individual cuando su propio poder les exigía firma conjunta obligatoria. Y tercero —el golpe definitivo, que consta en la página cuarenta del certificado estatal—: el veinte de mayo de dos mil veinticinco, el propio Banco Ganadero revocó expresamente el Poder número trescientos sesenta y cinco quebrado dos mil veinte de los abogados que nos seguían ejecutando. Es decir, mamá y papá, hicieron el remate de abril de dos mil veintiséis once meses después de haberse quedado sin poder, y presentaron sus escritos en la Sala dieciocho meses después de estar revocados.

Al mismo tiempo, los encerramos también ante la ASFI, la autoridad que regula a los bancos. Con el reporte histórico oficial de la Central de Información Crediticia probamos que el banco siguió reportando la misma deuda de más de cuatrocientos cincuenta mil bolivianos incluso después de haberse adjudicado la propiedad por casi un millón de bolivianos, además de irregularidades en la tasa de vivienda de interés social al cuatro por ciento, y abrimos una investigación penal ante la Fiscalía que activa la suspensión por prejudicialidad penal.

Y lo más importante para nuestro corazón: blindamos especialmente el derecho preferente de mamá, la señora Lucía Vargas Sandoval, por su acreencia registrada de cincuenta mil dólares con toda la protección que la Constitución da a las personas adultas mayores, y también protegimos a las niñas que viven allí ante la Defensoría de la Niñez y la Defensoría del Pueblo. Hoy mismo ingresamos incidentes previos de saneamiento tanto en el Juzgado Séptimo como en la Sala Civil Segunda, exigiendo que el proceso no avance ni un centímetro hasta que el banco acredite poderes válidos y limpios. El corralito que nos prepararon terminó atrapándolos a ellos.""",
    ),
    (
        "03_Victoria_Banco_BISA_SEPREC_ASFI",
        "3. Banco BISA: la acefalía registral en Sucre y el cierre del cerco",
        """Pasemos ahora al segundo gran frente bancario: el Banco BISA, que lleva dos procesos, uno en el Juzgado Catorce Civil, expediente diez millones ciento treinta y siete mil novecientos veinte, y otro en el Juzgado Once Civil, expediente diez millones ciento treinta y siete mil novecientos veintiuno.

Aquí también logramos una victoria demoledora que los dejó completamente contra las cuerdas. Esta misma semana el expediente principal volvió al Juzgado Catorce desde la Sala Civil Segunda manteniendo plenamente vivo y vigente el Punto Segundo del Auto número mil doscientos sesenta y uno, donde la propia jueza ya dio curso a nuestra objeción contra el poder de los abogados del banco.

¿Y qué fue lo que descubrimos con el Certificado Específico oficial del SEPREC sobre el Banco BISA, emitido el seis de noviembre de dos mil veintiséis con código QR del Estado? Con absoluta precisión comprobamos tres cosas que paralizan al banco en Sucre. Primero, aunque el banco actualizó su matrícula en La Paz en abril de dos mil veintiséis, nunca acreditó esa matrícula actualizada en los juzgados de Sucre, incumpliendo el Código de Comercio. Segundo, en esa misma actualización del diecisiete de abril de dos mil veintiséis, el banco dio de baja a su representante anterior, la señora Martha Liliana Pradel Caballero, quien increíblemente seguía apareciendo en el sistema judicial como si todavía los representara. Y tercero —el golpe central—: revisando uno por uno los setenta y ocho asientos oficiales de los setenta y tres representantes legales del Banco BISA en todo el país, ninguno de los nuevos apoderados que intentan litigar en Sucre con el Poder veintinueve quebrado dos mil veintiséis figura inscrito en el SEPREC.

La ley boliviana y la jurisprudencia del Tribunal Constitucional y del Tribunal Supremo son clarísimas: un poder de un banco que no está inscrito en el Registro de Comercio no produce ningún efecto legal frente a terceros ni ante los jueces. A esto sumamos nuestros reclamos formales ante la ASFI por contrato incompleto y seguros. Y hoy mismo, tanto en el Juzgado Catorce como en el Juzgado Once —donde además ya tenemos audiencia fijada recién para febrero de dos mil veintisiete y acumulación suspensiva—, presentamos los incidentes de saneamiento obligando a que tanto el Banco BISA como el Banco Ganadero acrediten su personería legal ante el SEPREC como condición indispensable para seguir actuando. En los dos bancos, mamá y papá, la legalidad está de nuestro lado.""",
    ),
    (
        "04_Victoria_Auto_de_Vista_223_Caso_Marcela_Socio_Cuotista",
        "4. Victoria histórica laboral: Auto de Vista 223/2026 y jurisprudencia del Socio Cuotista",
        """Ahora quiero compartir con ustedes una de las noticias más hermosas y tranquilizadoras de todo este año, porque protege directamente mi libertad personal y la paz de nuestra familia. Me refiero a la victoria histórica que conseguimos en el caso laboral de Marcela Vargas, expediente diez millones ciento diez mil trescientos treinta y uno, y su efecto inmediato sobre todos los procesos laborales.

Ustedes recordarán cuánto nos angustiaba ver que intentaban cobrarme personalmente, incluso amenazando con órdenes de apremio, deudas laborales que correspondían a una sociedad de responsabilidad limitada, la empresa Vaser Lipo Center S.R.L., de la cual yo dejé de ser representante legal hace más de siete años, en abril de dos mil diecinueve.

Pues bien, el tribunal superior —la Sala Social y Administrativa de Chuquisaca— acaba de dictar el Auto de Vista número doscientos veintitrés quebrado dos mil veintiséis, que se suma al Auto de Vista firme número ciento treinta y uno quebrado dos mil veintiséis. Esta resolución superior es un verdadero triunfo de la justicia: revocó los autos de ejecución y de apremio, certificó con los registros del SEPREC que yo cesé como representante legal en el año dos mil diecinueve, me excluyó de manera definitiva de toda ejecución y de todo apremio personal por ser simplemente un socio cuotista no administrador —tal como protege el artículo ciento noventa y cinco del Código de Comercio y la jurisprudencia constitucional— y reconoció oficialmente como único representante legal vigente de la empresa al licenciado Marvin Gilmar Medrano Chamoso.

Esto, mamá y papá, es un escudo de acero. Significa que nadie puede volver a confundir mi persona con la sociedad comercial ni amenazar injustamente mi libertad. Con esta jurisprudencia firme y vinculante en la mano, ayer mismo presentamos escritos formales de saneamiento con el Auto de Vista íntegro adjunto en todos los juzgados laborales, generando un efecto dominó favorable en toda la línea.""",
    ),
    (
        "05_Caja_Nacional_de_Salud_Mutacion_y_Anticipacion",
        "5. Caja Nacional de Salud: cómo trató de escapar mutando de persona natural a jurídica y cómo los anticipamos",
        """Quiero explicarles ahora algo muy especial que ocurrió con la Caja Nacional de Salud, en el proceso coactivo social diez millones ciento cuarenta mil noventa y uno, porque demuestra lo atentos y un paso adelante que estamos.

Desde el principio, la Caja Nacional de Salud dirigió ese proceso directamente contra mí como persona natural —las propias notificaciones judiciales decían Caja Nacional de Salud contra Tapia Vargas Ignacio—, e incluso aprovecharon los días en que estuve injustamente privado de libertad en febrero de dos mil veintiséis para sacar una conminatoria de pago por más de cuarenta y cuatro mil bolivianos.

Pero cuando vieron nuestras victorias firmes en la Sala Social con los Autos de Vista ciento treinta y uno y doscientos veintitrés, que dejan en claro que el socio cuotista no responde personalmente por la sociedad, la Caja se dio cuenta de que su proceso contra mi persona natural se caía a pedazos. Entonces intentaron una maniobra de escape: empezaron a mutar el expediente sobre la marcha, tratando de transformar al demandado de persona natural a la persona jurídica Vaser Lipo Center S.R.L. mediante informes internos de su sistema informático y ocultando además un salto inexplicable de más de mil doscientas setenta y nueve fojas en el expediente del Juzgado Tercero del Trabajo. Y todo esto ocurría justo cuando salía a la luz pública la grave red de desvío y venta ilícita de medicamentos de la propia Caja, confirmada por auditorías nacionales, la intervención de la ASUSS y el decomiso realizado por el SEDES en octubre de dos mil veintiséis.

¿Y saben cómo respondimos? Nos anticipamos a cada movimiento suyo. Entre anoche y esta madrugada ingresamos seis presentaciones quirúrgicas tanto en la Sala Social Primera como en el Juzgado Tercero, presentando nuestro Informe Forense de Mutabilidad de la Caja Nacional de Salud, el Exhorto Suplicatorio y un Incidente Autónomo de Nulidad Absoluta por Fraude Procesal. Dejamos documentado ante los vocales superiores ese intento camaleónico de cambiar de persona natural a persona jurídica a mitad del camino, exigiendo que se apliquen los Autos de Vista ciento treinta y uno y doscientos veintitrés. En pocas palabras: quisieron escapar por la puerta de atrás, y nosotros ya estábamos ahí esperándolos con todas las pruebas.""",
    ),
    (
        "06_Todos_los_Laborales_y_Cobro_Cecilia_Sarah",
        "6. Repaso uno por uno de los demás procesos laborales y el cobro de deuda a Sarah y Cecilia",
        """Ahora les doy un repaso breve y ordenado de cada uno de los demás procesos laborales, para que vean que todos están bajo control y bien atendidos.

En el Juzgado Cuarto del Trabajo, además de la victoria en Marcela Vargas, tenemos dos excelentes novedades recién notificadas: en el caso de Fernanda Salazar, la jueza ordenó oficialmente registrar a nuestro abogado patrocinante en el sistema SIREJ-React; y en el caso de Milton Chávez ya salió el cúmplase y ambos cuentan con el Auto de Vista doscientos veintitrés ingresado en obrados.

En la Sala Social Primera tenemos avances muy alentadores: en el proceso de Blanca Soliz, los vocales acaban de disponer el sorteo anticipado de la causa para resolver pronto; en Cecilia García y en Alejandra García —que viene del Juzgado Laboral Primero con una apelación en efecto suspensivo que mantiene todo paralizado— la Sala Social ya reconoció oficialmente a Marvin Medrano como representante legal de la empresa. En Elizabeth Barrios el expediente sigue en trámite controlado ante la misma Sala, y los expedientes de Daniela Paniagua y Nohelia Núñez están completamente tranquilos, sin movimientos adversos desde octubre y cubiertos por la misma jurisprudencia de socio cuotista.

En el Juzgado Tercero del Trabajo, donde están los casos de Pedro Chávez, Sarah Loayza, Yovana Yucra y Carla Loayza, ya ingresamos igualmente el Auto de Vista doscientos veintitrés y los incidentes correspondientes. En Pedro Chávez ya concedieron la apelación hacia la Sala Social; en Sarah y Yovana los decretos recientes salieron con defectos de forma evidentes que ya están documentados; y en Carla Loayza, aunque el juzgado emitió una sentencia plagada de errores materiales de numeración, todavía ni siquiera ha sido notificada, y apenas nos notifiquen tenemos lista la apelación dentro de cinco días junto con tres apelaciones diferidas reservadas para llevar el caso a la misma Sala Social donde acabamos de ganar.

Y además, un dato muy bueno: no solo nos defendemos, sino que también estamos recuperando lo que corresponde. En el Juzgado Trece Civil avanza nuestro proceso preliminar de cobro de deuda promovido por la empresa contra Sarah Loayza y Cecilia García, expediente diez millones doscientos quince mil trescientos ochenta, que ya salió de despacho el primero de diciembre para notificación.""",
    ),
    (
        "07_Casa_Pokonas_La_Florida_Civiles_Familia_y_Magistratura",
        "7. Casa Pokonas, Lote La Florida, otros procesos civiles, Familia y decisión sobre Magistratura",
        """Para completar el mapa entero, les cuento cómo están Casa Pokonas, el Lote La Florida, los demás procesos civiles, Familia y la decisión serena que tomamos sobre Magistratura.

En Casa Pokonas —donde tramitan los expedientes de Franklin Rojas y de Conde contra Pacheco en el Juzgado Octavo Civil— nuestra posición patrimonial es muy firme. El Folio Real de Derechos Reales acredita la propiedad consolidada al cien por ciento en el Asiento A diez, con peritajes que valúan la casa entre trescientos setenta y tres mil y cuatrocientos cinco mil dólares, mientras que un auto judicial firme, el número mil sesenta y nueve quebrado dos mil veintiséis, ya demostró que al momento de firmarse la hipoteca solamente existía un tercio en pro indiviso. Hoy mismo enviamos al Juzgado Octavo memoriales muy respetuosos y educados, aclarando cualquier duda de números de expediente, pidiendo disculpas formales por duplicaciones previas entre ventanilla y sistema virtual, y organizando el recojo de oficios del SERECÍ y SEGIP, manteniendo abierta además la acción contra la financiera clandestina Credioff ante la ASFI y la Fiscalía.

Y una alegría adicional en Casa Pokonas: en el Juzgado Once Civil, nuestra propia demanda de desalojo contra Santiestévez, expediente diez millones doscientos ocho mil ciento dieciocho, ya fue remitida al Conciliador Civil Número Cuatro y ayer mismo programaron el señalamiento de audiencia de conciliación.

En el Lote La Florida, Juzgado Trece Civil, expediente diez millones ciento setenta y un mil seiscientos treinta y nueve, tuvimos una reacción rapidísima y muy oportuna. Ayer nos notificaron un auto donde intentaban entregar noventa mil cuatrocientos cincuenta y cuatro bolivianos a la señora Miriam Cabrera sin haberse hecho la sucesión procesal del señor Franklin Rojas, fallecido en octubre de dos mil veinticinco, y contradiciendo que en la misma fecha corrían traslado de una apelación nuestra. Hoy mismo, dentro de las veinticuatro horas de ley, presentamos nuestra explicación con efecto suspensivo, subsanación y oposición urgente para inmovilizar esos certificados de depósito judicial y proteger ese dinero.

En cuanto a los demás procesos: en el caso Hoffmann, en el Juzgado Catorce Civil, nuestra prelación de noventa mil dólares está sólidamente respaldada y el expediente acaba de bajar de despacho para notificación; en el caso de Valentina Gonzales, en el Juzgado Séptimo Civil, ingresamos tres incidentes protectores aplicando la nulidad de notificaciones sin WhatsApp y nuestra jurisprudencia societaria y registral; el incidente Lisandro en el Juzgado Catorce está tranquilo y controlado; y en el Juzgado Tercero de Familia, caso Palacios, el proceso sigue blindado con una apelación concedida en efecto suspensivo.

Finalmente, respecto a los trámites disciplinarios en el Consejo de la Magistratura, tomamos una decisión muy inteligente y serena: no gastar más energías ni tiempo en este cierre de año en esos expedientes administrativos. Los dejamos cerrar tranquilamente ahora en diciembre para, si llega a ser necesario el año que viene, dos mil veintisiete, comenzar de forma totalmente limpia, fresca y ordenada.""",
    ),
    (
        "08_Cierre_Carinoso_para_Mama_y_Papa",
        "8. Palabras finales de cariño y tranquilidad",
        """Querida mamá, querido papá. Ese es el resumen real, honesto y completo de todos y cada uno de nuestros procesos al día de hoy. Como pueden ver, nada está descuidado ni a la deriva. Al contrario: logramos fallos superiores que protegen mi libertad personal, probamos con documentos oficiales del SEPREC y de la ASFI que los dos bancos actuaron sin poderes vigentes ni inscritos, frenamos los intentos de cobro indebido, nos anticipamos a la maniobra de la Caja Nacional de Salud, resguardamos el derecho preferente de mamá y el patrimonio familiar, y tenemos cada papel ordenado y respaldado.

Les pido de corazón que suelten cualquier preocupación, que cuiden su salud, que descansen bien y que disfruten sus días con paz y alegría. Seguimos trabajando con seriedad, con inteligencia, con respeto a los jueces y con fe en que la verdad siempre se impone. Les mando un abrazo inmenso y todo mi amor. Estén muy tranquilos, que todo va por muy buen camino.""",
    ),
]


def elegir_voz() -> str:
    """Verifica voz masculina cálida disponible en gemini-3.8-flash-tts (prioriza Enceladus -> Orus -> Aoede)."""
    probe_wav = OUT_DIR / "_tmp_probe.wav"
    for voz in ("Enceladus", "Orus", "Achird", "Aoede"):
        proc = subprocess.run(
            [
                GEMINI_API,
                "tts",
                "Prueba de voz tranquila y cálida.",
                "--voice",
                voz,
                "--language",
                "es-419",
                "--style",
                VOICE_STYLE,
                "--out",
                str(probe_wav),
            ],
            capture_output=True,
            text=True,
            check=False,
        )
        if proc.returncode == 0 and probe_wav.is_file() and probe_wav.stat().st_size > 10000:
            probe_wav.unlink(missing_ok=True)
            print(f"[TTS] Voz seleccionada y verificada: {voz}", flush=True)
            return voz
        print(f"[TTS] Voz {voz} no disponible ({proc.stderr.strip()[:120]}), probando siguiente...", flush=True)
    raise RuntimeError("Ninguna voz de gemini-api tts respondió correctamente.")


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    ROJA_DIR.mkdir(parents=True, exist_ok=True)
    seg_dir = OUT_DIR / "01_segmentos_wav"
    seg_dir.mkdir(parents=True, exist_ok=True)

    # 1. Guardar informe escrito completo + guión íntegro en Markdown
    md_lines = [
        "# INFORME COMPLETO PROCESO POR PROCESO Y AUDIO DE TRANQUILIDAD PARA MIS PAPÁS (03 DE DICIEMBRE DE 2026)",
        "- **Destinatarios:** Mamá (Sra. Lucía Vargas Sandoval) y Papá",
        "- **Tono:** Pausado, amable, sereno y tranquilizador",
        "- **Fecha de corte verificado:** 03 de diciembre de 2026 (47 comprobantes SIREJ impresos y respaldados)\n",
    ]
    for _slug, titulo, texto in CAPITULOS:
        md_lines.append(f"## {titulo}\n\n{texto.strip()}\n")
    guion_md = "\n".join(md_lines)
    p_md = OUT_DIR / "INFORME_Y_GUION_COMPLETO_PARA_MIS_PAPAS_03DIC2026.md"
    p_md.write_text(guion_md, encoding="utf-8")
    print(f"[MD] Guión e informe completo guardado ({len(guion_md.split())} palabras): {p_md}", flush=True)

    # 2. Sintetizar cada capítulo con gemini-3.8-flash-tts
    voz = elegir_voz()
    wavs: list[Path] = []
    for idx, (slug, titulo, texto) in enumerate(CAPITULOS, 1):
        txt_p = seg_dir / f"{slug}.txt"
        wav_p = seg_dir / f"{slug}.wav"
        txt_p.write_text(texto.strip(), encoding="utf-8")
        print(f"[{idx}/{len(CAPITULOS)}] Sintetizando {slug} ({len(texto.split())} palabras)...", flush=True)

        ok = False
        for intento in range(1, 4):
            proc = subprocess.run(
                [
                    GEMINI_API,
                    "tts",
                    "-f",
                    str(txt_p),
                    "--voice",
                    voz,
                    "--language",
                    "es-419",
                    "--style",
                    VOICE_STYLE,
                    "--out",
                    str(wav_p),
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            if proc.returncode == 0 and wav_p.is_file() and wav_p.stat().st_size > 20000:
                ok = True
                break
            print(f"  ! Reintento {intento} para {slug}: {proc.stderr.strip()[:200]}", flush=True)
            time.sleep(2.5)
        if not ok:
            raise RuntimeError(f"Error sintetizando capítulo {slug}")
        wavs.append(wav_p)
        print(f"  ✓ OK: {wav_p.name} ({wav_p.stat().st_size // 1024} KB)", flush=True)

    # 3. Generar silencio cálido de 1.1 segundos entre capítulos y unir con normalización vía ffmpeg
    sil_wav = seg_dir / "_silencio_1100ms.wav"
    subprocess.run(
        [FFMPEG, "-y", "-f", "lavfi", "-i", "anullsrc=r=24000:cl=mono", "-t", "1.1", "-c:a", "pcm_s16le", str(sil_wav)],
        check=True,
        capture_output=True,
    )
    concat_txt = seg_dir / "_concat_list.txt"
    lines_c = []
    for i, w in enumerate(wavs):
        lines_c.append(f"file '{w.as_posix()}'")
        if i < len(wavs) - 1:
            lines_c.append(f"file '{sil_wav.as_posix()}'")
    concat_txt.write_text("\n".join(lines_c) + "\n", encoding="utf-8")

    out_mp3 = OUT_DIR / "AUDIO_INFORME_PARA_MIS_PAPAS_TODOS_LOS_PROCESOS_03DIC2026.mp3"
    out_m4a = OUT_DIR / "AUDIO_INFORME_PARA_MIS_PAPAS_TODOS_LOS_PROCESOS_03DIC2026.m4a"

    # Unir + suavizar/normalizar volumen (-16 LUFS cálido) + ligero ralentizado natural (0.96x para calma extra)
    subprocess.run(
        [
            FFMPEG,
            "-y",
            "-f",
            "concat",
            "-safe",
            "0",
            "-i",
            str(concat_txt),
            "-af",
            "atempo=0.96,loudnorm=I=-16:TP=-1.5:LRA=11",
            "-ar",
            "44100",
            "-ac",
            "1",
            "-b:a",
            "192k",
            str(out_mp3),
        ],
        check=True,
        capture_output=True,
    )
    subprocess.run(
        [
            FFMPEG,
            "-y",
            "-i",
            str(out_mp3),
            "-c:a",
            "aac",
            "-b:a",
            "160k",
            "-movflags",
            "+faststart",
            str(out_m4a),
        ],
        check=True,
        capture_output=True,
    )

    # Obtener duración exacta vía ffprobe
    ffprobe = shutil.which("ffprobe") or "/opt/homebrew/bin/ffprobe"
    dur_s = float(
        subprocess.check_output(
            [ffprobe, "-v", "error", "-show_entries", "format=duration", "-of", "default=noprint_wrappers=1:nokey=1", str(out_mp3)],
            text=True,
        ).strip()
    )
    mins = int(dur_s // 60)
    secs = int(dur_s % 60)

    # Copiar a Escritorio y Carpeta Roja para acceso inmediato y envío por WhatsApp
    desk_mp3 = DESK_DIR / out_mp3.name
    desk_m4a = DESK_DIR / out_m4a.name
    roja_mp3 = ROJA_DIR / out_mp3.name
    shutil.copy2(out_mp3, desk_mp3)
    shutil.copy2(out_m4a, desk_m4a)
    shutil.copy2(out_mp3, roja_mp3)

    meta = {
        "fecha": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "voz": voz,
        "palabras": len(guion_md.split()),
        "duracion_segundos": round(dur_s, 1),
        "duracion_formato": f"{mins:02d}:{secs:02d}",
        "mp3_boveda": str(out_mp3),
        "m4a_boveda": str(out_m4a),
        "mp3_escritorio": str(desk_mp3),
        "m4a_escritorio": str(desk_m4a),
        "md_completo": str(p_md),
        "mb_mp3": round(out_mp3.stat().st_size / (1024 * 1024), 2),
        "mb_m4a": round(out_m4a.stat().st_size / (1024 * 1024), 2),
    }
    (OUT_DIR / "00_METADATOS_AUDIO_PAPAS_03DIC2026.json").write_text(json.dumps(meta, indent=2, ensure_ascii=False), encoding="utf-8")

    # Preparar registro para memoria_modelos_db.py
    reg_db = {
        "nurej": "TODOS_LOS_PROCESOS_03DIC2026",
        "caso_frente": "00_motor",
        "tipo_registro": "INFORME_Y_AUDIO_FAMILIAR_PAPAS",
        "titulo": f"INFORME INTEGRAL PROCESO POR PROCESO Y AUDIO AMPLIO DE TRANQUILIDAD PARA LOS PAPÁS ({mins:02d}:{secs:02d} · VOZ {voz} · 03/12/2026)",
        "resumen_corto": (
            f"Generado informe completo proceso por proceso y audio amplio ({mins:02d}:{secs:02d}, MP3 {meta['mb_mp3']} MB y M4A WhatsApp {meta['mb_m4a']} MB, "
            f"voz neuronal cálida {voz} en tono pausado y amable) dirigido a los papás del Dr. Tapia explicando las victorias ante Banco Ganadero "
            "(corralito revertido, SEPREC 1199780/2026 revocatoria Poder 365/2020 y 722 días sin matrícula, ASFI CIC 1476065720 y defensa de la Sra. Lucía), "
            "Banco BISA (SEPREC 1199706/2026 baja Pradel y 0 registros Bellido/Romay), Auto de Vista 223/2026 Marcela (socio cuotista), "
            "anticipación a la mutación persona natural->jurídica de la CNS (10140091), laborales, Pokonas/La Florida y cierre de Magistratura hasta 2027."
        ),
        "contenido_completo": guion_md,
        "archivos_vinculados": json.dumps([str(out_mp3), str(out_m4a), str(desk_m4a), str(p_md)], ensure_ascii=False),
        "cargos_sirej": "AV_223_2026, AV_131_2026, 18638372-18638405",
        "modelo_origen": "Antigravity",
    }
    p_reg = OUT_DIR / "registro_memoria_modelos_audio_papas_03dic2026.json"
    p_reg.write_text(json.dumps(reg_db, indent=2, ensure_ascii=False), encoding="utf-8")

    print(f"\nAUDIO FINAL LISTO: {out_mp3} ({mins:02d}:{secs:02d}, {meta['mb_mp3']} MB) | M4A WhatsApp: {desk_m4a} ({meta['mb_m4a']} MB)", flush=True)


if __name__ == "__main__":
    main()
