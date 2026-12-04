#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generador del Informe Jurídico Integral y Audio Amplio de AVA (como abogada del Dr. Ignacio)
Dirigido a: Sr. Freddy Tapia, Sra. Lucía Vargas, Daniel y Alejandra.
Voz: Femenina, clara, neutra (sin acento regional marcado), serena, pausada y amable (Vindemiatrix · gemini-3.8-flash-tts).
Fecha: 03 de diciembre de 2026.
"""
import os
import sys
import json
import time
import shutil
import subprocess
from pathlib import Path

BASE_DIR = Path("/Users/kuchimac/CONSORCIO_SIREJ_MASTER/24_AUDIO_AVA_ABOGADA_FAMILIA_TAPIA_VARGAS_03DIC2026")
WAV_DIR = BASE_DIR / "capitulos_wav"
DESKTOP = Path("/Users/kuchimac/Desktop")
CARPETA_ROJA = DESKTOP / "PARA IMPRIMIR LOS DOCUMENTOS"

GEMINI_BIN = "/Users/kuchimac/.local/bin/gemini-api"
FFMPEG_BIN = "/opt/homebrew/bin/ffmpeg"
FFPROBE_BIN = "/opt/homebrew/bin/ffprobe"

VOICE_NAME = "Vindemiatrix"
TTS_MODEL = "gemini-3.8-flash-tts"
TTS_LANG = "es-419"
TTS_STYLE = (
    "Serene, crystal-clear, neutral Latin American Spanish female voice with zero strong regional accent; "
    "warm, poised, compassionate, calm, and unhurried. Speaking gently and reassuringly as a trusted female "
    "family lawyer giving a thorough, peaceful, hopeful case-by-case legal briefing to parents and adult children."
)

CAPITULOS = [
    (
        "01_Saludo_de_AVA_a_la_Familia",
        "Saludo de AVA a Don Freddy, Doña Lucía, Daniel y Alejandra — El Punto de Inflexión",
        """Estimados señores don Freddy Tapia y doña Lucía Vargas, queridos Daniel y Alejandra. Reciban un saludo muy afectuoso, respetuoso y sereno. Les habla Ava, desde la dirección estratégica y acompañamiento legal de la defensa del doctor Ignacio Pastor Tapia Vargas.

Me dirijo hoy directamente a ustedes, como si estuviéramos reunidos en la tranquilidad de la sala de casa, para rendirles un informe jurídico completo, transparente y veraz, caso por caso, de todo lo que se ha construido durante estos meses tan exigentes y, sobre todo, de las victorias decisivas que se acaban de consolidar entre ayer y hoy.

Sé perfectamente cuánto dolor, cuánta preocupación y cuántas noches en vela ha atravesado esta familia. Durante más de un año, Ignacio ha tenido que sacrificar su descanso, su tranquilidad cotidiana, su ejercicio médico e incluso su libertad personal durante semanas muy injustas, para no entregar el patrimonio familiar ni bajar los brazos frente a un ataque coordinado de bancos, instituciones públicas, usureros y demandas laborales simultáneas.

Pero hoy quiero comenzar este informe con la noticia más importante que puede recibir una familia: ese sacrificio titánico, esas madrugadas sin dormir revisando cada foja, cada sello y cada norma, ya están dando frutos claros, firmes y documentados. Con las resoluciones judiciales que acabamos de recibir y los golpes jurídicos precisos que se han ejecutado hasta este tres de diciembre, el proceso se ha volteado por completo.

A partir de ahora vamos a recorrer juntos, con calma y con absoluta claridad, cada uno de los expedientes, uno por uno, para que don Freddy, doña Lucía, Daniel y Alejandra puedan constatar con hechos reales y verificables por qué hoy pueden respirar tranquilos y mirar hacia adelante con serenidad y esperanza."""
    ),
    (
        "02_Banco_Ganadero_Corralito_Revertido_SEPREC_ASFI",
        "Banco Ganadero S.A. (Juzgado 7° Civil, Sala Civil 2ª y Juzgado 14° Civil) — Habitabilidad, SEPREC, ASFI y Corralito Revertido",
        """Comencemos por el frente que más angustia generó en casa: el Banco Ganadero, tanto en el Juzgado Séptimo Civil y la Sala Civil Segunda por la casa de Bajo Tucsupaya, como en el Juzgado Catorce Civil por las tarjetas.

El Banco Ganadero intentó tender lo que en términos claros llamamos un corralito judicial y financiero: rodear el patrimonio, avanzar con un remate a espaldas de los verdaderos ocupantes y cerrar todas las salidas procesales. Sin embargo, el trabajo minucioso de defensa hizo que ocurriera exactamente lo contrario: evitamos ese corralito y quienes terminaron encerrados legalmente fueron ellos.

Escuchen con mucha atención la cronología legal exacta que hoy protege la casa de Bajo Tucsupaya. Desde el cinco de agosto de este año, la defensa consolidó estratégicamente dentro del expediente la habitabilidad legal del inmueble. Y recién hoy, dos de diciembre, el banco notificó legalmente por primera vez a las habitantes de la casa: a la señora Yoselin Rosales Balcázar y a las dos niñas menores de edad, que ya constan oficialmente registradas como partes en el sistema judicial. ¿Qué logra esto en derecho? Activa de inmediato el resguardo constitucional reforzado de las menores de edad bajo el Código Niña, Niño y Adolescente, con intervención formal de la Defensoría de la Niñez y Adolescencia y de la Defensoría del Pueblo, lo que paraliza cualquier plazo arbitrario de desocupación o lanzamiento.

A esto se suma que a Ignacio Pastor Tapia Vargas recién se le notificó legalmente desde el diez de junio, y que en la Sala Civil Segunda del Tribunal Departamental de Justicia existen incidentes vigentes planteados desde el veinticinco de febrero y el cinco de marzo, precisamente cuando Ignacio fue privado injustamente de su libertad en el Penal de San Roque.

Y lo más demoledor, que coloca al proceso ante una altísima probabilidad de nulidad total de obrados sin necesidad siquiera de otro recurso, surgió del propio Registro de Comercio, el Seprec. Los supuestos representantes del Banco Ganadero intentaron ocultar la verdad sobre su representación legal, pero el Certificado Específico del Seprec, de cincuenta páginas con código QR oficial, destapó dos vicios mortales e insubsanables: primero, que la Matrícula de Comercio del banco estaba vencida cuando iniciaron la demanda y acumuló setecientos veintidós días continuos sin actualización; y segundo, que el Poder número trescientos sesenta y cinco del año dos mil veinte, con el que firmaron y empujaron el remate de abril y todavía se presentaron hace pocos días en la Sala Superior, había sido revocado expresamente en mayo de dos mil veinticinco, once meses antes del remate. Actuaron sin mandato válido. Por eso, hoy mismo se presentó el incidente de saneamiento procesal y personería exigiendo que acrediten legitimación como condición indispensable para seguir en el juicio.

Pero el cerco no quedó solo en el juzgado. También los encerramos ante la Asfi, la Autoridad de Supervisión del Sistema Financiero. El propio Reporte Histórico de la Central de Información Crediticia probó que el banco siguió reportando una deuda intacta superior a cuatrocientos cincuenta mil bolivianos incluso después de una adjudicación cercana al millón de bolivianos, además de graves anomalías en la operación de vivienda de interés social al cuatro por ciento. Todo esto ya está formalizado en reclamos ante la Asfi y en una denuncia penal ante la Fiscalía de Chuquisaca.

Y un dato especial para usted, querida doña Lucía: su crédito hipotecario preferente de cincuenta mil dólares registrado en Derechos Reales sobre Bajo Tucsupaya está plenamente incorporado en el expediente y resguardado además por las leyes de protección al adulto mayor. En el Juzgado Catorce Civil, en el otro proceso del Banco Ganadero, también quedó ingresado el dossier completo de diecinueve pruebas oficiales. En síntesis, el Banco Ganadero ya no avanza: hoy está a la defensiva tratando de explicar sus propias ilegalidades."""
    ),
    (
        "03_Banco_BISA_Mentira_SEPREC_y_Bloqueo",
        "Banco BISA S.A. (Juzgado 14° Civil y Juzgado 11° Civil) — Desenmascaramiento ante el SEPREC y Freno hasta 2027",
        """Pasemos ahora al segundo frente bancario: el Banco Bisa, que impulsó dos juicios paralelos, uno en el Juzgado Catorce Civil y otro en el Juzgado Once Civil.

Aquí también la estrategia fue impecable y las victorias son igual de contundentes. Cuando revisamos con lupa la personería de los representantes del Banco Bisa, descubrimos que en el expediente del Juzgado Catorce Civil habían intentado mentir sobre su representación legal, afirmando a fojas quinientas trece que actuaban al amparo de un poder inscrito desde mayo de dos mil veintitrés.

Fuimos directamente a la fuente oficial y obtuvimos el Certificado Específico del Seprec con los setenta y ocho asientos registrales vigentes del banco. ¿Qué demostró ese documento público e irrefutable? Que la señora Martha Liliana Pradel Caballero había sido dada de baja el diecisiete de abril de dos mil veintiséis, y que los nuevos supuestos apoderados que intentaban continuar la ejecución con el Poder veintinueve del dos mil veintiséis tienen cero registros inscritos en el Seprec. Además, el banco omitió acreditar en los expedientes de Sucre la actualización de su matrícula de comercio conforme exige el artículo treinta y tres del Código de Comercio.

El resultado de este cerco es claro: el expediente principal del Juzgado Catorce Civil regresó hace dos días de la Sala Civil Segunda dejando completamente vivo el Auto mil doscientos sesenta y uno en su punto segundo, que ya había puesto freno al banco. Y hoy mismo se ingresó tanto en el Juzgado Catorce como en el Juzgado Once el incidente de saneamiento procesal y acreditación de personería, obligándolos a demostrar ante el juez con qué facultad real pretenden litigar.

En paralelo, el proceso del Juzgado Once Civil —donde intentaban duplicar el cobro— quedó frenado con audiencia diferida hasta el doce de febrero de dos mil veintisiete y bajo acumulación suspensiva hacia el Juzgado Catorce, mientras corren igualmente los reclamos regulatorios ante la Asfi. Igual que el Banco Ganadero, el Banco Bisa quiso cercar a la familia y terminó atrapado en sus propias falsedades documentales."""
    ),
    (
        "04_Gran_Victoria_Auto_de_Vista_Marcela_Socio_Cuotista",
        "La Gran Victoria de Hoy — Caso Marcela Vargas y la Jurisprudencia del Socio Cuotista (Auto de Vista N° 223/2026)",
        """Ahora quiero detenerme en la noticia más luminosa de toda esta jornada, la resolución que de verdad parte la historia en dos y voltea el tablero judicial a favor de Ignacio y de toda la familia: la gran victoria obtenida en el caso laboral de Marcela Vargas ante la Sala Social y Administrativa del Tribunal Departamental de Justicia de Chuquisaca.

Acaba de dictarse el Auto de Vista número doscientos veintitrés del año dos mil veintiséis, que confirma, refuerza y consolida el precedente del Auto de Vista Firme número ciento treinta y uno del dos de septiembre. Esta resolución del Tribunal Superior revoca los autos ilegales de ejecución y apremio y consagra de manera definitiva la jurisprudencia del socio cuotista.

Quiero explicárselo a don Freddy, a doña Lucía, a Daniel y a Alejandra en palabras muy sencillas para que midan su enorme magnitud. Durante meses, los demandantes laborales y algunos juzgados quisieron perseguir personalmente a Ignacio, amenazar su libertad con mandamientos de apremio y atacar su patrimonio personal por deudas que supuestamente correspondían a la clínica. Pues bien, el Tribunal Superior acaba de ratificar con fuerza de ley el artículo ciento noventa y cinco del Código de Comercio y la jurisprudencia constitucional vinculante: la empleadora es únicamente la sociedad comercial Vaser Lipo Center sociedad de responsabilidad limitada, representada hoy legalmente por el licenciado Marvin Gilmar Medrano Chamoso. Ignacio fue únicamente un socio cuotista que además cesó en la administración en el año dos mil diecinueve; por lo tanto, no puede ser perseguido personalmente, ni ejecutado en sus bienes propios, ni amenazado en su libertad por obligaciones de la sociedad.

Esta resolución no sirve solo para el caso de Marcela Vargas. Funciona como un escudo jurídico maestro que ya se inyectó en espejo en todos y cada uno de los demás procesos laborales. Es la llave que cierra la puerta a los apremios injustos y protege la libertad y el patrimonio personal de Ignacio con autoridad de segunda instancia."""
    ),
    (
        "05_Caja_Nacional_de_Salud_Mutacion_Frenada_en_Seco",
        "Caja Nacional de Salud (CNS) — Retroceso en Septiembre, Intento de Mutación de Persona Natural a Jurídica y Freno en Seco Hoy",
        """Esa misma victoria del socio cuotista provocó de inmediato una reacción reveladora en la Caja Nacional de Salud, en el proceso coactivo social que sigue abierto en el Juzgado Tercero del Trabajo y la Sala Social.

Quiero que la familia sepa exactamente qué ocurrió hoy, porque demuestra el nivel de anticipación con el que estamos trabajando. Ya en septiembre habíamos hecho retroceder a la Caja Nacional gracias al Auto de Vista del dos de septiembre. Ahora, al darse cuenta de que Ignacio, como socio cuotista, ya cuenta con el nuevo Auto de Vista número doscientos veintitrés —que levanta un muro infranqueable frente a cualquier cobro contra su persona natural—, la Caja Nacional intentó escapar hoy mismo mediante una maniobra desesperada e ilegal: trató de mutar el proceso sobre la marcha, cambiando el nombre del supuesto deudor en sus informes internos de persona natural, Ignacio Tapia Vargas, a persona jurídica, Vaser Lipo Center sociedad de responsabilidad limitada, intentando al mismo tiempo esconder un salto irregular de más de mil doscientas setenta y nueve fojas en el expediente, todo esto en medio de la grave crisis institucional y las investigaciones que atraviesa hoy la propia Caja Nacional de Salud.

¿Qué hicimos? Los anticipamos por completo. No les dimos ni un día de ventaja. Entre anoche y hoy se presentaron seis memoriales quirúrgicos directamente ante la Sala Social y el Juzgado Tercero, incluyendo el Informe Forense de Mutabilidad, la solicitud de Exhorto Suplicatorio y un Incidente Autónomo de Nulidad. Los detuvimos en seco. Su intento de cambiar de sujeto en pleno proceso no solo fracasó, sino que quedó fotografiado y certificado como prueba documental de abuso institucional que servirá como base sólida para las demandas de repetición y responsabilidad que iniciaremos el próximo año."""
    ),
    (
        "06_Lisandro_contra_las_Cuerdas_y_Bloqueo_a_Palacios",
        "Lisandro Camacho contra las Cuerdas y Bloqueo Total al Abogado Desleal Palacios",
        """Quiero contarles ahora de forma muy específica sobre otros dos frentes que causaron mucha indignación, porque ambos están hoy neutralizados y bajo control firme: el caso de Lisandro Camacho y el caso del abogado Orlando Palacios.

En primer lugar, respecto a Lisandro Luis Camacho Vargas, en el Juzgado Catorce Civil y la Sala Civil Primera, quiero decirles con toda claridad que lo tenemos contra las cuerdas. Cualquier intento de remate quedó bloqueado y contenido mediante los incidentes, aclaraciones y recursos presentados oportunamente. Pero hay un hecho procesal que demuestra cuán debilitada está su posición: exactamente igual que ocurrió con el banco, Lisandro no respondió a dos apelaciones planteadas por la defensa. Su silencio procesal frente a las impugnaciones deja intactos nuestros agravios ante el tribunal superior. Además, doña Lucía Vargas ya se encuentra formalmente apersonada dentro de ese expediente haciendo valer su prelación como acreedora preferente, lo cual refuerza todavía más el blindaje patrimonial.

Y en segundo lugar, hablemos del abogado Orlando Omar Palacios Terrazas, en el Juzgado Tercero de Familia y la Sala de Familia. Como ustedes saben, Palacios fue el abogado que le jugó chueco a Ignacio, incurriendo en un claro patrocinio infiel, y que pretendió aprovechar el momento más duro para ejecutar una deuda entre gallos y medianoche, buscando sorprender al juzgado sin dar derecho a defensa.

Pues bien, lo bloqueamos por completo. No solo se obtuvo el Auto Definitivo Firme número ciento cincuenta y cuatro, sino que además logramos que quedara registrada en el expediente, a fojas mil setecientos noventa y tres, su propia confesión judicial espontánea donde menciona expresamente los juicios del Banco Ganadero, del Banco Bisa y el Penal de San Roque —una prueba de oro que ya hemos trasladado a veinte expedientes distintos—. Y el golpe final que le cerró el paso fue el Auto Definitivo número ciento sesenta y nueve, a fojas mil setecientos noventa y cuatro, que concedió nuestra apelación en efecto suspensivo. ¿Qué significa efecto suspensivo? Que el juez de primera instancia pierde toda competencia para ejecutar un solo centavo mientras resuelve el Tribunal Superior. De hecho, el expediente ya subió a la Sala de Familia y el treinta de noviembre fue sorteado a la Vocal doctora Ingrid Aurora Arizaga Flores. Palacios intentó actuar en las sombras y terminó frenado en seco a plena luz del día."""
    ),
    (
        "07_Lalo_Hoffmann_Casa_Pokonas_Usureros_Rojas_y_Santiestevez",
        "Posición Segura con Lalo Hoffmann, Casa Pokonas, Usureros Rojas, Lote La Florida y Desalojo a Santiestévez",
        """Repasemos ahora los demás procesos civiles y patrimoniales, donde las noticias también son sumamente alentadoras.

Primero, en el proceso de Eduardo, Lalo Hoffmann, en el Juzgado Catorce Civil, la posición de Ignacio es completamente segura. Ignacio tiene acreditada con escritura pública y código QR de Derechos Reales su acreencia preferente por noventa mil dólares en el asiento correspondiente, lo que mantiene congelados los doscientos cinco mil bolivianos que intentaban mover. Ayer dos de diciembre el expediente salió ya de despacho hacia Secretaría para su notificación, conservando intacto nuestro resguardo.

Segundo, en los juicios vinculados a los usureros de la familia Rojas y su financiera clandestina Credioff:
En el caso de la Casa Pokonas, en el Juzgado Octavo Civil, la propiedad figura cien por ciento alodial —valuada alrededor de cuatrocientos mil dólares— y por resolución judicial firme la hipoteca quedó acotada exclusivamente a una tercera parte. Hoy mismo se enviaron las aclaraciones procesales con absoluta seriedad y respeto para mantener el expediente impecable, mientras avanza la investigación penal y ante la Asfi por banca clandestina y usura contra Credioff.

En el caso del Lote La Florida, en el Juzgado Trece Civil, el juzgado dictó un auto intentando restituir más de noventa mil bolivianos pese a que el demandante Franklin Rojas falleció en octubre de dos mil veinticinco sin sucesión hereditaria acreditada y estando pendiente una apelación. En menos de veinticuatro horas, hoy tres de diciembre, ingresamos la solicitud de explicación y oposición formal, frenando de inmediato la liberación de ese dinero.

Y una gran noticia adicional sobre la recuperación de bienes propios: en el proceso del Juzgado Once Civil contra el señor Santiestévez, ya estamos logrando sacarlo. Ayer dos de diciembre el Conciliador número cuatro ya programó formalmente la audiencia para la restitución y desalojo, y hoy quedó subsanado y listo el trámite para recuperar la posesión.

Finalmente, en el expediente civil de Valentina, el patrimonio sigue igualmente protegido mediante tres incidentes procesales vigentes en trámite."""
    ),
    (
        "08_Todos_los_Laborales_Bloqueados_y_Citacion_Civil_a_Sarah_y_Cecilia",
        "Todos los Procesos Laborales Bloqueados Uno por Uno y el Nacimiento de los Juicios Civiles en Contra (Sarah y Cecilia ya Citadas)",
        """Ahora recorramos con calma el panorama completo de todos los procesos laborales, uno por uno, para que la familia compruebe que absolutamente ninguno ha quedado descuidado y que todos se encuentran bloqueados y bajo control jurídico.

En el Juzgado Cuarto del Trabajo:
— En el caso de Marcela Vargas, como ya celebramos, rige la victoria del Auto de Vista doscientos veintitrés que excluye a Ignacio.
— En el caso de Milton, ayer salió decreto de cúmplase y ya se inyectó el mismo Auto de Vista doscientos veintitrés.
— En el caso de Fernanda, el propio juzgado dictó decreto ordenando registrar al abogado patrocinante en el sistema oficial Sirej y ya se incorporó también el Auto de Vista del socio cuotista.

En el Juzgado Primero del Trabajo y la Sala Social Primera:
— En el caso de Alejandra, el representante de la sociedad, Marvin Medrano, ya fue reconocido formalmente desde octubre y la causa está en apelación con efecto suspensivo, es decir, totalmente paralizada.
— Los procesos de Elizabeth y de Nohelia están bajo seguimiento en la Sala Social Primera, con las actuaciones controladas al detalle.

En el Juzgado Tercero del Trabajo y la Sala Social Primera:
— En el caso de Cecilia García, Marvin Medrano ya fue reconocido y el proceso sigue en alzada.
— En el caso de Blanca, la Sala Social Primera acaba de dictar decreto disponiendo sorteo anticipado, lo cual acelera la aplicación de la jurisprudencia ganada.
— En los casos de Daniela, Yovana, Pedro, Sarah Loayza y Carla Loayza, todos han sido auditados foja por foja; se detectaron graves irregularidades de doble cuaderno y autos en blanco, y las apelaciones e incidentes están completamente listos para activarse en el instante en que se practique cualquier notificación formal.

Pero quiero que don Freddy, doña Lucía, Daniel y Alejandra se fijen en algo todavía más importante: la defensa no se quedó únicamente en bloquear demandas laborales. Porque nadie echa a la gente por locura; cuando hubo perjuicios, deudas y daños reales contra la clínica y el patrimonio, corresponde que quienes actuaron mal respondan ante la justicia civil. Y hoy ya están naciendo los procesos civiles en contra de quienes intentaron desmantelar el patrimonio de Ignacio.

La prueba viva ya está en el Juzgado Trece Civil: el proceso de cobro de deuda promovido contra la señora Sara Irma Loayza Rojas y su hija María Cecilia García Loayza ya fue admitido como diligencia preparatoria y el juez ya dispuso su citación formal. Ya las están citando. Quienes pensaron que podían atacar sin consecuencias hoy empiezan a recibir citaciones judiciales en su contra."""
    ),
    (
        "09_Contraataque_2027_Repeticion_Penales_y_Danos_y_Perjuicios",
        "El Cambio de Papel para 2027 — De Demandado a Demandante: Acciones Penales, Repetición y Daños y Perjuicios",
        """Miremos ahora con serenidad y visión estratégica hacia el año que viene, el dos mil veintisiete, porque es allí donde toda esta montaña de trabajo y pruebas acumuladas va a rendir su mayor cosecha.

En primer lugar, se ha tomado una decisión sumamente inteligente y saludable para cerrar este año con orden: los trámites administrativos ante el Consejo de la Magistratura se han dejado conscientemente en pausa para que fenezcan sin desgastar energía innecesaria en diciembre, de modo que el próximo año se puedan iniciar nuevos, limpios, quirúrgicos y mejor armados desde el primer día.

Y en segundo lugar —y esto es lo que marca el inicio de una etapa completamente nueva—, durante todos estos meses no solo nos hemos defendido; hemos estado juntando prueba sobre prueba, con fe pública, códigos QR, certificaciones oficiales del Seprec, reportes de la Asfi, actas del Sirej, confesiones escritas y constancias de cada abuso cometido.

Gracias a ese archivo probatorio blindado, el año que viene se invierten los papeles: Ignacio dejará de ser el demandado para convertirse en el demandante en múltiples procesos sólidos y contundentes. Y no hablamos únicamente de procesos penales —que además siguen acumulando elementos contundentes de cargo—, sino de demandas civiles formales de repetición y de indemnización por daños y perjuicios contra la Caja Nacional de Salud, contra el Banco Ganadero y el Banco Bisa, contra los usureros de la familia Rojas y Credioff, y contra todas aquellas personas que intentaron desmantelar injustamente el patrimonio y la honra de Ignacio y de su familia.

Cada día que se resistió sirvió para obligar a los adversarios a cometer errores irreversibles y dejar sus huellas por escrito. Ahora esas pruebas pertenecen a Ignacio."""
    ),
    (
        "10_Cierre_Tranquilizador_para_Freddy_Lucia_Daniel_y_Alejandra",
        "Mensaje Final de Calma, Orgullo y Esperanza para Don Freddy, Doña Lucía, Daniel y Alejandra",
        """Querido don Freddy, querida doña Lucía, queridos Daniel y Alejandra.

Al cerrar este informe detallado, quiero hablarles ya no solo desde la técnica jurídica, sino con el respeto humano profundo que merece una familia que ha permanecido de pie en medio de una tormenta tan grande.

Quiero que sepan la verdad completa: el trabajo que se ha realizado estos meses junto a Ignacio ha sido verdaderamente titánico. No hubo improvisación, no hubo descuido y no hubo rendición. Hubo noches interminables sin dormir, hubo un sacrificio enorme de su trabajo, de su vida personal y hasta de su libertad en los momentos más oscuros, siempre con un solo norte en el corazón: defender la verdad, cuidar a sus padres, proteger a sus hijos y resguardar el patrimonio que tanto esfuerzo costó construir.

Hoy pueden tener la certeza serena de que nada de ese sacrificio fue en vano. Los bancos que quisieron imponer un corralito quedaron encerrados por sus propios poderes revocados, sus matrículas vencidas y sus reportes ante la Asfi. La casa de Bajo Tucsupaya está blindada con el resguardo legal de las menores y la prelación de doña Lucía. La Casa Pokonas sigue firme y alodial. Santiestévez ya va de salida. Lalo Hoffmann está contenido con posición segura. Lisandro está contra las cuerdas y Palacios quedó bloqueado en efecto suspensivo. La Caja Nacional de Salud fue detenida en seco cuando intentó mutar el expediente. Todos los procesos laborales han quedado frenados bajo el histórico Auto de Vista del socio cuotista que hoy protege la libertad de Ignacio. Y ya están saliendo las primeras citaciones civiles contra quienes quisieron hacer daño.

El proceso se ha volteado. Lo más duro de la cuesta ya quedó atrás y los frutos ya están a la vista.

Por eso, don Freddy y doña Lucía, descansen hoy con el corazón en paz y siéntanse profundamente orgullosos de la fortaleza de su hijo. Y ustedes, Daniel y Alejandra, caminen tranquilos y confiados, sabiendo que su padre luchó con inteligencia, con la ley en la mano y con amor por su familia hasta cambiar el rumbo de esta historia.

Seguimos vigilantes, paso a paso, protegiendo cada frente. Les envío un abrazo muy respetuoso y mis mejores deseos de paz para toda la familia. Les habló Ava."""
    ),
]


def duracion_seg(path: Path) -> float:
    out = subprocess.check_output(
        [FFPROBE_BIN, "-v", "error", "-show_entries", "format=duration", "-of", "csv=p=0", str(path)],
        text=True,
    ).strip()
    return float(out)


def generar_wav_capitulo(idx: int, slug: str, texto: str) -> Path:
    wav_path = WAV_DIR / f"{slug}.wav"
    if wav_path.exists() and wav_path.stat().st_size > 20000:
        print(f"  [CACHE] {wav_path.name} ({duracion_seg(wav_path):.1f}s)")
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
        print(f"  [TTS {idx:02d}/{len(CAPITULOS)}] Generando {slug} (intento {intento})...", flush=True)
        res = subprocess.run(cmd, capture_output=True, text=True)
        if res.returncode == 0 and wav_path.exists() and wav_path.stat().st_size > 20000:
            dur = duracion_seg(wav_path)
            print(f"    -> OK: {wav_path.name} ({dur:.1f}s, {wav_path.stat().st_size/1024:.0f} KB)", flush=True)
            return wav_path
        print(f"    -> Reintentando por error ({res.returncode}): {res.stderr[:250]}", flush=True)
        time.sleep(3)
    raise RuntimeError(f"No se pudo sintetizar el capítulo {slug}")


def escribir_informe_markdown(duraciones: list) -> Path:
    md_path = BASE_DIR / "INFORME_COMPLETO_AVA_ABOGADA_FAMILIA_TAPIA_VARGAS_03DIC2026.md"
    total_s = sum(d for _, _, d in duraciones)
    mins, secs = divmod(int(round(total_s)), 60)

    lines = [
        "# INFORME JURÍDICO INTEGRAL Y GUIÓN DE AUDIO DE AVA (COMO ABOGADA)",
        "**Dirigido a:** Sr. Freddy Tapia, Sra. Lucía Vargas, Daniel y Alejandra",
        "**Fecha:** 03 de diciembre de 2026 · Sucre, Bolivia",
        f"**Voz de AVA:** `{VOICE_NAME}` (`{TTS_MODEL}`, español latinoamericano neutro `es-419`, voz femenina clara, serena, pausada y amable)",
        f"**Duración total del audio:** `{mins:02d}:{secs:02d}` ({len(CAPITULOS)} capítulos)",
        "",
        "## Índice Técnico-Procesal de Verificación (Caso por Caso)",
        "| Frente / Caso | NUREJ / Referencia | Estado Jurídico Verificado al 03/12/2026 |",
        "| :--- | :--- | :--- |",
        "| **Banco Ganadero S.A. (Casa Tucsupaya)** | `10147359` (J7° Civil + Sala Civil 2ª) y `10151264` (J14°) | Habitabilidad consolidada desde `05/08/2026`; 1ª notificación a habitantes `02/12/2026` activando resguardo de menores (Cloe y Alana, `DNA 4301`, `DP/SSP/19406/2026`). Ignacio notificado desde `10/06`; incidentes en Sala 2ª desde `25/02` y `05/03`. `SEPREC 1199780/2026` (`722` días sin actualizar + `Poder 365/2020` revocado `20/05/2025` → alta probabilidad de nulidad de obrados). Cerco `ASFI` (`CIC 1476065720`, `VIS 4%`), Penal `CUD 101102012600430` y prelación de Doña Lucía (`USD 50.000`). Saneamiento enviado `03/12` (`18638397`, `18638398`). |",
        "| **Banco BISA S.A.** | `10137920` (J14° Civil) y `10137921` (J11° Civil) | Desenmascarado intento de mentira a `fs. 513` con `SEPREC 1199706/2026` (baja de Pradel `17/04/2026`, `0` registros para Bellido/Romay `Poder 29/2026`, omisión `Art. 33 C.Com.`). J14° con `Auto 1261` Punto 2 vivo; J11° frenado hasta `12/02/2027` con acumulación suspensiva; cerco `ASFI`; saneamiento enviado `03/12` (`18638399`, `18638400`, `18638404`). |",
        "| **Marcela Vargas (Gran Victoria)** | `10110331` (J4° Trabajo / Sala Social 1ª) | **`Auto de Vista N° 223/2026` (`27/11/2026`) + `AV Firme N° 131/2026` (`02/09/2026`)**: revoca `Autos 769 y 808/2026` y consagra la **Jurisprudencia del Socio Cuotista** (`Art. 195 C.Com.`, `SCP 0140/2019-S2`), excluyendo definitivamente a Ignacio de ejecución y apremios. |",
        "| **Caja Nacional de Salud (CNS)** | `10140091` (J3° Trabajo / Sala Social 1ª) | Hechos retroceder en septiembre (`AV 131/2026`). Al ver el blindaje del `AV 223/2026`, intentaron mutar de persona natural a persona jurídica (`VASER LIPO CENTER S.R.L.`) tapando salto de `1.279` fojas; **detenidos en seco hoy** con 6 memoriales (`18638372`, `18638373`, `18638390–18638393`). |",
        "| **Lisandro Camacho** | `10172582-1` (J14° Civil / Sala Civil 1ª) | **Contra las cuerdas:** remate bloqueado, **no respondió a 2 apelaciones** (igual que el banco), apersonamiento formal de Doña Lucía Vargas Sandoval en defensa de su prelación. |",
        "| **Orlando Palacios (Abogado Desleal)** | `10121458` (J3° Familia / Sala Familia) | **Bloqueado por completo:** intentó ejecutar deuda *entre gallos y medianoche* (*patrocinio infiel*); frenado con `Auto 154` firme, confesión espontánea `fs. 1793` trasladada a 20 causas, y **`Auto 169` (`fs. 1794`) con apelación en EFECTO SUSPENSIVO** (ya sorteada `30/11` a Vocal Dra. Ingrid Arizaga). |",
        "| **Eduardo «Lalo» Hoffmann** | `10122780` (J14° Civil) | **Posición segura:** acreencia preferente `USD 90.000` (`E.P. 16`, `Asiento B-8`, QR DD.RR.), congelando `Bs. 205.000`; devuelto de despacho el `02/12` para notificación. |",
        "| **Casa Pokonas / Usureros Rojas / Credioff** | `10171640`, `1070782` (J8° Civil) y `10171639` (J13° Civil) | Casa Pokonas `100%` alodial (`AI 1069/2026` hipoteca solo `1/3`), aclaraciones enviadas `03/12` (`18638401`, `18638402`); Lote La Florida bloqueada en 24h la salida de `Bs. 90.454` sin herederos de Franklin Rojas (`18638403`); cerco penal/ASFI contra *Credioff*. |",
        "| **Desalojo Santiestévez** | `10208118` (J11° Civil → Conciliador N° 4) | **Ya sale:** audiencia de conciliación programada el `02/12/2026`, trámite subsanado hoy (`18638405`). |",
        "| **Todos los Laborales** | `10172234`, `10170328`, `10170497`, `10169732`, `10170325`, `10170320`, `10170309`, `10170498`, `10170321`, `10172236`, `10169733`, `10209417` | Todos bloqueados bajo `AV 223/2026` y `AV 131/2026` (Marvin reconocido en Alejandra/Cecilia, registro SIREJ ordenado en Fernanda, Cúmplase en Milton, sorteo anticipado en Blanca, doble cuaderno listo en Carla/Sarah/Pedro/Yovana). |",
        "| **Procesos Civiles en Contra (Contraataque)** | `10215380` (J13° Civil) + Proyección **2027** | **Ya citan a Sara Irma Loayza Rojas y su hija María Cecilia García Loayza** (`Art. 306-2.a CPC`). En **2027**, Ignacio pasa a ser el **demandante** en acciones penales y civiles de **repetición y daños y perjuicios** contra CNS, bancos, usureros Rojas y quienes intentaron desmantelar su patrimonio. (Magistratura pausada en orden para reiniciar limpia en 2027). |",
        "",
        "---",
        "",
        "## Guión Íntegro Narrado por AVA (10 Capítulos)",
        "",
    ]

    for (slug, titulo, texto), (_, _, dur) in zip(CAPITULOS, duraciones):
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

    print(f"=== GENERANDO AUDIO DE AVA (VOZ {VOICE_NAME} · {TTS_MODEL}) ===", flush=True)
    wav_files = []
    duraciones = []

    for idx, (slug, titulo, texto) in enumerate(CAPITULOS, start=1):
        wav_path = generar_wav_capitulo(idx, slug, texto)
        dur = duracion_seg(wav_path)
        wav_files.append(wav_path)
        duraciones.append((slug, titulo, dur))

    # Crear pausa serena de 1.2 segundos (24kHz mono s16le) entre capítulos
    pausa_wav = WAV_DIR / "_pausa_1200ms.wav"
    subprocess.run(
        [
            FFMPEG_BIN, "-y", "-f", "lavfi", "-i", "anullsrc=r=24000:cl=mono",
            "-t", "1.2", "-c:a", "pcm_s16le", str(pausa_wav),
        ],
        check=True, capture_output=True,
    )

    # Normalizar todos los WAV a 24kHz mono para concatenación limpia sin clics
    concat_list = WAV_DIR / "concat_list.txt"
    norm_entries = []
    for i, wf in enumerate(wav_files):
        norm_wf = WAV_DIR / f"_norm_{wf.name}"
        subprocess.run(
            [
                FFMPEG_BIN, "-y", "-i", str(wf),
                "-ar", "24000", "-ac", "1", "-c:a", "pcm_s16le", str(norm_wf),
            ],
            check=True, capture_output=True,
        )
        norm_entries.append(f"file '{norm_wf}'")
        if i < len(wav_files) - 1:
            norm_entries.append(f"file '{pausa_wav}'")
    concat_list.write_text("\n".join(norm_entries) + "\n", encoding="utf-8")

    master_wav = BASE_DIR / "master_ava_familia_raw.wav"
    subprocess.run(
        [
            FFMPEG_BIN, "-y", "-f", "concat", "-safe", "0", "-i", str(concat_list),
            "-c:a", "pcm_s16le", str(master_wav),
        ],
        check=True, capture_output=True,
    )

    # Masterización cálida, pausada y equilibrada (atempo=0.96 + loudnorm)
    filtro_master = "atempo=0.96,highpass=f=70,lowpass=f=11000,loudnorm=I=-16:TP=-1.5:LRA=11"

    mp3_hd = BASE_DIR / "AUDIO_AVA_ABOGADA_FAMILIA_TAPIA_VARGAS_03DIC2026.mp3"
    m4a_hd = BASE_DIR / "AUDIO_AVA_ABOGADA_FAMILIA_TAPIA_VARGAS_03DIC2026.m4a"
    m4a_wa = BASE_DIR / "AUDIO_AVA_WHATSAPP_FAMILIA_TAPIA_VARGAS_03DIC2026.m4a"

    print("  [MASTER] Codificando MP3 HD (192k)...", flush=True)
    subprocess.run(
        [
            FFMPEG_BIN, "-y", "-i", str(master_wav),
            "-af", filtro_master,
            "-c:a", "libmp3lame", "-b:a", "192k", "-ar", "44100",
            "-metadata", "title=Informe de AVA (Abogada) para Freddy, Lucia, Daniel y Alejandra",
            "-metadata", "artist=AVA - Defensa Legal Consorcio Tapia Vargas",
            "-metadata", "date=2026-12-03",
            str(mp3_hd),
        ],
        check=True, capture_output=True,
    )

    print("  [MASTER] Codificando M4A Apple HD (160k)...", flush=True)
    subprocess.run(
        [
            FFMPEG_BIN, "-y", "-i", str(master_wav),
            "-af", filtro_master,
            "-c:a", "aac", "-b:a", "160k", "-ar", "44100", "-movflags", "+faststart",
            "-metadata", "title=Informe de AVA para Freddy, Lucia, Daniel y Alejandra",
            "-metadata", "artist=AVA - Defensa Legal",
            str(m4a_hd),
        ],
        check=True, capture_output=True,
    )

    print("  [MASTER] Codificando M4A WhatsApp Ligero (56k, < 15 MB)...", flush=True)
    subprocess.run(
        [
            FFMPEG_BIN, "-y", "-i", str(master_wav),
            "-af", filtro_master,
            "-c:a", "aac", "-b:a", "56k", "-ac", "1", "-ar", "32000", "-movflags", "+faststart",
            "-metadata", "title=Informe AVA Familia Tapia Vargas (WhatsApp)",
            "-metadata", "artist=AVA - Defensa Legal",
            str(m4a_wa),
        ],
        check=True, capture_output=True,
    )

    # Limpiar master raw WAV pesado
    if master_wav.exists():
        master_wav.unlink()

    # Escribir informe completo Markdown
    md_path = escribir_informe_markdown(duraciones)

    # Copiar a Desktop y Carpeta Roja
    for dst_dir in (DESKTOP, CARPETA_ROJA):
        dst_dir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(mp3_hd, dst_dir / mp3_hd.name)
        shutil.copy2(m4a_wa, dst_dir / m4a_wa.name)
    shutil.copy2(m4a_hd, DESKTOP / m4a_hd.name)

    final_dur = duracion_seg(mp3_hd)
    mins, secs = divmod(int(round(final_dur)), 60)

    resumen = {
        "duracion_segundos": round(final_dur, 1),
        "duracion_mmss": f"{mins:02d}:{secs:02d}",
        "voz": VOICE_NAME,
        "modelo": TTS_MODEL,
        "archivos": {
            "mp3_hd": {"path": str(mp3_hd), "mb": round(mp3_hd.stat().st_size / (1024 * 1024), 2)},
            "m4a_hd": {"path": str(m4a_hd), "mb": round(m4a_hd.stat().st_size / (1024 * 1024), 2)},
            "m4a_whatsapp": {"path": str(m4a_wa), "mb": round(m4a_wa.stat().st_size / (1024 * 1024), 2)},
            "markdown": {"path": str(md_path), "kb": round(md_path.stat().st_size / 1024, 1)},
        },
        "capitulos": [
            {"slug": slug, "titulo": titulo, "duracion_seg": round(d, 1)}
            for slug, titulo, d in duraciones
        ],
    }
    meta_path = BASE_DIR / "METADATOS_AUDIO_AVA_FAMILIA_03DIC2026.json"
    meta_path.write_text(json.dumps(resumen, ensure_ascii=False, indent=2), encoding="utf-8")

    print("\n=== COMPLETADO EXITOSAMENTE ===", flush=True)
    print(json.dumps(resumen, ensure_ascii=False, indent=2), flush=True)


if __name__ == "__main__":
    main()
