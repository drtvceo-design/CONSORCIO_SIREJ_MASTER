#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Memorial contundente v2 para ventanilla Juzgado 4 (10216050). Solo compila (PDF A4 + DOCX). No envia."""
import sys
from pathlib import Path

sys.path.insert(0, "/Users/kuchimac/CONSORCIO_SIREJ_MASTER/32_CNS_10216050_EXCEPCION_NULIDAD_PRUEBAS_03DIC2026")
import construir_y_enviar_cns_10216050 as C  # noqa: E402

C.SUMA = (
    "SUMA: 1) EXCEPCIÓN DE IMPERSONERÍA Y FALTA DE LEGITIMACIÓN PASIVA DEL DR. IGNACIO PASTOR TAPIA VARGAS (ART. 195 C.COM.; AV 131/2026; AV 223/2026) Y SOLICITUD DE EXCLUSIÓN DEFINITIVA; "
    "2) EXCEPCIÓN DE IMPROCEDENCIA E INEXISTENCIA DE LA OBLIGACIÓN POR CERO TRABAJADORES DESDE MARZO 2022 (ERP DE LA PROPIA C.N.S.); "
    "3) INCIDENTE DE NULIDAD POR INCONGRUENCIA, FALTA DE LÓGICA Y AUTO SIN NÚMERO DE 26/11/2026; "
    "4) NULIDAD DE TODA OBLIGACIÓN FIRMADA EN DETENCIÓN (12/02 AL 05/03/2026); "
    "5) PRESENTA PRUEBAS, SE APERSONA EL ABOGADO Y PIDE HABILITAR SIREJ-WEB; 6) CONMINATORIA DE EXHIBICIÓN Y NO APREMIO.- OTROSÍES."
)
C.EXORDIO = (
    "1. VASER LIPO CENTER S.R.L. (NIT/SEPREC N° 183728027), por su Representante Legal vigente LIC. MARVIN GILMAR MEDRANO CHAMOSO "
    "(C.I. 12740296, Poder N° 224/2026 QR: F37moRvsfJC2, Cert. SEPREC N° 1176350/2026 QR: GX5X12Y891, Art. 120 in fine CPT); y "
    "2. DR. IGNACIO PASTOR TAPIA VARGAS (C.I. 1115682 CH.), que comparece SOLO ad cautelam y SIN ser representante de la empresa, bajo reserva expresa "
    "del Art. 195 C.Com., SCP 0140/2019-S2, AV N° 131/2026 y AV N° 223/2026. Se APERSONA como abogado patrocinante el DR. JULIO CÉSAR SAAVEDRA GONZALES "
    "(RPA 5571820JCSG, ICACH 4582). En el NUREJ 10216050 (Exp. N° 03/26, Coactivo Social, Nota de Cargo N° 233-0011/2026, Bs. 48.561,19) seguido por la "
    "CAJA NACIONAL DE SALUD, ante Su Autoridad con respeto exponemos y pedimos:"
)
C.SECCIONES = [
    ("I. IMPERSONERÍA Y FALTA DE LEGITIMACIÓN PASIVA: EL DR. TAPIA NO ES REPRESENTANTE NI DEMANDADO", [
        "El Dr. Ignacio Pastor Tapia Vargas no es representante legal de VASER LIPO CENTER S.R.L. Su poder fue revocado en forma total por el Testimonio N° 173/2022 (15/06/2022, "
        "Notaría de Fe Pública N° 2, Abg. Amelia Acho Cazas). El único representante inscrito es el Lic. Marvin Medrano (Poder 224/2026; SEPREC 1176350/2026), y la propia CNS lo "
        "reconoce por escrito en su demanda (fs. 14, CR-312-114/26 del 05/10/2026). Demandar y perseguir a una persona natural que ni representa ni es la empleadora es falta "
        "manifiesta de legitimación pasiva: el patrimonio de la sociedad es distinto del de sus socios (Art. 195 C.Com.).",
        "La Sala Social 1ª ya lo resolvió dos veces. El Auto de Vista Firme N° 131/2026 (02/09/2026) excluyó al socio cuotista y el Auto de Vista N° 223/2026 (27/11/2026, Tomo XXXI, "
        "fs. 133-136, NUREJ 10110331, dictado en este mismo Juzgado) ratificó la exclusión y ordenó dirigir todo trámite solo contra VASER LIPO CENTER S.R.L. por el Lic. Medrano. "
        "Se pide declarar la EXCLUSIÓN DEFINITIVA del Dr. Tapia de este proceso.",
    ]),
    ("II. IMPROCEDENCIA E INEXISTENCIA DE LA OBLIGACIÓN: LA CNS NO PRUEBA UN SOLO TRABAJADOR", [
        "La Nota de Cargo cobra 38 meses (jul/2023 a ago/2026) como «Tasa de Oficio», o sea por presunción. En toda la demanda no hay el nombre de un solo trabajador, ni un C.I., "
        "ni un aviso de afiliación, ni una planilla, ni una atención médica prestada. En las citaciones a las que se asistió la CNS nunca mostró una sola planilla. "
        "Quien cobra aportes debe probar la relación de dependencia que los genera; la CNS solo presume.",
        "Más grave: el propio sistema ERP de la CNS (erp.cns.salud.bo; capturas de 13/08/2026 en las fs. 009 y 011 del legajo CITE ARS-293/2026, reiteradas en INF-UJCS 034/2026 fs. 029 y "
        "TCR-312-082/26 fs. 014) registra «Última Cotización: 788.96 MARZO 2022». Marzo de 2022 es el mes de la Sentencia de Divorcio (18/03/2022, NUREJ 10121458); siguieron la "
        "Revocatoria 173/2022 y el Acta de 22/09/2022. Desde entonces la sociedad está en división, con NIT 183728027 SIN MOVIMIENTO y la matrícula SEPREC mantenida al día solo para "
        "concluir esa división. No hay dependientes. Los ambientes de Calle Colón N° 526 se particionaron y se alquilan a terceros: eso es arrendamiento civil, no relación laboral. "
        "Que la sociedad esté al día en su registro no crea empleados.",
        "El informe INF-UJCS 034/2026 (fs. 028), firmado por el mismo abogado de la CNS que firma esta demanda, equipara «sistema CORE» con «Sistema ERP», es decir, la CNS admite que su "
        "base de datos es esa y que dice marzo de 2022. Su propia confesión destruye la presunción.",
    ]),
    ("III. INCONGRUENCIA Y FALTA DE LÓGICA: LA DEMANDA SE CONTRADICE A SÍ MISMA", [
        "a) La demanda (pág. 2) dice que no persigue bienes personales, pero el Otrosí 2° pide congelar cuentas, registros y licencias de IGNACIO PASTOR TAPIA VARGAS, y el Auto sin número del 26/11/2026 (ID 18610870) lo concede. "
        "b) Reconoce al Lic. Medrano (fs. 14) y a la vez dirige la ejecución contra quien no representa. "
        "c) Su ERP dice última cotización en marzo de 2022 y cobra de julio de 2023 en adelante como si hubiera dependientes. "
        "d) La liquidación contiene la fila «2032 NOVIEMBRE», una cifra truncada «,74» en 2025 agosto y una diferencia de 409,38 UFV (14.366,62 frente a 13.957,24), y no identifica a nadie. "
        "e) Cobra febrero y marzo de 2026, meses en que el Dr. Tapia estuvo privado de libertad. Una resolución incongruente e ilógica es nula (Arts. 115.II y 180.I CPE; Art. 213 CPC).",
        "El Auto de 26/11/2026 no lleva número en el Libro de Tomas de Razón (Art. 94.I Ley 025). Es nulo y las medidas que dispuso deben levantarse de inmediato.",
    ]),
    ("IV. NULIDAD DE TODO LO FIRMADO DURANTE LA DETENCIÓN (12/02 AL 05/03/2026)", [
        "El Dr. Tapia estuvo preso en San Roque del 12/02/2026 al 05/03/2026. El Auto de Vista Firme N° 131/2026 (02/09/2026, Considerando II inc. c) declaró nula de pleno derecho (Art. 477 CC) "
        "toda deuda, firma o compromiso obtenido en ese periodo. Cualquier cobro de febrero y marzo de 2026, o cualquier documento que la CNS atribuya a esas fechas, es ilegal. "
        "En el coactivo conexo del Juzgado 3° (NUREJ 10156331) se pagaron Bs. 15.000 por una deuda original de Bs. 10.134,87, con restitución pendiente; en el NUREJ 10140091 se depositaron "
        "Bs. 10.000 el 04/09/2026, además de Bs. 4.000 y Bs. 3.000 de 2022 que la CNS reconoce (CITE UCJ-156/25). Procede la compensación y la CNS no puede cobrar dos veces.",
    ]),
    ("V. NO APREMIO, DERECHO AL TRABAJO Y CONMINATORIA DE EXHIBICIÓN", [
        "Apremiar al socio excluido contraría los AV 131/2026 y 223/2026 y le impide trabajar y pagar lo que realmente corresponde (Art. 46 CPE). Se reserva expresamente Acción de Libertad "
        "(Art. 125 CPE) ante cualquier apremio corporal.",
        "Conforme a los Arts. 147, 150 y 157.III CPC (por remisión del Art. 252 CPT), se conmina a la CNS a exhibir en 48 horas el nombre completo y C.I. de cada supuesto trabajador, el aviso de afiliación, "
        "las planillas y toda atención médica del periodo, bajo apercibimiento de tener por inexistente la relación laboral. Se pide oficiar al SIN (NIT sin movimiento), a la Gestora Pública y al "
        "Ministerio de Trabajo para informar si existió algún dependiente desde marzo de 2022.",
    ]),
    ("VI. PERSONERÍA DEL ABOGADO Y HABILITACIÓN DE SIREJ-WEB", [
        "Se apersona el Dr. Julio César Saavedra Gonzales (RPA 5571820JCSG) como abogado patrocinante de VASER LIPO CENTER S.R.L. y del socio ad cautelam. Se pide que el Juzgado lo registre como "
        "patrocinante y habilite el acceso SIREJ-WEB / SIREJ-React del abogado y de la sociedad en el NUREJ 10216050 (Art. 78 Ley 164), pues sin ese registro el portal impide presentar memoriales y notificar. "
        "Esta presentación no es notificación tácita del Auto sin número de 26/11/2026, cuyos vicios se denuncian.",
    ]),
]
C.PETITORIO = [
    "1. Declarar PROBADA la excepción de impersonería y falta de legitimación pasiva y EXCLUIR definitivamente al Dr. Ignacio Pastor Tapia Vargas (Art. 195 C.Com.; AV 131/2026; AV 223/2026), reconociendo a VASER LIPO CENTER S.R.L. por el Lic. Marvin Medrano.",
    "2. Declarar PROBADA la improcedencia y la inexistencia de la obligación (cero trabajadores desde marzo de 2022) y la inhabilidad del título, Nota de Cargo N° 233-0011/2026.",
    "3. Declarar la NULIDAD del Auto sin número de 26/11/2026 (ID 18610870) por incongruencia, falta de lógica y falta de numeración, y levantar de inmediato todas las medidas contra el Dr. Tapia, oficiando a ASFI, Derechos Reales y Tránsito.",
    "4. Declarar nulo todo cobro, firma o compromiso del periodo 12/02 al 05/03/2026 y compensar los Bs. 15.000 y Bs. 10.000 ya pagados.",
    "5. Ordenar la exhibición en 48 horas y los oficios al SIN, Gestora Pública y Ministerio de Trabajo; y disponer el NO APREMIO.",
    "6. Registrar al Dr. Saavedra y habilitar SIREJ-WEB / SIREJ-React en el NUREJ 10216050.",
    "7. Subsidiariamente, reposición con alternativa de apelación en efecto devolutivo o suspensivo (Art. 260.I CPC), remitiendo testimonio íntegro en 24 horas.",
]
C.OTROSIES = [
    ("Otrosí 1° (Prueba, en copias impresas):",
     "P-1 AV N° 223/2026, AV N° 131/2026, SEPREC 1176350/2026 y Poder 224/2026 (QR); P-2 extracto del memorial de 02/12/2026 (NUREJ 10140091) que transcribe las fs. 009 y 011 del legajo CNS ARS-293/2026 "
     "(«Última Cotización: 788.96 MARZO 2022»); P-3 boletas, constancias y demás documentos impresos que se acompañan; P-4 Revocatoria 173/2022, Sentencia de Divorcio de 18/03/2022 y constancia SIAT de NIT sin movimiento. "
     "Se pide a la CNS exhibir los originales de las capturas ERP."),
    ("Otrosí 2° (Domicilio telemático):",
     "Calle Colón N° 526, Of. 1; WhatsApp +591 69674560 / +591 76123237; Ciudadanía Digital C.I. 1115682; SIREJ RPA 5571820JCSG."),
    ("Otrosí 3° (Reserva):", "Se reserva denuncia ante ASUSS y el Consejo de la Magistratura, y acciones constitucionales y penales ante cualquier ejecución contra el socio excluido."),
]

ANTECEDENTES = ("I. ANTECEDENTES CRONOLÓGICOS VERIFICADOS", [
    "18/03/2022: Sentencia de Divorcio (NUREJ 10121458). Desde ese mes la sociedad entra en división patrimonial y cesa toda actividad con dependientes; el ERP de la CNS marca ese mismo mes como «Última Cotización» (788.96 MARZO 2022).",
    "15/06/2022: Testimonio de Revocatoria de Poder N° 173/2022 (Notaría N° 2, Abg. Amelia Acho Cazas), que deja sin facultades al Dr. Tapia respecto de la sociedad. 22/09/2022: Acta de la sociedad.",
    "2022 a 2025: la CNS recibe pagos parciales de Bs. 4.000 (11/08/2022) y Bs. 3.000 (25/08/2022), reconocidos en su CITE UCJ-156/25, sin que jamás exhibiera una planilla ni identificara a un trabajador.",
    "12/02/2026 al 05/03/2026: el Dr. Tapia permanece privado de libertad en San Roque. En ese lapso se obtienen Bs. 15.000, aplicados al coactivo NUREJ 10156331 (deuda original Bs. 10.134,87, restitución pendiente).",
    "02/09/2026: Auto de Vista Firme N° 131/2026 de la Sala Social 1ª: excluye al socio cuotista y declara nulo (Art. 477 CC) todo lo obtenido durante la detención. 04/09/2026: depósito condicional de Bs. 10.000 en el NUREJ 10140091.",
    "08/09/2026 y 22/09/2026: Poder N° 224/2026 y Certificado SEPREC N° 1176350/2026 acreditan al Lic. Marvin Medrano. 05/10/2026: la propia CNS lo reconoce en CR-312-114/26 (fs. 14 de su demanda).",
    "20/11/2026: la CNS presenta esta demanda (Bs. 48.561,19). 26/11/2026: Auto sin número que concede medidas contra la persona natural. 27/11/2026: Auto de Vista N° 223/2026 ratifica la exclusión del Dr. Tapia, siete días después de la demanda y un día después del auto impugnado.",
])
FUNDAMENTOS = ("II. FUNDAMENTOS DE DERECHO: PRESUNCIÓN NO ES PRUEBA", [
    "El proceso coactivo social no suspende las garantías constitucionales. El debido proceso, la defensa y la verdad material (Arts. 115.II, 117 y 180.I CPE) exigen que quien reclama aportes pruebe el hecho que los genera, que es la existencia de trabajadores dependientes. "
    "La «Tasa de Oficio» es un mecanismo para el empleador omiso con actividad real; no autoriza a cobrar durante 38 meses a una sociedad que no tiene dependientes y cuya última cotización la propia CNS fecha en marzo de 2022.",
    "La personalidad jurídica de la sociedad es distinta de la de sus socios y de quien alguna vez la representó (Art. 195 C.Com.; SCP 0140/2019-S2). Perseguir a la persona natural por una deuda atribuida a la sociedad vulnera ese principio y la cosa juzgada formal de los autos de vista dictados por la Sala Social 1ª. "
    "Los Arts. 410.II CPE y 17.I Ley 025 obligan a los jueces a acatar el precedente vinculante de su tribunal superior; el AV 223/2026 fue dictado en este mismo Juzgado (NUREJ 10110331).",
    "Ninguna resolución puede basarse en un título cuyas cifras no cuadran (fila «2032 NOVIEMBRE», cifra truncada «,74», diferencia de 409,38 UFV) ni dictarse sin número de registro (Art. 94.I Ley 025). "
    "Lo hecho en detención no tiene valor alguno (Art. 477 CC y AV 131/2026), y nadie puede ser sancionado ni apremiado sin proceso válido en que se le oiga (Art. 117 CPE).",
])
CUADRO = ("III. CUADRO DE CONTRADICCIONES DE LA DEMANDA", [
    "1. Dice no perseguir bienes personales (pág. 2), pero pide congelar los del Dr. Tapia (Otrosí 2°). 2. Reconoce a Marvin Medrano como representante (fs. 14), pero ejecuta contra quien no lo es. "
    "3. Su ERP dice última cotización en marzo de 2022, pero cobra desde julio de 2023. 4. Cobra «Tasa de Oficio» por «dos trabajadores» que nunca nombra. "
    "5. Cobra febrero y marzo de 2026, meses de la detención que el AV 131/2026 declaró nulos. 6. Cobra Bs. 48.561,19 sin descontar los pagos reconocidos de Bs. 4.000 y Bs. 3.000 ni los Bs. 15.000 y Bs. 10.000 acreditados. "
    "7. Su abogado firmó los informes INF-UJCS 006/2026, 012/2026 y 034/2026 que reconocen a VASER LIPO CENTER S.R.L. como sujeto y a su ERP como fuente, y luego firma una demanda que ignora ambos puntos.",
])
import re as _re

SOCIEDAD_DIVISION = ("LA SOCIEDAD EN DIVISIÓN: POR QUÉ ESTAR AL DÍA NO CREA TRABAJADORES", [
    "La CNS parece razonar que, como VASER LIPO CENTER S.R.L. mantiene vigente su NIT 183728027 y su matrícula SEPREC, debe tener trabajadores. Es un salto lógico inaceptable. "
    "Una sociedad puede estar plenamente al día en su registro y sin un solo dependiente: el registro acredita existencia jurídica, no nómina. Aquí la sociedad se mantiene al día precisamente porque está en proceso de división "
    "tras el divorcio de marzo de 2022, y cerrarla antes de concluir esa división causaría un daño patrimonial irreparable a las partes.",
    "El NIT figura SIN MOVIMIENTO, lo que significa que no emite facturas, no tiene actividad comercial y no tiene planillas. La CNS no ha aportado ninguna constancia del SIN, de la Gestora Pública ni del Ministerio de Trabajo "
    "que acredite un solo dependiente, aporte o planilla posterior a marzo de 2022. Se pide que sea la propia CNS la que pruebe lo contrario, porque ella afirma, y quien afirma debe probar.",
    "Respecto de los ambientes de Calle Colón N° 526, su partición y alquiler a terceros es una relación civil de arrendamiento, sin subordinación, sin horario, sin salario y sin dependencia. "
    "Quienes ocupan esos ambientes por su cuenta y riesgo no son dependientes de la sociedad. Confundir al inquilino con el trabajador es una presunción sin sustento que la CNS formuló sin identificar a nadie.",
])
CARGA_PRUEBA = ("CARGA DE LA PRUEBA Y VERDAD MATERIAL: LA CNS DEBE IDENTIFICAR A CADA TRABAJADOR", [
    "La Nota de Cargo N° 233-0011/2026 no se funda en hechos probados sino en una presunción de oficio. Sin embargo, la presunción solo opera cuando el empleador omite informar y existen indicios de actividad con dependientes. "
    "Aquí ocurre lo contrario: los indicios que existen, y que provienen de la propia CNS, apuntan a ausencia de dependientes desde marzo de 2022.",
    "Un título coactivo exige certeza, liquidez y exigibilidad. La obligación que se pretende cobrar no es cierta, porque no se sabe quiénes serían los trabajadores. No es líquida, porque la tabla de la liquidación contiene errores materiales "
    "y aritméticos que impiden determinar su monto: la fila «2032 NOVIEMBRE», que corresponde a un periodo inexistente; la cifra truncada «,74» en agosto de 2025; y la discrepancia de 409,38 UFV entre 14.366,62 y 13.957,24 UFV. "
    "Y no es exigible, porque comprende meses de febrero y marzo de 2026 que el AV 131/2026 declaró nulos por haberse obtenido durante la detención.",
    "El principio de verdad material impone al juez buscar la realidad por encima de la formalidad de una nota de cargo. La realidad documentada es que la propia CNS fecha la última cotización en marzo de 2022, que jamás exhibió planilla alguna en las "
    "citaciones, y que no identifica a un solo trabajador por nombre ni C.I. Dictar o mantener medidas sobre esa base sería convalidar una ficción.",
])
EXCEPCIONES = ("EXCEPCIONES QUE SE OPONEN, PUNTO POR PUNTO", [
    "1) IMPERSONERÍA: la CNS dirige la acción y las medidas contra una persona que no representa a la sociedad desde la Revocatoria N° 173/2022 y que la propia CNS sabe que no la representa, pues reconoce al Lic. Medrano en CR-312-114/26. "
    "2) FALTA DE LEGITIMACIÓN PASIVA: el empleador, si lo hubiera, sería VASER LIPO CENTER S.R.L. y no su socio, por el Art. 195 C.Com. y los AV 131/2026 y 223/2026. "
    "3) INEXISTENCIA DE LA OBLIGACIÓN: no hay trabajadores desde marzo de 2022, conforme al ERP de la CNS, y por tanto no hay aportes que cobrar. "
    "4) INHABILIDAD DEL TÍTULO: la Nota de Cargo carece de certeza, liquidez y exigibilidad por los errores y las contradicciones expuestos. "
    "5) PAGO Y COMPENSACIÓN: se acreditan Bs. 4.000 y Bs. 3.000 de 2022 reconocidos por la CNS, Bs. 15.000 aplicados en el NUREJ 10156331 y Bs. 10.000 depositados en el NUREJ 10140091. "
    "6) LITISPENDENCIA Y CONEXIDAD: existen dos coactivos paralelos de la misma CNS contra la misma sociedad en el Juzgado 3° (NUREJ 10140091 y 10156331) sobre los mismos hechos, lo que obliga a evitar resoluciones contradictorias y doble cobro.",
])
INCIDENTE = ("INCIDENTE DE NULIDAD: VICIOS, TRASCENDENCIA Y NO CONVALIDACIÓN", [
    "El Auto sin número de 26/11/2026 (ID 18610870) adolece de tres vicios de orden público. Primero, carece de numeración y registro en el Libro de Tomas de Razón (Art. 94.I Ley 025), lo que impide su existencia formal y su control. "
    "Segundo, es incongruente, porque concede medidas contra una persona natural que la propia demanda dice no perseguir. Tercero, desconoce los autos de vista firmes de la Sala Social 1ª (AV 131/2026 y 223/2026), lo que vulnera la jerarquía y el efecto vinculante de la alzada.",
    "La nulidad es trascendente porque causa indefensión material: se ordenan medidas sobre bienes y cuentas del Dr. Tapia sin que sea parte, sin que se le haya oído y sin que exista representación. "
    "Los vicios de orden público no precluyen y pueden alegarse en cualquier estado del proceso (Arts. 95, 105-106, 226.II y 253.II CPC; SCP 0450/2012). Esta parte no ha convalidado nada: comparece solo para denunciar, bajo reserva, y pide que se retrotraiga el proceso al momento anterior al vicio.",
    "Se solicita que, declarada la nulidad, se disponga el levantamiento inmediato de las medidas comunicadas a ASFI, Derechos Reales y Tránsito, y se libren los oficios correspondientes, porque cada día que permanecen causa un daño actual: el Dr. Tapia no puede operar sus cuentas ni trabajar.",
])
DETENCION = ("LA DETENCIÓN DE FEBRERO A MARZO DE 2026: TODO LO FIRMADO ES NULO Y NO PUEDE COBRARSE", [
    "Del 12/02/2026 al 05/03/2026 el Dr. Tapia estuvo privado de libertad en San Roque. El Auto de Vista Firme N° 131/2026 de 02/09/2026 (Considerando II inc. c) declaró nula de pleno derecho, por el Art. 477 CC, toda deuda, firma o compromiso obtenido en ese periodo. "
    "Lo que se firma bajo privación de libertad no puede reputarse voluntario y no genera obligación alguna.",
    "Pese a ello, la presente liquidación incluye febrero y marzo de 2026 y la CNS ha cobrado en otro expediente sumas extraídas durante la detención. Esta parte denuncia que cualquier documento, reconocimiento o pago atribuido a esas fechas es ilegal y debe tenerse por inexistente. "
    "Se reserva el derecho de pedir la restitución de lo pagado y de promover las acciones que correspondan contra quienes hubieran obtenido esas firmas.",
    "Los Bs. 15.000 pagados en San Roque se aplicaron al coactivo NUREJ 10156331, cuya deuda original era de Bs. 10.134,87; hay un exceso pendiente de restitución que debe imputarse, y los Bs. 10.000 depositados el 04/09/2026 en el NUREJ 10140091 deben computarse igualmente. "
    "Cobrar de nuevo, sin descontar nada, configura un enriquecimiento indebido.",
])
APREMIO = ("NO APREMIO, DERECHO AL TRABAJO Y ACCIÓN DE LIBERTAD", [
    "El Dr. Tapia ya fue privado de libertad una vez por una deuda de esta misma CNS, y ese hecho fue declarado ilegal en sus efectos por el AV 131/2026. Apremiarlo de nuevo, sin representación y sin ser parte, vulneraría el Art. 117 CPE y los autos de vista firmes. "
    "Además lo privaría de trabajar y de generar los recursos con los que se atiende cualquier obligación real (Art. 46 CPE). Un apremio corporal solo cabe contra el deudor legítimo con título cierto; aquí no se cumple ninguna de esas condiciones.",
    "Se reserva de manera expresa la Acción de Libertad (Art. 125 CPE) y las acciones constitucionales ante cualquier orden de apremio, aprehensión o arraigo, así como la denuncia ante el Consejo de la Magistratura si el auto impugnado, que carece de número, se mantiene.",
])
CONMINATORIA = ("CONMINATORIA DE EXHIBICIÓN, OFICIOS Y APERCIBIMIENTO", [
    "Por los Arts. 147, 150 y 157.III CPC (remisión del Art. 252 CPT) se pide conminar a la CNS a exhibir, en 48 horas: a) nombre completo y C.I. de cada trabajador supuestamente dependiente; b) aviso de afiliación; c) planillas de sueldos de todo el periodo reclamado; d) constancia de cada atención médica prestada; "
    "e) los originales de las capturas del ERP de fs. 009 y 011 del legajo CITE ARS-293/2026; y f) el cálculo detallado de la Tasa de Oficio con su fórmula.",
    "El apercibimiento es tener por inexistente la relación laboral y por no probada la obligación. Se pide además oficiar al SIN, a la Gestora Pública de la Seguridad Social y al Ministerio de Trabajo, para que informen si desde marzo de 2022 existió algún dependiente, aporte o planilla de VASER LIPO CENTER S.R.L.",
])
LEALTAD = ("LEALTAD PROCESAL Y COSTAS", [
    "La CNS contaba con la información de su propio ERP, con el conocimiento de los autos de vista que excluyen al Dr. Tapia y con el reconocimiento expreso del representante legal, y aun así formuló la demanda y pidió medidas contra la persona natural. Eso contradice el deber de lealtad y buena fe procesal. "
    "Corresponde imponer costas a la CNS y advertirle que persistir en cobrar a quien no es parte podrá dar lugar a las responsabilidades que la ley establece.",
])
_ORDEN = [ANTECEDENTES, FUNDAMENTOS, CUADRO, SOCIEDAD_DIVISION, CARGA_PRUEBA] + [(t, ps) for t, ps in C.SECCIONES[:0]]
_VIEJAS = C.SECCIONES
_t = {k[0][:6]: k for k in _VIEJAS}
_IMPERS, _IMPROC, _INCONG, _DETENC, _NOAP, _ABOG = _VIEJAS
_ORDEN = [ANTECEDENTES, FUNDAMENTOS, CUADRO, SOCIEDAD_DIVISION, _IMPERS, _IMPROC, CARGA_PRUEBA, _INCONG, EXCEPCIONES, INCIDENTE, DETENCION, APREMIO, CONMINATORIA, _ABOG, LEALTAD]
def _rom(n):
    r = ""
    for v, sym in ((10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")):
        while n >= v:
            r += sym; n -= v
    return r
C.SECCIONES = [(f"{_rom(i)}. " + _re.sub(r"^[IVX]+\. ", "", t), ps) for i, (t, ps) in enumerate(_ORDEN, start=1)]
_N = len(C.SECCIONES) + 1
C.PETITORIO.append("8. Tener por probados los antecedentes cronológicos y el cuadro de contradicciones, y condenar en costas a la CNS por la demanda temeraria contra persona que no es parte.")

if __name__ == "__main__":
    final = C.compilar()
    # DOCX editable
    try:
        from docx import Document
        from docx.shared import Pt
        d = Document()
        st = d.styles["Normal"]; st.font.name = "Arial"; st.font.size = Pt(13)
        d.add_paragraph("NUREJ: 10216050 | Exp. N° 03/26 — Coactivo Social C.N.S. c/ VASER LIPO CENTER S.R.L.").runs[0].bold = True
        d.add_paragraph("SEÑORA JUEZ DEL JUZGADO CUARTO DE PARTIDO DEL TRABAJO Y SEGURIDAD SOCIAL DE SUCRE").runs[0].bold = True
        d.add_paragraph(C.SUMA).runs[0].bold = True
        d.add_paragraph(C.EXORDIO)
        for t, ps in C.SECCIONES:
            d.add_paragraph(t).runs[0].bold = True
            for p in ps:
                d.add_paragraph(p)
        d.add_paragraph(f"{_rom(_N)}. PETITORIO CONCRETO").runs[0].bold = True
        for p in C.PETITORIO:
            d.add_paragraph(p)
        for a, b in C.OTROSIES:
            d.add_paragraph().add_run(a + " ").bold = True
            d.paragraphs[-1].add_run(b)
        d.add_paragraph("Será justicia. — Sucre, 04 de diciembre de 2026.")
        out = C.OUT / "MEMORIAL_CONTUNDENTE_10216050_EDITABLE.docx"
        d.save(str(out))
        import shutil
        shutil.copy2(out, C.M.ROJA_DIR / "ENVIAR_AL_JUZGADO_4_TRABAJO_10216050_MEMORIAL_CONTUNDENTE_EDITABLE.docx")
        print("DOCX:", out)
    except Exception as e:
        print("DOCX omitido:", e)
