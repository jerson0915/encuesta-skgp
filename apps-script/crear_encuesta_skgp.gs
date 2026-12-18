/**
 * ============================================================================
 *  ENCUESTA DE ACTUALIZACIÓN DE DATOS
 *  Funcionarios del Aeropuerto Juan Casiano Solís (SKGP) · Guapi, Cauca
 * ============================================================================
 *
 *  QUÉ HACE ESTE ARCHIVO
 *  ---------------------
 *  crearTodo()      Se ejecuta UNA SOLA VEZ. Crea:
 *                     1. El Google Form (con saltos de sección).
 *                     2. El Google Sheets ligado, con las hojas
 *                        Tablero, Base, Hijos y Respuestas.
 *                     3. El activador que llama a actualizarBase() con cada
 *                        respuesta nueva.
 *                   Al final escribe en el registro el ENLACE PARA LOS
 *                   FUNCIONARIOS.
 *
 *  actualizarBase() La llama el activador sola. Vuelve a armar Base e Hijos
 *                   leyendo TODAS las respuestas del formulario. Si un
 *                   funcionario respondió varias veces, se queda con la más
 *                   reciente (según el número de documento).
 *                   También se puede ejecutar a mano desde el editor.
 *
 *  verEnlaces()     Vuelve a mostrar los enlaces en el registro.
 *
 *  borrarPrueba()   Borra las respuestas de prueba (documento PRUEBA01) del
 *                   formulario y de la hoja Respuestas, y actualiza todo.
 *
 *  Las funciones que terminan en "_" son internas: no aparecen en el menú
 *  de ejecutar del editor.
 *
 *  SI HAY QUE REPETIR crearTodo
 *  ----------------------------
 *  crearTodo se niega a correr dos veces para no crear un segundo
 *  formulario. Para repetirlo: en el editor, Configuración del proyecto
 *  (rueda dentada) > Propiedades del script > borrar FORM_ID, SHEET_ID,
 *  IDS y ENLACE. Después, borrar en Drive el formulario y el Sheets viejos.
 * ============================================================================
 */


// ============================================================================
// SECCIÓN 1 · AJUSTES (se pueden cambiar ANTES de ejecutar crearTodo)
// ============================================================================

const TITULO_FORMULARIO = 'Actualización de datos · Funcionarios Aeropuerto Juan Casiano Solís (Guapi)';
const NOMBRE_LIBRO = 'Encuesta SKGP · Respuestas y tablero';

/**
 * Foto de portada (fachada del aeropuerto). Está en el repositorio de GitHub;
 * crearTodo la descarga y la pone arriba de todo en el formulario.
 * Si se deja vacío (''), el formulario sale sin foto.
 */
const URL_PORTADA = 'https://raw.githubusercontent.com/jerson0915/encuesta-skgp/main/portada.jpg';

/** Quién recibe y cuida los datos (sale en la autorización de la Ley 1581). */
const RESPONSABLE_DATOS = 'la administración del Aeropuerto Juan Casiano Solís de Guapi';

const TIPOS_DOCUMENTO = [
  'Cédula de ciudadanía',
  'Cédula de extranjería',
  'Pasaporte',
  'Permiso por Protección Temporal (PPT)'
];

/**
 * Empresas para elegir. El formulario agrega también la opción "Otra",
 * donde el funcionario escribe el nombre. Tener una lista evita que la
 * misma empresa aparezca escrita de cinco formas distintas en el tablero.
 */
const EMPRESAS = [
  'Aerocivil (Aeronáutica Civil)',
  'SATENA'
];

/** Municipios para elegir (también con opción "Otra"). */
const MUNICIPIOS = ['Guapi'];

/** Máximo de hijos que se pueden registrar (una sección por hijo). */
const MAX_HIJOS = 8;

/** Número de documento que se usa para las pruebas (lo borra borrarPrueba). */
const DOC_PRUEBA = 'PRUEBA01';

/** Respuestas de la autorización. */
const SI_AUTORIZO = 'Sí, autorizo';
const NO_AUTORIZO = 'No autorizo';

/** Nombres de las hojas del Sheets. */
const HOJA_TABLERO = 'Tablero';
const HOJA_BASE = 'Base';
const HOJA_HIJOS = 'Hijos';
const HOJA_RESPUESTAS = 'Respuestas';

/** Títulos de las preguntas que se usan en más de un lugar. */
const TITULO_DOCUMENTO = 'Número de documento';

const ENCABEZADOS_BASE = [
  'Documento',                // A
  'Tipo de documento',        // B
  'Nombres',                  // C
  'Apellidos',                // D
  'Fecha de nacimiento',      // E
  'Edad',                     // F  (fórmula: se calcula sola)
  'Cargo',                    // G
  'Empresa',                  // H
  'Años de servicio',         // I
  'Meses de servicio',        // J
  'Antigüedad total (años)',  // K
  '¿Tiene hijos?',            // L
  'Número de hijos',          // M
  'Barrio',                   // N
  'Dirección',                // O
  'Municipio',                // P
  'Autorización de datos',    // Q
  'Última respuesta',         // R
  'Veces que respondió'       // S
];

const ENCABEZADOS_HIJOS = [
  'Documento del funcionario', // A
  'Funcionario',               // B
  'Empresa',                   // C
  'Hijo n.º',                  // D
  'Edad',                      // E
  'Sexo',                      // F
  'Rango de edad'              // G
];


// ============================================================================
// SECCIÓN 2 · CREAR TODO (ejecutar UNA SOLA VEZ)
// ============================================================================

function crearTodo() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('FORM_ID')) {
    throw new Error(
      'crearTodo ya se ejecutó antes y no se repite para no crear un segundo formulario. ' +
      'Para ver los enlaces, ejecute verEnlaces. Para empezar de cero, lea las ' +
      'instrucciones del inicio de este archivo.'
    );
  }

  console.log('Paso 1 de 4: creando el formulario...');
  const form = FormApp.create(TITULO_FORMULARIO);
  // Se guarda de una vez: si algo falla más adelante, crearTodo no se repite solo.
  props.setProperty('FORM_ID', form.getId());
  configurarFormulario_(form);
  const ids = crearPreguntas_(form);
  props.setProperty('IDS', JSON.stringify(ids));

  console.log('Paso 2 de 4: creando el Sheets ligado...');
  const libro = SpreadsheetApp.create(NOMBRE_LIBRO);
  libro.setSpreadsheetTimeZone('America/Bogota');
  props.setProperty('SHEET_ID', libro.getId());
  form.setDestination(FormApp.DestinationType.SPREADSHEET, libro.getId());
  prepararHojas_(libro.getId());

  console.log('Paso 3 de 4: creando el activador...');
  ScriptApp.getProjectTriggers()
    .filter(function (t) { return t.getHandlerFunction() === 'actualizarBase'; })
    .forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('actualizarBase').forForm(form).onFormSubmit().create();

  console.log('Paso 4 de 4: publicando el formulario...');
  publicarFormulario_(form);

  console.log('¡Listo! Todo quedó creado.');
  verEnlaces();
}


// ============================================================================
// SECCIÓN 3 · EL FORMULARIO
// ============================================================================

/** Ajustes generales: sin correo, sin iniciar sesión, con barra de progreso. */
function configurarFormulario_(form) {
  form.setDescription(
    'Querido funcionario: con esta encuesta actualizamos los datos del personal que ' +
    'trabaja en el Aeropuerto Juan Casiano Solís, sin importar la empresa. ' +
    'Toma unos 3 minutos. Si se equivoca, puede volver a responder: se guarda ' +
    'su respuesta más reciente.'
  );
  form.setCollectEmail(false);
  form.setAllowResponseEdits(false);
  form.setShowLinkToRespondAgain(false);
  form.setProgressBar(true);
  form.setConfirmationMessage('¡Gracias! Sus datos quedaron actualizados.');

  // Que cualquiera con el enlace pueda responder, sin cuenta de Google.
  // En cuentas Gmail normales este ajuste no existe y Google lanza un error:
  // por eso va dentro de try (en esas cuentas ya viene abierto).
  try {
    form.setRequireLogin(false);
  } catch (err) {
    console.log('Aviso: setRequireLogin no aplica en esta cuenta (es normal en Gmail).');
  }
}

/**
 * Crea las preguntas en orden y después arma los saltos de sección.
 * Devuelve los ID de las preguntas, que actualizarBase usa para leer
 * las respuestas sin depender de los títulos.
 *
 * Orden de las secciones:
 *   0. Autorización (Ley 1581). "No autorizo" envía el formulario de una vez.
 *   1. Datos personales.
 *   2. Datos laborales.
 *   3. Familia: ¿tiene hijos? (No → salta a Residencia).
 *   4. Número de hijos (1 a 8): salta a la primera sección de hijo que toca.
 *   5. Ocho secciones de hijo, de la "faltan 8" a la "falta 1".
 *      Quien tiene 3 hijos entra en "faltan 3" y recorre 3, 2 y 1.
 *   6. Residencia.
 */
function crearPreguntas_(form) {
  const ids = {};

  // --- Portada: la foto del aeropuerto, arriba de todo -----------------------
  agregarPortada_(form);

  // --- 0. Autorización ------------------------------------------------------
  const autoriza = form.addMultipleChoiceItem()
    .setTitle('Autorización para el tratamiento de datos personales')
    .setHelpText(textoAutorizacion_())
    .setRequired(true);
  ids.autoriza = autoriza.getId();

  // --- 1. Datos personales --------------------------------------------------
  form.addPageBreakItem().setTitle('Datos personales');

  ids.nombres = form.addTextItem().setTitle('Nombres').setRequired(true).getId();
  ids.apellidos = form.addTextItem().setTitle('Apellidos').setRequired(true).getId();

  ids.tipoDoc = form.addListItem()
    .setTitle('Tipo de documento')
    .setChoiceValues(TIPOS_DOCUMENTO)
    .setRequired(true)
    .getId();

  ids.documento = form.addTextItem()
    .setTitle(TITULO_DOCUMENTO)
    .setHelpText('Escríbalo sin puntos ni espacios.')
    .setRequired(true)
    .setValidation(FormApp.createTextValidation()
      .setHelpText('Escriba solo números y letras, sin puntos ni espacios (de 4 a 15 caracteres).')
      .requireTextMatchesPattern('[0-9A-Za-z]{4,15}')
      .build())
    .getId();

  ids.nacimiento = form.addDateItem()
    .setTitle('Fecha de nacimiento')
    .setHelpText('La edad se calcula sola.')
    .setIncludesYear(true)
    .setRequired(true)
    .getId();

  // --- 2. Datos laborales ---------------------------------------------------
  form.addPageBreakItem().setTitle('Datos laborales');

  ids.cargo = form.addTextItem().setTitle('Cargo').setRequired(true).getId();

  if (EMPRESAS.length > 0) {
    ids.empresa = form.addMultipleChoiceItem()
      .setTitle('Empresa para la que trabaja')
      .setHelpText('Si no aparece, elija "Otro" y escriba el nombre.')
      .setChoiceValues(EMPRESAS)
      .showOtherOption(true)
      .setRequired(true)
      .getId();
  } else {
    ids.empresa = form.addTextItem().setTitle('Empresa para la que trabaja').setRequired(true).getId();
  }

  ids.anios = form.addTextItem()
    .setTitle('Tiempo de servicio en el aeropuerto: años')
    .setHelpText('Solo el número. Si lleva menos de un año, escriba 0.')
    .setRequired(true)
    .setValidation(FormApp.createTextValidation()
      .setHelpText('Escriba un número entero de 0 a 99.')
      .requireTextMatchesPattern('[0-9]{1,2}')
      .build())
    .getId();

  ids.meses = form.addTextItem()
    .setTitle('Tiempo de servicio en el aeropuerto: meses')
    .setHelpText('Los meses que pasan de los años completos (de 0 a 11).')
    .setRequired(true)
    .setValidation(FormApp.createTextValidation()
      .setHelpText('Escriba un número de 0 a 11.')
      .requireTextMatchesPattern('[0-9]|1[01]')
      .build())
    .getId();

  // --- 3. Familia -----------------------------------------------------------
  form.addPageBreakItem().setTitle('Familia');
  const tieneHijos = form.addMultipleChoiceItem()
    .setTitle('¿Tiene hijos?')
    .setRequired(true);
  ids.tieneHijos = tieneHijos.getId();

  // --- 4. Número de hijos ---------------------------------------------------
  const paginaNumero = form.addPageBreakItem()
    .setTitle('Número de hijos')
    .setHelpText('Enseguida le pediremos la edad y el sexo de cada uno.');
  const numHijos = form.addListItem()
    .setTitle('¿Cuántos hijos tiene?')
    .setHelpText('Si tiene más de ' + MAX_HIJOS + ', elija ' + MAX_HIJOS + ' y registre a los menores.')
    .setRequired(true);
  ids.numHijos = numHijos.getId();

  // --- 5. Una sección por hijo (de "faltan 8" a "falta 1") -----------------
  const paginasHijo = {};   // paginasHijo[3] = sección "faltan 3"
  ids.hijos = [];
  for (let p = MAX_HIJOS; p >= 1; p--) {
    paginasHijo[p] = form.addPageBreakItem()
      .setTitle(p === 1 ? 'Datos de un hijo o hija (es el último)' : 'Datos de un hijo o hija (faltan ' + p + ')')
      .setHelpText('Puede empezar por el mayor. Escriba un hijo o hija por sección.');

    const edad = form.addTextItem()
      .setTitle('Edad del hijo o hija (años cumplidos)')
      .setHelpText('Si tiene menos de un año, escriba 0.')
      .setRequired(true)
      .setValidation(FormApp.createTextValidation()
        .setHelpText('Escriba un número entero de 0 a 99.')
        .requireTextMatchesPattern('[0-9]{1,2}')
        .build());

    const sexo = form.addMultipleChoiceItem()
      .setTitle('Sexo del hijo o hija')
      .setChoiceValues(['Femenino', 'Masculino'])
      .setRequired(true);

    ids.hijos.push({ edad: edad.getId(), sexo: sexo.getId() });
  }

  // --- 6. Residencia --------------------------------------------------------
  const paginaResidencia = form.addPageBreakItem().setTitle('Lugar de residencia');

  ids.barrio = form.addTextItem().setTitle('Barrio o vereda').setRequired(true).getId();
  ids.direccion = form.addTextItem().setTitle('Dirección').setRequired(true).getId();
  ids.municipio = form.addMultipleChoiceItem()
    .setTitle('Municipio donde vive')
    .setChoiceValues(MUNICIPIOS)
    .showOtherOption(true)
    .setRequired(true)
    .getId();

  // --- Saltos de sección (se arman al final, cuando ya existen las secciones)
  autoriza.setChoices([
    autoriza.createChoice(SI_AUTORIZO, FormApp.PageNavigationType.CONTINUE),
    autoriza.createChoice(NO_AUTORIZO, FormApp.PageNavigationType.SUBMIT)
  ]);

  tieneHijos.setChoices([
    tieneHijos.createChoice('Sí', paginaNumero),
    tieneHijos.createChoice('No', paginaResidencia)
  ]);

  const opciones = [];
  for (let n = 1; n <= MAX_HIJOS; n++) {
    opciones.push(numHijos.createChoice(String(n), paginasHijo[n]));
  }
  numHijos.setChoices(opciones);
  // La sección "falta 1" sigue sola a Residencia porque está justo antes.

  return ids;
}

/**
 * Apps Script no puede cambiar la imagen de encabezado del tema del
 * formulario (eso solo se hace a mano en "Personalizar tema"). Por eso la
 * foto se agrega como el primer elemento del formulario.
 * Si la descarga falla, el formulario se crea igual, sin foto.
 */
function agregarPortada_(form) {
  if (!URL_PORTADA) return;
  try {
    const foto = UrlFetchApp.fetch(URL_PORTADA).getBlob().setName('portada.jpg');
    form.addImageItem()
      .setImage(foto)
      .setTitle('Aeropuerto Juan Casiano Solís · Guapi')
      .setAlignment(FormApp.Alignment.CENTER);
  } catch (err) {
    console.log('Aviso: no se pudo poner la foto de portada (' + err.message + '). Sigo sin ella.');
  }
}

function textoAutorizacion_() {
  return 'En cumplimiento de la Ley 1581 de 2012 y el Decreto 1377 de 2013, autorizo de ' +
    'manera previa, expresa e informada a ' + RESPONSABLE_DATOS + ' para recolectar, ' +
    'guardar y usar mis datos personales, y la edad y el sexo de mis hijos, con el único fin ' +
    'de actualizar la base de datos del personal del aeropuerto y planear actividades de ' +
    'bienestar. Los datos de menores de edad se tratarán respetando su interés superior. ' +
    'Sé que puedo conocer, actualizar, corregir y pedir que se borren mis datos, y que ' +
    'no estoy obligado a responder preguntas sobre datos sensibles o de menores de edad. ' +
    'Si elige "' + NO_AUTORIZO + '", el formulario termina y no se guarda ningún dato suyo.';
}

/**
 * Deja el formulario abierto a respuestas. Google agregó hace poco el estado
 * "publicado": si este Apps Script ya lo tiene, se publica; si no, no pasa nada.
 */
function publicarFormulario_(form) {
  form.setAcceptingResponses(true);
  try {
    if (typeof form.setPublished === 'function') form.setPublished(true);
  } catch (err) {
    console.log('Aviso: no se pudo marcar como publicado (' + err.message + '). ' +
      'Si el enlace no abre, en el formulario pulse "Publicar".');
  }
}


// ============================================================================
// SECCIÓN 4 · EL SHEETS (hojas, encabezados y tablero)
// ============================================================================

function prepararHojas_(libroId) {
  const hojaRespuestas = esperarHojaDeRespuestas_(libroId);
  const libro = SpreadsheetApp.openById(libroId);
  hojaRespuestas.setName(HOJA_RESPUESTAS);

  // La hoja vacía que trae todo Sheets nuevo se convierte en Base.
  const base = libro.getSheets().filter(function (h) { return !h.getFormUrl(); })[0]
    || libro.insertSheet();
  base.setName(HOJA_BASE);
  prepararTabla_(base, ENCABEZADOS_BASE);
  base.getRange('E2:E').setNumberFormat('dd/mm/yyyy');
  base.getRange('R2:R').setNumberFormat('dd/mm/yyyy hh:mm');
  base.getRange('K2:K').setNumberFormat('0.0');

  const hijos = libro.insertSheet(HOJA_HIJOS);
  prepararTabla_(hijos, ENCABEZADOS_HIJOS);

  const tablero = libro.insertSheet(HOJA_TABLERO);
  construirTablero_(tablero);

  // Orden de las pestañas: Tablero, Base, Hijos, Respuestas.
  [tablero, base, hijos, hojaRespuestas].forEach(function (h, i) {
    libro.setActiveSheet(h);
    libro.moveActiveSheet(i + 1);
  });
  libro.setActiveSheet(tablero);
}

/** Después de ligar el formulario, Google tarda unos segundos en crear la hoja. */
function esperarHojaDeRespuestas_(libroId) {
  for (let intento = 0; intento < 15; intento++) {
    SpreadsheetApp.flush();
    const hoja = SpreadsheetApp.openById(libroId).getSheets()
      .filter(function (h) { return !!h.getFormUrl(); })[0];
    if (hoja) return hoja;
    Utilities.sleep(2000);
  }
  throw new Error('Google no creó la hoja de respuestas a tiempo. Escríbale a quien le ayuda con el script.');
}

function prepararTabla_(hoja, encabezados) {
  hoja.getRange(1, 1, 1, encabezados.length)
    .setValues([encabezados])
    .setFontWeight('bold')
    .setBackground('#0b3d6e')
    .setFontColor('#ffffff')
    .setWrap(true);
  hoja.setFrozenRows(1);
  // El documento como texto: así "0123" no pierde el cero.
  hoja.getRange('A2:A').setNumberFormat('@');
  hoja.setColumnWidths(1, encabezados.length, 140);
}

/**
 * El tablero solo tiene fórmulas que leen Base e Hijos, así que se
 * actualiza solo cada vez que actualizarBase reescribe esas hojas.
 */
function construirTablero_(hoja) {
  hoja.setColumnWidth(1, 260);
  hoja.setColumnWidth(2, 120);
  hoja.getRange('A1').setValue('Tablero · Actualización de datos SKGP')
    .setFontSize(16).setFontWeight('bold').setFontColor('#0b3d6e');

  // --- Indicadores ---------------------------------------------------------
  const indicadores = [
    ['Última respuesta', '=IFERROR(IF(MAX(Base!R2:R)=0,"-",MAX(Base!R2:R)),"-")'],
    ['Funcionarios registrados', '=COUNTA(Base!A2:A)'],
    ['Funcionarios con hijos', '=COUNTIF(Base!L2:L,"Sí")'],
    ['Hijos registrados', '=COUNTA(Hijos!A2:A)'],
    ['Edad promedio de los funcionarios', '=IFERROR(ROUND(AVERAGE(Base!F2:F),1),"-")'],
    ['Antigüedad promedio (años)', '=IFERROR(ROUND(AVERAGE(Base!K2:K),1),"-")'],
    ['Promedio de hijos (de quienes tienen)', '=IFERROR(ROUND(AVERAGEIF(Base!M2:M,">0"),1),"-")']
  ];
  hoja.getRange(3, 1, indicadores.length, 1)
    .setValues(indicadores.map(function (f) { return [f[0]]; }))
    .setFontWeight('bold');
  hoja.getRange(3, 2, indicadores.length, 1)
    .setFormulas(indicadores.map(function (f) { return [f[1]]; }))
    .setHorizontalAlignment('right');
  hoja.getRange('B3').setNumberFormat('dd/mm/yyyy hh:mm');

  // --- Bloques con tabla (columnas A y B) y gráfica a la derecha ------------
  // Cada bloque ocupa 17 filas para que las gráficas no se monten.
  let fila = 12;

  bloqueQuery_(hoja, fila, 'Funcionarios por empresa',
    '=IFERROR(QUERY(Base!A2:S,"select H, count(A) where A is not null group by H ' +
    'order by count(A) desc label H \'Empresa\', count(A) \'Funcionarios\'",0),"Sin datos aún")',
    Charts.ChartType.PIE);
  fila += 17;

  bloqueConteo_(hoja, fila, 'Funcionarios por edad', ['Rango de edad', 'Funcionarios'], [
    ['Menos de 25', '=COUNTIFS(Base!F2:F,"<25")'],
    ['25 a 34', '=COUNTIFS(Base!F2:F,">=25",Base!F2:F,"<=34")'],
    ['35 a 44', '=COUNTIFS(Base!F2:F,">=35",Base!F2:F,"<=44")'],
    ['45 a 54', '=COUNTIFS(Base!F2:F,">=45",Base!F2:F,"<=54")'],
    ['55 o más', '=COUNTIFS(Base!F2:F,">=55")']
  ], Charts.ChartType.COLUMN);
  fila += 17;

  bloqueConteo_(hoja, fila, 'Antigüedad en el aeropuerto', ['Tiempo de servicio', 'Funcionarios'], [
    ['Menos de 1 año', '=COUNTIFS(Base!K2:K,"<1")'],
    ['1 a 4 años', '=COUNTIFS(Base!K2:K,">=1",Base!K2:K,"<5")'],
    ['5 a 9 años', '=COUNTIFS(Base!K2:K,">=5",Base!K2:K,"<10")'],
    ['10 a 19 años', '=COUNTIFS(Base!K2:K,">=10",Base!K2:K,"<20")'],
    ['20 años o más', '=COUNTIFS(Base!K2:K,">=20")']
  ], Charts.ChartType.COLUMN);
  fila += 17;

  bloqueConteo_(hoja, fila, 'Hijos por sexo', ['Sexo', 'Hijos'], [
    ['Femenino', '=COUNTIF(Hijos!F2:F,"Femenino")'],
    ['Masculino', '=COUNTIF(Hijos!F2:F,"Masculino")']
  ], Charts.ChartType.PIE);
  fila += 17;

  bloqueConteo_(hoja, fila, 'Hijos por edad', ['Rango de edad', 'Hijos'], [
    ['0 a 5 años', '=COUNTIFS(Hijos!E2:E,">=0",Hijos!E2:E,"<=5")'],
    ['6 a 11 años', '=COUNTIFS(Hijos!E2:E,">=6",Hijos!E2:E,"<=11")'],
    ['12 a 17 años', '=COUNTIFS(Hijos!E2:E,">=12",Hijos!E2:E,"<=17")'],
    ['18 años o más', '=COUNTIFS(Hijos!E2:E,">=18")']
  ], Charts.ChartType.COLUMN);
  fila += 17;

  bloqueQuery_(hoja, fila, 'Funcionarios por municipio',
    '=IFERROR(QUERY(Base!A2:S,"select P, count(A) where A is not null group by P ' +
    'order by count(A) desc label P \'Municipio\', count(A) \'Funcionarios\'",0),"Sin datos aún")',
    Charts.ChartType.BAR);
}

/** Bloque con una fórmula QUERY (filas variables, hasta 15). */
function bloqueQuery_(hoja, fila, titulo, formula, tipoGrafica) {
  hoja.getRange(fila, 1).setValue(titulo).setFontWeight('bold').setFontColor('#0b3d6e');
  hoja.getRange(fila + 1, 1).setFormula(formula);
  graficar_(hoja, hoja.getRange(fila + 1, 1, 16, 2), titulo, fila, tipoGrafica);
}

/** Bloque con filas fijas: [etiqueta, fórmula]. */
function bloqueConteo_(hoja, fila, titulo, encabezados, filas, tipoGrafica) {
  hoja.getRange(fila, 1).setValue(titulo).setFontWeight('bold').setFontColor('#0b3d6e');
  hoja.getRange(fila + 1, 1, 1, 2).setValues([encabezados]).setFontWeight('bold');
  hoja.getRange(fila + 2, 1, filas.length, 1).setValues(filas.map(function (f) { return [f[0]]; }));
  hoja.getRange(fila + 2, 2, filas.length, 1).setFormulas(filas.map(function (f) { return [f[1]]; }));
  graficar_(hoja, hoja.getRange(fila + 1, 1, filas.length + 1, 2), titulo, fila, tipoGrafica);
}

function graficar_(hoja, rango, titulo, fila, tipo) {
  const grafica = hoja.newChart()
    .setChartType(tipo)
    .addRange(rango)
    .setPosition(fila, 4, 0, 0)
    .setOption('title', titulo)
    .setOption('width', 520)
    .setOption('height', 300)
    .setOption('legend', { position: tipo === Charts.ChartType.PIE ? 'right' : 'none' })
    .setOption('colors', ['#0b3d6e', '#e07b24', '#2a9d8f', '#8a5cc2', '#d64550', '#6b8e23'])
    .build();
  hoja.insertChart(grafica);
}


// ============================================================================
// SECCIÓN 5 · ACTUALIZAR BASE E HIJOS (lo llama el activador)
// ============================================================================

/**
 * Vuelve a armar Base e Hijos con TODAS las respuestas del formulario.
 * Se puede ejecutar a mano en cualquier momento: no duplica nada.
 */
function actualizarBase(e) {
  const candado = LockService.getScriptLock();
  candado.waitLock(30000);   // si llegan dos respuestas a la vez, una espera
  try {
    reconstruir_();
  } finally {
    candado.releaseLock();
  }
}

function reconstruir_() {
  const cfg = leerConfiguracion_();
  const form = FormApp.openById(cfg.formId);
  const libro = SpreadsheetApp.openById(cfg.sheetId);
  const mapa = mapaDePreguntas_(cfg.ids);

  // Una entrada por documento; gana la respuesta más reciente.
  const porDocumento = {};
  let descartadas = 0;
  form.getResponses().forEach(function (respuesta) {
    const datos = leerRespuesta_(respuesta, mapa);
    if (!datos) { descartadas++; return; }
    const anterior = porDocumento[datos.documento];
    datos.veces = (anterior ? anterior.veces : 0) + 1;
    if (!anterior || datos.fecha >= anterior.fecha) {
      porDocumento[datos.documento] = datos;
    } else {
      anterior.veces = datos.veces;
    }
  });

  const funcionarios = Object.keys(porDocumento).map(function (k) { return porDocumento[k]; })
    .sort(function (a, b) {
      return (a.apellidos + ' ' + a.nombres).localeCompare(b.apellidos + ' ' + b.nombres, 'es');
    });

  const filasBase = funcionarios.map(function (f) {
    return [
      f.documento, f.tipoDoc, f.nombres, f.apellidos, f.nacimiento || '',
      '',  // Edad: la pone la fórmula
      f.cargo, f.empresa, f.anios, f.meses,
      Math.round((f.anios + f.meses / 12) * 100) / 100,
      f.hijos.length > 0 ? 'Sí' : 'No', f.hijos.length,
      f.barrio, f.direccion, f.municipio, f.autoriza, f.fecha, f.veces
    ];
  });

  const filasHijos = [];
  funcionarios.forEach(function (f) {
    f.hijos.forEach(function (h, i) {
      filasHijos.push([
        f.documento, f.nombres + ' ' + f.apellidos, f.empresa,
        i + 1, h.edad, h.sexo, rangoEdadHijo_(h.edad)
      ]);
    });
  });

  const base = libro.getSheetByName(HOJA_BASE);
  escribirFilas_(base, filasBase, ENCABEZADOS_BASE.length);
  if (filasBase.length > 0) {
    // Edad = años cumplidos entre la fecha de nacimiento (columna E) y hoy.
    base.getRange(2, 6, filasBase.length, 1)
      .setFormulaR1C1('=IFERROR(IF(R[0]C[-1]="","",DATEDIF(R[0]C[-1],TODAY(),"Y")),"")');
  }
  escribirFilas_(libro.getSheetByName(HOJA_HIJOS), filasHijos, ENCABEZADOS_HIJOS.length);

  console.log('Base: ' + filasBase.length + ' funcionarios. Hijos: ' + filasHijos.length +
    '. Respuestas sin autorización o sin documento: ' + descartadas + '.');
}

/** Pasa de "ID de pregunta" a "qué dato es". */
function mapaDePreguntas_(ids) {
  const mapa = {};
  Object.keys(ids).forEach(function (clave) {
    if (clave !== 'hijos') mapa[ids[clave]] = { campo: clave };
  });
  ids.hijos.forEach(function (h, posicion) {
    mapa[h.edad] = { campo: 'hijoEdad', posicion: posicion };
    mapa[h.sexo] = { campo: 'hijoSexo', posicion: posicion };
  });
  return mapa;
}

/** Convierte una respuesta del formulario en un objeto. Devuelve null si no sirve. */
function leerRespuesta_(respuesta, mapa) {
  const v = {};
  const ranuras = {};   // posición de la sección de hijo → {edad, sexo}

  respuesta.getItemResponses().forEach(function (ir) {
    const info = mapa[ir.getItem().getId()];
    if (!info) return;
    const valor = ir.getResponse();
    if (info.campo === 'hijoEdad' || info.campo === 'hijoSexo') {
      const r = ranuras[info.posicion] || (ranuras[info.posicion] = {});
      if (info.campo === 'hijoEdad') r.edad = parseInt(valor, 10);
      else r.sexo = String(valor);
    } else {
      v[info.campo] = valor;
    }
  });

  if (v.autoriza !== SI_AUTORIZO) return null;
  const documento = normalizarDocumento_(v.documento);
  if (!documento) return null;

  // Las secciones de hijo salen en el orden del formulario, que es el orden
  // en que el funcionario las llenó: la primera que llenó es el hijo 1.
  const hijos = Object.keys(ranuras)
    .map(Number)
    .sort(function (a, b) { return a - b; })
    .map(function (k) { return ranuras[k]; })
    .filter(function (h) { return !isNaN(h.edad) || h.sexo; })
    .map(function (h) { return { edad: isNaN(h.edad) ? '' : h.edad, sexo: h.sexo || '' }; });

  return {
    documento: documento,
    tipoDoc: limpiar_(v.tipoDoc),
    nombres: tipoTitulo_(v.nombres),
    apellidos: tipoTitulo_(v.apellidos),
    nacimiento: fechaDesdeFormulario_(v.nacimiento),
    cargo: tipoTitulo_(v.cargo),
    empresa: limpiar_(v.empresa),
    anios: parseInt(v.anios, 10) || 0,
    meses: parseInt(v.meses, 10) || 0,
    hijos: v.tieneHijos === 'Sí' ? hijos : [],
    barrio: tipoTitulo_(v.barrio),
    direccion: limpiar_(v.direccion),
    municipio: tipoTitulo_(v.municipio),
    autoriza: v.autoriza,
    fecha: respuesta.getTimestamp()
  };
}

function escribirFilas_(hoja, filas, columnas) {
  const ultima = hoja.getLastRow();
  if (ultima > 1) hoja.getRange(2, 1, ultima - 1, columnas).clearContent();
  if (filas.length > 0) hoja.getRange(2, 1, filas.length, columnas).setValues(filas);
}


// ============================================================================
// SECCIÓN 6 · AYUDAS: ENLACES Y RESPUESTAS DE PRUEBA
// ============================================================================

/** Muestra los enlaces en el registro de ejecución. */
function verEnlaces() {
  const cfg = leerConfiguracion_();
  const form = FormApp.openById(cfg.formId);
  const publico = form.getPublishedUrl();
  let corto = publico;
  try { corto = form.shortenFormUrl(publico); } catch (err) { /* se usa el largo */ }
  PropertiesService.getScriptProperties().setProperty('ENLACE', corto);

  console.log('==============================================================');
  console.log('ENLACE PARA LOS FUNCIONARIOS (este es el que se envía):');
  console.log(corto);
  console.log('==============================================================');
  console.log('Para editar el formulario (solo usted): ' + form.getEditUrl());
  console.log('Sheets con Tablero, Base e Hijos: ' + SpreadsheetApp.openById(cfg.sheetId).getUrl());
}

/**
 * Borra las respuestas cuyo número de documento es PRUEBA01:
 * del formulario, de la hoja Respuestas, y luego actualiza Base e Hijos.
 */
function borrarPrueba() {
  const cfg = leerConfiguracion_();
  const form = FormApp.openById(cfg.formId);

  let enFormulario = 0;
  form.getResponses().forEach(function (r) {
    const doc = r.getItemResponses()
      .filter(function (ir) { return ir.getItem().getId() === cfg.ids.documento; })
      .map(function (ir) { return normalizarDocumento_(ir.getResponse()); })[0];
    if (doc === DOC_PRUEBA) {
      form.deleteResponse(r.getId());
      enFormulario++;
    }
  });

  let enHoja = 0;
  const hoja = SpreadsheetApp.openById(cfg.sheetId).getSheetByName(HOJA_RESPUESTAS);
  if (hoja && hoja.getLastRow() > 1) {
    const datos = hoja.getDataRange().getValues();
    const col = datos[0].indexOf(TITULO_DOCUMENTO);
    if (col >= 0) {
      for (let i = datos.length - 1; i >= 1; i--) {   // de abajo hacia arriba
        if (normalizarDocumento_(datos[i][col]) === DOC_PRUEBA) {
          hoja.deleteRow(i + 1);
          enHoja++;
        }
      }
    }
  }

  console.log('Borradas: ' + enFormulario + ' en el formulario y ' + enHoja + ' en la hoja Respuestas.');
  actualizarBase();
}


// ============================================================================
// SECCIÓN 7 · FUNCIONES PEQUEÑAS DE APOYO
// ============================================================================

function leerConfiguracion_() {
  const props = PropertiesService.getScriptProperties();
  const formId = props.getProperty('FORM_ID');
  const sheetId = props.getProperty('SHEET_ID');
  const ids = props.getProperty('IDS');
  if (!formId || !sheetId || !ids) {
    throw new Error('Todavía no se ha ejecutado crearTodo (o no terminó bien).');
  }
  return { formId: formId, sheetId: sheetId, ids: JSON.parse(ids) };
}

/** "1.234.567 " → "1234567"; letras en mayúscula. */
function normalizarDocumento_(valor) {
  return String(valor == null ? '' : valor).replace(/[^0-9A-Za-z]/g, '').toUpperCase();
}

function limpiar_(valor) {
  return String(valor == null ? '' : valor).replace(/\s+/g, ' ').trim();
}

/**
 * "  maría  JOSÉ DE LA cruz " → "María José de la Cruz"
 * (para que el tablero agrupe bien aunque cada quien escriba distinto).
 */
function tipoTitulo_(valor) {
  const menores = ['de', 'del', 'la', 'las', 'los', 'el', 'y', 'e', 'en'];
  return limpiar_(valor).toLowerCase().split(' ').map(function (palabra, i) {
    if (i > 0 && menores.indexOf(palabra) >= 0) return palabra;
    return palabra.replace(/(^|-)(\S)/g, function (_, sep, letra) { return sep + letra.toUpperCase(); });
  }).join(' ');
}

/** El formulario entrega la fecha como "AAAA-MM-DD". */
function fechaDesdeFormulario_(texto) {
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(texto || ''));
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : null;
}

function rangoEdadHijo_(edad) {
  if (edad === '' || isNaN(edad)) return '';
  if (edad <= 5) return '0 a 5 años';
  if (edad <= 11) return '6 a 11 años';
  if (edad <= 17) return '12 a 17 años';
  return '18 años o más';
}
