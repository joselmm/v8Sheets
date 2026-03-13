const {
  convertirDataArrayAObjeto,
  convertirDisplayDataArrayAObjeto,
  convertirFormulasArrayAObjeto
} = require('../utils/converters');
// Almacén de memoria para todas las SS procesadas
const cacheGlobalSS = {};

// Regex para detectar fechas ISO (necesario para ADD/UPDATE)
const dateRegex = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}/;

/**
 * Reemplaza a verficarQueHayDatosEnLaHoja y verificarParametrosExisten de GAS
 */
async function validarYObtenerInfoHoja(queryParameters, sheetsAPI) {
  const { spreadSheetId, sheetId, sheetIdType } = queryParameters;
  try {
    const res = await sheetsAPI.spreadsheets.get({ spreadsheetId: spreadSheetId });
    const sheets = res.data.sheets;
    let targetSheet = sheets.find(s =>
      sheetIdType === "name" ? s.properties.title === sheetId : s.properties.sheetId === Number(sheetId)
    );

    if (!targetSheet) throw new Error(`Hoja '${sheetId}' no encontrada.`);
    return targetSheet.properties.title;
  } catch (err) {
    throw new Error("Error accediendo al Spreadsheet: " + err.message);
  }
}

/**
 * Obtiene múltiples hojas en paralelo
 */
async function obtenerMultiplesHojas(queryParameters, sheetsAPI) {
  const listaHojas = queryParameters.sheetsId.split(',').map(h => h.trim());
  const spreadsheetId = queryParameters.spreadSheetId;

  const response = await sheetsAPI.spreadsheets.get({
    spreadsheetId,
    ranges: listaHojas,
    includeGridData: true
  });

  const sheetsData = response.data.sheets.map((sheet) => {
    const sheetName = sheet.properties.title;
    const gridData = sheet.data[0].rowData || [];
    const { dataArray, dataDisplayArray, dataFormulasArray, formats } = extraerArraysDesdeGridData(gridData);
    const headers = dataArray[0] || [];

    return {
      sheetId: sheetName,
      data: convertirDataArrayAObjeto(dataArray, formats),
      dataDisplay: convertirDisplayDataArrayAObjeto(dataDisplayArray),
      formulas: convertirFormulasArrayAObjeto(headers, dataFormulasArray, 1)
    };
  });

  return { sheetsData };
}


/**
 * EJECUTAR ACTION (CORREGIDA: Recibe driveAPI e invalida cache)
 */
async function ejecutarAction(cuerpoSolicitud, sheetsAPI, driveAPI) {
  const spreadsheetId = cuerpoSolicitud.queryParameters.spreadSheetId;
  const action = cuerpoSolicitud.action;

  // 1. Obtenemos datos (Pasando driveAPI)
  const infoInicial = await obtenerArraysDeHoja(cuerpoSolicitud.queryParameters, sheetsAPI, driveAPI);

  // ... (Aquí extraes headersArray, dataArray, etc., igual que en tu código) ...
  const { sheetName, headersArray, dataArray, dataDisplayArray, dataFormulasArray, firstRowRangeFormat } = infoInicial;
  let dataObject = convertirDataArrayAObjeto(dataArray, firstRowRangeFormat);
  let dataDisplayObject = convertirDisplayDataArrayAObjeto(dataDisplayArray);
  let formulasObjectArray = convertirFormulasArrayAObjeto(headersArray, dataFormulasArray, 1);

  // ... (Tu lógica de switch action ADD, UPDATE, DELETE igual) ...

  // --- PUNTO CLAVE: INVALIDAR CACHE ---
  if (action !== "GET_IF") {
    console.log(`🧹 Invalidando cache por escritura en: ${spreadsheetId}`);
    delete cacheGlobalSS[spreadsheetId];
  }

  // 2. Volver a leer (Pasando driveAPI)
  console.log(`Re-leyendo hoja ${sheetName} tras acción ${action}...`);
  return await devolverTodosLosDatos(cuerpoSolicitud.queryParameters, sheetsAPI, driveAPI);
}


// Función auxiliar para no repetir la lógica de limpieza de celdas
function extraerArraysDesdeGridData(gridData, queryParameters = {}) {
  let dataArray = [], dataDisplayArray = [], dataFormulasArray = [], formats = [];

  const includeDisplay = queryParameters.includeDisplay === 'true';
  const includeFormulas = queryParameters.includeFormulas === 'true';

  gridData.forEach((row, rowIndex) => {
    let rV = [], rD = [], rF = [];
    (row.values || []).forEach((cell) => {
      let val = cell.effectiveValue?.stringValue ?? cell.effectiveValue?.numberValue ?? cell.effectiveValue?.boolValue ?? "";
      let fmt = cell.effectiveFormat?.numberFormat;

      if (rowIndex === 1) formats.push(fmt?.pattern || "General");

      if (typeof val === 'number' && fmt && (fmt.type === 'DATE' || fmt.type === 'DATE_TIME')) {
        val = new Date(Math.round((val - 25569) * 86400 * 1000));
      }

      rV.push(val === "" ? "" : val);

      // Solo procesar si es necesario
      if (includeDisplay) rD.push(cell.formattedValue || "");
      if (includeFormulas) rF.push(cell.userEnteredValue?.formulaValue || "");
    });

    dataArray.push(rV);
    if (includeDisplay) dataDisplayArray.push(rD);
    if (includeFormulas) dataFormulasArray.push(rF);
  });

  return { dataArray, dataDisplayArray, dataFormulasArray, formats };
}

/**
 * DEVOLVER TODOS LOS DATOS (CORREGIDA: Ahora recibe driveAPI)
 */
async function devolverTodosLosDatos(queryParameters, sheetsAPI, driveAPI) {
  // Pasamos driveAPI aquí abajo
  const rawData = await obtenerArraysDeHoja(queryParameters, sheetsAPI, driveAPI);
  const { dataArray, dataDisplayArray, dataFormulasArray, headersArray, firstRowRangeFormat } = rawData;

  const response = {
    dataObject: convertirDataArrayAObjeto(dataArray, firstRowRangeFormat)
  };

  if (queryParameters.includeDisplay === 'true') {
    response.dataDisplayObject = convertirDisplayDataArrayAObjeto(dataDisplayArray);
  }
  if (queryParameters.includeFormulas === 'true') {
    response.formulasObjectArray = convertirFormulasArrayAObjeto(headersArray, dataFormulasArray, 1);
  }

  return response;
}

async function obtenerArraysDeHoja(queryParameters, sheetsAPI, driveAPI) {
  const spreadsheetId = queryParameters.spreadSheetId;
  const sheetIdReq = queryParameters.sheetId;
  const typeReq = queryParameters.sheetIdType;

  // 1. Consultar fecha de modificación en Drive (Metadatos)
  // Nota: Asegúrate de que el Service Account tenga la API de Drive habilitada
  const meta = await driveAPI.files.get({
    fileId: spreadsheetId,
    fields: 'modifiedTime'
  });
  const googleModTime = meta.data.modifiedTime;

  // 2. Verificar si existe en el cache por su ID y si está actualizado
  if (cacheGlobalSS[spreadsheetId] && cacheGlobalSS[spreadsheetId].lastModified === googleModTime) {
    console.log(`🚀 [CACHE HIT] Cargando desde memoria: ${spreadsheetId}`);

    const target = cacheGlobalSS[spreadsheetId].sheets.find(s =>
      typeReq === "name"
        ? s.sheetName === sheetIdReq
        : s.sheetId === Number(sheetIdReq)
    );
    if (target) return target;
  }

  // 3. [CACHE MISS] Si no existe o cambió, descargamos TODO el libro
  console.log(`☁️ [CACHE MISS] Descargando datos frescos de Google para: ${spreadsheetId}`);
  const response = await sheetsAPI.spreadsheets.get({
    spreadsheetId,
    includeGridData: true
  });

  // Procesamos todas las hojas de la SS para guardarlas en nuestro cache por ID
  const allSheets = procesarGridDataTotal(response.data.sheets, queryParameters);

  // Guardamos o actualizamos la entrada específica para este ID de SS
  cacheGlobalSS[spreadsheetId] = {
    lastModified: googleModTime,
    sheets: allSheets
  };

  // Buscamos la hoja que el usuario pidió inicialmente
  const target = allSheets.find(s =>
    typeReq === "name"
      ? s.sheetName === sheetIdReq
      : s.sheetId === Number(sheetIdReq)
  );

  if (!target) throw new Error("El Sheet especificado no fue encontrado en la Spreadsheet.");
  return target;
}

function procesarGridDataTotal(sheetsFromGoogle, queryParameters) {
  return sheetsFromGoogle.map(sheet => {
    const gridData = sheet.data[0].rowData || [];
    let dataArray = [], dataDisplayArray = [], dataFormulasArray = [], firstRowRangeFormat = [];

    const includeDisplay = queryParameters.includeDisplay === 'true';
    const includeFormulas = queryParameters.includeFormulas === 'true';

    gridData.forEach((row, rowIndex) => {
      let rV = [], rD = [], rF = [];
      (row.values || []).forEach((cell) => {
        let val = cell.effectiveValue?.stringValue ?? cell.effectiveValue?.numberValue ?? cell.effectiveValue?.boolValue ?? "";
        let fmt = cell.effectiveFormat?.numberFormat;

        if (rowIndex === 1) firstRowRangeFormat.push(fmt?.pattern || "General");

        if (typeof val === 'number' && fmt && (fmt.type === 'DATE' || fmt.type === 'DATE_TIME')) {
          val = new Date(Math.round((val - 25569) * 86400 * 1000));
        }
        rV.push(val === "" ? "" : val);
        if (includeDisplay) rD.push(cell.formattedValue || "");
        if (includeFormulas) rF.push(cell.userEnteredValue?.formulaValue || "");
      });
      dataArray.push(rV);
      if (includeDisplay) dataDisplayArray.push(rD);
      if (includeFormulas) dataFormulasArray.push(rF);
    });

    return {
      sheetName: sheet.properties.title,
      sheetId: sheet.properties.sheetId,
      headersArray: dataArray[0] || [],
      dataArray,
      dataDisplayArray,
      dataFormulasArray: dataFormulasArray.slice(1),
      firstRowRangeFormat
    };
  });
}


module.exports = {
  devolverTodosLosDatos,
  validarYObtenerInfoHoja,
  obtenerArraysDeHoja,
  obtenerMultiplesHojas,
  ejecutarAction
};