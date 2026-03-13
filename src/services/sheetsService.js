const {
  convertirDataArrayAObjeto,
  convertirDisplayDataArrayAObjeto,
  convertirFormulasArrayAObjeto
} = require('../utils/converters');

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

/*
 * EJECUTAR ACTION (CORREGIDO)
 */
/**
 * EJECUTAR ACTION (CORREGIDO PARA RE-LEER TRAS ESCRITURA)
 */
async function ejecutarAction(cuerpoSolicitud, sheetsAPI) {
  const spreadsheetId = cuerpoSolicitud.queryParameters.spreadSheetId;
  const action = cuerpoSolicitud.action;

  // 1. Obtenemos los datos iniciales (necesarios para UPDATE/DELETE/GET_IF)
  const infoInicial = await obtenerArraysDeHoja(cuerpoSolicitud.queryParameters, sheetsAPI);
  const {
    sheetName,
    headersArray,
    dataArray,
    dataDisplayArray,
    dataFormulasArray,
    firstRowRangeFormat
  } = infoInicial;

  let dataObject = convertirDataArrayAObjeto(dataArray, firstRowRangeFormat);
  let dataDisplayObject = convertirDisplayDataArrayAObjeto(dataDisplayArray);
  let formulasObjectArray = convertirFormulasArrayAObjeto(headersArray, dataFormulasArray, 1);

  // Helper para condiciones
  const procesarCondicion = (rowObject, condition) => {
    let tempCondition = condition;
    const headerRegex = /@[^@ \n]+@/g;
    const headersOfCondition = condition.match(headerRegex) || [];
    headersOfCondition.forEach(tag => {
      const headerName = tag.replace(/@/g, "");
      tempCondition = tempCondition.split(tag).join(`rowObject['${headerName}']`);
    });
    try { return eval(tempCondition); } catch (e) { return false; }
  };

  // --- LÓGICA DE ACCIONES ---
  if (action === "GET_IF") {
    let resultData = [], resultDisplay = [], resultFormulas = [];
    dataObject.forEach((row, i) => {
      const payload = cuerpoSolicitud.payload || [null];
      let match = false;
      payload.forEach(P => { if (procesarCondicion(row, cuerpoSolicitud.condition)) match = true; });
      if (match) {
        resultData.push(row);
        resultDisplay.push(dataDisplayObject[i]);
        resultFormulas.push(formulasObjectArray[i]);
      }
    });
    return { dataObject: resultData, dataDisplayObject: resultDisplay, formulasObjectArray: resultFormulas };
  }

  if (action === "ADD") {
    const rowsToAdd = cuerpoSolicitud.payload.map(item =>
      headersArray.map(header => {
        let val = item[header] !== undefined ? item[header] : "";
        return (typeof val === 'string' && dateRegex.test(val)) ? new Date(val) : val;
      })
    );
    await sheetsAPI.spreadsheets.values.append({
      spreadsheetId,
      range: `${sheetName}!A1`,
      valueInputOption: 'USER_ENTERED',
      requestBody: { values: rowsToAdd }
    });
  }

  else if (action === "UPDATE_IF" || action === "DELETE_IF") {
    if (action === "DELETE_IF") {
      dataObject = dataObject.filter(row => {
        let matches = false;
        (cuerpoSolicitud.payload || [null]).forEach(P => {
          if (procesarCondicion(row, cuerpoSolicitud.condition)) matches = true;
        });
        return !matches;
      });
    } else {
      dataObject.forEach(row => {
        cuerpoSolicitud.payload.forEach(P => {
          if (procesarCondicion(row, cuerpoSolicitud.condition)) {
            Object.keys(P).forEach(key => { if (row.hasOwnProperty(key)) row[key] = P[key]; });
          }
        });
      });
    }

    await sheetsAPI.spreadsheets.values.clear({ spreadsheetId, range: `${sheetName}!A:ZZ` });
    const arrayToWrite = [headersArray, ...dataObject.map(obj =>
      headersArray.map(header => {
        let val = obj[header];
        return (typeof val === 'string' && dateRegex.test(val)) ? new Date(val) : val;
      })
    )];
    await sheetsAPI.spreadsheets.values.update({
      spreadsheetId,
      range: `${sheetName}!A1`,
      valueInputOption: 'USER_ENTERED',
      requestBody: { values: arrayToWrite }
    });
  }

  // --- EL TRUCO: VOLVER A LEER TODO ANTES DE RETORNAR ---
  // Esto garantiza que el frontend reciba la realidad absoluta de Google Sheets
  console.log(`Re-leyendo hoja ${sheetName} tras acción ${action}...`);
  return await devolverTodosLosDatos(cuerpoSolicitud.queryParameters, sheetsAPI);
}
 * EJECUTAR ACTION(CORREGIDO PARA RE - LEER TRAS ESCRITURA)
  */
async function ejecutarAction(cuerpoSolicitud, sheetsAPI) {
  const spreadsheetId = cuerpoSolicitud.queryParameters.spreadSheetId;
  const action = cuerpoSolicitud.action;

  // 1. Obtenemos los datos iniciales (necesarios para UPDATE/DELETE/GET_IF)
  const infoInicial = await obtenerArraysDeHoja(cuerpoSolicitud.queryParameters, sheetsAPI);
  const {
    sheetName,
    headersArray,
    dataArray,
    dataDisplayArray,
    dataFormulasArray,
    firstRowRangeFormat
  } = infoInicial;

  let dataObject = convertirDataArrayAObjeto(dataArray, firstRowRangeFormat);
  let dataDisplayObject = convertirDisplayDataArrayAObjeto(dataDisplayArray);
  let formulasObjectArray = convertirFormulasArrayAObjeto(headersArray, dataFormulasArray, 1);

  // Helper para condiciones
  const procesarCondicion = (rowObject, condition) => {
    let tempCondition = condition;
    const headerRegex = /@[^@ \n]+@/g;
    const headersOfCondition = condition.match(headerRegex) || [];
    headersOfCondition.forEach(tag => {
      const headerName = tag.replace(/@/g, "");
      tempCondition = tempCondition.split(tag).join(`rowObject['${headerName}']`);
    });
    try { return eval(tempCondition); } catch (e) { return false; }
  };

  // --- LÓGICA DE ACCIONES ---
  if (action === "GET_IF") {
    let resultData = [], resultDisplay = [], resultFormulas = [];
    dataObject.forEach((row, i) => {
      const payload = cuerpoSolicitud.payload || [null];
      let match = false;
      payload.forEach(P => { if (procesarCondicion(row, cuerpoSolicitud.condition)) match = true; });
      if (match) {
        resultData.push(row);
        resultDisplay.push(dataDisplayObject[i]);
        resultFormulas.push(formulasObjectArray[i]);
      }
    });
    return { dataObject: resultData, dataDisplayObject: resultDisplay, formulasObjectArray: resultFormulas };
  }

  if (action === "ADD") {
    const rowsToAdd = cuerpoSolicitud.payload.map(item =>
      headersArray.map(header => {
        let val = item[header] !== undefined ? item[header] : "";
        return (typeof val === 'string' && dateRegex.test(val)) ? new Date(val) : val;
      })
    );
    await sheetsAPI.spreadsheets.values.append({
      spreadsheetId,
      range: `${sheetName}!A1`,
      valueInputOption: 'USER_ENTERED',
      requestBody: { values: rowsToAdd }
    });
  }

  else if (action === "UPDATE_IF" || action === "DELETE_IF") {
    if (action === "DELETE_IF") {
      dataObject = dataObject.filter(row => {
        let matches = false;
        (cuerpoSolicitud.payload || [null]).forEach(P => {
          if (procesarCondicion(row, cuerpoSolicitud.condition)) matches = true;
        });
        return !matches;
      });
    } else {
      dataObject.forEach(row => {
        cuerpoSolicitud.payload.forEach(P => {
          if (procesarCondicion(row, cuerpoSolicitud.condition)) {
            Object.keys(P).forEach(key => { if (row.hasOwnProperty(key)) row[key] = P[key]; });
          }
        });
      });
    }

    await sheetsAPI.spreadsheets.values.clear({ spreadsheetId, range: `${sheetName}!A:ZZ` });
    const arrayToWrite = [headersArray, ...dataObject.map(obj =>
      headersArray.map(header => {
        let val = obj[header];
        return (typeof val === 'string' && dateRegex.test(val)) ? new Date(val) : val;
      })
    )];
    await sheetsAPI.spreadsheets.values.update({
      spreadsheetId,
      range: `${sheetName}!A1`,
      valueInputOption: 'USER_ENTERED',
      requestBody: { values: arrayToWrite }
    });
  }

  // --- EL TRUCO: VOLVER A LEER TODO ANTES DE RETORNAR ---
  // Esto garantiza que el frontend reciba la realidad absoluta de Google Sheets
  console.log(`Re-leyendo hoja ${sheetName} tras acción ${action}...`);
  return await devolverTodosLosDatos(cuerpoSolicitud.queryParameters, sheetsAPI)

  // Función auxiliar para no repetir la lógica de limpieza de celdas
  function extraerArraysDesdeGridData(gridData) {
    let dataArray = [], dataDisplayArray = [], dataFormulasArray = [], formats = [];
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
        rD.push(cell.formattedValue || "");
        rF.push(cell.userEnteredValue?.formulaValue || "");
      });
      dataArray.push(rV);
      dataDisplayArray.push(rD);
      dataFormulasArray.push(rF);
    });
    return { dataArray, dataDisplayArray, dataFormulasArray, formats };
  }

  async function devolverTodosLosDatos(queryParameters, sheetsAPI) {
    const rawData = await obtenerArraysDeHoja(queryParameters, sheetsAPI);
    const { dataArray, dataDisplayArray, dataFormulasArray, headersArray, firstRowRangeFormat } = rawData;
    return {
      dataObject: convertirDataArrayAObjeto(dataArray, firstRowRangeFormat),
      dataDisplayObject: convertirDisplayDataArrayAObjeto(dataDisplayArray),
      formulasObjectArray: convertirFormulasArrayAObjeto(headersArray, dataFormulasArray, 1)
    };
  }

  async function obtenerArraysDeHoja(queryParameters, sheetsAPI) {
    const spreadsheetId = queryParameters.spreadSheetId;
    const metaInfo = await sheetsAPI.spreadsheets.get({ spreadsheetId });
    const target = metaInfo.data.sheets.find(s =>
      queryParameters.sheetIdType === "name"
        ? s.properties.title === queryParameters.sheetId
        : s.properties.sheetId === Number(queryParameters.sheetId)
    );

    if (!target) throw new Error("El Sheet especificado no fue encontrado");
    const sheetName = target.properties.title;

    const response = await sheetsAPI.spreadsheets.get({
      spreadsheetId,
      ranges: [sheetName],
      includeGridData: true
    });

    const gridData = response.data.sheets[0].data[0].rowData || [];
    let dataArray = [], dataDisplayArray = [], dataFormulasArray = [], firstRowRangeFormat = [];

    gridData.forEach((row, rowIndex) => {
      let rowValues = [], rowDisplayValues = [], rowFormulas = [];
      (row.values || []).forEach((cell) => {
        let val = cell.effectiveValue?.stringValue ?? cell.effectiveValue?.numberValue ?? cell.effectiveValue?.boolValue ?? "";
        let fmt = cell.effectiveFormat?.numberFormat;
        if (rowIndex === 1) firstRowRangeFormat.push(fmt?.pattern || "General");
        if (typeof val === 'number' && fmt && (fmt.type === 'DATE' || fmt.type === 'DATE_TIME')) {
          val = new Date(Math.round((val - 25569) * 86400 * 1000));
        }
        rowValues.push(val === "" ? "" : val);
        rowDisplayValues.push(cell.formattedValue || "");
        rowFormulas.push(cell.userEnteredValue?.formulaValue || "");
      });
      dataArray.push(rowValues);
      dataDisplayArray.push(rowDisplayValues);
      dataFormulasArray.push(rowFormulas);
    });

    return {
      sheetName,
      headersArray: dataArray[0] || [],
      dataArray,
      dataDisplayArray,
      dataFormulasArray: dataFormulasArray.slice(1),
      firstRowRangeFormat
    };
  }

  module.exports = {
    devolverTodosLosDatos,
    validarYObtenerInfoHoja,
    obtenerArraysDeHoja,
    obtenerMultiplesHojas,
    ejecutarAction
  };