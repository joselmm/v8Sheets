function convertirDataArrayAObjeto(array, firstRowRangeFormat) {
  const objects = [];
  for (let i = 1; i < array.length; i++) {
    const object = {};
    for (let j = 0; j < array[0].length; j++) { // Cambiado a array[0].length para evitar errores de longitud
      let value = array[i][j];
      var isDate = value instanceof Date && !isNaN(value.valueOf());
      if (isDate) {
        value = value.toJSON();
      }
      const key = array[0][j];
      object[key] = value;
    }
    objects.push(object);
  }
  return objects;
}

function convertirDisplayDataArrayAObjeto(array) {
  const objects = [];
  for (let i = 1; i < array.length; i++) {
    const object = {};
    for (let j = 0; j < array[0].length; j++) {
      object[array[0][j]] = array[i][j];
    }
    objects.push(object);
  }
  return objects;
}

function convertirFormulasArrayAObjeto(headersArray, formulasArray, type) {
  const formulasObjects = [];
  for (let i = 0; i < formulasArray.length; i++) {
    const object = {};
    for (let j = 0; j < headersArray.length; j++) {
      const key = headersArray[j];
      const value = formulasArray[i][j] || ""; // Asegurar string
      if (type === 1) {
        object[key] = value === "" ? null : value;
      } else if (type === 2) {
        object[key] = value;
      }
    }
    formulasObjects.push(object);
  }
  return formulasObjects;
}

const dateRegex = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z$/;



module.exports = { convertirDataArrayAObjeto, convertirDisplayDataArrayAObjeto, convertirFormulasArrayAObjeto }