// Reemplaza Logger.log por console.log
function verificarParametrosObligatorios(queryParameters) {
  const { action, sheetId, sheetsId, spreadSheetId, sheetIdType } = queryParameters;

  if (!spreadSheetId) throw new Error("El parametro spreadSheetId es obligatorio");

  // Si es una acción de múltiples hojas
  if (action === "get_multiple_sheets_data") {
    if (!sheetsId) throw new Error("El parametro sheetsId (plural) es obligatorio para esta acción");
  } else {
    // Si es una acción de una sola hoja
    if (!sheetId) throw new Error("El parametro sheetId no fue especificado");
    if (!sheetIdType) throw new Error("El parametro sheetIdType no fue especificado");
  }
}

function verificarCuerpoSolicitud(cuerpoSolicitud) {
  if (!cuerpoSolicitud.action) throw new Error("No se especificó 'action'");
  
  const validActions = ["GET_IF", "DELETE_IF", "UPDATE_IF", "ADD"];
  if (!validActions.includes(cuerpoSolicitud.action)) throw new Error("Acción no válida");

  if (["UPDATE_IF", "ADD"].includes(cuerpoSolicitud.action)) {
    if (!Array.isArray(cuerpoSolicitud.payload) || cuerpoSolicitud.payload.length === 0) {
      throw new Error("El 'payload' debe ser un array no vacío para esta acción");
    }
  }
}

module.exports = { verificarParametrosObligatorios, verificarCuerpoSolicitud };