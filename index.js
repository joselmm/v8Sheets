require('dotenv').config();
const express = require('express');
const { google } = require('googleapis');
const { Mutex } = require('async-mutex');
const { verificarParametrosObligatorios, verificarCuerpoSolicitud } = require('./src/utils/validators');
const { ejecutarAction, devolverTodosLosDatos, obtenerMultiplesHojas } = require('./src/services/sheetsService');
const cors = require("cors");
const app = express();
// Antes: app.use(express.json());
// Ahora:
app.use(express.json({ type: ['application/json', 'text/plain'] }));
app.use(cors());

const lock = new Mutex();


const authClient = new google.auth.GoogleAuth({
    credentials: JSON.parse(process.env.CREDENTIALS),
    scopes: ['https://www.googleapis.com/auth/spreadsheets'] // ✅ Lectura y Escritura
});

const sheetsAPI = google.sheets({ version: 'v4', auth: authClient });

// ENDPOINT POST (Acciones: ADD, UPDATE_IF, DELETE_IF, GET_IF con payload)
app.post('/', async (req, res) => {
    const release = await lock.acquire();
    let response = { noError: true };
    try {
        const cuerpo = req.body;
      //  console.log(cuerpo  )
        verificarParametrosObligatorios(cuerpo.queryParameters);
        verificarCuerpoSolicitud(cuerpo);

        const result = await ejecutarAction(cuerpo, sheetsAPI);
        response.data = result.dataObject;
        response.dataDisplay = result.dataDisplayObject;
        response.formulasObjectArray = result.formulasObjectArray;
    } catch (err) {
        response.noError = false;
        response.errorMessage = err.stack;
    } finally {
        release();
        res.json(response);
    }
});

// ENDPOINT GET (Lectura simple de una hoja)
app.get('/', async (req, res) => {
  let response = { noError: true };
  try {
    const queryParameters = req.query;
    verificarParametrosObligatorios(queryParameters);
    
    if (queryParameters.action === "get_multiple_sheets_data") {
      const result = await obtenerMultiplesHojas(queryParameters, sheetsAPI);
      // Esparcimos el resultado para que el JSON final tenga la propiedad 'sheetsData'
      response = { ...response, ...result }; 
    } else {
      const result = await devolverTodosLosDatos(queryParameters, sheetsAPI);
      response.data = result.dataObject;
      response.dataDisplay = result.dataDisplayObject;
      response.formulasObjectArray = result.formulasObjectArray;
    }
  } catch (err) {
    response.noError = false;
    response.errorMessage = err.message;
  }
  res.json(response);
});


// Endpoint para recibir el ping
app.get('/keep-alive', (req, res) => {
  res.status(200).send('Engine Alive');
});

// Función de auto-llamada
const keepAlive = async () => {
  const URL = process.env.PING; // ⚠️ REEMPLAZA CON TU URL REAL
  try {
    const response = await fetch(URL);
    if (response.ok) {
      console.log(`[${new Date().toLocaleTimeString()}] Keep-alive: Status OK`);
    }
  } catch (error) {
    console.error('Keep-alive failed:', error.message);
  }
};

// Ejecutar cada 13 minutos para estar seguros
setInterval(keepAlive, 13 * 60 * 1000);

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`🚀 GridLock Engine operativo en puerto ${PORT}`));