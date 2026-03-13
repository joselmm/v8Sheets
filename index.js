require('dotenv').config();
const express = require('express');
const { google } = require('googleapis');
const { Mutex } = require('async-mutex');
const { verificarParametrosObligatorios, verificarCuerpoSolicitud } = require('./src/utils/validators');
const { ejecutarAction, devolverTodosLosDatos, obtenerMultiplesHojas } = require('./src/services/sheetsService');
const cors = require("cors");
const app = express();

app.use(express.json({ type: ['application/json', 'text/plain'] }));
app.use(cors());

const lock = new Mutex();

// --- 1. CONFIGURACIÓN DE AUTH (Añadido Scope de Drive) ---
const authClient = new google.auth.GoogleAuth({
    credentials: JSON.parse(process.env.CREDENTIALS),
    scopes: [
        'https://www.googleapis.com/auth/spreadsheets',
        'https://www.googleapis.com/auth/drive.metadata.readonly' // ✅ Necesario para ver modifiedTime
    ]
});

// --- 2. INICIALIZACIÓN DE APIS ---
const sheetsAPI = google.sheets({ version: 'v4', auth: authClient });
const driveAPI = google.drive({ version: 'v3', auth: authClient }); // ✅ Nuevo cliente de Drive

// ENDPOINT POST
app.post('/', async (req, res) => {
    const release = await lock.acquire();
    let response = { noError: true };
    try {
        const cuerpo = req.body;
        verificarParametrosObligatorios(cuerpo.queryParameters);
        verificarCuerpoSolicitud(cuerpo);

        // ✅ Pasamos driveAPI como tercer argumento
        const result = await ejecutarAction(cuerpo, sheetsAPI, driveAPI);
        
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

// ENDPOINT GET
app.get('/', async (req, res) => {
    let response = { noError: true };
    try {
        const queryParameters = req.query;
        verificarParametrosObligatorios(queryParameters);
        
        if (queryParameters.action === "get_multiple_sheets_data") {
            // Nota: Si quieres cache en múltiples hojas, podrías adaptar obtenerMultiplesHojas 
            // para que también use driveAPI. Por ahora la dejamos igual:
            const result = await obtenerMultiplesHojas(queryParameters, sheetsAPI);
            response = { ...response, ...result }; 
        } else {
            // ✅ Pasamos driveAPI para habilitar el Cache Inteligente
            const result = await devolverTodosLosDatos(queryParameters, sheetsAPI, driveAPI);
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

// Función de auto-llamada (Corregido: añadida verificación de URL)
const keepAlive = async () => {
    const URL = process.env.PING; 
    if (!URL) return;
    try {
        const response = await fetch(URL);
        if (response.ok) {
            console.log(`[${new Date().toLocaleTimeString()}] Keep-alive: Status OK`);
        }
    } catch (error) {
        console.error('Keep-alive failed:', error.message);
    }
};

setInterval(keepAlive, 13 * 60 * 1000);

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`🚀 GridLock Engine operativo en puerto ${PORT}`));