// --- Node.js (Express) ---
const express = require('express');
const axios = require('axios');
const bodyParser = require('body-parser');
const path = require('path');
const fs = require('fs');
const app = express();
app.use(bodyParser.json());
app.use(express.static('public'));

const CLIENT_ID = 'TU_CLIENT_ID';
const CLIENT_SECRET = 'TU_CLIENT_SECRET';
const TENANT_ID = 'TU_TENANT_ID';
const GRAPH_SCOPE = 'https://graph.microsoft.com/.default';

// Obtener token de Microsoft
async function getAccessToken() {
  const response = await axios.post(`https://login.microsoftonline.com/${TENANT_ID}/oauth2/v2.0/token`, 
    new URLSearchParams({
      grant_type: 'client_credentials',
      client_id: CLIENT_ID,
      client_secret: CLIENT_SECRET,
      scope: GRAPH_SCOPE
    }),
    {
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' }
    });
  return response.data.access_token;
}

// Crear reunión
app.post('/crear-reunion', async (req, res) => {
  const { start, end, subject } = req.body;
  try {
    const token = await getAccessToken();
    const response = await axios.post('https://graph.microsoft.com/v1.0/users/{user_id}/onlineMeetings', {
      startDateTime: start,
      endDateTime: end,
      subject
    }, {
      headers: { Authorization: `Bearer ${token}` }
    });
    res.json(response.data);
  } catch (error) {
    res.status(500).json({ error: error.response?.data || error.message });
  }
});

// Servir HTML con botón y estilo
app.get('/', (req, res) => {
  res.send(`
    <!DOCTYPE html>
    <html lang="es">
    <head>
      <meta charset="UTF-8">
      <meta name="viewport" content="width=device-width, initial-scale=1.0">
      <title>Crear Reunión Teams</title>
      <style>
        body {
          font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
          background: #f4f6f9;
          display: flex;
          flex-direction: column;
          align-items: center;
          justify-content: center;
          min-height: 100vh;
          margin: 0;
          padding: 0;
        }

        h1 {
          color: #2f4f4f;
          margin-bottom: 1.5rem;
        }

        button {
          background-color: #6264a7;
          color: white;
          border: none;
          padding: 12px 24px;
          font-size: 16px;
          border-radius: 8px;
          cursor: pointer;
          transition: background-color 0.3s ease;
          box-shadow: 0 4px 6px rgba(0, 0, 0, 0.1);
        }

        button:hover {
          background-color: #464775;
        }

        #resultado {
          margin-top: 2rem;
          font-size: 16px;
          color: #333;
        }

        a {
          color: #0078d4;
          text-decoration: none;
          font-weight: bold;
        }

        a:hover {
          text-decoration: underline;
        }
      </style>
    </head>
    <body>
      <h1>Crear Reunión en Microsoft Teams</h1>
      <button onclick="crearReunion()">Crear reunión</button>
      <div id="resultado"></div>

      <script>
        async function crearReunion() {
          const response = await fetch('/crear-reunion', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              start: new Date(Date.now() + 5 * 60 * 1000).toISOString(),
              end: new Date(Date.now() + 35 * 60 * 1000).toISOString(),
              subject: 'Reunión creada desde Teams App'
            })
          });

          const data = await response.json();
          const resultado = document.getElementById('resultado');
          if (response.ok && data.joinWebUrl) {
            const p = document.createElement('p');
            const link = document.createElement('a');
            link.href = data.joinWebUrl;
            link.target = '_blank';
            link.innerText = 'Unirse';
            p.innerText = 'Reunión creada: ';
            p.appendChild(link);
            resultado.innerHTML = '';
            resultado.appendChild(p);
          } else {
            resultado.innerHTML = `<p>Error: ${data.error ? data.error.message : 'No se pudo crear la reunión'}</p>`;
          }
        }
      </script>
    </body>
    </html>
  `);
});

app.listen(3000, () => console.log('Node.js API corriendo en puerto 3000'));
