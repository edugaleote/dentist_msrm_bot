# Bot Dentista (Telegram + Google Sheets)

Bot de Telegram para que una dentista autónoma registre tratamientos diarios, calcule honorarios automáticamente según clínica y consulte resúmenes en lenguaje natural.

## Funcionalidades

- Registro de tratamientos por texto (ej. `obturación 140 sonrisas`).
- Captura y normalización de iniciales de paciente (ej. `j.g.v` -> `J.G.V`).
- Guardado de `Tratamiento Original` y `Tratamiento Normalizado`.
- Cálculo automático de ingreso dentista según porcentaje por clínica.
- Guardado automático en Google Sheets.
- Consultas de resumen mensual y semanal.
- Borrado del último registro.
- Edición del último tratamiento (`cambia el último tratamiento a ...`).
- Exportación mensual a archivo `.xlsx`.
- Soporte actual de entrada: texto (si llega voz, el bot informa que todavía no está soportado).

## Stack técnico

- Python 3.11
- `python-telegram-bot` v20+ (async)
- `openai` (parser con LLM configurable)
- `gspread` + `google-auth`
- `openpyxl`
- `python-dotenv`

## Estructura del proyecto

```text
bot-dentista/
├── bot.py
├── parser.py
├── sheets.py
├── clinicas.json
├── requirements.txt
├── Procfile
├── .env.example
└── README.md
```

## 1) Requisitos previos

- Cuenta de Google Cloud con API de Google Sheets habilitada.
- Bot de Telegram creado con BotFather.
- API Key de OpenAI.
- Una hoja de Google Sheets compartida con el email de la service account.

## 2) Crear service account de Google

1. En Google Cloud, entra en **IAM & Admin > Service Accounts**.
2. Crea una service account nueva (por ejemplo, `bot-dentista-sa`).
3. En **Keys**, crea una clave tipo JSON y descárgala.
4. Copia el contenido completo del JSON en una sola línea para usarlo en `GOOGLE_CREDENTIALS_JSON`.
5. Abre tu Google Sheet y compártela con el email de la service account (rol Editor).

## 3) Crear bot en Telegram con BotFather

1. Abre Telegram y conversa con **@BotFather**.
2. Ejecuta `/newbot`.
3. Define nombre y username del bot.
4. BotFather te devolverá el token. Guárdalo como `TELEGRAM_TOKEN`.

## 4) Configuración de variables de entorno

1. Copia el archivo de ejemplo:

```bash
cp .env.example .env
```

2. Rellena las variables:

- `TELEGRAM_TOKEN`: token del bot.
- `OPENAI_API_KEY`: API key de OpenAI.
- `OPENAI_MODEL`: modelo para parser (opcional, por defecto recomendado `gpt-5-nano-2025-08-07`).
- `GOOGLE_SHEET_ID`: ID de la hoja (parte central de la URL).
- `GOOGLE_CREDENTIALS_JSON`: JSON completo de service account en una sola línea.

### Ejemplo de `GOOGLE_SHEET_ID`

Si la URL es:
`https://docs.google.com/spreadsheets/d/1AbCdEfGhIjKlMnOpQrStUvWxYz/edit#gid=0`

El `GOOGLE_SHEET_ID` es:
`1AbCdEfGhIjKlMnOpQrStUvWxYz`

## 5) Ejecutar en local

```bash
pip install -r requirements.txt
python bot.py
```

Si todo va bien, verás en logs que el bot queda esperando mensajes.

## 6) Preparar la hoja de Google Sheets

El bot garantiza esta cabecera en la fila 1:

`ID | Fecha Mensaje | Hora Mensaje | Fecha Tratamiento | Hora Tratamiento | Clínica | Paciente | Tratamiento Original | Tratamiento Normalizado | Precio Total (€) | Porcentaje (%) | Ingreso Dentista (€)`

No hace falta crearla manualmente; se crea/corrige automáticamente al arrancar.

## 7) Frases que entiende el bot

### Registro

- `obturación molar, j.g.v, clínica sonrisas, 140 euros`
- `2 recos + profi, eg.h.r, hermosilla, 220 euros`
- `hoy hice una endodoncia en clínica norte, 380`

### Consultas

- `resumen de este mes`
- `resumen de marzo`
- `¿cuánto llevo esta semana?`
- `borra el último registro`
- `cambia el último tratamiento a 1 RECO + 2 OBT`
- `exportar mes`
- `¿cuánto he ganado en clínica norte este mes?`

## 8) Despliegue en Heroku

```bash
heroku create
heroku config:set TELEGRAM_TOKEN=...
heroku config:set OPENAI_API_KEY=...
heroku config:set OPENAI_MODEL=gpt-5-nano-2025-08-07
heroku config:set GOOGLE_SHEET_ID=...
heroku config:set GOOGLE_CREDENTIALS_JSON='...json en una linea...'
git push heroku main
heroku ps:scale worker=1
heroku logs --tail
```

## 9) Notas de diseño

- El parser está desacoplado en `parser.py` para cambiar el modelo con `OPENAI_MODEL` sin tocar código.
- La lógica de datos está en `sheets.py` para mantener `bot.py` como orquestador.
- Las fechas usan `Europe/Madrid` para coherencia de semana/mes.

## 10) Troubleshooting rápido

- **Error de credenciales Google**: revisa que `GOOGLE_CREDENTIALS_JSON` sea JSON válido en una sola línea.
- **No escribe en la hoja**: comprueba que la hoja está compartida con la service account.
- **Parser devuelve desconocido**: prueba mensajes más directos (tratamiento + clínica + precio).
- **No llegan mensajes al bot**: valida `TELEGRAM_TOKEN` y revisa logs.
