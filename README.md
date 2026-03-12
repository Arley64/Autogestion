# Automatizador CEMEX - Consulta de ciclos y autogestion

Este proyecto automatiza el flujo solicitado:

1. Inicia sesion en CEMEX terceros.
2. Entra a **consulta de ciclos**.
3. Puede operar en 2 modos:
   - **Modo masivo:** recorre todas las placas de cada conductor de `conductores.json`.
   - **Modo Excel (nuevo):** toma un Excel, agrupa por placa y para cada placa usa el conductor con `Hora Destara` mas reciente.

## Requisitos

- Node.js 18+

## Instalacion

```bash
npm install
npx playwright install chromium
```

## Configuracion

1. Copia `.env.example` a `.env`.
2. Si todos los conductores usan la misma clave, completa `PASSWORD_FIJA`.
3. Si cada conductor tiene clave diferente, agrega `password` en `conductores.json`.
4. Ajusta `VENTANAS_PARALELAS` para definir cuantas ventanas trabajan en paralelo.

Ejemplo con password por conductor:

```json
[
  { "documento": "15339116", "password": "clave1" },
  { "documento": "80141099", "password": "clave2" }
]
```

## Ejecucion

```bash
npm start
```

> El modo 100% (sin Excel, usando `conductores.json`) esta protegido por hash.
> Define `PASSWORD_MODO_100_HASH` en tu entorno y pasa la clave por `--password-modo100` o por prompt.

### Modo Excel (todas las placas del archivo)

```bash
npm start -- --excel "export.xlsx"
```

- El script toma la primera hoja del Excel.
- Filtra por la columna `Placa Vehículo 1`.
- Si hay varias filas de la misma placa, toma la de `Hora Destara` mas reciente (soporta formato 24h / militar).
- Extrae la cédula desde la columna `Conductor`.
- Ingresa al portal y procesa esa placa con su conductor seleccionado.

Opcional: si quieres una sola placa, puedes usar:

```bash
npm start -- --excel "export.xlsx" --placa "ABC123"
```

Tambien puedes usar la interfaz `abrir-control.bat`, donde anexas el Excel y ejecutas en modo masivo por placas.

- En la interfaz, el flujo visible es solo Excel.
- Atajo oculto: `Ctrl + Alt + Enter` muestra el campo de clave para modo 100%.

### Modo 100% (todos los conductores de `conductores.json`)

```bash
npm start -- --password-modo100 "TU_CLAVE"
```

Ejemplo para generar hash SHA-256 en PowerShell:

```powershell
[System.BitConverter]::ToString([System.Security.Cryptography.SHA256]::Create().ComputeHash([System.Text.Encoding]::UTF8.GetBytes("TU_CLAVE"))).Replace("-", "").ToLower()
```

## Variables recomendadas para alto volumen

```env
HEADLESS=false
PAUSA_MS=250
SLOW_MO=0
VENTANAS_PARALELAS=15
SCREEN_WIDTH=1920
SCREEN_HEIGHT=1080
WINDOW_GRID_COLUMNS=5
REINTENTOS_POR_CONDUCTOR=3
REPROCESAR_FALLIDOS_SECUENCIAL=true
ESPERA_REINTENTO_MS=1200
# Opcional: prueba rapida con los primeros N conductores
MAX_CONDUCTORES=0
```

- Se ejecutan 15 ventanas de Chrome en paralelo y cada una toma el siguiente conductor disponible.
- Las ventanas se acomodan en mosaico para que quepan en pantalla (`WINDOW_GRID_COLUMNS`, `SCREEN_WIDTH`, `SCREEN_HEIGHT`).
- Para ver el navegador durante la ejecucion usa `HEADLESS=false`.
- Si un conductor falla, el script reintenta en la misma ventana.
- Si el portal empieza a fallar por carga, baja `VENTANAS_PARALELAS` o sube `PAUSA_MS`.

## Notas

- Si un conductor falla, se guarda captura en `evidencias/`.
- El script intenta usar selectores flexibles; si la UI cambia, puede requerir ajuste puntual en `src/autogestion.js`.
