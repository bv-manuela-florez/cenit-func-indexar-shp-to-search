# OneDrive Folder Checker (Azure Functions - Timer Trigger)

Esta solución contiene una Azure Function con disparador por tiempo (TimerTrigger) que ejecuta una tarea programada para revisar/procesar el contenido de una carpeta de OneDrive según la lógica definida en `onedrive_folder_checker_timer/__init__.py`.

- Tipo de función: TimerTrigger
- Definición del disparador: `onedrive_folder_checker_timer/function.json`
- Programación actual (cron): `0 0 12 * * *` → se ejecuta todos los días a las 12:00 (UTC)

## Programación y zona horaria
- La expresión cron está en `onedrive_folder_checker_timer/function.json` (propiedad `schedule`).
- Zona horaria por defecto: UTC.
- Para cambiar la zona horaria en Azure (planes Windows), agrega/ajusta `WEBSITE_TIME_ZONE` en App Settings (por ejemplo: `Central Standard Time`). En Linux, la programación se interpreta en UTC.

Ejemplos:
- Diario a las 08:00 UTC: `0 0 8 * * *`
- Cada 15 minutos: `0 */15 * * * *`

## Configuración
- Credenciales/acceso a OneDrive: define las variables necesarias (por ejemplo, secretos o tokens) en App Settings/Key Vault y consúmelas desde `__init__.py`.
- Telemetría (opcional): habilita Application Insights para logs y métricas.

## Ejecución local
Prerequisitos:
- Python y Azure Functions Core Tools instalados.
- Extensión de Azure Functions en VS Code (opcional).

Pasos:
1. Abrir la carpeta del proyecto: `c:\git\func-cenit-despliegue-prueba1`.
2. Configurar variables de entorno requeridas (OneDrive, etc.).
3. Iniciar la función:
   - Con VS Code: F5.
   - Con CLI: `func start` desde la raíz o desde `onedrive_folder_checker_timer`.

## Despliegue a Azure
Opciones:
- VS Code (Azure Functions extension): “Deploy to Function App…”.
- CLI: `func azure functionapp publish <NOMBRE_DE_TU_APP>`.

Asegura definir en la Function App:
- App Settings (credenciales OneDrive, `WEBSITE_TIME_ZONE` si aplica).
- Application Insights (recomendado).

## Diagnóstico
- Local: consola de `func start` o panel de salida de VS Code.
- Azure: Logs en el portal (Function App > Monitor) y Application Insights (Traces/Requests/Exceptions).

## Dónde ajustar la programación
Archivo:
```
c:\git\func-cenit-despliegue-prueba1\onedrive_folder_checker_timer\function.json
```
Propiedad a cambiar:
```
"schedule": "0 0 12 * * *"
```
