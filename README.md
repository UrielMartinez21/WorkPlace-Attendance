# Control de asistencia con Google Chat y Google Sheets (`v10.js`)

Script de Google Apps Script que lee los mensajes de saludo de un espacio de Google Chat, decide quién registró su entrada y quién no, y deja el resultado en una hoja de Google Sheets. También envía un correo con quienes llegaron tarde o no reportaron, publica un aviso diario en el grupo de Chat y mantiene un dashboard.

Este documento describe la versión **`v10.js`**, la última de la carpeta. Se usa junto con `appsscript.json`, que declara el servicio avanzado y los permisos.

---

## 1. Qué hace

- Importa los miembros del espacio de Chat a una lista de empleados, cada uno con un país (México o Colombia).
- Busca los mensajes de un día y detecta cuáles son un registro de asistencia (por ejemplo "Buen día", "Buenos días, reporto mi entrada", "Presente").
- Conserva el **primer** mensaje válido de cada persona en el día.
- Marca a cada empleado como `PRESENT` (a tiempo o tarde), `NO CHECK-IN`, `ON VACATION` o `HOLIDAY`.
- Importa los días festivos de México y Colombia, y no cuenta como falta a quien tiene festivo en su país.
- Guarda el historial en la pestaña `Attendance` (con filtro y colores).
- Rellena una pestaña por mes con una cuadrícula de empleados por día hábil.
- Mantiene una pestaña `Dashboard` con porcentajes, tendencias, rankings y filtros por mes, país y empleado.
- Envía un correo con el resumen, las personas que llegaron tarde y las que no registraron entrada.
- Publica en el grupo de Chat un aviso diario con quién atiende WhatsApp, quién está de vacaciones, quién lo estará en los próximos 3 días hábiles y quién cumple años (sección 15).

---

## 2. Requisitos

| Requisito | Detalle |
|---|---|
| Cuenta de Google | La cuenta que ejecuta el script debe ser miembro del espacio de Chat y tener acceso de edición al Google Sheet. |
| Google Sheet | Un archivo de Google Sheets. El script lo abre por su ID, no por estar vinculado a él. |
| Servicio avanzado | **Google Chat API v1**, con identificador `Chat`. |
| Manifiesto | `appsscript.json` con los permisos (scopes) de Chat, Sheets, correo, calendario y `script.external_request`. |
| Webhook de Chat | Para el aviso diario. Ver sección 15. |
| Gmail | Para registrar vacaciones desde correos y responder en el hilo. Pide el permiso `https://mail.google.com/` (acceso completo al buzón de la cuenta que ejecuta el script), que es el que exige Apps Script para responder correos. Ver sección 16. |
| Calendario de festivos | `importHolidays` usa los calendarios públicos de festivos de Google. Pide permiso la primera vez. |
| Navegador | Acceso a [script.google.com](https://script.google.com). |

---

## 3. Valores que se editan en el código

Al inicio de `v10.js` está el objeto `ATTENDANCE`. Hay tres valores propios de tu entorno:

| Campo | Para qué sirve |
|---|---|
| `spreadsheetId` | ID del Google Sheet donde se guarda todo. Es la parte de la URL entre `/d/` y `/edit`. |
| `defaultSpace` | Espacio de Chat (`spaces/XXXX`). Solo se usa para llenar `Config!B4` la primera vez. |
| `timezone` | Zona horaria con la que se calcula el día y las horas. Hoy es `America/Mexico_City`. |

Otros valores que se pueden ajustar:

| Campo | Para qué sirve |
|---|---|
| `countries` y `defaultCountry` | Países admitidos en `Employees!D` (`MX`, `CO`) y el que se asigna a los empleados nuevos (`MX`). |
| `countryFlags` | Bandera de cada país en el aviso de Chat de festivos (`🇲🇽`, `🇨🇴`). |
| `holidayCalendars` | IDs de los calendarios públicos de festivos que usa `importHolidays`. |
| `holidayExcludePattern` | Eventos de esos calendarios que no son días no laborables (Día de la Madre, etc.) y se omiten. |
| `builtInPhrases` | Frases que siempre cuentan como asistencia. |
| `fillerWords` | Palabras que pueden ir antes del saludo. |
| `excludedNextWords` | Palabras que anulan el saludo, como "tardes". |
| `colors` | Colores de estados, encabezados y pestañas mensuales. |
| `VACATION_NOTICE_DAYS_AHEAD` | Días hábiles de la ventana de aviso de vacaciones (3). Está en la sección `AVISO DE VACACIONES EN GOOGLE CHAT`. |
| `VACATION_RETENTION_MONTHS` | Meses que se conserva una vacación en `Vacations` después de su fecha de fin (1). Pasado ese tiempo se elimina. Está junto a la anterior. |

La URL del webhook de Chat **no** se escribe en el código. Se guarda como propiedad del script (sección 15).

---

## 4. Primera ejecución paso a paso

1. **Abre el proyecto de Apps Script.** Reemplaza todo el contenido de `Code.gs` por el de `v10.js`. Reemplaza `appsscript.json` por el de la carpeta (si no lo ves, actívalo en *Configuración del proyecto → Mostrar el archivo de manifiesto*).
2. **Activa el servicio de Chat:** en el panel izquierdo, junto a *Servicios*, pulsa `+`, elige **Google Chat API** y agrégalo con versión **v1** e identificador `Chat`.
3. **Revisa `spreadsheetId` y `timezone`** en el objeto `ATTENDANCE`.
4. **Ejecuta `testConnection`.** Elige la función en el menú desplegable de la barra superior y pulsa **Ejecutar**. La primera vez Google pide autorización: acepta los permisos. Debe aparecer en el registro "CONNECTION SUCCESSFUL" con las pestañas que ya existen.
5. **Ejecuta `setupAttendanceTracker`.** Crea las pestañas que falten y deja todo configurado (ver sección 5).
6. **Completa `Config`** en el Google Sheet:
   - `B4`: confirma el espacio de Chat.
   - `B5`: hora límite de entrada, por ejemplo `09:15`.
   - `B6`: correos para el reporte, o déjala vacía si no quieres correo.
   - `B2` solo se usa para procesar una fecha pasada con `runAttendanceForDate`. En una hoja nueva el setup escribe una fecha de ejemplo (`2025-04-29`). La ejecución diaria la ignora.
7. **Ejecuta `importEmployeesFromChat`.** Llena la pestaña `Employees` con los miembros del espacio. Los nuevos quedan con `Country = MX`.
8. **Revisa `Employees`:** si alguien no debe contar, cambia su columna `Active` a `FALSE`. Cambia `Country` a `CO` a quienes trabajan en Colombia.
9. **Ejecuta `importHolidays`.** Llena la pestaña `Holidays` con los festivos del año en curso y el siguiente. Revísala.
10. **Configura el aviso de Chat** (sección 15): crea el webhook, guarda `CHAT_WEBHOOK_URL` y ejecuta `postDailyNotice` para autorizar y probar.
11. **Prueba `runAttendanceForDate`** con una fecha pasada en `Config!B2` y compara con el chat. Después vacía `B2`.
12. **Crea los dos activadores diarios**: `runDailyAttendance` y `postDailyNotice` (sección 10).

Si algo falla, abre **Registro de ejecución** para ver el mensaje (sección 11).

---

## 5. Funciones que se ejecutan a mano

| Función | Qué hace | Cuándo |
|---|---|---|
| `testConnection` | Abre el Google Sheet y muestra en el registro sus pestañas y cuántas filas tiene cada una. | Una vez al inicio, o al diagnosticar un problema de acceso. |
| `setupAttendanceTracker` | Crea o completa las pestañas `Config`, `Employees`, `Attendance`, `Vacations`, `Holidays` y `WhatsApp`, con encabezados, anchos, listas desplegables y filtro. Crea las 12 pestañas mensuales del año en curso y refresca el dashboard. No borra datos existentes, salvo la columna `DIA` de versiones anteriores de `WhatsApp`. | Una vez al inicio. Es seguro repetirla. Conviene volver a correrla al empezar un año nuevo. |
| `importEmployeesFromChat` | Agrega a `Employees` los miembros humanos del espacio que aún no están, con `Country = MX`. No modifica ni elimina a los existentes. | Al inicio y cada vez que entre alguien nuevo al espacio. |
| `importHolidays` | Agrega a `Holidays` los festivos de México y Colombia del año en curso y el siguiente. Solo agrega fechas que faltan. | Una vez al inicio y al empezar cada año. |
| `runAttendanceForDate` | Procesa la fecha escrita en `Config!B2` (obligatoria). Acepta cualquier fecha, fines de semana incluidos. No publica en Chat. | Para corregir o recalcular un día pasado. |
| `runDailyAttendance` | Procesa siempre el día de hoy e ignora `Config!B2`. No hace nada en sábado ni domingo. No publica en Chat. | Es la función del activador de asistencia. |
| `postDailyNotice` | Publica el aviso de hoy en el grupo de Chat. Es independiente de la asistencia. No hace nada en sábado ni domingo. Antes de publicar actualiza la pestaña `Vacations` (columna `Progress` y colores) y elimina las vacaciones vencidas. Hace lo mismo con la pestaña `WhatsApp` (columna `Status`, colores y registros viejos) y avisa por correo si se están acabando los registros. | Es la función del activador del aviso. También sirve para autorizar el permiso y probar el mensaje. |
| `previewVacationEmails` | Simulación: lee los correos `Solicitud de vacaciones` de los últimos 14 días y muestra en el registro qué haría, sin escribir nada en la hoja. | Para probar la lectura de correos antes de registrar. |
| `sendTestInvalidRequestReply` | Te envía a ti un ejemplo de la respuesta automática por fechas incorrectas, para ver su formato. No escribe a empleados ni toca la hoja. | Para revisar el diseño del correo (sección 16). |
| `registerVacationsFromEmail` | Registra o actualiza en `Vacations` las vacaciones pedidas por correo y, si `Config!B10` es `YES`, responde en el hilo a las solicitudes con fechas incorrectas. Al terminar envía por correo un resumen de lo que ocurrió (sección 16). | A mano, o en un activador cada 15 a 30 minutos cuando ya valides la simulación. |
| `refreshWhatsappTab` | Actualiza solo la columna `Status` y los colores de la pestaña `WhatsApp`, sin publicar en Chat ni eliminar registros. | Para ver el efecto al momento, sin esperar a `postDailyNotice`. |
| `refreshDashboard` | Reconstruye los datos y fórmulas del dashboard. | Casi nunca: ambas ejecuciones de asistencia ya lo hacen. Los filtros funcionan solos. |
| `applyAttendanceFormatting` | Vuelve a pintar las filas de `Attendance` según su estado. | Solo si los colores se desordenaron. |

El resto de las funciones terminan en `_` y son internas: no hay que ejecutarlas.

---

## 6. Qué hace una ejecución de asistencia

`runDailyAttendance` y `runAttendanceForDate` siguen los mismos pasos. Se diferencian en la fecha que procesan. Ninguna publica en Chat: el aviso lo envía `postDailyNotice`.

1. Impide que corran dos ejecuciones a la vez (espera hasta 10 segundos).
2. Lee `Config`: fecha, frases, espacio, hora límite y correos. Valida todo **antes** de escribir datos.
3. En modo diario, si hoy es sábado o domingo, termina sin escribir ni enviar nada.
4. Calcula el rango del día en la zona `ATTENDANCE.timezone`.
5. Descarga los mensajes del espacio en ese rango. Ignora bots y mensajes de otro día.
6. Para cada mensaje decide si es asistencia (sección 8) y conserva el **más temprano** de cada persona.
7. Lee `Employees`, `Vacations` y `Holidays`.
8. Genera una fila por empleado activo, más las personas que escribieron sin estar en la lista.
9. Sustituye en `Attendance` las filas de esa fecha y conserva el resto del historial, ordenado de la fecha más reciente a la más antigua.
10. Aplica colores y filtro a `Attendance`.
11. Marca el día en la pestaña del mes.
12. Envía el correo, si hay destinatarios y algo que reportar.
13. En modo diario, actualiza la pestaña `Holidays`: marca como `CONCLUIDO` los festivos que ya pasaron y elimina los de hace un año o más.
14. Refresca el dashboard. Si falla, solo deja una advertencia: la asistencia ya está guardada.

### Fecha que se procesa

| Función | Fecha |
|---|---|
| `runDailyAttendance` | Hoy, en la zona `ATTENDANCE.timezone`. Ignora `Config!B2`. |
| `runAttendanceForDate` | La de `Config!B2`, con formato `YYYY-MM-DD`. Si está vacía, la ejecución se detiene con un error. |

### Estados que se registran

| Estado | Significado | Color |
|---|---|---|
| `PRESENT` | Registró entrada antes o a la hora límite. | Verde |
| `PRESENT` (tarde) | Registró entrada después de la hora límite. Es tarde si la hora es mayor a `Late After`, comparada al segundo (09:15:08 con corte 09:15 cuenta como tarde). | Rojo |
| `NO CHECK-IN` | Empleado activo sin registro válido. | Ámbar |
| `PRESENT - NOT ON ROSTER` | Registró entrada pero no está en `Employees`. | Azul |
| `ON VACATION` | Tiene vacaciones aprobadas que cubren la fecha. | Índigo |
| `HOLIDAY` | La fecha es festivo en el país del empleado. | Gris |
| `EXEMPT` | El empleado está en `Config!B7` y no debe reportar asistencia. | Verde azulado |

`EXEMPT` tiene prioridad sobre `HOLIDAY`, y `HOLIDAY` sobre `ON VACATION`. En todos los casos, si la persona escribió su entrada, se conserva su hora como referencia.

---

## 7. Pestañas del Google Sheet

### Formato de las fechas

Las fechas que se capturan a mano usan el mismo formato legible en todas las pestañas. Los nombres del día y del mes salen en el idioma de la configuración regional del Sheet (si ves "Mon" o "Dec", cámbialo en *Archivo → Configuración*).

| Pestaña y columna | Formato | Ejemplo |
|---|---|---|
| `Vacations` (inicio y fin), `Holidays` (fecha), `WhatsApp` (fecha) | `ddd d mmm yyyy` | `vie 20 nov 2026` |
| `Employees` (cumpleaños) | `d mmm yyyy` | `15 mar 1990` |
| `Config!B2` y `Attendance` (columna `Date`) | `YYYY-MM-DD` (texto) | `2026-11-20` |

`Config!B2` y `Attendance` conservan `YYYY-MM-DD` porque el script las lee y las escribe como texto. Al ejecutar `setupAttendanceTracker`, las fechas de `Vacations`, `Holidays`, `WhatsApp` y `Employees` que estén escritas como texto se convierten a fechas reales para que usen el formato. El valor no cambia. El formato se cambia en `ATTENDANCE.dateFormat` y `ATTENDANCE.birthdayFormat`.

### `Config`

| Celda | Contenido | Formato |
|---|---|---|
| `B2` | Fecha a procesar con `runAttendanceForDate`. | `YYYY-MM-DD` |
| `B3` | Frases adicionales de asistencia, separadas por coma. | Texto |
| `B4` | Espacio de Chat que se lee. | `spaces/XXXX` |
| `B5` | Hora límite. | `HH:mm`, sin segundos |
| `B6` | Correos del reporte, separados por coma o punto y coma. Vacía = no se envía. | Texto |
| `B8` | Correos de RH que confirman las vacaciones (`HR Emails`), separados por coma o punto y coma. Por defecto `beneficiosgch@s4learning.com`. Ver sección 16. | Texto |
| `B9` | Frases con las que RH confirma el registro (`HR Confirmation Phrases`), separadas por punto y coma. Por defecto `registradas correctamente en el sistema`. | Texto |
| `B10` | Responder en el hilo cuando las fechas de una solicitud no coinciden (`Reply To Invalid Requests`): `YES` o `NO`. Por defecto `YES`. | Texto |
| `B13` | Mover a la papelera de Gmail el hilo de una solicitud ya aprobada por RH (`Trash Approved Request Emails`): `YES` o `NO`. Por defecto `YES`. Ver sección 16. | Texto |
| `B12` | Destinatarios del aviso de que la pestaña `WhatsApp` se queda sin registros (`WhatsApp Alert Emails`), separados por coma o punto y coma. Vacía = la cuenta que ejecuta el script. `NO` = no enviar. | Texto |
| `B11` | Destinatarios del correo de resumen de `registerVacationsFromEmail` (`Vacation Summary Emails`), separados por coma o punto y coma. Vacía = la cuenta que ejecuta el script. `NO` = no enviar. | Texto |
| `B7` | Empleados exentos de reportar asistencia (`Exempt Employees`). Vacía = nadie está exento. | Nombres separados por coma, punto y coma o salto de línea |

Las celdas `B2:B13` se fuerzan a formato texto para que Sheets no convierta la fecha ni la hora.

**Lista de áreas (`C2:C50`).** La columna `C` (encabezado `Areas`) guarda las áreas disponibles, una por celda. Alimenta la lista desplegable de `Employees!E`. Escríbelas a mano; el script solo crea el encabezado.

**Empleados exentos (`B7`).** Escribe los nombres tal como aparecen en `Employees!B` (no importan mayúsculas ni acentos), por ejemplo `González Rodríguez Joel; Carrillo Vélez Betzy`. Estas personas quedan con estado `EXEMPT`:

- No cuentan como `NO CHECK-IN` ni como tarde, aunque no escriban nada. Si escriben su entrada, se conserva su hora solo como referencia.
- `EXEMPT` tiene prioridad sobre `HOLIDAY` y `ON VACATION`.
- No aparecen en el correo ni en el dashboard, y en la pestaña del mes llevan una `E` verde azulado.
- Se siguen relacionando por nombre: si cambia el nombre en `Employees`, actualiza también `B7`. Un nombre de `B7` que no coincide con ningún empleado activo deja una advertencia en el registro.
- Para quitar la exención, borra el nombre de `B7`. Las filas de días ya procesados conservan `EXEMPT` hasta que los reprocesas con `runAttendanceForDate`.

### `Employees`

Columnas: `Google Chat User ID`, `Employee Name`, `Active`, `Country`, `Area`, `Birthday`, `Email`.

- Los valores que cuentan como activo son vacío, `TRUE`, `YES`, `SI`, `SÍ` y `1`.
- `Country` es `MX` o `CO` (lista desplegable). Vacío equivale a `MX`. Define qué festivos aplican al empleado.
- `Area` es una lista desplegable con las áreas de `Config!C2:C50`. Solo se usa en el correo. Es opcional y la validación solo advierte. `importEmployeesFromChat` la deja vacía en los empleados nuevos.
- `Email` es el correo del empleado. Se captura a mano y sirve para identificar al remitente de las solicitudes de vacaciones por correo (sección 16). `importEmployeesFromChat` la deja vacía.
- `Birthday` es la fecha de cumpleaños, con selector de calendario (doble clic en la celda) y formato legible sin día de la semana, por ejemplo `15 mar 1990`. Solo cuentan el mes y el día, así que el año puede ser cualquiera. También se leen fechas escritas como `15/03/1990` o `15 de marzo de 1990`. Es opcional y la validación solo advierte. Una fecha ilegible deja una advertencia en el registro. Solo cuentan los empleados activos. Quien nació un 29 de febrero se felicita el 28 de febrero en los años no bisiestos.
- No puede haber IDs repetidos: si los hay, la ejecución se detiene.

### `Attendance`

Columnas: `Date`, `Google Chat User ID`, `Employee`, `Status`, `First Check-in`, `Message ID`. Tiene un filtro en el encabezado: usa la flecha de `Date` para ver un día y la de `Employee` para ver a una persona; se pueden combinar. Cada ejecución recrea el filtro para que cubra todas las filas y conserva los criterios que tenías activos.

### `Vacations`

Columnas: `Employee`, `Start Date`, `End Date`, `Status`, `Progress`, `Source` y `Notes`. Los encabezados están en inglés y los valores de `Status` y `Progress` en español.

- `Status` es una lista cerrada: `APROBADO`, `PENDIENTE`, `RECHAZADO`. Las filas con los valores antiguos en inglés (`APPROVED`, `PENDING`, `REJECTED`) se convierten solas a español al ejecutar `setupAttendanceTracker` o `postDailyNotice`. El script también reconoce `APPROVED` si alguien lo escribe.
- Solo las filas `APROBADO` cuyo rango incluye la fecha procesada cuentan. Las demás se ignoran y el empleado sigue el flujo normal.
- `Start Date` y `End Date` tienen selector de calendario (doble clic en la celda) y se muestran en formato legible, por ejemplo `vie 20 nov 2026` (el idioma de los nombres depende de la configuración regional del Sheet). Inicio y fin están incluidos; para un solo día, la misma fecha en ambas. La validación solo advierte: también se leen fechas escritas o pegadas como texto `YYYY-MM-DD`.
- El empleado se relaciona **por nombre** con `Employees` (sin importar mayúsculas ni acentos). La columna `Employee` tiene lista desplegable con los nombres.
- Una fila `APROBADO` con fechas inválidas o sin nombre **detiene** la ejecución e indica la fila. Si el nombre no existe en `Employees`, solo se registra una advertencia.
- Esta pestaña también alimenta el aviso diario de Chat (sección 15).
- **`Source` y `Notes`** (columnas F y G) las llena el registro por correo (sección 16): `Source` es el enlace al hilo de Gmail y `Notes` los avisos de la revisión. Las notas del script empiezan con `⚠`; una nota que escribas tú sin ese símbolo nunca se sobrescribe. La limpieza automática las mueve junto con su fila.
- **`Progress`** (columna E) se calcula sola con una fórmula y se actualiza cada día. No se edita a mano: `setupAttendanceTracker` la reescribe.

  | Valor | Significado |
  |---|---|
  | `POR INICIAR` | `APROBADO` y aún no empieza. |
  | `EN CURSO` | `APROBADO`, ya empezó y todavía no es su último día. |
  | `COMPLETADA` | `APROBADO` y hoy es su último día, o ya pasó. Una vacación de un solo día queda `COMPLETADA` el mismo día en que se avisa; una del 20 al 25 está `EN CURSO` del 20 al 24 y `COMPLETADA` el 25. |
  | `-` | `PENDIENTE` o `RECHAZADO`. |
  | `REVISAR FECHAS` | Las fechas no se pueden leer. |

- **Limpieza automática.** Cada vez que corre `postDailyNotice` (incluso a mano), se eliminan las filas cuya **fecha de fin** es de hace un mes o más (`VACATION_RETENTION_MONTHS`), sea cual sea su `Status`. Con hoy 23 de diciembre, una vacación que terminó el 23 de noviembre se elimina hoy; una del 20 al 25 de noviembre se elimina el 25 de diciembre. Cuenta la fecha de fin, no la fecha en que se pidió. Las filas con fecha de fin vacía o ilegible no se eliminan. Las filas que quedan conservan su orden y se suben para no dejar huecos; la columna `Progress`, las listas desplegables y los colores no se alteran. Cada fila eliminada queda escrita en el registro de ejecución (`Vacation removed | nombre | inicio | fin | estatus`) y se puede recuperar desde *Archivo → Historial de versiones*. La función no hace nada en sábado ni domingo, así que la limpieza tampoco: si el día cae en fin de semana, la fila se elimina el siguiente día hábil.
- **Colores.** `Status`: `APROBADO` verde, `PENDIENTE` ámbar, `RECHAZADO` rojo. `Progress`: `POR INICIAR` azul, `EN CURSO` índigo, `COMPLETADA` gris. Las filas completadas tienen el texto gris y las demás filas alternan un fondo muy claro. Son reglas de formato condicional: `setupAttendanceTracker` reemplaza las suyas y conserva las que hayas agregado tú.

### `Holidays`

Columnas: `Date`, `Country`, `Name`.

- `Date` tiene selector de calendario (doble clic en la celda) y se muestra en formato legible, por ejemplo `vie 1 ene 2027`. Las fechas escritas como texto (`2027-01-01`) se convierten a fechas reales. `Country` es `MX`, `CO` o `ALL` (aplica a todos los países). `Name` es el nombre del festivo.
- `importHolidays` la llena desde los calendarios públicos de Google. Después puedes editarla a mano para añadir o quitar festivos.
- Una fila con fecha o país inválidos **detiene** la ejecución e indica la fila.
- Si no hay festivos cargados para el año procesado, la ejecución continúa y deja una advertencia.
- **`Status`** (columna D) no se edita a mano. Los festivos con fecha anterior a hoy quedan `CONCLUIDO`, con el texto en gris claro y el estado en una etiqueta gris, igual que las vacaciones completadas. Los de hoy y los futuros quedan vacíos. Lo escribe `runDailyAttendance` en cada ejecución diaria, además de `setupAttendanceTracker` y `importHolidays`.
- **Limpieza automática.** En cada ejecución de `runDailyAttendance` se eliminan los festivos de hace un año o más: un festivo del 25 de diciembre de 2025 se elimina el 25 de diciembre de 2026 (`HOLIDAYS_RETENTION_MONTHS`, 12 meses). Una fila con fecha vacía o ilegible no se elimina. Las filas que quedan suben para no dejar huecos y cada fila eliminada queda en el registro de ejecución (`Holiday removed | ...`); se puede recuperar desde *Archivo → Historial de versiones*. La actualización y la limpieza ocurren al final de la ejecución, cuando ya se tomó la asistencia y se envió el correo, y solo en la ejecución diaria: `runAttendanceForDate` no las hace, para no perder festivos al reprocesar una fecha antigua.

### `WhatsApp`

Columnas: `NOMBRE`, `FECHA` y `Status`. Indica quién atiende los mensajes de WhatsApp cada día. Ver sección 15.

### Pestañas mensuales

`setupAttendanceTracker` crea una por mes del año en curso (por ejemplo `Noviembre 2026`). Si procesas una fecha de otro año, esa pestaña se crea al momento.

- Una fila por empleado (columna A) y una columna por **día hábil** (lunes a viernes), con encabezado `DD/MM/YYYY`.
- `X` verde: entrada a tiempo. `X` roja: entrada tarde. `V`: vacaciones. `F` gris: festivo. `E` verde azulado: exento. Celda vacía: sin registro.
- Si procesas un sábado o domingo con `runAttendanceForDate`, no se escribe nada en la pestaña del mes (queda una advertencia en el registro). `Attendance` sí se actualiza.
- Los empleados nuevos se agregan al final en la siguiente corrida. Quienes no están en `Employees` no aparecen aquí.

### `Dashboard` y `DashData`

`Dashboard` muestra tarjetas, cinco gráficas, dos rankings y una tabla por empleado. `DashData` guarda una fila por empleado y día, y alimenta las fórmulas. No hay que editar `DashData`.

- Los filtros están en `Dashboard!B3:B5` (mes, país y empleado). Funcionan con fórmulas: al cambiar un filtro se actualiza al instante, sin ejecutar nada.
- El script escribe los datos y las fórmulas en cada ejecución de asistencia (o con `refreshDashboard`).
- Reglas de cálculo:
  - Sábados y domingos no cuentan.
  - Vacaciones y festivos no cuentan como falta ni bajan los porcentajes: se muestran aparte.
  - `% asistencia` = (a tiempo + tarde) / (a tiempo + tarde + sin registro).
  - `% puntualidad` = a tiempo / (a tiempo + tarde).
  - "Tarde" usa la hora límite de `Config!B5` vigente en la última ejecución.
  - El país sale de `Employees!D` actual, no el de la fecha.
  - `PRESENT - NOT ON ROSTER` y `EXEMPT` no se incluyen.

---

## 8. Cómo se detecta un mensaje de asistencia

Un mensaje cuenta cuando **empieza** con una frase válida. Las frases válidas son las de `Config!B3` más las integradas (`buen dia`, `buenos dias`, `buenas dias`, `buenas`, `good morning`, `good day`, `presente`, `entrada`, `reporto entrada`, `reporto mi entrada`).

| Regla | Ejemplo que cuenta |
|---|---|
| Ignora mayúsculas, acentos, signos y emojis | `¡Buenos días!`, `Buen día 🤟` |
| Permite palabras antes del saludo | `Muy buenos dias`, `Hola, buen día` |
| Permite texto después | `Buen día, reporto mi entrada.`, `Buenos días !! Excelente jueves !!` |
| Tolera errores pequeños | `Gooday`, `Buenooos días` |

No cuenta:

- Si la frase aparece en medio del texto: `Que tengan un excelente día`.
- `Buenas tardes` y `Buenas noches`.
- Respuestas como `Enterado` o `Gracias`.

Si un empleado quedó como `NO CHECK-IN` pero escribió algo ese día, el registro de ejecución muestra una línea `NO CHECK-IN but wrote messages | nombre | texto`. Úsala para descubrir frases que faltan y agrégalas en `Config!B3`.

Limitación: cualquier mensaje que empiece con un saludo cuenta como asistencia, aunque sea una respuesta a otra conversación.

---

## 9. Reporte por correo

- Se envía al final de cada ejecución de asistencia (diaria o por fecha) a los correos de `Config!B6`.
- Solo se envía si hay al menos una persona tarde o sin registro. Si todos llegaron a tiempo, no se manda nada.
- Contiene: fecha, hora límite, totales (a tiempo, tarde, vacaciones, festivo y sin registro), tabla de llegadas tarde con empleado, área, país, hora y retraso, tabla de quienes no registraron entrada con empleado, área y país, tabla de quienes están de vacaciones con empleado, área y país (solo si hay alguien), tabla "Cumpleaños de hoy" con empleado, área y país (solo si alguien cumple años hoy), y un botón para abrir la hoja.
- Cada sección y tarjeta del correo lleva un emoji: 📋 encabezado, ✅ a tiempo, ⏰ tarde, 🌴 vacaciones, 🎌 festivo, ⚠️ sin registro, 🎂 cumpleaños y 📊 botón de la hoja. La versión de texto del correo no los usa. Si prefieres otros, se cambian en `sendAttendanceReport_`.
- El área sale de `Employees!E` y el país de `Employees!D`. Ambos aparecen en las tablas de llegadas tarde, sin registro y vacaciones, como etiquetas de color. Quien no tenga área asignada aparece como "Sin área" en gris. La tabla sigue ordenada por hora de llegada, sin agrupar por área.
- Colores: cada área toma un color según su posición en `Config!C2:C50` (hay 6 colores y la séptima área repite el primero), así que conviene no reordenar esa lista. El país tiene color fijo (México azul cielo, Colombia amarillo). Los colores se editan en `ATTENDANCE.colors` (`areaPalette`, `countryColors`, `neutralBadge`).
- Festivos: si hoy hay festivo, el correo muestra una tarjeta de "Festivo" con el conteo y un recuadro `🎌 Festivo hoy` con la bandera, el país, el nombre y cuántos empleados lo tienen (`🇨🇴 Colombia: Navidad (12 empleados)`). Si el siguiente día hábil es festivo, agrega un recuadro `📆 Festivo mañana` (o `Festivo el lunes 21 de diciembre` si salta el fin de semana), sin conteo. Salen de la pestaña `Holidays`, igual que en el aviso de Chat. Como el correo solo se envía si hay alguien tarde o sin registro, un festivo no hace que se envíe por sí solo.
- Las personas de vacaciones o con festivo no aparecen como "sin registro". Las de vacaciones se listan aparte, en la sección "De vacaciones", que solo aparece si hay alguien. No se muestran sus fechas de regreso.
- La sección de vacaciones y la de cumpleaños no hacen que se envíe el correo: sigue enviándose solo si hay alguien tarde o sin registro.
- Los cumpleaños se calculan para la fecha procesada. Si procesas un día pasado con `runAttendanceForDate`, el correo muestra los de esa fecha.
- **Lunes:** además de los cumpleaños del lunes, se incluyen los del sábado y el domingo anteriores. La sección pasa a llamarse "Cumpleaños de hoy y del fin de semana" (o "del fin de semana" si ese lunes nadie cumple) y la tabla agrega la columna "Día" (`Hoy`, `sábado 10/01`, `domingo 11/01`).
- **Se envía en cada ejecución.** Si corres el mismo día dos veces, llegan dos correos.
- Un correo mal escrito en `B6` detiene la ejecución antes de escribir datos.
- La primera vez que corra una ejecución con correos configurados, Google pedirá permiso para enviar correo.
- El correo sale desde la cuenta que ejecuta el script.

---

## 10. Cada cuánto ejecutar

| Cuándo | Qué hacer |
|---|---|
| Una sola vez | `testConnection`, `setupAttendanceTracker`, `importEmployeesFromChat`, `importHolidays` y configurar el webhook (sección 15). |
| Cada día hábil | `runDailyAttendance`, **después** de la hora límite o al cerrar la jornada. Si corre antes de que todos escriban, los que faltan aparecen como `NO CHECK-IN` y el correo los incluye. Conviene dejarla en un activador. |
| Cada día hábil, por la mañana | `postDailyNotice`, en su propio activador. Publica el aviso de WhatsApp y vacaciones. |
| Cuando entren personas nuevas al espacio | `importEmployeesFromChat`. Revisa su `Country`. Después, si hace falta, ejecuta de nuevo la asistencia. |
| Cuando alguien salga del espacio | Cambiar a mano su columna `Active` a `FALSE` en `Employees`. El script no lo hace solo. |
| Cada año nuevo | `importHolidays` (también carga el año siguiente) y, opcional, `setupAttendanceTracker` para crear de golpe las 12 pestañas. |
| Para corregir o recalcular un día pasado | Escribir la fecha en `Config!B2` y ejecutar `runAttendanceForDate`. No publica en Chat. |

Re-ejecutar el mismo día es seguro: solo se reemplazan las filas de esa fecha y el resto del historial se conserva. Pero **las ediciones manuales a esas filas, y a la celda del empleado en la pestaña del mes, se sobrescriben**.

### Activadores diarios

Son dos activadores independientes. En Apps Script abre **Activadores** → **Agregar activador**, elige el tipo *Basado en tiempo* → *Temporizador diario* y crea:

| Función | Hora sugerida |
|---|---|
| `runDailyAttendance` | Posterior a la hora límite de entrada. |
| `postDailyNotice` | La que prefieras para el aviso, por ejemplo temprano por la mañana. No depende de la asistencia. |

Apps Script ejecuta cada activador en cualquier momento dentro de la hora elegida. Ambas funciones no hacen nada en fin de semana. Los festivos de asistencia se resuelven por la pestaña `Holidays` y el país de cada empleado. El aviso de Chat se publica aunque sea festivo y lo anuncia (sección 15), pero no cuenta los festivos al calcular la ventana de vacaciones.

---

## 11. Errores frecuentes

| Mensaje | Causa y solución |
|---|---|
| `Cannot access spreadsheet: ...` | `spreadsheetId` incorrecto o la cuenta no tiene acceso al archivo. |
| `Missing required tabs. Run setupAttendanceTracker() first.` | Falta alguna pestaña (`Config`, `Employees`, `Attendance`, `Vacations` o `Holidays`). Ejecuta `setupAttendanceTracker`. |
| `Invalid Config!B4 space ID.` | `B4` debe tener el formato `spaces/XXXX`. |
| `Type the date to process in Config!B2 (YYYY-MM-DD).` | Ejecutaste `runAttendanceForDate` con `B2` vacía. |
| `Config!B2 must use YYYY-MM-DD.` / `Invalid attendance date.` | Fecha mal escrita o inexistente en `B2`. |
| `Config!B5 must contain a time such as 09:15.` | `B5` debe ser `HH:mm`, sin segundos. |
| `Config!B6 has an invalid email: ...` | Algún correo de `B6` no es válido. |
| `Duplicate employee ID: ...` | Hay un ID repetido en `Employees`. |
| `Employees!D (Country) is missing.` | Falta la columna `Country`. Ejecuta `setupAttendanceTracker`. |
| `Employees row N: Country must be MX or CO.` | País no reconocido en `Employees!D`. |
| `Vacations row N: ...` | Una fila `APROBADO` tiene datos inválidos (nombre vacío, fechas con otro formato o inicio posterior al fin). |
| `Holidays row N: date must use YYYY-MM-DD.` / `Country must be MX, CO or ALL.` | Fila inválida en `Holidays`. Corrígela. |
| `Holiday calendar for X is not available...` | La cuenta no ve el calendario de festivos del país. En Google Calendar agrégalo desde *Otros calendarios → Explorar calendarios de interés → Festivos* y repite `importHolidays`. |
| `Another attendance execution is running.` | Hay otra ejecución en curso. Espera y vuelve a intentarlo. |
| Error de la API de Chat o de autorización | Revisa que el servicio `Chat` v1 esté agregado, que aceptaste los permisos y que tu cuenta pertenece al espacio. |

Los errores del aviso de Chat están en la sección 15.

---

## 12. Limitaciones conocidas

- La ejecución diaria omite sábados y domingos. `runAttendanceForDate` los procesa, pero no escribe la pestaña del mes.
- Los festivos salen de calendarios públicos de Google. Hay que revisarlos y completarlos a mano si falta alguno.
- `Vacations`, `WhatsApp` y las pestañas mensuales relacionan al empleado por nombre. Si cambia un nombre, aparecerá una fila nueva y la anterior quedará sin actualizar.
- Los empleados inactivos no generan fila, aunque escriban su entrada.
- Quienes escriben sin estar en `Employees` aparecen en `Attendance` (en azul), pero no en las pestañas mensuales ni en el dashboard.
- Las listas desplegables de `Employees`, `Vacations`, `Holidays` y `WhatsApp` cubren hasta la fila 1000.
- `Attendance` se reescribe en cada ejecución (se borra el contenido y se vuelve a escribir). Si necesitas recuperar datos, usa *Archivo → Historial de versiones* en Google Sheets.
- El ID del Sheet y el espacio de Chat están escritos en el código. Para usarlo con otro archivo o espacio hay que editarlos.
- El corte de hora compara al segundo, sin tolerancia.
- El aviso de Chat se publica en el grupo del webhook, no en el espacio de `Config!B4`.
- Las vacaciones terminadas hace 1 mes o más se eliminan de `Vacations`. Si reprocesas con `runAttendanceForDate` un día anterior a esa ventana, esas personas ya no figuran de vacaciones y saldrían como `NO CHECK-IN`.

---

## 13. Estado de las pruebas

`v10.js` pasa la verificación de sintaxis de Node (`node --check`). El lector de fechas de la pestaña `WhatsApp` se probó con ejemplos locales. **El resto no se ha ejecutado contra Google Chat ni en Apps Script real** (aviso por webhook, festivos, dashboard). Antes de usarlo en producción, pruébalo en una copia del Google Sheet con una fecha pasada que conozcas y compara el resultado con el chat.

---

## 14. Historial de versiones

| Archivo | Cambios |
|---|---|
| `v1.js` | Versión original. |
| `v2.js` | Rango del día con la zona horaria (sin `-06:00` fijo), formato texto forzado en `Config` y colores leídos de `ATTENDANCE.colors`. |
| `v3.js` | Pestaña `Vacations` y estado `ON VACATION`. |
| `v4.js` | `Config!B2` vacía procesa el día de hoy. |
| `v5.js` | Filtro en `Attendance` por fecha y empleado. |
| `v6.js` | Una pestaña por mes con `X` verde/roja y `V`. |
| `v7.js` | Detección flexible de mensajes y reporte de mensajes ignorados. |
| `v8.js` | Reporte por correo (`Config!B6`). |
| `v9.js` | Correo con diseño mejorado: resumen, tablas, retraso y botón. |
| `v10.js` | Registro de vacaciones desde Gmail (`previewVacationEmails`, `registerVacationsFromEmail`). `runDailyAttendance` (hoy, sin fines de semana) y `runAttendanceForDate` (fecha de `B2`). País por empleado y pestaña `Holidays` con estado `HOLIDAY`. Dashboard. Pestaña `WhatsApp` y aviso diario al grupo de Chat por webhook (`postDailyNotice`, con su propio activador). Empleados exentos en `Config!B7`. Columna `Birthday` en `Employees` con sección de cumpleaños en el correo y en el aviso de Chat. Columna `Area` en `Employees` (lista en `Config!C`) y área en la tablas de llegadas tarde, sin registro y vacaciones del correo (con país y etiquetas de color), que ahora incluye la sección "De vacaciones". |

---

## 15. Aviso diario en Google Chat

La función `postDailyNotice` publica un mensaje en el grupo de asistencia con estos datos:

- Quién atiende los mensajes de WhatsApp hoy.
- Quién está de vacaciones hoy.
- Quién empezará vacaciones en los próximos 3 días hábiles (lunes a viernes).
- Si hoy o el siguiente día hábil es festivo en México o Colombia (pestaña `Holidays`), en las secciones `🎌 Festivo hoy` y `📆 Festivo mañana`.
- Quién cumple años hoy (`Employees!F`), en la sección `🎂 Cumpleaños de hoy`. Los lunes también aparecen quienes cumplieron años el sábado o el domingo anteriores, con la leyenda `cumplió el sábado 10/01`.

Ejemplo:

```
📣 *AVISOS DEL DÍA*
📅 _lunes 5 de enero de 2026_
━━━━━━━━━━━━━━━━━━━━

💬 *WhatsApp hoy*
👤 González Rodríguez Joel

🌴 *De vacaciones hoy*   `1`
▫️ Ana López  —  _hasta el 14/01/2026_

⏳ *Próximas vacaciones*   `1`
▫️ Luis Pérez  —  inicia el _jueves_, del 08/01/2026 al 12/01/2026

🎂 *Cumpleaños de hoy*   `1`
🎉 Ana López

━━━━━━━━━━━━━━━━━━━━
```

Un lunes con cumpleaños del fin de semana, esa sección queda así:

```
🎂 *Cumpleaños de hoy y del fin de semana*   `3`
🎉 Pedro Ruiz  —  _cumplió el sábado 10/01_
🎉 Laura Gómez  —  _cumplió el domingo 11/01_
🎉 Ana López
```

Es texto con el formato de Chat: lo que va entre `*asteriscos*` sale en negrita, entre `_guiones bajos_` en cursiva y entre acentos graves en monoespacio (los contadores). Cada sección lleva un emoji y solo aparecen las secciones que tienen datos. Los caracteres `* _ ~` `` ` `` `<` y `>` se quitan de los nombres para que no rompan el formato.
Reglas:

- Es independiente de la asistencia: `runDailyAttendance` y `runAttendanceForDate` no publican nada. Tiene su propio activador.
- No hace nada en sábado ni domingo.
- Si no hay festivo, asignación de WhatsApp, vacaciones ni cumpleaños, no se publica nada. Un día con solo un festivo o solo cumpleaños sí publica.
- **Festivos.** Salen justo debajo del encabezado, con la bandera, el país y el nombre que tengas en `Holidays`. Una fila con país `ALL` muestra los dos países. "Festivo mañana" se refiere al siguiente día hábil: de lunes a jueves dice `mañana`, y un viernes dice por ejemplo `Festivo el lunes 21 de diciembre`. Si `Holidays` tiene una fila inválida, los festivos se omiten con una advertencia y el resto del aviso se publica. Para que aparezcan hay que tener `Holidays` cargada (`importHolidays`).
- Solo cuentan las vacaciones `APROBADO` de la pestaña `Vacations`.
- **Ventana de aviso.** Una vacación aparece en "Próximas vacaciones" todos los días hábiles desde que faltan 3 días hábiles hasta el día anterior a su inicio. Ejemplo: si alguien empieza el jueves, se anuncia el lunes, martes y miércoles; el jueves ya sale en "De vacaciones hoy". Así una vacación aprobada con poca anticipación también se anuncia. Las ordena por fecha de inicio y cada línea indica el día de la semana en que empieza.
- Si una vacación empieza en fin de semana, cuenta como si empezara el lunes para decidir cuándo avisarla, pero la línea muestra sus fechas reales. No considera la pestaña `Holidays` al contar los 3 días.
- El mensaje no empieza con un saludo, para que `runAttendance` no lo confunda con una entrada.
- Si el envío falla, la ejecución termina con el error en el registro.
- Para cambiar la anticipación, edita `VACATION_NOTICE_DAYS_AHEAD`.

### Pestaña `WhatsApp`

La crea `setupAttendanceTracker`. Columnas: `NOMBRE`, `FECHA` y `Status`.

- `NOMBRE` tiene una lista desplegable con los nombres de `Employees`. La validación solo advierte, no bloquea.
- `FECHA` tiene selector de calendario (doble clic en la celda) y se muestra en formato legible, por ejemplo `lun 5 ene 2026`. El script también lee fechas escritas como texto (`2026-01-05`, `05/01/2026`, `5 de enero de 2026`).
- Si hay varias filas con la misma fecha, salen todos los nombres.
- Los registros alternan un fondo muy claro, igual que en `Vacations`, y la fecha va centrada. Es una regla de formato condicional que `setupAttendanceTracker` reemplaza; las reglas que agregues tú se conservan.
- **`Status`** (columna C) no se edita a mano. Lo escriben `postDailyNotice` (cada día hábil), `setupAttendanceTracker` y `refreshWhatsappTab` (ambos sin publicar ni limpiar). El script recuerda en la propiedad `WHATSAPP_NOTICE_DATE` el día en que se publicó el aviso, para no volver a marcar `EN CURSO` la fecha de hoy si ya se avisó. `postDailyNotice` no hace nada en sábado ni domingo, así que ese día el `Status` no se actualiza solo:

  | Valor | Cuándo |
  |---|---|
  | `CONCLUIDO` | La fecha ya pasó, o es hoy y el aviso de Chat ya se publicó. |
  | `EN CURSO` | La fecha es hoy y el aviso todavía no se ha publicado. |
  | `POR INICIAR` | La fecha es la del siguiente día hábil (mañana; un viernes, el lunes y los días entre medio). |
  | vacío | Fechas más adelante, o fecha ilegible. |

- **Colores.** `CONCLUIDO` va en gris (el nombre y la fecha también pasan a gris claro, como las vacaciones completadas), `EN CURSO` en índigo y `POR INICIAR` en azul.
- **Limpieza automática.** Cada vez que corre `postDailyNotice` se eliminan los registros de hace un mes o más: con hoy 11 de diciembre, el registro del 11 de noviembre se elimina hoy (`WHATSAPP_RETENTION_MONTHS`). Una fila con fecha vacía o ilegible no se elimina. Las filas que quedan suben para no dejar huecos y cada fila eliminada queda en el registro de ejecución (`WhatsApp record removed | ...`). Se puede recuperar desde *Archivo → Historial de versiones*.
- **Aviso por correo cuando se acaban los registros.** Si solo queda un registro vigente (de hoy o posterior), o ninguno, se envía un correo avisando que ya no hay asignaciones para los demás días. Llega a `Config!B12` (vacío = la cuenta que ejecuta el script, `NO` = no enviar) y se envía como máximo una vez al día mientras siga así. Si la pestaña no tiene ningún registro con fecha, no avisa.
- Una fila con fecha ilegible o sin nombre se omite y deja una advertencia en el registro.
- El nombre no se valida contra `Vacations`: si la persona asignada está de vacaciones, el aviso no lo señala.
- Si actualizas desde una versión con columna `DIA`, `setupAttendanceTracker` la elimina con su contenido.

### Configurar el webhook

Google Chat no permite publicar con la API desde una cuenta de usuario sin crear una app de Chat en Google Cloud (error `Google Chat app not found`). Por eso el aviso usa un webhook entrante.

1. En el grupo de asistencia abre *Apps e integraciones → Webhooks*, crea uno y copia la URL.
2. En Apps Script, ve a *Configuración del proyecto → Propiedades de la secuencia de comandos* y añade:
   - Propiedad: `CHAT_WEBHOOK_URL`
   - Valor: la URL completa del webhook.
3. Copia `v10.js` y `appsscript.json` al proyecto. El manifiesto debe incluir el scope `https://www.googleapis.com/auth/script.external_request` (y `https://mail.google.com/` si usas la sección 16).
4. Ejecuta `postDailyNotice` a mano y acepta el permiso nuevo. Esa función publica el aviso de hoy y sirve de prueba.
5. Crea un activador diario para `postDailyNotice` (sección 10).

Notas de seguridad:

- La URL incluye una clave y un token que permiten publicar en el grupo. No la escribas en el código ni la compartas. Está solo en las propiedades del script.
- Si la URL se expone, borra el webhook en el grupo y crea uno nuevo.
- El mensaje sale con el nombre del webhook, no con el de tu cuenta.
- El webhook debe crearse en el grupo donde quieres el aviso. No usa `Config!B4`: publica donde apunte el webhook.

### Errores del aviso

| Mensaje | Causa y solución |
|---|---|
| `Missing script property CHAT_WEBHOOK_URL` | Falta la propiedad del script. Agrégala (ver arriba). |
| `Chat webhook returned HTTP 4xx` | La URL es incorrecta o el webhook fue borrado. Crea uno nuevo y actualiza la propiedad. |
| `Missing required tabs...` | Falta la pestaña `Vacations`. Ejecuta `setupAttendanceTracker`. |

---

## 16. Solicitudes de vacaciones y cupones por correo (Gmail)

El script lee en Gmail los correos con asunto `Solicitud de vacaciones` o `Solicitud de Cupones`, identifica al empleado, valida las fechas y registra la vacación o el cupón en `Vacations`. Los cupones (días de descanso que ofrece la empresa sin usar las vacaciones) son vacaciones y siguen exactamente el mismo proceso: se leen, se validan, se registran y se aprueban igual. La aprueba cuando RH confirma en el mismo hilo.

### Formato del correo que se espera

```
Inicio de vacaciones: 04 de Enero del 2027
Fin de vacaciones: 11 de Enero del 2027
Regreso de vacaciones: 12 de Enero del 2027
Total: 6 días
```

Las etiquetas se leen sin importar mayúsculas, acentos, negritas ni viñetas. Pueden ir con dos puntos (`Inicio de vacaciones: 06 de Enero del 2027`), sin ellos o separadas por tabuladores o barras (como llegan las tablas del correo), o con el valor en la línea siguiente. Las fechas se aceptan como `04 de Enero del 2027`, `4 de enero de 2027`, `06 Enero 2027`, `6 ene 2027` (el mes puede ir abreviado a tres letras o más) y `04/01/2027`. Solo se lee lo que el remitente escribió: el texto citado de respuestas anteriores se ignora.

### Cómo decide

1. **Qué correos revisa.** Los hilos con esos asuntos (los asuntos están en `ATTENDANCE.vacationEmail.subjects`) recibidos en los últimos 14 días (`ATTENDANCE.vacationEmail.lookbackDays`). El script solo ve el buzón de la cuenta que lo ejecuta, así que esa cuenta tiene que recibir los hilos completos (empleado y RH).
2. **Una solicitud por mensaje.** Gmail agrupa en un mismo hilo los correos con el mismo asunto, así que cada mensaje con las fechas se trata como una solicitud distinta.
3. **Empleado.** Por el correo del remitente contra `Employees!G` (`Email`). Un remitente desconocido no se registra.
4. **Identidad de una vacación.** `empleado + fecha de inicio + fecha de fin`. Si ya existe esa fila (también si la escribiste a mano) se actualiza; si no, se crea. Procesar los mismos correos varias veces no duplica nada.
5. **Estado.** `PENDIENTE` al llegar la solicitud. Pasa a `APROBADO` cuando alguien de `Config!B8` responde en el hilo con una frase de `Config!B9` (la frase debe estar en lo que RH escribió, no en el texto citado). La comparación ignora mayúsculas y acentos y tolera género y número: la frase `registradas correctamente en el sistema` también reconoce `ha sido registrado correctamente en el sistema`. Si RH usa una redacción distinta, agrégala en `Config!B9` separada por punto y coma. Solo cambia de `PENDIENTE` a `APROBADO`: una fila con cualquier otro estado, por ejemplo `RECHAZADO` puesto a mano, no se toca.
6. **Qué confirmación corresponde a qué solicitud.** Si el correo de RH cita las fechas, se usa la solicitud que coincide. Si no cita nada, la última solicitud anterior a esa respuesta. Dos solicitudes en un mismo hilo se confirman por separado.

### Validaciones
| Qué | Resultado |
|---|---|
| Falta el inicio o el fin, o no se entienden | No se registra (`NEEDS REVIEW`) y se responde en el hilo (ver abajo) |
| El inicio es posterior al fin | No se registra (`NEEDS REVIEW`) y se responde en el hilo (ver abajo) |
| Remitente sin empleado en `Employees!G` | No se registra (`NEEDS REVIEW`) |
| El regreso no es el siguiente día hábil después del fin | Se registra con nota `⚠` |
| El total no coincide con los días hábiles (lunes a viernes) entre inicio y fin | Se registra con nota `⚠`. No descuenta festivos |
| Se traslapa con otra solicitud del mismo empleado | Se registra con nota `⚠` en la nueva. La fila anterior no se modifica |
| Falta la confirmación de RH | `PENDIENTE` con nota `⚠` |
| El fin ya está vencido para la limpieza (`VACATION_RETENTION_MONTHS`) | Se ignora, para no recrear filas que la limpieza elimina |

### Respuesta automática por fechas incorrectas

Si la solicitud no se puede registrar por sus fechas, el script responde en el mismo hilo, solo a quien la envió. La respuesta enumera el problema y recuerda la estructura esperada. Casos:

| Caso | Línea que aparece en la respuesta |
|---|---|
| Falta la etiqueta o está vacía (`Inicio de vacaciones:` sin fecha) | `Falta la fecha de inicio.` / `Falta la fecha de fin.` |
| La fecha no se entiende | `No se entiende la fecha de fin ("el lunes que viene").` |
| El inicio es posterior al fin | `Las fechas no coinciden: la fecha de inicio (11/01/2027) es posterior a la fecha de fin (04/01/2027).` |

Si faltan las dos, la respuesta lista las dos.

- **Mensaje sin ninguna etiqueta.** Un mensaje nuevo (asunto sin `Re:`) de un empleado conocido, con el asunto `Solicitud de vacaciones` pero sin las etiquetas de fecha, se trata como solicitud incompleta y recibe respuesta. Las respuestas con `Re:` (del jefe, de RH o de otros empleados) no se consideran solicitudes.
- **Solo en `registerVacationsFromEmail`.** La simulación no envía nada: escribe `REPLY to ...` en el registro.
- **Una vez por solicitud.** El mensaje lleva una marca (`[Aviso automático: solicitud de vacaciones con fechas incorrectas]`). Si el hilo ya contiene una respuesta con esa marca posterior a la solicitud, no vuelve a responder. Una corrección enviada después es una solicitud nueva y se evalúa por separado.
- **Solo a empleados conocidos** (correo en `Employees!G`). Un remitente desconocido solo queda en `NEEDS REVIEW`, o ni siquiera se considera solicitud si no trae etiquetas.
- **Interruptor:** `Config!B10` (`YES` o `NO`, con la etiqueta `Reply To Invalid Requests` en `A10`). Si `A10` tiene otra etiqueta, las respuestas quedan desactivadas.
- **Límite:** 10 respuestas por ejecución (`ATTENDANCE.vacationEmail.maxAutoReplies`).
- **Formato.** La respuesta es un correo HTML con el mismo estilo que el reporte de asistencia: encabezado azul ("No pudimos registrar tu solicitud"), cada problema en un recuadro rojo con ⚠️, una sección "📝 Cómo corregirla" con una plantilla para copiar y pegar, y un pie con la marca. La plantilla son cuatro líneas de texto simple (`Inicio de vacaciones: DD de Mes del AAAA`, `Fin de vacaciones: ...`, `Regreso de vacaciones: ...` y `Total: N días`), una por línea y con dos puntos, que es el formato que lee el script. Los valores son marcadores y no fechas reales, así que una plantilla pegada sin editar no se registra: recibe otra respuesta indicando que la fecha no se entiende. Las líneas están en `VACATION_TEMPLATE_LINES`. Lleva también una versión de texto plano para clientes que no muestran HTML.
- **Emojis en el correo.** Los emojis del HTML se envían como referencias numéricas (`&#x1f4dd;`) en lugar del carácter. Con el carácter directo, el emoji 📝 llegó como `������` en las respuestas enviadas con `GmailMessage.reply()`. Lo mismo se aplica al correo del reporte de asistencia.
- **Vista previa.** Ejecuta `sendTestInvalidRequestReply` para recibir un ejemplo en tu propio correo (asunto `[PRUEBA] Respuesta automática de vacaciones`), sin escribir a ningún empleado ni tocar la hoja. Pide el permiso `userinfo.email` para conocer tu dirección.
- La respuesta sale de la cuenta que ejecuta el script, con el nombre "Control de asistencia".
- Otras inconsistencias (regreso o total que no coinciden, traslape) no se responden: quedan como notas `⚠` en `Vacations`.
### Limpieza de la bandeja: papelera de los hilos aprobados

Para no llenar la bandeja, cuando RH confirma una solicitud y la fila queda `APROBADO`, el hilo de Gmail se mueve a la **papelera** en esa misma ejecución de `registerVacationsFromEmail`.

- **Papelera, no borrado permanente.** El hilo se puede recuperar desde la papelera de Gmail durante 30 días; después Gmail lo elimina solo. La columna `Source` apunta a ese hilo, así que pasados los 30 días el enlace deja de abrir.
- **Solo si todas las solicitudes del hilo quedaron aprobadas.** Gmail agrupa en un mismo hilo los correos con el mismo asunto. Si el hilo tiene otra solicitud pendiente, con revisión o sin confirmar, el hilo se conserva. También se conserva si RH confirmó pero la fila tiene otro estado final (por ejemplo `RECHAZADO` puesto a mano).
- **Se eliminan todos los mensajes del hilo,** incluidas las respuestas del jefe ("Adelante") y la confirmación de RH.
- **Interruptor:** `Config!B13` (`YES` o `NO`, con la etiqueta `Trash Approved Request Emails` en `A13`). Si `A13` tiene otra etiqueta, no se envía nada a la papelera.
- **Simulación:** `previewVacationEmails` no mueve nada. Escribe `TRASH thread (...)` en el registro con los hilos que se enviarían a la papelera, para que lo revises antes. Con `B13` en `NO` aparece `TRASH skipped`.
- **Primera vez:** la primera ejecución con `B13` en `YES` envía a la papelera todos los hilos ya aprobados dentro de la ventana de 14 días.
- El correo de resumen indica cuántos hilos se enviaron a la papelera.

### Correo de resumen de cada ejecución

Cuando `registerVacationsFromEmail` corre en un activador no se ve el registro de ejecución, así que al terminar envía un correo con lo que ocurrió:

- **✅ Registradas:** vacaciones nuevas (empleado, fechas, estado y notas).
- **🔄 Actualizadas:** filas que cambiaron, por ejemplo `PENDIENTE → APROBADO` cuando RH confirmó.
- **⚠️ Necesitan revisión:** solicitudes que no se pudieron registrar (remitente desconocido, fechas ausentes o inválidas, confirmación de RH que no coincide con ninguna solicitud). Cada una lleva un enlace al correo.
- **✉️ Respuestas enviadas:** respuestas automáticas por fechas incorrectas.

Reglas:

- **Solo si hay novedades.** Si la ejecución no registró, actualizó ni respondió nada y no hay revisiones nuevas, no se envía nada. Así un activador frecuente no llena el buzón.
- **Revisiones sin repetir.** Una solicitud por revisar sigue igual en cada ejecución hasta que alguien la resuelve. Se informa la primera vez y se vuelve a informar una vez cada 24 horas (`VACATION_REVIEW_REMINDER_HOURS`) mientras siga pendiente. El script lo recuerda en la propiedad `VACATION_REVIEW_SEEN` de las propiedades del script (los avisos se olvidan a los 30 días).
- **Destinatarios:** `Config!B11` (con la etiqueta `Vacation Summary Emails` en `A11`). Vacía, el resumen llega a la cuenta que ejecuta el script. `NO` lo desactiva. Si `A11` tiene otra etiqueta, se usa la cuenta que ejecuta el script y queda una advertencia en el registro.
- La simulación (`previewVacationEmails`) no envía este correo.
- Si el envío del resumen falla, el registro ya hecho no se afecta: solo queda una advertencia.

### Cómo usarlo
1. Copia `v10.js` y `appsscript.json` y ejecuta `setupAttendanceTracker`. Crea `Employees!G`, `Vacations!F:G` y `Config!A8:B13`.
2. Captura el correo de cada empleado en `Employees!G`.
   `setupAttendanceTracker` solo escribe `Config!A8:B9` si esas celdas están vacías. Si ya tenían otro contenido no lo sobrescribe y deja una advertencia en el registro: cámbialas a mano (`A8` = `HR Emails` con el correo en `B8`, `A9` = `HR Confirmation Phrases` con las frases en `B9`). Si `A8` o `A9` no tienen esas etiquetas, el registro de vacaciones se detiene con un error en lugar de leer datos equivocados.
3. Revisa `Config!B8` (correo de RH) y `Config!B9` (frases de confirmación).
4. Ejecuta `previewVacationEmails` y acepta el permiso de Gmail. Para cada hilo muestra una línea `THREAD`, y para cada correo de RH que no trae una frase de confirmación una línea `HR MESSAGE WITHOUT CONFIRMATION PHRASE` con lo que escribió, y para cada mensaje que no reconoce como solicitud ni como confirmación de RH una línea `NOT RECOGNIZED` con el remitente y los primeros 240 caracteres de lo que escribió (solo en la simulación). Si el registro dice `threads: 1` pero no crea nada, esas líneas indican por qué. El registro de ejecución muestra para cada solicitud la acción (`CREATE`, `UPDATE`, `UNCHANGED`), el estado y las notas, y al final las que necesitan revisión. No escribe en la hoja.
5. Cuando la simulación coincida con lo esperado, ejecuta `registerVacationsFromEmail`.
6. Opcional: crea un activador de tiempo para `registerVacationsFromEmail` cada 15 a 30 minutos.

### Limitaciones
- Si RH confirma con un correo nuevo en lugar de responder el hilo, no se vincula y la solicitud queda `PENDIENTE`.
- Una corrección de fechas se registra como una solicitud nueva (y avisa del traslape): el script no puede saber si reemplaza a la anterior.
- Las confirmaciones solo se aceptan de los correos de `Config!B8`. Un remitente puede aparecer falsificado en algunos casos.
- El permiso `https://mail.google.com/` da acceso completo al buzón de la cuenta que ejecuta el script (leer, enviar y borrar). El script solo lee y responde, pero conviene usar una cuenta dedicada.
- El total de días no descuenta festivos.