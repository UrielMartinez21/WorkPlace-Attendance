
/**
 * GOOGLE CHAT ATTENDANCE TRACKER
 * ========================================
 *
 * Manual attendance system using:
 * - Google Chat API
 * - Google Sheets
 *
 * FEATURES:
 * - Import employees from Google Chat
 * - Detect attendance with flexible matching (greetings,
 *   typos, emojis, extra words) plus the phrases in Config!B3
 * - Retrieve messages for a selected date
 * - Keep the earliest qualifying check-in
 * - Identify missing check-ins
 * - Preserve attendance history
 * - Avoid duplicate attendance records
 * - Apply automatic attendance colors
 * - Configure late cutoff in Google Sheets
 * - Skip check-in validation for approved vacations
 * - Filter the Attendance tab by date or employee
 * - Email report of late and missing check-ins (Config!B6)
 * - Monthly tabs (one per month) with a colored X per day:
 *   green = on time, red = late, V = vacation, F = holiday
 * - Dashboard tab: attendance and punctuality percentages, daily and
 *   monthly trends, arrival-time histogram, Mexico vs Colombia,
 *   rankings and a per-employee table, with filters by month,
 *   country and employee. Filters work live in the sheet (formulas);
 *   the data is refreshed on every attendance run.
 * - Public holidays per country (Mexico and Colombia): an employee
 *   whose country has a holiday is marked HOLIDAY, not NO CHECK-IN.
 *   Holidays are imported from Google's public holiday calendars
 *   into the Holidays tab and can be edited by hand.
 * 
 * COMMANDS IN ORDER
 * 1. testConnection            -> Verifies that the script can access your existing spreadsheet.
 * 2. setupAttendanceTracker    -> Verifies or creates the five required tabs (Config, Employees, Attendance, Vacations, Holidays) without deleting existing employee or attendance records.
 * 3. importEmployeesFromChat   -> Adds any missing members from your Google Chat attendance space. Existing employee records are preserved.
 * 4. importHolidays            -> Imports Mexico and Colombia public holidays (current and next year) into the Holidays tab. Set Employees!D (Country) by hand.
 * 5. refreshDashboard          -> Rebuilds the Dashboard data and formulas (both attendance runs already do it). Not needed to change filters: those work live from Dashboard!B3:B5.
 * 6. runAttendanceForDate      -> Manual. Processes the date typed in Config!B2 (YYYY-MM-DD, required) and updates the Attendance report. Any date, weekends included.
 * 7. runDailyAttendance        -> For the daily time trigger. Always processes today and ignores Config!B2. Does nothing on Saturdays and Sundays.
 *
 * REQUIRED SERVICE:
 * Google Chat API v1 (identifier: Chat)
 * importHolidays also uses CalendarApp and asks for permission
 * the first time.
 * The Dashboard filters need no trigger and no extra permission.
 */

// ========================================
// 1. GENERAL CONFIGURATION
// ========================================

const ATTENDANCE = {
    spreadsheetId:
        "1QEcRc1KQ-Gg1Jho7uKoX6_bBFkJw5WONzToMu3azjco",

    defaultSpace: "spaces/AAQA3dOpoiM",

    timezone: "America/Mexico_City",

    sheets: {
        config: "Config",
        employees: "Employees",
        attendance: "Attendance",
        vacations: "Vacations",
        holidays: "Holidays",
        whatsapp: "WhatsApp",
        dashboard: "Dashboard",
        dashboardData: "DashData"
    },

    // Paises soportados. Employees!D (Country) usa estas claves.
    // Todas las horas se calculan en ATTENDANCE.timezone.
    countries: {
        MX: "México",
        CO: "Colombia"
    },

    defaultCountry: "MX",

    // Bandera de cada pais para el aviso de Chat.
    countryFlags: {
        MX: "🇲🇽",
        CO: "🇨🇴"
    },

    // Calendarios publicos de Google que usa importHolidays().
    // Se prueba cada ID en orden hasta encontrar uno disponible.
    holidayCalendars: {
        MX: [
            "es.mexican#holiday@group.v.calendar.google.com",
            "en.mexican#holiday@group.v.calendar.google.com"
        ],
        CO: [
            "es.co#holiday@group.v.calendar.google.com",
            "en.co#holiday@group.v.calendar.google.com"
        ]
    },

    // Eventos de esos calendarios que no son dias no laborables
    // (fechas conmemorativas). Se compara contra el nombre y la
    // descripcion del evento, sin acentos ni mayusculas.
    holidayExcludePattern:
        "madre|padre|valent|muertos|bandera|nochebuena|" +
        "nochevieja|reyes|mujer|amor y amistad|halloween|" +
        "equinoccio|solsticio|horario|observanc|conmemor|" +
        "mother|father|valentine|christmas eve|" +
        "new year.s eve|observance",

    defaultDate: "2025-04-29",

    defaultPhrases: "presente, entrada, buenos dias",

    defaultCutoff: "09:15",

    // Solicitudes de vacaciones por correo (Gmail). Los correos de RH y
    // las frases de confirmacion se capturan en Config!B8 y Config!B9.
    vacationEmail: {
        // Asuntos que se procesan. Los cupones son vacaciones y siguen
        // exactamente el mismo proceso.
        subjects: ["Solicitud de vacaciones", "Solicitud de Cupones"],
        lookbackDays: 14,
        defaultHrEmails: "beneficiosgch@s4learning.com",
        defaultConfirmationPhrases:
            "registradas correctamente en el sistema",

        // Respuesta automatica cuando las fechas son incorrectas
        // (faltan, no se entienden o el inicio es posterior al fin).
        // Se activa en Config!B10.
        maxAutoReplies: 10,
        replyMarker:
            "[Aviso automático: solicitud de vacaciones con fechas incorrectas]"
    },

    // Formato de las fechas que se capturan a mano (Vacations,
    // WhatsApp, Holidays) y de los cumpleanos (Employees). Los
    // nombres del dia y del mes salen en el idioma de la hoja.
    // Config!B2 y Attendance conservan YYYY-MM-DD porque el
    // script las lee como texto.
    dateFormat: "ddd d mmm yyyy",
    birthdayFormat: "d mmm yyyy",

    // Frases que siempre se reconocen como asistencia,
    // ademas de las de Config!B3.
    builtInPhrases: [
        "buen dia",
        "buenos dias",
        "buenas dias",
        "buenas",
        "good morning",
        "good day",
        "presente",
        "entrada",
        "reporto entrada",
        "reporto mi entrada"
    ],

    // Palabras que pueden ir antes del saludo
    // ("Muy buenos dias", "Hola, buen dia").
    fillerWords: [
        "hola", "ola", "hey", "hello", "hi",
        "muy", "mil", "saludos"
    ],

    // Si el saludo va seguido de estas palabras no es
    // asistencia ("Buenas tardes", "Buenas noches").
    excludedNextWords: [
        "tarde", "tardes", "noche", "noches"
    ],

    monthNames: [
        "Enero", "Febrero", "Marzo", "Abril",
        "Mayo", "Junio", "Julio", "Agosto",
        "Septiembre", "Octubre", "Noviembre",
        "Diciembre"
    ],

    colors: {
        onTime: "#DCFCE7",
        onTimeText: "#166534",

        late: "#FEE2E2",
        lateText: "#991B1B",

        missing: "#FEF3C7",
        missingText: "#92400E",

        unregistered: "#DBEAFE",
        unregisteredText: "#1E40AF",

        vacation: "#E0E7FF",
        vacationText: "#3730A3",

        holiday: "#E5E7EB",
        holidayText: "#374151",

        exempt: "#CCFBF1",
        exemptText: "#115E59",

        birthday: "#FFE4E6",
        birthdayText: "#9F1239",

        // Etiquetas de color del correo. Cada area toma un color de
        // areaPalette segun su posicion en Config!C2:C50 (la 7a
        // area repite el primero). El pais usa countryColors.
        // Sin area o pais desconocido: gris.
        areaPalette: [
            { background: "#EDE9FE", text: "#5B21B6" },
            { background: "#FCE7F3", text: "#9D174D" },
            { background: "#FFEDD5", text: "#9A3412" },
            { background: "#CCFBF1", text: "#115E59" },
            { background: "#ECFCCB", text: "#3F6212" },
            { background: "#FAE8FF", text: "#86198F" }
        ],
        countryColors: {
            MX: { background: "#E0F2FE", text: "#075985" },
            CO: { background: "#FEF9C3", text: "#854D0E" }
        },
        neutralBadge: { background: "#F3F4F6", text: "#6B7280" },

        monthHeader: "#FFE599",

        header: "#17365D"
    }
};


// ========================================
// 2. CONNECT TO EXISTING SPREADSHEET
// ========================================

function getAttendanceSpreadsheet_() {
    try {
        return SpreadsheetApp.openById(
            ATTENDANCE.spreadsheetId
        );
    } catch (error) {
        throw new Error(
            "Cannot access spreadsheet: " +
            error.message
        );
    }
}


// ========================================
// 3. INITIAL SETUP
// ========================================

function setupAttendanceTracker() {
    const ss = getAttendanceSpreadsheet_();

    // CONFIG
    const config = getOrCreateSheet_(
        ss,
        ATTENDANCE.sheets.config
    );

    // Forzar formato texto en cada ejecución para
    // evitar que Sheets convierta la fecha (B2) o
    // la hora (B5) a otro tipo de dato.
    config.getRange("B2:B13")
        .setNumberFormat("@");

    if (config.getLastRow() === 0) {
        config.getRange("A1:B5").setValues([
            ["Setting", "Value"],
            ["Attendance Date", ATTENDANCE.defaultDate],
            ["Valid Phrases", ATTENDANCE.defaultPhrases],
            ["Chat Space", ATTENDANCE.defaultSpace],
            ["Late After", ATTENDANCE.defaultCutoff]
        ]);

    } else {
        // Preserve existing configuration.
        // Only initialize the new cutoff field.
        if (!config.getRange("A5").getValue()) {
            config.getRange("A5")
                .setValue("Late After");
        }

        if (!config.getRange("B5").getValue()) {
            config.getRange("B5")
                .setNumberFormat("@")
                .setValue(ATTENDANCE.defaultCutoff);
        }
    }

    // Destinatarios del reporte por correo (opcional).
    // Se deja vacio: sin correos no se envia nada.
    if (!config.getRange("A6").getValue()) {
        config.getRange("A6")
            .setValue("Report Emails");
    }

    // Empleados exentos de reportar asistencia (opcional).
    // Nombres como en Employees, separados por coma o punto y
    // coma. Vacio = nadie esta exento.
    if (!config.getRange("A7").getValue()) {
        config.getRange("A7")
            .setValue("Exempt Employees");
    }

    // Solicitudes de vacaciones por correo: correos de RH que
    // confirman (separados por coma o punto y coma) y frases que
    // confirman el registro (separadas por punto y coma). Solo se
    // escriben si estan vacios.
    if (!config.getRange("A8").getValue()) {
        config.getRange("A8").setValue("HR Emails");
    }

    if (!config.getRange("B8").getValue()) {
        config.getRange("B8")
            .setValue(ATTENDANCE.vacationEmail.defaultHrEmails);
    }

    if (!config.getRange("A9").getValue()) {
        config.getRange("A9").setValue("HR Confirmation Phrases");
    }

    if (!config.getRange("B9").getValue()) {
        config.getRange("B9").setValue(
            ATTENDANCE.vacationEmail.defaultConfirmationPhrases
        );
    }

    // Responder en el hilo cuando las fechas de una solicitud no
    // coinciden (YES o NO). Solo se escribe si esta vacio.
    if (!config.getRange("A10").getValue()) {
        config.getRange("A10").setValue("Reply To Invalid Requests");
    }

    if (!config.getRange("B10").getValue()) {
        config.getRange("B10").setValue("YES");
    }

    // Destinatarios del correo de resumen de cada ejecucion de
    // registerVacationsFromEmail. Vacio = la cuenta que ejecuta el
    // script; NO = no enviar. Solo se escribe la etiqueta.
    if (!config.getRange("A11").getValue()) {
        config.getRange("A11").setValue("Vacation Summary Emails");
    }

    // Destinatarios del aviso de que la pestana WhatsApp se queda sin
    // registros. Vacio = la cuenta que ejecuta el script; NO = no
    // enviar. Solo se escribe la etiqueta.
    if (!config.getRange("A12").getValue()) {
        config.getRange("A12").setValue("WhatsApp Alert Emails");
    }

    // Mover a la papelera el hilo de una solicitud ya aprobada por RH
    // (YES o NO). Solo se escribe si esta vacio.
    if (!config.getRange("A13").getValue()) {
        config.getRange("A13").setValue("Trash Approved Request Emails");
    }

    if (!config.getRange("B13").getValue()) {
        config.getRange("B13").setValue("YES");
    }

    // Si A8 a A13 ya tenian otro contenido, el setup no lo
    // sobrescribe: se avisa para que lo cambies a mano.
    [
        ["A8", "HR Emails", "B8"],
        ["A9", "HR Confirmation Phrases", "B9"],
        ["A10", "Reply To Invalid Requests", "B10"],
        ["A11", "Vacation Summary Emails", "B11"],
        ["A12", "WhatsApp Alert Emails", "B12"],
        ["A13", "Trash Approved Request Emails", "B13"]
    ].forEach(([cell, label, valueCell]) => {
        const current = String(config.getRange(cell).getValue());

        if (normalizeText_(current) !== normalizeText_(label)) {
            console.warn(
                "Config!" + cell + " contains \"" + current +
                "\" and was not changed. Rename it to \"" + label +
                "\" and use " + valueCell + " for the value, " +
                "otherwise the vacation email registration will not run."
            );
        }
    });

    // Lista de areas (Config!C2:C50). Alimenta la lista
    // desplegable de Employees!E. Se escriben a mano, una por
    // celda. Solo se agrega el encabezado.
    if (!config.getRange("C1").getValue()) {
        config.getRange("C1").setValue("Areas");
    }

    // EMPLOYEES
    const employees = getOrCreateSheet_(
        ss,
        ATTENDANCE.sheets.employees
    );

    if (employees.getLastRow() === 0) {
        employees.getRange("A:A")
            .setNumberFormat("@");

        employees.getRange("A1:G1").setValues([[
            "Google Chat User ID",
            "Employee Name",
            "Active",
            "Country",
            "Area",
            "Birthday",
            "Email"
        ]]);
    }

    // Hojas creadas con versiones anteriores no tienen las
    // columnas Area, Birthday y Email. Se agregan sin tocar los datos.
    if (employees.getMaxColumns() < 7) {
        employees.insertColumnsAfter(
            employees.getMaxColumns(),
            7 - employees.getMaxColumns()
        );
    }

    if (!employees.getRange("E1").getValue()) {
        employees.getRange("E1").setValue("Area");
    }

    if (!employees.getRange("F1").getValue()) {
        employees.getRange("F1").setValue("Birthday");
    }

    // Email del empleado: identifica al remitente de las solicitudes
    // de vacaciones por correo. Se captura a mano.
    if (!employees.getRange("G1").getValue()) {
        employees.getRange("G1").setValue("Email");
    }

    // Cumpleanos: la validacion de tipo fecha muestra el selector
    // de calendario al hacer doble clic. Solo cuentan el mes y el
    // dia; el ano puede ser cualquiera. Solo advierte, no bloquea.
    employees.getRange("F2:F1000")
        .setNumberFormat(ATTENDANCE.birthdayFormat)
        .setDataValidation(
            SpreadsheetApp.newDataValidation()
                .requireDate()
                .setAllowInvalid(true)
                .build()
        );

    // Fechas escritas como texto -> fechas reales (para que usen
    // el formato legible). El valor no cambia.
    convertTextDatesToReal_(
        employees.getRange("F2:F1000"),
        ss.getSpreadsheetTimeZone()
    );

    // Area: lista tomada de Config!C2:C50. Solo se usa en el
    // correo. La validacion solo advierte, no bloquea.
    employees.getRange("E2:E1000").setDataValidation(
        SpreadsheetApp.newDataValidation()
            .requireValueInRange(
                config.getRange("C2:C50"),
                true
            )
            .setAllowInvalid(true)
            .build()
    );

    // Hojas creadas con versiones anteriores no tienen la
    // columna Country. Se agrega sin tocar los datos.
    if (!employees.getRange("D1").getValue()) {
        employees.getRange("D1").setValue("Country");
    }

    // Pais: MX o CO. Define que festivos aplican al empleado.
    employees.getRange("D2:D1000").setDataValidation(
        SpreadsheetApp.newDataValidation()
            .requireValueInList(
                Object.keys(ATTENDANCE.countries),
                true
            )
            .setAllowInvalid(false)
            .build()
    );

    // ATTENDANCE
    const report = getOrCreateSheet_(
        ss,
        ATTENDANCE.sheets.attendance
    );

    if (report.getLastRow() === 0) {
        report.getRange("A:F")
            .setNumberFormat("@");

        report.getRange("A1:F1").setValues([[
            "Date",
            "Google Chat User ID",
            "Employee",
            "Status",
            "First Check-in",
            "Message ID"
        ]]);
    }

    // VACATIONS
    const vacations = getOrCreateSheet_(
        ss,
        ATTENDANCE.sheets.vacations
    );

    if (vacations.getLastRow() === 0) {
        vacations.getRange("A:D")
            .setNumberFormat("@");

        vacations.getRange("A1:D1").setValues([[
            "Employee",
            "Start Date",
            "End Date",
            "Status"
        ]]);
    }

    // Nombre del empleado: lista tomada de Employees
    // (solo advertencia, no bloquea la captura).
    vacations.getRange("A2:A1000").setDataValidation(
        SpreadsheetApp.newDataValidation()
            .requireValueInRange(
                employees.getRange("B2:B1000"),
                true
            )
            .setAllowInvalid(true)
            .build()
    );

    // Fechas (formato legible y selector de calendario), estatus
    // (lista en espanol), columna Progress (calculada) y colores.
    formatVacationsSheet_(vacations);

    // HOLIDAYS
    const holidays = getOrCreateSheet_(
        ss,
        ATTENDANCE.sheets.holidays
    );

    if (holidays.getLastRow() === 0) {
        holidays.getRange("B:C")
            .setNumberFormat("@");

        holidays.getRange("A1:C1").setValues([[
            "Date",
            "Country",
            "Name"
        ]]);
    }

    // Fecha: formato legible y selector de calendario (solo
    // advierte). Las fechas escritas como texto se convierten a
    // fechas reales; el valor no cambia.
    holidays.getRange("A2:A1000")
        .setNumberFormat(ATTENDANCE.dateFormat)
        .setDataValidation(
            SpreadsheetApp.newDataValidation()
                .requireDate()
                .setAllowInvalid(true)
                .build()
        );

    convertTextDatesToReal_(
        holidays.getRange("A2:A1000"),
        ss.getSpreadsheetTimeZone()
    );

    // Pais del festivo. ALL aplica a todos los paises.
    holidays.getRange("B2:B1000").setDataValidation(
        SpreadsheetApp.newDataValidation()
            .requireValueInList(
                Object.keys(ATTENDANCE.countries).concat(["ALL"]),
                true
            )
            .setAllowInvalid(false)
            .build()
    );

    // Status (columna D) de los festivos que ya pasaron y colores.
    // La limpieza de festivos viejos la hace la ejecucion diaria de
    // asistencia.
    formatHolidaysSheet_(holidays);

    refreshHolidaysStatus_(
        holidays,
        Utilities.formatDate(
            new Date(),
            ATTENDANCE.timezone,
            "yyyy-MM-dd"
        )
    );

    // WHATSAPP: quien atiende los mensajes de WhatsApp cada dia.
    // No se fuerza formato texto en la fecha: se aceptan fechas
    // reales de Sheets o texto ("2026-01-05", "5 de enero de 2026").
    const whatsapp = getOrCreateSheet_(
        ss,
        ATTENDANCE.sheets.whatsapp
    );

    if (whatsapp.getLastRow() === 0) {
        whatsapp.getRange("A1:B1").setValues([[
            "NOMBRE",
            "FECHA"
        ]]);
    }

    // Versiones anteriores tenian una columna DIA (C). Ya no se
    // usa: se elimina junto con su contenido.
    if (
        whatsapp.getLastColumn() >= 3 &&
        String(whatsapp.getRange("C1").getValue()).trim() === "DIA"
    ) {
        whatsapp.deleteColumn(3);
    }

    // Fecha: la validacion de tipo fecha muestra el selector de
    // calendario al hacer doble clic en la celda. Solo advierte,
    // para no bloquear datos pegados como texto.
    whatsapp.getRange("B2:B1000")
        .setNumberFormat(ATTENDANCE.dateFormat)
        .setDataValidation(
            SpreadsheetApp.newDataValidation()
                .requireDate()
                .setAllowInvalid(true)
                .build()
        );

    convertTextDatesToReal_(
        whatsapp.getRange("B2:B1000"),
        ss.getSpreadsheetTimeZone()
    );

    // Nombre: lista tomada de Employees (solo advertencia, no
    // bloquea la captura).
    whatsapp.getRange("A2:A1000").setDataValidation(
        SpreadsheetApp.newDataValidation()
            .requireValueInRange(
                employees.getRange("B2:B1000"),
                true
            )
            .setAllowInvalid(true)
            .build()
    );

    // Colores, columna Status y fecha centrada. El Status se llena
    // de inmediato; la limpieza de registros viejos la hace
    // postDailyNotice.
    formatWhatsappSheet_(whatsapp);

    {
        const todayText = Utilities.formatDate(
            new Date(),
            ATTENDANCE.timezone,
            "yyyy-MM-dd"
        );

        refreshWhatsappStatus_(
            whatsapp,
            todayText,
            whatsappNoticePostedToday_(todayText)
        );
    }

    // HEADER FORMATTING
    [config, employees, report, vacations, holidays, whatsapp].forEach(sheet => {
        sheet.setFrozenRows(1);

        const columns = sheet.getLastColumn();

        if (columns > 0) {
            sheet.getRange(1, 1, 1, columns)
                .setBackground(ATTENDANCE.colors.header)
                .setFontColor("#FFFFFF")
                .setFontWeight("bold");
        }
    });

    config.setColumnWidth(1, 200);
    config.setColumnWidth(2, 350);
    config.setColumnWidth(3, 200);

    employees.setColumnWidth(1, 270);
    employees.setColumnWidth(2, 300);
    employees.setColumnWidth(3, 110);
    employees.setColumnWidth(4, 110);
    employees.setColumnWidth(5, 200);
    employees.setColumnWidth(6, 130);
    employees.setColumnWidth(7, 280);

    report.setColumnWidth(1, 120);
    report.setColumnWidth(2, 270);
    report.setColumnWidth(3, 300);
    report.setColumnWidth(4, 220);
    report.setColumnWidth(5, 150);
    report.setColumnWidth(6, 350);

    vacations.setColumnWidth(1, 300);
    vacations.setColumnWidth(2, 170);
    vacations.setColumnWidth(3, 170);
    vacations.setColumnWidth(4, 130);
    vacations.setColumnWidth(5, 150);
    vacations.setColumnWidth(6, 220);
    vacations.setColumnWidth(7, 380);

    holidays.setColumnWidth(1, 130);
    holidays.setColumnWidth(2, 110);
    holidays.setColumnWidth(3, 350);
    holidays.setColumnWidth(4, 150);

    whatsapp.setColumnWidth(1, 330);
    whatsapp.setColumnWidth(2, 200);
    whatsapp.setColumnWidth(3, 150);

    applyAttendanceFormatting();
    applyAttendanceFilter_();

    // Una pestana por mes del anio en curso.
    createMonthlySheets_(
        ss,
        Number(Utilities.formatDate(
            new Date(),
            ATTENDANCE.timezone,
            "yyyy"
        ))
    );

    refreshDashboardSafely_();

    console.log("SETUP COMPLETED");
    console.log("Existing spreadsheet connected.");
    console.log("Formatting configured.");
    console.log(ss.getUrl());
}


// ========================================
// 3B. VACATIONS TAB: PROGRESS COLUMN AND COLORS
// ========================================

// Columna E "Progress" (formula, se actualiza sola cada dia) y
// colores de la pestana Vacations. No cambia los datos de A:D.
//
//   Progress (valores):
//     POR INICIAR     -> APROBADO y aun no empieza
//     EN CURSO        -> APROBADO, ya empezo y aun no es su ultimo dia
//     COMPLETADA      -> APROBADO y hoy es su ultimo dia o ya paso
//                        (una vacacion de un solo dia queda COMPLETADA
//                        el mismo dia en que se avisa)
//     -               -> PENDIENTE o RECHAZADO
//     REVISAR FECHAS  -> fechas ilegibles
function formatVacationsSheet_(sheet) {
    // Hojas anteriores no tienen las columnas E, F y G.
    if (sheet.getMaxColumns() < 7) {
        sheet.insertColumnsAfter(
            sheet.getMaxColumns(),
            7 - sheet.getMaxColumns()
        );
    }

    sheet.getRange("E1").setValue("Progress");

    // F "Source": enlace al hilo de Gmail de donde salio la fila.
    // G "Notes": avisos de la revision de la solicitud.
    sheet.getRange("F1").setValue("Source");
    sheet.getRange("G1").setValue("Notes");

    // Los encabezados nuevos toman el formato del de la columna D.
    sheet.getRange("D1").copyTo(
        sheet.getRange("E1:G1"),
        SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
        false
    );

    // Fechas de inicio y fin: formato legible ("vie 20 nov 2026";
    // los nombres salen en el idioma de la hoja) y la validacion de
    // tipo fecha, que muestra el selector de calendario al hacer
    // doble clic. Solo advierte, para no bloquear fechas pegadas.
    sheet.getRange("B2:C1000")
        .setNumberFormat(ATTENDANCE.dateFormat)
        .setDataValidation(
            SpreadsheetApp.newDataValidation()
                .requireDate()
                .setAllowInvalid(true)
                .build()
        );

    // Estatus: lista cerrada en espanol.
    sheet.getRange("D2:D1000").setDataValidation(
        SpreadsheetApp.newDataValidation()
            .requireValueInList(
                ["APROBADO", "PENDIENTE", "RECHAZADO"],
                true
            )
            .setAllowInvalid(false)
            .build()
    );

    // Migracion: estatus en ingles -> espanol, y fechas escritas como
    // texto YYYY-MM-DD -> fechas reales (para que usen el formato
    // legible). Solo se reescribe lo que cambia.
    const timezone = sheet.getParent().getSpreadsheetTimeZone();

    const statusRange0 = sheet.getRange("D2:D1000");
    const statuses = statusRange0.getValues();
    const spanish = {
        approved: "APROBADO",
        pending: "PENDIENTE",
        rejected: "RECHAZADO"
    };
    let statusChanged = false;

    statuses.forEach(row => {
        const translated = spanish[normalizeText_(row[0])];

        if (translated) {
            row[0] = translated;
            statusChanged = true;
        }
    });

    if (statusChanged) {
        statusRange0.setValues(statuses);
    }

    const dateRange = sheet.getRange("B2:C1000");
    const dates = dateRange.getValues();
    let datesChanged = false;

    dates.forEach(row => {
        for (let column = 0; column < 2; column++) {
            const value = row[column];

            if (
                typeof value === "string" &&
                isValidDateString_(value.trim())
            ) {
                row[column] = Utilities.parseDate(
                    value.trim(),
                    timezone,
                    "yyyy-MM-dd"
                );
                datesChanged = true;
            }
        }
    });

    if (datesChanged) {
        dateRange.setValues(dates);
    }

    // Acepta fechas reales de Sheets o texto YYYY-MM-DD, y los
    // mismos estados aprobados que lee el script.
    const formulas = [];

    for (let row = 2; row <= 1000; row++) {
        const start =
            "IF(ISNUMBER($B" + row + "),$B" + row +
            ",DATEVALUE($B" + row + "))";
        const end =
            "IF(ISNUMBER($C" + row + "),$C" + row +
            ",DATEVALUE($C" + row + "))";

        formulas.push([
            '=IF(OR($A' + row + '="",$B' + row + '="",$C' + row + '=""),"",' +
            'IF(AND($D' + row + '<>"APPROVED",$D' + row + '<>"APROBADO",' +
            '$D' + row + '<>"APROBADA"),"-",' +
            'IFERROR(IF(TODAY()<' + start + ',"POR INICIAR",' +
            'IF(TODAY()>=' + end + ',"COMPLETADA","EN CURSO")),' +
            '"REVISAR FECHAS")))'
        ]);
    }

    sheet.getRange("E2:E1000").setFormulas(formulas);

    // Alineacion centrada en fechas, estatus y progreso.
    sheet.getRange("B2:E1000").setHorizontalAlignment("center");

    // Colores con reglas condicionales. Las reglas propias de
    // esta pestana (mismos rangos) se reemplazan en cada ejecucion;
    // cualquier otra regla que hayas agregado se conserva.
    const owned = [
        "A2:H1000", "A2:G1000", "A2:E1000", "A2:C1000",
        "D2:D1000", "E2:E1000"
    ];

    const kept = sheet.getConditionalFormatRules().filter(rule =>
        !rule.getRanges().some(range =>
            owned.includes(range.getA1Notation())
        )
    );

    const colors = ATTENDANCE.colors;
    const statusRange = sheet.getRange("D2:D1000");
    const progressRange = sheet.getRange("E2:E1000");

    const textRule = (range, text, background, fontColor) =>
        SpreadsheetApp.newConditionalFormatRule()
            .whenTextEqualTo(text)
            .setBackground(background)
            .setFontColor(fontColor)
            .setBold(true)
            .setRanges([range])
            .build();

    const rules = [
        // Estatus
        textRule(statusRange, "APROBADO",
            colors.onTime, colors.onTimeText),
        textRule(statusRange, "PENDIENTE",
            colors.missing, colors.missingText),
        textRule(statusRange, "RECHAZADO",
            colors.late, colors.lateText),

        // Progreso
        textRule(progressRange, "POR INICIAR",
            colors.unregistered, colors.unregisteredText),
        textRule(progressRange, "EN CURSO",
            colors.vacation, colors.vacationText),
        textRule(progressRange, "COMPLETADA",
            colors.holiday, colors.holidayText),
        textRule(progressRange, "REVISAR FECHAS",
            colors.late, colors.lateText),

        // Vacaciones ya ejecutadas: texto gris en nombre y fechas.
        SpreadsheetApp.newConditionalFormatRule()
            .whenFormulaSatisfied('=$E2="COMPLETADA"')
            .setFontColor("#9CA3AF")
            .setRanges([sheet.getRange("A2:C1000")])
            .build(),

        // Filas alternas.
        SpreadsheetApp.newConditionalFormatRule()
            .whenFormulaSatisfied(
                '=AND($A2<>"",ISEVEN(ROW()))'
            )
            .setBackground("#F8FAFC")
            .setRanges([sheet.getRange("A2:G1000")])
            .build()
    ];

    sheet.setConditionalFormatRules(rules.concat(kept));
}

// Festivos de la pestana Holidays para el aviso de Chat:
//   today -> festivos de "date"
//   next  -> festivos del siguiente dia habil (lunes a viernes),
//            con la etiqueta "mañana" o, si salta el fin de semana,
//            "el lunes 14 de diciembre".
// Cada item es { country, name } (Country = ALL ya viene
// expandido a todos los paises). Si la pestana falta o tiene una
// fila invalida, se deja una advertencia y se omiten los festivos;
// no impide el resto del aviso.
function getHolidayNotice_(holidaySheet, date) {
    const nextDate = addBusinessDays_(date, 1);

    const result = {
        today: [],
        next: {
            date: nextDate,
            label: nextDate === addDays_(date, 1)
                ? "mañana"
                : "el " + formatLongDate_(nextDate)
                    .replace(/ de \d{4}$/, ""),
            items: []
        }
    };

    if (!holidaySheet) {
        return result;
    }

    let holidays;

    try {
        holidays = readHolidays_(holidaySheet, ATTENDANCE.timezone);
    } catch (error) {
        console.warn(
            "Holiday notice skipped: " + error.message
        );
        return result;
    }

    const toItems = byCountry =>
        Object.keys(ATTENDANCE.countries)
            .filter(country => byCountry && byCountry.has(country))
            .map(country => ({
                country: country,
                name: byCountry.get(country)
            }));

    result.today = toItems(holidays.get(date));
    result.next.items = toItems(holidays.get(nextDate));

    return result;
}

// Pestana WhatsApp: columna C "Status" (la escribe postDailyNotice),
// colores y fondo alterno entre registros (mismo estilo que
// Vacations), con las filas concluidas en gris. Solo reemplaza sus
// propias reglas de formato condicional; las que hayas agregado tu se
// conservan.
//
//   Status (valores):
//     CONCLUIDO   -> fecha pasada, o la de hoy cuando ya se envio el aviso
//     EN CURSO    -> la fecha de hoy mientras no se haya enviado el aviso
//     POR INICIAR -> la fecha del siguiente dia habil (manana)
//     (vacio)     -> fechas mas adelante
function formatWhatsappSheet_(sheet) {
    if (sheet.getMaxColumns() < 3) {
        sheet.insertColumnsAfter(
            sheet.getMaxColumns(),
            3 - sheet.getMaxColumns()
        );
    }

    sheet.getRange("C1").setValue("Status");

    // El encabezado nuevo toma el formato del de la columna B.
    sheet.getRange("B1").copyTo(
        sheet.getRange("C1"),
        SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
        false
    );

    const owned = ["A2:B1000", "A2:C1000", "C2:C1000"];

    const kept = sheet.getConditionalFormatRules().filter(rule =>
        !rule.getRanges().some(range =>
            owned.includes(range.getA1Notation())
        )
    );

    const colors = ATTENDANCE.colors;
    const statusRange = sheet.getRange("C2:C1000");

    const chip = (text, background, fontColor) =>
        SpreadsheetApp.newConditionalFormatRule()
            .whenTextEqualTo(text)
            .setBackground(background)
            .setFontColor(fontColor)
            .setBold(true)
            .setRanges([statusRange])
            .build();

    const rules = [
        chip("CONCLUIDO", colors.holiday, colors.holidayText),
        chip("EN CURSO", colors.vacation, colors.vacationText),
        chip("POR INICIAR",
            colors.unregistered, colors.unregisteredText),

        // Registros concluidos: texto gris en nombre y fecha.
        SpreadsheetApp.newConditionalFormatRule()
            .whenFormulaSatisfied('=$C2="CONCLUIDO"')
            .setFontColor("#9CA3AF")
            .setRanges([sheet.getRange("A2:B1000")])
            .build(),

        // Filas alternas.
        SpreadsheetApp.newConditionalFormatRule()
            .whenFormulaSatisfied('=AND($A2<>"",ISEVEN(ROW()))')
            .setBackground("#F8FAFC")
            .setRanges([sheet.getRange("A2:C1000")])
            .build()
    ];

    sheet.setConditionalFormatRules(rules.concat(kept));

    sheet.getRange("B2:C1000").setHorizontalAlignment("center");
}

// Convierte los valores de texto que son fechas ("2026-12-07",
// "7 de diciembre de 2026", "07/12/2026") en fechas reales de
// Sheets, para que usen el formato legible de la celda. El valor
// no cambia; lo que no es una fecha reconocible no se toca. Solo
// reescribe el rango si hubo algo que convertir.
function convertTextDatesToReal_(range, timezone) {
    const values = range.getValues();
    let changed = false;

    values.forEach(row => {
        row.forEach((value, column) => {
            if (typeof value !== "string" || value.trim() === "") {
                return;
            }

            const iso = parseAssignmentDate_(value);

            if (iso) {
                row[column] = Utilities.parseDate(
                    iso,
                    timezone,
                    "yyyy-MM-dd"
                );
                changed = true;
            }
        });
    });

    if (changed) {
        range.setValues(values);
    }

    return changed;
}

// YYYY-MM-DD menos n meses. Si el dia no existe en el mes de
// destino se usa el ultimo dia (31 de marzo - 1 mes = 28 de febrero).
function subtractMonths_(date, months) {
    const parts = date.split("-").map(Number);

    const target = new Date(
        Date.UTC(parts[0], parts[1] - 1 - months, 1)
    );

    const lastDay = new Date(Date.UTC(
        target.getUTCFullYear(),
        target.getUTCMonth() + 1,
        0
    )).getUTCDate();

    target.setUTCDate(Math.min(parts[2], lastDay));

    return target.toISOString().slice(0, 10);
}


// "APROBADO", "aprobada" o "APPROVED" -> true.
function isApprovedStatus_(status) {
    return ["aprobado", "aprobada", "approved"].includes(
        normalizeText_(status)
    );
}

// Elimina de la pestana Vacations las filas cuya fecha de fin es
// igual o anterior a "today" menos VACATION_RETENTION_MONTHS (hoy 23 de
// diciembre: se elimina el 23 de noviembre), sea cual sea su estatus. Las demas filas conservan su orden. Una fila con fecha
// de fin ilegible o vacia no se elimina.
//
// No borra filas de la hoja: reescribe A:D con las filas que se
// quedan y limpia el sobrante, asi la columna Progress (formulas),
// las listas desplegables y los colores siguen intactos.
// Devuelve cuantas filas elimino.
function purgeExpiredVacations_(sheet, today, timezone) {
    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
        return 0;
    }

    const cutoff = subtractMonths_(
        today,
        VACATION_RETENTION_MONTHS
    );

    const range = sheet.getRange(2, 1, lastRow - 1, 4);
    const rows = range.getValues();

    // Columnas F (Source) y G (Notes): se mueven junto con su fila.
    const hasExtra = sheet.getMaxColumns() >= 7;

    const extra = hasExtra
        ? sheet.getRange(2, 6, lastRow - 1, 2).getValues()
        : [];

    const kept = [];
    const keptExtra = [];
    const removed = [];

    rows.forEach((row, index) => {
        const end = toDateString_(row[2], timezone);

        if (isValidDateString_(end) && end <= cutoff) {
            removed.push(row);
        } else {
            kept.push(row);

            if (hasExtra) {
                keptExtra.push(extra[index]);
            }
        }
    });

    if (removed.length === 0) {
        console.log(
            "Vacations purge: nothing dated " + cutoff + " or earlier."
        );
        return 0;
    }

    // Se registra cada fila eliminada para poder reponerla desde el
    // historial de versiones si hiciera falta.
    removed.forEach(row =>
        console.log(
            "Vacation removed | " + row[0] + " | " +
            toDateString_(row[1], timezone) + " | " +
            toDateString_(row[2], timezone) + " | " + row[3]
        )
    );

    if (kept.length > 0) {
        sheet.getRange(2, 1, kept.length, 4).setValues(kept);

        if (hasExtra) {
            sheet.getRange(2, 6, kept.length, 2).setValues(keptExtra);
        }
    }

    sheet.getRange(
        2 + kept.length,
        1,
        removed.length,
        4
    ).clearContent();

    if (hasExtra) {
        sheet.getRange(
            2 + kept.length,
            6,
            removed.length,
            2
        ).clearContent();
    }

    SpreadsheetApp.flush();

    console.log(
        "Vacations purge: " + removed.length +
        " row(s) ended on or before " + cutoff + " were removed."
    );

    return removed.length;
}

// ========================================
// 4. IMPORT EMPLOYEES FROM GOOGLE CHAT
// ========================================

function importEmployeesFromChat() {
    const ss = getAttendanceSpreadsheet_();

    const config = ss.getSheetByName(
        ATTENDANCE.sheets.config
    );

    const sheet = ss.getSheetByName(
        ATTENDANCE.sheets.employees
    );

    if (!config || !sheet) {
        throw new Error(
            "Run setupAttendanceTracker() first."
        );
    }

    const spaceId = String(
        config.getRange("B4").getDisplayValue()
    ).trim();

    if (!/^spaces\/[^/]+$/.test(spaceId)) {
        throw new Error("Invalid Config!B4 space ID.");
    }

    const existingIds = new Set();

    if (sheet.getLastRow() > 1) {
        const existing = sheet.getRange(
            2, 1, sheet.getLastRow() - 1, 1
        ).getDisplayValues();

        existing.forEach(row => {
            const id = String(row[0]).trim();

            if (id) existingIds.add(id);
        });
    }

    let pageToken = null;
    let totalMembers = 0;

    const newEmployees = [];

    do {
        const options = {
            pageSize: 100,
            filter: 'member.type = "HUMAN"'
        };

        if (pageToken) {
            options.pageToken = pageToken;
        }

        const response = Chat.Spaces.Members.list(
            spaceId,
            options
        );

        for (const membership of
            response.memberships || []) {

            if (
                membership.state &&
                membership.state !== "JOINED"
            ) {
                continue;
            }

            const user = membership.member || {};

            const userId = user.name;
            const userName =
                user.displayName || userId;

            if (!userId) continue;

            totalMembers++;

            if (!existingIds.has(userId)) {
                newEmployees.push([
                    userId,
                    userName,
                    true,
                    ATTENDANCE.defaultCountry
                ]);

                existingIds.add(userId);
            }
        }

        pageToken = response.nextPageToken || null;

    } while (pageToken);

    if (newEmployees.length > 0) {
        const startRow = sheet.getLastRow() + 1;

        sheet.getRange(
            startRow,
            1,
            newEmployees.length,
            4
        ).setValues(newEmployees);
    }

    console.log("EMPLOYEE IMPORT COMPLETED");
    console.log("Members found: " + totalMembers);
    console.log("New employees: " + newEmployees.length);
    console.log(
        "New employees get Country = " +
        ATTENDANCE.defaultCountry +
        ". Change Employees!D by hand where needed."
    );
    console.log("Spreadsheet: " + ss.getUrl());
}


// ========================================
// 4B. PUBLIC HOLIDAYS
// ========================================

/**
 * Importa los dias festivos de Mexico y Colombia desde los
 * calendarios publicos de Google a la pestana Holidays.
 *
 * - Sin argumento: ano en curso y el siguiente.
 * - Solo agrega fechas que faltan. No modifica ni borra filas
 *   existentes, asi que los ajustes manuales se conservan.
 *   (Una fila borrada a mano se vuelve a agregar al reimportar.)
 * - Ignora eventos que no son dias no laborables (Dia de la
 *   Madre, etc.) segun ATTENDANCE.holidayExcludePattern.
 *
 * Revisa la pestana Holidays despues de importar.
 */
function importHolidays(year) {
    const ss = getAttendanceSpreadsheet_();

    const sheet = ss.getSheetByName(
        ATTENDANCE.sheets.holidays
    );

    if (!sheet) {
        throw new Error(
            "Run setupAttendanceTracker() first."
        );
    }

    const currentYear = Number(Utilities.formatDate(
        new Date(),
        ATTENDANCE.timezone,
        "yyyy"
    ));

    const years = year
        ? [Number(year)]
        : [currentYear, currentYear + 1];

    years.forEach(y => {
        if (!Number.isInteger(y) || y < 2000 || y > 2100) {
            throw new Error("Invalid year: " + year);
        }
    });

    const exclude = new RegExp(
        ATTENDANCE.holidayExcludePattern,
        "i"
    );

    const timezone = ss.getSpreadsheetTimeZone();
    const scriptTimezone = Session.getScriptTimeZone();

    // Claves "fecha|pais" ya presentes en la hoja.
    const existing = new Set();

    if (sheet.getLastRow() > 1) {
        sheet.getRange(2, 1, sheet.getLastRow() - 1, 2)
            .getValues()
            .forEach(row => {
                const date = toDateString_(row[0], timezone);
                const country = String(row[1]).trim().toUpperCase();

                if (date && country) {
                    existing.add(date + "|" + country);
                }
            });
    }

    const newRows = [];

    for (const country of Object.keys(ATTENDANCE.holidayCalendars)) {
        const calendar = findHolidayCalendar_(country);

        // Rango amplio; despues se filtra por ano.
        const found = new Map();

        for (const y of years) {
            const events = calendar.getEvents(
                new Date(Date.UTC(y - 1, 11, 30)),
                new Date(Date.UTC(y + 1, 0, 2))
            );

            for (const event of events) {
                if (!event.isAllDayEvent()) continue;

                const title = event.getTitle();

                const text = normalizeText_(
                    title + " " + (event.getDescription() || "")
                );

                if (exclude.test(text)) {
                    console.log(
                        "Skipped (not a holiday) | " +
                        country + " | " + title
                    );
                    continue;
                }

                // Los eventos de dia completo terminan el dia
                // siguiente (fecha final exclusiva).
                const endDate = event.getAllDayEndDate().getTime();

                for (
                    let day = event.getAllDayStartDate();
                    day.getTime() < endDate;
                    day = new Date(day.getTime() + 86400000)
                ) {
                    const date = Utilities.formatDate(
                        day,
                        scriptTimezone,
                        "yyyy-MM-dd"
                    );

                    if (!years.includes(Number(date.slice(0, 4)))) {
                        continue;
                    }

                    if (!found.has(date)) {
                        found.set(date, title);
                    }
                }
            }
        }

        for (const [date, title] of found) {
            const key = date + "|" + country;

            if (
                existing.has(key) ||
                existing.has(date + "|ALL")
            ) {
                continue;
            }

            existing.add(key);
            newRows.push([date, country, title]);
        }
    }

    if (newRows.length > 0) {
        // La fecha se guarda como fecha real (formato legible); el
        // pais y el nombre, como texto.
        sheet.getRange("B:C").setNumberFormat("@");

        // Formato de fecha en las filas nuevas antes de escribirlas:
        // una celda con formato texto guardaria la fecha como texto.
        sheet.getRange(sheet.getLastRow() + 1, 1, newRows.length, 1)
            .setNumberFormat(ATTENDANCE.dateFormat);

        sheet.getRange(
            sheet.getLastRow() + 1,
            1,
            newRows.length,
            3
        ).setValues(newRows.map(row => [
            Utilities.parseDate(row[0], timezone, "yyyy-MM-dd"),
            row[1],
            row[2]
        ]));

        sheet.getRange(2, 1, sheet.getLastRow() - 1, 3)
            .sort([{ column: 1 }, { column: 2 }]);

        sheet.getRange(2, 1, sheet.getLastRow() - 1, 1)
            .setNumberFormat(ATTENDANCE.dateFormat);

        // El orden cambio: se vuelve a escribir el Status de cada fila.
        formatHolidaysSheet_(sheet);

        refreshHolidaysStatus_(
            sheet,
            Utilities.formatDate(
                new Date(),
                ATTENDANCE.timezone,
                "yyyy-MM-dd"
            )
        );
    }

    newRows
        .sort((a, b) => a[0].localeCompare(b[0]))
        .forEach(row =>
            console.log(
                "Added | " + row[0] + " | " + row[1] +
                " | " + row[2]
            )
        );

    console.log("HOLIDAY IMPORT COMPLETED");
    console.log("Years: " + years.join(", "));
    console.log("Holidays added: " + newRows.length);
    console.log("Review the Holidays tab: " + ss.getUrl());
}


// Busca el primer calendario disponible de un pais.
function findHolidayCalendar_(country) {
    for (const id of ATTENDANCE.holidayCalendars[country]) {
        const calendar = CalendarApp.getCalendarById(id);

        if (calendar) {
            return calendar;
        }
    }

    throw new Error(
        "Holiday calendar for " + country + " is not available. " +
        "In Google Calendar open Other calendars > Browse calendars " +
        "of interest > Holidays, add the " +
        ATTENDANCE.countries[country] +
        " calendar and run importHolidays() again."
    );
}


// "mx", "MX", "México" -> "MX". Devuelve "" si no se reconoce.
function parseCountry_(value) {
    const key = normalizeText_(value);

    for (const code of Object.keys(ATTENDANCE.countries)) {
        if (
            key === code.toLowerCase() ||
            key === normalizeText_(ATTENDANCE.countries[code])
        ) {
            return code;
        }
    }

    return "";
}


/**
 * Lee la pestana Holidays.
 * Devuelve Map: fecha (YYYY-MM-DD) -> Map(pais -> nombre).
 * Country = ALL aplica a todos los paises.
 * Una fila con datos invalidos detiene la ejecucion.
 */
function readHolidays_(sheet, timezone) {
    const byDate = new Map();

    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
        return byDate;
    }

    const rows = sheet.getRange(2, 1, lastRow - 1, 3).getValues();

    rows.forEach((row, index) => {
        const rowNumber = index + 2;

        const date = toDateString_(row[0], timezone);
        const countryText = String(row[1]).trim();

        if (!date && !countryText) {
            return;
        }

        if (!isValidDateString_(date)) {
            throw new Error(
                "Holidays row " + rowNumber +
                ": date must use YYYY-MM-DD."
            );
        }

        const countries =
            normalizeText_(countryText) === "all"
                ? Object.keys(ATTENDANCE.countries)
                : [parseCountry_(countryText)];

        if (!countries[0]) {
            throw new Error(
                "Holidays row " + rowNumber +
                ": Country must be " +
                Object.keys(ATTENDANCE.countries).join(", ") +
                " or ALL."
            );
        }

        const name = String(row[2]).trim() || "Festivo";

        if (!byDate.has(date)) {
            byDate.set(date, new Map());
        }

        countries.forEach(country => {
            if (!byDate.get(date).has(country)) {
                byDate.get(date).set(country, name);
            }
        });
    });

    return byDate;
}


// ========================================
// 5. MAIN ATTENDANCE FUNCTION
// ========================================

// Manual: procesa la fecha escrita en Config!B2 (YYYY-MM-DD).
// Acepta cualquier fecha, incluidos sabados y domingos.
function runAttendanceForDate() {
    runWithAttendanceLock_("date");
}


// Para el activador diario: procesa siempre el dia de hoy
// (zona ATTENDANCE.timezone), ignora Config!B2 y no hace nada
// en sabado ni domingo.
function runDailyAttendance() {
    runWithAttendanceLock_("daily");
}


function runWithAttendanceLock_(mode) {
    const lock = LockService.getScriptLock();

    if (!lock.tryLock(10000)) {
        throw new Error(
            "Another attendance execution is running."
        );
    }

    try {
        runAttendanceInternal_(mode);
    } finally {
        lock.releaseLock();
    }
}


// mode: "date" (fecha de Config!B2) o "daily" (hoy, sin fines
// de semana).
function runAttendanceInternal_(mode) {
    if (mode !== "date" && mode !== "daily") {
        throw new Error("Invalid attendance mode: " + mode);
    }

    const ss = getAttendanceSpreadsheet_();

    const config = ss.getSheetByName(
        ATTENDANCE.sheets.config
    );

    const employeeSheet = ss.getSheetByName(
        ATTENDANCE.sheets.employees
    );

    const reportSheet = ss.getSheetByName(
        ATTENDANCE.sheets.attendance
    );

    const vacationSheet = ss.getSheetByName(
        ATTENDANCE.sheets.vacations
    );

    const holidaySheet = ss.getSheetByName(
        ATTENDANCE.sheets.holidays
    );

    if (
        !config ||
        !employeeSheet ||
        !reportSheet ||
        !vacationSheet ||
        !holidaySheet
    ) {
        throw new Error(
            "Missing required tabs. " +
            "Run setupAttendanceTracker() first."
        );
    }

    // READ CONFIGURATION

    // "daily": hoy en la zona horaria configurada; Config!B2
    // se ignora. "date": la fecha que se escribio en Config!B2.
    const usingToday = mode === "daily";

    const configuredDate = String(
        config.getRange("B2").getDisplayValue()
    ).trim();

    if (!usingToday && configuredDate === "") {
        throw new Error(
            "Type the date to process in Config!B2 " +
            "(YYYY-MM-DD)."
        );
    }

    const date = usingToday
        ? Utilities.formatDate(
                new Date(),
                ATTENDANCE.timezone,
                "yyyy-MM-dd"
            )
        : configuredDate;

    const phraseText = String(
        config.getRange("B3").getDisplayValue()
    );

    const spaceId = String(
        config.getRange("B4").getDisplayValue()
    ).trim();

    // Validate date.
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) {
        throw new Error(
            "Config!B2 must use YYYY-MM-DD."
        );
    }

    const parsedDate = new Date(
        date + "T12:00:00Z"
    );

    if (
        isNaN(parsedDate.getTime()) ||
        parsedDate.toISOString().slice(0, 10) !== date
    ) {
        throw new Error("Invalid attendance date.");
    }

    // El proceso diario no trabaja sabados ni domingos:
    // no escribe datos ni envia correo.
    if (usingToday) {
        const weekday = parsedDate.getUTCDay();

        if (weekday === 0 || weekday === 6) {
            console.log(
                "ATTENDANCE SKIPPED: " + date + " is a " +
                (weekday === 0 ? "Sunday" : "Saturday") +
                ". Nothing was processed."
            );
            return;
        }
    }

    // Validate space.
    if (!/^spaces\/[^/]+$/.test(spaceId)) {
        throw new Error("Invalid Config!B4 space ID.");
    }

    // Frases de Config!B3 mas las integradas.
    const attendancePhrases =
        buildAttendancePhrases_(phraseText);

    // Correos del reporte (Config!B6). Se validan antes
    // de procesar para fallar sin haber escrito datos.
    const reportEmails = parseReportEmails_(
        config.getRange("B6").getDisplayValue()
    );

    // Empleados exentos (Config!B7), por nombre normalizado.
    const exemptNames = parseExemptNames_(
        config.getRange("B7").getDisplayValue()
    );

    // Validate cutoff.
    const cutoff = getCutoffTime_();

    console.log("ATTENDANCE STARTED");
    console.log(
        "Date: " + date +
        (usingToday ? " (today, daily run)" : " (Config!B2)")
    );
    console.log("Space: " + spaceId);
    console.log("Late cutoff: " + cutoff);
    console.log(
        "Attendance phrases: " + attendancePhrases.length
    );

    // ========================================
    // 6. BUILD DATE RANGE
    // ========================================

    // El rango del día se calcula con la zona
    // horaria configurada (ATTENDANCE.timezone),
    // sin offset fijo, para respetar el horario
    // de verano en fechas históricas.
    const start = Utilities.parseDate(
        date + " 00:00:00",
        ATTENDANCE.timezone,
        "yyyy-MM-dd HH:mm:ss"
    );

    // Día siguiente a las 00:00 en la misma zona.
    const nextDate = Utilities.formatDate(
        new Date(parsedDate.getTime() + 86400000),
        "UTC",
        "yyyy-MM-dd"
    );

    const end = Utilities.parseDate(
        nextDate + " 00:00:00",
        ATTENDANCE.timezone,
        "yyyy-MM-dd HH:mm:ss"
    );

    const filter =
        'createTime > "' +
        new Date(start.getTime() - 1000)
            .toISOString() +
        '" AND createTime < "' +
        end.toISOString() +
        '"';

    // ========================================
    // 7. FETCH CHAT MESSAGES
    // ========================================

    let pageToken = null;
    let totalMessages = 0;

    const checkIns = new Map();

    // Mensajes que no se reconocieron como asistencia.
    const ignoredMessages = new Map();

    do {
        const options = {
            pageSize: 500,
            filter: filter
        };

        if (pageToken) {
            options.pageToken = pageToken;
        }

        const response = Chat.Spaces.Messages.list(
            spaceId,
            options
        );

        const messages = response.messages || [];

        totalMessages += messages.length;

        for (const message of messages) {
            if (
                !message.createTime ||
                !message.sender?.name
            ) {
                continue;
            }

            // Ignore bots.
            if (
                message.sender.type &&
                message.sender.type !== "HUMAN"
            ) {
                continue;
            }

            const timestamp = new Date(
                message.createTime
            );

            if (
                timestamp.getTime() < start.getTime() ||
                timestamp.getTime() >= end.getTime()
            ) {
                continue;
            }

            const messageDate = Utilities.formatDate(
                timestamp,
                ATTENDANCE.timezone,
                "yyyy-MM-dd"
            );

            if (messageDate !== date) {
                continue;
            }

            const text =
                message.text ||
                message.formattedText ||
                "";

            // Coincidencia flexible con las frases validas.
            if (!isAttendanceMessage_(text, attendancePhrases)) {
                // Guardar (maximo 3 por usuario) para el reporte
                // de mensajes ignorados.
                if (text.trim()) {
                    const list =
                        ignoredMessages.get(message.sender.name) || [];

                    if (list.length < 3) {
                        list.push(text.trim().replace(/\s+/g, " ").slice(0, 70));
                        ignoredMessages.set(message.sender.name, list);
                    }
                }

                continue;
            }

            const userId = message.sender.name;

            const existing = checkIns.get(userId);

            // Keep earliest valid check-in.
            if (
                !existing ||
                timestamp.getTime() <
                existing.timestamp.getTime()
            ) {
                checkIns.set(userId, {
                    name:
                        message.sender.displayName || userId,
                    timestamp: timestamp,
                    messageId: message.name || ""
                });
            }
        }

        pageToken = response.nextPageToken || null;

    } while (pageToken);

    console.log(
        "Messages inspected: " + totalMessages
    );

    console.log(
        "Valid unique check-ins: " + checkIns.size
    );

    // ========================================
    // 8. READ EMPLOYEE ROSTER
    // ========================================

    const roster = new Map();

    if (employeeSheet.getMaxColumns() < 4) {
        throw new Error(
            "Employees!D (Country) is missing. " +
            "Run setupAttendanceTracker() first."
        );
    }

    if (employeeSheet.getLastRow() > 1) {
        // Employees!E (Area) es opcional: si la columna aun no
        // existe, el area queda vacia ("Sin area" en el correo).
        const values = employeeSheet.getRange(
            2,
            1,
            employeeSheet.getLastRow() - 1,
            Math.min(5, employeeSheet.getMaxColumns())
        ).getDisplayValues();

        for (const [index, row] of values.entries()) {
            const userId = String(row[0]).trim();
            const name = String(row[1]).trim();

            const activeText = String(row[2])
                .trim()
                .toUpperCase();

            if (!userId) continue;

            if (roster.has(userId)) {
                throw new Error(
                    "Duplicate employee ID: " + userId
                );
            }

            const active =
                activeText === "" ||
                ["TRUE", "YES", "SI", "SÍ", "1"]
                    .includes(activeText);

            // Pais vacio = pais por defecto.
            const countryText = String(row[3]).trim();

            const country = countryText
                ? parseCountry_(countryText)
                : ATTENDANCE.defaultCountry;

            if (!country) {
                throw new Error(
                    "Employees row " + (index + 2) +
                    ": Country must be " +
                    Object.keys(ATTENDANCE.countries).join(" or ") +
                    "."
                );
            }

            roster.set(userId, {
                name: name || userId,
                active: active,
                country: country,
                area: String(row[4] || "").trim()
            });
        }
    }

    // ========================================
    // 9. GENERATE ATTENDANCE RECORDS
    // ========================================

    // Empleados con vacaciones APROBADAS que cubren
    // la fecha. Las PENDING o REJECTED se ignoran y
    // el empleado sigue el flujo normal.
    const vacationIds = getApprovedVacationIds_(
        vacationSheet,
        date,
        roster,
        ss.getSpreadsheetTimeZone()
    );

    console.log(
        "Employees on approved vacation: " +
        vacationIds.size
    );

    // Festivos de la fecha: pais -> nombre del festivo.
    const holidays = readHolidays_(
        holidaySheet,
        ss.getSpreadsheetTimeZone()
    );

    const holidaysToday = holidays.get(date) || new Map();

    if (
        !Array.from(holidays.keys()).some(
            key => key.slice(0, 4) === date.slice(0, 4)
        )
    ) {
        console.warn(
            "No holidays loaded for " + date.slice(0, 4) +
            ". Run importHolidays() or fill the Holidays tab."
        );
    }

    holidaysToday.forEach((name, country) =>
        console.log("Holiday | " + country + " | " + name)
    );

    // Resumen de festivos para el correo:
    // pais -> { country, name, count }
    const holidayInfo = new Map();

    const results = [];

    let onTime = 0;
    let late = 0;
    let noCheckIn = 0;
    let unregistered = 0;
    let vacation = 0;
    let holiday = 0;
    let exempt = 0;

    // Nombres exentos que si encontraron a un empleado activo.
    const exemptMatched = new Set();

    // Registered employees.
    for (const [userId, employee] of roster) {
        if (!employee.active) continue;

        const checkIn = checkIns.get(userId);

        let time = "";
        let status = "NO CHECK-IN";
        let messageId = "";

        const onVacation = vacationIds.has(userId);

        const holidayName = holidaysToday.get(employee.country);

        // Si reporto asistencia se conserva la hora y
        // el mensaje como referencia.
        if (checkIn) {
            time = Utilities.formatDate(
                checkIn.timestamp,
                ATTENDANCE.timezone,
                "HH:mm:ss"
            );

            messageId = checkIn.messageId;
        }

        const exemptKey = normalizeText_(employee.name);
        const isExempt = exemptNames.has(exemptKey);

        if (isExempt) {
            exemptMatched.add(exemptKey);
        }

        // Exento de reportar asistencia (Config!B7): no se evalua
        // y tiene prioridad sobre festivos y vacaciones, aunque
        // escriba su entrada (se conserva la hora de referencia).
        if (isExempt) {
            status = "EXEMPT";
            exempt++;

        // Festivo del pais del empleado: no es falta, aunque
        // escriba su entrada (se conserva la hora de referencia).
        // Tiene prioridad sobre las vacaciones.
        } else if (holidayName) {
            status = "HOLIDAY";
            holiday++;

            if (!holidayInfo.has(employee.country)) {
                holidayInfo.set(employee.country, {
                    country: employee.country,
                    name: holidayName,
                    count: 0
                });
            }

            holidayInfo.get(employee.country).count++;

        } else if (onVacation) {
            status = "ON VACATION";
            vacation++;

        } else if (checkIn) {
            status = "PRESENT";

            if (time > cutoff + ":00") {
                late++;
            } else {
                onTime++;
            }

        } else {
            noCheckIn++;

            // Ayuda a detectar frases que faltan: el empleado
            // escribio algo ese dia pero no se reconocio.
            const ignored = ignoredMessages.get(userId);

            if (ignored) {
                console.warn(
                    "NO CHECK-IN but wrote messages | " +
                    employee.name + " | " + ignored.join(" || ")
                );
            }
        }

        results.push([
            date,
            userId,
            employee.name,
            status,
            time,
            messageId
        ]);
    }

    exemptNames.forEach((original, key) => {
        if (!exemptMatched.has(key)) {
            console.warn(
                "Config!B7: no active employee named \"" +
                original + "\" in Employees."
            );
        }
    });

    // Unregistered employees.
    for (const [userId, checkIn] of checkIns) {
        if (roster.has(userId)) {
            continue;
        }

        unregistered++;

        const time = Utilities.formatDate(
            checkIn.timestamp,
            ATTENDANCE.timezone,
            "HH:mm:ss"
        );

        results.push([
            date,
            userId,
            checkIn.name,
            "PRESENT - NOT ON ROSTER",
            time,
            checkIn.messageId
        ]);
    }

    // ========================================
    // 10. PRESERVE ATTENDANCE HISTORY
    // ========================================

    const lastRow = reportSheet.getLastRow();

    let historical = [];

    if (lastRow > 1) {
        historical = reportSheet.getRange(
            2,
            1,
            lastRow - 1,
            6
        ).getDisplayValues().filter(row => {
            return String(row[0]).trim() !== date;
        });
    }

    const combined = historical.concat(results);

    combined.sort((a, b) => {
        const dateOrder = String(b[0])
            .localeCompare(String(a[0]));

        return dateOrder ||
            String(a[2]).localeCompare(String(b[2]));
    });

    // Write data only after successful API retrieval.
    if (lastRow > 1) {
        reportSheet.getRange(
            2,
            1,
            lastRow - 1,
            6
        ).clearContent();
    }

    reportSheet.getRange("A:F")
        .setNumberFormat("@");

    if (combined.length > 0) {
        reportSheet.getRange(
            2,
            1,
            combined.length,
            6
        ).setValues(combined);
    }

    // ========================================
    // 11. APPLY AUTOMATIC COLORS
    // ========================================

    applyAttendanceFormatting();
    applyAttendanceFilter_();

    // Marcar la asistencia del dia en la pestana del mes.
    updateMonthlySheet_(ss, date, results, cutoff);

    SpreadsheetApp.flush();

    // Reporte por correo: solo si hay destinatarios y
    // alguien llego tarde o no reporto.
    sendAttendanceReport_(
        reportEmails,
        date,
        results,
        cutoff,
        ss.getUrl(),
        Array.from(holidayInfo.values()),
        // ID -> { area, country } para el correo.
        new Map(
            Array.from(roster, ([userId, employee]) => [
                userId,
                { area: employee.area, country: employee.country }
            ])
        ),
        // Lista de areas (Config!C2:C50): fija el color de cada una.
        config.getRange("C2:C50").getDisplayValues()
            .map(row => String(row[0]).trim())
            .filter(Boolean),
        // Cumpleanos de hoy (y del fin de semana si es lunes).
        getBirthdayNotice_(employeeSheet, date),
        // Festivos de hoy y del siguiente dia habil.
        getHolidayNotice_(holidaySheet, date)
    );

    // Pestana Holidays: Status de los festivos que ya pasaron y
    // limpieza de los de hace un ano o mas. Solo en la ejecucion
    // diaria (no al reprocesar una fecha). Ya se leyeron los festivos
    // de esta ejecucion, asi que no la afecta.
    if (usingToday) {
        try {
            formatHolidaysSheet_(holidaySheet);
            purgeExpiredHolidays_(holidaySheet, date);
            refreshHolidaysStatus_(holidaySheet, date);
        } catch (error) {
            console.warn(
                "Holidays tab update failed: " + error.message
            );
        }
    }

    // El dashboard no debe impedir que la asistencia ya
    // guardada se considere completada.
    refreshDashboardSafely_();

    // ========================================
    // 12. EXECUTION SUMMARY
    // ========================================

    console.log("ATTENDANCE COMPLETED");
    console.log("Date: " + date);
    console.log("On time: " + onTime);
    console.log("Late: " + late);
    console.log("On vacation: " + vacation);
    console.log("Holiday: " + holiday);
    console.log("Exempt: " + exempt);
    console.log("No check-in: " + noCheckIn);
    console.log("Not on roster: " + unregistered);
    console.log("Rows written: " + results.length);
    console.log("Spreadsheet: " + ss.getUrl());

    if (roster.size === 0) {
        console.warn(
            "Employee roster is empty. " +
            "Run importEmployeesFromChat()."
        );
    }
}


// ========================================
// 13. CONDITIONAL FORMATTING
// ========================================

function applyAttendanceFormatting() {
    const ss = getAttendanceSpreadsheet_();
    const sheet = ss.getSheetByName(
        ATTENDANCE.sheets.attendance
    );

    if (!sheet) {
        throw new Error("Attendance tab not found.");
    }

    // Get the deadline from Config!B5.
    const cutoff = getCutoffTime_();
    const [hour, minute] = cutoff.split(":").map(Number);

    const cutoffSeconds = hour * 3600 + minute * 60;

    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
        console.log("No attendance records found.");
        return;
    }

    // Read all attendance rows.
    const range = sheet.getRange(
        2, 1, lastRow - 1, 6
    );

    const data = range.getDisplayValues();

    const backgrounds = [];
    const fontColors = [];

    const summary = {
        onTime: 0,
        late: 0,
        missing: 0,
        unregistered: 0,
        vacation: 0,
        holiday: 0
    };

    data.forEach(row => {
        const employee = row[2];
        const status = String(row[3]).trim();
        const checkIn = String(row[4]).trim();

        let background = "#FFFFFF";
        let fontColor = "#202124";

        if (status === "EXEMPT") {
            background = ATTENDANCE.colors.exempt;
            fontColor = ATTENDANCE.colors.exemptText;

        } else if (status === "HOLIDAY") {
            background = ATTENDANCE.colors.holiday;
            fontColor = ATTENDANCE.colors.holidayText;
            summary.holiday++;

        } else if (status === "ON VACATION") {
            background = ATTENDANCE.colors.vacation;
            fontColor = ATTENDANCE.colors.vacationText;
            summary.vacation++;

        } else if (status === "NO CHECK-IN") {
            background = ATTENDANCE.colors.missing;
            fontColor = ATTENDANCE.colors.missingText;
            summary.missing++;

        } else if (
            status === "PRESENT - NOT ON ROSTER"
        ) {
            background = ATTENDANCE.colors.unregistered;
            fontColor = ATTENDANCE.colors.unregisteredText;
            summary.unregistered++;

        } else if (
            status === "PRESENT" && checkIn
        ) {
            // Extract HH:mm:ss independently of
            // spreadsheet locale and cell formatting.
            const match = checkIn.match(
                /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/
            );

            if (match) {
                const hours = Number(match[1]);
                const minutes = Number(match[2]);
                const seconds = Number(match[3] || 0);

                if (
                    hours <= 23 &&
                    minutes <= 59 &&
                    seconds <= 59
                ) {
                    const totalSeconds =
                        hours * 3600 +
                        minutes * 60 +
                        seconds;

                    if (totalSeconds > cutoffSeconds) {
                        // RED: Late
                        background = ATTENDANCE.colors.late;
                        fontColor = ATTENDANCE.colors.lateText;
                        summary.late++;

                        console.log(
                            "LATE: " + employee +
                            " | " + checkIn
                        );

                    } else {
                        // GREEN: On time
                        background = ATTENDANCE.colors.onTime;
                        fontColor = ATTENDANCE.colors.onTimeText;
                        summary.onTime++;
                    }
                } else {
                    console.warn(
                        "Invalid time for " + employee +
                        ": " + checkIn
                    );
                }
            } else {
                console.warn(
                    "Unrecognized time for " + employee +
                    ": " + checkIn
                );
            }
        }

        backgrounds.push(Array(6).fill(background));
        fontColors.push(Array(6).fill(fontColor));
    });

    // Remove old conditional formatting rules
    // that could override directly applied colors.
    sheet.setConditionalFormatRules([]);

    // Apply colors directly to the cells.
    range.setBackgrounds(backgrounds);
    range.setFontColors(fontColors);

    SpreadsheetApp.flush();

    console.log("ATTENDANCE COLORS APPLIED");
    console.log("Cutoff: " + cutoff);
    console.log("On time: " + summary.onTime);
    console.log("Late: " + summary.late);
    console.log("On vacation: " + summary.vacation);
    console.log("Holiday: " + summary.holiday);
    console.log("No check-in: " + summary.missing);
    console.log(
        "Not on roster: " + summary.unregistered
    );
}



// ========================================
// 14. READ AND VALIDATE CUTOFF TIME
// ========================================

function getCutoffTime_() {
    const ss = getAttendanceSpreadsheet_();

    const config = ss.getSheetByName(
        ATTENDANCE.sheets.config
    );

    if (!config) {
        throw new Error(
            "Config tab not found."
        );
    }

    const value = String(
        config.getRange("B5").getDisplayValue()
    ).trim();

    if (!/^\d{1,2}:\d{2}(:\d{2})?$/.test(value)) {
        throw new Error(
            "Config!B5 must contain a time " +
            "such as 09:15."
        );
    }

    const parts = value.split(":");

    const hour = Number(parts[0]);
    const minute = Number(parts[1]);
    const second = Number(parts[2] || 0);

    if (
        hour > 23 ||
        minute > 59 ||
        second > 59
    ) {
        throw new Error(
            "Invalid time in Config!B5."
        );
    }

    if (second !== 0) {
        throw new Error(
            "Config!B5 must use HH:mm " +
            "without seconds."
        );
    }

    return String(hour).padStart(2, "0") +
        ":" +
        String(minute).padStart(2, "0");
}


// ========================================
// 15. TEXT NORMALIZATION
// ========================================

function normalizeText_(value) {
    return String(value)
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "")
        .toLowerCase()
        .trim()
        .replace(/^[\s.,!?¡¿]+|[\s.,!?¡¿]+$/g, "")
        .replace(/\s+/g, " ");
}


// ========================================
// 16. GET OR CREATE SHEET
// ========================================

function getOrCreateSheet_(ss, name) {
    return ss.getSheetByName(name) ||
        ss.insertSheet(name);
}


// ========================================
// 17. TEST SPREADSHEET CONNECTION
// ========================================

function testConnection() {
    const ss = getAttendanceSpreadsheet_();

    console.log("CONNECTION SUCCESSFUL");
    console.log("Spreadsheet: " + ss.getName());
    console.log("URL: " + ss.getUrl());

    ss.getSheets().forEach(sheet => {
        console.log(
            "Tab: " + sheet.getName() +
            " | Rows: " + sheet.getLastRow()
        );
    });
}


// ========================================
// 18. APPROVED VACATIONS
// ========================================

/**
 * Devuelve los IDs de empleados con vacaciones
 * APPROVED que incluyen la fecha indicada.
 *
 * Columnas de la pestana Vacations:
 * A Employee | B Start Date | C End Date | D Status
 *
 * Solo las filas APPROVED se validan y se usan.
 * El empleado se relaciona por nombre contra la
 * pestana Employees (sin acentos ni mayusculas).
 */
function getApprovedVacationIds_(
    sheet,
    date,
    roster,
    timezone
) {
    const ids = new Set();

    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
        return ids;
    }

    // Nombre normalizado -> IDs del roster.
    const idsByName = new Map();

    for (const [userId, employee] of roster) {
        const key = normalizeText_(employee.name);

        if (!idsByName.has(key)) {
            idsByName.set(key, []);
        }

        idsByName.get(key).push(userId);
    }

    const approvedValues = new Set([
        "approved",
        "aprobado",
        "aprobada"
    ]);

    const rows = sheet.getRange(
        2, 1, lastRow - 1, 4
    ).getValues();

    rows.forEach((row, index) => {
        const rowNumber = index + 2;

        if (!approvedValues.has(normalizeText_(row[3]))) {
            return;
        }

        const name = String(row[0]).trim();
        const start = toDateString_(row[1], timezone);
        const end = toDateString_(row[2], timezone);

        if (!name) {
            throw new Error(
                "Vacations row " + rowNumber +
                ": approved row without employee."
            );
        }

        if (
            !isValidDateString_(start) ||
            !isValidDateString_(end)
        ) {
            throw new Error(
                "Vacations row " + rowNumber +
                ": dates must use YYYY-MM-DD."
            );
        }

        if (start > end) {
            throw new Error(
                "Vacations row " + rowNumber +
                ": Start Date is after End Date."
            );
        }

        // Formato YYYY-MM-DD: la comparacion de texto
        // equivale a comparar fechas.
        if (date < start || date > end) {
            return;
        }

        const matches = idsByName.get(
            normalizeText_(name)
        );

        if (!matches) {
            console.warn(
                "Vacations row " + rowNumber +
                ": employee not found in Employees: " +
                name
            );
            return;
        }

        matches.forEach(userId => ids.add(userId));
    });

    return ids;
}


// ========================================
// AVISO DE VACACIONES EN GOOGLE CHAT
// ========================================

// Dias habiles (lunes a viernes) de anticipacion del aviso.
const VACATION_NOTICE_DAYS_AHEAD = 3;

// Meses que se conserva una vacacion en la pestana Vacations
// despues de su fecha de fin. Pasado ese tiempo la fila se elimina.
const VACATION_RETENTION_MONTHS = 1;


// Publica el aviso de hoy (WhatsApp y vacaciones) en el grupo
// del webhook. Es independiente de runDailyAttendance: tiene su
// propio activador. No hace nada en sabado ni domingo. Tambien
// sirve para autorizar el permiso y probar el mensaje.
function postDailyNotice() {
    const ss = getAttendanceSpreadsheet_();

    const vacationSheet = ss.getSheetByName(
        ATTENDANCE.sheets.vacations
    );
    const whatsappSheet = ss.getSheetByName(
        ATTENDANCE.sheets.whatsapp
    );
    const employeeSheet = ss.getSheetByName(
        ATTENDANCE.sheets.employees
    );
    const holidaySheet = ss.getSheetByName(
        ATTENDANCE.sheets.holidays
    );

    if (!vacationSheet) {
        throw new Error(
            "Missing required tabs. " +
            "Run setupAttendanceTracker() first."
        );
    }

    const today = Utilities.formatDate(
        new Date(),
        ATTENDANCE.timezone,
        "yyyy-MM-dd"
    );

    const weekday = new Date(today + "T12:00:00Z").getUTCDay();

    if (weekday === 0 || weekday === 6) {
        console.log(
            "DAILY NOTICE SKIPPED: " + today + " is a " +
            (weekday === 0 ? "Sunday" : "Saturday") + "."
        );
        return;
    }

    // Evita chocar con una ejecucion de asistencia: la limpieza
    // reescribe la pestana Vacations.
    const lock = LockService.getScriptLock();

    if (!lock.tryLock(10000)) {
        throw new Error(
            "Another attendance execution is running."
        );
    }

    try {
        // Actualiza la columna Progress y los colores, y elimina las
        // vacaciones terminadas hace mas de VACATION_RETENTION_MONTHS.
        // Un fallo aqui no debe impedir el aviso.
        try {
            formatVacationsSheet_(vacationSheet);

            purgeExpiredVacations_(
                vacationSheet,
                today,
                ss.getSpreadsheetTimeZone()
            );

        } catch (error) {
            console.warn(
                "Vacations tab update failed: " + error.message
            );
        }

        // Pestana WhatsApp: estatus, colores y limpieza de registros
        // viejos (antes del aviso, con "hoy" aun sin avisar).
        let whatsappReady = false;

        if (whatsappSheet) {
            try {
                formatWhatsappSheet_(whatsappSheet);
                purgeExpiredWhatsapp_(whatsappSheet, today);
                refreshWhatsappStatus_(
                    whatsappSheet,
                    today,
                    whatsappNoticePostedToday_(today)
                );
                whatsappReady = true;
            } catch (error) {
                console.warn(
                    "WhatsApp tab update failed: " + error.message
                );
            }
        }

        const posted = postDailyNotice_(
            vacationSheet,
            whatsappSheet,
            employeeSheet,
            holidaySheet,
            today
        );

        // Recuerda que hoy ya se publico el aviso (lo usan el Status de
        // WhatsApp y refreshWhatsappTab).
        if (posted) {
            PropertiesService.getScriptProperties()
                .setProperty("WHATSAPP_NOTICE_DATE", today);
        }

        if (whatsappReady) {
            try {
                // Con el aviso ya publicado, la fecha de hoy queda
                // CONCLUIDO.
                if (posted) {
                    refreshWhatsappStatus_(whatsappSheet, today, true);
                }

                alertWhatsappRunningOut_(whatsappSheet, today, ss.getUrl());
            } catch (error) {
                console.warn(
                    "WhatsApp status/alert failed: " + error.message
                );
            }
        }

    } finally {
        lock.releaseLock();
    }
}


// "5 de enero de 2026", "2026-01-05", "05/01/2026" o una
// fecha real de Sheets -> YYYY-MM-DD. Devuelve "" si no se
// reconoce.
function parseAssignmentDate_(value) {
    const text = toDateString_(value, ATTENDANCE.timezone);

    if (isValidDateString_(text)) {
        return text;
    }

    const normalized = normalizeText_(text);

    let day;
    let month;
    let year;

    // "6 de enero de 2027", "06 de Enero del 2027", "06 Enero 2027",
    // "6 ene 2027" (el mes puede ir abreviado a 3 o mas letras).
    let match = normalized.match(
        /^(\d{1,2})\s+(?:de\s+)?([a-z]+)[.,]?\s+(?:del?\s+)?(\d{4})$/
    );

    if (match) {
        day = Number(match[1]);
        month = ATTENDANCE.monthNames
            .map(normalizeText_)
            .findIndex(name =>
                name === match[2] ||
                (match[2].length >= 3 && name.startsWith(match[2]))
            ) + 1;
        year = Number(match[3]);
    } else {
        match = normalized.match(
            /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/
        );

        if (!match) {
            return "";
        }

        day = Number(match[1]);
        month = Number(match[2]);
        year = Number(match[3]);
    }

    if (month < 1) {
        return "";
    }

    const result =
        year + "-" + pad2_(month) + "-" + pad2_(day);

    return isValidDateString_(result) ? result : "";
}


// Nombres asignados a WhatsApp en "date".
// Pestana WhatsApp: A NOMBRE | B FECHA.
// Las filas con fecha ilegible se ignoran con una advertencia.
function getWhatsappAssignees_(sheet, date) {
    const names = [];

    if (!sheet || sheet.getLastRow() < 2) {
        return names;
    }

    sheet.getRange(2, 1, sheet.getLastRow() - 1, 2)
        .getValues()
        .forEach((row, index) => {
            const name = String(row[0]).trim();

            if (!name && String(row[1]).trim() === "") {
                return;
            }

            const rowDate = parseAssignmentDate_(row[1]);

            if (!name || rowDate === "") {
                console.warn(
                    "WhatsApp row " + (index + 2) +
                    ": missing name or unreadable date."
                );
                return;
            }

            if (rowDate === date && names.indexOf(name) === -1) {
                names.push(name);
            }
        });

    return names;
}


// Publica un mensaje de texto con el webhook entrante del
// espacio. La URL contiene una clave y un token, asi que no se
// escribe en el codigo: se guarda en las propiedades del script
// (Configuracion del proyecto -> Propiedades de la secuencia de
// comandos) con el nombre CHAT_WEBHOOK_URL.
function postToChatWebhook_(text) {
    const url = PropertiesService.getScriptProperties()
        .getProperty("CHAT_WEBHOOK_URL");

    if (!url) {
        throw new Error(
            "Missing script property CHAT_WEBHOOK_URL " +
            "(Chat webhook URL)."
        );
    }

    const response = UrlFetchApp.fetch(url, {
        method: "post",
        contentType: "application/json; charset=UTF-8",
        payload: JSON.stringify({ text: text }),
        muteHttpExceptions: true
    });

    const code = response.getResponseCode();

    if (code < 200 || code >= 300) {
        // No se registra la URL ni el cuerpo completo.
        throw new Error(
            "Chat webhook returned HTTP " + code + ": " +
            response.getContentText().slice(0, 200)
        );
    }
}


// YYYY-MM-DD + n dias habiles (lunes a viernes).
function addBusinessDays_(date, days) {
    const current = new Date(date + "T12:00:00Z");
    let remaining = days;

    while (remaining > 0) {
        current.setUTCDate(current.getUTCDate() + 1);

        const weekday = current.getUTCDay();

        if (weekday !== 0 && weekday !== 6) {
            remaining--;
        }
    }

    return current.toISOString().slice(0, 10);
}


// Si la fecha cae en sabado o domingo, la mueve al lunes.
function nextWeekday_(date) {
    const current = new Date(date + "T12:00:00Z");

    while (
        current.getUTCDay() === 0 ||
        current.getUTCDay() === 6
    ) {
        current.setUTCDate(current.getUTCDate() + 1);
    }

    return current.toISOString().slice(0, 10);
}


// Publica quien atiende WhatsApp en "date", quien esta de
// vacaciones y quien empezara vacaciones dentro de la ventana de
// aviso: desde manana hasta VACATION_NOTICE_DAYS_AHEAD dias
// habiles. Una vacacion se avisa todos los dias de la ventana
// (no solo el ultimo), asi una aprobacion tardia tambien se
// anuncia. Las vacaciones solo cuentan en filas APPROVED. Sin
// nada que avisar, no publica.
// whatsappSheet puede ser null (pestana aun no creada).
function postDailyNotice_(
    vacationSheet,
    whatsappSheet,
    employeeSheet,
    holidaySheet,
    date
) {
    const lastRow = vacationSheet.getLastRow();

    const assignees = getWhatsappAssignees_(
        whatsappSheet,
        date
    );

    const approvedValues = new Set([
        "approved",
        "aprobado",
        "aprobada"
    ]);

    // Ultimo dia de la ventana de aviso.
    const windowEnd = addBusinessDays_(
        date,
        VACATION_NOTICE_DAYS_AHEAD
    );

    const today = [];
    const upcoming = [];

    const vacationRows = lastRow < 2
        ? []
        : vacationSheet.getRange(2, 1, lastRow - 1, 4)
            .getValues();

    vacationRows
        .forEach(row => {
            if (!approvedValues.has(normalizeText_(row[3]))) {
                return;
            }

            const name = String(row[0]).trim();
            const start = toDateString_(row[1], ATTENDANCE.timezone);
            const end = toDateString_(row[2], ATTENDANCE.timezone);

            if (
                !name ||
                !isValidDateString_(start) ||
                !isValidDateString_(end) ||
                start > end
            ) {
                return;
            }

            if (start <= date && date <= end) {
                today.push({ name: name, end: end });
            } else if (
                // Si empieza en fin de semana cuenta como lunes.
                nextWeekday_(start) > date &&
                nextWeekday_(start) <= windowEnd
            ) {
                upcoming.push({
                    name: name,
                    start: start,
                    end: end
                });
            }
        });

    // Cumpleanos de hoy; los lunes, tambien los del fin de semana.
    const birthdays = getBirthdayNotice_(employeeSheet, date);

    // Festivos de hoy y del siguiente dia habil (Holidays).
    const holidayNotice = getHolidayNotice_(holidaySheet, date);

    if (
        assignees.length === 0 &&
        today.length === 0 &&
        upcoming.length === 0 &&
        birthdays.length === 0 &&
        holidayNotice.today.length === 0 &&
        holidayNotice.next.items.length === 0
    ) {
        console.log("Daily notice skipped: nothing to report.");
        return false;
    }

    const byName = (a, b) => a.name.localeCompare(b.name);

    today.sort(byName);

    // Primero las que empiezan antes.
    upcoming.sort((a, b) =>
        a.start.localeCompare(b.start) || byName(a, b)
    );

    // Formato de Chat: *negrita*, _cursiva_ y `monoespacio`. El
    // mensaje empieza con un emoji y el titulo, nunca con un
    // saludo, para que no se confunda con un registro de entrada.
    const divider = "━━━━━━━━━━━━━━━━━━━━";

    // Quita los caracteres que Chat interpreta como formato o
    // como enlace/mencion, para que un nombre no rompa el mensaje.
    const safe = text => String(text).replace(/[*_~`<>]/g, "");

    const lines = [
        "📣 *AVISOS DEL DÍA*",
        "📅 _" + formatLongDate_(date) + "_",
        divider
    ];

    // "🇨🇴 Colombia  —  _Nombre del festivo_"
    const holidayLine = item =>
        (ATTENDANCE.countryFlags[item.country] || "🎌") + " " +
        ATTENDANCE.countries[item.country] +
        "  —  _" + safe(item.name) + "_";

    if (holidayNotice.today.length > 0) {
        lines.push("");
        lines.push("🎌 *Festivo hoy*");

        holidayNotice.today.forEach(item =>
            lines.push(holidayLine(item))
        );
    }

    if (holidayNotice.next.items.length > 0) {
        lines.push("");
        lines.push("📆 *Festivo " + holidayNotice.next.label + "*");

        holidayNotice.next.items.forEach(item =>
            lines.push(holidayLine(item))
        );
    }

    if (assignees.length > 0) {
        lines.push("");
        lines.push("💬 *WhatsApp hoy*");

        assignees.forEach(name =>
            lines.push("👤 " + safe(name))
        );
    }

    if (today.length > 0) {
        lines.push("");
        lines.push("🌴 *De vacaciones hoy*   `" + today.length + "`");

        today.forEach(item =>
            lines.push(
                "▫️ " + safe(item.name) +
                "  —  _hasta el " +
                formatMonthHeader_(item.end) + "_"
            )
        );
    }

    if (upcoming.length > 0) {
        lines.push("");
        lines.push(
            "⏳ *Próximas vacaciones*   `" + upcoming.length + "`"
        );

        // "jueves 8 de enero de 2026" -> "jueves"
        upcoming.forEach(item =>
            lines.push(
                "▫️ " + safe(item.name) +
                "  —  inicia el _" +
                formatLongDate_(item.start).split(" ")[0] + "_, " +
                "del " + formatMonthHeader_(item.start) +
                " al " + formatMonthHeader_(item.end)
            )
        );
    }

    if (birthdays.length > 0) {
        lines.push("");
        lines.push(
            "🎂 *Cumpleaños " + birthdayTitle_(birthdays) + "*   `" +
            birthdays.length + "`"
        );

        birthdays.forEach(person =>
            lines.push(
                "🎉 " + safe(person.name) +
                (person.label
                    ? "  —  _cumplió el " + person.label + "_"
                    : "")
            )
        );
    }

    lines.push("");
    lines.push(divider);
    postToChatWebhook_(lines.join("\n"));

    console.log(
        "Daily notice posted. WhatsApp: " + assignees.length +
        " | Vacation today: " + today.length +
        " | Upcoming: " + upcoming.length +
        " | Birthdays: " + birthdays.length +
        " | Holidays today: " + holidayNotice.today.length +
        " | Holidays next: " + holidayNotice.next.items.length
    );

    return true;
}


// ========================================
// 19. DATE HELPERS
// ========================================

// Acepta texto YYYY-MM-DD o celdas con fecha real.
function toDateString_(value, timezone) {
    if (value instanceof Date) {
        return Utilities.formatDate(
            value,
            timezone,
            "yyyy-MM-dd"
        );
    }

    return String(value).trim();
}


function isValidDateString_(value) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) {
        return false;
    }

    const parsed = new Date(value + "T12:00:00Z");

    return (
        !isNaN(parsed.getTime()) &&
        parsed.toISOString().slice(0, 10) === value
    );
}


// ========================================
// 20. ATTENDANCE FILTER
// ========================================

/**
 * Aplica un filtro a toda la tabla de Attendance
 * (A:F). Desde las flechas del encabezado se puede
 * filtrar por Date (columna A), Employee (columna C)
 * o cualquier otra columna, combinando filtros.
 *
 * Cada ejecucion reescribe los datos, asi que el
 * filtro se vuelve a crear para cubrir todas las
 * filas. Los criterios que estuvieran activos se
 * conservan.
 */
function applyAttendanceFilter_() {
    const ss = getAttendanceSpreadsheet_();

    const sheet = ss.getSheetByName(
        ATTENDANCE.sheets.attendance
    );

    if (!sheet) {
        throw new Error("Attendance tab not found.");
    }

    const columns = 6;

    // Al menos una fila de datos para que el rango
    // del filtro sea valido aunque la hoja este vacia.
    const rows = Math.max(sheet.getLastRow(), 2);

    // Guardar los criterios del filtro actual.
    const savedCriteria = [];
    const currentFilter = sheet.getFilter();

    if (currentFilter) {
        for (let column = 1; column <= columns; column++) {
            const criteria =
                currentFilter.getColumnFilterCriteria(column);

            if (criteria) {
                savedCriteria.push([column, criteria]);
            }
        }

        currentFilter.remove();
    }

    const filter = sheet
        .getRange(1, 1, rows, columns)
        .createFilter();

    savedCriteria.forEach(([column, criteria]) => {
        filter.setColumnFilterCriteria(column, criteria);
    });

    console.log("ATTENDANCE FILTER APPLIED");
}


// ========================================
// 21. MONTHLY ATTENDANCE TABS
// ========================================

// Cada mes tiene su pestana (por ejemplo "Noviembre 2026"):
// una fila por empleado y una columna por dia habil
// (lunes a viernes). La celda del dia lleva:
//   X verde -> asistencia a tiempo
//   X roja  -> asistencia tarde
//   V       -> vacaciones aprobadas
//   F gris  -> festivo del pais del empleado
//   vacia   -> sin registro

function getMonthSheetName_(year, month) {
    return ATTENDANCE.monthNames[month - 1] + " " + year;
}


function pad2_(number) {
    return String(number).padStart(2, "0");
}


// Dias habiles (lunes a viernes) del mes, como YYYY-MM-DD.
function getWeekdayDates_(year, month) {
    const dates = [];

    const daysInMonth = new Date(
        Date.UTC(year, month, 0)
    ).getUTCDate();

    for (let day = 1; day <= daysInMonth; day++) {
        const weekday = new Date(
            Date.UTC(year, month - 1, day)
        ).getUTCDay();

        if (weekday === 0 || weekday === 6) {
            continue;
        }

        dates.push(
            year + "-" + pad2_(month) + "-" + pad2_(day)
        );
    }

    return dates;
}


// YYYY-MM-DD -> DD/MM/YYYY (encabezado de columna).
function formatMonthHeader_(date) {
    const parts = date.split("-");

    return parts[2] + "/" + parts[1] + "/" + parts[0];
}


// Nombres de los empleados activos de la pestana Employees.
function getActiveEmployeeNames_(ss) {
    const sheet = ss.getSheetByName(
        ATTENDANCE.sheets.employees
    );

    if (!sheet || sheet.getLastRow() < 2) {
        return [];
    }

    const values = sheet.getRange(
        2, 1, sheet.getLastRow() - 1, 3
    ).getDisplayValues();

    const names = [];

    for (const row of values) {
        const userId = String(row[0]).trim();
        const name = String(row[1]).trim();

        const activeText = String(row[2])
            .trim()
            .toUpperCase();

        const active =
            activeText === "" ||
            ["TRUE", "YES", "SI", "SÍ", "1"]
                .includes(activeText);

        if (userId && active) {
            names.push(name || userId);
        }
    }

    return names;
}


// Crea las pestanas de los 12 meses si no existen.
function createMonthlySheets_(ss, year) {
    const names = getActiveEmployeeNames_(ss);

    let created = 0;

    for (let month = 1; month <= 12; month++) {
        if (!ss.getSheetByName(
            getMonthSheetName_(year, month)
        )) {
            createMonthSheet_(ss, year, month, names);
            created++;
        }
    }

    console.log(
        "Monthly tabs created for " + year + ": " + created
    );
}


function createMonthSheet_(ss, year, month, names) {
    const sheet = ss.insertSheet(
        getMonthSheetName_(year, month)
    );

    const dates = getWeekdayDates_(year, month);
    const columns = dates.length + 1;

    // Encabezados como texto para que Sheets no
    // convierta las fechas.
    const header = sheet.getRange(1, 1, 1, columns);

    header.setNumberFormat("@");

    header.setValues([
        ["Nombre"].concat(dates.map(formatMonthHeader_))
    ]);

    header
        .setBackground(ATTENDANCE.colors.monthHeader)
        .setFontColor("#000000")
        .setFontWeight("bold")
        .setHorizontalAlignment("center");

    sheet.getRange(1, 1)
        .setHorizontalAlignment("left");

    sheet.setFrozenRows(1);
    sheet.setFrozenColumns(1);

    sheet.setColumnWidth(1, 330);

    for (let column = 2; column <= columns; column++) {
        sheet.setColumnWidth(column, 105);
    }

    const sorted = names.slice().sort(
        (a, b) => a.localeCompare(b, "es")
    );

    appendMonthRows_(sheet, sorted, columns);

    return sheet;
}


// Agrega filas de empleados al final y les da formato.
function appendMonthRows_(sheet, names, columns) {
    if (names.length === 0) {
        return;
    }

    const startRow = sheet.getLastRow() + 1;

    sheet.getRange(startRow, 1, names.length, 1)
        .setValues(names.map(name => [name]))
        .setBackground(ATTENDANCE.colors.monthHeader);

    if (columns > 1) {
        sheet.getRange(
            startRow, 2, names.length, columns - 1
        )
            .setHorizontalAlignment("center")
            .setFontWeight("bold");
    }

    sheet.getRange(startRow, 1, names.length, columns)
        .setBorder(
            true, true, true, true, true, true,
            "#D9D9D9",
            SpreadsheetApp.BorderStyle.SOLID
        );
}


// Marca en la pestana del mes la asistencia de "date".
// results: filas [date, userId, employee, status, time, messageId]
function updateMonthlySheet_(ss, date, results, cutoff) {
    const parts = date.split("-").map(Number);
    const year = parts[0];
    const month = parts[1];

    // Solo hay columnas para lunes a viernes.
    if (!getWeekdayDates_(year, month).includes(date)) {
        console.warn(
            "Monthly tab skipped: " + date +
            " is not a weekday."
        );
        return;
    }

    const sheetName = getMonthSheetName_(year, month);

    const sheet =
        ss.getSheetByName(sheetName) ||
        createMonthSheet_(
            ss, year, month, getActiveEmployeeNames_(ss)
        );

    const columns = sheet.getLastColumn();

    // Empleados del roster que aun no estan en la pestana.
    const lastRow = sheet.getLastRow();

    const known = new Set();

    if (lastRow > 1) {
        sheet.getRange(2, 1, lastRow - 1, 1)
            .getDisplayValues()
            .forEach(row => known.add(normalizeText_(row[0])));
    }

    const missing = [];

    for (const row of results) {
        if (row[3] === "PRESENT - NOT ON ROSTER") continue;

        const key = normalizeText_(row[2]);

        if (!known.has(key)) {
            known.add(key);
            missing.push(String(row[2]));
        }
    }

    appendMonthRows_(sheet, missing, columns);

    // Columna del dia.
    const headers = sheet.getRange(1, 1, 1, columns)
        .getDisplayValues()[0];

    const column = headers.indexOf(
        formatMonthHeader_(date)
    ) + 1;

    if (column === 0) {
        console.warn(
            "Monthly tab: column not found for " + date
        );
        return;
    }

    // Fila de cada empleado.
    const rowCount = sheet.getLastRow() - 1;

    const rowByName = new Map();

    sheet.getRange(2, 1, rowCount, 1)
        .getDisplayValues()
        .forEach((row, index) => {
            rowByName.set(normalizeText_(row[0]), index);
        });

    const range = sheet.getRange(2, column, rowCount, 1);

    const values = range.getValues();
    const backgrounds = range.getBackgrounds();
    const fontColors = range.getFontColors();

    const colors = ATTENDANCE.colors;

    for (const row of results) {
        if (row[3] === "PRESENT - NOT ON ROSTER") continue;

        const index = rowByName.get(
            normalizeText_(row[2])
        );

        if (index === undefined) continue;

        if (row[3] === "EXEMPT") {
            values[index][0] = "E";
            backgrounds[index][0] = colors.exempt;
            fontColors[index][0] = colors.exemptText;

        } else if (row[3] === "HOLIDAY") {
            values[index][0] = "F";
            backgrounds[index][0] = colors.holiday;
            fontColors[index][0] = colors.holidayText;

        } else if (row[3] === "ON VACATION") {
            values[index][0] = "V";
            backgrounds[index][0] = colors.vacation;
            fontColors[index][0] = colors.vacationText;

        } else if (row[3] === "PRESENT") {
            const late = row[4] > cutoff + ":00";

            values[index][0] = "X";
            backgrounds[index][0] =
                late ? colors.late : colors.onTime;
            fontColors[index][0] =
                late ? colors.lateText : colors.onTimeText;

        } else {
            // NO CHECK-IN: celda vacia.
            values[index][0] = "";
            backgrounds[index][0] = "#FFFFFF";
            fontColors[index][0] = "#000000";
        }
    }

    range.setValues(values);
    range.setBackgrounds(backgrounds);
    range.setFontColors(fontColors);

    console.log("MONTHLY TAB UPDATED: " + sheetName);
}


// ========================================
// 22. FLEXIBLE ATTENDANCE MESSAGE DETECTION
// ========================================

// Un mensaje cuenta como asistencia cuando EMPIEZA con una
// frase valida (Config!B3 o ATTENDANCE.builtInPhrases):
//   - Ignora mayusculas, acentos, signos y emojis.
//   - Permite palabras previas ("Muy buenos dias", "Hola, buen dia").
//   - Permite texto despues ("Buen dia, reporto mi entrada").
//   - Tolera errores pequenos de escritura ("Gooday", "buenooos").
//   - Descarta "buenas tardes" / "buenas noches".
// No cuenta si la frase aparece en medio de un texto largo
// ("Que tengan un excelente dia").

// Texto -> palabras en minuscula, sin acentos ni simbolos.
function tokenizeMessage_(value) {
    return String(value)
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "")
        .toLowerCase()
        .replace(/[^a-z0-9\s]/g, " ")
        .replace(/(.)\1{2,}/g, "$1")
        .split(/\s+/)
        .filter(Boolean);
}


// Lista unica de frases (sin espacios) a partir de
// Config!B3 y las integradas.
function buildAttendancePhrases_(configPhrases) {
    const phrases = new Set();

    String(configPhrases)
        .split(",")
        .concat(ATTENDANCE.builtInPhrases)
        .forEach(phrase => {
            const compact = tokenizeMessage_(phrase).join("");

            if (compact) {
                phrases.add(compact);
            }
        });

    return Array.from(phrases);
}


// Errores permitidos segun la longitud de la frase.
function phraseTolerance_(phrase) {
    if (phrase.length >= 10) return 2;
    if (phrase.length >= 6) return 1;
    return 0;
}


// Distancia de edicion (Levenshtein).
function editDistance_(a, b) {
    if (a === b) return 0;

    let previous = [];

    for (let j = 0; j <= b.length; j++) {
        previous.push(j);
    }

    for (let i = 1; i <= a.length; i++) {
        const current = [i];

        for (let j = 1; j <= b.length; j++) {
            const cost = a[i - 1] === b[j - 1] ? 0 : 1;

            current.push(Math.min(
                previous[j] + 1,
                current[j - 1] + 1,
                previous[j - 1] + cost
            ));
        }

        previous = current;
    }

    return previous[b.length];
}


function isAttendanceMessage_(text, phrases) {
    const tokens = tokenizeMessage_(text);

    // Saltar palabras previas al saludo.
    let start = 0;

    while (
        start < tokens.length &&
        ATTENDANCE.fillerWords.includes(tokens[start])
    ) {
        start++;
    }

    // Probar con las primeras 1 a 4 palabras.
    for (
        let count = 1;
        count <= 4 && start + count <= tokens.length;
        count++
    ) {
        const next = tokens[start + count];

        if (
            next &&
            ATTENDANCE.excludedNextWords.includes(next)
        ) {
            continue;
        }

        const candidate = tokens
            .slice(start, start + count)
            .join("");

        for (const phrase of phrases) {
            // Descartar rapido si el largo no es compatible.
            const tolerance = phraseTolerance_(phrase);

            if (
                Math.abs(candidate.length - phrase.length) >
                tolerance
            ) {
                continue;
            }

            if (editDistance_(candidate, phrase) <= tolerance) {
                return true;
            }
        }
    }

    return false;
}


// ========================================
// 23. EMAIL REPORT
// ========================================

// Config!B6: correos separados por coma o punto y coma.
// Vacio = no se envia reporte.
function parseReportEmails_(value) {
    const emails = String(value)
        .split(/[,;\s]+/)
        .map(email => email.trim())
        .filter(Boolean);

    emails.forEach(email => {
        if (!/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(email)) {
            throw new Error(
                "Config!B6 has an invalid email: " + email
            );
        }
    });

    return Array.from(new Set(emails));
}


function escapeHtml_(value) {
    return String(value)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;");
}


// Config!B7: nombres separados por coma, punto y coma o salto de
// linea. Devuelve un Map nombre normalizado -> nombre escrito.
function parseExemptNames_(value) {
    const names = new Map();

    String(value)
        .split(/[,;\n]+/)
        .map(name => name.trim())
        .filter(Boolean)
        .forEach(name => names.set(normalizeText_(name), name));

    return names;
}


// YYYY-MM-DD + n dias naturales (n puede ser negativo).
function addDays_(date, days) {
    const current = new Date(date + "T12:00:00Z");

    current.setUTCDate(current.getUTCDate() + days);

    return current.toISOString().slice(0, 10);
}


// Cumpleanos que se anuncian en "date": los de ese dia y, si es
// lunes, tambien los del sabado y domingo anteriores (los avisos
// diarios no corren en fin de semana). Devuelve
// [{ userId, name, date, label }] en orden cronologico y luego por
// nombre. label es "" para los de hoy y, para los del fin de
// semana, algo como "sábado 10/01".
function getBirthdayNotice_(employeeSheet, date) {
    const dates = [date];

    if (new Date(date + "T12:00:00Z").getUTCDay() === 1) {
        dates.unshift(addDays_(date, -2), addDays_(date, -1));
    }

    const result = [];

    dates.forEach(day => {
        const label = day === date
            ? ""
            : formatLongDate_(day).split(" ")[0] + " " +
                day.slice(8) + "/" + day.slice(5, 7);

        getBirthdays_(employeeSheet, day).forEach(person =>
            result.push({
                userId: person.userId,
                name: person.name,
                date: day,
                label: label
            })
        );
    });

    return result;
}


// "de hoy", "del fin de semana" o "de hoy y del fin de semana".
function birthdayTitle_(birthdays) {
    const hasToday = birthdays.some(person => !person.label);
    const hasWeekend = birthdays.some(person => person.label);

    if (hasToday && hasWeekend) return "de hoy y del fin de semana";
    if (hasWeekend) return "del fin de semana";

    return "de hoy";
}


// Empleados activos que cumplen anos en "date" (YYYY-MM-DD).
// Lee Employees!F (Birthday); solo cuentan el mes y el dia.
// Quien nacio un 29 de febrero se felicita el 28 de febrero en
// los anos no bisiestos. Una fecha ilegible se omite con una
// advertencia. Devuelve [{ userId, name }] ordenado por nombre.
function getBirthdays_(employeeSheet, date) {
    const birthdays = [];

    if (
        !employeeSheet ||
        employeeSheet.getLastRow() < 2 ||
        employeeSheet.getMaxColumns() < 6
    ) {
        return birthdays;
    }

    const year = Number(date.slice(0, 4));

    const leapYear =
        year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);

    const monthDay = date.slice(5);

    employeeSheet
        .getRange(2, 1, employeeSheet.getLastRow() - 1, 6)
        .getValues()
        .forEach((row, index) => {
            const userId = String(row[0]).trim();
            const text = String(row[5]).trim();

            if (!userId || !text) return;

            const activeText = String(row[2]).trim().toUpperCase();

            const active =
                activeText === "" ||
                ["TRUE", "YES", "SI", "SÍ", "1"].includes(activeText);

            if (!active) return;

            // Acepta fechas reales de Sheets o texto.
            const birthday = parseAssignmentDate_(row[5]);

            if (!birthday) {
                console.warn(
                    "Employees row " + (index + 2) +
                    ": unreadable Birthday: " + text
                );
                return;
            }

            const birthdayMonthDay = birthday.slice(5);

            const matches =
                birthdayMonthDay === monthDay ||
                (
                    birthdayMonthDay === "02-29" &&
                    !leapYear &&
                    monthDay === "02-28"
                );

            if (matches) {
                birthdays.push({
                    userId: userId,
                    name: String(row[1]).trim() || userId
                });
            }
        });

    return birthdays.sort((a, b) => a.name.localeCompare(b.name));
}


// Texto de retraso: "7 min", "1 h 27 min".
function formatDelay_(time, cutoff) {
    const t = String(time).split(":").map(Number);
    const c = String(cutoff).split(":").map(Number);

    const seconds =
        (t[0] * 3600 + t[1] * 60 + (t[2] || 0)) -
        (c[0] * 3600 + c[1] * 60);

    if (seconds < 60) {
        return "menos de 1 min";
    }

    const minutes = Math.floor(seconds / 60);

    if (minutes < 60) {
        return minutes + " min";
    }

    const hours = Math.floor(minutes / 60);
    const rest = minutes % 60;

    return hours + " h" + (rest ? " " + rest + " min" : "");
}


// 2026-11-12 -> "jueves 12 de noviembre de 2026"
function formatLongDate_(date) {
    const parts = date.split("-").map(Number);

    const days = [
        "domingo", "lunes", "martes", "miércoles",
        "jueves", "viernes", "sábado"
    ];

    const weekday = new Date(
        Date.UTC(parts[0], parts[1] - 1, parts[2])
    ).getUTCDay();

    return days[weekday] + " " + parts[2] + " de " +
        ATTENDANCE.monthNames[parts[1] - 1].toLowerCase() +
        " de " + parts[0];
}


// Envia la lista de empleados tarde y sin registro.
// results: filas [date, userId, employee, status, time, messageId]
function sendAttendanceReport_(
    recipients,
    date,
    results,
    cutoff,
    spreadsheetUrl,
    holidayInfo,
    employeeInfo,
    areaList,
    birthdays,
    holidayNotice
) {
    if (recipients.length === 0) {
        return;
    }

    holidayInfo = holidayInfo || [];
    areaList = areaList || [];
    birthdays = birthdays || [];

    // Sin holidayNotice se usan solo los festivos de hoy que ya
    // calculo la ejecucion.
    holidayNotice = holidayNotice || {
        today: holidayInfo.map(info => ({
            country: info.country,
            name: info.name
        })),
        next: { label: "", items: [] }
    };

    // Area y pais de cada fila por ID de usuario (Employees!E y D).
    // Sin area asignada: "Sin área".
    const infoOf = row =>
        (employeeInfo && employeeInfo.get(row[1])) || {};

    const areaOf = row => infoOf(row).area || "Sin área";

    const countryOf = row =>
        ATTENDANCE.countries[infoOf(row).country] || "—";

    const isLate = row => row[4] > cutoff + ":00";

    const present = results.filter(row => row[3] === "PRESENT");

    const late = present
        .filter(isLate)
        .sort((a, b) => String(a[4]).localeCompare(String(b[4])));

    const onTimeCount = present.length - late.length;

    const onVacation = results
        .filter(row => row[3] === "ON VACATION")
        .sort((a, b) => String(a[2]).localeCompare(String(b[2])));

    const vacationCount = onVacation.length;

    const holidayCount = results
        .filter(row => row[3] === "HOLIDAY").length;

    // Empleados que tienen festivo hoy, por pais.
    const holidayCounts = new Map(
        holidayInfo.map(info => [info.country, info.count])
    );

    // "🇨🇴 Colombia: Navidad (12 empleados)". El conteo solo se
    // muestra en los festivos de hoy.
    const holidayEntry = (item, withCount) => {
        const count = withCount ? holidayCounts.get(item.country) : 0;

        return (ATTENDANCE.countryFlags[item.country] || "🎌") + " " +
            ATTENDANCE.countries[item.country] + ": " + item.name +
            (count
                ? " (" + count + (count === 1 ? " empleado" : " empleados") + ")"
                : "");
    };

    const holidayToday = holidayNotice.today
        .map(item => holidayEntry(item, true));

    const holidayNext = holidayNotice.next.items
        .map(item => holidayEntry(item, false));

    const missing = results
        .filter(row => row[3] === "NO CHECK-IN")
        .sort((a, b) => String(a[2]).localeCompare(String(b[2])));

    if (late.length === 0 && missing.length === 0) {
        console.log("Email report skipped: nothing to report.");
        return;
    }

    const longDate = formatLongDate_(date);

    const subject =
        "Asistencia " + date + ": " +
        late.length + " tarde, " +
        missing.length + " sin registro";

    // ---------- Version texto ----------
    const lines = [
        "Reporte de asistencia - " + longDate,
        "Hora limite de entrada: " + cutoff,
        "",
        "A tiempo: " + onTimeCount +
            " | Tarde: " + late.length +
            " | Vacaciones: " + vacationCount +
            (holidayCount > 0 ? " | Festivo: " + holidayCount : "") +
            " | Sin registro: " + missing.length,
        ...(holidayToday.length > 0
            ? ["Festivo hoy - " + holidayToday.join("; ")]
            : []),
        ...(holidayNext.length > 0
            ? [
                "Festivo " + holidayNotice.next.label + " - " +
                holidayNext.join("; ")
            ]
            : []),
        "",
        "LLEGARON TARDE (" + late.length + ")"
    ];

    late.forEach(row =>
        lines.push(
            "- " + row[2] + " | " + areaOf(row) + " | " + countryOf(row) +
            " | " + row[4] +
            " (" + formatDelay_(row[4], cutoff) + ")"
        )
    );

    lines.push("");
    lines.push("SIN REGISTRO (" + missing.length + ")");
    missing.forEach(row =>
        lines.push(
            "- " + row[2] + " | " + areaOf(row) +
            " | " + countryOf(row)
        )
    );

    // Solo si hay personas de vacaciones.
    if (vacationCount > 0) {
        lines.push("");
        lines.push("DE VACACIONES (" + vacationCount + ")");
        onVacation.forEach(row =>
            lines.push(
                "- " + row[2] + " | " + areaOf(row) +
                " | " + countryOf(row)
            )
        );
    }

    // Solo si alguien cumple anos hoy.
    if (birthdays.length > 0) {
        lines.push("");
        lines.push("CUMPLEAÑOS (" + birthdays.length + ")");
        birthdays.forEach(person => {
            const row = [date, person.userId, person.name];

            lines.push(
                "- " + person.name + " | " + areaOf(row) +
                " | " + countryOf(row) +
                (person.label ? " | " + person.label : "")
            );
        });
    }

    lines.push("");
    lines.push(spreadsheetUrl);

    // ---------- Version HTML ----------
    // Solo estilos en linea y tablas: es lo que
    // soportan Gmail y Outlook.
    const colors = ATTENDANCE.colors;
    const font = "font-family:Arial,Helvetica,sans-serif;";

    const cardWidth = holidayCount > 0 ? "20%" : "25%";

    const statCell = (label, value, background, color) =>
        '<td align="center" width="' + cardWidth +
            '" style="padding:4px;">' +
            '<table role="presentation" width="100%" cellpadding="0" ' +
                'cellspacing="0" style="background:' + background +
                ';border-radius:8px;"><tr>' +
                '<td align="center" style="padding:14px 4px;' + font + '">' +
                    '<div style="font-size:28px;font-weight:bold;color:' +
                        color + ';line-height:1;">' + value + '</div>' +
                    '<div style="font-size:12px;color:' + color +
                        ';margin-top:6px;">' + label + '</div>' +
                '</td></tr></table>' +
        '</td>';

    const cell = (content, extra) =>
        '<td style="padding:10px 14px;border-bottom:1px solid #E5E7EB;' +
            font + 'font-size:14px;color:#111827;' + (extra || "") +
            '">' + content + '</td>';

    const headCell = (label, width) =>
        '<td align="left"' + (width ? ' width="' + width + '"' : '') +
            ' style="padding:8px 14px;' +
            font + 'font-size:11px;font-weight:bold;color:#6B7280;' +
            'text-transform:uppercase;letter-spacing:0.5px;' +
            'background:#F9FAFB;border-bottom:1px solid #E5E7EB;">' +
            label + '</td>';

    const section = (title, count, background, color, headers, bodyRows) =>
        '<tr><td style="padding:22px 28px 0 28px;">' +
            '<table role="presentation" width="100%" cellpadding="0" ' +
                'cellspacing="0"><tr>' +
                '<td style="' + font + 'font-size:16px;font-weight:bold;' +
                    'color:#111827;">' + title + '</td>' +
                '<td align="right"><span style="display:inline-block;' +
                    'padding:3px 12px;border-radius:12px;background:' +
                    background + ';color:' + color + ';' + font +
                    'font-size:13px;font-weight:bold;">' + count +
                '</span></td></tr></table>' +
            '<table role="presentation" width="100%" cellpadding="0" ' +
                'cellspacing="0" style="margin-top:10px;border:1px solid ' +
                '#E5E7EB;border-radius:8px;border-collapse:separate;' +
                'overflow:hidden;">' +
                '<tr>' + headers.join("") + '</tr>' +
                bodyRows +
            '</table>' +
        '</td></tr>';

    const emptyRow = (columns) =>
        '<tr><td colspan="' + columns + '" style="padding:14px;' + font +
            'font-size:14px;color:#6B7280;">Ninguno</td></tr>';

    // Etiqueta de color (pastilla).
    const badge = (text, style) =>
        '<span style="display:inline-block;white-space:nowrap;padding:3px 10px;' +
            'border-radius:10px;background:' + style.background +
            ';color:' + style.text + ';font-size:12px;' +
            'font-weight:bold;">' + escapeHtml_(text) + '</span>';

    // Cada area toma su color segun su posicion en Config!C.
    const areaBadge = row => {
        const area = areaOf(row);
        const index = areaList.indexOf(area);

        return badge(
            area,
            index < 0
                ? colors.neutralBadge
                : colors.areaPalette[index % colors.areaPalette.length]
        );
    };

    const countryBadge = row =>
        badge(
            countryOf(row),
            colors.countryColors[infoOf(row).country] ||
                colors.neutralBadge
        );

    const stripe = index =>
        '<tr style="background:' +
            (index % 2 ? "#F9FAFB" : "#FFFFFF") + ';">';

    // Recuadro gris con un titulo y una linea por pais.
    const holidayBanner = (title, items) =>
        '<tr><td style="padding:14px 28px 0 28px;">' +
            '<div style="padding:10px 14px;border-radius:8px;background:' +
            colors.holiday + ';color:' + colors.holidayText + ';' +
            font + 'font-size:13px;line-height:1.6;">' +
            '<strong>' + escapeHtml_(title) + '</strong>' +
            items.map(item => '<br>' + escapeHtml_(item)).join("") +
            '</div></td></tr>';

    const lateRows = late.length === 0
        ? emptyRow(5)
        : late.map((row, index) =>
                stripe(index) +
                    cell(escapeHtml_(row[2])) +
                    cell(areaBadge(row)) +
                    cell(countryBadge(row)) +
                    cell(escapeHtml_(row[4]), "color:" + colors.lateText + ";") +
                    cell(
                        '<span style="display:inline-block;padding:2px 10px;' +
                            'border-radius:10px;background:' + colors.late +
                            ';color:' + colors.lateText + ';font-size:12px;' +
                            'font-weight:bold;">' +
                            escapeHtml_(formatDelay_(row[4], cutoff)) + '</span>'
                    ) +
                '</tr>'
            ).join("");

    const peopleRows = list => list.map((row, index) =>
        stripe(index) +
            cell(escapeHtml_(row[2])) +
            cell(areaBadge(row)) +
            cell(countryBadge(row)) +
        '</tr>'
    ).join("");

    const missingRows = missing.length === 0
        ? emptyRow(3)
        : peopleRows(missing);

    const vacationRows = peopleRows(onVacation);

    // Mismas columnas que las otras listas: area y pais salen de
    // Employees por ID. Si hay cumpleanos del fin de semana
    // (lunes) se agrega la columna "Día".
    const birthdayHasWeekend = birthdays.some(person => person.label);

    const birthdayRows = birthdays.map((person, index) => {
        const row = [date, person.userId, person.name];

        return stripe(index) +
            cell(escapeHtml_(person.name)) +
            cell(areaBadge(row)) +
            cell(countryBadge(row)) +
            (birthdayHasWeekend
                ? cell(
                    escapeHtml_(person.label || "Hoy"),
                    "color:#4B5563;font-size:13px;white-space:nowrap;"
                )
                : "") +
        '</tr>';
    }).join("");

    const generated = Utilities.formatDate(
        new Date(),
        ATTENDANCE.timezone,
        "dd/MM/yyyy HH:mm"
    );

    const html =
        '<div style="background:#F3F4F6;padding:24px 8px;">' +
        '<table role="presentation" align="center" width="100%" ' +
            'cellpadding="0" cellspacing="0" style="max-width:820px;' +
            'margin:0 auto;background:#FFFFFF;border-radius:12px;' +
            'overflow:hidden;' + font + '">' +

            // Encabezado
            '<tr><td style="background:' + colors.header +
                ';padding:26px 28px;">' +
                '<div style="' + font + 'color:#BFD3F2;font-size:12px;' +
                    'letter-spacing:1px;text-transform:uppercase;">' +
                    '📋 Reporte de asistencia</div>' +
                '<div style="' + font + 'color:#FFFFFF;font-size:22px;' +
                    'font-weight:bold;margin-top:6px;">' +
                    escapeHtml_(longDate) + '</div>' +
                '<div style="' + font + 'color:#BFD3F2;font-size:13px;' +
                    'margin-top:6px;">Hora límite de entrada: ' +
                    escapeHtml_(cutoff) + '</div>' +
            '</td></tr>' +

            // Resumen
            '<tr><td style="padding:20px 24px 0 24px;">' +
                '<table role="presentation" width="100%" cellpadding="0" ' +
                    'cellspacing="0"><tr>' +
                    statCell("✅ A tiempo", onTimeCount,
                        colors.onTime, colors.onTimeText) +
                    statCell("⏰ Tarde", late.length,
                        colors.late, colors.lateText) +
                    statCell("🌴 Vacaciones", vacationCount,
                        colors.vacation, colors.vacationText) +
                    (holidayCount > 0
                        ? statCell("🎌 Festivo", holidayCount,
                            colors.holiday, colors.holidayText)
                        : "") +
                    statCell("⚠️ Sin registro", missing.length,
                        colors.missing, colors.missingText) +
                '</tr></table>' +
            '</td></tr>' +

            // Festivos de hoy y del siguiente dia habil (solo si hay)
            (holidayToday.length > 0
                ? holidayBanner("🎌 Festivo hoy", holidayToday)
                : "") +
            (holidayNext.length > 0
                ? holidayBanner(
                    "📆 Festivo " + holidayNotice.next.label,
                    holidayNext
                )
                : "") +

            // Listas
            section(
                "⏰ Llegaron tarde", late.length,
                colors.late, colors.lateText,
                [
                    headCell("Empleado", "34%"),
                    headCell("Área", "21%"),
                    headCell("País", "13%"),
                    headCell("Hora", "12%"),
                    headCell("Retraso", "20%")
                ],
                lateRows
            ) +
            section(
                "⚠️ Sin registro de entrada", missing.length,
                colors.missing, colors.missingText,
                [
                    headCell("Empleado", "54%"),
                    headCell("Área", "28%"),
                    headCell("País", "18%")
                ],
                missingRows
            ) +

            // Vacaciones (solo si hay personas)
            (vacationCount > 0
                ? section(
                    "🌴 De vacaciones", vacationCount,
                    colors.vacation, colors.vacationText,
                    [
                        headCell("Empleado", "54%"),
                        headCell("Área", "28%"),
                        headCell("País", "18%")
                    ],
                    vacationRows
                )
                : "") +

            // Cumpleanos (solo si hay personas)
            (birthdays.length > 0
                ? section(
                    "🎂 Cumpleaños " + birthdayTitle_(birthdays),
                    birthdays.length,
                    colors.birthday, colors.birthdayText,
                    birthdayHasWeekend
                        ? [
                            headCell("Empleado", "38%"),
                            headCell("Área", "24%"),
                            headCell("País", "14%"),
                            headCell("Día", "24%")
                        ]
                        : [
                            headCell("Empleado", "54%"),
                            headCell("Área", "28%"),
                            headCell("País", "18%")
                        ],
                    birthdayRows
                )
                : "") +

            // Boton
            '<tr><td align="center" style="padding:28px;">' +
                '<a href="' + escapeHtml_(spreadsheetUrl) + '" ' +
                    'style="display:inline-block;padding:12px 28px;' +
                    'background:' + colors.header + ';color:#FFFFFF;' +
                    'text-decoration:none;border-radius:8px;' + font +
                    'font-size:14px;font-weight:bold;">' +
                    '📊 Abrir hoja de asistencia</a>' +
            '</td></tr>' +

            // Pie
            '<tr><td style="padding:16px 28px;background:#F9FAFB;' +
                'border-top:1px solid #E5E7EB;' + font + 'font-size:12px;' +
                'color:#6B7280;">Generado automáticamente el ' +
                escapeHtml_(generated) + '.</td></tr>' +

        '</table></div>';

    MailApp.sendEmail({
        to: recipients.join(","),
        subject: subject,
        name: "Control de asistencia",
        body: lines.join("\n"),
        htmlBody: htmlEmoji_(html)
    });

    console.log(
        "Email report sent to: " + recipients.join(", ")
    );
}


// ========================================
// 24. DASHBOARD
// ========================================

// Pestana "Dashboard": filtros (mes, pais, empleado), tarjetas,
// cinco graficas, dos rankings y una tabla por empleado.
//
// Los filtros funcionan desde la propia hoja: todo lo que se ve
// son formulas que leen Dashboard!B3:B5, asi que al cambiar un
// filtro se actualiza al instante, sin ejecutar nada.
//
// El script solo escribe los datos y las formulas, y lo hace en
// cada ejecucion de asistencia (o con refreshDashboard):
//   - "DashData": una fila por empleado y dia, listas para los
//     filtros y las tablas con formulas que alimentan las graficas.
//   - "Dashboard": diseno, tarjetas, rankings y detalle.
//
// Reglas de calculo:
//   - Sabados y domingos no cuentan.
//   - Vacaciones y festivos no cuentan como falta ni bajan los
//     porcentajes: se muestran aparte.
//   - % asistencia  = (a tiempo + tarde) / (a tiempo + tarde + sin registro)
//   - % puntualidad = a tiempo / (a tiempo + tarde)
//   - "Tarde" usa la hora limite de Config!B5 vigente en la
//     ultima ejecucion de asistencia.
//   - El pais sale de Employees!D (el actual, no el de la fecha).
//   - PRESENT - NOT ON ROSTER no se incluye.

const DASHBOARD_ALL = "Todos";
const DASHBOARD_DETAIL_ROWS = 100;
const DASHBOARD_RANK_ROWS = 10;
const DASHBOARD_DAILY_ROWS = 31;
const DASHBOARD_MONTH_ROWS = 12;
const DASHBOARD_HIST_FIRST = 24; // franja de 06:00 (24 * 15 min)
const DASHBOARD_HIST_LAST = 51;  // franja de 12:45


// Reconstruye los datos y las formulas del dashboard. Las
// ejecuciones de asistencia ya lo hacen; no hace falta para
// cambiar filtros.
function refreshDashboard() {
    const lock = LockService.getScriptLock();

    if (!lock.tryLock(10000)) {
        throw new Error(
            "Another attendance execution is running."
        );
    }

    try {
        refreshDashboard_();
    } finally {
        lock.releaseLock();
    }
}


function refreshDashboardSafely_() {
    try {
        refreshDashboard_();
    } catch (error) {
        console.warn(
            "Dashboard could not be refreshed: " + error.message
        );
    }
}


// A, B, ... Z, AA, AB ...
function colLetter_(number) {
    let letters = "";

    while (number > 0) {
        const remainder = (number - 1) % 26;

        letters = String.fromCharCode(65 + remainder) + letters;
        number = Math.floor((number - 1) / 26);
    }

    return letters;
}


// Filas de Attendance listas para calcular.
// { date, month, weekday, employee, country, kind, seconds }
// kind: ontime | late | absent | vacation | holiday
function readDashboardRows_(ss, cutoff) {
    const attendance = ss.getSheetByName(
        ATTENDANCE.sheets.attendance
    );

    const employees = ss.getSheetByName(
        ATTENDANCE.sheets.employees
    );

    const rows = [];

    if (!attendance || attendance.getLastRow() < 2) {
        return rows;
    }

    const countryById = new Map();

    if (
        employees &&
        employees.getLastRow() > 1 &&
        employees.getMaxColumns() >= 4
    ) {
        employees
            .getRange(2, 1, employees.getLastRow() - 1, 4)
            .getDisplayValues()
            .forEach(row => {
                const id = String(row[0]).trim();

                if (!id) return;

                const text = String(row[3]).trim();

                countryById.set(
                    id,
                    text
                        ? parseCountry_(text)
                        : ATTENDANCE.defaultCountry
                );
            });
    }

    const cutoffParts = cutoff.split(":").map(Number);
    const cutoffSeconds =
        cutoffParts[0] * 3600 + cutoffParts[1] * 60;

    attendance
        .getRange(2, 1, attendance.getLastRow() - 1, 6)
        .getDisplayValues()
        .forEach(row => {
            const date = String(row[0]).trim();

            if (!isValidDateString_(date)) return;

            const weekday = new Date(
                date + "T12:00:00Z"
            ).getUTCDay();

            if (weekday === 0 || weekday === 6) return;

            const status = String(row[3]).trim();

            let kind = "";
            let seconds = 0;

            if (status === "NO CHECK-IN") {
                kind = "absent";

            } else if (status === "ON VACATION") {
                kind = "vacation";

            } else if (status === "HOLIDAY") {
                kind = "holiday";

            } else if (status === "PRESENT") {
                const match = String(row[4]).trim().match(
                    /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/
                );

                if (!match) return;

                seconds =
                    Number(match[1]) * 3600 +
                    Number(match[2]) * 60 +
                    Number(match[3] || 0);

                kind = seconds > cutoffSeconds ? "late" : "ontime";

            } else {
                return;
            }

            rows.push({
                date: date,
                month: date.slice(0, 7),
                weekday: weekday,
                employee: String(row[2]).trim(),
                country:
                    countryById.get(String(row[1]).trim()) || "",
                kind: kind,
                seconds: seconds,
                lateMinutes: kind === "late"
                    ? Math.round((seconds - cutoffSeconds) / 60)
                    : 0
            });
        });

    return rows;
}


function uniqueSorted_(values, descending) {
    const list = Array.from(new Set(values));

    list.sort((a, b) => String(a).localeCompare(String(b), "es"));

    return descending ? list.reverse() : list;
}


function addDashboardChart_(dash, range, row, column, title, options) {
    if (!range) return;

    const builder = dash.newChart()
        .setChartType(Charts.ChartType.COLUMN)
        .addRange(range)
        .setNumHeaders(1)
        .setPosition(row, column, 0, 0)
        .setOption("title", title)
        .setOption("width", 600)
        .setOption("height", 300)
        .setOption("legend", {
            position: options.legend || "bottom"
        })
        .setOption("colors", options.colors);

    if (options.stacked) {
        builder.setOption("isStacked", true);
    }

    if (options.max) {
        builder.setOption("vAxis", {
            viewWindow: { min: 0, max: options.max }
        });
    }

    dash.insertChart(builder.build());
}


function refreshDashboard_() {
    const ss = getAttendanceSpreadsheet_();
    const cutoff = getCutoffTime_();
    const colors = ATTENDANCE.colors;

    const dash = getOrCreateSheet_(
        ss, ATTENDANCE.sheets.dashboard
    );

    const data = getOrCreateSheet_(
        ss, ATTENDANCE.sheets.dashboardData
    );

    const dashRef = "'" + ATTENDANCE.sheets.dashboard + "'!";
    const dataRef = "'" + ATTENDANCE.sheets.dashboardData + "'!";

    // Celdas de los filtros.
    const FM = dashRef + "$B$3";
    const FC = dashRef + "$B$4";
    const FE = dashRef + "$B$5";

    // ---------- Datos base ----------
    const rows = readDashboardRows_(ss, cutoff).sort((a, b) =>
        a.date.localeCompare(b.date) ||
        a.employee.localeCompare(b.employee, "es")
    );

    const employees = uniqueSorted_(rows.map(row => row.employee));
    const empIndex = new Map(
        employees.map((name, index) => [name, index + 1])
    );

    const empCountry = new Map();

    rows.forEach(row => {
        if (row.country && !empCountry.has(row.employee)) {
            empCountry.set(row.employee, row.country);
        }
    });

    const dates = uniqueSorted_(rows.map(row => row.date));
    const months = uniqueSorted_(rows.map(row => row.month));

    const dayIndex = date => Math.floor(Date.UTC(
        Number(date.slice(0, 4)),
        Number(date.slice(5, 7)) - 1,
        Number(date.slice(8, 10))
    ) / 86400000);

    const monthIndex = month =>
        Number(month.slice(0, 4)) * 12 +
        Number(month.slice(5, 7)) - 1;

    // ---------- Columnas de DashData ----------
    const C = {};
    let next = 1;

    const alloc = (name, width) => {
        C[name] = next;
        next += width || 1;
    };

    // Filas base (A:N).
    ["dayIdx", "date", "month", "weekday", "employee", "country",
        "kind", "bucket", "lateMin", "flag", "flagNoMonth",
        "flagNoCountry", "monthIdx", "empIdx"].forEach(n => alloc(n));
    next++;

    // Listas.
    ["monthOptions", "employeeOptions", "countryOptions"]
        .forEach(n => alloc(n));
    next++;
    ["dateText", "dateMonth", "dateIdx", "dateFlag", "monthLabel", "monthKey",
        "eIdx", "eName", "eCountry"].forEach(n => alloc(n));
    next++;

    // Tablas con formulas.
    ["sumLabel", "sumValue"].forEach(n => alloc(n));
    next++;
    ["dailyLabel", "dailyOn", "dailyLate", "dailyAbs"]
        .forEach(n => alloc(n));
    ["dailyHelpLabel", "dailyHelp"].forEach(n => alloc(n));
    next++;
    ["monthlyLabel", "monthlyOn", "monthlyLate", "monthlyAbs"]
        .forEach(n => alloc(n));
    ["monthlyHelpLabel", "monthlyHelp"].forEach(n => alloc(n));
    next++;
    ["histLabel", "histCount"].forEach(n => alloc(n));
    next++;
    ["ctryName", "ctryAtt", "ctryPunt", "ctryOn", "ctryLate",
        "ctryAbs"].forEach(n => alloc(n));
    next++;
    ["wdLabel", "wdLate", "wdAbs"].forEach(n => alloc(n));
    next++;
    ["eOn", "eLate", "eAbs", "eVac", "eHol", "eLateMin", "eTotal",
        "eKey", "eLateScore", "eAbsScore", "eAtt"]
        .forEach(n => alloc(n));
    next++;
    ["dKey", "dName", "dCountry", "dOn", "dLate", "dAbs", "dVac",
        "dHol", "dAtt"].forEach(n => alloc(n));
    next++;
    ["rlScore", "rlName", "rlCount", "rlAvg"]
        .forEach(n => alloc(n));
    next++;
    ["raScore", "raName", "raCount"].forEach(n => alloc(n));

    const L = name => colLetter_(C[name]);

    const ddLast = Math.max(rows.length + 1, 2);
    const dateLast = Math.max(dates.length + 1, 2);
    const monthLast = Math.max(months.length + 1, 2);
    const empLast = Math.max(employees.length + 1, 2);

    const range = (name, last) =>
        "$" + L(name) + "$2:$" + L(name) + "$" + last;
    const cellOf = (name, row) => "$" + L(name) + "$" + row;

    const dd = name => range(name, ddLast);
    const dl = name => range(name, dateLast);
    const ml = name => range(name, monthLast);
    const el = name => range(name, empLast);

    const putV = (name, row, matrix) =>
        data.getRange(row, C[name], matrix.length, matrix[0].length)
            .setValues(matrix);

    const putF = (name, row, matrix) =>
        data.getRange(row, C[name], matrix.length, matrix[0].length)
            .setFormulas(matrix);

    const count = (flagName, kindText, extra) =>
        "COUNTIFS(" + (extra || "") + dd(flagName) + ",1," +
        dd("kind") + ',"' + kindText + '")';

    // ---------- Filtros (antes de reescribir nada) ----------
    const monthOptions = [DASHBOARD_ALL].concat(months.slice().reverse());
    const employeeOptions = [DASHBOARD_ALL].concat(employees);
    const countryOptions = [DASHBOARD_ALL].concat(
        Object.keys(ATTENDANCE.countries)
    );

    const currentMonth = Utilities.formatDate(
        new Date(), ATTENDANCE.timezone, "yyyy-MM"
    );

    let month = String(dash.getRange("B3").getDisplayValue()).trim();
    let country = String(dash.getRange("B4").getDisplayValue()).trim();
    let employee = String(dash.getRange("B5").getDisplayValue()).trim();

    if (!monthOptions.includes(month)) {
        month = months.includes(currentMonth)
            ? currentMonth
            : DASHBOARD_ALL;
    }

    if (!countryOptions.includes(country)) {
        country = DASHBOARD_ALL;
    }

    if (!employeeOptions.includes(employee)) {
        employee = DASHBOARD_ALL;
    }

    // ---------- DashData: filas base ----------
    data.clear();

    const textColumns = ["date", "month", "employee", "country",
        "kind", "dateText", "dateMonth", "monthLabel", "monthOptions",
        "employeeOptions", "countryOptions", "eName", "eCountry",
        "histLabel", "ctryName", "wdLabel"];

    textColumns.forEach(name =>
        data.getRange(1, C[name], Math.max(ddLast, 600), 1).setNumberFormat("@")
    );

    const headers = [
        ["dayIdx", "DayIdx"], ["date", "Date"], ["month", "Month"],
        ["weekday", "Weekday"], ["employee", "Employee"],
        ["country", "Country"], ["kind", "Kind"],
        ["bucket", "Bucket15"], ["lateMin", "LateMin"],
        ["flag", "Flag"], ["flagNoMonth", "FlagNoMonth"],
        ["flagNoCountry", "FlagNoCountry"], ["monthIdx", "MonthIdx"],
        ["empIdx", "EmpIdx"], ["monthOptions", "Months"],
        ["employeeOptions", "Employees"],
        ["countryOptions", "Countries"], ["dateText", "Dates"],
        ["dateMonth", "DateMonth"], ["dateIdx", "DateIdx"],
        ["dateFlag", "DateInMonth"],
        ["monthLabel", "MonthAsc"], ["monthKey", "MonthKey"],
        ["eIdx", "EmpIdx"], ["eName", "EmpName"],
        ["eCountry", "EmpCountry"]
    ];

    headers.forEach(([name, label]) =>
        data.getRange(1, C[name]).setValue(label)
    );

    if (rows.length > 0) {
        data.getRange(2, C.dayIdx, rows.length, 9).setValues(
            rows.map(row => [
                dayIndex(row.date),
                row.date,
                row.month,
                row.weekday,
                row.employee,
                row.country || "--",
                row.kind,
                row.kind === "ontime" || row.kind === "late"
                    ? Math.floor(row.seconds / 900)
                    : "",
                row.lateMinutes
            ])
        );

        const flag = (useMonth, useCountry, useEmployee, rowNumber) => {
            const parts = [];

            if (useMonth) {
                parts.push(
                    'OR(' + FM + '="' + DASHBOARD_ALL + '",$' +
                    L("month") + rowNumber + "=" + FM + ")"
                );
            }

            if (useCountry) {
                parts.push(
                    'OR(' + FC + '="' + DASHBOARD_ALL + '",$' +
                    L("country") + rowNumber + "=" + FC + ")"
                );
            }

            if (useEmployee) {
                parts.push(
                    'OR(' + FE + '="' + DASHBOARD_ALL + '",$' +
                    L("employee") + rowNumber + "=" + FE + ")"
                );
            }

            return "=IF(AND(" + parts.join(",") + "),1,0)";
        };

        data.getRange(2, C.flag, rows.length, 3).setFormulas(
            rows.map((row, index) => {
                const rowNumber = index + 2;

                return [
                    flag(true, true, true, rowNumber),
                    flag(false, true, true, rowNumber),
                    flag(true, false, true, rowNumber)
                ];
            })
        );

        data.getRange(2, C.monthIdx, rows.length, 2).setValues(
            rows.map(row => [
                monthIndex(row.month),
                empIndex.get(row.employee)
            ])
        );
    }

    // ---------- DashData: listas ----------
    putV("monthOptions", 2, monthOptions.map(v => [v]));
    putV("employeeOptions", 2, employeeOptions.map(v => [v]));
    putV("countryOptions", 2, countryOptions.map(v => [v]));

    if (dates.length > 0) {
        putV("dateText", 2, dates.map(date => [
            date,
            date.slice(0, 7),
            dayIndex(date)
        ]));
    }

    // 1 si la fecha pertenece al mes elegido (para contar los dias
    // sin formulas de matriz).
    if (dates.length > 0) {
        putF("dateFlag", 2, dates.map((date, index) => [
            "=IF($" + L("dateMonth") + (index + 2) + "=" + FM +
                ",1,0)"
        ]));
    }

    if (months.length > 0) {
        putV("monthLabel", 2, months.map(m => [m, monthIndex(m)]));
    }

    if (employees.length > 0) {
        putV("eIdx", 2, employees.map((name, index) => [
            index + 1,
            name,
            empCountry.get(name) || "--"
        ]));
    }

    // ---------- DashData: resumen ----------
    putV("sumLabel", 1, [
        ["Resumen"], ["ontime"], ["late"], ["absent"],
        ["vacation"], ["holiday"], ["asistencia %"],
        ["puntualidad %"]
    ]);

    putV("sumValue", 1, [["Valor"]]);

    putF("sumValue", 2, [
        "ontime", "late", "absent", "vacation", "holiday"
    ].map(kind => ["=" + count("flag", kind)]));

    const sv = row => cellOf("sumValue", row);

    putF("sumValue", 7, [
        ['=IF(' + sv(2) + "+" + sv(3) + "+" + sv(4) + '=0,"-",' +
            "ROUND((" + sv(2) + "+" + sv(3) + ")/(" + sv(2) + "+" +
            sv(3) + "+" + sv(4) + ")*100,1))"],
        ['=IF(' + sv(2) + "+" + sv(3) + '=0,"-",' +
            "ROUND(" + sv(2) + "/(" + sv(2) + "+" + sv(3) +
            ")*100,1))"]
    ]);

    // ---------- DashData: por dia ----------
    // Mes elegido: sus dias con datos. Todos: ultimos 31 dias.
    putV("dailyLabel", 1, [["Día", "A tiempo", "Tarde", "Sin registro"]]);
    putV("dailyHelpLabel", 1, [["total"], ["primero"], ["ultimo"]]);

    const dh = row => cellOf("dailyHelp", row);

    putF("dailyHelp", 1, [
        ["=COUNT(" + dl("dateIdx") + ")"],
        ['=IF(' + FM + '="' + DASHBOARD_ALL + '",MAX(1,' + dh(1) +
            "-" + (DASHBOARD_DAILY_ROWS - 1) + "),IFERROR(MATCH(" +
            FM + "," + dl("dateMonth") + ",0),1))"],
        ['=IF(' + FM + '="' + DASHBOARD_ALL + '",' + dh(1) +
            ",IFERROR(" + dh(2) + "+SUM(" +
            dl("dateFlag") + ")-1,0))"]
    ]);

    const dailyRows = [];

    for (let k = 1; k <= DASHBOARD_DAILY_ROWS; k++) {
        const position = dh(2) + "+" + (k - 1);
        const labelCell = "$" + L("dailyLabel") + (k + 1);

        const countKind = kind =>
            "=IF(" + labelCell + '="","",COUNTIFS(' +
            dd("dayIdx") + ",INDEX(" + dl("dateIdx") + "," +
            position + ")," + dd("flag") + ",1," + dd("kind") +
            ',"' + kind + '"))';

        dailyRows.push([
            "=IF(" + position + ">" + dh(3) + ',"",RIGHT(INDEX(' +
                dl("dateText") + "," + position + '),2)&"/"&MID(INDEX(' +
                dl("dateText") + "," + position + "),6,2))",
            countKind("ontime"),
            countKind("late"),
            countKind("absent")
        ]);
    }

    putF("dailyLabel", 2, dailyRows);

    // ---------- DashData: por mes ----------
    // Ultimos 12 meses con datos (respeta pais y empleado).
    putV("monthlyLabel", 1, [["Mes", "A tiempo", "Tarde", "Sin registro"]]);
    putV("monthlyHelpLabel", 1, [["total"], ["primero"]]);

    const mh = row => cellOf("monthlyHelp", row);

    putF("monthlyHelp", 1, [
        ["=COUNT(" + ml("monthKey") + ")"],
        ["=MAX(1," + mh(1) + "-" + (DASHBOARD_MONTH_ROWS - 1) + ")"]
    ]);

    const monthlyRows = [];

    for (let k = 1; k <= DASHBOARD_MONTH_ROWS; k++) {
        const position = mh(2) + "+" + (k - 1);
        const labelCell = "$" + L("monthlyLabel") + (k + 1);

        const countKind = kind =>
            "=IF(" + labelCell + '="","",COUNTIFS(' +
            dd("monthIdx") + ",INDEX(" + ml("monthKey") + "," +
            position + ")," + dd("flagNoMonth") + ",1," +
            dd("kind") + ',"' + kind + '"))';

        monthlyRows.push([
            "=IF(" + position + ">" + mh(1) + ',"",INDEX(' +
                ml("monthLabel") + "," + position + "))",
            countKind("ontime"),
            countKind("late"),
            countKind("absent")
        ]);
    }

    putF("monthlyLabel", 2, monthlyRows);

    // ---------- DashData: hora de llegada ----------
    putV("histLabel", 1, [["Hora", "Llegadas"]]);

    const histLabels = [];
    const histFormulas = [];

    for (
        let bucket = DASHBOARD_HIST_FIRST;
        bucket <= DASHBOARD_HIST_LAST;
        bucket++
    ) {
        const minutes = bucket * 15;

        histLabels.push([
            pad2_(Math.floor(minutes / 60)) + ":" + pad2_(minutes % 60)
        ]);

        histFormulas.push([
            "=COUNTIFS(" + dd("bucket") + "," + bucket + "," +
            dd("flag") + ",1," + dd("kind") + ',"ontime")+COUNTIFS(' +
            dd("bucket") + "," + bucket + "," + dd("flag") + ",1," +
            dd("kind") + ',"late")'
        ]);
    }

    putV("histLabel", 2, histLabels);
    putF("histCount", 2, histFormulas);

    // ---------- DashData: Mexico vs Colombia ----------
    // Respeta mes y empleado, no el pais.
    putV("ctryName", 1, [[
        "País", "% asistencia", "% puntualidad",
        "ontime", "late", "absent"
    ]]);

    const countryRows = Object.keys(ATTENDANCE.countries)
        .map((code, index) => {
            const row = index + 2;

            const counted = kind =>
                "=COUNTIFS(" + dd("country") + ',"' + code + '",' +
                dd("flagNoCountry") + ",1," + dd("kind") + ',"' +
                kind + '")';

            const on = cellOf("ctryOn", row);
            const late = cellOf("ctryLate", row);
            const absent = cellOf("ctryAbs", row);

            return {
                name: ATTENDANCE.countries[code],
                formulas: [
                    "=IF(" + on + "+" + late + "+" + absent +
                        "=0,0,ROUND((" + on + "+" + late + ")/(" +
                        on + "+" + late + "+" + absent + ")*100,1))",
                    "=IF(" + on + "+" + late + "=0,0,ROUND(" + on +
                        "/(" + on + "+" + late + ")*100,1))",
                    counted("ontime"),
                    counted("late"),
                    counted("absent")
                ]
            };
        });

    putV("ctryName", 2, countryRows.map(item => [item.name]));
    putF("ctryAtt", 2, countryRows.map(item => item.formulas));

    // ---------- DashData: dia de la semana ----------
    putV("wdLabel", 1, [["Día", "Tarde", "Sin registro"]]);

    const weekdayNames = ["Lun", "Mar", "Mié", "Jue", "Vie"];

    putV("wdLabel", 2, weekdayNames.map(name => [name]));

    putF("wdLate", 2, weekdayNames.map((name, index) => [
        "=COUNTIFS(" + dd("weekday") + "," + (index + 1) + "," +
            dd("flag") + ",1," + dd("kind") + ',"late")',
        "=COUNTIFS(" + dd("weekday") + "," + (index + 1) + "," +
            dd("flag") + ",1," + dd("kind") + ',"absent")'
    ]));

    // ---------- DashData: por empleado ----------
    putV("eOn", 1, [[
        "ontime", "late", "absent", "vacation", "holiday",
        "lateMinutes", "total", "key", "lateScore", "absentScore",
        "asistencia %"
    ]]);

    const employeeRows = employees.map((name, index) => {
        const row = index + 2;
        const idx = cellOf("eIdx", row);

        const counted = kind =>
            "=COUNTIFS(" + dd("empIdx") + "," + idx + "," +
            dd("flag") + ",1," + dd("kind") + ',"' + kind + '")';

        const on = cellOf("eOn", row);
        const late = cellOf("eLate", row);
        const absent = cellOf("eAbs", row);

        return [
            counted("ontime"),
            counted("late"),
            counted("absent"),
            counted("vacation"),
            counted("holiday"),
            "=SUMIFS(" + dd("lateMin") + "," + dd("empIdx") + "," +
                idx + "," + dd("flag") + ",1," + dd("kind") +
                ',"late")',
            "=SUM(" + on + ":" + cellOf("eHol", row) + ")",
            "=IF(" + cellOf("eTotal", row) + ">0," + idx + ',"")',
            "=IF(" + late + '>0,' + late + "*100000+(99999-" + idx +
                '),"")',
            "=IF(" + absent + '>0,' + absent + "*100000+(99999-" +
                idx + '),"")',
            "=IF(" + on + "+" + late + "+" + absent + '=0,"-",' +
                "ROUND((" + on + "+" + late + ")/(" + on + "+" +
                late + "+" + absent + ")*100,1))"
        ];
    });

    if (employeeRows.length > 0) {
        putF("eOn", 2, employeeRows);
    }

    // Detalle: empleados con datos, por orden alfabetico.
    putV("dKey", 1, [[
        "key", "Empleado", "País", "A tiempo", "Tarde",
        "Sin registro", "Vacaciones", "Festivo", "% asistencia"
    ]]);

    const detailRows = [];

    for (let j = 1; j <= DASHBOARD_DETAIL_ROWS; j++) {
        const key = cellOf("dKey", j + 1);

        const pick = name =>
            "=IF(" + key + '="","",INDEX(' + el(name) + "," + key + "))";

        detailRows.push([
            "=IFERROR(SMALL(" + el("eKey") + "," + j + '),"")',
            pick("eName"),
            pick("eCountry"),
            pick("eOn"),
            pick("eLate"),
            pick("eAbs"),
            pick("eVac"),
            pick("eHol"),
            pick("eAtt")
        ]);
    }

    putF("dKey", 2, detailRows);

    // Rankings: 10 primeros (desempate alfabetico).
    putV("rlScore", 1, [[
        "score", "Empleado", "Retardos", "Retraso prom. (min)"
    ]]);
    putV("raScore", 1, [["score", "Empleado", "Faltas"]]);

    const lateRank = [];
    const absentRank = [];

    for (let j = 1; j <= DASHBOARD_RANK_ROWS; j++) {
        const lateScore = cellOf("rlScore", j + 1);
        const absentScore = cellOf("raScore", j + 1);

        const lateIdx = "99999-MOD(" + lateScore + ",100000)";
        const absentIdx = "99999-MOD(" + absentScore + ",100000)";

        lateRank.push([
            "=IFERROR(LARGE(" + el("eLateScore") + "," + j + '),"")',
            "=IF(" + lateScore + '="","",INDEX(' + el("eName") + "," +
                lateIdx + "))",
            "=IF(" + lateScore + '="","",INT(' + lateScore +
                "/100000))",
            "=IF(" + lateScore + '="","",ROUND(INDEX(' +
                el("eLateMin") + "," + lateIdx + ")/INT(" +
                lateScore + "/100000),0))"
        ]);

        absentRank.push([
            "=IFERROR(LARGE(" + el("eAbsScore") + "," + j + '),"")',
            "=IF(" + absentScore + '="","",INDEX(' + el("eName") +
                "," + absentIdx + "))",
            "=IF(" + absentScore + '="","",INT(' + absentScore +
                "/100000))"
        ]);
    }

    putF("rlScore", 2, lateRank);
    putF("raScore", 2, absentRank);

    // ---------- Dashboard: filtros ----------
    const listRule = (name, size) =>
        SpreadsheetApp.newDataValidation()
            .requireValueInRange(
                data.getRange(2, C[name], size, 1),
                true
            )
            .setAllowInvalid(false)
            .build();

    // Se quitan las listas anteriores antes de escribir los
    // filtros: si el valor guardado (por ejemplo un mes que ya no
    // tiene datos) no esta en la lista vieja, Sheets rechaza la
    // escritura. Las listas nuevas se aplican justo despues.
    dash.getRange("B3:B5").clearDataValidations();

    dash.getRange("B3:B5").setNumberFormat("@");

    dash.getRange("A1").setValue("Dashboard de asistencia")
        .setFontSize(18).setFontWeight("bold");

    dash.getRange("A3:A5").setValues([
        ["Mes"], ["País"], ["Empleado"]
    ]).setFontWeight("bold");

    dash.getRange("B3").setValue(month)
        .setDataValidation(listRule("monthOptions", monthOptions.length));
    dash.getRange("B4").setValue(country)
        .setDataValidation(listRule("countryOptions", countryOptions.length));
    dash.getRange("B5").setValue(employee)
        .setDataValidation(
            listRule("employeeOptions", employeeOptions.length)
        );

    dash.getRange("B3:B5").setBackground("#FFF2CC");

    dash.getRange("A6").setValue(
        "Los filtros se aplican al instante. Hora límite " + cutoff +
        " (hora de México). Sábados y domingos no cuentan; " +
        "vacaciones y festivos no cuentan como falta. " +
        "Los datos se actualizan en cada ejecución de asistencia."
    ).setFontColor("#6B7280").setFontSize(9);

    // Limpiar el resto (se vuelve a escribir completo).
    dash.getRange(
        7, 1, Math.max(dash.getMaxRows() - 6, 1), 12
    ).clear();

    // Anchos: A y G llevan nombres.
    [200, 90, 90, 90, 90, 90, 170, 90, 90, 90, 90, 90]
        .forEach((width, index) =>
            dash.setColumnWidth(index + 1, width)
        );

    // ---------- Dashboard: tarjetas ----------
    const ref = (name, row) => dataRef + "$" + L(name) + "$" + row;

    const percentCard = row =>
        "=IF(ISNUMBER(" + dataRef + sv(row) + ")," + dataRef +
        sv(row) + '&"%","-")';

    const cards = [
        ["Asistencia", percentCard(7), colors.onTime, colors.onTimeText],
        ["Puntualidad", percentCard(8), colors.onTime, colors.onTimeText],
        ["Retardos", "=" + dataRef + sv(3), colors.late, colors.lateText],
        ["Faltas", "=" + dataRef + sv(4), colors.missing, colors.missingText],
        ["Vacaciones", "=" + dataRef + sv(5), colors.vacation,
            colors.vacationText],
        ["Festivos", "=" + dataRef + sv(6), colors.holiday,
            colors.holidayText]
    ];

    cards.forEach((card, index) => {
        dash.getRange(8, index + 1, 2, 1)
            .setBackground(card[2])
            .setFontColor(card[3])
            .setHorizontalAlignment("center");

        dash.getRange(8, index + 1).setValue(card[0])
            .setFontSize(10);

        dash.getRange(9, index + 1).setFormula(card[1])
            .setFontSize(20).setFontWeight("bold");
    });

    dash.setRowHeight(9, 40);

    // ---------- Dashboard: graficas ----------
    dash.getCharts().forEach(chart => dash.removeChart(chart));

    const triple = ["#16A34A", "#DC2626", "#F59E0B"];

    const tableRange = (name, rowsCount, columns) =>
        data.getRange(1, C[name], rowsCount + 1, columns);

    addDashboardChart_(dash,
        tableRange("dailyLabel", DASHBOARD_DAILY_ROWS, 4), 11, 1,
        "Asistencia por día (mes elegido o últimos 31 días)",
        { stacked: true, colors: triple });

    addDashboardChart_(dash,
        tableRange("monthlyLabel", DASHBOARD_MONTH_ROWS, 4), 11, 7,
        "Asistencia por mes (últimos 12)",
        { stacked: true, colors: triple });

    addDashboardChart_(dash,
        tableRange("histLabel", histLabels.length, 2), 27, 1,
        "Hora de llegada, 06:00 a 12:45 (franjas de 15 min)",
        { colors: ["#2563EB"], legend: "none" });

    addDashboardChart_(dash,
        tableRange("ctryName", countryRows.length, 3), 27, 7,
        "México vs Colombia (%)",
        { colors: ["#16A34A", "#2563EB"], max: 100 });

    addDashboardChart_(dash,
        tableRange("wdLabel", weekdayNames.length, 3), 43, 1,
        "Retardos y faltas por día de la semana",
        { colors: ["#DC2626", "#F59E0B"] });

    // ---------- Dashboard: rankings y detalle ----------
    const header = (row, column, labels) =>
        dash.getRange(row, column, 1, labels.length)
            .setValues([labels])
            .setBackground(colors.header)
            .setFontColor("#FFFFFF")
            .setFontWeight("bold");

    const title = (row, column, text) =>
        dash.getRange(row, column).setValue(text)
            .setFontSize(13).setFontWeight("bold");

    const link = (names, firstRow, count) => {
        const matrix = [];

        for (let j = 0; j < count; j++) {
            matrix.push(names.map(name =>
                "=" + ref(name, firstRow + j)
            ));
        }

        return matrix;
    };

    title(59, 1, "Más retardos");
    header(60, 1, ["Empleado", "Retardos", "Retraso prom. (min)"]);
    dash.getRange(61, 1, DASHBOARD_RANK_ROWS, 3).setFormulas(
        link(["rlName", "rlCount", "rlAvg"], 2, DASHBOARD_RANK_ROWS)
    );

    title(59, 7, "Más faltas");
    header(60, 7, ["Empleado", "Faltas"]);
    dash.getRange(61, 7, DASHBOARD_RANK_ROWS, 2).setFormulas(
        link(["raName", "raCount"], 2, DASHBOARD_RANK_ROWS)
    );

    title(72, 1, "Detalle por empleado");
    header(73, 1, [
        "Empleado", "País", "A tiempo", "Tarde",
        "Sin registro", "Vacaciones", "Festivo", "% asistencia"
    ]);

    dash.getRange(74, 1, DASHBOARD_DETAIL_ROWS, 8).setFormulas(
        link(
            ["dName", "dCountry", "dOn", "dLate", "dAbs", "dVac",
                "dHol", "dAtt"],
            2,
            DASHBOARD_DETAIL_ROWS
        )
    );

    dash.getRange(74, 2, DASHBOARD_DETAIL_ROWS, 7)
        .setHorizontalAlignment("center");

    const attendanceRange = dash.getRange(
        74, 8, DASHBOARD_DETAIL_ROWS, 1
    );

    attendanceRange.setNumberFormat('0.0"%"');

    // Semaforo del % de asistencia.
    dash.setConditionalFormatRules([
        SpreadsheetApp.newConditionalFormatRule()
            .whenNumberGreaterThanOrEqualTo(95)
            .setBackground(colors.onTime)
            .setFontColor(colors.onTimeText)
            .setRanges([attendanceRange])
            .build(),
        SpreadsheetApp.newConditionalFormatRule()
            .whenNumberBetween(85, 94.99)
            .setBackground(colors.missing)
            .setFontColor(colors.missingText)
            .setRanges([attendanceRange])
            .build(),
        SpreadsheetApp.newConditionalFormatRule()
            .whenNumberLessThan(85)
            .setBackground(colors.late)
            .setFontColor(colors.lateText)
            .setRanges([attendanceRange])
            .build()
    ]);

    if (employees.length > DASHBOARD_DETAIL_ROWS) {
        console.warn(
            "Dashboard detail shows the first " +
            DASHBOARD_DETAIL_ROWS + " of " + employees.length +
            " employees."
        );
    }

    dash.setFrozenRows(0);

    console.log("DASHBOARD UPDATED");
    console.log("Rows written: " + rows.length);
    console.log(
        "Filters kept: " + month + " | " + country + " | " + employee
    );
}

// ========================================
// 25. VACATION REQUESTS FROM GMAIL
// ========================================

// Lee en Gmail los correos "Solicitud de vacaciones" de los
// ultimos ATTENDANCE.vacationEmail.lookbackDays dias y los refleja
// en la pestana Vacations.
//
//   - Cada MENSAJE de solicitud es una solicitud distinta, aunque
//     Gmail agrupe varias en un mismo hilo (mismo asunto).
//   - Identidad de una vacacion: empleado + fecha de inicio +
//     fecha de fin. Si ya existe esa fila se actualiza; si no, se
//     crea. Procesar el mismo correo varias veces no duplica nada.
//   - El empleado se identifica por el correo del remitente
//     (Employees!G).
//   - Estado: PENDIENTE al llegar la solicitud, APROBADO cuando
//     alguien de RH (Config!B8) responde en el hilo con una frase
//     de Config!B9. Solo cambia de PENDIENTE a APROBADO; nunca
//     toca una fila con otro estado.
//   - Una solicitud sin fechas validas o sin empleado reconocido
//     no se registra: queda en el registro como "NEEDS REVIEW".
//   - Si una solicitud se traslapa con otra del mismo empleado se
//     registran ambas y se deja una nota.
//   - No registra solicitudes cuyo fin ya esta vencido para la
//     limpieza (VACATION_RETENTION_MONTHS), para no recrear filas
//     que la limpieza elimino.

// Simulacion: lee los correos y muestra en el registro que haria,
// sin escribir nada en la hoja.
function previewVacationEmails() {
    processVacationEmails_(true);
}


// Registra las vacaciones en la pestana Vacations.
function registerVacationsFromEmail() {
    const lock = LockService.getScriptLock();

    if (!lock.tryLock(10000)) {
        throw new Error(
            "Another attendance execution is running."
        );
    }

    let result;

    try {
        result = processVacationEmails_(false);
    } finally {
        lock.releaseLock();
    }

    // El resumen por correo no debe impedir que el registro ya
    // hecho se considere completado.
    try {
        notifyVacationEmailResults_(result);
    } catch (error) {
        console.warn(
            "Vacation summary email failed: " + error.message
        );
    }
}


// "Nombre Apellido <a@b.com>" -> "a@b.com"
function extractEmailAddress_(from) {
    const match = String(from).match(/<([^>]+)>/);

    return (match ? match[1] : String(from)).trim().toLowerCase();
}


// Separa el texto escrito en un correo del texto citado (el
// historial de la conversacion). Devuelve { own, quoted }.
function splitQuotedText_(body) {
    const lines = String(body).split(/\r?\n/);

    const markers = [
        /^\s*>/,
        /^\s*(de|from)\s*:/i,
        /^\s*-{2,}\s*(mensaje original|original message|mensaje reenviado|forwarded message)/i,
        /^\s*_{10,}\s*$/
    ];

    // "El lun, 4 ene 2027, Ana <a@b.com> escribió:" / "On ... wrote:"
    // (a veces partido en dos lineas).
    const attribution = /^\s*(el|on)\s.+(escribi[oó]|wrote)\s*:?\s*$/i;

    let cut = lines.length;

    for (let i = 0; i < lines.length; i++) {
        const joined = (lines[i] + " " + (lines[i + 1] || "")).trim();

        if (
            markers.some(marker => marker.test(lines[i])) ||
            attribution.test(lines[i]) ||
            attribution.test(joined)
        ) {
            cut = i;
            break;
        }
    }

    return {
        own: lines.slice(0, cut).join("\n"),
        quoted: lines.slice(cut).join("\n")
    };
}


// Lee los campos de una solicitud: "Inicio de vacaciones", "Fin de
// vacaciones", "Regreso de vacaciones" y "Total". Si un campo se
// repite, se queda con el primero. Acepta:
//   - "Inicio de vacaciones: 06 de Enero del 2027" (con dos puntos)
//   - "Inicio de vacaciones 06 de Enero del 2027" (sin dos puntos, o
//     con tabuladores: asi llegan las tablas del correo)
//   - la etiqueta en una linea y el valor en la siguiente
//   - vinetas, numeracion y negritas antes de la etiqueta
function parseVacationFields_(text) {
    const keys = {
        "inicio de vacaciones": "startText",
        "fin de vacaciones": "endText",
        "regreso de vacaciones": "returnText",
        "total": "totalText"
    };

    const labelPattern =
        /^(inicio de vacaciones|fin de vacaciones|regreso de vacaciones|total)(?=[\s:|\-–—]|$)[\s:|\-–—]*(.*)$/i;

    const stripLead = line =>
        line.replace(/^[^A-Za-zÁÉÍÓÚÜáéíóúüÑñ0-9]+/, "");

    const lines = String(text)
        .split(/\r?\n/)
        .map(raw => raw.replace(/^[\s>]+/, "").replace(/[*_]/g, "").trim());

    const fields = {};

    lines.forEach((line, index) => {
        const match = stripLead(line).match(labelPattern);

        if (!match) return;

        const key = keys[match[1].toLowerCase()];

        if (key in fields) return;

        let value = match[2].trim();

        // Etiqueta y valor en lineas distintas (listas y tablas).
        if (value === "") {
            for (
                let next = index + 1;
                next < lines.length && next <= index + 4;
                next++
            ) {
                if (lines[next] === "") continue;

                if (!labelPattern.test(stripLead(lines[next]))) {
                    value = lines[next].replace(/^[|:\-–—\s]+/, "");
                }

                break;
            }
        }

        // Quita barras sobrantes de las tablas ("| valor |").
        fields[key] = value.replace(/[|\s]+$/, "");
    });

    return fields;
}


// Convierte una frase ya normalizada en un patron que tolera genero y
// numero: "registradas correctamente en el sistema" tambien reconoce
// "registrado correctamente en el sistema" y "registrada ...".
function phraseToRegex_(phrase) {
    const words = phrase.split(" ").map(word => {
        const escaped = word.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
        const match = escaped.match(/^(.{4,}?)(?:as|os|a|o)$/);

        return match ? match[1] + "(?:as|os|a|o)" : escaped;
    });

    return new RegExp(words.join("\\s+"));
}

// "Falta la fecha de inicio." / "No se entiende la fecha de fin (...)."
function describeDateProblem_(label, text) {
    const value = String(text === undefined ? "" : text).trim();

    if (value === "") {
        return "Falta la fecha de " + label + ".";
    }

    return "No se entiende la fecha de " + label + " (\"" +
        value.slice(0, 60) + "\").";
}


// Lineas de la plantilla que se muestra en la respuesta automatica
// para que el empleado la copie, la pegue en su correo y cambie los
// datos. Van como texto simple ("Etiqueta: valor", una por linea),
// que es el formato que lee el script. Los valores son marcadores
// (no fechas reales) para que una plantilla sin editar no se
// registre como una solicitud.
const VACATION_TEMPLATE_LINES = [
    "Inicio de vacaciones: DD de Mes del AAAA",
    "Fin de vacaciones: DD de Mes del AAAA",
    "Regreso de vacaciones: DD de Mes del AAAA",
    "Total: N días"
];

const VACATION_TEMPLATE_EXAMPLE = "Inicio de vacaciones: 04 de Enero del 2027";


// Texto de la respuesta automatica a una solicitud con fechas
// incorrectas. El ejemplo lleva las etiquetas de la solicitud, pero
// la marca del final hace que el script ignore este mensaje y no lo
// lea como una solicitud.
function buildInvalidRequestReply_(problems, marker) {
    return [
        "Hola,",
        "",
        "No pudimos registrar tu solicitud de vacaciones por lo siguiente:",
        "",
        ...problems.map(problem => "- " + problem),
        "",
        "Envía una nueva solicitud con el mismo asunto. Copia estas " +
            "líneas, pégalas en tu correo y reemplaza los datos:",
        "",
        ...VACATION_TEMPLATE_LINES,
        "",
        "Por ejemplo: " + VACATION_TEMPLATE_EXAMPLE,
        "",
        "Este mensaje se generó automáticamente.",
        marker
    ].join("\n");
}

// Convierte los emojis (caracteres fuera del plano basico, como 📝) en
// referencias numericas HTML (&#x1f4dd;). Asi el correo muestra bien
// el emoji aunque el envio no conserve la codificacion de esos
// caracteres: en las respuestas enviadas con GmailMessage.reply()
// aparecian como "������".
function htmlEmoji_(html) {
    return String(html).replace(
        /[\uD800-\uDBFF][\uDC00-\uDFFF]/g,
        pair => "&#x" + pair.codePointAt(0).toString(16) + ";"
    );
}

// Version HTML de la respuesta automatica. Solo estilos en linea y
// tablas, que es lo que soportan Gmail y Outlook. Incluye la marca
// al final (visible, en gris) para que el script reconozca el mensaje.
function buildInvalidRequestReplyHtml_(problems, marker) {
    const colors = ATTENDANCE.colors;
    const font = "font-family:Arial,Helvetica,sans-serif;";

    const problemRows = problems.map(problem =>
        '<tr><td style="padding:0 0 8px 0;">' +
            '<div style="background:' + colors.late + ';color:' +
            colors.lateText + ';border-radius:8px;padding:10px 14px;' +
            font + 'font-size:14px;line-height:1.5;">' +
            '⚠️ ' + escapeHtml_(problem) + '</div>' +
        '</td></tr>'
    ).join("");

    // Una linea de la plantilla por <div>: al copiarla y pegarla en el
    // correo queda como texto simple, una linea por campo.
    const templateLines = VACATION_TEMPLATE_LINES.map(line =>
        '<div>' + escapeHtml_(line) + '</div>'
    ).join("");

    return htmlEmoji_('<div style="background:#F3F4F6;padding:24px 8px;">' +
        '<table role="presentation" align="center" width="100%" ' +
            'cellpadding="0" cellspacing="0" style="max-width:600px;' +
            'margin:0 auto;background:#FFFFFF;border-radius:12px;' +
            'overflow:hidden;' + font + '">' +

            // Encabezado
            '<tr><td style="background:' + colors.header +
                ';padding:24px 28px;">' +
                '<div style="' + font + 'color:#BFD3F2;font-size:12px;' +
                    'letter-spacing:1px;text-transform:uppercase;">' +
                    'Solicitud de vacaciones</div>' +
                '<div style="' + font + 'color:#FFFFFF;font-size:22px;' +
                    'font-weight:bold;margin-top:6px;">' +
                    'No pudimos registrar tu solicitud</div>' +
            '</td></tr>' +

            // Problemas
            '<tr><td style="padding:24px 28px 8px 28px;' + font +
                'font-size:14px;color:#111827;line-height:1.6;">' +
                'Hola,<br>Revisamos tu solicitud y encontramos lo ' +
                'siguiente:</td></tr>' +
            '<tr><td style="padding:8px 28px 0 28px;">' +
                '<table role="presentation" width="100%" cellpadding="0" ' +
                    'cellspacing="0">' + problemRows + '</table>' +
            '</td></tr>' +

            // Como corregirla
            '<tr><td style="padding:16px 28px 0 28px;' + font +
                'font-size:16px;font-weight:bold;color:#111827;">' +
                '📝 Cómo corregirla</td></tr>' +
            '<tr><td style="padding:8px 28px 0 28px;' + font +
                'font-size:14px;color:#374151;line-height:1.6;">' +
                'Envía una nueva solicitud con el mismo asunto. ' +
                '<strong>Copia estas líneas, pégalas en tu correo y ' +
                'reemplaza los datos por los tuyos:</strong></td></tr>' +
            '<tr><td style="padding:12px 28px 0 28px;">' +
                '<div style="background:#F9FAFB;border:1px solid #E5E7EB;' +
                    'border-radius:8px;padding:14px 18px;' + font +
                    'font-size:14px;color:#111827;line-height:2;">' +
                    templateLines +
                '</div>' +
            '</td></tr>' +
            '<tr><td style="padding:12px 28px 24px 28px;' + font +
                'font-size:13px;color:#6B7280;line-height:1.6;">' +
                'Escribe cada fecha con día, mes y año. Por ejemplo: ' +
                escapeHtml_(VACATION_TEMPLATE_EXAMPLE) + '</td></tr>' +

            // Pie
            '<tr><td style="padding:16px 28px;background:#F9FAFB;' +
                'border-top:1px solid #E5E7EB;' + font + 'font-size:12px;' +
                'color:#6B7280;line-height:1.6;">' +
                'Este mensaje se generó automáticamente.<br>' +
                '<span style="color:#9CA3AF;">' + escapeHtml_(marker) +
                '</span></td></tr>' +

        '</table></div>');
}


// Envia a tu propio correo un ejemplo de la respuesta automatica para
// ver como se ve, sin escribir a ningun empleado. No lee ni escribe
// nada en la hoja.
function sendTestInvalidRequestReply() {
    const to = Session.getEffectiveUser().getEmail();

    const problems = [
        "Falta la fecha de inicio.",
        "No se entiende la fecha de fin (\"el lunes que viene\")."
    ];

    const marker = ATTENDANCE.vacationEmail.replyMarker;

    MailApp.sendEmail({
        to: to,
        subject: "[PRUEBA] Respuesta automática de vacaciones",
        name: "Control de asistencia",
        body: buildInvalidRequestReply_(problems, marker),
        htmlBody: buildInvalidRequestReplyHtml_(problems, marker)
    });

    console.log("Test reply sent to " + to);
}

// Dias de lunes a viernes entre dos fechas YYYY-MM-DD, inclusive.
function countWeekdays_(start, end) {
    let count = 0;

    for (
        let day = start;
        day <= end;
        day = addDays_(day, 1)
    ) {
        const weekday = new Date(day + "T12:00:00Z").getUTCDay();

        if (weekday !== 0 && weekday !== 6) count++;
    }

    return count;
}


function processVacationEmails_(dryRun) {
    const mode = dryRun ? "[PREVIEW] " : "";

    const ss = getAttendanceSpreadsheet_();

    const config = ss.getSheetByName(ATTENDANCE.sheets.config);

    const employeeSheet = ss.getSheetByName(
        ATTENDANCE.sheets.employees
    );

    const vacationSheet = ss.getSheetByName(
        ATTENDANCE.sheets.vacations
    );

    if (!config || !employeeSheet || !vacationSheet) {
        throw new Error(
            "Missing required tabs. " +
            "Run setupAttendanceTracker() first."
        );
    }

    if (
        employeeSheet.getMaxColumns() < 7 ||
        vacationSheet.getMaxColumns() < 7
    ) {
        throw new Error(
            "Employees!G (Email) or Vacations!F:G are missing. " +
            "Run setupAttendanceTracker() first."
        );
    }

    const settings = ATTENDANCE.vacationEmail;
    const timezone = ss.getSpreadsheetTimeZone();

    // Config!A8 y A9 deben ser las etiquetas esperadas: si tienen otro
    // contenido, B8 y B9 no son los correos de RH ni las frases.
    if (
        normalizeText_(config.getRange("A8").getDisplayValue()) !==
            "hr emails" ||
        normalizeText_(config.getRange("A9").getDisplayValue()) !==
            "hr confirmation phrases"
    ) {
        throw new Error(
            "Config!A8 must say \"HR Emails\" (HR email in B8) and " +
            "Config!A9 must say \"HR Confirmation Phrases\" " +
            "(phrases in B9)."
        );
    }

    // Respuesta automatica a solicitudes con fechas incorrectas
    // (Config!B10). Si A10 no tiene la etiqueta esperada, queda
    // desactivada.
    const replyLabelOk =
        normalizeText_(config.getRange("A10").getDisplayValue()) ===
        "reply to invalid requests";

    const replyEnabled = replyLabelOk &&
        ["yes", "si", "true", "1"].includes(
            normalizeText_(config.getRange("B10").getDisplayValue())
        );

    if (!replyLabelOk) {
        console.warn(
            "Config!A10 is not \"Reply To Invalid Requests\": " +
            "automatic replies are disabled."
        );
    }

    const replyMarkerKey = normalizeText_(settings.replyMarker);

    // Mover a la papelera los hilos cuyas solicitudes ya aprobo RH
    // (Config!B13). Si A13 no tiene la etiqueta esperada, queda
    // desactivado.
    const trashLabelOk =
        normalizeText_(config.getRange("A13").getDisplayValue()) ===
        "trash approved request emails";

    const trashEnabled = trashLabelOk &&
        ["yes", "si", "true", "1"].includes(
            normalizeText_(config.getRange("B13").getDisplayValue())
        );

    if (!trashLabelOk) {
        console.warn(
            "Config!A13 is not \"Trash Approved Request Emails\": " +
            "approved request emails are not moved to the trash."
        );
    }

    // Correos de RH y frases de confirmacion (Config!B8, B9).
    const hrEmails = new Set(
        String(config.getRange("B8").getDisplayValue())
            .split(/[,;\s]+/)
            .map(email => email.trim().toLowerCase())
            .filter(Boolean)
    );

    // Frases de confirmacion: se comparan sin mayusculas ni acentos y
    // tolerando genero y numero ("registradas", "registrado", ...).
    const phrases = String(config.getRange("B9").getDisplayValue())
        .split(/[;\n]+/)
        .map(phrase => normalizeText_(phrase))
        .filter(Boolean);

    const phraseMatchers = phrases.map(phraseToRegex_);

    if (hrEmails.size === 0 || phrases.length === 0) {
        throw new Error(
            "Config!B8 (HR Emails) and Config!B9 " +
            "(HR Confirmation Phrases) are required."
        );
    }

    // Empleado por correo (Employees!G).
    const employeesByEmail = new Map();

    if (employeeSheet.getLastRow() > 1) {
        employeeSheet
            .getRange(2, 1, employeeSheet.getLastRow() - 1, 7)
            .getValues()
            .forEach(row => {
                const email = String(row[6]).trim().toLowerCase();
                const name = String(row[1]).trim();

                if (email && name) {
                    employeesByEmail.set(email, name);
                }
            });
    }

    // Filas actuales de Vacations.
    const lastRow = vacationSheet.getLastRow();

    const mainValues = lastRow >= 2
        ? vacationSheet.getRange(2, 1, lastRow - 1, 4).getValues()
        : [];

    const extraValues = lastRow >= 2
        ? vacationSheet.getRange(2, 6, lastRow - 1, 2).getValues()
        : [];

    const rows = mainValues.map((row, index) => ({
        sheetRow: index + 2,
        name: String(row[0]).trim(),
        start: parseAssignmentDate_(row[1]),
        end: parseAssignmentDate_(row[2]),
        status: String(row[3]).trim(),
        source: String(extraValues[index][0]).trim(),
        notes: String(extraValues[index][1]).trim(),
        blank: row.every(value => String(value).trim() === "")
    }));

    const today = Utilities.formatDate(
        new Date(),
        ATTENDANCE.timezone,
        "yyyy-MM-dd"
    );

    const retentionCutoff = subtractMonths_(
        today,
        VACATION_RETENTION_MONTHS
    );

    // ---------- Correos ----------
    // Una busqueda por asunto (vacaciones y cupones). Todos los
    // asuntos siguen el mismo proceso.
    const subjectKeys = settings.subjects.map(normalizeText_);

    const threads = [];
    const seenThreads = new Set();

    settings.subjects.forEach(subject => {
        const query =
            'subject:"' + subject + '" newer_than:' +
            settings.lookbackDays + "d";

        let found = 0;

        for (let start = 0; start < 500; start += 100) {
            const page = GmailApp.search(query, start, 100);

            page.forEach(thread => {
                const id = thread.getPermalink();

                if (!seenThreads.has(id)) {
                    seenThreads.add(id);
                    threads.push(thread);
                }
            });

            found += page.length;

            if (page.length < 100) break;
        }

        console.log(
            mode + "VACATION EMAILS | query: " + query +
            " | threads: " + found
        );
    });
    const summary = {
        created: 0, updated: 0, unchanged: 0,
        review: 0, ignored: 0, replied: 0, trashed: 0
    };

    // Detalle de lo ocurrido en esta ejecucion, para el correo de
    // resumen de registerVacationsFromEmail.
    const events = {
        created: [], updated: [], review: [], replies: [], trashed: []
    };

    const isPending = status =>
        ["", "pendiente", "pending"].includes(normalizeText_(status));

    threads.forEach(thread => {
        const requests = [];
        const confirmations = [];

        // Fechas de las respuestas automaticas que este script ya
        // envio en el hilo (llevan la marca de settings.replyMarker).
        const autoReplyDates = [];

        // Indices de las solicitudes de este hilo que ya quedaron
        // APROBADAS con la confirmacion de RH.
        const approvedRequests = new Set();

        console.log(
            mode + "THREAD | messages: " +
            thread.getMessageCount() + " | " + thread.getPermalink()
        );

        // Los mensajes vienen en orden cronologico.
        thread.getMessages().forEach(message => {
            if (
                !subjectKeys.some(key =>
                    normalizeText_(message.getSubject()).includes(key)
                )
            ) {
                return;
            }

            const sender = extractEmailAddress_(message.getFrom());
            const text = splitQuotedText_(message.getPlainBody());

            // Respuesta automatica propia: no es solicitud ni
            // confirmacion.
            if (normalizeText_(text.own).includes(replyMarkerKey)) {
                autoReplyDates.push(message.getDate());
                return;
            }

            // Confirmacion de RH: remitente de RH y frase en lo que
            // escribio (no en el texto citado).
            if (hrEmails.has(sender)) {
                const own = normalizeText_(text.own);

                if (phraseMatchers.some(matcher => matcher.test(own))) {
                    confirmations.push({
                        date: message.getDate(),
                        quoted: parseVacationFields_(text.quoted)
                    });

                } else if (dryRun) {
                    // Ayuda a ver por que un correo de RH no cuenta
                    // como confirmacion.
                    console.log(
                        mode + "HR MESSAGE WITHOUT CONFIRMATION PHRASE | " +
                        "from: " + sender + " | text: " +
                        text.own.replace(/\s+/g, " ").trim().slice(0, 240)
                    );
                }

                return;
            }

            // Solicitud: el mensaje trae las fechas en lo que
            // escribio el remitente (no en el texto citado).
            const fields = parseVacationFields_(text.own);

            const hasLabels =
                "startText" in fields || "endText" in fields;

            // Sin etiquetas de fecha: solo cuenta como solicitud
            // incompleta si es un mensaje nuevo (asunto sin "Re:")
            // de un empleado conocido. Asi no se confunden las
            // respuestas del jefe o de RH con solicitudes.
            const isReply = /^\s*(re|rv|fw|fwd)\s*:/i
                .test(message.getSubject());

            const incomplete =
                !hasLabels &&
                !isReply &&
                employeesByEmail.has(sender) &&
                text.own.trim() !== "";

            if (hasLabels || incomplete) {
                requests.push({
                    message: message,
                    date: message.getDate(),
                    sender: sender,
                    fields: fields,
                    start: parseAssignmentDate_(fields.startText || ""),
                    end: parseAssignmentDate_(fields.endText || "")
                });

            } else if (dryRun) {
                // Ayuda a diagnosticar por que un correo no se
                // reconocio como solicitud.
                console.log(
                    mode + "NOT RECOGNIZED | from: " + sender +
                    " | text: " +
                    text.own.replace(/\s+/g, " ").trim().slice(0, 240)
                );
            }
        });

        // Confirmacion -> solicitud. Si la confirmacion cita las
        // fechas, se usa la solicitud que coincide; si no cita
        // nada, la ultima solicitud anterior a ella.
        const confirmed = new Set();

        confirmations.forEach(confirmation => {
            const candidates = requests
                .map((request, index) => ({ request, index }))
                .filter(item =>
                    item.request.date.getTime() <
                    confirmation.date.getTime()
                );

            if (candidates.length === 0) return;

            const quotedStart = parseAssignmentDate_(
                confirmation.quoted.startText || ""
            );

            const quotedEnd = parseAssignmentDate_(
                confirmation.quoted.endText || ""
            );

            let target = null;

            if (quotedStart && quotedEnd) {
                const matches = candidates.filter(item =>
                    item.request.start === quotedStart &&
                    item.request.end === quotedEnd
                );

                target = matches.length > 0
                    ? matches[matches.length - 1]
                    : null;

            } else {
                target = candidates[candidates.length - 1];
            }

            if (target) {
                confirmed.add(target.index);
            } else {
                summary.review++;

                events.review.push({
                    who: "RH",
                    reason: "La confirmación de RH no coincide con " +
                        "ninguna solicitud del hilo.",
                    source: thread.getPermalink()
                });

                console.warn(
                    mode + "NEEDS REVIEW | RH confirmation does not " +
                    "match any request | " + thread.getPermalink()
                );
            }
        });

        // Responde en el mismo hilo a una solicitud con fechas
        // incorrectas: una sola vez, solo a empleados conocidos
        // (Employees!G), solo si Config!B10 esta activo y sin pasar
        // del limite por ejecucion.
        const answerRequest = (request, problems, reason) => {
            const alreadyAnswered = autoReplyDates.some(date =>
                date.getTime() > request.date.getTime()
            );

            if (!replyEnabled) {
                console.log(
                    mode + "REPLY skipped (disabled in Config!B10)."
                );

            } else if (!employeesByEmail.has(request.sender)) {
                console.log(
                    mode + "REPLY skipped (sender is not an employee): " +
                    request.sender
                );

            } else if (alreadyAnswered) {
                console.log(
                    mode + "REPLY skipped (already answered) | " +
                    request.sender
                );

            } else if (summary.replied >= settings.maxAutoReplies) {
                console.warn(
                    mode + "REPLY skipped (limit of " +
                    settings.maxAutoReplies + " per run)."
                );

            } else {
                summary.replied++;

                events.replies.push({
                    to: request.sender,
                    reason: problems.join(" "),
                    source: thread.getPermalink()
                });

                console.log(
                    mode + "REPLY to " + request.sender + " | " + reason
                );

                if (!dryRun) {
                    request.message.reply(
                        buildInvalidRequestReply_(
                            problems,
                            settings.replyMarker
                        ),
                        {
                            name: "Control de asistencia",
                            htmlBody: buildInvalidRequestReplyHtml_(
                                problems,
                                settings.replyMarker
                            )
                        }
                    );
                }
            }
        };

        requests.forEach((request, requestIndex) => {
            const tag =
                request.sender + " | " +
                (request.start || "?") + " -> " + (request.end || "?");

            const review = reason => {
                summary.review++;

                events.review.push({
                    who: request.sender,
                    reason: reason,
                    source: thread.getPermalink()
                });

                console.warn(
                    mode + "NEEDS REVIEW | " + tag + " | " +
                    reason + " | " + thread.getPermalink()
                );
            };

            // ---------- Validaciones ----------
            const dateProblems = [];

            if (!request.start) {
                dateProblems.push(
                    describeDateProblem_("inicio", request.fields.startText)
                );
            }

            if (!request.end) {
                dateProblems.push(
                    describeDateProblem_("fin", request.fields.endText)
                );
            }

            if (dateProblems.length > 0) {
                review("Inicio o fin ausentes o ilegibles.");

                answerRequest(
                    request,
                    dateProblems,
                    "fechas ausentes o ilegibles"
                );

                return;
            }

            if (request.start > request.end) {
                review("La fecha de inicio es posterior al fin.");

                answerRequest(
                    request,
                    [
                        "Las fechas no coinciden: la fecha de inicio (" +
                        formatMonthHeader_(request.start) +
                        ") es posterior a la fecha de fin (" +
                        formatMonthHeader_(request.end) + ")."
                    ],
                    "inicio posterior al fin"
                );

                return;
            }
            const name = employeesByEmail.get(request.sender);

            if (!name) {
                review(
                    "Remitente sin empleado (Employees!G): " +
                    request.sender
                );
                return;
            }

            if (request.end <= retentionCutoff) {
                summary.ignored++;

                console.log(
                    mode + "IGNORED (ended on or before " + retentionCutoff +
                    ") | " + name + " | " + request.start + " -> " +
                    request.end
                );
                return;
            }

            const issues = [];

            const expectedReturn = addBusinessDays_(request.end, 1);
            const returnDate = parseAssignmentDate_(
                request.fields.returnText || ""
            );

            if (!returnDate) {
                issues.push("Falta la fecha de regreso.");
            } else if (returnDate !== expectedReturn) {
                issues.push(
                    "El regreso no coincide (esperado " +
                    formatMonthHeader_(expectedReturn) + ")."
                );
            }

            const expectedTotal = countWeekdays_(
                request.start,
                request.end
            );

            const totalMatch = String(
                request.fields.totalText || ""
            ).match(/\d+/);

            if (!totalMatch) {
                issues.push("Falta el total de dias.");
            } else if (Number(totalMatch[0]) !== expectedTotal) {
                issues.push(
                    "El total no coincide (calculado " +
                    expectedTotal + ")."
                );
            }

            // ---------- Fila existente ----------
            const key = normalizeText_(name);

            const sameEmployee = rows.filter(info =>
                !info.blank && normalizeText_(info.name) === key
            );

            const existing = sameEmployee.find(info =>
                info.start === request.start &&
                info.end === request.end
            );

            const overlaps = sameEmployee.filter(info =>
                info !== existing &&
                info.start && info.end &&
                info.start <= request.end &&
                info.end >= request.start &&
                !["rechazado", "rejected"].includes(
                    normalizeText_(info.status)
                )
            );

            overlaps.forEach(info =>
                issues.push(
                    "Se traslapa con otra solicitud (" +
                    formatMonthHeader_(info.start) + " al " +
                    formatMonthHeader_(info.end) + ")."
                )
            );

            const isConfirmed = confirmed.has(requestIndex);

            const status = existing
                ? (isConfirmed && isPending(existing.status)
                    ? "APROBADO"
                    : existing.status)
                : (isConfirmed ? "APROBADO" : "PENDIENTE");

            if (isPending(status)) {
                issues.unshift("Falta la confirmacion de RH.");
            }

            // RH confirmo pero la fila tiene otro estado final (por
            // ejemplo, RECHAZADO puesto a mano): no se cambia.
            if (
                isConfirmed && existing &&
                !isPending(existing.status) &&
                !["aprobado", "approved"].includes(
                    normalizeText_(existing.status)
                )
            ) {
                issues.push(
                    "RH confirmo, pero el estado es " +
                    existing.status + "."
                );
            }

            // Las notas del script empiezan con "⚠ ". Una nota que
            // escribas tu (sin ese simbolo) nunca se sobrescribe.
            const notes = issues.length > 0
                ? "⚠ " + issues.join(" ")
                : "";
            const source = thread.getPermalink();

            const describe =
                name + " | " + request.start + " -> " + request.end +
                " | " + (isConfirmed ? "confirmed by HR" : "no HR confirmation") +
                (notes ? " | " + notes : "");

            // ---------- Actualizar ----------
            if (existing) {
                const changes = [];

                if (status !== existing.status) {
                    changes.push("status " + existing.status +
                        " -> " + status);
                }

                // Las notas solo se reescriben si estan vacias o las
                // escribio el script (empiezan con "⚠").
                const manageNotes =
                    existing.notes === "" ||
                    existing.notes.startsWith("⚠");

                if (manageNotes && notes !== existing.notes) {
                    changes.push("notes");
                }

                if (!existing.source) {
                    changes.push("source");
                }

                if (changes.length === 0) {
                    summary.unchanged++;

                    if (isConfirmed && isApprovedStatus_(status)) {
                        approvedRequests.add(requestIndex);
                    }

                    console.log(mode + "UNCHANGED | " + describe);
                    return;
                }

                summary.updated++;

                if (isConfirmed && isApprovedStatus_(status)) {
                    approvedRequests.add(requestIndex);
                }

                events.updated.push({
                    name: name,
                    start: request.start,
                    end: request.end,
                    statusFrom: existing.status,
                    statusTo: status,
                    notes: notes,
                    source: thread.getPermalink()
                });

                console.log(
                    mode + "UPDATE row " + existing.sheetRow + " (" +
                    changes.join(", ") + ") | " + describe
                );

                if (!dryRun) {
                    if (status !== existing.status) {
                        vacationSheet
                            .getRange(existing.sheetRow, 4)
                            .setValue(status);
                    }

                    if (!existing.source) {
                        vacationSheet
                            .getRange(existing.sheetRow, 6)
                            .setValue(source);
                    }

                    if (manageNotes && notes !== existing.notes) {
                        vacationSheet
                            .getRange(existing.sheetRow, 7)
                            .setValue(notes);
                    }

                }

                existing.status = status;
                existing.source = existing.source || source;

                if (manageNotes) existing.notes = notes;

                return;
            }

            // ---------- Crear ----------
            let free = rows.find(info => info.blank);

            if (!free) {
                if (rows.length + 2 > 1000) {
                    review("Vacations esta llena (fila 1000).");
                    return;
                }

                free = {
                    sheetRow: rows.length + 2,
                    blank: true
                };

                rows.push(free);
            }

            summary.created++;

            if (isConfirmed && isApprovedStatus_(status)) {
                approvedRequests.add(requestIndex);
            }

            events.created.push({
                name: name,
                start: request.start,
                end: request.end,
                status: status,
                notes: notes,
                source: thread.getPermalink()
            });

            console.log(
                mode + "CREATE row " + free.sheetRow + " (" + status +
                ") | " + describe
            );

            if (!dryRun) {
                vacationSheet
                    .getRange(free.sheetRow, 1, 1, 4)
                    .setValues([[
                        name,
                        Utilities.parseDate(
                            request.start, timezone, "yyyy-MM-dd"
                        ),
                        Utilities.parseDate(
                            request.end, timezone, "yyyy-MM-dd"
                        ),
                        status
                    ]]);

                vacationSheet
                    .getRange(free.sheetRow, 6, 1, 2)
                    .setValues([[source, notes]]);
            }

            Object.assign(free, {
                name: name,
                start: request.start,
                end: request.end,
                status: status,
                source: source,
                notes: notes,
                blank: false
            });
        });

        // Si todas las solicitudes del hilo quedaron aprobadas por RH,
        // el hilo ya no hace falta en la bandeja: se mueve a la
        // papelera (se puede recuperar durante 30 dias). Si queda alguna
        // pendiente, con revision o ignorada, el hilo se conserva.
        if (
            requests.length > 0 &&
            approvedRequests.size === requests.length
        ) {
            if (!trashEnabled) {
                console.log(
                    mode + "TRASH skipped (disabled in Config!B13) | " +
                    thread.getPermalink()
                );

            } else {
                summary.trashed++;

                events.trashed.push({ source: thread.getPermalink() });

                console.log(
                    mode + "TRASH thread (" + requests.length +
                    " request(s) approved by HR) | " +
                    thread.getPermalink()
                );

                if (!dryRun) {
                    thread.moveToTrash();
                }
            }
        }
    });

    if (!dryRun) {
        SpreadsheetApp.flush();
    }

    console.log(
        mode + "VACATION EMAILS DONE | created: " + summary.created +
        " | updated: " + summary.updated +
        " | unchanged: " + summary.unchanged +
        " | needs review: " + summary.review +
        " | ignored (old): " + summary.ignored +
        " | replies: " + summary.replied +
        " | trashed: " + summary.trashed
    );

    return { summary: summary, events: events };
}

// ========================================
// 26. VACATION EMAIL RESULTS SUMMARY
// ========================================

// Cada ejecucion de registerVacationsFromEmail envia por correo lo que
// paso: vacaciones registradas, actualizadas, solicitudes que necesitan
// revision y respuestas automaticas enviadas. Si no hubo novedades no
// envia nada, asi un activador frecuente no llena el buzon.
//
// Destinatarios: Config!B11 (correos separados por coma o punto y
// coma). Vacio = la cuenta que ejecuta el script. NO = no enviar.
//
// Las solicitudes que necesitan revision siguen siendo las mismas en
// cada ejecucion hasta que alguien las resuelva, asi que cada una se
// informa la primera vez y se vuelve a informar una vez al dia mientras
// siga pendiente (se recuerda en las propiedades del script).

const VACATION_REVIEW_REMINDER_HOURS = 24;


// Hash corto y estable de un texto (para no guardar enlaces largos).
function shortHash_(text) {
    let hash = 5381;

    for (let i = 0; i < text.length; i++) {
        hash = ((hash * 33) ^ text.charCodeAt(i)) >>> 0;
    }

    return hash.toString(36);
}


// De las solicitudes a revisar, devuelve solo las que hay que informar
// ahora: las nuevas y las que se informaron hace mas de
// VACATION_REVIEW_REMINDER_HOURS horas. Guarda el momento en que se
// informo cada una.
function selectReviewItemsToReport_(items) {
    const properties = PropertiesService.getScriptProperties();
    const propertyName = "VACATION_REVIEW_SEEN";

    let seen = {};

    try {
        seen = JSON.parse(properties.getProperty(propertyName) || "{}");
    } catch (error) {
        seen = {};
    }

    const now = Date.now();
    const reminder = VACATION_REVIEW_REMINDER_HOURS * 3600000;
    const forget = 30 * 24 * 3600000;

    Object.keys(seen).forEach(key => {
        if (now - seen[key] > forget) delete seen[key];
    });

    const selected = [];
    const used = new Set();

    items.forEach(item => {
        const key = shortHash_(item.source + "|" + item.reason);

        if (used.has(key)) return;

        used.add(key);

        if (!seen[key] || now - seen[key] >= reminder) {
            selected.push(item);
            seen[key] = now;
        }
    });

    properties.setProperty(propertyName, JSON.stringify(seen));

    return selected;
}


function notifyVacationEmailResults_(result) {
    if (!result) return;

    const ss = getAttendanceSpreadsheet_();
    const config = ss.getSheetByName(ATTENDANCE.sheets.config);

    // Destinatarios (Config!A11 debe ser la etiqueta esperada).
    const labelOk = normalizeText_(
        config.getRange("A11").getDisplayValue()
    ) === "vacation summary emails";

    const value = labelOk
        ? String(config.getRange("B11").getDisplayValue()).trim()
        : "";

    if (!labelOk) {
        console.warn(
            "Config!A11 is not \"Vacation Summary Emails\": the " +
            "summary goes to the account running the script."
        );
    }

    if (["no", "none", "ninguno"].includes(normalizeText_(value))) {
        console.log("Vacation summary email disabled (Config!B11).");
        return;
    }

    let recipients = value
        .split(/[,;\s]+/)
        .map(email => email.trim())
        .filter(email => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email));

    if (recipients.length === 0) {
        recipients = [Session.getEffectiveUser().getEmail()];
    }

    const events = result.events;
    const review = selectReviewItemsToReport_(events.review);

    const total =
        events.created.length + events.updated.length +
        events.replies.length + review.length;

    if (total === 0) {
        console.log("Vacation summary email skipped: nothing new.");
        return;
    }

    const parts = [];

    if (events.created.length) {
        parts.push(events.created.length + " registrada(s)");
    }

    if (events.updated.length) {
        parts.push(events.updated.length + " actualizada(s)");
    }

    if (review.length) {
        parts.push(review.length + " por revisar");
    }

    if (events.replies.length) {
        parts.push(events.replies.length + " respuesta(s) enviada(s)");
    }

    const subject = "Vacaciones por correo: " + parts.join(", ");

    MailApp.sendEmail({
        to: recipients.join(","),
        subject: subject,
        name: "Control de asistencia",
        body: buildVacationSummaryText_(events, review, ss.getUrl()),
        htmlBody: htmlEmoji_(
            buildVacationSummaryHtml_(events, review, ss.getUrl())
        )
    });

    console.log(
        "Vacation summary email sent to: " + recipients.join(", ") +
        " | " + subject
    );
}


function buildVacationSummaryText_(events, review, url) {
    const range = item =>
        formatMonthHeader_(item.start) + " al " +
        formatMonthHeader_(item.end);

    const lines = ["Registro de vacaciones por correo", ""];

    if (events.created.length) {
        lines.push("REGISTRADAS (" + events.created.length + ")");
        events.created.forEach(item =>
            lines.push(
                "- " + item.name + " | " + range(item) + " | " +
                item.status + (item.notes ? " | " + item.notes : "")
            )
        );
        lines.push("");
    }

    if (events.updated.length) {
        lines.push("ACTUALIZADAS (" + events.updated.length + ")");
        events.updated.forEach(item =>
            lines.push(
                "- " + item.name + " | " + range(item) + " | " +
                (item.statusFrom !== item.statusTo
                    ? item.statusFrom + " -> " + item.statusTo
                    : "notas") +
                (item.notes ? " | " + item.notes : "")
            )
        );
        lines.push("");
    }

    if (review.length) {
        lines.push("NECESITAN REVISION (" + review.length + ")");
        review.forEach(item =>
            lines.push(
                "- " + item.who + " | " + item.reason + " | " +
                item.source
            )
        );
        lines.push("");
    }

    if (events.replies.length) {
        lines.push(
            "RESPUESTAS ENVIADAS (" + events.replies.length + ")"
        );
        events.replies.forEach(item =>
            lines.push("- " + item.to + " | " + item.reason)
        );
        lines.push("");
    }

    if (events.trashed.length) {
        lines.push(
            "Hilos enviados a la papelera (solicitudes aprobadas por " +
            "RH): " + events.trashed.length
        );
        lines.push("");
    }

    lines.push(url);

    return lines.join("\n");
}


function buildVacationSummaryHtml_(events, review, url) {
    const colors = ATTENDANCE.colors;
    const font = "font-family:Arial,Helvetica,sans-serif;";

    const generated = Utilities.formatDate(
        new Date(),
        ATTENDANCE.timezone,
        "dd/MM/yyyy HH:mm"
    );

    const range = item =>
        escapeHtml_(
            formatMonthHeader_(item.start) + " al " +
            formatMonthHeader_(item.end)
        );

    const cell = (content, extra) =>
        '<td style="padding:9px 12px;border-bottom:1px solid #E5E7EB;' +
            font + 'font-size:13px;color:#111827;vertical-align:top;' +
            (extra || "") + '">' + content + '</td>';

    const head = labels =>
        '<tr>' + labels.map(label =>
            '<td style="padding:7px 12px;' + font + 'font-size:11px;' +
                'font-weight:bold;color:#6B7280;text-transform:uppercase;' +
                'background:#F9FAFB;border-bottom:1px solid #E5E7EB;">' +
                label + '</td>'
        ).join("") + '</tr>';

    const link = (href, text) =>
        '<a href="' + escapeHtml_(href) + '" style="color:#1D4ED8;">' +
            text + '</a>';

    const noteCell = notes =>
        cell(
            notes ? escapeHtml_(notes) : "&mdash;",
            notes ? "color:" + colors.missingText + ";" : "color:#9CA3AF;"
        );

    const section = (title, count, background, color, labels, rows) =>
        '<tr><td style="padding:22px 28px 0 28px;">' +
            '<table role="presentation" width="100%" cellpadding="0" ' +
                'cellspacing="0"><tr>' +
                '<td style="' + font + 'font-size:16px;font-weight:bold;' +
                    'color:#111827;">' + title + '</td>' +
                '<td align="right"><span style="display:inline-block;' +
                    'padding:3px 12px;border-radius:12px;background:' +
                    background + ';color:' + color + ';' + font +
                    'font-size:13px;font-weight:bold;">' + count +
                '</span></td></tr></table>' +
            '<table role="presentation" width="100%" cellpadding="0" ' +
                'cellspacing="0" style="margin-top:10px;border:1px solid ' +
                '#E5E7EB;border-radius:8px;border-collapse:separate;' +
                'overflow:hidden;">' + head(labels) + rows +
            '</table></td></tr>';

    const statCard = (label, value, background, color) =>
        '<td align="center" width="25%" style="padding:4px;">' +
            '<table role="presentation" width="100%" cellpadding="0" ' +
                'cellspacing="0" style="background:' + background +
                ';border-radius:8px;"><tr>' +
                '<td align="center" style="padding:12px 4px;' + font + '">' +
                    '<div style="font-size:26px;font-weight:bold;color:' +
                        color + ';line-height:1;">' + value + '</div>' +
                    '<div style="font-size:12px;color:' + color +
                        ';margin-top:6px;">' + label + '</div>' +
                '</td></tr></table></td>';

    const createdRows = events.created.map(item =>
        '<tr>' + cell(escapeHtml_(item.name)) +
            cell(range(item)) +
            cell(escapeHtml_(item.status), "font-weight:bold;") +
            noteCell(item.notes) +
            cell(link(item.source, "Abrir")) + '</tr>'
    ).join("");

    const updatedRows = events.updated.map(item =>
        '<tr>' + cell(escapeHtml_(item.name)) +
            cell(range(item)) +
            cell(
                item.statusFrom !== item.statusTo
                    ? escapeHtml_(item.statusFrom) + " &rarr; <b>" +
                        escapeHtml_(item.statusTo) + "</b>"
                    : "Notas",
                ""
            ) +
            noteCell(item.notes) +
            cell(link(item.source, "Abrir")) + '</tr>'
    ).join("");

    const reviewRows = review.map(item =>
        '<tr>' + cell(escapeHtml_(item.who)) +
            cell(escapeHtml_(item.reason)) +
            cell(link(item.source, "Abrir")) + '</tr>'
    ).join("");

    const replyRows = events.replies.map(item =>
        '<tr>' + cell(escapeHtml_(item.to)) +
            cell(escapeHtml_(item.reason)) +
            cell(link(item.source, "Abrir")) + '</tr>'
    ).join("");

    return '<div style="background:#F3F4F6;padding:24px 8px;">' +
        '<table role="presentation" align="center" width="100%" ' +
            'cellpadding="0" cellspacing="0" style="max-width:720px;' +
            'margin:0 auto;background:#FFFFFF;border-radius:12px;' +
            'overflow:hidden;' + font + '">' +

            '<tr><td style="background:' + colors.header +
                ';padding:24px 28px;">' +
                '<div style="' + font + 'color:#BFD3F2;font-size:12px;' +
                    'letter-spacing:1px;text-transform:uppercase;">' +
                    'Control de asistencia</div>' +
                '<div style="' + font + 'color:#FFFFFF;font-size:22px;' +
                    'font-weight:bold;margin-top:6px;">' +
                    '📨 Vacaciones por correo</div>' +
                '<div style="' + font + 'color:#BFD3F2;font-size:13px;' +
                    'margin-top:6px;">' + escapeHtml_(generated) +
                '</div></td></tr>' +

            '<tr><td style="padding:20px 24px 0 24px;">' +
                '<table role="presentation" width="100%" cellpadding="0" ' +
                    'cellspacing="0"><tr>' +
                    statCard("✅ Registradas", events.created.length,
                        colors.onTime, colors.onTimeText) +
                    statCard("🔄 Actualizadas", events.updated.length,
                        colors.vacation, colors.vacationText) +
                    statCard("⚠️ Por revisar", review.length,
                        colors.missing, colors.missingText) +
                    statCard("✉️ Respuestas", events.replies.length,
                        colors.unregistered, colors.unregisteredText) +
                '</tr></table></td></tr>' +

            (events.created.length
                ? section("✅ Registradas", events.created.length,
                    colors.onTime, colors.onTimeText,
                    ["Empleado", "Fechas", "Estado", "Notas", "Correo"],
                    createdRows)
                : "") +

            (events.updated.length
                ? section("🔄 Actualizadas", events.updated.length,
                    colors.vacation, colors.vacationText,
                    ["Empleado", "Fechas", "Cambio", "Notas", "Correo"],
                    updatedRows)
                : "") +

            (review.length
                ? section("⚠️ Necesitan revisión", review.length,
                    colors.missing, colors.missingText,
                    ["Solicitante", "Motivo", "Correo"],
                    reviewRows)
                : "") +

            (events.replies.length
                ? section("✉️ Respuestas enviadas", events.replies.length,
                    colors.unregistered, colors.unregisteredText,
                    ["Destinatario", "Motivo", "Correo"],
                    replyRows)
                : "") +

            (events.trashed.length
                ? '<tr><td style="padding:18px 28px 0 28px;' + font +
                    'font-size:13px;color:#6B7280;line-height:1.6;">' +
                    '🗑️ ' + events.trashed.length + ' hilo(s) de ' +
                    'solicitudes aprobadas por RH se movieron a la ' +
                    'papelera de Gmail (se pueden recuperar durante 30 ' +
                    'días).</td></tr>'
                : "") +

            '<tr><td align="center" style="padding:28px;">' +
                '<a href="' + escapeHtml_(url) + '" style="display:' +
                    'inline-block;padding:12px 28px;background:' +
                    colors.header + ';color:#FFFFFF;text-decoration:none;' +
                    'border-radius:8px;' + font + 'font-size:14px;' +
                    'font-weight:bold;">📊 Abrir hoja de asistencia</a>' +
            '</td></tr>' +

            '<tr><td style="padding:16px 28px;background:#F9FAFB;' +
                'border-top:1px solid #E5E7EB;' + font + 'font-size:12px;' +
                'color:#6B7280;line-height:1.6;">Generado automáticamente ' +
                'por registerVacationsFromEmail. Las solicitudes por ' +
                'revisar se vuelven a informar cada ' +
                VACATION_REVIEW_REMINDER_HOURS +
                ' horas mientras sigan pendientes.</td></tr>' +

        '</table></div>';
}

// ========================================
// 27. WHATSAPP TAB: STATUS, CLEANUP AND ALERT
// ========================================

// Meses que se conserva un registro de la pestana WhatsApp despues de
// su fecha. Pasado ese tiempo la fila se elimina.
const WHATSAPP_RETENTION_MONTHS = 1;


// Indica si el aviso de Chat ya se publico hoy (lo guarda postDailyNotice).
function whatsappNoticePostedToday_(today) {
    return PropertiesService.getScriptProperties()
        .getProperty("WHATSAPP_NOTICE_DATE") === today;
}


// Manual: actualiza solo la columna Status y los colores de la pestana
// WhatsApp, sin publicar nada en Chat ni eliminar registros. Sirve para
// ver el efecto al momento (postDailyNotice hace lo mismo cada dia
// habil, ademas de publicar y limpiar).
function refreshWhatsappTab() {
    const ss = getAttendanceSpreadsheet_();

    const sheet = ss.getSheetByName(ATTENDANCE.sheets.whatsapp);

    if (!sheet) {
        throw new Error(
            "WhatsApp tab not found. " +
            "Run setupAttendanceTracker() first."
        );
    }

    const today = Utilities.formatDate(
        new Date(),
        ATTENDANCE.timezone,
        "yyyy-MM-dd"
    );

    formatWhatsappSheet_(sheet);

    refreshWhatsappStatus_(
        sheet,
        today,
        whatsappNoticePostedToday_(today)
    );

    console.log("WhatsApp tab refreshed for " + today + ".");
}

// Elimina de la pestana WhatsApp las filas cuya fecha es de hace un mes
// o mas (con hoy = 11 de diciembre, el registro del 11 de noviembre se
// elimina hoy). Las demas filas conservan su orden. Una fila con fecha
// vacia o ilegible no se elimina. No borra filas de la hoja: reescribe
// A:C y limpia el sobrante, asi las listas desplegables y los colores
// siguen intactos. Devuelve cuantas filas elimino.
function purgeExpiredWhatsapp_(sheet, today) {
    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
        return 0;
    }

    const cutoff = subtractMonths_(today, WHATSAPP_RETENTION_MONTHS);

    const rows = sheet.getRange(2, 1, lastRow - 1, 3).getValues();

    const kept = [];
    const removed = [];

    rows.forEach(row => {
        const date = parseAssignmentDate_(row[1]);

        if (date && date <= cutoff) {
            removed.push(row);
        } else {
            kept.push(row);
        }
    });

    if (removed.length === 0) {
        return 0;
    }

    // Se registra cada fila eliminada para poder reponerla desde el
    // historial de versiones si hiciera falta.
    removed.forEach(row =>
        console.log(
            "WhatsApp record removed | " + row[0] + " | " +
            parseAssignmentDate_(row[1]) + " | " + row[2]
        )
    );

    if (kept.length > 0) {
        sheet.getRange(2, 1, kept.length, 3).setValues(kept);
    }

    sheet.getRange(2 + kept.length, 1, removed.length, 3).clearContent();

    SpreadsheetApp.flush();

    console.log(
        "WhatsApp purge: " + removed.length + " row(s) dated " +
        cutoff + " or earlier were removed."
    );

    return removed.length;
}


// Escribe la columna Status de la pestana WhatsApp:
//   fecha pasada                  -> CONCLUIDO
//   hoy                           -> CONCLUIDO si ya se envio el aviso
//                                    (noticePosted), si no EN CURSO
//   siguiente dia habil (manana)  -> POR INICIAR (incluye los dias
//                                    intermedios si hay fin de semana)
//   mas adelante                  -> vacio
// Una fila con fecha ilegible conserva lo que tenga. Solo escribe si
// algo cambia.
function refreshWhatsappStatus_(sheet, today, noticePosted) {
    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
        return;
    }

    const nextBusinessDay = addBusinessDays_(today, 1);

    const range = sheet.getRange(2, 1, lastRow - 1, 3);
    const values = range.getValues();

    let changed = false;

    const statuses = values.map(row => {
        const current = String(row[2]).trim();
        const date = parseAssignmentDate_(row[1]);

        let status = current;

        if (date) {
            if (date < today) {
                status = "CONCLUIDO";
            } else if (date === today) {
                status = noticePosted ? "CONCLUIDO" : "EN CURSO";
            } else if (date <= nextBusinessDay) {
                status = "POR INICIAR";
            } else {
                status = "";
            }
        }

        if (status !== current) changed = true;

        return [status];
    });

    if (changed) {
        sheet.getRange(2, 3, statuses.length, 1).setValues(statuses);
    }
}


// Avisa por correo cuando en la pestana WhatsApp queda un solo registro
// vigente (hoy o posterior), o ninguno: ya no hay asignaciones para los
// demas dias. Se envia como maximo una vez al dia mientras siga asi.
// Destinatarios: Config!B12 (etiqueta "WhatsApp Alert Emails" en A12).
// Vacio = la cuenta que ejecuta el script. NO = no enviar. Si la pestana
// no tiene ningun registro con fecha, no avisa (no se usa).
function alertWhatsappRunningOut_(sheet, today, spreadsheetUrl) {
    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
        return;
    }

    const dated = sheet
        .getRange(2, 1, lastRow - 1, 2)
        .getValues()
        .map(row => ({
            name: String(row[0]).trim(),
            date: parseAssignmentDate_(row[1])
        }))
        .filter(item => item.date);

    if (dated.length === 0) {
        return;
    }

    const remaining = dated
        .filter(item => item.date >= today)
        .sort((a, b) => a.date.localeCompare(b.date));

    if (remaining.length > 1) {
        return;
    }

    // Una vez al dia como maximo.
    const properties = PropertiesService.getScriptProperties();

    if (properties.getProperty("WHATSAPP_ALERT_DATE") === today) {
        return;
    }

    const config = getAttendanceSpreadsheet_()
        .getSheetByName(ATTENDANCE.sheets.config);

    const labelOk = normalizeText_(
        config.getRange("A12").getDisplayValue()
    ) === "whatsapp alert emails";

    const value = labelOk
        ? String(config.getRange("B12").getDisplayValue()).trim()
        : "";

    if (!labelOk) {
        console.warn(
            "Config!A12 is not \"WhatsApp Alert Emails\": the alert " +
            "goes to the account running the script."
        );
    }

    if (["no", "none", "ninguno"].includes(normalizeText_(value))) {
        console.log("WhatsApp alert disabled (Config!B12).");
        return;
    }

    let recipients = value
        .split(/[,;\s]+/)
        .map(email => email.trim())
        .filter(email => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email));

    if (recipients.length === 0) {
        recipients = [Session.getEffectiveUser().getEmail()];
    }

    const last = remaining[0];

    const detail = last
        ? "Solo queda un registro vigente: " + last.name + " (" +
            formatMonthHeader_(last.date) + ")."
        : "No queda ningún registro vigente.";

    const subject = last
        ? "WhatsApp: solo queda 1 registro, no hay asignaciones " +
            "para los demás días"
        : "WhatsApp: no quedan registros";

    const text = [
        "Aviso de la pestaña WhatsApp",
        "",
        detail,
        "Ya no hay registros para los demás días. Agrega las " +
            "asignaciones nuevas en la pestaña WhatsApp.",
        "",
        spreadsheetUrl
    ].join("\n");

    const font = "font-family:Arial,Helvetica,sans-serif;";
    const colors = ATTENDANCE.colors;

    const html = htmlEmoji_(
        '<div style="background:#F3F4F6;padding:24px 8px;">' +
        '<table role="presentation" align="center" width="100%" ' +
            'cellpadding="0" cellspacing="0" style="max-width:600px;' +
            'margin:0 auto;background:#FFFFFF;border-radius:12px;' +
            'overflow:hidden;' + font + '">' +
            '<tr><td style="background:' + colors.header +
                ';padding:24px 28px;">' +
                '<div style="' + font + 'color:#BFD3F2;font-size:12px;' +
                    'letter-spacing:1px;text-transform:uppercase;">' +
                    'Pestaña WhatsApp</div>' +
                '<div style="' + font + 'color:#FFFFFF;font-size:22px;' +
                    'font-weight:bold;margin-top:6px;">' +
                    '💬 Se están acabando los registros</div>' +
            '</td></tr>' +
            '<tr><td style="padding:24px 28px 8px 28px;">' +
                '<div style="background:' + colors.missing + ';color:' +
                    colors.missingText + ';border-radius:8px;' +
                    'padding:12px 14px;' + font + 'font-size:14px;' +
                    'line-height:1.5;">⚠️ ' + escapeHtml_(detail) +
                '</div></td></tr>' +
            '<tr><td style="padding:8px 28px 0 28px;' + font +
                'font-size:14px;color:#374151;line-height:1.6;">' +
                'Ya no hay registros para los demás días. Agrega las ' +
                'asignaciones nuevas en la pestaña WhatsApp para que ' +
                'el aviso diario siga indicando quién atiende.</td></tr>' +
            '<tr><td align="center" style="padding:28px;">' +
                '<a href="' + escapeHtml_(spreadsheetUrl) + '" ' +
                    'style="display:inline-block;padding:12px 28px;' +
                    'background:' + colors.header + ';color:#FFFFFF;' +
                    'text-decoration:none;border-radius:8px;' + font +
                    'font-size:14px;font-weight:bold;">' +
                    '📊 Abrir hoja de asistencia</a></td></tr>' +
            '<tr><td style="padding:16px 28px;background:#F9FAFB;' +
                'border-top:1px solid #E5E7EB;' + font + 'font-size:12px;' +
                'color:#6B7280;">Generado automáticamente. Se vuelve a ' +
                'enviar cada día hábil mientras no haya más registros.' +
            '</td></tr>' +
        '</table></div>'
    );

    MailApp.sendEmail({
        to: recipients.join(","),
        subject: subject,
        name: "Control de asistencia",
        body: text,
        htmlBody: html
    });

    properties.setProperty("WHATSAPP_ALERT_DATE", today);

    console.log(
        "WhatsApp alert sent to: " + recipients.join(", ") +
        " | " + detail
    );
}

// ========================================
// 28. HOLIDAYS TAB: STATUS AND CLEANUP
// ========================================

// Meses que se conserva un festivo en la pestana Holidays despues de su
// fecha. Pasado ese tiempo la fila se elimina (12 meses = 1 ano).
const HOLIDAYS_RETENTION_MONTHS = 12;


// Pestana Holidays: columna D "Status" y colores. Los festivos que ya
// pasaron quedan CONCLUIDO y en gris claro, igual que las vacaciones
// completadas. Solo reemplaza sus propias reglas de formato condicional;
// las que hayas agregado tu se conservan.
function formatHolidaysSheet_(sheet) {
    if (sheet.getMaxColumns() < 4) {
        sheet.insertColumnsAfter(
            sheet.getMaxColumns(),
            4 - sheet.getMaxColumns()
        );
    }

    sheet.getRange("D1").setValue("Status");

    // El encabezado nuevo toma el formato del de la columna C.
    sheet.getRange("C1").copyTo(
        sheet.getRange("D1"),
        SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
        false
    );

    const owned = ["A2:C1000", "A2:D1000", "D2:D1000"];

    const kept = sheet.getConditionalFormatRules().filter(rule =>
        !rule.getRanges().some(range =>
            owned.includes(range.getA1Notation())
        )
    );

    const colors = ATTENDANCE.colors;

    const rules = [
        SpreadsheetApp.newConditionalFormatRule()
            .whenTextEqualTo("CONCLUIDO")
            .setBackground(colors.holiday)
            .setFontColor(colors.holidayText)
            .setBold(true)
            .setRanges([sheet.getRange("D2:D1000")])
            .build(),

        // Festivos concluidos: texto gris en fecha, pais y nombre.
        SpreadsheetApp.newConditionalFormatRule()
            .whenFormulaSatisfied('=$D2="CONCLUIDO"')
            .setFontColor("#9CA3AF")
            .setRanges([sheet.getRange("A2:C1000")])
            .build()
    ];

    sheet.setConditionalFormatRules(rules.concat(kept));

    sheet.getRange("D2:D1000").setHorizontalAlignment("center");
}


// Escribe la columna Status de la pestana Holidays: CONCLUIDO si la
// fecha es anterior a "today"; vacio si es hoy o posterior. Una fila con
// fecha ilegible conserva lo que tenga. Solo escribe si algo cambia.
function refreshHolidaysStatus_(sheet, today) {
    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
        return;
    }

    const values = sheet.getRange(2, 1, lastRow - 1, 4).getValues();

    let changed = false;

    const statuses = values.map(row => {
        const current = String(row[3]).trim();
        const date = parseAssignmentDate_(row[0]);

        const status = date
            ? (date < today ? "CONCLUIDO" : "")
            : current;

        if (status !== current) changed = true;

        return [status];
    });

    if (changed) {
        sheet.getRange(2, 4, statuses.length, 1).setValues(statuses);
    }
}


// Elimina de la pestana Holidays los festivos de hace
// HOLIDAYS_RETENTION_MONTHS meses o mas (un festivo del 25 de diciembre
// de 2025 se elimina el 25 de diciembre de 2026). Una fila con fecha
// vacia o ilegible no se elimina. No borra filas de la hoja: reescribe
// A:D y limpia el sobrante. Devuelve cuantas filas elimino.
function purgeExpiredHolidays_(sheet, today) {
    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
        return 0;
    }

    const cutoff = subtractMonths_(today, HOLIDAYS_RETENTION_MONTHS);

    const rows = sheet.getRange(2, 1, lastRow - 1, 4).getValues();

    const kept = [];
    const removed = [];

    rows.forEach(row => {
        const date = parseAssignmentDate_(row[0]);

        if (date && date <= cutoff) {
            removed.push(row);
        } else {
            kept.push(row);
        }
    });

    if (removed.length === 0) {
        return 0;
    }

    removed.forEach(row =>
        console.log(
            "Holiday removed | " + parseAssignmentDate_(row[0]) + " | " +
            row[1] + " | " + row[2]
        )
    );

    if (kept.length > 0) {
        sheet.getRange(2, 1, kept.length, 4).setValues(kept);
    }

    sheet.getRange(2 + kept.length, 1, removed.length, 4).clearContent();

    SpreadsheetApp.flush();

    console.log(
        "Holidays purge: " + removed.length + " row(s) dated " +
        cutoff + " or earlier were removed."
    );

    return removed.length;
}