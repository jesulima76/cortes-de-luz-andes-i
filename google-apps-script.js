/**
 * ==============================================================================
 * SISTEMA DE CONTROL DE CORTES ELÉCTRICOS - CONJUNTO RESIDENCIAL LOS ANDES I
 * Backend en Google Apps Script para Google Sheets
 * ==============================================================================
 * 
 * Instrucciones de uso rápido:
 * 1. En tu hoja de cálculo de Google Sheets, ve a: Extensiones > Apps Script.
 * 2. Borra todo el código que aparezca y pega este archivo completo.
 * 3. Haz clic en "Guardar" (icono de disquete).
 * 4. Haz clic en "Implementar" > "Nueva implementación".
 * 5. Selecciona tipo: "Aplicación web".
 * 6. Configura:
 *    - Ejecutar como: "Yo" (tu cuenta de correo).
 *    - Quién tiene acceso: "Cualquiera" (Anyone).
 * 7. Copia la URL de la aplicación web que termina en /exec y pégala en el frontend.
 */

// Nombre de la pestaña de la hoja donde se guardan los datos
const SHEET_NAME = "Cortes_Electricos";

// Encabezados de las columnas
const HEADERS = [
  "ID",
  "Fecha Inicio",
  "Hora Inicio",
  "Fecha Fin",
  "Hora Fin",
  "Duración",
  "Causa del Corte",
  "Comentarios",
  "Estado",
  "Timestamp Registro"
];

/**
 * Obtener o inicializar la hoja con sus encabezados y formato
 */
function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    // Configurar encabezados con estilo profesional
    sheet.appendRow(HEADERS);
    const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRange.setBackground("#1e293b");
    headerRange.setFontColor("#ffffff");
    headerRange.setFontWeight("bold");
    headerRange.setHorizontalAlignment("center");
    sheet.setFrozenRows(1);
    
    // Autoajustar ancho de columnas
    for (let i = 1; i <= HEADERS.length; i++) {
      sheet.autoResizeColumn(i);
    }
  }
  return sheet;
}

/**
 * Manejo de peticiones GET (Lectura y prueba de conexión)
 */
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || "getRecords";

    // Prueba de conexión rápida
    if (action === "test") {
      return jsonResponse({
        status: "ok",
        message: "Conexión exitosa con Google Sheets (Conjunto Residencial Los Andes I)"
      });
    }

    // Obtener todos los registros de cortes
    if (action === "getRecords") {
      const sheet = getOrCreateSheet();
      const data = sheet.getDataRange().getValues();
      
      // Si solo tiene la fila de encabezados
      if (data.length <= 1) {
        return jsonResponse({ status: "ok", records: [] });
      }

      const records = [];
      // Iterar desde la fila 1 (después de encabezados) en orden inverso (más recientes primero)
      for (let i = data.length - 1; i >= 1; i--) {
        const row = data[i];
        if (!row[0]) continue; // Salta filas vacías

        records.push({
          id: String(row[0]),
          fechaInicio: formatDateValue(row[1]),
          horaInicio: formatTimeValue(row[2]),
          fechaFin: formatDateValue(row[3]),
          horaFin: formatTimeValue(row[4]),
          duracion: String(row[5] || ""),
          causa: String(row[6] || ""),
          comentarios: String(row[7] || ""),
          enCurso: String(row[8]).toLowerCase() === "en curso",
          timestamp: row[9] ? new Date(row[9]).getTime() : Date.now()
        });
      }

      return jsonResponse({ status: "ok", records: records });
    }

    return jsonResponse({ status: "error", message: "Acción no reconocida" });

  } catch (error) {
    return jsonResponse({ status: "error", message: error.toString() });
  }
}

/**
 * Manejo de peticiones POST (Crear y actualizar registros)
 */
function doPost(e) {
  try {
    const sheet = getOrCreateSheet();
    let contents;

    if (e.postData && e.postData.contents) {
      contents = JSON.parse(e.postData.contents);
    } else {
      return jsonResponse({ status: "error", message: "Sin datos en el cuerpo de la petición" });
    }

    const item = contents.data;
    if (!item) {
      return jsonResponse({ status: "error", message: "Objeto 'data' no proporcionado" });
    }

    const data = sheet.getDataRange().getValues();
    let existingRowIndex = -1;

    // Buscar si ya existe el ID para actualizarlo (por ejemplo al finalizar el corte)
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(item.id)) {
        existingRowIndex = i + 1; // 1-based index de Google Sheets
        break;
      }
    }

    const estadoStr = item.enCurso ? "En Curso" : "Finalizado";
    const nowTimestamp = new Date();

    const rowValues = [
      item.id,
      item.fechaInicio,
      item.horaInicio,
      item.fechaFin || "",
      item.horaFin || "",
      item.duracion || "",
      item.causa || "",
      item.comentarios || "",
      estadoStr,
      nowTimestamp
    ];

    if (existingRowIndex > 0) {
      // Actualizar fila existente
      sheet.getRange(existingRowIndex, 1, 1, rowValues.length).setValues([rowValues]);
    } else {
      // Agregar nueva fila
      sheet.appendRow(rowValues);
    }

    return jsonResponse({
      status: "ok",
      message: "Registro guardado correctamente en Google Sheets",
      id: item.id
    });

  } catch (error) {
    return jsonResponse({ status: "error", message: error.toString() });
  }
}

/**
 * Auxiliar para formatear fechas a YYYY-MM-DD
 */
function formatDateValue(val) {
  if (!val) return "";
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return String(val);
}

/**
 * Auxiliar para formatear horas a HH:mm
 */
function formatTimeValue(val) {
  if (!val) return "";
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), "HH:mm");
  }
  return String(val);
}

/**
 * Auxiliar para respuestas en formato JSON
 */
function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
