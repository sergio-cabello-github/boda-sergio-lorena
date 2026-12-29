/**
 * CONFIGURACIÓN
 */
const SPREADSHEET_ID = "1wqs8G97TygX_jnuRJrKgzKhKYZ6yqVYsLtuqfzqAb08";
const SHEET_NAME = "respuestas";
const EMAIL_TO = "sergi.cabello@gmail.com,lorena.hercab@outlook.es";
const ENABLE_EMAIL = true;
const APP_VERSION = "2026-12-29-acompanantes-v1";

function doGet() {
  return ContentService
    .createTextOutput("WEB APP OK " + APP_VERSION)
    .setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    if (!e) throw new Error("El evento e es undefined");

    const data = parseIncomingData_(e);
    const telefono = normalizePhone_(data.telefono);
    const email = normalizeEmail_(data.email);

    if (!telefono && !email) {
      throw new Error("Falta teléfono o email");
    }

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error("No existe la hoja: " + SHEET_NAME);

    const headers = getOrCreateHeaders_(sheet);
    const idx = indexMap_(headers);
    const now = new Date();
    const lastRow = sheet.getLastRow();

    let phoneMatchRow = -1;
    let emailMatchRow = -1;

    if (lastRow >= 2) {
      const rows = sheet
        .getRange(2, 1, lastRow - 1, headers.length)
        .getValues();

      for (let i = 0; i < rows.length; i++) {
        const savedPhone = normalizePhone_(rows[i][idx.telefono]);
        const savedEmail = normalizeEmail_(rows[i][idx.email]);

        if (
          telefono &&
          savedPhone === telefono &&
          phoneMatchRow === -1
        ) {
          phoneMatchRow = i + 2;
        }

        if (
          email &&
          savedEmail === email &&
          emailMatchRow === -1
        ) {
          emailMatchRow = i + 2;
        }
      }
    }

    // Si coinciden con filas distintas, se prioriza la coincidencia por teléfono.
    const targetRow =
      phoneMatchRow !== -1 ? phoneMatchRow : emailMatchRow;

    let existingFechaRegistro = "";
    if (targetRow !== -1) {
      existingFechaRegistro = sheet
        .getRange(targetRow, idx.fechaRegistro + 1)
        .getValue();
    }

    const rowData = buildRow_(
      idx,
      data,
      now,
      targetRow !== -1,
      existingFechaRegistro
    );

    if (targetRow !== -1) {
      sheet
        .getRange(targetRow, 1, 1, headers.length)
        .setValues([rowData]);

      if (ENABLE_EMAIL) {
        try {
          sendNotificationEmail_(data, now, "updated");
        } catch (mailError) {
          Logger.log("WARN mail: " + mailError.message);
        }
      }

      return ContentService
        .createTextOutput("OK_UPDATED " + APP_VERSION)
        .setMimeType(ContentService.MimeType.TEXT);
    }

    sheet.appendRow(rowData);

    if (ENABLE_EMAIL) {
      try {
        sendNotificationEmail_(data, now, "created");
      } catch (mailError) {
        Logger.log("WARN mail: " + mailError.message);
      }
    }

    return ContentService
      .createTextOutput("OK_CREATED " + APP_VERSION)
      .setMimeType(ContentService.MimeType.TEXT);

  } catch (error) {
    Logger.log("ERROR doPost: " + error.message);

    return ContentService
      .createTextOutput("ERROR: " + error.message)
      .setMimeType(ContentService.MimeType.TEXT);
  } finally {
    lock.releaseLock();
  }
}

function testEmailAuth() {
  MailApp.sendEmail({
    to: EMAIL_TO,
    subject: "Test autorización boda",
    body: "Si recibes esto, MailApp está autorizado correctamente."
  });

  Logger.log("Email de prueba enviado");
}

function normalizeEmail_(value) {
  return String(value || "")
    .trim()
    .toLowerCase()
    .replace(/\s+/g, "");
}

function normalizePhone_(value) {
  let phone = String(value || "")
    .trim()
    .replace(/[\s().-]/g, "");

  // Considera equivalentes los teléfonos con prefijo español +34 o 0034.
  phone = phone.replace(/^\+34/, "");

  if (phone.startsWith("0034")) {
    phone = phone.substring(4);
  }

  return phone;
}

function parseIncomingData_(e) {
  let out = {};

  if (e.parameter && Object.keys(e.parameter).length) {
    out = Object.assign({}, e.parameter);
  }

  if (e.postData && typeof e.postData.contents === "string") {
    const raw = e.postData.contents.trim();

    if (raw) {
      try {
        const parsed = JSON.parse(raw);

        if (parsed && typeof parsed === "object" && !Array.isArray(parsed)) {
          out = Object.assign(out, parsed);
        }
      } catch (error) {
        const queryData = parseQueryString_(raw);

        if (Object.keys(queryData).length) {
          out = Object.assign(out, queryData);
        }
      }
    }
  }

  out.telefono = normalizePhone_(out.telefono);
  out.email = normalizeEmail_(out.email);

  return out;
}

function parseQueryString_(raw) {
  const obj = {};
  if (!raw) return obj;

  raw.split("&").forEach(function (part) {
    if (!part) return;

    const i = part.indexOf("=");
    const key = i >= 0 ? part.substring(0, i) : part;
    const value = i >= 0 ? part.substring(i + 1) : "";

    obj[decodeURIComponent(key.replace(/\+/g, " "))] =
      decodeURIComponent(value.replace(/\+/g, " "));
  });

  return obj;
}

function getOrCreateHeaders_(sheet) {
  const required = [
    "fechaRegistro",
    "nombre",
    "email",
    "telefono",
    "asistencia",
    "asistentes",
    "ninos",
    "alergias",
    "mensaje",
    "cancion",
    "transporte",
    "evento",
    "fechaEvento",
    "modificado",
    "acompanantes",
    "visitaSevilla",
    "visitaDonana"
  ];

  const lastCol = sheet.getLastColumn();
  let headers = lastCol > 0
    ? sheet.getRange(1, 1, 1, lastCol).getValues()[0]
    : [];

  if (headers.filter(Boolean).length === 0) {
    sheet.getRange(1, 1, 1, required.length).setValues([required]);
    return required;
  }

  [
    "email",
    "telefono",
    "modificado",
    "acompanantes",
    "visitaSevilla",
    "visitaDonana"
  ].forEach(function (header) {
    if (headers.indexOf(header) === -1) {
      headers.push(header);
    }
  });

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  return headers;
}

function indexMap_(headers) {
  const map = {};

  headers.forEach(function (header, i) {
    map[header] = i;
  });

  ["telefono", "email", "fechaRegistro", "modificado"].forEach(function (key) {
    if (typeof map[key] !== "number") {
      throw new Error("Falta columna: " + key);
    }
  });

  return map;
}

function buildRow_(idx, data, now, isUpdate, existingFechaRegistro) {
  const max =
    Math.max.apply(
      null,
      Object.keys(idx).map(function (key) {
        return idx[key];
      })
    ) + 1;

  const row = new Array(max).fill("");

  setIfExists_(
    row,
    idx,
    "fechaRegistro",
    isUpdate ? existingFechaRegistro : now
  );
  setIfExists_(row, idx, "nombre", data.nombre || "");
  setIfExists_(row, idx, "email", normalizeEmail_(data.email));
  setIfExists_(row, idx, "telefono", normalizePhone_(data.telefono));
  setIfExists_(row, idx, "asistencia", data.asistencia || "");
  setIfExists_(row, idx, "asistentes", data.asistentes || "");
  setIfExists_(row, idx, "ninos", data.ninos || "");
  setIfExists_(row, idx, "alergias", data.alergias || "");
  setIfExists_(row, idx, "mensaje", data.mensaje || "");
  setIfExists_(row, idx, "cancion", data.cancion || "");
  setIfExists_(row, idx, "transporte", data.transporte || "");
  setIfExists_(row, idx, "evento", data.evento || data.event || "");
  setIfExists_(row, idx, "fechaEvento", data.fechaEvento || "");
  setIfExists_(row, idx, "modificado", isUpdate ? now : "");
  setIfExists_(row, idx, "acompanantes", data.acompanantes || "[]");
  setIfExists_(row, idx, "visitaSevilla", data.visitaSevilla || "");
  setIfExists_(row, idx, "visitaDonana", data.visitaDonana || "");

  return row;
}

function setIfExists_(row, idx, key, value) {
  if (typeof idx[key] === "number") {
    row[idx[key]] = value;
  }
}

function sendNotificationEmail_(data, fecha, mode) {
  MailApp.sendEmail({
    to: EMAIL_TO,
    subject: mode === "updated"
      ? "Confirmacion ACTUALIZADA - Sergio & Lorena"
      : "Nueva confirmacion - Sergio & Lorena",
    body: [
      mode === "updated"
        ? "Confirmacion actualizada (coincide el teléfono o el email)."
        : "Nueva confirmacion recibida.",
      "",
      "Nombre: " + (data.nombre || ""),
      "Email: " + (normalizeEmail_(data.email) || ""),
      "Teléfono: " + (normalizePhone_(data.telefono) || ""),
      "Asistencia: " + (data.asistencia || ""),
      "Visita a Sevilla: " + (data.visitaSevilla || ""),
      "Visita a Doñana: " + (data.visitaDonana || ""),
      "Fecha: " + fecha
    ].join("\n")
  });
}
