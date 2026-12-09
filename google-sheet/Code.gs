/**
 * Celestial Church Forms — Google Apps Script receiver
 *
 * Install this in the existing church spreadsheet (Extensions > Apps Script).
 * Legacy form IDs retain the original sheet layout and stored field-key mapping.
 * The two redesigned forms write to separate new tabs.
 */

const LEGACY_FORM_IDS = [
  "church-structure", "person", "shepherd",
  "appointment", "service-history", "login-request"
];
const NEW_FORM_IDS = ["main-information", "platform-administrators"];
const MAIN_TAB = "Main Information";
const HISTORY_TAB = "Service History";
const ADMIN_TAB = "Platform Administrators";
const MAX_RECORDS = 50;
const MAX_COLUMNS = 150;
const MAX_CELL = 2000;
const MAX_BODY = 200000;

function doGet() {
  return json_({ ok: true, message: "Church forms service is running." });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const raw = e && e.postData && e.postData.contents;
    if (!raw || raw.length > MAX_BODY) {
      return json_({ ok: false, error: "Invalid or oversized submission." });
    }

    const payload = JSON.parse(raw);
    validatePayload_(payload);

    // Silent honeypot: return success to bots without saving their data.
    if (String(payload.website || "").trim()) {
      return json_({ ok: true, message: "Submission received." });
    }

    if (!lock.tryLock(20000)) {
      return json_({ ok: false, error: "The form service is busy. Please try again." });
    }

    try {
      const props = PropertiesService.getScriptProperties();
      const dedupeKey = "submission:" + payload.submissionId;
      if (props.getProperty(dedupeKey)) {
        return json_({ ok: true, duplicate: true, message: "This submission was already received." });
      }

      const ss = SpreadsheetApp.getActiveSpreadsheet();
      if (!ss) throw new Error("The script is not bound to the church spreadsheet.");

      if (payload.formId === "main-information") {
        saveMainInformation_(ss, payload);
      } else if (payload.formId === "platform-administrators") {
        saveRecords_(ss, ADMIN_TAB, payload);
      } else {
        // Preserve the original six forms' existing tab layout and keys_ properties.
        saveLegacyRecords_(ss, payload);
      }

      props.setProperty(dedupeKey, new Date().toISOString());
      return json_({ ok: true, message: "Submission saved successfully." });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    console.error(err && err.stack ? err.stack : err);
    return json_({ ok: false, error: "We could not save your information. Please check the form and try again." });
  }
}

function validatePayload_(p) {
  if (!p || typeof p !== "object" || Array.isArray(p)) throw new Error("Missing payload.");
  if (typeof p.submissionId !== "string" || !/^[A-Za-z0-9_-]{8,100}$/.test(p.submissionId)) {
    throw new Error("Invalid submission ID.");
  }
  if (typeof p.formId !== "string" ||
      (LEGACY_FORM_IDS.indexOf(p.formId) < 0 && NEW_FORM_IDS.indexOf(p.formId) < 0)) {
    throw new Error("Unrecognised form.");
  }
  if (!Array.isArray(p.columns) || p.columns.length < 1 || p.columns.length > MAX_COLUMNS) {
    throw new Error("Invalid columns.");
  }
  if (!Array.isArray(p.records) || p.records.length < 1 || p.records.length > MAX_RECORDS) {
    throw new Error("Invalid records.");
  }
  p.columns.forEach(function(c) {
    const key = c && (c.key || c.name);
    if (typeof key !== "string" || !/^[A-Za-z][A-Za-z0-9_]{0,79}$/.test(key)) {
      throw new Error("Invalid column key.");
    }
  });
  p.records.forEach(function(r) {
    if (!r || typeof r !== "object" || Array.isArray(r)) throw new Error("Invalid record.");
  });
}

/**
 * Original receiver behaviour for the six already deployed forms.
 * In particular, keep using keys_<formId> and the original two metadata columns.
 */
function saveLegacyRecords_(ss, payload) {
  const tabName = safeLegacyTabName_(payload.formId);
  let sheet = ss.getSheetByName(tabName);
  const keys = payload.columns.map(function(c) { return String(c.key || c.name); });

  if (!sheet) {
    sheet = ss.insertSheet(tabName);
    const header = ["Received at", "Submission ID"].concat(
      payload.columns.map(function(c) { return String(c.label || c.key || c.name).slice(0, 120); })
    );
    sheet.appendRow(header);
    sheet.getRange(1, 1, 1, header.length).setFontWeight("bold").setBackground("#dce6f1");
    sheet.setFrozenRows(1);
    PropertiesService.getScriptProperties().setProperty("keys_" + payload.formId, JSON.stringify(keys));
  }

  const stored = PropertiesService.getScriptProperties().getProperty("keys_" + payload.formId);
  const sheetKeys = stored ? JSON.parse(stored) : keys;

  if (sheet.getLastRow() > 1) {
    const found = sheet.getRange(2, 2, sheet.getLastRow() - 1, 1)
      .createTextFinder(String(payload.submissionId))
      .matchEntireCell(true)
      .findNext();
    if (found) return;
  }

  const received = new Date();
  const rows = payload.records.map(function(record) {
    return [received, String(payload.submissionId)].concat(
      sheetKeys.map(function(key) { return safeCell_(record[key]); })
    );
  });
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function saveMainInformation_(ss, payload) {
  if (payload.records.length !== 1) throw new Error("Main form must contain one person record.");
  const record = Object.assign({}, payload.records[0]);
  const historyRaw = record.serviceHistory || "";
  delete record.serviceHistory;

  // Parish code is generated on the server and is never accepted from the form.
  record.parishCode = findOrCreateParishCode_(ss, record.parishName, record.regionName);

  const columns = payload.columns.filter(function(c) {
    return (c.key || c.name) !== "serviceHistory";
  }).map(function(c) {
    return { key: c.key || c.name, label: c.label || c.key || c.name };
  });
  columns.push({ key: "parishCode", label: "Generated Parish Code" });

  // Each destination checks its own Submission ID column, so a retry after a
  // partial write won't duplicate a row already saved to that destination.
  saveRecords_(ss, MAIN_TAB, {
    submissionId: payload.submissionId,
    formId: payload.formId,
    submittedAt: payload.submittedAt,
    columns: columns,
    records: [record]
  });

  const history = parseHistory_(historyRaw);
  if (!history.length) return;

  const fullName = [record.firstName, record.middleName, record.lastName].filter(Boolean).join(" ");
  const historyRows = history.map(function(item, i) {
    return {
      personSubmissionId: payload.submissionId,
      fullName: fullName,
      phoneNumber: record.phoneNumber || "",
      emailAddress: record.emailAddress || "",
      currentParish: record.parishName || "",
      currentRegion: record.regionName || "",
      parishCode: record.parishCode || "",
      lineNumber: String(i + 1),
      previousPositionHeld: item.post || "",
      parishOrUnitServed: item.parish || "",
      regionServed: item.region || "",
      fromDateOrYear: item.fromDate || "",
      toDateOrYear: item.toDate || "",
      notes: item.notes || ""
    };
  });

  saveRowsWithKeys_(ss, HISTORY_TAB, [
    { key: "personSubmissionId", label: "Submission ID" },
    { key: "fullName", label: "Full Name" },
    { key: "phoneNumber", label: "Phone Number" },
    { key: "emailAddress", label: "Email Address" },
    { key: "currentParish", label: "Current Parish" },
    { key: "currentRegion", label: "Current Region" },
    { key: "parishCode", label: "Generated Parish Code" },
    { key: "lineNumber", label: "History Line" },
    { key: "previousPositionHeld", label: "Previous Position Held" },
    { key: "parishOrUnitServed", label: "Parish / Unit Served" },
    { key: "regionServed", label: "Region Served" },
    { key: "fromDateOrYear", label: "From (Date / Year)" },
    { key: "toDateOrYear", label: "To (Date / Year)" },
    { key: "notes", label: "Notes" }
  ], historyRows, payload.submissionId, payload.submittedAt, "main-information");
}

function parseHistory_(value) {
  if (!value) return [];
  let rows;
  try {
    rows = typeof value === "string" ? JSON.parse(value) : value;
  } catch (_) {
    throw new Error("Service history is not valid JSON.");
  }
  if (!Array.isArray(rows) || rows.length > MAX_RECORDS) throw new Error("Invalid service history.");
  return rows.filter(function(r) {
    return r && typeof r === "object" && Object.keys(r).some(function(k) {
      return String(r[k] || "").trim();
    });
  });
}

function saveRecords_(ss, tabName, payload) {
  const columns = payload.columns.map(function(c) {
    return { key: c.key || c.name, label: c.label || c.key || c.name };
  });
  const records = payload.records.map(function(record) {
    const copy = Object.assign({}, record);
    copy.__submissionId = payload.submissionId || "";
    copy.__submittedAt = payload.submittedAt || new Date().toISOString();
    copy.__formId = payload.formId || tabName;
    return copy;
  });
  saveRowsWithKeys_(ss, tabName, columns, records,
    payload.submissionId, payload.submittedAt, payload.formId || tabName);
}

function saveRowsWithKeys_(ss, tabName, columns, records, submissionId, submittedAt, formId) {
  if (!records.length) return;
  const sheet = getOrCreateSheet_(ss, tabName);
  const labels = columns.map(function(c) { return c.label; });
  const metadata = ["Submission ID", "Submitted At", "Form ID"];
  const header = metadata.concat(labels);

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, header.length).setValues([header]);
    sheet.getRange(1, 1, 1, header.length).setFontWeight("bold").setBackground("#dce6f1");
    sheet.setFrozenRows(1);
  } else {
    const existing = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    header.forEach(function(label) {
      if (existing.indexOf(label) < 0) {
        sheet.getRange(1, sheet.getLastColumn() + 1).setValue(label);
        existing.push(label);
      }
    });
  }

  const actualHeader = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const idCol = actualHeader.indexOf("Submission ID");
  const id = String(submissionId || (records[0].personSubmissionId || records[0].__submissionId) || "");
  if (id && idCol >= 0 && sheet.getLastRow() > 1) {
    const found = sheet.getRange(2, idCol + 1, sheet.getLastRow() - 1, 1)
      .createTextFinder(id).matchEntireCell(true).findNext();
    if (found) return;
  }

  const rows = records.map(function(record) {
    const valuesByLabel = {};
    columns.forEach(function(c) { valuesByLabel[c.label] = safeCell_(record[c.key]); });
    return actualHeader.map(function(label) {
      if (label === "Submission ID") return safeCell_(id);
      if (label === "Submitted At") return safeCell_(submittedAt || record.__submittedAt || new Date().toISOString());
      if (label === "Form ID") return safeCell_(formId || record.__formId || tabName);
      return Object.prototype.hasOwnProperty.call(valuesByLabel, label) ? valuesByLabel[label] : "";
    });
  });
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, actualHeader.length).setValues(rows);
}

function findOrCreateParishCode_(ss, parishName, regionName) {
  const parish = String(parishName || "").trim();
  const region = String(regionName || "").trim();
  if (!parish || !region) return "";

  const sheet = getOrCreateSheet_(ss, MAIN_TAB);
  if (sheet.getLastRow() > 1) {
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const parishCol = headers.indexOf("Name of Your Church / Parish");
    const regionCol = headers.indexOf("Region Where Your Parish Is Located");
    const codeCol = headers.indexOf("Generated Parish Code");
    if (parishCol >= 0 && regionCol >= 0 && codeCol >= 0) {
      const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
      for (let i = 0; i < rows.length; i++) {
        if (String(rows[i][parishCol]).trim().toLowerCase() === parish.toLowerCase() &&
            String(rows[i][regionCol]).trim().toLowerCase() === region.toLowerCase() &&
            rows[i][codeCol]) {
          return String(rows[i][codeCol]);
        }
      }
    }
  }

  // Ignore a trailing word "Region", so "Oyo Central Region" produces OYC.
  const normalizedRegion = region.replace(/\s+region\s*$/i, "").trim();
  const words = normalizedRegion.toUpperCase().match(/[A-Z]+/g) || [];
  let prefix;
  if (words.length === 2) {
    prefix = words[0].substring(0, 2) + words[1].substring(0, 1);
  } else if (words.length === 1) {
    prefix = words[0].substring(0, 3);
  } else {
    prefix = words.slice(0, 3).map(function(w) { return w.charAt(0); }).join("");
  }
  prefix = prefix.padEnd(3, "X").substring(0, 3);

  for (let attempt = 0; attempt < 100; attempt++) {
    const code = prefix + String(Math.floor(100 + Math.random() * 900));
    if (!parishCodeExists_(ss, code)) return code;
  }
  throw new Error("Could not allocate a unique parish code.");
}

function parishCodeExists_(ss, code) {
  const sheet = ss.getSheetByName(MAIN_TAB);
  if (!sheet || sheet.getLastRow() < 2) return false;
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const col = headers.indexOf("Generated Parish Code");
  if (col < 0) return false;
  return sheet.getRange(2, col + 1, sheet.getLastRow() - 1, 1).getValues().some(function(r) {
    return String(r[0]) === code;
  });
}

function getOrCreateSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function safeLegacyTabName_(formId) {
  const names = {
    "church-structure": "church-structure",
    "person": "person",
    "shepherd": "shepherd",
    "appointment": "appointment",
    "service-history": "service-history",
    "login-request": "login-request"
  };
  if (!names[formId]) throw new Error("Invalid legacy form.");
  return names[formId];
}

function safeCell_(value) {
  if (value === null || value === undefined) return "";
  const text = String(value).slice(0, MAX_CELL);
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function json_(value) {
  return ContentService.createTextOutput(JSON.stringify(value))
    .setMimeType(ContentService.MimeType.JSON);
}
