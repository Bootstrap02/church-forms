/**
 * Celestial Church Forms — two-form Google Apps Script receiver.
 * Creates/writes only two tabs: Main Information and Platform Administrators.
 * Previous six-form handling and separate Service History tab have been removed.
 */

const FORM_TABS = {
  "main-information": "Main Information",
  "platform-administrators": "Platform Administrators"
};
const MAX_COLUMNS = 150;
const MAX_CELL = 45000;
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

    // Honeypot: bots receive a generic success response, but nothing is saved.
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

      const tabName = FORM_TABS[payload.formId];
      let columns = payload.columns.map(function(c) {
        return { key: c.key, label: c.label || c.key };
      });
      const record = Object.assign({}, payload.records[0]);

      if (payload.formId === "main-information") {
        if (payload.records.length !== 1) throw new Error("The main form must contain one person record.");
        // History remains in the main record as one JSON cell; no third tab is created.
        record.parishCode = findOrCreateParishCode_(ss, record.parishName, record.regionName);
        columns = columns.filter(function(c) { return c.key !== "parishCode"; });
        columns.push({ key: "parishCode", label: "Generated Parish Code" });
      }

      saveRows_(ss, tabName, columns, [record], payload.submissionId,
        payload.submittedAt || new Date().toISOString(), payload.formId);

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
  if (!Object.prototype.hasOwnProperty.call(FORM_TABS, p.formId)) {
    throw new Error("Unrecognised form. Only the two current forms are accepted.");
  }
  if (!Array.isArray(p.columns) || p.columns.length < 1 || p.columns.length > MAX_COLUMNS) {
    throw new Error("Invalid columns.");
  }
  if (!Array.isArray(p.records) || p.records.length !== 1) {
    throw new Error("Each form must submit exactly one record.");
  }
  p.columns.forEach(function(c) {
    if (!c || typeof c.key !== "string" || !/^[A-Za-z][A-Za-z0-9_]{0,79}$/.test(c.key)) {
      throw new Error("Invalid column key.");
    }
  });
  if (!p.records[0] || typeof p.records[0] !== "object" || Array.isArray(p.records[0])) {
    throw new Error("Invalid record.");
  }
}

function saveRows_(ss, tabName, columns, records, submissionId, submittedAt, formId) {
  const sheet = ss.getSheetByName(tabName) || ss.insertSheet(tabName);
  const metadata = ["Submission ID", "Submitted At", "Form ID"];
  const labels = columns.map(function(c) { return c.label; });
  const desiredHeader = metadata.concat(labels);

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, desiredHeader.length).setValues([desiredHeader]);
    sheet.getRange(1, 1, 1, desiredHeader.length).setFontWeight("bold").setBackground("#dce6f1");
    sheet.setFrozenRows(1);
  } else {
    let existing = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    desiredHeader.forEach(function(label) {
      if (existing.indexOf(label) < 0) {
        sheet.getRange(1, sheet.getLastColumn() + 1).setValue(label);
        existing.push(label);
      }
    });
  }

  const header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const idCol = header.indexOf("Submission ID");
  if (idCol >= 0 && sheet.getLastRow() > 1) {
    const found = sheet.getRange(2, idCol + 1, sheet.getLastRow() - 1, 1)
      .createTextFinder(String(submissionId)).matchEntireCell(true).findNext();
    if (found) return;
  }

  const rows = records.map(function(record) {
    const values = {};
    columns.forEach(function(c) { values[c.label] = safeCell_(record[c.key]); });
    return header.map(function(label) {
      if (label === "Submission ID") return safeCell_(submissionId);
      if (label === "Submitted At") return safeCell_(submittedAt);
      if (label === "Form ID") return safeCell_(formId);
      return Object.prototype.hasOwnProperty.call(values, label) ? values[label] : "";
    });
  });
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, header.length).setValues(rows);
}

function findOrCreateParishCode_(ss, parishName, regionName) {
  const parish = String(parishName || "").trim();
  const region = String(regionName || "").trim();
  if (!parish || !region) return "";

  const sheet = ss.getSheetByName(FORM_TABS["main-information"]);
  if (sheet && sheet.getLastRow() > 1) {
    const header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const parishCol = header.indexOf("Name of Your Church / Parish");
    const regionCol = header.indexOf("Region Where Your Parish Is Located");
    const codeCol = header.indexOf("Generated Parish Code");
    if (parishCol >= 0 && regionCol >= 0 && codeCol >= 0) {
      const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
      for (let i = 0; i < rows.length; i++) {
        if (String(rows[i][parishCol]).trim().toLowerCase() === parish.toLowerCase() &&
            String(rows[i][regionCol]).trim().toLowerCase() === region.toLowerCase() &&
            rows[i][codeCol]) return String(rows[i][codeCol]);
      }
    }
  }

  // "Oyo Central Region" becomes OYC; "Lagos Mainland Region" becomes LAM.
  const normalized = region.replace(/\s+region\s*$/i, "").trim();
  const words = normalized.toUpperCase().match(/[A-Z]+/g) || [];
  let prefix;
  if (words.length === 2) prefix = words[0].slice(0, 2) + words[1].slice(0, 1);
  else if (words.length === 1) prefix = words[0].slice(0, 3);
  else prefix = words.slice(0, 3).map(function(w) { return w.charAt(0); }).join("");
  prefix = prefix.padEnd(3, "X").slice(0, 3);

  for (let attempt = 0; attempt < 100; attempt++) {
    const candidate = prefix + String(Math.floor(100 + Math.random() * 900));
    if (!parishCodeExists_(ss, candidate)) return candidate;
  }
  throw new Error("Could not allocate a unique parish code.");
}

function parishCodeExists_(ss, code) {
  const sheet = ss.getSheetByName(FORM_TABS["main-information"]);
  if (!sheet || sheet.getLastRow() < 2) return false;
  const header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const col = header.indexOf("Generated Parish Code");
  if (col < 0) return false;
  return sheet.getRange(2, col + 1, sheet.getLastRow() - 1, 1).getValues().some(function(row) {
    return String(row[0]) === code;
  });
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
